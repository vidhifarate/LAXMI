from flask import Flask, request, jsonify, send_from_directory, render_template_string
import pandas as pd
import numpy as np
import re
import os
import webbrowser
import csv
import datetime
import plotly.express as px

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__, static_folder=None)

# Load Excel file
try:
    df = pd.read_excel(os.path.join(BASE_DIR, 'women_scfinal.xlsx'), sheet_name='women_sc(1)')
except Exception as e:
    print(f"[WARN] Could not load Excel dataset: {e}")
    df = pd.DataFrame(columns=[
        'Scheme Name', 'Ministry Department', 'Objective', 'Target Beneficiary',
        'Eligibility Criteria', 'Exclusions', 'Benefits', 'Geographical Applicability',
        'Application Process', 'Application Steps', 'Required Documents',
        'Benefit Amount', 'Official Website'
    ])

def extract_age_range(text):
    if pd.isna(text): return pd.Series([np.nan, np.nan])
    text = str(text)
    match_range = re.search(r'(\d+)[\s\-–to]{1,4}(\d+)', text)
    if match_range: return pd.Series([int(match_range.group(1)), int(match_range.group(2))])
    match_min = re.search(r'aged? (\d+)\+?', text, re.IGNORECASE) or re.search(r'age (\d+)[\s]*(and above|or more|\+)', text, re.IGNORECASE)
    min_age = int(match_min.group(1)) if match_min else np.nan
    max_age = 100 if match_min else np.nan
    match_max = re.search(r'up to (\d+)', text, re.IGNORECASE)
    if match_max: max_age = int(match_max.group(1))
    return pd.Series([min_age, max_age])

def extract_communities(text):
    if pd.isna(text): return 'All'
    text = str(text)
    communities = [c for c in ['SC', 'ST', 'BPL', 'OBC', 'General', 'Minority', 'Women', 'All India'] if re.search(r'\b' + re.escape(c) + r'\b', text, re.IGNORECASE)]
    return '|'.join(communities) if communities else 'All'

def contains_word(text, words):
    if pd.isna(text): return False
    text = str(text)
    return any(re.search(r'\b' + re.escape(w) + r'\b', text, re.IGNORECASE) for w in words)

def extract_income_max(text):
    if pd.isna(text): return np.nan
    text = str(text)
    patterns = {
        '<1L': [r'below 1 lakh', r'less than 1 lakh', r'upto 1 lakh', r'₹1,00,000'],
        '1-2.5L': [r'1 to 2.5 lakh', r'1-2.5 lakh'],
        '2.5-5L': [r'2\.5 to 5 lakh', r'2.5-5 lakh'],
        '5-8L': [r'5 to 8 lakh', r'5-8 lakh'],
        '8L+': [r'above 8 lakh', r'more than 8 lakh']
    }
    for bracket, pats in patterns.items():
        for pat in pats:
            if re.search(pat, text, re.IGNORECASE):
                return bracket
    return np.nan

# Preprocess dataset
if not df.empty:
    df[['age_min', 'age_max']] = df['Eligibility Criteria'].apply(extract_age_range)
    df['community'] = df['Eligibility Criteria'].apply(extract_communities)
    df['widow'] = df['Eligibility Criteria'].apply(lambda x: contains_word(x, ['widow', 'widows']))
    df['divorcee'] = df['Eligibility Criteria'].apply(lambda x: contains_word(x, ['divorcee', 'divorced']))
    df['disabled'] = df['Eligibility Criteria'].apply(lambda x: contains_word(x, ['disabled', 'disability', 'handicapped']))
    df['singleGirlChild'] = df['Eligibility Criteria'].apply(lambda x: contains_word(x, ['single girl child']))
    df['exServiceman'] = df['Eligibility Criteria'].apply(lambda x: contains_word(x, ['ex-serviceman', 'ex serviceman']))
    df['bpl'] = df['Eligibility Criteria'].apply(lambda x: contains_word(x, ['bpl', 'below poverty line', 'poor']))
    df['pregnant'] = df['Eligibility Criteria'].apply(lambda x: contains_word(x, ['pregnant', 'lactating']))
    df['income_max'] = df['Eligibility Criteria'].apply(extract_income_max)
    df['gender'] = 'Female'

purpose_keywords = {
    "Education (scholarships)": ["scholarship", "education", "tuition", "grant", "fellowship", "school", "college", "study"],
    "Housing/hostels": ["housing", "hostel", "accommodation", "rent", "home", "stay"],
    "Research grants": ["research", "scientist", "project funding", "study grant"],
    "Financial assistance": ["loan", "credit", "microfinance", "financial assistance", "subsidy"],
    "Healthcare": ["health", "medical", "hospital", "treatment", "insurance"],
    "Skill development": ["skill", "training", "workshop", "capacity building"],
    "Entrepreneurship": ["business", "entrepreneur", "startup", "self-employment"]
}

def form_to_user_profile(source_dict):
    def present(key): 
        v = source_dict.get(key)
        if v is None: return False
        if isinstance(v, bool): return v
        if isinstance(v, list): return v
        return v

    age_val = source_dict.get('age') or ''
    try: age = int(age_val) if age_val != '' else 0
    except: age = 0

    return {
        'age': age,
        'gender': source_dict.get('gender', 'Female'),
        'state': str(source_dict.get('state', '')).strip(),
        'area': str(source_dict.get('area', '')).strip(),
        'community': str(source_dict.get('community', '')).strip(),
        'annualIncome': str(source_dict.get('annualIncome', '')).strip(),
        'educationLevel': str(source_dict.get('educationLevel', '')).strip(),
        'widow': bool(present('widow')),
        'divorcee': bool(present('divorcee')),
        'disabled': bool(present('disabled')),
        'singleGirlChild': bool(present('singleGirlChild')),
        'exServiceman': bool(present('exServiceman')),
        'bpl': bool(present('bpl')),
        'pregnant_or_lactating': (source_dict.get('pregnant') == 'Yes' or source_dict.get('pregnant') is True),
        'purpose': source_dict.get('benefits') if isinstance(source_dict.get('benefits'), list) else ([source_dict.get('benefits')] if source_dict.get('benefits') else []),
        'keywords': source_dict.get('keywords', ''),
        'employmentStatus': source_dict.get('employmentStatus', ''),
        'profession': source_dict.get('profession') if isinstance(source_dict.get('profession'), list) else ([source_dict.get('profession')] if source_dict.get('profession') else []),
        'enrolledNow': source_dict.get('enrolledNow', ''),
        'preferredBenefitAmount': source_dict.get('preferredBenefitAmount', ''),
        'applicationMethod': source_dict.get('applicationMethod', ''),
        'ministryDept': source_dict.get('ministryDept', ''),
        'disabilityStatus': source_dict.get('disabilityStatus', ''),
        'disabilityType': source_dict.get('disabilityType', '')
    }

def is_eligible(user, scheme):
    try:
        if pd.isna(scheme['age_min']) and pd.isna(scheme['age_max']): return False
        if not (pd.isna(scheme['age_min']) or user['age'] >= scheme['age_min']): return False
        if not (pd.isna(scheme['age_max']) or user['age'] <= scheme['age_max']): return False

        geo = str(scheme.get('Geographical Applicability', '')).lower()
        if "all india" not in geo and user['state'].lower() not in geo: return False

        user_comm = user['community'].strip().lower()
        comms = [c.strip().lower() for c in str(scheme.get('community','')).split('|')] if isinstance(scheme.get('community'), str) else []
        if comms and 'all' not in comms and user_comm not in comms: return False

        if str(scheme.get('gender', 'Female')).lower() != 'female': return False

        income_order = ['<1L', '1-2.5L', '2.5-5L', '5-8L', '8L+']
        user_income_idx = income_order.index(user['annualIncome']) if user['annualIncome'] in income_order else -1
        if pd.notna(scheme.get('income_max')):
            scheme_income_idx = income_order.index(scheme['income_max']) if scheme['income_max'] in income_order else -1
            if user_income_idx == -1 or scheme_income_idx == -1 or user_income_idx > scheme_income_idx: return False

        tags = [('widow', 'widow'), ('divorcee', 'divorcee'), ('disabled', 'disabled'), 
                ('singleGirlChild', 'singleGirlChild'), ('exServiceman', 'exServiceman'), 
                ('bpl', 'bpl'), ('pregnant_or_lactating', 'pregnant')]
        
        for user_k, sch_k in tags:
            if scheme.get(sch_k) and not user.get(user_k, False): return False

        return True

    except:
        return False

## Logging usage to CSV
LOG_FILE = os.path.join(BASE_DIR, 'usage_log.csv')
def log_usage(user_profile, recommended_schemes):
    with open(LOG_FILE, 'a', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        for s in recommended_schemes:
            writer.writerow([
                datetime.datetime.now().isoformat(),
                s.get('name', ''),
                user_profile.get('age', ''),
                user_profile.get('community', ''),
                user_profile.get('state', '')
            ])

def recommend_schemes(user_profile, df):
    matched = []
    for _, scheme in df.iterrows():
        if is_eligible(user_profile, scheme):
            benefits_text = str(scheme.get('Benefits', '')).lower()
            matched_purposes = []
            for p in user_profile.get('purpose', []):
                kws = purpose_keywords.get(p, [])
                if any(kw.lower() in benefits_text for kw in kws):
                    matched_purposes.append(p)
            if matched_purposes:
                full_details = f"""
                    <b>Scheme Name:</b> {scheme.get('Scheme Name', '')}<br>
                    <b>Ministry/Department:</b> {scheme.get('Ministry Department', '')}<br>
                    <b>Objective:</b> {scheme.get('Objective', '')}<br>
                    <b>Target Beneficiary:</b> {scheme.get('Target Beneficiary', '')}<br>
                    <b>Eligibility:</b> {scheme.get('Eligibility Criteria', '')}<br>
                    <b>Exclusions:</b> {scheme.get('Exclusions', '')}<br>
                    <b>Benefits:</b> {scheme.get('Benefits', '')}<br>
                    <b>Geographical Applicability:</b> {scheme.get('Geographical Applicability', '')}<br>
                    <b>Application Process:</b> {scheme.get('Application Process', '')}<br>
                    <b>Application Steps:</b> {scheme.get('Application Steps', '')}<br>
                    <b>Required Documents:</b> {scheme.get('Required Documents', '')}<br>
                    <b>Benefit Amount:</b> {scheme.get('Benefit Amount', '')}<br>
                    <b>Official Website:</b> <a href="{scheme.get('Official Website', '#')}" target="_blank">{scheme.get('Official Website', '')}</a>
                """
                matched.append({
                    'name': scheme.get('Scheme Name', ''),
                    'description': (scheme.get('Benefits', '')[:150] + '...') if len(scheme.get('Benefits', '')) > 150 else scheme.get('Benefits', ''),
                    'fullDetails': full_details
                })
    return matched

@app.route('/')
def home():
    return send_from_directory(BASE_DIR, "main.html")

@app.route('/index1.html')
def index1_page():
    return send_from_directory(BASE_DIR, "index1.html")

@app.route('/main.html')
def main_page():
    return send_from_directory(BASE_DIR, "main.html")

@app.route('/header.html')
def header_page():
    return send_from_directory(BASE_DIR, "header.html")

@app.route('/education.html')
def education_page():
    return send_from_directory(BASE_DIR, "education.html")

@app.route('/about.html')
def about_page():
    return send_from_directory(BASE_DIR, "about.html")


@app.route('/savings.html')
def savings_page():
    return send_from_directory(BASE_DIR, "savings.html")


@app.route('/recommend', methods=['POST'])
def post_recommend():
    data = request.get_json(force=True)
    user_profile = form_to_user_profile(data)
    schemes = recommend_schemes(user_profile, df)
    log_usage(user_profile, schemes)
    return jsonify(schemes)

@app.route('/dashboard')
def dashboard():
    # Read usage logs
    try:
        logs = pd.read_csv(LOG_FILE, names=['timestamp', 'scheme_name', 'age', 'community', 'state'])
    except Exception as e:
        return f"Error loading logs: {e}"

    # --- Prepare data for charts ---
    # State counts
    state_counts = logs['state'].value_counts().reset_index()
    state_counts.columns = ['state', 'count']

    # Community counts
    community_counts = logs['community'].value_counts().reset_index()
    community_counts.columns = ['community', 'count']

    # Age as numeric
    logs['age'] = pd.to_numeric(logs['age'], errors='coerce')

    # --- Create Plotly charts ---
    fig_state = px.bar(
        state_counts,
        x='state',
        y='count',
        labels={'state': 'State', 'count': 'Requests'},
        title='Scheme Requests by State'
    )

    fig_age = px.histogram(
        logs,
        x='age',
        nbins=20,
        title='User Age Distribution'
    )

    fig_community = px.bar(
        community_counts,
        x='community',
        y='count',
        labels={'community': 'Community', 'count': 'Requests'},
        title='User Community Distribution'
    )

    # --- Generate dashboard.html dynamically ---
    dashboard_html = os.path.join(BASE_DIR, "dashboard.html")
    with open(dashboard_html, "w", encoding="utf-8") as f:
        f.write(f"""
        <!DOCTYPE html>
        <html lang="en">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>Scheme Analytics Dashboard</title>
            <script src="https://cdn.plot.ly/plotly-latest.min.js"></script>
            <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
            <style>
                body {{ font-family: Arial, sans-serif; background: #f8fafc; padding: 2rem; }}
                h1 {{ text-align: center; color: #333; }}
                .chart {{ margin: 2rem auto; max-width: 900px; }}
            </style>
        </head>
        <body>
            <!-- Header -->
            <header class="d-flex align-items-center justify-content-between">
              <div id="logo" class="d-flex align-items-center">
                <a href="main.html">
                  <img src="assets/logo.png" alt="Laxmi Logo" />
                </a>
              </div>
              <nav id="navMenu" class="d-flex gap-3 align-items-center">
                <a href="main.html">Home</a>
                <a href="index1.html">Schemes</a>
                <a href="education.html">Education</a>
                <a href="savings.html">Savings</a>
                <a href="about.html">About Us</a>
                <a href="dashboard.html">Dashboard</a>
              </nav>
              <div class="d-flex align-items-center gap-3">
                <div id="google_translate_element" class="translate-btn"></div>
                <div class="menu-toggle d-md-none" onclick="toggleMenu()">
                  <span></span>
                  <span></span>
                  <span></span>
                </div>
              </div>
            </header>

            <h1>Scheme Analytics Dashboard</h1>
            <div class="chart">{fig_age.to_html(full_html=False)}</div>
            <div class="chart">{fig_community.to_html(full_html=False)}</div>

            <script>
                function toggleMenu() {{
                    document.getElementById('navMenu').classList.toggle('show');
                }}
            </script>
        </body>
        </html>
        """)

    # Return the generated dashboard.html
    return send_from_directory(BASE_DIR, "dashboard.html")



@app.route('/assets/<path:filename>')
def serve_assets(filename):
    return send_from_directory(os.path.join(BASE_DIR, 'assets'), filename)

if __name__ == '__main__':
    webbrowser.open("http://127.0.0.1:5000")
    app.run(debug=True)