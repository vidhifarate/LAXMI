from flask import Flask, request, jsonify, send_from_directory
import pandas as pd
import numpy as np
import re
import os
import webbrowser

# --- Setup ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__, static_folder=None)  # serving files explicitly

# --- Load Excel ---
df = pd.DataFrame()
try:
    df = pd.read_excel(os.path.join(BASE_DIR, 'women_scfinal.xlsx'), sheet_name='women_sc(1)')  # Adjust sheet name if needed
except Exception as e:
    print(f"[WARN] Could not load Excel dataset: {e}")
    df = pd.DataFrame(columns=['Scheme Name', 'Eligibility Criteria', 'Benefits', 'Geographical Applicability'])

# --- Helper functions ---
def extract_age_range(text):
    if pd.isna(text):
        return pd.Series([np.nan, np.nan])
    min_age, max_age = np.nan, np.nan
    match_range = re.search(r'(\d+)[\s\-–to]{1,4}(\d+)', text)
    if match_range:
        return pd.Series([int(match_range.group(1)), int(match_range.group(2))])
    match_min = re.search(r'aged? (\d+)\+?', text, re.IGNORECASE)
    if not match_min:
        match_min = re.search(r'age (\d+)[\s]*(and above|or more|\+)', text, re.IGNORECASE)
    if match_min:
        min_age, max_age = int(match_min.group(1)), 100
    match_max = re.search(r'up to (\d+)', text, re.IGNORECASE)
    if match_max:
        max_age = int(match_max.group(1))
    return pd.Series([min_age, max_age])

def extract_communities(text):
    if pd.isna(text):
        return 'All'
    communities = []
    for c in ['SC', 'ST', 'BPL', 'OBC', 'General', 'Minority', 'Women', 'All India']:
        if re.search(r'\b' + re.escape(c) + r'\b', text, re.IGNORECASE):
            communities.append(c)
    return '|'.join(communities) if communities else 'All'

def contains_word(text, words):
    if pd.isna(text):
        return False
    return any(re.search(r'\b' + re.escape(w) + r'\b', text, re.IGNORECASE) for w in words)

def extract_income_max(text):
    if pd.isna(text):
        return np.nan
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

# --- Preprocess ---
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

# --- Purpose keywords ---
purpose_keywords = {
    "Education (scholarships)": ["scholarship", "education", "tuition", "grant", "fellowship", "school", "college", "study"],
    "Housing/hostels": ["housing", "hostel", "accommodation", "rent", "home", "stay"],
    "Research grants": ["research", "scientist", "project funding", "study grant"],
    "Financial assistance": ["loan", "credit", "microfinance", "financial assistance", "subsidy"],
    "Healthcare": ["health", "medical", "hospital", "treatment", "insurance"],
    "Skill development": ["skill", "training", "workshop", "capacity building"],
    "Entrepreneurship": ["business", "entrepreneur", "startup", "self-employment"]
}

# --- Map form data to profile ---
def form_to_user_profile(source_dict):
    def present(key):
        v = source_dict.get(key)
        if v is None: return False
        if isinstance(v, bool): return v
        if isinstance(v, list): return v
        return v

    age_val = source_dict.get('age') or ''
    try:
        age = int(age_val) if age_val != '' else 0
    except:
        age = 0

    profile = {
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
        'pregnant_or_lactating': (source_dict.get('pregnant') == 'Yes') or (source_dict.get('pregnant') is True),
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
    return profile

# --- Eligibility check ---
def is_eligible(user, scheme):
    try:
        if np.isnan(scheme['age_min']) and np.isnan(scheme['age_max']):
            return False
        if not (np.isnan(scheme['age_min']) or user['age'] >= scheme['age_min']): return False
        if not (np.isnan(scheme['age_max']) or user['age'] <= scheme['age_max']): return False

        geo_val = str(scheme.get('Geographical Applicability', '')).lower()
        if "all india" not in geo_val and user['state'].lower() not in geo_val: return False

        user_comm = user['community'].strip().lower()
        comms = [c.strip().lower() for c in str(scheme.get('community','')).split('|')] if isinstance(scheme.get('community'), str) else []
        if comms and 'all' not in comms and user_comm not in comms: return False

        if str(scheme.get('gender', 'Female')).lower() != 'female': return False

        income_order = ['<1L', '1-2.5L', '2.5-5L', '5-8L', '8L+']
        user_income_idx = income_order.index(user['annualIncome']) if user['annualIncome'] in income_order else -1
        if pd.notna(scheme.get('income_max')):
            scheme_income_idx = income_order.index(scheme['income_max']) if scheme['income_max'] in income_order else -1
            if (user_income_idx == -1 or scheme_income_idx == -1 or user_income_idx > scheme_income_idx):
                return False

        tags = [
            ('widow', 'widow'), ('divorcee', 'divorcee'),
            ('disabled', 'disabled'), ('singleGirlChild', 'singleGirlChild'),
            ('exServiceman', 'exServiceman'), ('bpl', 'bpl'),
            ('pregnant_or_lactating', 'pregnant')
        ]
        for user_key, scheme_key in tags:
            if scheme.get(scheme_key) and not user.get(user_key, False): return False

        return True
    except:
        return False

# --- Recommend schemes with full details ---
def recommend_schemes(user_profile, schemes_df):
    matched = []
    if schemes_df.empty:
        return matched
    for _, scheme in schemes_df.iterrows():
        if is_eligible(user_profile, scheme):
            benefits_text = str(scheme.get('Benefits', '')).lower()
            matches = []
            for purpose in user_profile.get('purpose', []):
                keywords = purpose_keywords.get(purpose, [])
                if any(kw.lower() in benefits_text for kw in keywords):
                    matches.append(purpose)

            if matches:
                full_details_html = f"""
                    <strong>Scheme Name:</strong> {scheme.get('Scheme Name', '')}<br>
                    <strong>Ministry/Department:</strong> {scheme.get('Ministry Department', '')}<br>
                    <strong>Objective:</strong> {scheme.get('Objective', '')}<br>
                    <strong>Target Beneficiary:</strong> {scheme.get('Target Beneficiary', '')}<br>
                    <strong>Eligibility:</strong> {scheme.get('Eligibility Criteria', '')}<br>
                    <strong>Exclusions:</strong> {scheme.get('Exclusions', '')}<br>
                    <strong>Benefits:</strong> {scheme.get('Benefits', '')}<br>
                    <strong>Geographical Applicability:</strong> {scheme.get('Geographical Applicability', '')}<br>
                    <strong>Application Process:</strong> {scheme.get('Application Process', '')}<br>
                    <strong>Application Steps:</strong> {scheme.get('Application Steps', '')}<br>
                    <strong>Required Documents:</strong> {scheme.get('Required Documents', '')}<br>
                    <strong>Benefit Amount:</strong> {scheme.get('Benefit Amount', '')}<br>
                    <strong>Official Website:</strong> <a href="{scheme.get('Official Website', '#')}" target="_blank" rel="noopener">{scheme.get('Official Website', '')}</a>
                """

                matched.append({
                    'name': scheme.get('Scheme Name', 'No Name'),
                    'description': (scheme.get('Benefits', '')[:150] + '...') if len(str(scheme.get('Benefits', ''))) > 150 else scheme.get('Benefits', ''),
                    'fullDetails': full_details_html
                })
    return matched

# --- Routes ---
@app.route('/')
def home():
    return send_from_directory(BASE_DIR, "main.html")

@app.route('/recommend', methods=['POST'])
def recommend():
    data = request.get_json(force=True)
    user_profile = form_to_user_profile(data)
    top_schemes = recommend_schemes(user_profile, df)
    return jsonify(top_schemes)

if __name__ == '__main__':
    # Optional: Open browser automatically
    webbrowser.open("http://127.0.0.1:5000")
    app.run(debug=True)