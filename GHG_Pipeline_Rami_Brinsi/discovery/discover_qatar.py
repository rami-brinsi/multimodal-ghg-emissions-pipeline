# USER CONFIGURATION — Windows CMD (run from repository root)
# set "GHG_INPUT=C:\path\to\companies.xlsx"
# set "GHG_OUTPUT=runs/qatar/verified_websites.csv"
# set "GHG_COMPANY_COLUMN=company"
# set "GOOGLE_API_KEY=YOUR_GOOGLE_API_KEY"
# set "GOOGLE_CSE_ID=YOUR_SEARCH_ENGINE_ID"

"""Private internship implementation. Configure environment variables before execution."""
import requests
import pandas as pd
import time
import os
import json
import re
from urllib.parse import urlparse
from datetime import datetime

# --- CONFIGURATION (QATAR) ---
API_KEY = os.environ['GOOGLE_API_KEY']
CX = os.environ['GOOGLE_CSE_ID']
EXCEL_PATH = os.environ["GHG_INPUT"]  # Path to your input workbook

BASE_DIR = os.path.dirname(os.path.abspath(os.environ.get("GHG_OUTPUT", os.path.join(os.path.dirname(EXCEL_PATH), "verified_websites.csv"))))
os.makedirs(BASE_DIR, exist_ok=True)
OUTPUT_CSV = os.environ.get("GHG_OUTPUT", os.path.join(BASE_DIR, "verified_websites.csv"))
PROGRESS_FILE = os.path.join(BASE_DIR, "search_progress_qatar.json")

# Paramètres ajustés
PAUSE_BETWEEN_QUERIES = 0.8
PAUSE_BETWEEN_COMPANIES = 0.3
MAX_RESULTS_PER_QUERY = 3

# Vérifications initiales
assert API_KEY.strip(), "Veuillez renseigner API_KEY"
assert CX.strip(), "Veuillez renseigner CX"
if not os.path.exists(EXCEL_PATH):
    print(f"⚠️ Erreur : Fichier Excel introuvable à l'adresse : {EXCEL_PATH}")
    exit()

# --- FONCTIONS UTILITAIRES ---
def clean_company_name(name):
    name = str(name).strip()
    if name.lower() in ("nan", "null", "", "n/a"):
        return ""
    # Suffixes spécifiques au Qatar : W.L.L (With Limited Liability), Q.P.S.C (Public Shareholding), etc.
    name = re.sub(
        r'\b(W\.?L\.?L\.?|Q\.?P\.?S\.?C\.?|Q\.?S\.?C\.?|LLC|L\.L\.C|Co\.?|Company|Corp\.?|Group|Holding|Ltd|Inc|ش\.م\.ق\.|ش\.ذ\.م\.م\.|شركة|المحدودة|ذ\.م\.م)\.?\b',
        '',
        name,
        flags=re.IGNORECASE
    )
    name = re.sub(r'\s*\(.*?\)\s*', ' ', name)
    return re.sub(r'\s+', ' ', name).strip()

def extract_domain(url):
    try:
        return urlparse(url).netloc.lower().replace("www.", "")
    except Exception:
        return None

def is_irrelevant_domain(domain):
    if not domain:
        return True
    irrelevant_patterns = [
        'linkedin.com', 'facebook.com', 'twitter.com', 'instagram.com',
        'youtube.com', 'wikipedia.org', 'glassdoor.com', 'indeed.com',
        'bloomberg.com', 'reuters.com', 'crunchbase.com', 'yahoo.com',
        'google.com', 'bayt.com', 'gulf-times.com', 'thepeninsulaqatar.com', 
        'qatarliving.com', 'marhaba.qa', 'yellowpages.qa'
    ]
    return any(pattern in domain for pattern in irrelevant_patterns)

def verify_and_clean_url(url, timeout=10):
    if not url or not url.startswith(('http://', 'https://')):
        return None
    try:
        clean_url = url.split('?')[0].split('#')[0].rstrip('/')
        headers = {"User-Agent": "Mozilla/5.0 (compatible; ProVerdyBot/1.0)"}
        # On tente un GET car certains sites Qatari bloquent le HEAD
        response = requests.get(clean_url, headers=headers, allow_redirects=True, timeout=timeout)
        if response.status_code in (200, 301, 302):
            return clean_url
    except Exception:
        pass
    return None

def generate_predicted_urls(company_name):
    # Nettoyage pour format URL (pas d'espaces, que de l'alphanumérique)
    base = re.sub(r'[^a-zA-Z0-9]', '', company_name.lower())
    if not base:
        return []
    candidates = [
        f"https://www.{base}.qa",
        f"https://{base}.qa",
        f"https://www.{base}.com.qa",
        f"https://{base}.com.qa",
        f"https://www.{base}.com",
        f"https://{base}.com"
    ]
    return candidates

def google_cse_search(query, api_key, cx, num=3, max_retries=3):
    endpoint = "https://www.googleapis.com/customsearch/v1"
    params = {
        "key": api_key,
        "cx": cx,
        "q": query,
        "num": num,
        "gl": "qa",               # Région : Qatar
        "lr": "lang_ar|lang_en"   # Langues : arabe ou anglais
    }
    for attempt in range(max_retries):
        try:
            response = requests.get(endpoint, params=params, timeout=30)
            if response.status_code == 429:
                wait_time = min((attempt + 1) * 15, 60)
                print(f"    Limite de débit atteinte. Attente de {wait_time} s...")
                time.sleep(wait_time)
                continue
            elif response.status_code == 403:
                print("    Quota Google API dépassé.")
                return {"items": [], "quota_exceeded": True}
            response.raise_for_status()
            return response.json()
        except Exception as e:
            if attempt == max_retries - 1:
                return {"items": []}
            time.sleep(5)
    return {"items": []}

def save_progress(processed, total):
    with open(PROGRESS_FILE, 'w', encoding='utf-8') as f:
        json.dump({
            "processed_count": processed,
            "total_count": total,
            "last_updated": datetime.now().isoformat()
        }, f)

def load_progress(total):
    if os.path.exists(PROGRESS_FILE):
        try:
            with open(PROGRESS_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                if data.get("total_count") == total:
                    return data.get("processed_count", 0)
        except Exception:
            pass
    return 0

# --- CHARGEMENT DES DONNÉES ---
print("Chargement des entreprises (Qatar)...")
df = pd.read_excel(EXCEL_PATH, engine="openpyxl")
column_name = os.environ.get("GHG_COMPANY_COLUMN", "company")

if column_name not in df.columns:
    # Essaye de trouver une colonne similaire si le nom exact n'existe pas
    possible_cols = [c for c in df.columns if "nom" in c.lower() or "company" in c.lower()]
    if possible_cols:
        column_name = possible_cols[0]
    else:
        raise ValueError(f"Colonne '{column_name}' introuvable.")

raw_names = df[column_name].dropna().astype(str).str.strip()
raw_names = raw_names[raw_names != "nan"]
companies = raw_names.drop_duplicates().tolist()
total_companies = len(companies)

start_index = load_progress(total_companies)
current_batch = companies[start_index:]

# --- CHARGEMENT DES RÉSULTATS EXISTANTS ---
results = []
if os.path.exists(OUTPUT_CSV):
    try:
        results = pd.read_csv(OUTPUT_CSV, dtype=str).to_dict('records')
    except:
        pass

# --- BOUCLE PRINCIPALE ---
quota_exceeded = False
for i, company in enumerate(current_batch):
    current_position = start_index + i + 1
    print(f"[{current_position}/{total_companies}] {company}")

    cleaned_name = clean_company_name(company)
    if not cleaned_name:
        results.append({"company": company, "website_url": None, "url_verified": False, "domain": None, "processed_date": datetime.now().strftime("%Y-%m-%d")})
        continue

    best_url = None

    # 1. Prédiction (.qa)
    for candidate_url in generate_predicted_urls(cleaned_name):
        verified_url = verify_and_clean_url(candidate_url)
        if verified_url:
            best_url = verified_url
            print(f"  ✅ Prediction: {best_url}")
            break

    # 2. Google Search (Qatar)
    if not best_url and not quota_exceeded:
        search_result = google_cse_search(cleaned_name, API_KEY, CX)
        if search_result.get("quota_exceeded"):
            quota_exceeded = True
        else:
            for item in search_result.get("items", []):
                url = item.get("link")
                domain = extract_domain(url)
                if url and not is_irrelevant_domain(domain):
                    verified_url = verify_and_clean_url(url)
                    if verified_url:
                        best_url = verified_url
                        print(f"  🔍 Google: {best_url}")
                        break
        time.sleep(PAUSE_BETWEEN_QUERIES)

    results.append({
        "company": company,
        "website_url": best_url,
        "url_verified": best_url is not None,
        "domain": extract_domain(best_url) if best_url else None,
        "processed_date": datetime.now().strftime("%Y-%m-%d")
    })

    if (i + 1) % 10 == 0 or quota_exceeded:
        pd.DataFrame(results).to_csv(OUTPUT_CSV, index=False, encoding='utf-8')
        save_progress(current_position, total_companies)
    
    if quota_exceeded:
        print("🛑 Quota API atteint.")
        break
    time.sleep(PAUSE_BETWEEN_COMPANIES)

# --- FIN ---
pd.DataFrame(results).to_csv(OUTPUT_CSV, index=False, encoding='utf-8')
print(f"\nTerminé. Résultats dans : {OUTPUT_CSV}")