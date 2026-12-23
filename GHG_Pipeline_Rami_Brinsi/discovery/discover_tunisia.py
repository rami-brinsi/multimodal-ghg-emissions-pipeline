# USER CONFIGURATION — Windows CMD (run from repository root)
# set "GHG_INPUT=C:\path\to\companies.xlsx"
# set "GHG_OUTPUT=runs/tunisia/verified_websites.csv"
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

# --- CONFIGURATION (TUNISIE) ---
API_KEY = os.environ['GOOGLE_API_KEY']
CX = os.environ['GOOGLE_CSE_ID']
EXCEL_PATH = os.environ["GHG_INPUT"]  # Path to your input workbook

BASE_DIR = os.path.dirname(os.path.abspath(os.environ.get("GHG_OUTPUT", os.path.join(os.path.dirname(EXCEL_PATH), "verified_websites.csv"))))
os.makedirs(BASE_DIR, exist_ok=True)
OUTPUT_CSV = os.environ.get("GHG_OUTPUT", os.path.join(BASE_DIR, "verified_websites.csv"))

# Paramètres
PAUSE_BETWEEN_QUERIES = 0.8
MAX_RESULTS_PER_QUERY = 3

# --- FONCTIONS UTILITAIRES ---
def clean_company_name(name):
    name = str(name).strip()
    if name.lower() in ("nan", "null", "", "n/a"):
        return ""
    # Suffixes spécifiques à la Tunisie
    name = re.sub(
        r'\b(SARL|SUARL|S\.A\.R\.L|S\.U\.A\.R\.L|SA|S\.A|STE|SOCIETE|ETS|Groupement|Corp\.?|Group|Holding|Ltd|Inc|ش\.م\.م|ش\.ف\.و|شركة|المحدودة)\.?\b',
        '', name, flags=re.IGNORECASE
    )
    name = re.sub(r'\s*\(.*?\)\s*', ' ', name)
    return re.sub(r'\s+', ' ', name).strip()

def extract_domain(url):
    try:
        return urlparse(str(url)).netloc.lower().replace("www.", "")
    except:
        return None

def is_irrelevant_domain(domain):
    if not domain:
        return True
    irrelevant_patterns = [
        'linkedin.com', 'facebook.com', 'twitter.com', 'instagram.com',
        'pagesjaunes.com.tn', 'annuaire.tn', 'kompass.com', 'manta.com',
        'viamichelin', 'tripadvisor', 'booking.com', 'espacemanager.com',
        'ilboursa.com', 'tunisievendeur.tn', 'tayara.tn', 'yellowpages'
    ]
    return any(pattern in domain for pattern in irrelevant_patterns)

def verify_and_clean_url(url, timeout=10):
    if not url or not isinstance(url, str) or not url.startswith(('http://', 'https://')):
        return None
    try:
        clean_url = url.split('?')[0].split('#')[0].rstrip('/')
        headers = {"User-Agent": "Mozilla/5.0 (compatible; ProVerdyBot/1.0)"}
        response = requests.get(clean_url, headers=headers, allow_redirects=True, timeout=timeout)
        if response.status_code in (200, 301, 302):
            return clean_url
    except:
        pass
    return None

def google_cse_search(query, api_key, cx):
    endpoint = "https://www.googleapis.com/customsearch/v1"
    params = {"key": api_key, "cx": cx, "q": query, "num": 3, "gl": "tn", "lr": "lang_fr|lang_ar"}
    try:
        response = requests.get(endpoint, params=params, timeout=20)
        if response.status_code == 403: return {"quota_exceeded": True}
        return response.json()
    except:
        return {}

# --- CHARGEMENT ET LOGIQUE DE REPRISE ---
print("🚀 Analyse du fichier Excel et reprise du travail...")
if not os.path.exists(EXCEL_PATH):
    print(f"❌ Erreur : Le fichier {EXCEL_PATH} est introuvable.")
    exit()

df_source = pd.read_excel(EXCEL_PATH, engine="openpyxl")

# Identification des colonnes
col_name = os.environ.get("GHG_COMPANY_COLUMN") or next((c for c in df_source.columns if any(k in c.lower() for k in ["nom", "company", "raison"])), None)
col_url = "website_url"

if not col_name:
    raise ValueError("Colonne 'Nom' introuvable dans le fichier Excel.")

# Vérifier ce qui a déjà été fait
processed_companies = set()
if os.path.exists(OUTPUT_CSV):
    try:
        df_existing = pd.read_csv(OUTPUT_CSV)
        if "company" in df_existing.columns:
            processed_companies = set(df_existing["company"].dropna().astype(str).tolist())
            print(f"⏭️  {len(processed_companies)} entreprises déjà traitées. Elles seront ignorées.")
    except Exception as e:
        print(f"⚠️  Impossible de lire le fichier de progression : {e}")

# Liste des entreprises à traiter (celles qui ne sont pas dans processed_companies)
all_companies = df_source[col_name].dropna().unique().tolist()
companies_to_search = [c for c in all_companies if str(c) not in processed_companies]

print(f"🔍 {len(companies_to_search)} entreprises restant à rechercher.")

# --- BOUCLE DE RECHERCHE ---
quota_exceeded = False

for i, company in enumerate(companies_to_search):
    print(f"[{i+1}/{len(companies_to_search)}] Traitement : {company}")
    
    cleaned_name = clean_company_name(company)
    best_url = None
    
    # 1. Prédiction .tn
    base = re.sub(r'[^a-zA-Z0-9]', '', cleaned_name.lower())
    if base:
        for ext in [".tn", ".com.tn", ".com"]:
            test_url = f"https://www.{base}{ext}"
            verified = verify_and_clean_url(test_url)
            if verified:
                best_url = verified
                print(f"   ✨ Trouvé (Prédiction): {best_url}")
                break
    
    # 2. Google Search
    if not best_url and not quota_exceeded:
        data = google_cse_search(cleaned_name, API_KEY, CX)
        if data.get("quota_exceeded"):
            quota_exceeded = True
            print("⚠️  Quota API Google atteint pour aujourd'hui.")
        else:
            for item in data.get("items", []):
                link = item.get("link")
                if not is_irrelevant_domain(extract_domain(link)):
                    verified = verify_and_clean_url(link)
                    if verified:
                        best_url = verified
                        print(f"   🔍 Trouvé (Google TN): {best_url}")
                        break
        time.sleep(PAUSE_BETWEEN_QUERIES)

    # --- SAUVEGARDE IMMÉDIATE ---
    # On crée une ligne pour le CSV
    new_row = pd.DataFrame([{
        "company": company,
        col_url: best_url,
        "processed_date": datetime.now().strftime("%Y-%m-%d")
    }])
    
    # Mode 'a' (append) : on ajoute à la fin du fichier sans écraser
    file_exists = os.path.isfile(OUTPUT_CSV)
    new_row.to_csv(OUTPUT_CSV, mode='a', index=False, header=not file_exists, encoding='utf-8')

print(f"\n✅ Session terminée. Résultats sauvegardés dans : {OUTPUT_CSV}")