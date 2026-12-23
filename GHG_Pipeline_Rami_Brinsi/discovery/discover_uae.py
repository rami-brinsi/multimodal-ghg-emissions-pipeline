# USER CONFIGURATION — Windows CMD (run from repository root)
# set "GHG_INPUT=C:\path\to\companies.xlsx"
# set "GHG_OUTPUT=runs/uae/verified_websites.csv"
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

# --- CONFIGURATION (UAE) ---
API_KEY = os.environ['GOOGLE_API_KEY']
CX = os.environ['GOOGLE_CSE_ID']
EXCEL_PATH = os.environ["GHG_INPUT"]  # Path to your input workbook

BASE_DIR = os.path.dirname(os.path.abspath(os.environ.get("GHG_OUTPUT", os.path.join(os.path.dirname(EXCEL_PATH), "verified_websites.csv"))))
os.makedirs(BASE_DIR, exist_ok=True)
OUTPUT_CSV = os.environ.get("GHG_OUTPUT", os.path.join(BASE_DIR, "verified_websites.csv"))
PROGRESS_FILE = os.path.join(BASE_DIR, "search_progress_uae.json")

# Paramètres ajustés
PAUSE_BETWEEN_QUERIES = 0.8
PAUSE_BETWEEN_COMPANIES = 0.3
MAX_RESULTS_PER_QUERY = 3

# Vérifications initiales
assert API_KEY.strip(), "Veuillez renseigner API_KEY"
assert CX.strip(), "Veuillez renseigner CX"
assert os.path.exists(EXCEL_PATH), f"Fichier Excel introuvable : {EXCEL_PATH}"

# --- FONCTIONS UTILITAIRES ---
def clean_company_name(name):
    name = str(name).strip()
    if name.lower() in ("nan", "null", "", "n/a"):
        return ""
    # Supprime les termes génériques fréquents dans les noms d'entreprises UAE
    name = re.sub(
        r'\b(PJSC|PSC|LLC|L\.L\.C|Co\.?|Company|Corp\.?|Group|Holding|Ltd|Inc|ش\.م\.ب\.|ش\.م\.م\.|شركة|المحدودة|ذ\.م\.م)\.?\b',
        '',
        name,
        flags=re.IGNORECASE
    )
    # Supprime les parenthèses et leur contenu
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
        'google.com', 'maps.google.com', 'bayt.com', 'gulfnews.com',
        'khaleejtimes.com', 'thenational.ae', 'zawya.com', 'ameinfo.com'
    ]
    return any(pattern in domain for pattern in irrelevant_patterns)

def verify_and_clean_url(url, timeout=10):
    if not url or not url.startswith(('http://', 'https://')):
        return None
    try:
        clean_url = url.split('?')[0].split('#')[0].rstrip('/')
        headers = {"User-Agent": "Mozilla/5.0 (compatible; ProVerdyBot/1.0)"}
        response = requests.head(clean_url, headers=headers, allow_redirects=True, timeout=timeout)
        if response.status_code in (200, 301, 302, 403):  # 403 = accès refusé mais site existe
            return clean_url
    except Exception:
        pass
    return None

def generate_predicted_urls(company_name):
    base = re.sub(r'[^a-zA-Z0-9]', '', company_name.lower())
    if not base:
        return []
    candidates = [
        f"https://www.{base}.ae",
        f"https://{base}.ae",
        f"https://www.{base}.com.ae",
        f"https://{base}.com.ae",
        f"https://www.{base}.co.ae",
        f"https://{base}.co.ae",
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
        "gl": "ae",               # Région : Émirats Arabes Unis
        "lr": "lang_ar|lang_en"   # Langues : arabe ou anglais
    }
    for attempt in range(max_retries):
        try:
            response = requests.get(endpoint, params=params, timeout=30)
            if response.status_code == 429:
                wait_time = min((attempt + 1) * 15, 60)
                print(f"    Limite de débit atteinte. Attente de {wait_time} secondes...")
                time.sleep(wait_time)
                continue
            elif response.status_code == 403:
                print("    Quota quotidien de l'API Google dépassé. Arrêt du traitement.")
                return {"items": [], "quota_exceeded": True}
            response.raise_for_status()
            return response.json()
        except Exception as e:
            if attempt == max_retries - 1:
                print(f"    Échec définitif de la requête : {e}")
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
print("Chargement des entreprises depuis le fichier Excel (UAE)...")
df = pd.read_excel(EXCEL_PATH, engine="openpyxl")
column_name = os.environ.get("GHG_COMPANY_COLUMN", "company")
if column_name not in df.columns:
    raise ValueError(f"Colonne attendue '{column_name}' absente. Colonnes trouvées : {list(df.columns)}")

raw_names = df[column_name].dropna().astype(str).str.strip()
raw_names = raw_names[raw_names != "nan"]
companies = raw_names.drop_duplicates().tolist()
total_companies = len(companies)
print(f"{total_companies} entreprises uniques chargées.")

# --- REPRISE EN CAS D'INTERRUPTION ---
start_index = load_progress(total_companies)
if start_index >= total_companies:
    print("Toutes les entreprises ont déjà été traitées.")
    exit()

current_batch = companies[start_index:]
end_index = total_companies
print(f"Traitement des entreprises {start_index + 1} à {end_index} sur {total_companies}")

# --- CHARGEMENT DES RÉSULTATS EXISTANTS ---
results = []
if os.path.exists(OUTPUT_CSV):
    try:
        existing_data = pd.read_csv(OUTPUT_CSV, dtype=str)
        results = existing_data.to_dict('records')
        print(f"{len(results)} résultats existants chargés.")
    except Exception as e:
        print(f"Impossible de charger les résultats existants : {e}")

# --- BOUCLE PRINCIPALE ---
quota_exceeded = False
for i, company in enumerate(current_batch):
    current_position = start_index + i + 1
    print(f"\n[{current_position}/{total_companies}] {company}")

    cleaned_name = clean_company_name(company)
    if not cleaned_name:
        results.append({
            "company": company,
            "website_url": None,
            "url_verified": False,
            "domain": None,
            "processed_date": datetime.now().strftime("%Y-%m-%d")
        })
        continue

    best_url = None

    # 1. Prédiction basée sur les domaines UAE (.ae, .com.ae, etc.)
    for candidate_url in generate_predicted_urls(cleaned_name):
        verified_url = verify_and_clean_url(candidate_url)
        if verified_url:
            best_url = verified_url
            print(f"  URL trouvée par prédiction : {best_url}")
            break

    # 2. Si pas trouvé → recherche Google avec le nom exact (sans guillemets supplémentaires)
    if not best_url:
        search_queries = [
            cleaned_name  # Souvent, le premier résultat Google pour le nom brut est le site officiel
        ]
        for query in search_queries:
            if quota_exceeded:
                break
            search_result = google_cse_search(query, API_KEY, CX, num=MAX_RESULTS_PER_QUERY)
            if search_result.get("quota_exceeded"):
                quota_exceeded = True
                break
            for item in search_result.get("items", []):
                url = item.get("link")
                domain = extract_domain(url)
                if url and not is_irrelevant_domain(domain):
                    verified_url = verify_and_clean_url(url)
                    if verified_url:
                        best_url = verified_url
                        print(f"   URL trouvée via Google CSE : {best_url}")
                        break
            if best_url:
                break
            time.sleep(PAUSE_BETWEEN_QUERIES)

    domain = extract_domain(best_url) if best_url else None
    results.append({
        "company": company,
        "website_url": best_url,
        "url_verified": best_url is not None,
        "domain": domain,
        "processed_date": datetime.now().strftime("%Y-%m-%d")
    })

    # Sauvegarde périodique
    if (i + 1) % 10 == 0 or quota_exceeded:
        pd.DataFrame(results).to_csv(OUTPUT_CSV, index=False, encoding='utf-8')
        save_progress(start_index + i + 1, total_companies)
        print(f"  💾 Sauvegarde partielle effectuée ({i + 1}/{len(current_batch)})")

    if quota_exceeded:
        break
    time.sleep(PAUSE_BETWEEN_COMPANIES)

# --- SAUVEGARDE FINALE ---
pd.DataFrame(results).to_csv(OUTPUT_CSV, index=False, encoding='utf-8')
final_processed = start_index + len(current_batch)
save_progress(final_processed, total_companies)

# --- RÉSUMÉ ---
recent_results = results[-len(current_batch):]
successful_count = sum(1 for r in recent_results if r["website_url"])
print(f"\n--- RÉSUMÉ DE L'EXÉCUTION (UAE) ---")
print(f"Entreprises traitées : {len(current_batch)}")
print(f"URLs valides trouvées : {successful_count} ({successful_count / len(current_batch) * 100:.1f}%)")
print(f"Fichier de sortie : {OUTPUT_CSV}")

if final_processed >= total_companies:
    if os.path.exists(PROGRESS_FILE):
        os.remove(PROGRESS_FILE)
    print("\n✅ Traitement terminé avec succès pour toute la liste des UAE.")
else:
    print(f"\n⚠️ Traitement partiel. Relance le script pour continuer.")