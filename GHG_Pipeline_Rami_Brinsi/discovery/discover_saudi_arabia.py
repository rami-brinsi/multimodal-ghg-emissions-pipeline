# USER CONFIGURATION — Windows CMD (run from repository root)
# set "GHG_INPUT=C:\path\to\companies.xlsx"
# set "GHG_OUTPUT=runs/saudi_arabia/verified_websites.csv"
# set "GHG_COMPANY_COLUMN=company"
# This Saudi discovery script predicts domains; no API key required.

"""Private internship implementation. Configure environment variables before execution."""
import pandas as pd
import requests
import time
import os
import re
from urllib.parse import urlparse
from datetime import datetime

# --- CONFIGURATION ---
EXCEL_PATH = os.environ["GHG_INPUT"]  # Path to your input workbook
BASE_DIR = os.path.dirname(os.path.abspath(os.environ.get("GHG_OUTPUT", os.path.join(os.path.dirname(EXCEL_PATH), "verified_websites.csv"))))
os.makedirs(BASE_DIR, exist_ok=True)
OUTPUT_CSV = os.environ.get("GHG_OUTPUT", os.path.join(BASE_DIR, "verified_websites.csv"))

# Paramètres
PAUSE_BETWEEN_CHECKS = 0.25

# --- FONCTIONS ---
def clean_company_name(name):
    name = str(name).strip()
    if name.lower() in ("nan", "null", ""):
        return ""
    name = re.sub(r'\b(Co\.?|Company|Corp\.?|Group|Holding|LLC|Ltd|Inc|شركة|ش\.م\.ب\.|ش\.م\.م\.)\.?\b', '', name, flags=re.IGNORECASE)
    name = re.sub(r'\s*\(.*?\)\s*', ' ', name)
    return re.sub(r'\s+', ' ', name).strip()

def generate_candidate_urls(name):
    base = re.sub(r'[^a-zA-Z0-9]', '', name.lower())
    if not base:
        return []
    return [
        f"https://www.{base}.sa",
        f"https://{base}.sa",
        f"https://www.{base}.com.sa",
        f"https://{base}.com.sa",
        f"https://www.{base}.com",
        f"https://{base}.com"
    ]

def is_valid_official_site(url):
    if not url or not url.startswith(('http://', 'https://')):
        return False
    try:
        headers = {"User-Agent": "Mozilla/5.0 (compatible; ProVerdy Data Collection; +https://proverdy.com)"}
        response = requests.head(url, headers=headers, allow_redirects=True, timeout=8)
        return response.status_code in (200, 301, 302, 403)
    except Exception:
        return False

# --- CHARGEMENT DES DONNÉES ---
print("🚀 ProVerdy — Collecte des sites officiels (Arabie Saoudite) — Démarrage propre")
df = pd.read_excel(EXCEL_PATH, engine="openpyxl")
column_name = os.environ.get("GHG_COMPANY_COLUMN", "company")
if column_name not in df.columns:
    raise ValueError(f"Colonne '{column_name}' introuvable. Colonnes : {list(df.columns)}")

companies = df[column_name].dropna().astype(str).str.strip()
companies = companies[companies != "nan"].drop_duplicates().tolist()
total = len(companies)
print(f"✅ {total} entreprises uniques chargées.")

# --- SUPPRESSION DE TOUT FICHIER EXISTANT (démarrage propre) ---
if os.path.exists(OUTPUT_CSV):
    os.remove(OUTPUT_CSV)
    print("🗑️  Ancien fichier de sortie supprimé — nouveau traitement.")

# --- BOUCLE PRINCIPALE ---
results = []
print(f"⏳ Traitement en cours...")

for i, company in enumerate(companies):
    pos = i + 1
    print(f"[{pos}/{total}] {company}")

    clean_name = clean_company_name(company)
    if not clean_name:
        results.append({
            "company": company,
            "website_url": None,
            "url_verified": False,
            "domain": None,
            "note": "Nom invalide",
            "processed_date": datetime.now().strftime("%Y-%m-%d")
        })
        continue

    found_url = None
    for url in generate_candidate_urls(clean_name):
        if is_valid_official_site(url):
            found_url = url
            print(f"  ✅ Trouvé : {url}")
            break
        time.sleep(0.05)

    domain = urlparse(found_url).netloc.lower() if found_url else None
    note = "" if found_url else "À vérifier manuellement"

    results.append({
        "company": company,
        "website_url": found_url,
        "url_verified": found_url is not None,
        "domain": domain,
        "note": note,
        "processed_date": datetime.now().strftime("%Y-%m-%d")
    })

    # Sauvegarde périodique (toutes les 10 entreprises)
    if (i + 1) % 10 == 0:
        pd.DataFrame(results).to_csv(OUTPUT_CSV, index=False, encoding='utf-8')
        print(f"  💾 Sauvegarde partielle ({i + 1}/{total})")

    time.sleep(PAUSE_BETWEEN_CHECKS)

# --- SAUVEGARDE FINALE ---
pd.DataFrame(results).to_csv(OUTPUT_CSV, index=False, encoding='utf-8')

# --- RÉSUMÉ ---
df_res = pd.DataFrame(results)
manual_count = (df_res["note"] == "À vérifier manuellement").sum()
success_count = df_res["url_verified"].sum()
success_rate = (success_count / len(df_res)) * 100

print(f"\n{'='*60}")
print(f"✅ COLLECTE TERMINÉE — DÉMARRAGE FRAIS")
print(f"• Total entreprises : {total}")
print(f"• Sites trouvés : {success_count} ({success_rate:.1f}%)")
print(f"• À vérifier manuellement : {manual_count}")
print(f"• Fichier de sortie : {OUTPUT_CSV}")
print(f"\n📌 Prochaine étape :")
print(f"   Ouvrir le CSV → filtrer 'note = À vérifier manuellement'")
print(f"   → compléter les URLs manquantes")
print(f"{'='*60}")