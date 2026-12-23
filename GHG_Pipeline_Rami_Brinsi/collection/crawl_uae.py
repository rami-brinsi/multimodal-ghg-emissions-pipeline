# USER CONFIGURATION — Windows CMD
# set "GHG_INPUT=data/uae/verified_websites.csv"
# set "GHG_OUTPUT_DIR=runs/uae"
# No API token required for this crawler. Review site terms before crawling.

"""Private internship implementation. Configure environment variables before execution."""
import os
import json
import time
import re
import requests
import urllib3
import hashlib
from urllib.parse import urljoin, urlparse, urldefrag
import pandas as pd
from bs4 import BeautifulSoup

# Désactivation des alertes SSL
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- CONFIGURATION DES CHEMINS (CORRIGÉS SELON VOS FICHIERS) ---
BASE_PATH = os.environ.get("GHG_OUTPUT_DIR", "runs/uae")
os.makedirs(BASE_PATH, exist_ok=True)
PATH_INPUT = os.environ["GHG_INPUT"]
PATH_OUTPUT_DIR = os.path.join(BASE_PATH, 'reports')
PATH_BILAN_XLSX = os.path.join(BASE_PATH, 'collection_summary.xlsx')
PATH_PROGRESS_JSON = os.path.join(BASE_PATH, 'checkpoint.json')

# --- LIMITES STRICTES ---
MAX_TIME_PER_COMPANY = 60    # 1 minute max par entreprise
MAX_PAGES_PER_COMPANY = 20   # 20 pages max par entreprise
PAGE_TIMEOUT = 5             # 5 secondes max par page
YEARS_TARGETED = ['2023', '2024', '2025']

KEYWORDS_SUSTAINABILITY = ['sustainability', 'esg', 'csr', 'impact', 'report', 'environmental']
IGNORED_EXT = ('.jpg', '.jpeg', '.png', '.gif', '.zip', '.mp4', '.css', '.js', '.svg', '.docx', '.xlsx')

# Créer le dossier pour les PDF s'il n'existe pas
if not os.path.exists(PATH_OUTPUT_DIR):
    os.makedirs(PATH_OUTPUT_DIR)

class UAEProVerdyScraper:
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36'})
        self.processed_companies = set()
        self.downloaded_hashes = set()
        self.bilan = []
        self._preload_data()

    def _preload_data(self):
        # 1. Charger les hashes des fichiers existants (PAS DE DOUBLONS)
        for f in os.listdir(PATH_OUTPUT_DIR):
            if f.lower().endswith('.pdf'):
                try:
                    with open(os.path.join(PATH_OUTPUT_DIR, f), "rb") as file:
                        self.downloaded_hashes.add(hashlib.md5(file.read()).hexdigest())
                except: continue
        # 2. Charger la progression (NE PAS REFAIRE CE QUI EST FAIT)
        if os.path.exists(PATH_PROGRESS_JSON):
            try:
                with open(PATH_PROGRESS_JSON, 'r', encoding='utf-8') as f:
                    self.processed_companies = set(json.load(f).get("completed", []))
            except: pass

    def download_pdf(self, url, company, year):
        try:
            r = self.session.get(url, timeout=PAGE_TIMEOUT, verify=True)
            if r.status_code == 200:
                h = hashlib.md5(r.content).hexdigest()
                if h in self.downloaded_hashes: return "EXIST"
                
                clean_name = re.sub(r'[^\w\s-]', '', company).strip().replace(' ', '_')
                fname = f"{clean_name}_{year}_{h[:5]}.pdf"
                with open(os.path.join(PATH_OUTPUT_DIR, fname), 'wb') as f:
                    f.write(r.content)
                self.downloaded_hashes.add(h)
                return "DONE"
        except: pass
        return "FAIL"

    def run(self):
        if not os.path.exists(PATH_INPUT):
            print(f"❌ FICHIER INTROUVABLE: {PATH_INPUT}"); return

        companies = pd.read_csv(PATH_INPUT).dropna(subset=['website_url']).to_dict('records')

        for idx, row in enumerate(companies):
            name, base_url = str(row['company']).strip(), str(row['website_url']).strip()
            if name in self.processed_companies: continue

            print(f"\n🏢 [{idx+1}/{len(companies)}] {name}")
            visited, queue = set(), [base_url]
            years_found = set()
            start_t = time.time()

            while queue and len(visited) < MAX_PAGES_PER_COMPANY:
                # Limite 1 minute
                if (time.time() - start_t) > MAX_TIME_PER_COMPANY: break
                
                # Succès (quitter si 23/24/25 trouvés)
                if all(y in years_found for y in YEARS_TARGETED): break

                url = queue.pop(0)
                url, _ = urldefrag(url)
                if url in visited or any(url.lower().endswith(ext) for ext in IGNORED_EXT): continue

                visited.add(url)
                print(f"   [{len(visited)}] {url[:50]}...")

                try:
                    # Timeout strict 5s
                    resp = self.session.get(url, timeout=PAGE_TIMEOUT, verify=True)
                    soup = BeautifulSoup(resp.text, 'html.parser')

                    for a in soup.find_all('a', href=True):
                        f_url = urljoin(url, a['href'])
                        txt = (a.get_text() + " " + f_url).lower()

                        if f_url.lower().endswith('.pdf'):
                            year = next((y for y in YEARS_TARGETED if y in txt), None)
                            if year and any(kw in txt for kw in KEYWORDS_SUSTAINABILITY):
                                res = self.download_pdf(f_url, name, year)
                                if res in ["DONE", "EXIST"]: 
                                    years_found.add(year)
                                    if res == "DONE": print(f"      ✅ Trouvé : {year}")

                        elif urlparse(f_url).netloc == urlparse(base_url).netloc:
                            if any(kw in txt for kw in KEYWORDS_SUSTAINABILITY + ['report']):
                                if f_url not in visited and f_url not in queue:
                                    queue.append(f_url)
                except: continue

            # Fin de l'entreprise
            self.processed_companies.add(name)
            self.bilan.append({"Entreprise": name, "Rapports": len(years_found), "Pages": len(visited)})
            pd.DataFrame(self.bilan).to_excel(PATH_BILAN_XLSX, index=False)
            with open(PATH_PROGRESS_JSON, 'w', encoding='utf-8') as f:
                json.dump({"completed": list(self.processed_companies)}, f)

        print("\n✅ Travail terminé.")

if __name__ == "__main__":
    UAEProVerdyScraper().run()