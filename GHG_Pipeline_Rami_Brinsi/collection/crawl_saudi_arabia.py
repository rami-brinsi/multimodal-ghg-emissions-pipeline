# USER CONFIGURATION — Windows CMD
# set "GHG_INPUT=data/saudi_arabia/verified_websites.xlsx"
# set "GHG_OUTPUT_DIR=runs/saudi_arabia"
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

# --- CONFIGURATION DES CHEMINS ---
BASE_PATH = os.environ.get("GHG_OUTPUT_DIR", "runs/saudi_arabia")
os.makedirs(BASE_PATH, exist_ok=True)
PATH_INPUT = os.environ["GHG_INPUT"]
PATH_OUTPUT_DIR = os.path.join(BASE_PATH, 'reports')
PATH_BILAN_XLSX = os.path.join(BASE_PATH, 'collection_summary.xlsx')
PATH_PROGRESS_JSON = os.path.join(BASE_PATH, 'checkpoint.json')

# --- LIMITES ---
MAX_TIME_PER_COMPANY = 60 
MAX_PAGES_PER_COMPANY = 25
PAGE_TIMEOUT = 8
YEARS_TARGETED = ['2023', '2024', '2025']

# Mots-clés adaptés au marché Saoudien
KEYWORDS_SUSTAINABILITY = [
    'sustainability', 'esg', 'csr', 'impact', 'report', 'environmental', 
    'governance', 'social', 'annual', 'vision 2030', 'استدامة', 'تقرير'
]
IGNORED_EXT = ('.jpg', '.jpeg', '.png', '.gif', '.zip', '.mp4', '.css', '.js', '.svg', '.docx', '.xlsx')

if not os.path.exists(PATH_OUTPUT_DIR):
    os.makedirs(PATH_OUTPUT_DIR)

class SaudiProVerdyScraper:
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/120.0.0.0 Safari/537.36'
        })
        self.processed_companies = set()
        self.existing_files = set() 
        self.bilan = []
        self._preload_data()

    def _preload_data(self):
        # 1. Charger les noms de fichiers déjà présents pour éviter les doublons
        if os.path.exists(PATH_OUTPUT_DIR):
            self.existing_files = {f.lower() for f in os.listdir(PATH_OUTPUT_DIR) if f.lower().endswith('.pdf')}
        
        # 2. Charger la progression
        if os.path.exists(PATH_PROGRESS_JSON):
            try:
                with open(PATH_PROGRESS_JSON, 'r', encoding='utf-8') as f:
                    self.processed_companies = set(json.load(f).get("completed", []))
            except: pass

    def download_pdf(self, url, company, year):
        # Format du nom de fichier : KSA_Nom_Annee.pdf
        clean_name = re.sub(r'[^\w\s-]', '', company).strip().replace(' ', '_')
        target_filename = f"KSA_{clean_name}_{year}.pdf".lower()

        # SI LE FICHIER EXISTE DEJA -> ON IGNORE
        if target_filename in self.existing_files:
            return "EXIST"

        try:
            r = self.session.get(url, timeout=PAGE_TIMEOUT, verify=True)
            if r.status_code == 200:
                with open(os.path.join(PATH_OUTPUT_DIR, target_filename), 'wb') as f:
                    f.write(r.content)
                self.existing_files.add(target_filename)
                return "DONE"
        except: pass
        return "FAIL"

    def run(self):
        if not os.path.exists(PATH_INPUT):
            print(f"❌ FICHIER EXCEL INTROUVABLE: {PATH_INPUT}"); return

        # Lecture du fichier Excel Saudi
        df = pd.read_excel(PATH_INPUT)
        col_company = next((c for c in df.columns if 'company' in c.lower()), df.columns[0])
        col_url = next((c for c in df.columns if 'url' in c.lower()), df.columns[1])
        
        companies = df.dropna(subset=[col_url]).to_dict('records')

        for idx, row in enumerate(companies):
            name = str(row[col_company]).strip()
            base_url = str(row[col_url]).strip()
            if not base_url.startswith('http'): base_url = 'https://' + base_url
            
            if name in self.processed_companies: continue

            print(f"\n🏢 [{idx+1}/{len(companies)}] {name}")
            visited, queue = set(), [base_url]
            years_found = set()
            start_t = time.time()

            while queue and len(visited) < MAX_PAGES_PER_COMPANY:
                if (time.time() - start_t) > MAX_TIME_PER_COMPANY: break
                if all(y in years_found for y in YEARS_TARGETED): break

                url = queue.pop(0)
                url, _ = urldefrag(url)
                if url in visited or any(url.lower().endswith(ext) for ext in IGNORED_EXT): continue

                visited.add(url)
                print(f"   [{len(visited)}] {url[:50]}...")

                try:
                    resp = self.session.get(url, timeout=PAGE_TIMEOUT, verify=True)
                    soup = BeautifulSoup(resp.text, 'html.parser')

                    for a in soup.find_all('a', href=True):
                        f_url = urljoin(url, a['href'])
                        txt_context = (a.get_text() + " " + f_url).lower()

                        if f_url.lower().endswith('.pdf'):
                            year = next((y for y in YEARS_TARGETED if y in txt_context), None)
                            if year and any(kw in txt_context for kw in KEYWORDS_SUSTAINABILITY):
                                res = self.download_pdf(f_url, name, year)
                                if res == "DONE":
                                    print(f"      ✅ Trouvé : {year}")
                                    years_found.add(year)
                                elif res == "EXIST":
                                    # Déjà présent, on l'ajoute juste aux stats
                                    years_found.add(year)

                        elif urlparse(f_url).netloc == urlparse(base_url).netloc:
                            if any(kw in txt_context for kw in KEYWORDS_SUSTAINABILITY + ['investor', 'report']):
                                if f_url not in visited and f_url not in queue:
                                    queue.append(f_url)
                except: continue

            # Fin de l'entreprise : Sauvegarde
            self.processed_companies.add(name)
            self.bilan.append({"Entreprise": name, "Rapports": len(years_found), "Pages": len(visited)})
            pd.DataFrame(self.bilan).to_excel(PATH_BILAN_XLSX, index=False)
            with open(PATH_PROGRESS_JSON, 'w', encoding='utf-8') as f:
                json.dump({"completed": list(self.processed_companies)}, f)

        print("\n✅ Travail terminé pour l'Arabie Saoudite.")

if __name__ == "__main__":
    SaudiProVerdyScraper().run()