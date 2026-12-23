# USER CONFIGURATION — Windows CMD
# set "GHG_INPUT=data/tunisia/verified_websites.csv"
# set "GHG_OUTPUT_DIR=runs/tunisia"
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

# Désactivation des alertes SSL (important pour certains sites gouvernementaux/corporatifs)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- CONFIGURATION DES CHEMINS (ADAPTÉS POUR LA TUNISIE) ---
BASE_PATH = os.environ.get("GHG_OUTPUT_DIR", "runs/tunisia")
os.makedirs(BASE_PATH, exist_ok=True)
PATH_INPUT = os.environ["GHG_INPUT"]
PATH_OUTPUT_DIR = os.path.join(BASE_PATH, 'reports')
PATH_BILAN_XLSX = os.path.join(BASE_PATH, 'collection_summary.xlsx')
PATH_PROGRESS_JSON = os.path.join(BASE_PATH, 'checkpoint.json')

# --- LIMITES STRICTES ---
MAX_TIME_PER_COMPANY = 60    # 1 minute max par entreprise
MAX_PAGES_PER_COMPANY = 25   # Configuration maintenue
PAGE_TIMEOUT = 7             # Configuration maintenue
YEARS_TARGETED = ['2023', '2024', '2025']

# Mots-clés enrichis pour le contexte de la Tunisie (Français + Anglais)
KEYWORDS_SUSTAINABILITY = [
    # Anglais
    'sustainability', 'esg', 'csr', 'impact', 'report', 
    'environmental', 'governance', 'social',
    # Français (Deuxième langue en Tunisie)
    'rse', 'durable', 'societale', 'environnemental', 'rapport', 
    'gouvernance', 'impact', 'developpement'
]
IGNORED_EXT = ('.jpg', '.jpeg', '.png', '.gif', '.zip', '.mp4', '.css', '.js', '.svg', '.docx', '.xlsx')

# Création du dossier de sortie
if not os.path.exists(PATH_OUTPUT_DIR):
    os.makedirs(PATH_OUTPUT_DIR)

class TunisiaProVerdyScraper: # Renommé pour la Tunisie
    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36',
            'Accept-Language': 'fr-FR,fr;q=0.9,en-US;q=0.8,en;q=0.7' # Ajout de la priorité au français
        })
        self.processed_companies = set()
        self.downloaded_hashes = set()
        self.bilan = []
        self._preload_data()

    def _preload_data(self):
        # 1. Charger les hashes des fichiers existants pour éviter les doublons physiques
        if os.path.exists(PATH_OUTPUT_DIR):
            for f in os.listdir(PATH_OUTPUT_DIR):
                if f.lower().endswith('.pdf'):
                    try:
                        with open(os.path.join(PATH_OUTPUT_DIR, f), "rb") as file:
                            self.downloaded_hashes.add(hashlib.md5(file.read()).hexdigest())
                    except: continue
        
        # 2. Charger la progression JSON
        if os.path.exists(PATH_PROGRESS_JSON):
            try:
                with open(PATH_PROGRESS_JSON, 'r', encoding='utf-8') as f:
                    self.processed_companies = set(json.load(f).get("completed", []))
            except: pass

    def download_pdf(self, url, company, year):
        try:
            r = self.session.get(url, timeout=PAGE_TIMEOUT, verify=True, stream=True)
            if r.status_code == 200:
                content = r.content
                h = hashlib.md5(content).hexdigest()
                if h in self.downloaded_hashes: return "EXIST"
                
                # Nettoyage du nom de fichier
                clean_name = re.sub(r'[^\w\s-]', '', company).strip().replace(' ', '_')
                fname = f"Tunisie_{clean_name}_{year}_{h[:5]}.pdf" # Préfixe Tunisie
                
                with open(os.path.join(PATH_OUTPUT_DIR, fname), 'wb') as f:
                    f.write(content)
                self.downloaded_hashes.add(h)
                return "DONE"
        except: pass
        return "FAIL"

    def run(self):
        if not os.path.exists(PATH_INPUT):
            print(f"❌ FICHIER D'ENTRÉE INTROUVABLE: {PATH_INPUT}"); return

        try:
            companies = pd.read_csv(PATH_INPUT).dropna(subset=['website_url']).to_dict('records')
        except Exception as e:
            print(f"❌ Erreur lors de la lecture du CSV: {e}"); return

        for idx, row in enumerate(companies):
            name = str(row.get('company', row.get('Company Name', 'Unknown'))).strip()
            base_url = str(row['website_url']).strip()
            
            if name in self.processed_companies: continue

            print(f"\n🇹🇳 [{idx+1}/{len(companies)}] Exploration : {name}")
            visited, queue = set(), [base_url]
            years_found = set()
            start_t = time.time()

            while queue and len(visited) < MAX_PAGES_PER_COMPANY:
                # Limite de temps par entreprise
                if (time.time() - start_t) > MAX_TIME_PER_COMPANY: break
                
                # Arrêt si tous les rapports visés sont trouvés
                if all(y in years_found for y in YEARS_TARGETED): break

                url = queue.pop(0)
                url, _ = urldefrag(url)
                
                if url in visited or any(url.lower().endswith(ext) for ext in IGNORED_EXT): continue

                visited.add(url)
                print(f"   [Page {len(visited)}] {url[:60]}...")

                try:
                    resp = self.session.get(url, timeout=PAGE_TIMEOUT, verify=True)
                    if resp.status_code != 200: continue
                    
                    soup = BeautifulSoup(resp.text, 'html.parser')

                    for a in soup.find_all('a', href=True):
                        f_url = urljoin(url, a['href'])
                        link_text = a.get_text().lower()
                        full_context = (link_text + " " + f_url.lower())

                        # Cas 1 : Lien direct vers un PDF
                        if f_url.lower().endswith('.pdf'):
                            year = next((y for y in YEARS_TARGETED if y in full_context), None)
                            if year and any(kw in full_context for kw in KEYWORDS_SUSTAINABILITY):
                                res = self.download_pdf(f_url, name, year)
                                if res in ["DONE", "EXIST"]: 
                                    years_found.add(year)
                                    if res == "DONE": print(f"      ✅ Rapport trouvé ({year})")

                        # Cas 2 : Navigation interne (investisseurs, RSE, developpement durable)
                        elif urlparse(f_url).netloc == urlparse(base_url).netloc:
                            # Ajout de 'financement' et 'publications' souvent utilisés en Tunisie
                            nav_keywords = KEYWORDS_SUSTAINABILITY + ['investor', 'governance', 'investisseur', 'finance', 'publications']
                            if any(kw in full_context for kw in nav_keywords):
                                if f_url not in visited and f_url not in queue:
                                    queue.append(f_url)
                except: continue

            # Finalisation pour l'entreprise en cours
            self.processed_companies.add(name)
            self.bilan.append({
                "Entreprise": name, 
                "Rapports_Trouves": list(years_found), 
                "Nb_Pages_Visitees": len(visited),
                "Statut": "Complet"
            })
            
            # Sauvegarde temps réel de la progression
            pd.DataFrame(self.bilan).to_excel(PATH_BILAN_XLSX, index=False)
            with open(PATH_PROGRESS_JSON, 'w', encoding='utf-8') as f:
                json.dump({"completed": list(self.processed_companies)}, f)

        print(f"\n✅ Mission Tunisie terminée. Rapports sauvegardés dans : {PATH_OUTPUT_DIR}")

if __name__ == "__main__":
    TunisiaProVerdyScraper().run()