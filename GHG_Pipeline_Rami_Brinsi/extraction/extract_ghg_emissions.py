# USER CONFIGURATION — Windows CMD
# set "OPENROUTER_API_KEY=YOUR_OPENROUTER_API_KEY"
# set "GHG_INPUT=runs/qatar/reports"
# set "GHG_OUTPUT=runs/qatar/emissions.xlsx"
# set "TESSERACT_CMD=C:\path\to\tesseract.exe"
# set "VISION_MODEL=YOUR_GEMINI_MODEL_ID"
# set "REVIEW_MODEL=YOUR_CLAUDE_MODEL_ID"
# set "GHG_MAX_TOKENS=4096"

"""Private internship implementation. Configure environment variables before execution."""
import os
import fitz
import pytesseract
import pandas as pd
import json
import base64
import re
import math
from openai import OpenAI

# ==========================================
# 1. CONFIGURATION
# ==========================================
OPENROUTER_API_KEY = os.environ['OPENROUTER_API_KEY']
PATH_TESSERACT = os.environ.get("TESSERACT_CMD", "tesseract")
RAPPORT_DIR = os.environ["GHG_INPUT"]
OUTPUT_FILE = os.environ.get("GHG_OUTPUT", "emissions.xlsx")
os.makedirs(os.path.dirname(os.path.abspath(OUTPUT_FILE)), exist_ok=True)

# AJOUT DE MOTS-CLÉS ARABES (Niveau 1, 2, 3, émissions, gaz)
KEYWORDS = ["scope 1", "scope 2", "scope 3", "emissions", "ghg", "iso", "نطاق", "انبعاثات", "كربون"]
THRESHOLD = 4

pytesseract.pytesseract.tesseract_cmd = PATH_TESSERACT
client = OpenAI(base_url="https://openrouter.ai/api/v1", api_key=OPENROUTER_API_KEY)

# Liste standard des secteurs
LISTE_SECTEURS = [
    "Agriculture, forestry and fishing", "Mining and quarrying", "Manufacturing",
    "Electricity, gas, steam and air conditioning supply", 
    "Water supply; sewerage, waste management and remediation activities",
    "Construction", "Wholesale and retail trade; repair of motor vehicles and motorcycles",
    "Transportation and storage", "Accommodation and food service activities",
    "Information and communication", "Financial and insurance activities",
    "Real estate activities", "Professional, scientific and technical activities",
    "Administrative and support service activities",
    "Public administration and defence; compulsory social security",
    "Education", "Human health and social work activities",
    "Arts, entertainment and recreation", "Other service activities",
    "Activities of households as employers", "Activities of extraterritorial organizations and bodies"
]

# ==========================================
# 2. FONCTIONS D'IDENTIFICATION (IA)
# ==========================================

def extraire_nom_entreprise(filename):
    """Appel à l'IA pour isoler le nom propre de l'entreprise avant traitement."""
    prompt = f"""
    Tu es un assistant administratif. Ta tâche est d'extraire uniquement le NOM PROPRE de l'entreprise à partir d'un nom de fichier.
    Supprime les extensions (.pdf), les dates (2022, 2023), et les mots génériques (Rapport, Annuel, Sustainability, ESG, Impact, pjs).
    
    NOM DE FICHIER : {filename}
    
    RÉPONDS UNIQUEMENT LE NOM DE L'ENTREPRISE EN MAJUSCULES.
    """
    try:
        response = client.chat.completions.create(
            model=os.environ.get("VISION_MODEL", "google/gemini-2.0-flash-001"),
            max_tokens=int(os.environ.get("GHG_MAX_TOKENS", "4096")),
            messages=[{"role": "user", "content": prompt}],
            temperature=0.0,
            timeout=30
        )
        return response.choices[0].message.content.strip().upper()
    except:
        # Fallback simple en cas d'erreur API
        nom = os.path.splitext(filename)[0]
        return nom.replace('_', ' ').replace('-', ' ').upper().strip()

def determiner_secteur_ia(entreprise_name, filename):
    """Appel à Claude pour classer l'entreprise dans la nomenclature standard."""
    prompt = f"""
    Basé sur le nom de l'entreprise '{entreprise_name}' et le nom du fichier '{filename}', 
    choisis le secteur le plus approprié dans cette liste unique :
    {', '.join(LISTE_SECTEURS)}
    
    RÉPONDS UNIQUEMENT LE NOM DU SECTEUR.
    """
    try:
        response = client.chat.completions.create(
            model=os.environ.get("REVIEW_MODEL", "anthropic/claude-3.5-sonnet"),
            max_tokens=int(os.environ.get("GHG_MAX_TOKENS", "4096")),
            messages=[{"role": "user", "content": prompt}],
            temperature=0.0,
            timeout=30
        )
        return response.choices[0].message.content.strip()
    except:
        return "Other service activities"

# ==========================================
# 3. FONCTIONS DE CALCUL ET IA (SUPPORT ARABE & MULTI-ANNÉES)
# ==========================================

def clean_num(val):
    if val is None or val == "" or str(val).lower() in ["n/a", "none", "nan", "inconnu"]:
        return None
    try:
        if isinstance(val, (int, float)): return float(val)
        return float(str(val).replace(',', '').replace(' ', '').strip())
    except:
        return None

def double_check_ia(img_b64, initial_results):
    """Deuxième passage avec Claude 3.5 Sonnet pour valider les approximations."""
    prompt = f"""
    Tu es un auditeur de contrôle qualité. Un premier modèle a extrait ces données ESG d'un graphique/tableau :
    {json.dumps(initial_results)}

    Vérifie l'image jointe. Si les chiffres te semblent erronés (mauvaise lecture d'échelle ou de virgule), corrige-les.
    Si les chiffres sont corrects, renvoie-les tels quels.
    
    RÉPONDS UNIQUEMENT AU FORMAT JSON (une liste d'objets).
    """
    try:
        response = client.chat.completions.create(
            model=os.environ.get("REVIEW_MODEL", "anthropic/claude-3.5-sonnet"),
            max_tokens=int(os.environ.get("GHG_MAX_TOKENS", "4096")),
            messages=[{"role": "user", "content": [
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{img_b64}"}}
            ]}],
            temperature=0.0,
            timeout=60
        )
        res_text = response.choices[0].message.content.strip()
        res_text = re.sub(r'```json|```', '', res_text).strip()
        return json.loads(res_text)
    except:
        return initial_results

def call_ai(img_b64, page_idx):
    """Prompt adapté pour l'arabe avec obligation d'extraire tout l'historique."""
    prompt = f"""
    CONTEXTE : Expert audit ESG ProVerdy. 
    NOTE IMPORTANTE : La page peut être en ARABE, FRANÇAIS ou ANGLAIS.
    OBJECTIF : Extraire les données de GES de la page {page_idx}.

    RÈGLES CRITIQUES :
    1. MULTILINGUE : Si le texte est en Arabe, traduis les valeurs textuelles (Pays, Méthodologie) en Français.
    2. VÉRITÉ & APPROXIMATION : N'extrais que ce qui est écrit. 
        EXCEPTION : Si les chiffres des Scope 1, 2 ou 3 ne sont pas écrits mais présentés graphiquement, fais une APPROXIMATION RIGOUROUSE. Marque "Oui" en Estimation.
    3. MULTI-ANNÉES OBLIGATOIRE : Si un graphique ou tableau montre plusieurs années (ex: 2022, 2023, 2024), tu DOIS générer un objet JSON distinct pour CHAQUE année visible.
    4. UNITÉS : Capture l'unité exacte (ex: kg CO2e).
    5. VIDE SI ABSENT : Si une donnée n'est pas trouvée, laisse impérativement la valeur VIDE (chaine vide ""). Interdiction formelle d'écrire 'N/A', 'Inconnu', '0' ou toute autre valeur par défaut pour combler un vide.
    Si la valeur d'un Scope (1, 2 ou 3) n'est pas trouvée, laisse la valeur VIDE (chaine vide ""). NE METS JAMAIS '0'.

    RÉPONDS UNIQUEMENT AU FORMAT JSON SUIVANT :
    [
      {{
        "Pays": "",
        "Annee": "",
        "Unite": "",
        "Total GES": "",
        "Scope 1": "",
        "Scope 2": "",
        "Scope 3": "",
        "Estimation": "Oui/Non",
        "Methodologie": ""
      }}
    ]
    Si aucune donnée, réponds : []
    """
    try:
        response = client.chat.completions.create(
            model=os.environ.get("VISION_MODEL", "google/gemini-2.0-flash-001"),
            max_tokens=int(os.environ.get("GHG_MAX_TOKENS", "4096")),
            messages=[{"role": "user", "content": [
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{img_b64}"}}
            ]}],
            temperature=0.0,
            timeout=60
        )
        
        res_text = response.choices[0].message.content.strip()
        res_text = re.sub(r'```json|```', '', res_text).strip()
        
        results = json.loads(res_text)
        # --- DOUBLE VÉRIFICATION SI ESTIMATION DÉTECTÉE ---
        if any(r.get("Estimation") == "Oui" for r in results):
            print(f"  |-- [!] Estimation détectée. Lancement de la Double Vérification (Claude 3.5)...")
            results = double_check_ia(img_b64, results)
        return results
    except:
        return []

# ==========================================
# 4. TRAITEMENT EN TEMPS RÉEL (REPRISE + COMPTEUR + CONDITION ARRÊT)
# ==========================================

database = {}
last_file_processed = None

if os.path.exists(OUTPUT_FILE):
    try:
        df_old = pd.read_excel(OUTPUT_FILE)
        if not df_old.empty and "Fichier Source" in df_old.columns:
            # On identifie le dernier fichier source traité
            last_file_processed = str(df_old.iloc[-1]['Fichier Source']).strip()
            
            # On recharge la database existante
            for _, r in df_old.iterrows():
                database[(r['Entreprise'], str(r['Annee']))] = r.to_dict()
        print(f"--- REPRISE : Dernier fichier traité trouvé -> {last_file_processed} ---")
    except: pass

print("\n" + "="*60)
print("--- DEMARRAGE DE L'EXTRACTION UNIVERSELLE PROVERDY ---")
print("="*60)

if not os.path.exists(RAPPORT_DIR):
    print(f"ERREUR : Dossier introuvable : {RAPPORT_DIR}")
else:
    # On trie les fichiers pour assurer un ordre de reprise cohérent
    files = sorted([f for f in os.listdir(RAPPORT_DIR) if f.lower().endswith(".pdf")])
    total_f = len(files)

    # Si on a un fichier de référence, on skip jusqu'à lui
    skip_until_reached = True if last_file_processed else False

    for idx_f, filename in enumerate(files, start=1):
        
        if skip_until_reached:
            if filename == last_file_processed:
                print(f"[{idx_f}/{total_f}] [MATCH] Point de reprise trouvé : {filename}. On démarre au suivant.")
                skip_until_reached = False
            else:
                print(f"[{idx_f}/{total_f}] [SKIP] Déjà traité : {filename}", end="\r")
            continue

        entreprise_name = extraire_nom_entreprise(filename)
        print(f"\n[{idx_f}/{total_f}] [ENTREPRISE] : {entreprise_name}")
        
        count_for_this_file = 0
        secteur_determine = None
        
        try:
            doc = fitz.open(os.path.join(RAPPORT_DIR, filename))
            
            # --- PREMIER PASSAGE : FILTRE PAR MOTS-CLÉS ---
            for page_idx in range(len(doc)):
                if count_for_this_file >= 3: break 
                
                page = doc[page_idx]
                text = page.get_text().lower()
                
                if sum(1 for k in KEYWORDS if k in text) >= THRESHOLD:
                    print(f"  |-- Page cible détectée (Filtre) : {page_idx + 1}")
                    pix = page.get_pixmap(matrix=fitz.Matrix(3, 3))
                    img_b64 = base64.b64encode(pix.tobytes("jpg")).decode('utf-8')
                    
                    results = call_ai(img_b64, page_idx + 1)
                    if results:
                        # On détermine le secteur UNIQUEMENT si on trouve des données
                        if secteur_determine is None:
                            secteur_determine = determiner_secteur_ia(entreprise_name, filename)
                            
                        for row in results:
                            year = str(row.get("Annee"))
                            if not year or year in ["N/A", "None"]: continue
                            row["Entreprise"] = entreprise_name
                            row["Secteur"] = secteur_determine
                            row["Page Source"] = str(page_idx + 1)
                            row["Fichier Source"] = filename
                            
                            if (entreprise_name, year) not in database:
                                database[(entreprise_name, year)] = row
                                count_for_this_file += 1

            # --- CONDITION : VISION TOTALE UNIQUEMENT SI 0 TROUVÉ ---
            if count_for_this_file == 0:
                print(f"  |-- [!] Aucun résultat via filtre. Activation Vision Totale...")
                for page_idx in range(len(doc)):
                    if count_for_this_file >= 3: break 
                    
                    print(f"  |   -> Analyse Page {page_idx + 1}/{len(doc)}...", end="\r")
                    page = doc[page_idx]
                    pix = page.get_pixmap(matrix=fitz.Matrix(3, 3))
                    img_b64 = base64.b64encode(pix.tobytes("jpg")).decode('utf-8')
                    results = call_ai(img_b64, page_idx + 1)
                    if results:
                        if secteur_determine is None:
                            secteur_determine = determiner_secteur_ia(entreprise_name, filename)
                            
                        for row in results:
                            year = str(row.get("Annee"))
                            if not year or year in ["N/A", "None"]: continue
                            row["Entreprise"] = entreprise_name
                            row["Secteur"] = secteur_determine
                            row["Page Source"] = f"{page_idx + 1} (Vision)"
                            row["Fichier Source"] = filename
                            
                            if (entreprise_name, year) not in database:
                                database[(entreprise_name, year)] = row
                                count_for_this_file += 1
            
            if count_for_this_file > 0:
                print(f"\n  |-- [STOP] Dossier terminé : {count_for_this_file} années trouvées.")
            
            doc.close()
            # Sauvegarde après chaque fichier pour ne rien perdre
            pd.DataFrame(list(database.values())).to_excel(OUTPUT_FILE, index=False)

        except Exception as e:
            print(f"  |-- Erreur : {e}")

# ==========================================
# 5. EXPORT FINAL
# ==========================================

if database:
    final_data_list = []
    for key, row in database.items():
        s1 = clean_num(row.get("Scope 1"))
        s2 = clean_num(row.get("Scope 2"))
        s3 = clean_num(row.get("Scope 3"))
        total_extrait = clean_num(row.get("Total GES"))
        
        row["Scope 1"] = s1
        row["Scope 2"] = s2
        row["Scope 3"] = s3
        
        somme = (s1 or 0) + (s2 or 0) + (s3 or 0)
        row["Verification"] = "Correct"
        
        if (not total_extrait or abs((total_extrait or 0) - somme) > (somme * 0.01)) and somme > 0:
            row["Total GES"] = somme
            row["Verification"] = "Somme recalculee"
        else:
            row["Total GES"] = total_extrait

        final_data_list.append(row)

    df = pd.DataFrame(final_data_list)
    df = df.dropna(subset=["Total GES", "Scope 1", "Scope 2", "Scope 3"], how='all')
    cols_order = ["Entreprise", "Pays", "Secteur", "Annee", "Unite", "Total GES", "Scope 1", "Scope 2", "Scope 3", "Verification", "Estimation", "Methodologie", "Page Source", "Fichier Source"]
    df[[c for c in cols_order if c in df.columns]].to_excel(OUTPUT_FILE, index=False)
    print(f"\n--- TERMINE : Livrable prêt ---")