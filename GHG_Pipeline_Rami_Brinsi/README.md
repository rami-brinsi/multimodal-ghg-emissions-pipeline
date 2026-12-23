# Multimodal GHG emissions extraction pipeline

Private review edition — ProVerdy internship. Obtain written permission before public distribution. Three modules: corporate website discovery, report collection, multimodal GHG extraction. Four country workflows. Historical outputs are not validated ground truth. Original PDF sustainability reports are intentionally omitted; the internship report is included as PDF.

## Windows CMD setup
```cmd
py -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
set "GOOGLE_API_KEY=YOUR_GOOGLE_API_KEY"
set "GOOGLE_CSE_ID=YOUR_SEARCH_ENGINE_ID"
set "OPENROUTER_API_KEY=YOUR_OPENROUTER_API_KEY"
```
Install Tesseract separately with English and Arabic language packs. Set TESSERACT_CMD if not on PATH. `.env.example` is a reference, not automatically loaded. Never commit real keys. Every script begins with its own CMD configuration examples.

## Discovery
Provide your own XLSX company list with a `company` column (or set GHG_COMPANY_COLUMN to your column name). Original starting workbooks were not supplied. Saudi discovery uses domain prediction without Google credentials. Review candidate URLs manually before crawling; HTTP success does not prove ownership.

### Tunisia
```cmd
set "GHG_INPUT=C:\path\to\tunisia_companies.xlsx"
set "GHG_COMPANY_COLUMN=company"
set "GHG_OUTPUT=runs/tunisia/verified_websites.csv"
python discovery/discover_tunisia.py
set "GHG_INPUT=data/tunisia/verified_websites.csv"
set "GHG_OUTPUT_DIR=runs/tunisia"
python collection/crawl_tunisia.py
set "GHG_INPUT=runs/tunisia/reports"
set "GHG_OUTPUT=runs/tunisia/emissions.xlsx"
python extraction/extract_ghg_emissions.py
```
The crawler command uses the supplied historical website list; replace it with your reviewed discovery output if desired. Saudi crawler requires XLSX, so convert newly generated CSV to XLSX first. Use a fresh run directory to avoid mixing checkpoints or overwriting outputs.

### Saudi Arabia
```cmd
set "GHG_INPUT=C:\path\to\saudi_arabia_companies.xlsx"
set "GHG_COMPANY_COLUMN=company"
set "GHG_OUTPUT=runs/saudi_arabia/verified_websites.csv"
python discovery/discover_saudi_arabia.py
set "GHG_INPUT=data/saudi_arabia/verified_websites.xlsx"
set "GHG_OUTPUT_DIR=runs/saudi_arabia"
python collection/crawl_saudi_arabia.py
set "GHG_INPUT=runs/saudi_arabia/reports"
set "GHG_OUTPUT=runs/saudi_arabia/emissions.xlsx"
python extraction/extract_ghg_emissions.py
```
The crawler command uses the supplied historical website list; replace it with your reviewed discovery output if desired. Saudi crawler requires XLSX, so convert newly generated CSV to XLSX first. Use a fresh run directory to avoid mixing checkpoints or overwriting outputs.

### Qatar
```cmd
set "GHG_INPUT=C:\path\to\qatar_companies.xlsx"
set "GHG_COMPANY_COLUMN=company"
set "GHG_OUTPUT=runs/qatar/verified_websites.csv"
python discovery/discover_qatar.py
set "GHG_INPUT=data/qatar/verified_websites.csv"
set "GHG_OUTPUT_DIR=runs/qatar"
python collection/crawl_qatar.py
set "GHG_INPUT=runs/qatar/reports"
set "GHG_OUTPUT=runs/qatar/emissions.xlsx"
python extraction/extract_ghg_emissions.py
```
The crawler command uses the supplied historical website list; replace it with your reviewed discovery output if desired. Saudi crawler requires XLSX, so convert newly generated CSV to XLSX first. Use a fresh run directory to avoid mixing checkpoints or overwriting outputs.

### Uae
```cmd
set "GHG_INPUT=C:\path\to\uae_companies.xlsx"
set "GHG_COMPANY_COLUMN=company"
set "GHG_OUTPUT=runs/uae/verified_websites.csv"
python discovery/discover_uae.py
set "GHG_INPUT=data/uae/verified_websites.csv"
set "GHG_OUTPUT_DIR=runs/uae"
python collection/crawl_uae.py
set "GHG_INPUT=runs/uae/reports"
set "GHG_OUTPUT=runs/uae/emissions.xlsx"
python extraction/extract_ghg_emissions.py
```
The crawler command uses the supplied historical website list; replace it with your reviewed discovery output if desired. Saudi crawler requires XLSX, so convert newly generated CSV to XLSX first. Use a fresh run directory to avoid mixing checkpoints or overwriting outputs.

## Extraction settings
Set VISION_MODEL and REVIEW_MODEL to available OpenRouter model IDs. GHG_MAX_TOKENS sets the maximum response tokens per request (default 4096), not a total budget. Live requests may incur charges. Only submit documents you are authorized to process. Original French output schema and some internal messages remain for compatibility. Scope totals require compatible units and boundaries; review results manually.

## Documentation and outputs
- `docs/`: internship PDF, English Mermaid diagrams and source mapping.
- `data/`: historical verified website lists and expected emissions workbooks by country; UAE collection summary and checkpoint example. The unassigned workbook is retained separately.
- `experiments/`: original experimental UAE discovery variant.

## Verification
All ten retained Python files passed syntax parsing. Live APIs, OCR and full end-to-end execution have not been tested. The PDF is a direct conversion of the supplied English report; original embedded French figures and screenshots remain. No open-source license is granted for company-owned materials.
