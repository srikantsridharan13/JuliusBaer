# Julius Baer Portfolio Statement Extractor

Code-only repository for extracting, reconciling, and analyzing Julius Baer India (Main Portfolio & PMS) and True North Credit Opportunities Fund I statements.

## Repository vs. Data Layout

- **Code Repository (`G:\My Drive\Antigravity\JuliusBaer`)**: Contains only Python scripts (`extract_all_years.py`, `jb_extract.py`, `core/`), `.gitignore`, and this `README.md`.
- **Main Data Folder (`G:\My Drive\Personal\Family\Amma\Julius Baer`)**:
  - `JuliusBaer Statements Summary\2020..2026\` — Canonical monthly statement PDFs (`YYYY.MM_L313999_YYYYMMDD_password_aawph5469A.pdf`), FY20-25 annual Excel workbooks, and `statements.zip`.
  - `True-North\` — True North Credit Opportunities Fund I Statement of Account (`2026.12.09_StatementOfAccount_TrueNorth_241.pdf`) and parsed CSV.
  - `2026-Q2-Review\` — Relationship manager meeting notes (`2026.07.17_JB_MeetingNotes.txt`).
  - `Extracted Data\all_years\csv\` — Latest multi-year normalized CSV exports (`fy_*`, `monthly_statement_index.csv`, `true_north_241_*.csv`, and 13 monthly datasets).
  - `Extracted Data\.cache_all_years\` — Incremental hidden `.DO_NOT_USE_*` per-PDF JSON caches and ZIP extracts.
  - `Extracted Data\2026_archive\` — Archived 2026 single-year CSV & per-month Excel outputs.
  - `Reports Archive\` — Historical `.md` analysis drafts (superseded by Google Docs).

## Live Google Docs & Google Sheets Workflow

Spreadsheets and analytical reports are updated **directly in Google Drive** rather than keeping local `.docx` / duplicate `.xlsx` copies:

- **Master Multi-Year Google Sheet**: [Julius_Baer_All_Years_2020_2026](https://docs.google.com/spreadsheets/d/1mlfovbbMjPlQ6d4Sz10g7OflOsxhfVoJEg7bmAOG7OE/edit)
- **Master Multi-Year Google Doc Report**: [Julius_Baer_MultiYear_Analysis_2020_2026](https://docs.google.com/document/d/1eCNGOiz0RzGQiiGbSiVPuYmV_OCX_vSKoMAIAc9_NbY/edit)

## Usage

### 1. Multi-Year Consolidation & Google Sheets Sync (Recommended)

```powershell
python extract_all_years.py
```

Reads all 2020–2026 Julius Baer PDFs + FY20-25 Excel ledgers + the latest True North Folio 241 Statement of Account, exports normalized CSVs under `Extracted Data\all_years\csv\`, and syncs the consolidated workbook (including the `True North (Folio 241)` tab) in-place to Google Sheets via `gdrive mutate update`.

Flags:
- `--gsheet-id <id>`: Target Google Sheet ID (default: `1mlfovbbMjPlQ6d4Sz10g7OflOsxhfVoJEg7bmAOG7OE`)
- `--no-gsheets`: Skip syncing to Google Sheets
- `--export-xlsx`: Also keep a local `.xlsx` copy under `Extracted Data\all_years\`
- `--stage-xlsx <path>`: Write the temporary `.xlsx` staging file to an explicit path

### 2. Single-Folder Extraction (`jb_extract.py`)

```powershell
python jb_extract.py
```

Flags:
- `--folder <path>`: Statements folder (default: `...\JuliusBaer Statements Summary\2026`)
- `--output <path>`: Output folder (default: `...\Extracted Data\2026_archive`)
- `--gsheet-id <id>`: Optional Google Sheet ID to update in-place
- `--force`: Ignore `.DO_NOT_USE_*` cache files and re-parse all PDFs
- `--verbose`: Enable debug logging

## Incremental Caching (`.DO_NOT_USE_*`)

Modeled on `ExpenseAnalysis`:
- Passwords are discovered from `password_*.txt` or `_password_<pwd>` in PDF filenames and unlocked via `pypdf` / `pdfplumber`.
- Parsed statements are cached as Windows hidden files (`FILE_ATTRIBUTE_HIDDEN`) named `.DO_NOT_USE_julius_baer_<source>_<stem>.json`.
- Subsequent runs skip decrypting and re-parsing any PDF whose hidden cache file already exists with matching parser version and file size.
