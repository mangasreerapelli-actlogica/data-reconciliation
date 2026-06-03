# Data Reconciliation

Automated pairing, renaming, and organization of **FA (Carnelian PMS)** and **ALPHA (Investor Report)** PDFs for the same client accounts.

Mixed PDFs are dropped into a single `Input/` folder. The tool reads each file, extracts the **Unique Client Code** from inside the PDF, pairs matching FA + ALPHA reports, renames them consistently, and moves them into separate output folders. Anything that cannot be paired is moved to `Unmatched/` with a reason logged.

Repository: [github.com/mangasreerapelli-actlogica/data-reconciliation](https://github.com/mangasreerapelli-actlogica/data-reconciliation)

---

## What problem this solves

Investor reports arrive from two sources in different formats and filenames. Filenames and sort order are **not reliable** for matching. The only stable link between a Carnelian FA report and an Alpha report for the same account is the **Unique Client Code** (e.g. `CBP004`, `CBP041`) embedded in the PDF text.

This project automates:

1. Detecting report type (FA vs ALPHA) from filename patterns  
2. Extracting client code (and optional client name) from PDF content  
3. Pairing one FA with one ALPHA per code  
4. Renaming with a shared sequence and client code  
5. Moving files out of `Input/` so the folder is empty after a successful run  

A separate `Prompt.txt` is included for **NotebookLM** table-level reconciliation (capital, investments, holdings) between paired reports.

---

## Report types

| Type | Typical filename pattern | Output folder |
|------|--------------------------|---------------|
| **FA** (Carnelian / PMS) | `CARNELIANOPS…`, `PMSInvestorReport…` | `Output_FA/` |
| **ALPHA** | `InvestorReportForPeriod…` | `Output_ALPHA/` |

**Pairing key:** Unique Client Code (normalized, case-insensitive alphanumeric).  
**Output naming:** `{NNN}_{CLIENT_CODE}_FA.pdf` and `{NNN}_{CLIENT_CODE}_ALPHA.pdf` (e.g. `001_CBP041_FA.pdf`, `001_CBP041_ALPHA.pdf`).  
Numbering continues from the highest existing pair number in `Output_FA/` and `Output_ALPHA/`.

---

## Project structure

```
data-reconciliation/
├── Input/                 # Place mixed FA + ALPHA PDFs here (empty after run)
├── Output_FA/             # Renamed FA reports per pair
├── Output_ALPHA/          # Renamed ALPHA reports per pair
├── Unmatched/             # Files that could not be paired (with reasons in log)
├── Raw-files/             # Optional local stash of originals (gitignored)
├── pair_reports.py        # Main pairing script
├── requirements.txt       # Python dependencies
├── Prompt.txt             # NotebookLM prompt for table comparison
├── processing_log.txt     # Generated each run (gitignored)
├── .venv/                 # Local virtual environment (gitignored)
├── .gitignore
└── README.md
```

**Tracked in Git:** source code, `Prompt.txt`, `requirements.txt`, `.gitignore`, `README.md`.  
**Not tracked (see `.gitignore`):** PDFs, output folders, venv, logs, CSV exports.

---

## Requirements

- **Python 3.9+** ([python.org/downloads](https://www.python.org/downloads/))
- **Git** (for clone/push)
- Windows, macOS, or Linux (developed and tested on Windows / PowerShell)

Python packages (installed via `requirements.txt`):

- `pdfplumber` — primary PDF text extraction  
- `PyPDF2` — fallback extraction  

---

## Clone the repository

```bash
git clone https://github.com/mangasreerapelli-actlogica/data-reconciliation.git
cd data-reconciliation
```

SSH (if you use SSH keys):

```bash
git clone git@github.com:mangasreerapelli-actlogica/data-reconciliation.git
cd data-reconciliation
```

---

## Setup

### 1. Create a virtual environment (recommended)

**Windows (PowerShell):**

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

If PowerShell blocks activation:

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Ensure folders exist

The script creates `Output_FA/`, `Output_ALPHA/`, and `Unmatched/` if missing. Create `Input/` and copy your PDFs into it before each run.

---

## Usage

1. Copy all FA and ALPHA PDFs for the batch into **`Input/`**.  
2. Run the pairing tool:

   ```bash
   python pair_reports.py
   ```

3. Review the **preview** (pairs and unmatched files with reasons).  
4. Confirm when prompted:

   - `y` or `yes` — rename and move files  
   - `n` — cancel; nothing is changed  

5. Check results:

   - Paired files → `Output_FA/` and `Output_ALPHA/`  
   - Failures → `Unmatched/`  
   - Details → `processing_log.txt` in the project root  

After a successful run, **`Input/` should be empty** (all files moved).

### Example output filenames

```
Output_FA/001_CBP004_FA.pdf
Output_ALPHA/001_CBP004_ALPHA.pdf
Output_FA/002_CBP041_FA.pdf
Output_ALPHA/002_CBP041_ALPHA.pdf
```

---

## Pairing rules

| Situation | Result |
|-----------|--------|
| Exactly one FA and one ALPHA with the same client code | Paired and renamed |
| Code found in only FA or only ALPHA | `Unmatched/` — no matching partner |
| Multiple FA or multiple ALPHA for same code | `Unmatched/` — ambiguous duplicates |
| Client code not found in PDF | `Unmatched/` |
| Filename does not match FA or ALPHA patterns | `Unmatched/` |
| Not a PDF | `Unmatched/` |

Client **names** are extracted for display in the preview and log only; **pairing uses the client code**.

---

## NotebookLM reconciliation

After pairing, use **`Prompt.txt`** with [NotebookLM](https://notebooklm.google.com/) to compare numeric totals between each FA + ALPHA pair (capital contributions, investment transactions, holdings). Upload one matched pair at a time for best results.

---

## Development notes

- Text extraction: `pdfplumber` first, then `PyPDF2`. OCR can be added later in `extract_text_from_pdf()` for scanned PDFs.  
- Moves use a two-phase temp rename inside `Input/` to avoid filename collisions on Windows.  
- Pair numbering scans both output folders for existing `NNN_*_FA.pdf` / `NNN_*_ALPHA.pdf` files.

---

## Contributing and updates

```bash
git pull
# make changes
git add .
git commit -m "Describe your change"
git push
```

---

## License

Private / internal use unless otherwise specified by the repository owner.
