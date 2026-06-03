"""
pair_reports.py
===============
Automated pairing, renaming, and organizing of PDF reports.

WHAT THIS SCRIPT DOES
---------------------
1. Reads every PDF file from the "Input" folder.
2. Identifies each file as either an "FA report" or an "ALPHA report"
   using filename patterns (NOT filename order).
3. Opens each PDF and extracts its text.
4. Extracts TWO things from inside the PDF content:
     - the Unique Client Code (e.g. "CBP004") -- the PRIMARY pairing key,
       since two clients can share a name but each account has a unique code;
     - the client name -- used for the on-screen preview / log entry only.
5. Pairs FA + ALPHA reports that share the same normalized client code.
6. Renames each pair using a zero-padded, auto-continuing sequence and
   the client code in the filename:

       001_CBP041_FA.pdf       001_CBP041_ALPHA.pdf
       002_CBP055_FA.pdf       002_CBP055_ALPHA.pdf

7. Moves paired files into:
       Output_FA/      <- FA report of each pair
       Output_ALPHA/   <- ALPHA report of each pair

8. Moves anything that could not be paired into:
       Unmatched/

9. Writes a detailed run log to:
       processing_log.txt

FOLDER LAYOUT (relative to this script)
---------------------------------------
project/
+-- Input/                <- put mixed FA + ALPHA PDFs here
+-- Output_FA/            <- paired FA reports land here
+-- Output_ALPHA/         <- paired ALPHA reports land here
+-- Unmatched/            <- anything that could not be paired
+-- processing_log.txt    <- written by the script after each run
+-- pair_reports.py

SETUP (Windows / PowerShell)
----------------------------
1. Install Python 3.9 or newer from https://www.python.org/downloads/.
2. Open PowerShell in this folder.
3. (Recommended) create and activate a virtual environment:

       python -m venv .venv
       .\.venv\Scripts\Activate.ps1

4. Install dependencies:

       pip install -r requirements.txt

   or directly:

       pip install pdfplumber PyPDF2

5. Drop your PDF files into the "Input" folder.
6. Run:

       python pair_reports.py

   Review the preview, type "y" to confirm, and the files will be
   renamed, moved, and logged.

DESIGN NOTES
------------
* The PDF extraction layer is intentionally modular - pdfplumber is
  tried first, PyPDF2 is used as a fallback. A 3rd-tier OCR fallback
  (e.g. pytesseract) can be plugged into ``extract_text_from_pdf()``
  later without touching the rest of the pipeline.
* Pairing is content-based. Filenames are used ONLY to choose which
  bucket (FA / ALPHA) a file belongs to.
* All moves happen in two phases: every source file is first renamed
  in-place to a unique temporary name inside "Input/", and only then
  moved to its final destination. This prevents any in-flight name
  collisions even if an input file happens to already match a target
  name.
"""

from __future__ import annotations

import os
import re
import sys
import shutil
from collections import defaultdict
from datetime import datetime
from typing import Dict, List, Optional, Tuple


# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_DIR = os.path.join(SCRIPT_DIR, "Input")
OUTPUT_FA_DIR = os.path.join(SCRIPT_DIR, "Output_FA")
OUTPUT_ALPHA_DIR = os.path.join(SCRIPT_DIR, "Output_ALPHA")
UNMATCHED_DIR = os.path.join(SCRIPT_DIR, "Unmatched")
LOG_FILE = os.path.join(SCRIPT_DIR, "processing_log.txt")

# Width for the zero-padded pair number (e.g. 3 -> "001").
PAD_WIDTH = 3

# Filename patterns used ONLY to identify report type.
# ALPHA is checked first because its prefix is a more specific signal.
ALPHA_FILENAME_PATTERNS = [
    re.compile(r"InvestorReportForPeriod", re.IGNORECASE),
]
FA_FILENAME_PATTERNS = [
    re.compile(r"PMSInvestorReport", re.IGNORECASE),
    re.compile(r"CARNELIANOPS", re.IGNORECASE),
]

# Flexible patterns for finding the client name inside the PDF text.
# Each pattern captures everything from the label up to end-of-line.
CLIENT_NAME_PATTERNS = [
    # Specific labels — separator (":" or "-") is optional. Some PDFs use
    # only whitespace (sometimes a tab) between the label and the value.
    re.compile(r"name\s+of\s+the\s+client\s*[:\-]?\s*([^\r\n]+)", re.IGNORECASE),
    re.compile(r"client\s+name\s*[:\-]?\s*([^\r\n]+)", re.IGNORECASE),
    re.compile(r"investor\s+name\s*[:\-]?\s*([^\r\n]+)", re.IGNORECASE),
    # Bare "Client" fallback — separator stays REQUIRED to avoid matching
    # unrelated prose like "Performance report for Client Portfolio...".
    re.compile(r"\bclient\s*[:\-]\s*([^\r\n]+)", re.IGNORECASE),
]

# Patterns for the Unique Client Code — the primary pairing key.
# The code is a single token (alphanumeric, no spaces) like "CBP004",
# so ``\S+`` captures exactly the next non-whitespace run.
CLIENT_CODE_PATTERNS = [
    re.compile(r"unique\s+client\s+code\s*[:\-]?\s*(\S+)", re.IGNORECASE),
    re.compile(r"\bclient\s+code\s*[:\-]?\s*(\S+)", re.IGNORECASE),
    re.compile(r"\bUCC\s*[:\-]?\s*(\S+)"),  # case-sensitive: avoid matching "ucc" in prose
]

# Used to find existing pair numbers in the output folders so the
# script can continue numbering instead of restarting from 001.
EXISTING_PAIR_NUMBER_PATTERN = re.compile(
    r"^(\d+)_.+_(?:FA|ALPHA)\.pdf$", re.IGNORECASE
)


# --------------------------------------------------------------------------
# PDF text extraction layer (pdfplumber preferred, PyPDF2 fallback)
# --------------------------------------------------------------------------
# OCR can be added here later as a third tier for scanned-image PDFs.

def _extract_with_pdfplumber(path: str) -> Tuple[Optional[str], Optional[str]]:
    """Try to extract text using pdfplumber.

    Returns (text, None) on success or (None, reason) on failure.
    """
    try:
        import pdfplumber  # type: ignore
    except ImportError:
        return None, "pdfplumber not installed"

    try:
        pages = []
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                pages.append(page.extract_text() or "")
        return "\n".join(pages), None
    except Exception as exc:  # noqa: BLE001 - we surface the message
        return None, f"pdfplumber failed: {exc}"


def _extract_with_pypdf2(path: str) -> Tuple[Optional[str], Optional[str]]:
    """Try to extract text using PyPDF2.

    Returns (text, None) on success or (None, reason) on failure.
    """
    try:
        from PyPDF2 import PdfReader  # type: ignore
    except ImportError:
        return None, "PyPDF2 not installed"

    try:
        reader = PdfReader(path)
        pages = []
        for page in reader.pages:
            try:
                pages.append(page.extract_text() or "")
            except Exception:
                # Ignore unreadable pages but keep processing the rest.
                continue
        return "\n".join(pages), None
    except Exception as exc:  # noqa: BLE001
        return None, f"PyPDF2 failed: {exc}"


def extract_text_from_pdf(path: str) -> Tuple[Optional[str], Optional[str]]:
    """Extract text from a PDF using whichever library is available.

    Strategy:
      1. Try pdfplumber. If it returns non-empty text, use that.
      2. Otherwise fall back to PyPDF2.
      3. If both fail or produce empty text, return a clear reason
         (which the caller writes to the log).
    """
    text, err_pdfplumber = _extract_with_pdfplumber(path)
    if text is not None and text.strip():
        return text, None

    text, err_pypdf2 = _extract_with_pypdf2(path)
    if text is not None and text.strip():
        return text, None

    # Both methods failed or returned empty text.
    reasons = [r for r in (err_pdfplumber, err_pypdf2) if r]
    if not reasons:
        reasons.append("no extractable text (PDF may be scanned image-only)")
    return None, "; ".join(reasons)


# --------------------------------------------------------------------------
# Filename-based report type detection
# --------------------------------------------------------------------------

def detect_report_type(filename: str) -> Optional[str]:
    """Return ``"ALPHA"``, ``"FA"``, or ``None`` based on filename only."""
    for pattern in ALPHA_FILENAME_PATTERNS:
        if pattern.search(filename):
            return "ALPHA"
    for pattern in FA_FILENAME_PATTERNS:
        if pattern.search(filename):
            return "FA"
    return None


# --------------------------------------------------------------------------
# Client name extraction from PDF text
# --------------------------------------------------------------------------

def extract_client_name(text: Optional[str]) -> Optional[str]:
    """Find the client name in the PDF text using flexible regex patterns.

    Returns the raw (un-normalized) name string or ``None`` if no
    pattern matched.
    """
    if not text:
        return None
    for pattern in CLIENT_NAME_PATTERNS:
        match = pattern.search(text)
        if match:
            candidate = match.group(1).strip()
            # If the line continues with multiple spaces followed by
            # unrelated text (e.g. column-aligned headers), cut at the
            # first run of 2+ spaces.
            candidate = re.split(r"\s{2,}", candidate, maxsplit=1)[0].strip()
            if candidate:
                return candidate
    return None


def extract_client_code(text: Optional[str]) -> Optional[str]:
    """Find the Unique Client Code in the PDF text.

    The code is the primary pairing key because two clients can share
    a name but every account has a distinct code. Returns the raw
    code (e.g. ``"CBP004"``) or ``None`` if no pattern matched.
    """
    if not text:
        return None
    for pattern in CLIENT_CODE_PATTERNS:
        match = pattern.search(text)
        if match:
            candidate = match.group(1).strip()
            # Strip surrounding punctuation that some PDFs add (e.g. ",", ".").
            candidate = candidate.strip(".,;:|/\\\"'")
            if candidate:
                return candidate
    return None


def normalize_code(code: Optional[str]) -> str:
    """Normalize a client code for reliable pairing.

    Codes are alphanumeric tokens. We uppercase, strip non-alphanumeric
    characters, and strip surrounding whitespace so cosmetic differences
    (case, stray separators) cannot break a match.
    """
    if not code:
        return ""
    return re.sub(r"[^A-Z0-9]", "", code.upper())


# --------------------------------------------------------------------------
# Normalization helpers
# --------------------------------------------------------------------------

def normalize_name(name: Optional[str]) -> str:
    """Normalize a client name for reliable content-based pairing.

    Steps: lowercase, strip outer whitespace, remove punctuation
    (except ``&`` which can be part of legitimate company names),
    collapse internal whitespace.
    """
    if not name:
        return ""
    s = name.lower().strip()
    s = re.sub(r"[^a-z0-9&\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


# --------------------------------------------------------------------------
# Folder setup
# --------------------------------------------------------------------------

def setup_folders() -> None:
    """Ensure required folders exist. Exits on fatal errors."""
    if not os.path.isdir(INPUT_DIR):
        print(f"[ERROR] Input folder not found: {INPUT_DIR}")
        print("Please create the 'Input' folder and place PDF files inside it.")
        sys.exit(1)
    for folder in (OUTPUT_FA_DIR, OUTPUT_ALPHA_DIR, UNMATCHED_DIR):
        try:
            os.makedirs(folder, exist_ok=True)
        except PermissionError:
            print(f"[ERROR] Permission denied while creating: {folder}")
            sys.exit(1)


# --------------------------------------------------------------------------
# Numbering continuation
# --------------------------------------------------------------------------

def get_next_pair_number() -> int:
    """Return the next pair number based on the highest existing one.

    Scans both ``Output_FA`` and ``Output_ALPHA`` for files matching
    ``NNN_NAME_FA.pdf`` / ``NNN_NAME_ALPHA.pdf`` and returns
    ``max + 1`` (or ``1`` if nothing is found).
    """
    highest = 0
    for folder in (OUTPUT_FA_DIR, OUTPUT_ALPHA_DIR):
        if not os.path.isdir(folder):
            continue
        try:
            entries = os.listdir(folder)
        except PermissionError:
            continue
        for name in entries:
            m = EXISTING_PAIR_NUMBER_PATTERN.match(name)
            if m:
                num = int(m.group(1))
                if num > highest:
                    highest = num
    return highest + 1


# --------------------------------------------------------------------------
# Parse every input file
# --------------------------------------------------------------------------

def parse_input_files() -> List[Dict]:
    """Build one descriptor dict per file in the Input folder.

    Each descriptor contains the original path, filename, detected type,
    client name (optional), normalized client code (token), and any error.
    Files that fail any step still get returned so they can be routed
    to ``Unmatched/`` later.
    """
    try:
        entries = sorted(os.listdir(INPUT_DIR), key=str.lower)
    except PermissionError:
        print(f"[ERROR] Permission denied reading: {INPUT_DIR}")
        sys.exit(1)

    parsed: List[Dict] = []
    for filename in entries:
        full_path = os.path.join(INPUT_DIR, filename)
        if not os.path.isfile(full_path):
            continue

        item: Dict = {
            "filename": filename,
            "path": full_path,
            "type": None,
            "raw_name": None,
            "normalized_name": None,
            "raw_code": None,
            "normalized_code": None,
            "token": None,
            "error": None,
        }

        if not filename.lower().endswith(".pdf"):
            item["error"] = "not a PDF file"
            parsed.append(item)
            continue

        item["type"] = detect_report_type(filename)
        if item["type"] is None:
            item["error"] = "filename did not match FA or ALPHA patterns"
            parsed.append(item)
            continue

        text, err = extract_text_from_pdf(full_path)
        if text is None:
            item["error"] = f"could not extract text ({err})"
            parsed.append(item)
            continue

        # Client name is optional (preview / log only).
        raw_name = extract_client_name(text)
        if raw_name:
            item["raw_name"] = raw_name
            item["normalized_name"] = normalize_name(raw_name)

        # Client code is REQUIRED — pairing key and filename token.
        raw_code = extract_client_code(text)
        if not raw_code:
            item["error"] = "Unique Client Code not found inside PDF content"
            parsed.append(item)
            continue

        item["raw_code"] = raw_code
        item["normalized_code"] = normalize_code(raw_code)
        item["token"] = item["normalized_code"] or "UNKNOWN"

        parsed.append(item)

    return parsed


# --------------------------------------------------------------------------
# Pairing
# --------------------------------------------------------------------------

def pair_reports(
    parsed: List[Dict],
) -> Tuple[List[Tuple[Dict, Dict]], List[Dict]]:
    """Pair files by Unique Client Code.

    The code is the primary key because two clients can share a name
    but each account has a distinct code. A pair is formed only when
    exactly one FA and exactly one ALPHA share the same normalized
    code. Anything else (missing pair, duplicate code, extraction
    failure, unknown type) is returned in the unmatched list with a
    human-readable ``error`` message.
    """
    fa_by_code: Dict[str, List[Dict]] = defaultdict(list)
    alpha_by_code: Dict[str, List[Dict]] = defaultdict(list)
    unmatched: List[Dict] = []

    for item in parsed:
        if item["error"]:
            unmatched.append(item)
            continue
        if item["type"] == "FA":
            fa_by_code[item["normalized_code"]].append(item)
        elif item["type"] == "ALPHA":
            alpha_by_code[item["normalized_code"]].append(item)
        else:
            item["error"] = "unknown report type"
            unmatched.append(item)

    pairs: List[Tuple[Dict, Dict]] = []
    all_codes = set(fa_by_code) | set(alpha_by_code)
    for code in sorted(all_codes):
        fas = fa_by_code.get(code, [])
        alphas = alpha_by_code.get(code, [])
        if len(fas) == 1 and len(alphas) == 1:
            pairs.append((fas[0], alphas[0]))
        else:
            if not alphas:
                reason = f"no matching ALPHA report for client code '{code}'"
            elif not fas:
                reason = f"no matching FA report for client code '{code}'"
            else:
                reason = (
                    f"ambiguous duplicates for client code '{code}' "
                    f"(FA={len(fas)}, ALPHA={len(alphas)})"
                )
            for f in fas:
                f["error"] = reason
                unmatched.append(f)
            for a in alphas:
                a["error"] = reason
                unmatched.append(a)

    return pairs, unmatched


# --------------------------------------------------------------------------
# Plan construction
# --------------------------------------------------------------------------

def _unique_unmatched_target(filename: str) -> str:
    """Return a destination path inside ``Unmatched/`` that does not collide.

    If a file with the same name already exists there (e.g. from a
    previous run), append ``__1``, ``__2`` etc. before the extension.
    """
    base_dst = os.path.join(UNMATCHED_DIR, filename)
    if not os.path.exists(base_dst):
        return base_dst
    stem, ext = os.path.splitext(filename)
    i = 1
    while True:
        candidate = os.path.join(UNMATCHED_DIR, f"{stem}__{i}{ext}")
        if not os.path.exists(candidate):
            return candidate
        i += 1


def build_plan(
    pairs: List[Tuple[Dict, Dict]],
    unmatched: List[Dict],
    start_number: int,
) -> Dict:
    """Turn pairing results into a concrete list of moves.

    The returned plan has two sections:
      - ``paired``    : list of pair descriptors with src/dst paths
      - ``unmatched`` : list of unmatched descriptors with src/dst paths
    """
    paired_plan: List[Dict] = []
    pair_no = start_number

    for fa_item, alpha_item in pairs:
        token = fa_item["token"] or alpha_item["token"] or "UNKNOWN"
        number_str = str(pair_no).zfill(PAD_WIDTH)

        fa_dst_name = f"{number_str}_{token}_FA.pdf"
        alpha_dst_name = f"{number_str}_{token}_ALPHA.pdf"

        paired_plan.append({
            "pair_no": pair_no,
            "raw_name": fa_item.get("raw_name") or alpha_item.get("raw_name"),
            "raw_code": fa_item.get("raw_code") or alpha_item.get("raw_code"),
            "token": token,
            "fa": {
                "src": fa_item["path"],
                "src_name": fa_item["filename"],
                "dst": os.path.join(OUTPUT_FA_DIR, fa_dst_name),
                "dst_name": fa_dst_name,
            },
            "alpha": {
                "src": alpha_item["path"],
                "src_name": alpha_item["filename"],
                "dst": os.path.join(OUTPUT_ALPHA_DIR, alpha_dst_name),
                "dst_name": alpha_dst_name,
            },
        })
        pair_no += 1

    unmatched_plan: List[Dict] = []
    for item in unmatched:
        dst = _unique_unmatched_target(item["filename"])
        unmatched_plan.append({
            "src": item["path"],
            "src_name": item["filename"],
            "dst": dst,
            "dst_name": os.path.basename(dst),
            "reason": item["error"] or "unknown",
            "raw_name": item.get("raw_name"),
            "raw_code": item.get("raw_code"),
            "type": item.get("type"),
        })

    return {"paired": paired_plan, "unmatched": unmatched_plan}


# --------------------------------------------------------------------------
# Preview & confirmation
# --------------------------------------------------------------------------

def show_preview(plan: Dict) -> None:
    """Pretty-print the plan so the user can review before confirming."""
    print()
    print("=" * 72)
    print("PAIRED FILES - preview")
    print("=" * 72)
    if not plan["paired"]:
        print("  (no successful pairs)")
    else:
        for entry in plan["paired"]:
            num = str(entry["pair_no"]).zfill(PAD_WIDTH)
            code = entry.get("raw_code") or "?"
            name = entry.get("raw_name") or "(no name extracted)"
            print(f"  Pair #{num}  code: {code}  client: {name}")
            print(f"     FA    : {entry['fa']['src_name']}")
            print(f"             -> Output_FA/{entry['fa']['dst_name']}")
            print(f"     ALPHA : {entry['alpha']['src_name']}")
            print(f"             -> Output_ALPHA/{entry['alpha']['dst_name']}")
            print()

    print("=" * 72)
    print("UNMATCHED FILES - preview")
    print("=" * 72)
    if not plan["unmatched"]:
        print("  (no unmatched files)")
    else:
        for entry in plan["unmatched"]:
            extras = []
            if entry.get("type"):
                extras.append(f"type={entry['type']}")
            if entry.get("raw_code"):
                extras.append(f"code={entry['raw_code']}")
            if entry.get("raw_name"):
                extras.append(f"client='{entry['raw_name']}'")
            extras_str = f"  ({', '.join(extras)})" if extras else ""
            print(f"  {entry['src_name']}{extras_str}")
            print(f"     -> Unmatched/{entry['dst_name']}")
            print(f"     reason: {entry['reason']}")
            print()

    total_paired_files = len(plan["paired"]) * 2
    total_unmatched = len(plan["unmatched"])
    print("=" * 72)
    print(f"  Pairs created       : {len(plan['paired'])}")
    print(f"  Paired files (x2)   : {total_paired_files}")
    print(f"  Unmatched files     : {total_unmatched}")
    print(f"  Total files to move : {total_paired_files + total_unmatched}")
    print("=" * 72)


def ask_confirmation() -> bool:
    """Prompt the user for a yes/no confirmation. Returns ``True`` for yes."""
    try:
        ans = input("\nProceed with renaming and moving? (y/n): ").strip().lower()
    except (EOFError, KeyboardInterrupt):
        print("\n[INFO] Cancelled by user.")
        return False
    return ans in ("y", "yes")


# --------------------------------------------------------------------------
# Execute the plan (two-phase rename + move)
# --------------------------------------------------------------------------

def execute_plan(plan: Dict, log_lines: List[str]) -> int:
    """Carry out every rename + move in two safe phases.

    Phase 1: rename every source file inside Input/ to a unique
             temporary name. This guarantees there can be no collision
             between an old name and a target name during the move.
    Phase 2: move each temp file to its final destination.

    Returns the count of files successfully moved.
    """
    # Build a flat list of operations: (src_path, src_name, dst_path, dst_name, kind).
    sources: List[Tuple[str, str, str, str, str]] = []
    for entry in plan["paired"]:
        num = str(entry["pair_no"]).zfill(PAD_WIDTH)
        sources.append((
            entry["fa"]["src"], entry["fa"]["src_name"],
            entry["fa"]["dst"], entry["fa"]["dst_name"],
            f"FA pair#{num}",
        ))
        sources.append((
            entry["alpha"]["src"], entry["alpha"]["src_name"],
            entry["alpha"]["dst"], entry["alpha"]["dst_name"],
            f"ALPHA pair#{num}",
        ))
    for entry in plan["unmatched"]:
        sources.append((
            entry["src"], entry["src_name"],
            entry["dst"], entry["dst_name"],
            "UNMATCHED",
        ))

    # Phase 1: rename to temp names inside Input/.
    operations: List[Tuple[str, str, str, str, str]] = []
    for index, (src_path, src_name, final_path, dst_name, kind) in enumerate(sources, start=1):
        temp_name = f"__tmp_pair_{index}__{src_name}"
        temp_path = os.path.join(INPUT_DIR, temp_name)
        try:
            os.rename(src_path, temp_path)
            operations.append((temp_path, final_path, src_name, dst_name, kind))
        except FileNotFoundError:
            log_lines.append(f"[ERROR] File vanished before rename: {src_name}")
        except PermissionError as exc:
            log_lines.append(f"[ERROR] Permission denied renaming {src_name}: {exc}")
        except OSError as exc:
            log_lines.append(f"[ERROR] OS error renaming {src_name}: {exc}")

    # Phase 2: move temp files to their final destinations.
    moved = 0
    for temp_path, final_path, src_name, dst_name, kind in operations:
        try:
            shutil.move(temp_path, final_path)
            moved += 1
            rel_dst = os.path.relpath(final_path, SCRIPT_DIR)
            print(f"  [{kind}] {src_name}  ->  {rel_dst}")
            log_lines.append(f"[MOVED] [{kind}] {src_name}  ->  {rel_dst}")
        except PermissionError as exc:
            log_lines.append(f"[ERROR] Permission denied moving {src_name}: {exc}")
        except shutil.Error as exc:
            log_lines.append(f"[ERROR] Could not move {src_name}: {exc}")
        except OSError as exc:
            log_lines.append(f"[ERROR] OS error moving {src_name}: {exc}")

    return moved


# --------------------------------------------------------------------------
# Logging
# --------------------------------------------------------------------------

def write_log(log_lines: List[str], summary_lines: List[str]) -> None:
    """Write the human-readable processing log next to the script."""
    try:
        with open(LOG_FILE, "w", encoding="utf-8") as fh:
            timestamp = datetime.now().isoformat(timespec="seconds")
            fh.write(f"Processing log - {timestamp}\n")
            fh.write("=" * 72 + "\n\n")
            for line in log_lines:
                fh.write(line + "\n")
            fh.write("\n" + "=" * 72 + "\n")
            fh.write("SUMMARY\n")
            fh.write("=" * 72 + "\n")
            for line in summary_lines:
                fh.write(line + "\n")
        print(f"\n[INFO] Log written to: {LOG_FILE}")
    except OSError as exc:
        print(f"[WARN] Could not write log file: {exc}")


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main() -> None:
    print("PDF Report Pairing Tool")
    print("=" * 40)

    setup_folders()

    log_lines: List[str] = [
        f"Input folder    : {INPUT_DIR}",
        f"Output_FA       : {OUTPUT_FA_DIR}",
        f"Output_ALPHA    : {OUTPUT_ALPHA_DIR}",
        f"Unmatched       : {UNMATCHED_DIR}",
        "",
    ]

    print("[INFO] Scanning Input and extracting PDF content...")
    parsed = parse_input_files()

    if not parsed:
        print(f"[INFO] Input folder is empty: {INPUT_DIR}")
        print("Nothing to do.")
        log_lines.append("Input folder was empty. No files processed.")
        write_log(log_lines, ["No files processed."])
        return

    log_lines.append("--- EXTRACTED CLIENT NAMES & CODES ---")
    for item in parsed:
        if item["error"]:
            log_lines.append(f"  [SKIP] {item['filename']}  -- {item['error']}")
        else:
            raw_name = item.get("raw_name") or "(not found)"
            log_lines.append(
                f"  [OK]   {item['filename']}  type={item['type']}  "
                f"code='{item['raw_code']}' (norm='{item['normalized_code']}')  "
                f"name='{raw_name}'"
            )
    log_lines.append("")

    pairs, unmatched = pair_reports(parsed)

    log_lines.append("--- PAIRING RESULTS ---")
    log_lines.append(f"Matched pairs   : {len(pairs)}")
    log_lines.append(f"Unmatched items : {len(unmatched)}")
    log_lines.append("")

    start_number = get_next_pair_number()
    plan = build_plan(pairs, unmatched, start_number)

    show_preview(plan)

    if not plan["paired"] and not plan["unmatched"]:
        print("\n[INFO] Nothing to process.")
        write_log(log_lines, ["No actionable files."])
        return

    if not ask_confirmation():
        print("[INFO] Operation cancelled. No files were changed.")
        log_lines.append("Operation cancelled by user. No changes were made.")
        write_log(log_lines, ["Cancelled."])
        return

    print("\nProcessing files...\n")
    log_lines.append("--- FILE MOVEMENTS ---")
    moved = execute_plan(plan, log_lines)

    pair_count = len(plan["paired"])
    unmatched_count = len(plan["unmatched"])
    if pair_count > 0:
        end_number_str = str(start_number + pair_count - 1).zfill(PAD_WIDTH)
    else:
        end_number_str = "n/a"

    summary = [
        f"Total files moved     : {moved}",
        f"Pairs created         : {pair_count}",
        f"Unmatched files       : {unmatched_count}",
        f"Starting pair number  : {str(start_number).zfill(PAD_WIDTH)}",
        f"Ending pair number    : {end_number_str}",
        f"Output_FA folder      : {OUTPUT_FA_DIR}",
        f"Output_ALPHA folder   : {OUTPUT_ALPHA_DIR}",
        f"Unmatched folder      : {UNMATCHED_DIR}",
    ]

    print()
    print("=" * 72)
    print("SUMMARY")
    print("=" * 72)
    for line in summary:
        print(line)
    print("=" * 72)

    write_log(log_lines, summary)
    print("Done. The Input folder should now be empty.")


if __name__ == "__main__":
    main()
