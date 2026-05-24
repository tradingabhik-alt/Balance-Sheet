"""
File matcher: Extract entity name from filename and match files belonging to the same client.
"""
import re
import os
import subprocess
import tempfile
from typing import List, Dict, Tuple, Optional
from rapidfuzz import fuzz
import openpyxl

# Words to remove when extracting entity name
NOISE_TOKENS = [
    r"\b(balance\s*sheet|trial\s*balance|trialbal|tb|bs|fy|f\.?y\.?)\b",
    r"\b(final|audit|audited|accounts|account|draft|provisional|signed)\b",
    r"\b(pvt|private|ltd|limited|llp|company|co\.?|corp|inc|p\.?ltd)\b",
    r"\b(20\d{2}[-_]?\d{0,2}|fy\d{2,4}|y\d{2})\b",
    r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\b",
    r"\b(workbook|wb|sheet|file|copy|new|old|v\d+)\b",
]


def extract_entity_name(filename: str) -> str:
    """Strip extension, separators, noise tokens to get core entity name."""
    name = filename.rsplit('.', 1)[0]
    name = re.sub(r"[_\-\.]+", " ", name)
    name_low = name.lower()
    for pattern in NOISE_TOKENS:
        name_low = re.sub(pattern, " ", name_low, flags=re.IGNORECASE)
    name_low = re.sub(r"\d+", " ", name_low)
    name_low = re.sub(r"\s+", " ", name_low).strip()
    return name_low or name.lower().strip()


def _looks_like_gibberish(name: str) -> bool:
    """True if the extracted name is too short/cryptic to reliably match.
    Hash-like filenames like 'aade cf' from '7aade0141cf6.xls' fall here."""
    cleaned = re.sub(r"[\s]+", "", name)
    if len(cleaned) < 8:
        return True
    # Hex-hash detector: filename remnant uses only [a-f] letters (hex) is gibberish
    if cleaned.isalpha() and all(c in "abcdef" for c in cleaned):
        return True
    # Vowel ratio: real words have ~30-50% vowels
    vowels = sum(1 for c in cleaned if c in "aeiouAEIOU")
    if len(cleaned) > 0 and vowels / len(cleaned) < 0.18:
        return True
    # Each token must be at least 3 chars to be considered "wordy"
    tokens = [t for t in name.split() if t.isalpha()]
    if not tokens or all(len(t) < 4 for t in tokens):
        return True
    return False


def extract_entity_from_workbook(path: str) -> Optional[str]:
    """Open an .xls/.xlsx BS workbook and read the company name from common header cells.
    Tally/CA templates put the entity name in B1, A1, or B2 of the 'BS' sheet."""
    if not path or not os.path.exists(path):
        return None
    xlsx_path = path
    tmp_dir = None
    try:
        if path.lower().endswith(".xls"):
            tmp_dir = tempfile.mkdtemp(prefix="entname_")
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp_dir, path],
                capture_output=True, timeout=45,
            )
            base = os.path.splitext(os.path.basename(path))[0]
            xlsx_path = os.path.join(tmp_dir, f"{base}.xlsx")
            if not os.path.exists(xlsx_path):
                return None

        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
        sheet = wb["BS"] if "BS" in wb.sheetnames else wb[wb.sheetnames[0]]
        # Try common header cells
        for coord in ["B1", "A1", "B2", "A2", "C1"]:
            v = sheet[coord].value
            if isinstance(v, str) and len(v.strip()) >= 4 and not v.strip().lower().startswith("cin"):
                cleaned = re.sub(r"\s+", " ", v).strip()
                # Strip common suffix noise to normalize ("PRIVATE LIMITED", "PVT LTD")
                norm = cleaned.lower()
                for pattern in NOISE_TOKENS:
                    norm = re.sub(pattern, " ", norm, flags=re.IGNORECASE)
                norm = re.sub(r"\s+", " ", norm).strip()
                wb.close()
                return norm or cleaned.lower()
        wb.close()
    except Exception:
        pass
    finally:
        if tmp_dir and os.path.exists(tmp_dir):
            import shutil
            shutil.rmtree(tmp_dir, ignore_errors=True)
    return None


def extract_entity_from_pdf(path: str) -> Optional[str]:
    """Read first page of a Tally TB PDF and pull the company name (typically first line)."""
    if not path or not os.path.exists(path):
        return None
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            if not pdf.pages:
                return None
            txt = pdf.pages[0].extract_text() or ""
        # Tally TB header: first non-empty line is the company name
        for line in txt.splitlines():
            line = line.strip()
            if len(line) < 4:
                continue
            if line.lower().startswith(("trial", "balance", "particulars", "page", "ledger")):
                continue
            norm = line.lower()
            for pattern in NOISE_TOKENS:
                norm = re.sub(pattern, " ", norm, flags=re.IGNORECASE)
            norm = re.sub(r"\s+", " ", norm).strip()
            return norm or line.lower()
    except Exception:
        pass
    return None


def resolve_entity_name(filename: str, path: Optional[str] = None) -> str:
    """
    Best-effort entity name extraction:
      1. Try filename (works when files are named meaningfully, e.g. 'ALANKAR_BS_2025.xls').
      2. If filename yields gibberish, fall back to reading workbook/PDF contents.
    """
    from_fname = extract_entity_name(filename)
    if not _looks_like_gibberish(from_fname):
        return from_fname

    if path:
        if path.lower().endswith((".xls", ".xlsx")):
            from_wb = extract_entity_from_workbook(path)
            if from_wb:
                return from_wb
        elif path.lower().endswith(".pdf"):
            from_pdf = extract_entity_from_pdf(path)
            if from_pdf:
                return from_pdf
    return from_fname


def similarity(a: str, b: str) -> float:
    """0-100 similarity score between two entity names."""
    if not a or not b:
        return 0.0
    return max(fuzz.token_sort_ratio(a, b), fuzz.partial_ratio(a, b))


def auto_match_files(
    bs_files: List[Dict],
    prev_tb_files: List[Dict],
    curr_tb_files: List[Dict],
) -> List[Dict]:
    """Match each Previous BS workbook with Previous + Current TB by entity name.
    Uses `entity_name` field on the file doc if present (set at upload), else extracts now."""
    def ent(f):
        return f.get("entity_name") or resolve_entity_name(f["filename"], f.get("path"))

    matches = []
    for bs in bs_files:
        bs_entity = ent(bs)

        best_prev, best_prev_score = None, 0.0
        for tb in prev_tb_files:
            score = similarity(bs_entity, ent(tb))
            if score > best_prev_score:
                best_prev, best_prev_score = tb, score

        best_curr, best_curr_score = None, 0.0
        for tb in curr_tb_files:
            score = similarity(bs_entity, ent(tb))
            if score > best_curr_score:
                best_curr, best_curr_score = tb, score

        matches.append({
            "entity_name": bs_entity.title(),
            "prev_bs": bs,
            "prev_tb": best_prev,
            "curr_tb": best_curr,
            "prev_tb_score": round(best_prev_score, 1) if best_prev else None,
            "curr_tb_score": round(best_curr_score, 1) if best_curr else None,
            "confidence": _confidence(best_prev_score, best_curr_score, best_prev, best_curr),
        })
    return matches


def _confidence(prev_score: float, curr_score: float, prev_match, curr_match) -> str:
    if not curr_match:
        return "low"
    if prev_match:
        m = min(prev_score, curr_score)
    else:
        m = curr_score
    return "high" if m >= 75 else "medium" if m >= 50 else "low"
