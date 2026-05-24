"""
Excel Processor: Clones previous year Balance Sheet workbook and updates ONLY mapped value cells.
Preserves all formulas, formatting, sheet structure, charts, named ranges, etc.
"""
import shutil
import subprocess
import os
import re
from pathlib import Path
from typing import List, Dict, Optional

import openpyxl


# Column headers that indicate NON-financial columns (to skip)
NON_FINANCIAL_HEADERS = {
    "note no", "note no.", "note", "notes", "particulars", "sl no",
    "sl. no", "sl no.", "sl.no", "s no", "s no.", "no.", "no",
    "description", "ref", "ref no", "reference", "name",
}

# Headers that suggest the column IS a financial value column
FINANCIAL_HEADER_KEYWORDS = [
    "amount", "as at", "year ended", "31st", "31.03", "fy",
    "current year", "previous year", "comparative", "rs.", "rupees",
    "debit", "credit", "balance", "march", "20",
]


def _libreoffice_available() -> bool:
    """Check if libreoffice is on PATH."""
    return shutil.which("libreoffice") is not None or shutil.which("soffice") is not None


def _libreoffice_bin() -> str:
    return shutil.which("libreoffice") or shutil.which("soffice") or "libreoffice"


def convert_xls_to_xlsx(src: str, out_dir: str) -> str:
    """Convert .xls to .xlsx using libreoffice headless. Returns output path."""
    src_path = Path(src)
    if src_path.suffix.lower() == ".xlsx":
        return src

    if not _libreoffice_available():
        raise RuntimeError(
            "LibreOffice is required to read .xls files but is not installed. "
            "Please upload the workbook as .xlsx format instead, or contact the administrator."
        )

    os.makedirs(out_dir, exist_ok=True)
    cmd = [
        _libreoffice_bin(), "--headless", "--convert-to", "xlsx",
        "--outdir", out_dir, str(src_path)
    ]
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    if result.returncode != 0:
        raise RuntimeError(f"LibreOffice conversion failed: {result.stderr}")

    out_path = Path(out_dir) / (src_path.stem + ".xlsx")
    if not out_path.exists():
        raise FileNotFoundError(f"Converted file not found: {out_path}")
    return str(out_path)


def clone_workbook(src: str, dst: str) -> str:
    """Physical file copy. Preserves everything."""
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(src, dst)
    return dst


def _norm_header(s) -> str:
    if not isinstance(s, str):
        return ""
    n = re.sub(r"\s+", " ", s.lower().replace("\n", " ").strip())
    # Strip trailing punctuation for matching
    return re.sub(r"[\.\s]+$", "", n)


def _detect_column_roles(ws, max_scan_rows: int = 15) -> Dict[int, str]:
    """
    Scan top rows to identify role of each column.
    Strategy:
      1. First pass: look for NON_FINANCIAL exact matches → mark as 'skip' (highest priority)
      2. Second pass: look for FINANCIAL keywords in SHORT cells → mark as 'value'
      3. Default: 'unknown'
    Long titles (>30 chars) are ignored to avoid sheet-title false positives.
    """
    roles: Dict[int, str] = {}
    max_col = ws.max_column or 0
    scan_until = min(max_scan_rows, ws.max_row or 0)

    for col in range(1, max_col + 1):
        # Pass 1: explicit non-financial headers
        is_skip = False
        for row in range(1, scan_until + 1):
            v = ws.cell(row=row, column=col).value
            if not isinstance(v, str):
                continue
            n = _norm_header(v)
            if not n or len(n) > 30:  # skip long titles
                continue
            if n in NON_FINANCIAL_HEADERS:
                is_skip = True
                break
        if is_skip:
            roles[col] = "skip"
            continue

        # Pass 2: financial keyword headers (short cells only)
        is_value = False
        for row in range(1, scan_until + 1):
            v = ws.cell(row=row, column=col).value
            if not isinstance(v, str):
                continue
            n = _norm_header(v)
            if not n or len(n) > 30:
                continue
            if any(kw in n for kw in FINANCIAL_HEADER_KEYWORDS):
                is_value = True
                break
        roles[col] = "value" if is_value else "unknown"

    return roles


def scan_input_cells(filepath: str) -> List[Dict]:
    """
    Scan a workbook and return all editable numeric cells.
    Filters:
      - Skip formulas (=...)
      - Skip cells in 'skip' columns (Note No., Sl No., etc.)
      - Skip year-like integers (1900..2099)
      - Skip small floats that look like note references (e.g., 2.1, 2.2)
      - Skip absolute zero values
    """
    wb = openpyxl.load_workbook(filepath, data_only=False)
    cells: List[Dict] = []

    for ws in wb.worksheets:
        max_row = ws.max_row or 0
        max_col = ws.max_column or 0
        if max_row > 5000 or max_col > 100:
            max_row = min(max_row, 5000)
            max_col = min(max_col, 100)

        col_roles = _detect_column_roles(ws)

        for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
            # Leftmost text label as row label
            label = _extract_row_label(row)

            for c in row:
                v = c.value
                if v is None:
                    continue
                # Skip formulas
                if isinstance(v, str):
                    continue
                if not isinstance(v, (int, float)):
                    continue
                # Filter trivial
                if abs(v) < 0.01:
                    continue
                # Filter year-like
                if 1900 <= v <= 2099 and float(v).is_integer():
                    continue
                # Filter cells in skip columns
                role = col_roles.get(c.column, "unknown")
                if role == "skip":
                    continue
                # Filter cells with label containing "note" if value < 10 and decimal
                if label and "note" in label.lower() and abs(v) < 10:
                    continue
                # Filter small decimals like 2.1, 2.2, 2.5 (likely note refs) when value < 10 and one decimal
                if abs(v) < 10 and float(v) != int(v):
                    # Like 2.1, 2.5 etc.
                    decimals = abs(v) - int(abs(v))
                    if abs(decimals * 10 - round(decimals * 10)) < 0.001:
                        continue
                # Filter small integers (-1, -2, etc.) likely roman numeral indicators
                if abs(v) <= 5 and float(v).is_integer():
                    continue

                cells.append({
                    "sheet": ws.title,
                    "row": c.row,
                    "col": c.column,
                    "coord": c.coordinate,
                    "value": float(v),
                    "label": label or "",
                    "col_role": role,
                })
    wb.close()
    return cells


def detect_year_columns(filepath: str) -> Dict[str, Dict[str, str]]:
    """
    For each sheet, detect which column is 'current year' and which is 'previous year'
    by parsing header text containing year markers ('2025', '2024', etc.).
    Returns: {sheet_name: {'current': 'E', 'prev': 'F'}}
    """
    import re as _re
    wb = openpyxl.load_workbook(filepath, data_only=False, read_only=True)
    result: Dict[str, Dict[str, str]] = {}

    for ws in wb.worksheets:
        col_years: Dict[int, int] = {}  # col -> year found in header
        max_col = ws.max_column or 0
        max_scan = min(15, ws.max_row or 0)

        for r in range(1, max_scan + 1):
            for c in range(1, max_col + 1):
                v = ws.cell(row=r, column=c).value
                if not isinstance(v, str):
                    continue
                # Skip long titles (sheet headings span multiple cols/rows)
                if len(v) > 40:
                    continue
                # Look for year patterns like "31st March, 2025" or "2024" or "FY 2025"
                matches = _re.findall(r"\b(19|20)(\d{2})\b", v)
                if matches:
                    year = int(matches[-1][0] + matches[-1][1])
                    if 2000 <= year <= 2099:
                        col_years[c] = max(col_years.get(c, 0), year)

        if not col_years:
            result[ws.title] = {"current": "E", "prev": "F"}  # default
            continue

        # The HIGHEST year is "current", second-highest is "prev"
        sorted_cols = sorted(col_years.items(), key=lambda x: (-x[1], x[0]))
        current_col_idx = sorted_cols[0][0]
        prev_col_idx = None
        # Find a different column with a lower year
        for col, yr in sorted_cols[1:]:
            if yr < sorted_cols[0][1]:
                prev_col_idx = col
                break

        result[ws.title] = {
            "current": openpyxl.utils.get_column_letter(current_col_idx),
            "prev": openpyxl.utils.get_column_letter(prev_col_idx) if prev_col_idx else None,
        }

    wb.close()
    return result


def shift_comparative_columns(filepath: str, current_col: str = "E", prev_col: str = "F", per_sheet: Optional[Dict[str, Dict[str, str]]] = None) -> int:
    """
    Year-shift: Copy current-year column values into comparative-year column.
    If per_sheet is provided (from detect_year_columns), uses per-sheet column letters.
    Otherwise uses the global current_col/prev_col.
    """
    wb_data = openpyxl.load_workbook(filepath, data_only=True)
    wb = openpyxl.load_workbook(filepath, data_only=False, keep_vba=False)
    shifted = 0

    for ws in wb.worksheets:
        ws_data = wb_data[ws.title]
        max_row = ws.max_row or 0

        # Determine columns for this sheet
        sheet_cols = (per_sheet or {}).get(ws.title, {})
        cur_letter = sheet_cols.get("current") or current_col
        prev_letter = sheet_cols.get("prev") or prev_col
        if not cur_letter or not prev_letter:
            continue
        current_idx = openpyxl.utils.column_index_from_string(cur_letter)
        prev_idx = openpyxl.utils.column_index_from_string(prev_letter)

        for r in range(1, max_row + 1):
            cur_cell = ws.cell(row=r, column=current_idx)
            prev_cell = ws.cell(row=r, column=prev_idx)
            cur_val = cur_cell.value
            prev_val = prev_cell.value

            if isinstance(cur_val, str) and cur_val.startswith("="):
                computed = ws_data.cell(row=r, column=current_idx).value
                if not isinstance(computed, (int, float)) or isinstance(computed, bool):
                    continue
                value_to_shift = computed
            elif isinstance(cur_val, (int, float)) and not isinstance(cur_val, bool):
                value_to_shift = cur_val
            else:
                continue

            if isinstance(prev_val, str) and prev_val.startswith("="):
                continue
            if 1900 <= value_to_shift <= 2099 and float(value_to_shift).is_integer():
                continue
            if abs(value_to_shift) < 0.01:
                continue

            prev_cell.value = value_to_shift
            shifted += 1

    wb.save(filepath)
    wb.close()
    wb_data.close()
    return shifted


def _extract_row_label(row) -> str:
    """Pick the BEST text label from a row.
    Prefers strings with >=3 alphabetic chars (real labels) over short numeric prefixes like '(2)'.
    """
    best = None
    for c in row:
        v = c.value
        if not isinstance(v, str):
            continue
        s = v.strip()
        if not s or s.startswith("="):
            continue
        alpha_count = sum(1 for ch in s if ch.isalpha())
        if alpha_count >= 3:
            return s
        if best is None:
            best = s
    return best or ""


def scan_all_labeled_cells(filepath: str) -> List[Dict]:
    """
    Scan workbook and return ALL labeled cells (formulas + numeric values).
    """
    wb = openpyxl.load_workbook(filepath, data_only=False)
    cells: List[Dict] = []

    for ws in wb.worksheets:
        max_row = ws.max_row or 0
        max_col = ws.max_column or 0
        if max_row > 5000 or max_col > 100:
            max_row = min(max_row, 5000)
            max_col = min(max_col, 100)

        col_roles = _detect_column_roles(ws)

        for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
            label = _extract_row_label(row)

            for c in row:
                v = c.value
                if v is None:
                    continue
                role = col_roles.get(c.column, "unknown")
                if role == "skip":
                    continue
                is_formula = isinstance(v, str) and v.startswith("=")
                is_numeric = isinstance(v, (int, float)) and not isinstance(v, bool)
                if not (is_formula or is_numeric):
                    continue

                cells.append({
                    "sheet": ws.title,
                    "row": c.row,
                    "col": c.column,
                    "coord": c.coordinate,
                    "value": v if is_numeric else None,
                    "formula": v if is_formula else None,
                    "label": label or "",
                    "is_formula": is_formula,
                    "col_role": role,
                })
    wb.close()
    return cells


def update_cells(filepath: str, updates: List[Dict]) -> None:
    """Open workbook and update ONLY the specified cells with new values.
    By default formulas are preserved. If update has 'force_overwrite_formula': True,
    the formula is replaced with the new value (used by explicit mapping rules).
    """
    wb = openpyxl.load_workbook(filepath, data_only=False, keep_vba=False)
    for u in updates:
        ws = wb[u["sheet"]]
        cell = ws[u["coord"]]
        # Safety: never overwrite formula cells unless explicitly forced by a rule
        if isinstance(cell.value, str) and cell.value.startswith("="):
            if not u.get("force_overwrite_formula"):
                continue
        cell.value = u["new_value"]
    wb.save(filepath)
    wb.close()


def recalculate_formulas(filepath: str) -> None:
    """
    Re-save the workbook via LibreOffice headless to force formula evaluation.
    This populates cached values so data_only=True returns computed values.
    Uses a temp directory because LibreOffice silently fails when input==output dir.
    Best-effort: silently skipped if LibreOffice not available.
    """
    if not _libreoffice_available():
        return
    import tempfile
    src = Path(filepath)
    with tempfile.TemporaryDirectory() as tmp_dir:
        cmd = [
            _libreoffice_bin(), "--headless", "--calc",
            "--convert-to", "xlsx",
            "--outdir", tmp_dir, str(src)
        ]
        try:
            subprocess.run(cmd, capture_output=True, text=True, timeout=120, check=False)
            recalc_path = Path(tmp_dir) / src.name
            if recalc_path.exists():
                shutil.copy2(recalc_path, filepath)
        except Exception:
            pass  # Best-effort; validator handles None gracefully
