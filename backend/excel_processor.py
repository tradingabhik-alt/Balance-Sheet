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
    return re.sub(r"\s+", " ", s.lower().replace("\n", " ").strip())


def _detect_column_roles(ws, max_scan_rows: int = 15) -> Dict[int, str]:
    """
    Scan top rows to identify role of each column:
      - 'skip': non-financial (note no, sl no, particulars)
      - 'value': financial (amount, as at, year)
      - 'unknown'
    """
    roles: Dict[int, str] = {}
    max_col = ws.max_column or 0
    # For each column, check first 15 rows for any text matching known headers
    for col in range(1, max_col + 1):
        role = "unknown"
        for row in range(1, min(max_scan_rows, ws.max_row or 0) + 1):
            v = ws.cell(row=row, column=col).value
            if not isinstance(v, str):
                continue
            n = _norm_header(v)
            if not n:
                continue
            # Check exact non-financial
            if n in NON_FINANCIAL_HEADERS:
                role = "skip"
                break
            # Check financial header keywords
            if any(kw in n for kw in FINANCIAL_HEADER_KEYWORDS):
                role = "value"
                break
        roles[col] = role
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
            label = None
            for c in row:
                if isinstance(c.value, str) and c.value.strip():
                    label = c.value.strip()
                    break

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


def update_cells(filepath: str, updates: List[Dict]) -> None:
    """Open workbook and update ONLY the specified cells with new values."""
    wb = openpyxl.load_workbook(filepath, data_only=False, keep_vba=False)
    for u in updates:
        ws = wb[u["sheet"]]
        cell = ws[u["coord"]]
        # Safety: never overwrite formula cells
        if isinstance(cell.value, str) and cell.value.startswith("="):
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
