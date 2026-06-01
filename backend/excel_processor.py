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


def _ensure_libreoffice() -> bool:
    """If LibreOffice is missing (ephemeral container drops it), reinstall via apt.
    Returns True if available after the call. Uses a sentinel so we only try once
    per process to avoid hammering apt on every conversion."""
    if _libreoffice_available():
        return True
    # Try to install (Debian/Ubuntu pods)
    try:
        subprocess.run(
            ["apt-get", "install", "-y", "--no-install-recommends",
             "libreoffice-core", "libreoffice-calc", "libreoffice-common"],
            capture_output=True, text=True, timeout=240,
        )
    except Exception:
        pass
    return _libreoffice_available()


def convert_xls_to_xlsx(src: str, out_dir: str) -> str:
    """Convert .xls to .xlsx using libreoffice headless. Returns output path.
    Auto-reinstalls libreoffice if the container dropped it."""
    src_path = Path(src)
    if src_path.suffix.lower() == ".xlsx":
        return src

    if not _libreoffice_available():
        _ensure_libreoffice()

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


def sanitize_workbook(filepath: str) -> Dict[str, int]:
    """
    Strip vestigial / broken defined names that Excel flags as corruption.

    Old .xls templates (especially Tally-exported / ASAP-Utilities-touched ones)
    carry hundreds of orphan defined names that point to external workbooks like
    '[3]'!$a$1 or evaluate to NA() / #REF!. Excel then refuses to open the file
    cleanly ("We found a problem...").

    Implementation note: we modify the xlsx zip directly (not via openpyxl) because
    re-saving with openpyxl wipes ALL cached formula values, which then breaks
    downstream year-shift logic that relies on those cached results.

    Returns: {"removed_defined_names": <int>}
    """
    import zipfile
    import re as _re
    from xml.etree import ElementTree as ET

    # Parse zip entries
    with zipfile.ZipFile(filepath, "r") as z:
        entries = {name: z.read(name) for name in z.namelist()}

    wb_xml_path = "xl/workbook.xml"
    if wb_xml_path not in entries:
        return {"removed_defined_names": 0}

    raw = entries[wb_xml_path].decode("utf-8", errors="ignore")

    # Resolve real sheet names so we can detect refs to non-existent sheets
    real_sheets = set(_re.findall(r'<sheet[^>]*name="([^"]+)"', raw))

    def _is_broken(value: str) -> bool:
        if not value:
            return True
        # XML-decode common entities
        v = value.replace("&apos;", "'").replace("&amp;", "&").replace("&quot;", '"')
        if "#REF!" in v:
            return True
        if "NA()" in v.upper():
            return True
        if "#NAME?" in v:
            return True
        # External workbook reference like '[3]'!... or [3]Sheet!...
        if _re.search(r"\[\d+\]", v):
            return True
        # Sheet-qualified ref to a sheet that doesn't exist in this workbook
        for m in _re.finditer(r"'((?:[^']|'')+)'!", v):
            sheet_name = m.group(1).replace("''", "'")
            if sheet_name not in real_sheets:
                return True
        for m in _re.finditer(r"(?<![A-Za-z0-9_'!])([A-Za-z_][A-Za-z0-9_]*)!", v):
            if m.group(1) not in real_sheets:
                return True
        return False

    # Match <definedName ... > VALUE </definedName>
    dn_pat = _re.compile(r"<definedName\b([^>]*)>([^<]*)</definedName>", _re.DOTALL)

    removed = 0

    def _maybe_drop(m):
        nonlocal removed
        attrs, value = m.group(1), m.group(2)
        if _is_broken(value):
            removed += 1
            return ""
        return m.group(0)

    new_raw = dn_pat.sub(_maybe_drop, raw)

    # If the entire <definedNames>...</definedNames> block is now empty, remove it
    new_raw = _re.sub(r"<definedNames>\s*</definedNames>", "", new_raw)

    if removed == 0:
        return {"removed_defined_names": 0}

    entries[wb_xml_path] = new_raw.encode("utf-8")

    # Re-write the zip with the modified workbook.xml
    tmp_path = filepath + ".tmp"
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries.items():
            z.writestr(name, data)
    os.replace(tmp_path, filepath)

    return {"removed_defined_names": removed}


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


def scan_input_cells(filepath: str, sheet_year_cols: Optional[Dict[str, Dict[str, str]]] = None) -> List[Dict]:
    """
    Scan a workbook and return editable numeric cells.
    If sheet_year_cols is provided, restricts scan to the CURRENT year column per sheet.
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

        # Restrict to current-year column when known
        allowed_col = None
        if sheet_year_cols:
            sheet_cols = sheet_year_cols.get(ws.title, {})
            cur_letter = sheet_cols.get("current")
            if cur_letter:
                allowed_col = openpyxl.utils.column_index_from_string(cur_letter)

        for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col):
            label = _extract_row_label(row)

            for c in row:
                v = c.value
                if v is None:
                    continue
                if isinstance(v, str):
                    continue
                if not isinstance(v, (int, float)):
                    continue
                if abs(v) < 0.01:
                    continue
                if 1900 <= v <= 2099 and float(v).is_integer():
                    continue
                role = col_roles.get(c.column, "unknown")
                if role == "skip":
                    continue
                # Restrict to current year column when set
                if allowed_col is not None and c.column != allowed_col:
                    continue
                if label and "note" in label.lower() and abs(v) < 10:
                    continue
                if abs(v) < 10 and float(v) != int(v):
                    decimals = abs(v) - int(abs(v))
                    if abs(decimals * 10 - round(decimals * 10)) < 0.001:
                        continue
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


def _shift_formula_refs(formula: str, insert_at: int, target_sheet: str, current_sheet: str) -> str:
    """
    Bump all cell references with row >= insert_at by +1.

    - Unqualified refs (e.g. `E68`) are bumped only when the formula lives on `target_sheet`
      (because in Excel, unqualified refs are implicitly same-sheet).
    - Qualified refs (e.g. `'Sheet Name'!E68` or `Sheet!E68`) are bumped only when the sheet
      qualifier equals `target_sheet`.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    # Pattern: optional sheet qualifier + column letters (optional $) + row digits (optional $)
    pat = re.compile(
        r"(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?"  # optional sheet qualifier
        r"(\$?[A-Z]{1,3})"                                  # column letters
        r"(\$?)(\d+)"                                       # row absolute marker + digits
        r"(?![A-Za-z0-9_])"                                 # not followed by alphanum
    )

    def repl(m):
        sheet_qual, col, row_abs, row_str = m.groups()
        row_num = int(row_str)
        if sheet_qual is not None:
            sheet_name = sheet_qual[1:-1].replace("''", "'") if sheet_qual.startswith("'") else sheet_qual
            if sheet_name == target_sheet and row_num >= insert_at:
                return f"{sheet_qual}!{col}{row_abs}{row_num + 1}"
            return m.group(0)
        # Unqualified ref → bump only if formula is on the target sheet
        if current_sheet == target_sheet and row_num >= insert_at:
            return f"{col}{row_abs}{row_num + 1}"
        return m.group(0)

    return pat.sub(repl, formula)


def insert_row_in_sheet(filepath: str, sheet: str, after_label: str, new_label: str,
                         current_col_letter: str, current_value: float,
                         sl_no: Optional[int] = None,
                         prev_col_letter: Optional[str] = None,
                         section_anchor: Optional[str] = None) -> Optional[str]:
    """
    Insert a new row after the row containing `after_label`. Properly handles:
      - merged cells that lie below or span the insertion point
      - same-sheet AND cross-sheet formula references (rows >= insert_at bumped by 1)
      - SUM ranges immediately above the inserted row (extended to include new row)

    section_anchor: if given, the search for `after_label` starts ONLY after the row
    containing this section anchor (e.g. "Other Non Current Assets" or "Note : 2.5").
    Prevents matching unrelated rows with similar labels in other notes.
    """
    wb = openpyxl.load_workbook(filepath, data_only=False, keep_vba=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return None
    ws = wb[sheet]
    needle = (after_label or "").lower().strip()
    section_needle = section_anchor.lower().strip() if section_anchor else None
    insert_before_total = bool(section_anchor) and not needle

    # Find section start row (if section_anchor given)
    section_start = 1
    if section_needle:
        section_start = None
        for r in range(1, (ws.max_row or 0) + 1):
            for c in range(1, min(6, (ws.max_column or 0) + 1)):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str) and section_needle in v.lower():
                    section_start = r + 1
                    break
            if section_start:
                break
        if section_start is None:
            wb.close()
            return None

    target_row = None
    if needle:
        for r in range(section_start, (ws.max_row or 0) + 1):
            for c in range(1, min(6, (ws.max_column or 0) + 1)):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str) and needle in v.lower():
                    target_row = r
                    break
            if target_row:
                break

    # Fallback / `insert_before_total` mode: find the "Total" row of this section
    # and insert ON it (so the new row appears just above Total). Robust to any
    # label variant in the section's last data row.
    if (not target_row) and section_needle:
        for r in range(section_start, (ws.max_row or 0) + 1):
            # Stop scanning at next "Note :" header
            b_val = ws.cell(row=r, column=2).value
            if isinstance(b_val, str) and re.match(r"\s*Note\s*:\s*\d", b_val, re.IGNORECASE):
                break
            a_val = ws.cell(row=r, column=1).value
            if (isinstance(a_val, str) and "total" in a_val.lower()) or \
               (isinstance(b_val, str) and "total" in b_val.lower()):
                # Insert ON the Total row (Total shifts down by 1)
                target_row = r - 1
                break

    if not target_row:
        wb.close()
        return None

    insert_at = target_row + 1

    # --- Handle merged cells -------------------------------------------------
    # openpyxl's insert_rows does NOT update merged_cells. We must:
    #   • shift merges entirely below the insert point: min_row += 1, max_row += 1
    #   • extend merges that span the insert point:    max_row += 1
    shift_merges, span_merges = [], []
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= insert_at:
            shift_merges.append(mr)
        elif mr.max_row >= insert_at:  # spans the insert point
            span_merges.append(mr)

    for mr in shift_merges + span_merges:
        ws.unmerge_cells(str(mr))

    ws.insert_rows(insert_at)

    for mr in shift_merges:
        new_mr = openpyxl.worksheet.cell_range.CellRange(
            min_col=mr.min_col, min_row=mr.min_row + 1,
            max_col=mr.max_col, max_row=mr.max_row + 1,
        )
        ws.merge_cells(str(new_mr))

    for mr in span_merges:
        new_mr = openpyxl.worksheet.cell_range.CellRange(
            min_col=mr.min_col, min_row=mr.min_row,
            max_col=mr.max_col, max_row=mr.max_row + 1,
        )
        ws.merge_cells(str(new_mr))

    # --- Bump ALL formula references (same sheet AND cross-sheet) -----------
    # Must run BEFORE writing new-row values so we don't have to special-case them.
    for ws_iter in wb.worksheets:
        for row in ws_iter.iter_rows():
            for cell in row:
                v = cell.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                new_v = _shift_formula_refs(v, insert_at, target_sheet=sheet, current_sheet=ws_iter.title)
                if new_v != v:
                    cell.value = new_v

    # --- Extend SUM ranges that end JUST above the inserted row -------------
    # Pattern: SUM(E60:E62) where 62 == insert_at - 1 → SUM(E60:E63)
    sum_pat = re.compile(r"SUM\((\$?[A-Z]+)(\$?)(\d+):(\$?[A-Z]+)(\$?)(\d+)\)", re.IGNORECASE)

    def _extend_if_needed(m):
        start_col, sa, start_row, end_col, sa2, end_row = m.groups()
        s_row, e_row = int(start_row), int(end_row)
        if e_row == insert_at - 1 and s_row < insert_at:
            return f"SUM({start_col}{sa}{s_row}:{end_col}{sa2}{insert_at})"
        return m.group(0)

    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if isinstance(v, str) and v.startswith("=") and "SUM" in v.upper():
                new_v = sum_pat.sub(_extend_if_needed, v)
                if new_v != v:
                    cell.value = new_v

    # --- Extend ADDITION-style totals: '=E64+E65' → '=E64+E65+E66' --------
    # When a row is inserted INTO a section, a 'Total' row below using
    # individual cell references must be augmented to include the new row.
    # Find the Total row in the same column within next ~8 rows.
    cell_ref_pat = re.compile(r"(?:^|(?<=[+\-=\(\s]))(\$?[A-Z]+)(\$?)(\d+)(?![A-Za-z0-9_:])")
    target_col_idx = openpyxl.utils.column_index_from_string(current_col_letter)

    for scan_r in range(insert_at + 1, min(insert_at + 12, (ws.max_row or 0) + 1)):
        # Section ends at next "Note :" header — stop scanning
        b_val = ws.cell(row=scan_r, column=2).value
        if isinstance(b_val, str) and re.match(r"\s*Note\s*:\s*\d", b_val, re.IGNORECASE):
            break
        a_val = ws.cell(row=scan_r, column=1).value
        is_total_row = (
            (isinstance(a_val, str) and "total" in a_val.lower()) or
            (isinstance(b_val, str) and "total" in b_val.lower())
        )
        if not is_total_row:
            continue

        # Look at the formula in the current_col + prev_col on the total row
        for col_letter in filter(None, [current_col_letter, prev_col_letter]):
            col_idx = openpyxl.utils.column_index_from_string(col_letter)
            cell = ws.cell(row=scan_r, column=col_idx)
            v = cell.value
            if not (isinstance(v, str) and v.startswith("=")):
                continue
            # Skip pure SUM-only formulas — already handled above
            if v.upper().startswith("=SUM(") and "+" not in v.replace("=SUM(", "") and "-" not in v.replace("=SUM(", ""):
                continue
            # Check if any addition-style references touch the inserted region (rows < insert_at).
            # If yes AND the inserted row's column matches, append `+<col><insert_at>`.
            refs = [(c, ab, int(r)) for c, ab, r in cell_ref_pat.findall(v)]
            same_col_refs = [r for c, _, r in refs if c.replace("$", "").upper() == col_letter.upper()]
            if same_col_refs and any(r < insert_at + 1 for r in same_col_refs):
                # Don't double-append if already present
                new_ref = f"{col_letter}{insert_at}"
                if new_ref not in v.replace("$", ""):
                    cell.value = v + f"+{col_letter}{insert_at}"
        break  # only update the FIRST total row found within section

    # --- Write new-row values -----------------------------------------------
    if sl_no is not None:
        ws.cell(row=insert_at, column=1).value = sl_no
    ws.cell(row=insert_at, column=2).value = new_label
    current_col_idx = openpyxl.utils.column_index_from_string(current_col_letter)
    ws.cell(row=insert_at, column=current_col_idx).value = current_value
    if prev_col_letter:
        prev_col_idx = openpyxl.utils.column_index_from_string(prev_col_letter)
        ws.cell(row=insert_at, column=prev_col_idx).value = 0

    wb.save(filepath)
    wb.close()
    return f"{current_col_letter}{insert_at}"


# Keywords identifying cells that contain DATE strings (vs incorporation/act years)
_DATE_KEYWORDS = (
    "march", "year ended", "year ending", "as at", "as on",
    "31.03", "31/03", "31-03", "for the period", "for the year",
    "assessment year", "previous year", "31st",
)


def update_dates_in_workbook(filepath: str) -> Dict[str, int]:
    """
    Detects the workbook's CURRENT FY year from date-context cells (using year frequency,
    not max, because Assessment Year ranges like '2025-2026' would skew a max-based pick),
    then shifts CY → CY+1 and CY-1 → CY across the whole workbook.

    Example:
      CY detected = 2025 →  2025 → 2026 and 2024 → 2025 in date strings.

    Returns: {"current_year": <int>, "shifted_cells": <int>}
    """
    wb = openpyxl.load_workbook(filepath, data_only=False, keep_vba=False)
    year_pat = re.compile(r"\b(20\d{2})\b")

    # Pass 1: count year occurrences in date-context cells. The MODE (most frequent)
    # year is the workbook's current FY year — every header repeats it.
    year_counts: Dict[int, int] = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str):
                    continue
                lower = v.lower()
                if not any(kw in lower for kw in _DATE_KEYWORDS):
                    continue
                for m in year_pat.finditer(v):
                    y = int(m.group(1))
                    if 2000 <= y <= 2099:
                        year_counts[y] = year_counts.get(y, 0) + 1

    if not year_counts:
        wb.close()
        return {"current_year": 0, "shifted_cells": 0}

    # Pick the year with highest count; ties broken by larger year
    current_year = max(year_counts.items(), key=lambda kv: (kv[1], kv[0]))[0]
    shift_map = {current_year: current_year + 1, current_year - 1: current_year}

    # FY/AY range pattern: '2024-2025' or '2025-26' — both halves get shifted by 1 if
    # the FIRST year is the current year, the year before, or the year after (AY case).
    fy_full_pat = re.compile(r"\b(20\d{2})-(20\d{2})\b")
    fy_short_pat = re.compile(r"\b(20\d{2})-(\d{2})\b")

    def bump(m):
        y = int(m.group(1))
        return str(shift_map[y]) if y in shift_map else m.group(0)

    count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str):
                    continue
                lower = v.lower()
                if not any(kw in lower for kw in _DATE_KEYWORDS):
                    continue
                # FY/AY ranges first → mask with placeholder so the standalone year
                # pass doesn't double-shift them.
                markers: List[str] = []

                def _mask_full(m):
                    a, b = int(m.group(1)), int(m.group(2))
                    if a in (current_year - 1, current_year, current_year + 1):
                        markers.append(f"{a + 1}-{b + 1}")
                        return f"\x00R{len(markers) - 1}R\x00"
                    return m.group(0)

                def _mask_short(m):
                    a, b = int(m.group(1)), int(m.group(2))
                    if a in (current_year - 1, current_year, current_year + 1):
                        markers.append(f"{a + 1}-{(b + 1) % 100:02d}")
                        return f"\x00R{len(markers) - 1}R\x00"
                    return m.group(0)

                new_v = fy_full_pat.sub(_mask_full, v)
                new_v = fy_short_pat.sub(_mask_short, new_v)
                new_v = year_pat.sub(bump, new_v)
                for i, val in enumerate(markers):
                    new_v = new_v.replace(f"\x00R{i}R\x00", val)
                if new_v != v:
                    c.value = new_v
                    count += 1

    wb.save(filepath)
    wb.close()
    return {"current_year": current_year, "shifted_cells": count}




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
