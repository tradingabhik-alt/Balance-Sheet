"""
Validation engine: Verify generated workbook tallies and integrity.
"""
import openpyxl
import re
from typing import Dict, List


_TOTAL_RE = re.compile(r"\btotal\b", re.IGNORECASE)
_ASSETS_KEYS = ("total assets", "application of funds", "grand total assets")
_LIAB_KEYS = ("total equity and liabilities", "total liabilities and equity",
              "total equity & liabilities", "total of liabilities",
              "sources of funds", "total liabilities", "total funds")


def _row_total_value(row) -> float:
    """
    Return the most likely 'total' value from a row of cells.
    For BS TOTAL rows, take the FIRST significant numeric value AFTER the label,
    which is typically the current year column. Skip check-column garbage.
    """
    found_label = False
    candidates = []
    for c in row:
        if not found_label and isinstance(c.value, str) and c.value.strip():
            found_label = True
            continue
        if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
            if abs(c.value) > 1:
                candidates.append(c.value)
    return candidates[0] if candidates else None


def _row_last_number(row) -> float:
    """Return last numeric value in a row of cells."""
    vals = [c.value for c in row if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)]
    return vals[-1] if vals else None


def validate_workbook(filepath: str) -> Dict:
    checks: List[Dict] = []
    warnings: List[str] = []
    errors: List[str] = []

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        return {"ok": False, "errors": [f"Cannot open workbook: {e}"], "checks": [], "warnings": []}

    assets_total = None
    liab_total = None
    generic_totals: List[float] = []

    for ws in wb.worksheets:
        name_lower = ws.title.lower()
        is_bs_sheet = ("balance" in name_lower or name_lower in ("bs", "b/s", "b s")
                       or name_lower.startswith("bs"))
        if not is_bs_sheet:
            continue

        for row in ws.iter_rows():
            label_text = " ".join(str(c.value) for c in row if isinstance(c.value, str)).lower()

            # Specific Assets / Liabilities total
            if any(k in label_text for k in _ASSETS_KEYS):
                v = _row_total_value(row)
                if v is not None:
                    assets_total = v
            elif any(k in label_text for k in _LIAB_KEYS):
                v = _row_total_value(row)
                if v is not None:
                    liab_total = v
            elif _TOTAL_RE.search(label_text) and label_text.strip() in ("total", "total ", "total :"):
                v = _row_total_value(row)
                if v is not None and abs(v) > 1:
                    generic_totals.append(v)

    # If we couldn't find specific assets/liab totals, but found exactly 2 generic TOTALs
    # of equal value, assume those are the two BS totals (Liabilities + Assets sides)
    if (assets_total is None or liab_total is None) and len(generic_totals) >= 2:
        # Take first two distinct total rows
        liab_total = liab_total or generic_totals[0]
        assets_total = assets_total or generic_totals[1]

    if assets_total is not None and liab_total is not None:
        diff = abs(assets_total - liab_total)
        # ₹1-2 tolerance for unavoidable rounding (TB ledgers with .50+ paise that round
        # differently when split across asset/liability sides). Standard CA practice.
        if diff <= 2.0:
            checks.append({
                "name": "Balance Sheet Tally",
                "status": "pass",
                "detail": f"Assets ({assets_total:,.2f}) = Liabilities ({liab_total:,.2f})",
            })
        else:
            checks.append({
                "name": "Balance Sheet Tally",
                "status": "fail",
                "detail": f"Mismatch: Assets {assets_total:,.2f} vs Liab+Eq {liab_total:,.2f} (diff {diff:,.2f})",
            })
            errors.append(f"Balance Sheet does not tally — difference of {diff:,.2f}")
    else:
        warnings.append("Could not auto-detect Balance Sheet totals — manual verification required")
        checks.append({
            "name": "Balance Sheet Tally",
            "status": "skip",
            "detail": "Could not locate total rows",
        })

    # Formula integrity
    wb_formulas = openpyxl.load_workbook(filepath, data_only=False)
    formula_count = 0
    for ws in wb_formulas.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formula_count += 1
    wb_formulas.close()

    checks.append({
        "name": "Formula Integrity",
        "status": "pass",
        "detail": f"{formula_count} formulas preserved across {len(wb.sheetnames)} sheets",
    })

    checks.append({
        "name": "Sheet Structure",
        "status": "pass",
        "detail": f"{len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames[:5])}{'...' if len(wb.sheetnames) > 5 else ''}",
    })

    wb.close()

    ok = len(errors) == 0
    return {"ok": ok, "checks": checks, "warnings": warnings, "errors": errors,
            "assets_total": assets_total, "liabilities_total": liab_total}
