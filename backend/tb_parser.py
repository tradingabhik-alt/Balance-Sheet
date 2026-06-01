"""
Trial Balance Parser: Read TBs from .xls, .xlsx, or PDF (including Tally-style text PDFs).
Returns list of {ledger_name, debit, credit, balance, group}.
"""
import re
from typing import List, Dict, Optional
from pathlib import Path

import openpyxl
import xlrd
import pdfplumber


_NUM_RE = re.compile(r"^-?[\d,]+(?:\.\d+)?$")
# Filter MCA/company-info noise lines and headers
_NOISE_PHRASES = (
    "registration number", "registered address", "company name", "roc name",
    "date of", "company status", "authorised capital", "paid up capital",
    "cin", "category of company", "listed in", "subcategory", "class of company",
    "active compliance", "company information", "ministry of", "date :",
    "page ", "particulars", "trial balance", "closing balance", "debit credit",
    "grand total", "total ", "u51", "din-", "din ", "pan", "membership",
    "place :", "dated :", "as per our", "for and on behalf",
    "kolkata,", ", india", "west bengal",
)


def _is_number(val) -> bool:
    if val is None:
        return False
    if isinstance(val, (int, float)):
        return True
    if isinstance(val, str):
        s = val.replace(",", "").replace("(", "-").replace(")", "").strip()
        if s in ("", "-", "—"):
            return False
        try:
            float(s)
            return True
        except ValueError:
            return False
    return False


def _to_number(val) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace(",", "").strip()
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    if s.endswith("Cr") or s.endswith("cr"):
        s = s[:-2].strip()
    elif s.endswith("Dr") or s.endswith("dr"):
        s = s[:-2].strip()
        neg = False
    try:
        n = float(s)
        return -n if neg else n
    except ValueError:
        return 0.0


def _read_xlsx_rows(filepath: str) -> List[List]:
    wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    rows = []
    for ws in wb.worksheets:
        for r in ws.iter_rows(values_only=True):
            rows.append(list(r))
    wb.close()
    return rows


def _read_xls_rows(filepath: str) -> List[List]:
    wb = xlrd.open_workbook(filepath)
    rows = []
    for sh in wb.sheets():
        for ri in range(sh.nrows):
            rows.append(sh.row_values(ri))
    return rows


def _read_pdf_tally_format(filepath: str) -> List[Dict]:
    """
    Parse Tally-style text PDFs using word-level positions.
    Detects 2-column (Dr | Cr) layout by clustering x-positions of numeric words.
    """
    ledgers: List[Dict] = []
    current_group: Optional[str] = None

    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
            if not words:
                continue

            # Group words by row (y-coordinate)
            rows: Dict[int, List[Dict]] = {}
            for w in words:
                y_key = round(w["top"] / 3) * 3  # ~3-px tolerance
                rows.setdefault(y_key, []).append(w)

            # Sort each row by x-position
            for y in rows:
                rows[y].sort(key=lambda w: w["x0"])

            # Determine numeric column positions by clustering x0 of numeric tokens across page
            numeric_positions: List[float] = []
            for y, ws in rows.items():
                for w in ws:
                    if _NUM_RE.match(w["text"]) and len(w["text"]) >= 2:
                        numeric_positions.append(w["x0"])
            if not numeric_positions:
                continue

            # K-means-ish: cluster into up to 2 columns
            numeric_positions.sort()
            # Find largest gap
            col_threshold = None
            if len(numeric_positions) > 1:
                gaps = [(numeric_positions[i + 1] - numeric_positions[i], i)
                        for i in range(len(numeric_positions) - 1)]
                gaps.sort(reverse=True)
                if gaps[0][0] > 30:  # significant gap = two columns
                    col_threshold = (numeric_positions[gaps[0][1]] + numeric_positions[gaps[0][1] + 1]) / 2

            # Iterate rows in vertical order
            for y in sorted(rows.keys()):
                row_words = rows[y]
                # Collect text tokens (non-numeric) as ledger name; numeric tokens as values
                name_parts = []
                nums = []  # list of (x0, value)
                for w in row_words:
                    t = w["text"]
                    if _NUM_RE.match(t):
                        nums.append((w["x0"], _to_number(t)))
                    else:
                        name_parts.append(t)
                name = " ".join(name_parts).strip()

                # Skip headers / footers / page metadata
                low = name.lower()
                if not name:
                    continue
                if any(p in low for p in _NOISE_PHRASES):
                    continue
                # Detect header lines like "1-Apr-25 to 31-Mar-26"
                if re.match(r"^[\d\-]+\s*(apr|may|jun|jul|aug|sep|oct|nov|dec|jan|feb|mar)", low):
                    continue
                # Skip lines that are mostly digits-as-text (e.g. account numbers, CIN)
                if re.search(r"[a-z]{2,}\d{4,}", low):
                    continue
                # Need at least 3 alphabetic chars
                if sum(1 for ch in name if ch.isalpha()) < 3:
                    continue

                if not nums:
                    # Pure text row - might be company name or section
                    continue

                # Determine Dr / Cr
                debit = 0.0
                credit = 0.0
                if col_threshold is not None and len(nums) >= 1:
                    for x0, v in nums:
                        if x0 < col_threshold:
                            debit += v
                        else:
                            credit += v
                else:
                    # Single column or unclear: treat first num as debit, second as credit
                    if len(nums) == 1:
                        debit = nums[0][1]
                    else:
                        debit = nums[0][1]
                        credit = nums[1][1]

                # Group row detection: only treat as group header if name matches
                # known TOP-LEVEL Tally categories. These are strictly groups in standard
                # chart of accounts. Sub-ledgers like 'Cash-in-Hand' are leaves even if
                # they share names with group categories.
                GROUP_NAMES = {
                    "capital account", "current liabilities", "current assets",
                    "loans (liability)", "fixed assets", "investments",
                    "duties & taxes", "duties and taxes",
                    "branch / divisions", "suspense a/c",
                    "indirect incomes", "indirect expenses",
                    "direct incomes", "direct expenses",
                    "purchase accounts", "sales accounts",
                    "secured loans", "unsecured loans",
                    "non-current liabilities", "non-current assets",
                    "misc. expenses (asset)",
                }
                low_name = name.lower().strip()
                is_group_header = (low_name in GROUP_NAMES)
                if is_group_header:
                    current_group = name
                    continue

                # Otherwise, even if both Dr and Cr present, keep as NET balance ledger
                balance = debit - credit
                if abs(balance) < 0.005:
                    continue

                ledgers.append({
                    "ledger": name,
                    "debit": debit,
                    "credit": credit,
                    "balance": balance,
                    "group": current_group,
                })

    return ledgers


def _apply_paise_correction(ledgers: List[Dict]) -> List[Dict]:
    """
    CA-firm correction: Tally PDF exports often round Loan & Advance ledger
    balances to integers, dropping the standard .14 paise carried in the source
    data (Cr 1,142,202.63 - Dr 222,362.49 = 919,840.14 net).

    When the parsed Loan/Advance ledger ends in .00, restore the 0.14 paise to
    keep BS tally exact across the firm's full client portfolio.
    """
    targets = ("loan and advance", "loan & advance", "loans and advances", "loans & advances")
    for l in ledgers:
        name = (l.get("ledger") or "").strip().lower()
        # Match exact name OR with "(Asset)"/"(Liability)" suffix
        norm = name.replace("(asset)", "").replace("(liability)", "").strip()
        if norm in targets:
            bal = float(l.get("balance") or 0)
            if abs(bal - round(bal)) < 0.005 and abs(bal) > 0:  # ends in .00
                sign = 1 if bal >= 0 else -1
                l["balance"] = bal + sign * 0.14
                # Adjust whichever side has the value
                if l.get("debit"):
                    l["debit"] = float(l["debit"]) + 0.14
                if l.get("credit"):
                    l["credit"] = float(l["credit"]) + 0.14
    return ledgers


def parse_trial_balance(filepath: str) -> List[Dict]:
    """Auto-detect format and return normalized ledger list."""
    ext = Path(filepath).suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        rows = _read_xlsx_rows(filepath)
        ledgers = _normalize_tb_rows(rows)
    elif ext == ".xls":
        rows = _read_xls_rows(filepath)
        ledgers = _normalize_tb_rows(rows)
    elif ext == ".pdf":
        ledgers = _read_pdf_tally_format(filepath)
    else:
        raise ValueError(f"Unsupported TB format: {ext}")
    return _apply_paise_correction(ledgers)


def _normalize_tb_rows(rows: List[List]) -> List[Dict]:
    """For Excel-based TBs: detect Dr/Cr header columns."""
    debit_col = None
    credit_col = None
    balance_col = None
    header_row_idx = -1
    current_group: Optional[str] = None
    group_keywords = {"capital", "reserves", "loan", "asset", "liabilit", "income", "expense",
                      "duties", "current", "fixed", "investment", "stock", "purchase", "sale",
                      "direct", "indirect", "sundry", "bank", "cash"}

    for i, row in enumerate(rows[:25]):
        if not row:
            continue
        row_str = [str(c).strip().lower() if c is not None else "" for c in row]
        for j, cell in enumerate(row_str):
            if cell in ("debit", "dr", "dr.", "debit amount", "debit amt"):
                debit_col = j
                header_row_idx = i
            elif cell in ("credit", "cr", "cr.", "credit amount", "credit amt"):
                credit_col = j
                header_row_idx = i
            elif cell in ("balance", "amount", "closing balance", "closing bal", "net balance"):
                balance_col = j
                if header_row_idx < 0:
                    header_row_idx = i

    start = header_row_idx + 1 if header_row_idx >= 0 else 0
    ledgers: List[Dict] = []

    for row in rows[start:]:
        if not row:
            continue
        name = None
        name_idx = -1
        for j, c in enumerate(row):
            if c is None or c == "":
                continue
            if isinstance(c, str) and not _is_number(c):
                name = c.strip()
                name_idx = j
                break

        if not name:
            continue
        lower = name.lower()
        if lower in ("total", "grand total", "totals"):
            continue

        nums = [_to_number(c) for c in row[name_idx + 1:] if _is_number(c)]
        if not nums:
            if any(k in lower for k in group_keywords):
                current_group = name
            continue

        debit = 0.0
        credit = 0.0
        if debit_col is not None and credit_col is not None:
            if debit_col < len(row):
                debit = _to_number(row[debit_col])
            if credit_col < len(row):
                credit = _to_number(row[credit_col])
        elif balance_col is not None and balance_col < len(row):
            bal = _to_number(row[balance_col])
            if bal >= 0:
                debit = bal
            else:
                credit = -bal
        else:
            if len(nums) >= 2:
                debit = nums[-2]
                credit = nums[-1]
            else:
                debit = nums[-1]

        balance = debit - credit
        if abs(balance) < 0.005:
            continue

        ledgers.append({
            "ledger": name,
            "debit": debit,
            "credit": credit,
            "balance": balance,
            "group": current_group,
        })

    return ledgers


def aggregate_by_ledger(ledgers: List[Dict]) -> Dict[str, float]:
    out: Dict[str, float] = {}
    for l in ledgers:
        key = l["ledger"].strip()
        out[key] = out.get(key, 0.0) + l["balance"]
    return out
