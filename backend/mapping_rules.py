"""
Mapping Rules Engine:
- Per-client mapping rules (JSON) that define how BS/schedule cells aggregate from TB ledgers.
- Rules are saved per entity and re-used across financial years.

Rule format example:
{
  "entity_name": "Action Suppliers",
  "rules": [
    {
      "target_sheet": "Notes of BS (Liab)_Asst_PL",
      "target_label_contains": "Advane Against Land",
      "target_col": "current",
      "formula": "tb('Advance Against Land') + tb_net('Loan and Advance')",
      "comment": "Net loan + advance"
    },
    {
      "target_sheet": "Notes of BS (Liab)_Asst_PL",
      "target_label_contains": "Loans & Advances",
      "target_col": "current",
      "formula": "tb('Loan & Advance')",
      "comment": "Schedule 2.5 sub-row"
    }
  ]
}

Available formula functions:
  tb(name)        - exact balance (sign as Dr-Cr) of a TB ledger
  tb_abs(name)    - absolute balance
  tb_net(name)    - Cr - Dr if both, else balance (for ledgers with both Dr and Cr movements)
  tb_dr(name)     - debit amount only
  tb_cr(name)     - credit amount only
  prev_value      - the value that was in this cell in previous year (for carry-forward)
"""
import re
import json
from pathlib import Path
from typing import List, Dict, Optional, Tuple


def _norm_ledger_name(s: str) -> str:
    """Normalize ledger name for lookup: lowercase, strip, unify apostrophes/dashes."""
    if not isinstance(s, str):
        return ""
    n = s.lower().strip()
    # Unify apostrophes
    for ch in ["\u2019", "\u2018", "\u02bc", "`"]:
        n = n.replace(ch, "'")
    # Unify dashes
    for ch in ["\u2013", "\u2014", "\u2212"]:
        n = n.replace(ch, "-")
    # Collapse whitespace
    n = re.sub(r"\s+", " ", n)
    return n


def _tb_lookup(curr_tb: List[Dict]) -> Dict[str, Dict]:
    """Build normalized lookup of ledger name → ledger dict."""
    return {_norm_ledger_name(l["ledger"]): l for l in curr_tb}


def _eval_formula(formula: str, curr_tb: List[Dict], prev_value: float = 0.0) -> float:
    """Evaluate a mapping rule formula against current TB."""
    lookup = _tb_lookup(curr_tb)

    def tb(name: str) -> float:
        l = lookup.get(_norm_ledger_name(name))
        return float(l["balance"]) if l else 0.0

    def tb_abs(name: str) -> float:
        l = lookup.get(_norm_ledger_name(name))
        return abs(float(l["balance"])) if l else 0.0

    def tb_net(name: str) -> float:
        l = lookup.get(_norm_ledger_name(name))
        if not l:
            return 0.0
        return float(l["credit"] - l["debit"])

    def tb_dr(name: str) -> float:
        l = lookup.get(_norm_ledger_name(name))
        return float(l["debit"]) if l else 0.0

    def tb_cr(name: str) -> float:
        l = lookup.get(_norm_ledger_name(name))
        return float(l["credit"]) if l else 0.0

    def tb_dr_only(name: str) -> float:
        l = lookup.get(_norm_ledger_name(name))
        if not l:
            return 0.0
        dr = float(l["debit"]); cr = float(l["credit"])
        return dr if (dr > 0 and cr == 0) else 0.0

    def tb_cr_only(name: str) -> float:
        l = lookup.get(_norm_ledger_name(name))
        if not l:
            return 0.0
        dr = float(l["debit"]); cr = float(l["credit"])
        return cr if (cr > 0 and dr == 0) else 0.0

    def tb_net_dual(name: str) -> float:
        """Cr - Dr only when both Dr>0 AND Cr>0 (excludes pure-Dr asset variant)."""
        l = lookup.get(_norm_ledger_name(name))
        if not l:
            return 0.0
        dr = float(l["debit"]); cr = float(l["credit"])
        return (cr - dr) if (dr > 0 and cr > 0) else 0.0

    def tb_sum(*names) -> float:
        """Sum balance over multiple aliases of the SAME ledger; de-dupes by
        normalized name so aliases that collapse to the same key don't double-count."""
        seen, total = set(), 0.0
        for n in names:
            k = _norm_ledger_name(n)
            if k in seen:
                continue
            l = lookup.get(k)
            if l:
                total += abs(float(l["balance"]))
                seen.add(k)
        return total

    def tb_sum_net_dual(*names) -> float:
        """Like tb_sum but returns Cr-Dr for DUAL ledgers only; de-dupes aliases."""
        seen, total = set(), 0.0
        for n in names:
            k = _norm_ledger_name(n)
            if k in seen:
                continue
            l = lookup.get(k)
            if l:
                dr = float(l["debit"]); cr = float(l["credit"])
                if dr > 0 and cr > 0:
                    total += (cr - dr)
                seen.add(k)
        return total

    def tb_sum_dr_only(*names) -> float:
        """Like tb_sum but returns Dr balance for pure-Dr (asset) ledgers only; de-dupes."""
        seen, total = set(), 0.0
        for n in names:
            k = _norm_ledger_name(n)
            if k in seen:
                continue
            l = lookup.get(k)
            if l:
                dr = float(l["debit"]); cr = float(l["credit"])
                if dr > 0 and cr == 0:
                    total += dr
                seen.add(k)
        return total

    def _matches_all_kws(ledger_norm: str, kws: tuple) -> bool:
        return all(_norm_ledger_name(k) in ledger_norm for k in kws)

    def tb_match_any(*kws) -> float:
        """Sum of |balance| over every TB ledger whose normalized name contains
        ALL given keywords (case-insensitive substring match)."""
        total = 0.0
        for k, l in lookup.items():
            if _matches_all_kws(k, kws):
                total += abs(float(l["balance"]))
        return total

    def tb_match_dual(*kws) -> float:
        """Sum of Cr-Dr over TB ledgers matching ALL kws AND having BOTH Dr>0 and Cr>0."""
        total = 0.0
        for k, l in lookup.items():
            if not _matches_all_kws(k, kws):
                continue
            dr = float(l["debit"]); cr = float(l["credit"])
            if dr > 0 and cr > 0:
                total += (cr - dr)
        return total

    def tb_match_dr_only(*kws) -> float:
        """Sum of Dr over TB ledgers matching ALL kws AND having Cr == 0 (pure-Dr asset)."""
        total = 0.0
        for k, l in lookup.items():
            if not _matches_all_kws(k, kws):
                continue
            dr = float(l["debit"]); cr = float(l["credit"])
            if dr > 0 and cr == 0:
                total += dr
        return total

    def tb_match_cr_only(*kws) -> float:
        """Sum of Cr over TB ledgers matching ALL kws AND having Dr == 0 (pure-Cr liability/income)."""
        total = 0.0
        for k, l in lookup.items():
            if not _matches_all_kws(k, kws):
                continue
            dr = float(l["debit"]); cr = float(l["credit"])
            if cr > 0 and dr == 0:
                total += cr
        return total

    def tb_match_dr_dual(*kws) -> float:
        """Sum of Dr value over DUAL (Dr>0 AND Cr>0) ledgers matching ALL kws.
        Used when the Dr portion of a dual ledger should flow to the asset side."""
        total = 0.0
        for k, l in lookup.items():
            if not _matches_all_kws(k, kws):
                continue
            dr = float(l["debit"]); cr = float(l["credit"])
            if dr > 0 and cr > 0:
                total += dr
        return total

    def tb_match_cr_dual(*kws) -> float:
        """Sum of Cr value over DUAL ledgers matching ALL kws.
        Used when the Cr portion of a dual ledger should flow to the liability side."""
        total = 0.0
        for k, l in lookup.items():
            if not _matches_all_kws(k, kws):
                continue
            dr = float(l["debit"]); cr = float(l["credit"])
            if dr > 0 and cr > 0:
                total += cr
        return total

    def tb_match_none(*kws) -> float:
        """Reserved; kept for API stability."""
        return tb_match_any(*kws)

    safe_globals = {
        "__builtins__": {},
        "tb": tb, "tb_abs": tb_abs, "tb_net": tb_net,
        "tb_dr": tb_dr, "tb_cr": tb_cr,
        "tb_dr_only": tb_dr_only, "tb_cr_only": tb_cr_only,
        "tb_net_dual": tb_net_dual,
        "tb_sum": tb_sum, "tb_sum_net_dual": tb_sum_net_dual, "tb_sum_dr_only": tb_sum_dr_only,
        "tb_match_any": tb_match_any, "tb_match_dual": tb_match_dual,
        "tb_match_dr_only": tb_match_dr_only, "tb_match_cr_only": tb_match_cr_only,
        "tb_match_dr_dual": tb_match_dr_dual, "tb_match_cr_dual": tb_match_cr_dual,
        "prev_value": prev_value,
        "abs": abs, "min": min, "max": max, "round": round,
    }
    try:
        return float(eval(formula, safe_globals))
    except Exception as e:
        raise ValueError(f"Rule formula error '{formula}': {e}")


def find_matching_cell(
    all_cells: List[Dict],
    target_sheet: str,
    target_label_contains: str,
    target_col_hint: Optional[str] = None,
) -> List[Dict]:
    """Find cells whose sheet matches and label contains given substring (apostrophe-normalized)."""
    needle = _norm_ledger_name(target_label_contains)
    matches = []
    for c in all_cells:
        if c["sheet"].lower() != target_sheet.lower():
            continue
        cell_label = _norm_ledger_name(c["label"])
        if needle in cell_label:
            matches.append(c)
    return matches


def _pick_target_column(matching: List[Dict], target_col: str, sheet_year_cols: Dict[str, Dict[str, str]] = None) -> Optional[Dict]:
    """
    Pick the right cell from candidates based on target_col (current/prev).
    Uses per-sheet year column mapping if provided, otherwise heuristic.
    """
    if not matching:
        return None

    sheet = matching[0]["sheet"]
    sheet_cols = (sheet_year_cols or {}).get(sheet, {})
    target_letter = sheet_cols.get(target_col)  # "current" -> "E" or "F" depending on sheet

    if target_letter:
        target_idx = ord(target_letter.upper()) - ord("A") + 1
        for c in matching:
            if c["col"] == target_idx:
                return c

    # Fallback to position heuristic
    matching.sort(key=lambda c: c["col"])
    if target_col == "current":
        return matching[0]
    elif target_col == "prev":
        return matching[1] if len(matching) > 1 else None
    return matching[0]


def apply_rules(
    rules: List[Dict],
    all_cells: List[Dict],
    curr_tb: List[Dict],
    sheet_year_cols: Dict[str, Dict[str, str]] = None,
) -> List[Dict]:
    """
    Apply mapping rules. Returns list of updates.
    sheet_year_cols: {sheet_name: {"current": "E", "prev": "F"}} - used to pick correct column.
    """
    updates: List[Dict] = []
    for idx, rule in enumerate(rules):
        target_sheet = rule.get("target_sheet")
        target_label = rule.get("target_label_contains", "")
        target_col = rule.get("target_col", "current")
        formula = rule.get("formula", "")

        matching = find_matching_cell(all_cells, target_sheet, target_label)
        if not matching:
            continue

        target_cell = _pick_target_column(matching, target_col, sheet_year_cols)
        if not target_cell:
            continue

        try:
            prev_val = target_cell.get("value") or 0.0
            new_value = _eval_formula(formula, curr_tb, prev_value=prev_val)
        except ValueError as e:
            updates.append({
                "sheet": target_cell["sheet"],
                "coord": target_cell["coord"],
                "new_value": prev_val,
                "old_value": prev_val,
                "label": target_cell["label"],
                "rule_id": idx,
                "confidence": "manual",
                "error": str(e),
                "carry_forward": True,
            })
            continue

        updates.append({
            "sheet": target_cell["sheet"],
            "coord": target_cell["coord"],
            "new_value": round(new_value, 2),
            "old_value": target_cell.get("value"),
            "source_ledgers": [{"rule": formula, "result": new_value}],
            "label": target_cell["label"],
            "rule_id": idx,
            "match_type": "rule",
            "confidence": "manual",
            "carry_forward": False,
            "force_overwrite_formula": True,
        })

    return updates


def apply_row_insertions(
    insert_rules: List[Dict],
    filepath: str,
    curr_tb: List[Dict],
    sheet_year_cols: Dict[str, Dict[str, str]],
) -> List[Dict]:
    """
    Apply row-insertion rules. Each rule inserts a new row in a sheet with computed value.
    Returns list of inserted-row descriptions.
    """
    from excel_processor import insert_row_in_sheet
    inserted = []

    for rule in insert_rules:
        sheet = rule.get("sheet")
        if not sheet:
            continue
        sheet_cols = sheet_year_cols.get(sheet, {})
        cur_letter = sheet_cols.get("current") or "E"
        prev_letter = sheet_cols.get("prev") or "F"

        # Evaluate condition (if any). Default condition: tb_abs(<ledger>) > 0
        condition = rule.get("condition")
        try:
            if condition:
                ok = _eval_formula(condition, curr_tb) != 0
            else:
                ok = True
        except Exception:
            ok = False
        if not ok:
            continue

        # Compute value to insert
        use = rule.get("use", "tb_abs")
        ledger = rule.get("tb_ledger")
        formula = rule.get("formula") or f"{use}('{ledger}')"
        try:
            value = _eval_formula(formula, curr_tb)
        except Exception:
            continue

        if abs(value) < 0.01:
            continue

        coord = insert_row_in_sheet(
            filepath,
            sheet=sheet,
            after_label=rule["after_label"],
            new_label=rule["new_label"],
            current_col_letter=cur_letter,
            current_value=round(value, 2),
            sl_no=rule.get("sl_no"),
            prev_col_letter=prev_letter,
            section_anchor=rule.get("section_anchor"),
        )

        if coord:
            # If a previously inserted row in the SAME sheet was at row >= new_row,
            # the new insert shifted it down by 1 — update prior coords accordingly.
            new_row_match = re.search(r"\d+", coord)
            if new_row_match:
                new_row = int(new_row_match.group())
                col_match = re.match(r"[A-Z]+", coord)
                for prior in inserted:
                    if prior["sheet"] != sheet:
                        continue
                    p_row_match = re.search(r"\d+", prior["coord"])
                    p_col_match = re.match(r"[A-Z]+", prior["coord"])
                    if not (p_row_match and p_col_match):
                        continue
                    p_row = int(p_row_match.group())
                    if p_row >= new_row:
                        prior["coord"] = f"{p_col_match.group()}{p_row + 1}"

            inserted.append({
                "sheet": sheet,
                "coord": coord,
                "label": rule["new_label"],
                "value": round(value, 2),
                "formula": formula,
            })

    return inserted


# ----- Persistence -----

RULES_DIR = Path("/app/backend/storage/rules")
RULES_DIR.mkdir(parents=True, exist_ok=True)


def _slugify(name: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")
    return s or "default"


def save_rules(entity_name: str, rules: List[Dict]) -> str:
    slug = _slugify(entity_name)
    path = RULES_DIR / f"{slug}.json"
    with open(path, "w") as f:
        json.dump({"entity_name": entity_name, "rules": rules}, f, indent=2)
    return str(path)


def load_rules(entity_name: Optional[str]) -> List[Dict]:
    """
    Load mapping rules. ALWAYS loads `_default.json` (applies to all entities),
    then merges entity-specific rules on top. Entity-specific rules WIN on conflicts
    because they are appended last and apply_rules processes rules in order
    (later updates to same cell overwrite earlier ones).
    """
    rules: List[Dict] = []
    default_path = RULES_DIR / "_default.json"
    if default_path.exists():
        with open(default_path) as f:
            rules.extend(json.load(f).get("rules", []))

    if entity_name:
        slug = _slugify(entity_name)
        path = RULES_DIR / f"{slug}.json"
        if path.exists():
            with open(path) as f:
                rules.extend(json.load(f).get("rules", []))
    return rules


def load_insert_rules(entity_name: Optional[str]) -> List[Dict]:
    """Load row-insertion rules: defaults first, then entity-specific."""
    rules: List[Dict] = []
    default_path = RULES_DIR / "_default.json"
    if default_path.exists():
        with open(default_path) as f:
            rules.extend(json.load(f).get("insert_rows", []))

    if entity_name:
        slug = _slugify(entity_name)
        path = RULES_DIR / f"{slug}.json"
        if path.exists():
            with open(path) as f:
                rules.extend(json.load(f).get("insert_rows", []))
    return rules
