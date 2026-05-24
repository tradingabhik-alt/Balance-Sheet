"""
Mapping engine: Multi-tier matching pipeline.
Strategies:
 1. label_match: Match BS cell LABEL → curr TB ledger name (works without prev TB)
 2. value_match: Match BS cell VALUE → prev TB ledger; then prev → curr ledger
 3. ai_resolve: GPT-5.2 fallback for unresolved
"""
from typing import List, Dict, Optional, Tuple
from rapidfuzz import fuzz
import re


_LABEL_PREFIX = re.compile(r"^\s*(?:\([a-z0-9]+\)|[a-z0-9]+[\.\)])\s*", re.IGNORECASE)


def _normalize(s: str) -> str:
    if not s:
        return ""
    s = s.lower()
    s = _LABEL_PREFIX.sub("", s)
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _label_match_score(label: str, ledger: str) -> float:
    a = _normalize(label)
    b = _normalize(ledger)
    if not a or not b:
        return 0.0
    return max(fuzz.token_set_ratio(a, b), fuzz.partial_ratio(a, b))


def build_template_mapping(
    input_cells: List[Dict],
    prev_tb: List[Dict],
    curr_tb: Optional[List[Dict]] = None,
    tolerance: float = 1.0,
    label_match_threshold: float = 75.0,
) -> List[Dict]:
    """
    For each BS input cell, determine which ledger(s) it represents.
    Returns list of cells with: mapped_ledger_keys (concept names), confidence, match_type.
    
    The "concept" is a normalized ledger name string. If prev TB exists, we use its names;
    otherwise we use the curr TB names directly (or generate from label).
    """
    results: List[Dict] = []
    used_prev = set()
    used_curr_for_label = set()

    have_prev_tb = bool(prev_tb)
    have_curr_tb = bool(curr_tb)

    for cell in input_cells:
        v = cell["value"]
        abs_v = abs(v)
        label = cell.get("label", "")

        mapped = []
        confidence = "unmapped"
        match_type = "no_match"

        # === Strategy 1: Value match against prev TB (highest confidence) ===
        if have_prev_tb:
            candidates = []
            for i, l in enumerate(prev_tb):
                if i in used_prev:
                    continue
                if abs(abs(l["balance"]) - abs_v) <= tolerance:
                    candidates.append((i, l))

            if candidates:
                if label and len(candidates) > 1:
                    scored = []
                    for i, l in candidates:
                        s = _label_match_score(label, l["ledger"])
                        scored.append((s, i, l))
                    scored.sort(reverse=True, key=lambda x: x[0])
                    s, i, l = scored[0]
                    used_prev.add(i)
                    confidence = "high" if s >= 70 else "medium"
                    match_type = "value+label"
                else:
                    i, l = candidates[0]
                    used_prev.add(i)
                    confidence = "high"
                    match_type = "value_exact"

                sign = 1 if (v * l["balance"]) >= 0 else -1
                mapped = [{"ledger": l["ledger"], "balance": l["balance"], "sign": sign, "group": l.get("group")}]

        # === Strategy 2: Label match against curr TB (works without prev TB) ===
        if not mapped and label and have_curr_tb:
            scored = []
            for j, c in enumerate(curr_tb):
                # Skip section / group names by default
                s = _label_match_score(label, c["ledger"])
                scored.append((s, j, c))
            scored.sort(reverse=True, key=lambda x: x[0])
            if scored and scored[0][0] >= label_match_threshold:
                s, j, c = scored[0]
                # Sign: prev cell value sign dictates expected sign
                sign = 1 if v >= 0 else -1
                mapped = [{"ledger": c["ledger"], "balance": c["balance"], "sign": sign, "group": c.get("group"),
                          "from": "curr_tb_label"}]
                confidence = "high" if s >= 90 else ("medium" if s >= 80 else "low")
                match_type = "label_curr_match"
                used_curr_for_label.add(j)

        results.append({
            "sheet": cell["sheet"],
            "coord": cell["coord"],
            "value": v,
            "label": label,
            "mapped_ledgers": mapped,
            "confidence": confidence,
            "match_type": match_type,
        })

    return results


def map_curr_to_prev_ledgers(
    prev_tb: List[Dict],
    curr_tb: List[Dict],
    fuzzy_threshold: float = 75.0,
) -> List[Dict]:
    """Map prev TB ledger names to curr TB ledger names by similarity."""
    if not prev_tb:
        # No prev TB — return identity for curr
        return [{
            "prev_ledger": None,
            "prev_balance": 0.0,
            "curr_ledger": c["ledger"],
            "curr_balance": c["balance"],
            "similarity": 100.0,
            "confidence": "high",
            "match_type": "identity",
            "needs_ai": False,
        } for c in curr_tb]

    curr_norm = {l["ledger"]: _normalize(l["ledger"]) for l in curr_tb}
    curr_by_name = {l["ledger"]: l for l in curr_tb}

    results: List[Dict] = []
    used_curr = set()

    for p in prev_tb:
        prev_name = p["ledger"]
        prev_norm = _normalize(prev_name)

        match = None
        sim = 0.0
        match_type = "fuzzy"

        for cn, cnorm in curr_norm.items():
            if cnorm == prev_norm and cn not in used_curr:
                match = cn
                sim = 100.0
                match_type = "exact"
                break

        if not match:
            candidates = [(cn, fuzz.token_set_ratio(prev_norm, cnorm))
                          for cn, cnorm in curr_norm.items() if cn not in used_curr]
            candidates.sort(key=lambda x: x[1], reverse=True)
            if candidates and candidates[0][1] >= fuzzy_threshold:
                match = candidates[0][0]
                sim = candidates[0][1]
                match_type = "fuzzy"

        if match:
            used_curr.add(match)
            curr_bal = curr_by_name[match]["balance"]
            confidence = "high" if sim >= 90 else ("medium" if sim >= 75 else "low")
        else:
            curr_bal = 0.0
            confidence = "unmapped"
            sim = 0.0

        results.append({
            "prev_ledger": prev_name,
            "prev_balance": p["balance"],
            "curr_ledger": match,
            "curr_balance": curr_bal,
            "similarity": round(sim, 1),
            "confidence": confidence,
            "match_type": match_type,
            "needs_ai": confidence in ("low", "unmapped"),
        })

    for c in curr_tb:
        if c["ledger"] not in used_curr:
            results.append({
                "prev_ledger": None,
                "prev_balance": 0.0,
                "curr_ledger": c["ledger"],
                "curr_balance": c["balance"],
                "similarity": 0.0,
                "confidence": "new_ledger",
                "match_type": "new",
                "needs_ai": True,
            })

    return results


def compute_cell_updates(
    template_mapping: List[Dict],
    ledger_mapping: List[Dict],
    curr_tb: Optional[List[Dict]] = None,
) -> List[Dict]:
    """
    Compute new value for each BS input cell.
    
    Logic:
    - If mapped_ledger comes from prev TB → look up via ledger_mapping (prev → curr)
    - If mapped_ledger comes from curr TB directly (label match) → use its balance
    """
    prev_to_curr = {m["prev_ledger"]: m for m in ledger_mapping if m.get("prev_ledger")}
    curr_by_name = {c["ledger"]: c for c in (curr_tb or [])}

    updates: List[Dict] = []
    for t in template_mapping:
        if not t["mapped_ledgers"]:
            updates.append({
                "sheet": t["sheet"],
                "coord": t["coord"],
                "new_value": t["value"],
                "old_value": t["value"],
                "source_ledgers": [],
                "confidence": t["confidence"],
                "label": t["label"],
                "match_type": t["match_type"],
                "carry_forward": True,
            })
            continue

        new_val = 0.0
        sources = []
        for ml in t["mapped_ledgers"]:
            from_field = ml.get("from")
            sign = ml.get("sign", 1)

            if from_field == "curr_tb_label":
                # Direct curr TB ledger
                curr_bal = ml.get("balance", 0.0)
                # Use absolute value and apply original sign convention
                new_val += abs(curr_bal) * sign
                sources.append({"ledger": ml["ledger"], "curr_balance": curr_bal, "via": "label"})
            else:
                # Prev TB ledger → look up corresponding curr ledger
                pm = prev_to_curr.get(ml["ledger"])
                curr_bal = pm["curr_balance"] if pm else 0.0
                # Mirror original sign convention
                orig_bal = ml.get("balance", 0)
                if abs(orig_bal) > 0.01:
                    # If original cell was positive and balance was Cr (negative), cell stored abs
                    ratio = t["value"] / orig_bal
                    if abs(ratio) <= 2:
                        new_val += curr_bal * ratio
                    else:
                        new_val += curr_bal * sign
                else:
                    new_val += curr_bal * sign
                sources.append({"ledger": ml["ledger"], "curr_balance": curr_bal, "via": "value"})

        new_val = round(new_val, 2)
        updates.append({
            "sheet": t["sheet"],
            "coord": t["coord"],
            "new_value": new_val,
            "old_value": t["value"],
            "source_ledgers": sources,
            "confidence": t["confidence"],
            "label": t["label"],
            "match_type": t["match_type"],
            "carry_forward": False,
        })

    return updates
