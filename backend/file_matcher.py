"""
File matcher: Extract entity name from filename and match files belonging to the same client.
"""
import re
from typing import List, Dict, Tuple
from rapidfuzz import fuzz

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
    # Replace separators with spaces
    name = re.sub(r"[_\-\.]+", " ", name)
    # Lower & remove noise tokens
    name_low = name.lower()
    for pattern in NOISE_TOKENS:
        name_low = re.sub(pattern, " ", name_low, flags=re.IGNORECASE)
    # Remove digits & extra whitespace
    name_low = re.sub(r"\d+", " ", name_low)
    name_low = re.sub(r"\s+", " ", name_low).strip()
    return name_low or name.lower().strip()


def similarity(a: str, b: str) -> float:
    """0-100 similarity score between two entity names."""
    if not a or not b:
        return 0.0
    return max(fuzz.token_sort_ratio(a, b), fuzz.partial_ratio(a, b))


def auto_match_files(
    bs_files: List[Dict],  # [{file_id, filename}]
    prev_tb_files: List[Dict],
    curr_tb_files: List[Dict],
) -> List[Dict]:
    """
    Match each Previous BS workbook with a Previous TB and Current TB based on entity name.
    Returns list of match groups with confidence scores.
    """
    matches = []
    for bs in bs_files:
        bs_entity = extract_entity_name(bs["filename"])

        # Find best prev TB
        best_prev = None
        best_prev_score = 0.0
        for tb in prev_tb_files:
            score = similarity(bs_entity, extract_entity_name(tb["filename"]))
            if score > best_prev_score:
                best_prev = tb
                best_prev_score = score

        # Find best curr TB
        best_curr = None
        best_curr_score = 0.0
        for tb in curr_tb_files:
            score = similarity(bs_entity, extract_entity_name(tb["filename"]))
            if score > best_curr_score:
                best_curr = tb
                best_curr_score = score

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
    """Compute overall match confidence; ignore missing prev TB (optional)."""
    if not curr_match:
        return "low"
    if prev_match:
        m = min(prev_score, curr_score)
    else:
        m = curr_score
    return "high" if m >= 75 else "medium" if m >= 50 else "low"
