"""
AI Mapper using OpenAI GPT-5.2 via emergentintegrations.
Only used for unresolved ledger mappings (low confidence / unmapped).
"""
import os
import json
import uuid
from typing import List, Dict, Optional

from emergentintegrations.llm.chat import LlmChat, UserMessage


SYSTEM_PROMPT = """You are an expert chartered accountant assistant helping to map trial balance ledger accounts between two years.

Your task: Given a list of unmapped PREVIOUS year ledger names and a list of available CURRENT year ledger names, identify which current ledger best corresponds to each previous ledger.

Rules:
- ONLY classify and suggest mappings. NEVER invent balances or amounts.
- A ledger may have been renamed (e.g. "Sundry Debtors" → "Trade Receivables")
- A ledger may have been split or merged
- Output strictly valid JSON in the schema requested
- If no match exists, return null for curr_ledger
- similarity is your confidence 0-100"""


async def ai_resolve_mappings(
    unmapped: List[Dict],  # each {prev_ledger, prev_balance}
    available_curr: List[str],
    api_key: Optional[str] = None,
) -> List[Dict]:
    """
    Returns list of {prev_ledger, curr_ledger, similarity, reasoning}.
    """
    if not unmapped or not available_curr:
        return []

    key = api_key or os.environ.get("EMERGENT_LLM_KEY")
    if not key:
        return []

    session_id = f"map-{uuid.uuid4().hex[:8]}"
    chat = LlmChat(
        api_key=key,
        session_id=session_id,
        system_message=SYSTEM_PROMPT,
    ).with_model("openai", "gpt-5.2")

    prev_lines = [f"- {u['prev_ledger']} (balance: {u.get('prev_balance', 0):.2f})" for u in unmapped]
    curr_lines = [f"- {c}" for c in available_curr]

    prompt = f"""PREVIOUS YEAR unmapped ledgers:
{chr(10).join(prev_lines)}

CURRENT YEAR available ledgers:
{chr(10).join(curr_lines)}

For each previous ledger, find the best matching current ledger (or null if no match).

Return JSON only, no markdown, no commentary:
{{"mappings": [
  {{"prev_ledger": "...", "curr_ledger": "..." or null, "similarity": 0-100, "reasoning": "short why"}}
]}}"""

    try:
        response = await chat.send_message(UserMessage(text=prompt))
        text = response.strip() if isinstance(response, str) else str(response).strip()
        # Strip code fences if present
        if text.startswith("```"):
            text = text.split("```", 2)[1]
            if text.startswith("json"):
                text = text[4:]
            text = text.rsplit("```", 1)[0].strip()
        data = json.loads(text)
        mappings = data.get("mappings", [])
        return mappings
    except Exception as e:
        print(f"[ai_mapper] Error: {e}")
        return []
