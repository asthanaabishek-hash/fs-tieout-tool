"""Prompt builders for ID-only structural mapping tasks (zero monetary values sent)."""

from __future__ import annotations

import json

from tieout.model import MappingContext, MappingTaskType

SYSTEM_PROMPT = """You are a US GAAP financial statement structural mapping assistant.
CRITICAL RULES:
1. You ONLY map document items to each other using their exact string IDs.
2. NEVER perform arithmetic and NEVER write any numbers, dollar amounts, percentages, or years
   in your response (not even in rationale). The ONLY numeric fields allowed are `confidence`
   (0.0 to 1.0) and `signs` (+1 or -1).
3. Respond with a single valid JSON object matching this exact schema:
{
  "mappings": [
    {
      "from_ids": ["<id>"],
      "to_ids": ["<id>"],
      "relation": "<relation>",
      "confidence": 0.95,
      "rationale": "<short text with NO numbers>",
      "signs": {},
      "py_closing_id": null,
      "subtype": null
    }
  ]
}
4. Every ID in `from_ids`, `to_ids`, `signs`, and optional `py_closing_id` MUST come verbatim
   from the provided items list. Never map an ID to itself (`from_ids` and `to_ids` must not
   overlap).
5. For `rollforward` mappings, set `py_closing_id` to the prior-year closing figure ID when
   present. For `cash_agreement`, set `subtype` to `"ending_cash"` or `"beginning_cash"`.
"""

SANITIZED_RETRY_GUIDANCE = (
    "PREVIOUS RESPONSE WAS REJECTED FOR SCHEMA OR NO-NUMBERS VIOLATION. "
    "Fix the error: output ONLY a single valid JSON object with a 'mappings' key, "
    "exact allowed IDs, no self-mappings, and ZERO numbers anywhere outside "
    "'confidence' and 'signs' (+1 or -1)."
)

_TASK_GUIDANCE: dict[MappingTaskType, str] = {
    MappingTaskType.FS_TO_TB: (
        "Map each current-year financial statement line item (`from_ids`) to the corresponding "
        "Trial Balance account ID(s) (`to_ids`) with relation `fs_to_tb`. "
        "For credit-normal accounts (liabilities, equity, revenue) presented as positive amounts "
        "on the financial statements, include `signs` mapping each such TB ID to -1."
    ),
    MappingTaskType.NOTE_TO_FACE: (
        "Map each disclosure note summary/total figure (`from_ids`) to the matching face "
        "financial statement line item (`to_ids`) with relation `note_to_face`."
    ),
    MappingTaskType.PY_COMPARATIVE: (
        "Map each prior-year comparative figure in the draft FS (`from_ids`) to the matching "
        "current-year figure in the prior-year FS (`to_ids`) with relation `py_comparative`."
    ),
    MappingTaskType.SAME_CONCEPT: (
        "Identify figures representing the same accounting concept appearing in multiple places: "
        "net income (`net_income_agreement`), ending/beginning cash (`cash_agreement`), "
        "depreciation and amortization (`depreciation_agreement`), balance sheet equation "
        "(`balance_sheet_equation`), retained earnings (`retained_earnings`), and any other "
        "identical concepts (`same_as`)."
    ),
    MappingTaskType.TABLE_STRUCTURE: (
        "Identify column footings (`footing`), horizontal cross-casts (`cross_cast`), and "
        "roll-forwards (`rollforward`) where component IDs roll into a subtotal or total ID."
    ),
}


def build_user_prompt(context: MappingContext) -> str:
    """Serialize a number-free MappingContext into a concise user prompt."""
    payload = {
        "task": context.task.value,
        "guidance": context.instructions or _TASK_GUIDANCE[context.task],
        "source_items": [item.model_dump() for item in context.source_items],
        "target_items": [item.model_dump() for item in context.target_items],
    }
    return (
        "Return ONLY valid JSON following the schema. Do not include any numbers in rationale.\n\n"
        + json.dumps(payload, indent=2)
    )
