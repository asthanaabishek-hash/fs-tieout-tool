"""Strict JSON schema validation and the No-Numbers-In-LLM-Output guardrail (Section 1 & 4.3).

Core rule:
- The AI never does maths and never types a number.
- If the LLM output contains ANY number that is not an exact valid ID (or the schema's
  confidence / sign fields), REJECT it — including numbers in surrounding prose or
  duplicate JSON keys.
"""

from __future__ import annotations

import json
import re
from typing import Any

from pydantic import ValidationError

from tieout.model import MappingContext, MappingResponse

_FULL_FENCE_RE = re.compile(r"^```(?:json)?\s*(.*?)\s*```$", re.DOTALL | re.I)
_DIGIT_RE = re.compile(r"\d")


class MappingValidationError(ValueError):
    """Raised when an LLM mapping response fails strict schema or ID validation."""


class NumberInLLMOutputError(MappingValidationError):
    """Raised when an LLM output contains a number that is not a valid allowed ID."""


def extract_json_payload(raw_text: str) -> str:
    """Strictly extract a top-level JSON object; reject surrounding numeric prose or arrays."""
    stripped = raw_text.strip()
    if not stripped:
        raise MappingValidationError("LLM returned an empty response.")

    m = _FULL_FENCE_RE.match(stripped)
    if m:
        candidate = m.group(1).strip()
    else:
        # Reject any prose outside a JSON object that contains digits, and reject arrays
        if stripped.startswith("["):
            raise MappingValidationError("LLM output must be a JSON object, not an array.")
        if not stripped.startswith("{") or not stripped.endswith("}"):
            if _DIGIT_RE.search(stripped):
                raise NumberInLLMOutputError(
                    "LLM output contained non-JSON prose with numeric characters."
                )
            raise MappingValidationError("LLM output must be a single valid JSON object.")
        candidate = stripped

    if not candidate.startswith("{") or not candidate.endswith("}"):
        raise MappingValidationError("LLM output must be a single valid JSON object.")
    return candidate


def _reject_duplicate_keys_hook(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    obj: dict[str, Any] = {}
    for k, v in pairs:
        if k in obj:
            raise MappingValidationError(f"Duplicate JSON key in LLM output: {k!r}")
        obj[k] = v
    return obj


def validate_mapping_response(
    raw_text: str,
    context: MappingContext,
) -> MappingResponse:
    """Parse and validate an LLM JSON response against MappingResponse & No-Numbers rule."""
    json_str = extract_json_payload(raw_text)
    try:
        parsed = json.loads(json_str, object_pairs_hook=_reject_duplicate_keys_hook)
    except json.JSONDecodeError as exc:
        raise MappingValidationError(f"LLM output is not valid JSON: {exc}") from exc

    if not isinstance(parsed, dict):
        raise MappingValidationError("LLM output must be a JSON object.")

    allowed_ids = set(context.allowed_ids)
    for item in (*context.source_items, *context.target_items):
        allowed_ids.add(item.id)

    # 1. Inspect raw JSON BEFORE Pydantic coercion for any prohibited numbers
    _assert_no_prohibited_numbers(parsed, allowed_ids)

    # 2. Validate against strict Pydantic MappingResponse schema
    try:
        response = MappingResponse.model_validate(parsed)
    except ValidationError as exc:
        raise MappingValidationError(f"LLM output failed schema validation: {exc}") from exc

    # 3. Verify every referenced ID exists, reject duplicates, self-mappings, and invalid refs
    for idx, proposal in enumerate(response.mappings):
        if len(set(proposal.from_ids)) != len(proposal.from_ids):
            raise MappingValidationError(f"Mapping #{idx} contains duplicate IDs in from_ids.")
        if len(set(proposal.to_ids)) != len(proposal.to_ids):
            raise MappingValidationError(f"Mapping #{idx} contains duplicate IDs in to_ids.")
        for fid in proposal.from_ids:
            if fid not in allowed_ids:
                raise MappingValidationError(f"Mapping #{idx} references unknown from_id {fid!r}")
        for tid in proposal.to_ids:
            if tid not in allowed_ids:
                raise MappingValidationError(f"Mapping #{idx} references unknown to_id {tid!r}")
        if set(proposal.from_ids) & set(proposal.to_ids):
            raise MappingValidationError(
                f"Mapping #{idx} has overlapping from_ids and to_ids (self-mapping prohibited)."
            )
        for sid in proposal.signs:
            if sid not in allowed_ids:
                raise MappingValidationError(
                    f"Mapping #{idx} signs dict references unknown ID {sid!r}"
                )
        if proposal.py_closing_id is not None:
            if proposal.py_closing_id not in allowed_ids:
                raise MappingValidationError(
                    f"Mapping #{idx} references unknown py_closing_id {proposal.py_closing_id!r}"
                )
            if (
                proposal.py_closing_id in proposal.from_ids
                or proposal.py_closing_id in proposal.to_ids
            ):
                raise MappingValidationError(
                    f"Mapping #{idx} has self-referential py_closing_id {proposal.py_closing_id!r}"
                )
        if proposal.subtype is not None and _DIGIT_RE.search(proposal.subtype):
            raise NumberInLLMOutputError(
                f"Prohibited digit in mapping subtype at #{idx}: {proposal.subtype!r}"
            )

    return response


def _assert_no_prohibited_numbers(payload: dict[str, Any], allowed_ids: set[str]) -> None:
    """Reject any numeric value or stray digit in LLM output outside confidence, signs, and IDs."""
    sorted_ids = sorted(allowed_ids, key=len, reverse=True)

    def strip_allowed_ids(text: str) -> str:
        remaining = text
        for valid_id in sorted_ids:
            if valid_id and valid_id in remaining:
                remaining = remaining.replace(valid_id, "")
        return remaining

    def walk(node: Any, path: str) -> None:
        if isinstance(node, dict):
            for k, v in node.items():
                key_path = f"{path}.{k}" if path else str(k)
                if path.endswith(".signs"):
                    if str(k) not in allowed_ids:
                        raise NumberInLLMOutputError(f"Unknown ID in signs at {key_path}: {k!r}")
                    if type(v) is not int or v not in (-1, 1):
                        raise NumberInLLMOutputError(
                            f"Invalid sign value at {key_path}: {v!r} (only +1 or -1 allowed)"
                        )
                    continue
                if k == "confidence":
                    if isinstance(v, bool) or not isinstance(v, (int, float)):
                        raise MappingValidationError(f"Invalid confidence type at {key_path}")
                    continue
                walk(v, key_path)
        elif isinstance(node, list):
            for i, elem in enumerate(node):
                walk(elem, f"{path}[{i}]")
        elif isinstance(node, bool):
            return
        elif isinstance(node, (int, float)):
            raise NumberInLLMOutputError(
                f"Prohibited numeric literal found in LLM output at {path}"
            )
        elif isinstance(node, str):
            if node in allowed_ids:
                return
            stripped = strip_allowed_ids(node)
            if _DIGIT_RE.search(stripped):
                raise NumberInLLMOutputError(f"Prohibited number found in LLM string at {path}")

    walk(payload, "")
