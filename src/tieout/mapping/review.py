"""Human-in-the-loop review queue for low-confidence or rejected mappings (Section 4.4)."""

from __future__ import annotations

import json
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, Literal

from tieout.model import (
    AJEStatus,
    DecisionSource,
    Mapping,
    MappingStatus,
    TieOutRun,
)


def get_pending_mappings(run: TieOutRun) -> list[Mapping]:
    """Return all mappings awaiting human review."""
    return [m for m in run.mappings if m.status is MappingStatus.PENDING_REVIEW]


def _valid_run_item_ids(run: TieOutRun) -> set[str]:
    ids = {f.id for f in run.figures}
    for acct in run.tb_accounts:
        ids.add(acct.id)
        ids.add(acct.number)
    for aje in run.ajes:
        if aje.status is not AJEStatus.POSTED:
            continue
        for line in aje.lines:
            ids.add(f"tb_{line.account_number}")
            ids.add(line.account_number)
    return ids


def apply_review_decision(
    run: TieOutRun,
    mapping_id: str,
    action: Literal["accept", "reject", "edit"],
    *,
    from_ids: list[str] | None = None,
    to_ids: list[str] | None = None,
    signs: dict[str, int] | None = None,
    rationale: str | None = None,
) -> Mapping:
    """Apply a human review decision (accept, reject, or edit) and stamp metadata."""
    mapping = next((m for m in run.mappings if m.id == mapping_id), None)
    if mapping is None:
        raise KeyError(f"Mapping ID not found: {mapping_id!r}")

    if action == "accept":
        if set(mapping.from_ids) & set(mapping.to_ids):
            raise ValueError(
                f"Cannot accept self-mapping {mapping_id!r} with overlapping from_ids and to_ids."
            )
        mapping.status = MappingStatus.ACCEPTED
    elif action == "reject":
        mapping.status = MappingStatus.REJECTED
    elif action == "edit":
        valid_ids = _valid_run_item_ids(run)
        new_from = list(from_ids) if from_ids is not None else list(mapping.from_ids)
        new_to = list(to_ids) if to_ids is not None else list(mapping.to_ids)
        if not new_from or not new_to:
            raise ValueError("Edited mapping must have at least one from_id and one to_id.")
        if len(set(new_from)) != len(new_from) or len(set(new_to)) != len(new_to):
            raise ValueError("Edited mapping cannot contain duplicate IDs.")
        for item_id in (*new_from, *new_to):
            if valid_ids and item_id not in valid_ids:
                raise ValueError(f"Unknown item ID in edited mapping: {item_id!r}")
        if set(new_from) & set(new_to):
            raise ValueError("Edited mapping cannot have overlapping from_ids and to_ids.")
        allowed_sign_ids = set(new_from) | set(new_to)
        if signs is not None:
            for k, v in signs.items():
                if k not in allowed_sign_ids:
                    raise ValueError(f"Sign ID {k!r} is not in edited mapping from_ids/to_ids.")
                if v not in (-1, 1):
                    raise ValueError(f"Invalid sign for {k!r}: {v!r}")
            mapping.signs = dict(signs)
        mapping.from_ids = new_from
        mapping.to_ids = new_to
        mapping.status = MappingStatus.ACCEPTED
    else:
        raise ValueError(f"Unsupported review action: {action!r}")

    if rationale is not None:
        if not isinstance(rationale, str):
            raise ValueError(f"Mapping rationale must be a string, got {type(rationale).__name__}.")
        mapping.rationale = rationale

    mapping.decided_by = DecisionSource.HUMAN
    mapping.decided_at = datetime.now(UTC)
    return mapping


def describe_item_id(run: TieOutRun, item_id: str) -> str:
    """Human-readable label for a Figure or TBAccount ID (used in CLI/UI review queues)."""
    fig = run.figure_by_id(item_id)
    if fig is not None:
        col = fig.column_header or fig.column.value
        return f"{fig.label} [{fig.section or fig.statement_or_note_id} / {col}] ({fig.id})"
    acct = run.tb_by_id(item_id) or run.tb_by_number(item_id)
    if acct is not None:
        ls = f" / {acct.lead_sheet_ref}" if acct.lead_sheet_ref else ""
        return f"TB {acct.number} {acct.name}{ls} ({acct.id})"
    return item_id


def export_review_queue(run: TieOutRun, path: Path) -> Path:
    """Export all pending-review mappings to an editable JSON file for offline review."""
    pending = get_pending_mappings(run)
    items: list[dict[str, Any]] = []
    for m in pending:
        items.append(
            {
                "mapping_id": m.id,
                "relation": m.relation.value,
                "confidence": m.confidence,
                "rationale": m.rationale,
                "from_ids": m.from_ids,
                "from_labels": [describe_item_id(run, fid) for fid in m.from_ids],
                "to_ids": m.to_ids,
                "to_labels": [describe_item_id(run, tid) for tid in m.to_ids],
                "signs": m.signs,
                "action": "pending",
            }
        )
    payload = {
        "run_id": run.run_id,
        "exported_at": datetime.now(UTC).isoformat(),
        "instructions": (
            "Change action from 'pending' to 'accept', 'reject', or 'edit' "
            "(updating from_ids/to_ids/signs)."
        ),
        "items": items,
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return path


def import_review_decisions(run: TieOutRun, path: Path) -> int:
    """Import human decisions from an exported review JSON file into `run`."""
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"Review file is not valid JSON: {exc}") from exc
    if not isinstance(payload, dict):
        raise ValueError("Review file top-level JSON must be an object with 'run_id' and 'items'.")

    exported_run_id = payload.get("run_id")
    if exported_run_id != run.run_id:
        raise ValueError(
            f"Review file run_id {exported_run_id!r} does not match target run_id {run.run_id!r}."
        )

    items = payload.get("items", [])
    if not isinstance(items, list):
        raise ValueError("Review file 'items' field must be a list.")

    # Validate ALL items before mutating `run` so a malformed file leaves run state untouched.
    validated: list[dict[str, Any]] = []
    for idx, item in enumerate(items):
        if not isinstance(item, dict):
            raise ValueError(f"Review item #{idx} must be a JSON object.")
        if (
            "mapping_id" not in item
            or not isinstance(item["mapping_id"], str)
            or not item["mapping_id"].strip()
        ):
            raise ValueError(f"Review item #{idx} is missing a valid string 'mapping_id'.")
        mid = item["mapping_id"].strip()
        existing = next((m for m in run.mappings if m.id == mid), None)
        if existing is None:
            raise ValueError(f"Review item #{idx} references unknown mapping_id {mid!r}.")

        action = str(item.get("action", "")).strip().lower()
        if action not in ("pending", "accept", "reject", "edit", ""):
            raise ValueError(
                f"Review item #{idx} ({mid}) has invalid action {action!r}; "
                "expected 'accept', 'reject', 'edit', or 'pending'."
            )
        if action in ("pending", ""):
            continue

        raw_from = item.get("from_ids")
        raw_to = item.get("to_ids")
        raw_signs = item.get("signs")
        raw_rationale = item.get("rationale")
        if raw_rationale is not None and not isinstance(raw_rationale, str):
            raise ValueError(f"Review item #{idx} ({mid}) 'rationale' must be a string.")
        if raw_from is not None and (
            not isinstance(raw_from, list) or not all(isinstance(x, str) for x in raw_from)
        ):
            raise ValueError(f"Review item #{idx} ({mid}) 'from_ids' must be a list of strings.")
        if raw_to is not None and (
            not isinstance(raw_to, list) or not all(isinstance(x, str) for x in raw_to)
        ):
            raise ValueError(f"Review item #{idx} ({mid}) 'to_ids' must be a list of strings.")
        if raw_signs is not None and not isinstance(raw_signs, dict):
            raise ValueError(f"Review item #{idx} ({mid}) 'signs' must be a JSON object.")

        if action == "accept" and (
            (raw_from is not None and list(raw_from) != list(existing.from_ids))
            or (raw_to is not None and list(raw_to) != list(existing.to_ids))
            or (raw_signs is not None and dict(raw_signs) != dict(existing.signs))
        ):
            raise ValueError(
                f"Review item #{idx} ({mid}) changed from_ids/to_ids/signs while action is "
                "'accept'; set action to 'edit' to apply modifications."
            )

        validated.append(
            {
                "mid": mid,
                "action": action,
                "from_ids": raw_from,
                "to_ids": raw_to,
                "signs": raw_signs,
                "rationale": raw_rationale,
            }
        )

    applied = 0
    for entry in validated:
        apply_review_decision(
            run,
            entry["mid"],
            entry["action"],
            from_ids=entry["from_ids"],
            to_ids=entry["to_ids"],
            signs=entry["signs"],
            rationale=entry["rationale"],
        )
        applied += 1
    return applied
