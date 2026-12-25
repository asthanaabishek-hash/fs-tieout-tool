"""Top-level deterministic runner executing all 13 check families on a TieOutRun."""

from __future__ import annotations

from decimal import Decimal

from tieout.engine.common import compute_adjusted_tb, make_not_performed
from tieout.engine.consistency import (
    check_balance_sheet_balance,
    check_cash_agreement,
    check_depreciation_agreement,
    check_net_income_agreement,
    check_retained_earnings,
    check_rollforward,
    check_same_as,
)
from tieout.engine.mechanical import (
    check_cross_cast,
    check_footing,
    check_fs_to_tb,
    check_note_to_face,
    check_py_comparative,
    check_tb_integrity,
)
from tieout.model import (
    CheckResult,
    CheckType,
    DocumentKind,
    Mapping,
    MappingRelation,
    MappingStatus,
    TieOutRun,
)

_RELATION_TO_CHECK_TYPE: dict[MappingRelation, CheckType] = {
    MappingRelation.FOOTING: CheckType.FOOTING,
    MappingRelation.CROSS_CAST: CheckType.CROSS_CAST,
    MappingRelation.NOTE_TO_FACE: CheckType.NOTE_TO_FACE,
    MappingRelation.FS_TO_TB: CheckType.FS_TO_TB,
    MappingRelation.PY_COMPARATIVE: CheckType.PY_COMPARATIVE,
    MappingRelation.BALANCE_SHEET_EQUATION: CheckType.BALANCE_SHEET_BALANCE,
    MappingRelation.NET_INCOME_AGREEMENT: CheckType.NET_INCOME_AGREEMENT,
    MappingRelation.CASH_AGREEMENT: CheckType.CASH_AGREEMENT,
    MappingRelation.ROLLFORWARD: CheckType.ROLLFORWARD,
    MappingRelation.DEPRECIATION_AGREEMENT: CheckType.DEPRECIATION_AGREEMENT,
    MappingRelation.RETAINED_EARNINGS: CheckType.RETAINED_EARNINGS,
    MappingRelation.SAME_AS: CheckType.SAME_AS,
}


def run_tie_engine(run: TieOutRun) -> list[CheckResult]:
    """Execute every applicable tie-out check on `run` and store results in `run.checks`.

    Missing optional inputs (TB, PY FS) produce explicit `Not performed` checks and never
    fail silently or skip silently. Rejected or pending mappings also produce explicit
    `Not performed` checks.
    """
    results: list[CheckResult] = []
    next_idx = 1

    # 1. Trial balance integrity (Check 5) — always emitted (runs or Not performed)
    tb_checks = check_tb_integrity(run, start_index=next_idx)
    results.extend(tb_checks)
    next_idx += len(tb_checks)

    adjusted_tb = compute_adjusted_tb(run.tb_accounts, run.ajes) if run.tb_accounts else None

    has_fs_to_tb_mapping = False
    has_py_comp_mapping = False

    # 2. Mapping-driven checks (Checks 1-4, 6-13)
    for mapping in run.mappings:
        if mapping.relation is MappingRelation.FS_TO_TB:
            has_fs_to_tb_mapping = True
        elif mapping.relation is MappingRelation.PY_COMPARATIVE:
            has_py_comp_mapping = True

        if mapping.status is MappingStatus.REJECTED:
            results.append(
                _not_performed_for_mapping(
                    run,
                    mapping,
                    f"CHK-{next_idx:03d}",
                    "Not performed: mapping rejected by reviewer",
                )
            )
            next_idx += 1
            continue

        if mapping.status is MappingStatus.PENDING_REVIEW:
            results.append(
                _not_performed_for_mapping(
                    run,
                    mapping,
                    f"CHK-{next_idx:03d}",
                    "Not performed: mapping pending human review",
                )
            )
            next_idx += 1
            continue

        emitted = _dispatch_mapping(run, mapping, next_idx, adjusted_tb)
        results.extend(emitted)
        next_idx += len(emitted)

    # 3. Guarantee missing-input and unmapped-family Not Performed records are never omitted
    seen_types = {c.check_type for c in results}
    has_tb = bool(run.tb_accounts)
    has_py_doc = run.has_document(DocumentKind.PY_FS)

    if not has_tb and not has_fs_to_tb_mapping:
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.FS_TO_TB,
                description="Financial statements to Trial Balance tie-out",
                reason="Not performed: Trial balance not provided",
            )
        )
        seen_types.add(CheckType.FS_TO_TB)
        next_idx += 1

    if not has_py_doc and not has_py_comp_mapping:
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.PY_COMPARATIVE,
                description="Prior year comparative figures tie-out",
                reason="Not performed: Prior year FS not provided",
            )
        )
        seen_types.add(CheckType.PY_COMPARATIVE)
        next_idx += 1

    # Surface ALL unmapped applicable check families AND any failed mapping tasks so nothing
    # is ever silently omitted.
    draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
    failed_tasks = (
        draft_doc.metadata.get("failed_mapping_tasks", []) if draft_doc is not None else []
    )
    failed_task_names = {
        str(ft.get("task", "")) if isinstance(ft, dict) else str(ft) for ft in failed_tasks if ft
    }

    draft_id = draft_doc.id if draft_doc is not None else None
    draft_figures = (
        [f for f in run.figures if f.source_location.document_id == draft_id]
        if draft_id is not None
        else list(run.figures)
    )
    draft_notes = (
        [n for n in run.notes if n.document_id == draft_id]
        if draft_id is not None
        else list(run.notes)
    )
    has_draft_figures = bool(draft_figures)
    has_draft_notes = bool(draft_notes)
    all_families: list[tuple[CheckType, str, bool, str]] = [
        (CheckType.FOOTING, "Table footing checks", True, "table_structure"),
        (CheckType.CROSS_CAST, "Table cross-cast checks", True, "table_structure"),
        (CheckType.NOTE_TO_FACE, "Note totals to face statements", True, "note_to_face"),
        (
            CheckType.FS_TO_TB,
            "Financial statements to Trial Balance tie-out",
            has_tb,
            "fs_to_tb",
        ),
        (
            CheckType.PY_COMPARATIVE,
            "Prior year comparative figures tie-out",
            has_py_doc,
            "py_comparative",
        ),
        (CheckType.BALANCE_SHEET_BALANCE, "Balance sheet balance check", True, "same_concept"),
        (
            CheckType.NET_INCOME_AGREEMENT,
            "Net income agreement across statements",
            True,
            "same_concept",
        ),
        (
            CheckType.CASH_AGREEMENT,
            "Cash agreement (CF to Balance Sheet)",
            True,
            "same_concept",
        ),
        (CheckType.ROLLFORWARD, "Roll-forward reconciliation checks", True, "table_structure"),
        (
            CheckType.DEPRECIATION_AGREEMENT,
            "Depreciation and amortization agreement",
            True,
            "same_concept",
        ),
        (CheckType.RETAINED_EARNINGS, "Retained earnings reconciliation", True, "same_concept"),
        (
            CheckType.SAME_AS,
            "General internal consistency (same concept)",
            True,
            "same_concept",
        ),
    ]
    note_driven = {
        CheckType.NOTE_TO_FACE,
        CheckType.ROLLFORWARD,
        CheckType.DEPRECIATION_AGREEMENT,
    }
    for ctype, desc, applicable, task_name in all_families:
        if (applicable or task_name in failed_task_names) and ctype not in seen_types:
            if not has_draft_figures:
                reason = "Not performed: no figures extracted from draft financial statements"
            elif task_name in failed_task_names:
                reason = (
                    f"Not performed: AI mapping task '{task_name}' failed validation "
                    "and requires manual review"
                )
            elif ctype in note_driven and not has_draft_notes:
                reason = "Not performed: no note tables detected in draft financial statements"
            else:
                reason = f"Not performed: no mappings available for {ctype.value}"
            results.append(
                make_not_performed(
                    check_id=f"CHK-{next_idx:03d}",
                    check_type=ctype,
                    description=desc,
                    reason=reason,
                )
            )
            seen_types.add(ctype)
            next_idx += 1

    run.checks = results
    return results


def _dispatch_mapping(
    run: TieOutRun,
    mapping: Mapping,
    start_index: int,
    adjusted_tb: dict[str, Decimal] | None,
) -> list[CheckResult]:
    cid = f"CHK-{start_index:03d}"
    rel = mapping.relation

    if rel is MappingRelation.FOOTING:
        return [check_footing(run, mapping, cid)]
    if rel is MappingRelation.CROSS_CAST:
        return [check_cross_cast(run, mapping, cid)]
    if rel is MappingRelation.NOTE_TO_FACE:
        return [check_note_to_face(run, mapping, cid)]
    if rel is MappingRelation.FS_TO_TB:
        return [check_fs_to_tb(run, mapping, cid, adjusted_tb=adjusted_tb)]
    if rel is MappingRelation.PY_COMPARATIVE:
        return [check_py_comparative(run, mapping, cid)]
    if rel is MappingRelation.BALANCE_SHEET_EQUATION:
        return [check_balance_sheet_balance(run, mapping, cid)]
    if rel is MappingRelation.NET_INCOME_AGREEMENT:
        return check_net_income_agreement(run, mapping, start_index)
    if rel is MappingRelation.CASH_AGREEMENT:
        return [check_cash_agreement(run, mapping, cid)]
    if rel is MappingRelation.ROLLFORWARD:
        return check_rollforward(run, mapping, start_index)
    if rel is MappingRelation.DEPRECIATION_AGREEMENT:
        return check_depreciation_agreement(run, mapping, start_index)
    if rel is MappingRelation.RETAINED_EARNINGS:
        return [check_retained_earnings(run, mapping, cid)]
    if rel is MappingRelation.SAME_AS:
        return check_same_as(run, mapping, start_index)

    return [
        make_not_performed(
            check_id=cid,
            check_type=CheckType.SAME_AS,
            description=f"Unsupported mapping relation {rel}",
            reason=f"Not performed: unsupported mapping relation {rel}",
            mapping=mapping,
        )
    ]


def _not_performed_for_mapping(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
    reason: str,
) -> CheckResult:
    check_type = _RELATION_TO_CHECK_TYPE.get(mapping.relation, CheckType.SAME_AS)
    figs = [f for fid in (*mapping.from_ids, *mapping.to_ids) if (f := run.figure_by_id(fid))]
    return make_not_performed(
        check_id=check_id,
        check_type=check_type,
        description=f"{check_type.value}: mapping {mapping.id}",
        reason=reason,
        inputs=[f"{f.label} ({f.id})" for f in figs],
        figures=figs,
        mapping=mapping,
    )
