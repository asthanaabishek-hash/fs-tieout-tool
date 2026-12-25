"""Mechanical tie-out checks (checks 1 through 6 in section 4.5).

1. Footing: columns sum vertically to subtotals and totals.
2. Cross-casting: rows sum horizontally across columns.
3. Note to face: note table totals agree to face statement lines.
4. FS to TB + posted AJEs: FS lines equal mapped TB accounts + posted AJEs.
5. TB integrity: debits equal credits before and after posted AJEs.
6. PY comparatives: draft PY figures agree to PY FS CY figures.
"""

from __future__ import annotations

from decimal import Decimal

from tieout.engine.common import (
    collect_locations,
    compute_adjusted_tb,
    evaluate_difference,
    format_status_reason,
    format_tb_reference,
    format_unit_amount,
    make_not_performed,
    resolve_figures,
    resolve_tickmark,
    signed_figure_dollars,
)
from tieout.model import (
    AJEStatus,
    CheckResult,
    CheckStatus,
    CheckType,
    DocumentKind,
    Figure,
    Mapping,
    TBAccount,
    TieOutRun,
)


def check_footing(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
) -> CheckResult:
    """Check 1: Column component figures sum vertically to subtotal/total figure."""
    if len(set(mapping.from_ids)) != len(mapping.from_ids):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.FOOTING,
            description=f"Footing check for mapping {mapping.id}",
            reason="Not performed: duplicate component IDs in footing mapping",
            mapping=mapping,
        )
    components = resolve_figures(run, mapping.from_ids)
    targets = resolve_figures(run, mapping.to_ids)
    if components is None or targets is None or len(targets) != 1:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.FOOTING,
            description=f"Footing check for mapping {mapping.id}",
            reason="Not performed: referenced figure ID not found in run",
            mapping=mapping,
        )

    target = targets[0]
    expected = sum((signed_figure_dollars(f, mapping.signs) for f in components), Decimal("0"))
    actual = target.value_in_dollars
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    all_figs = [*components, target]
    reason = format_status_reason(
        status, diff, run.settings.tolerance, "Footing", run.settings.unit
    )

    return CheckResult(
        id=check_id,
        check_type=CheckType.FOOTING,
        description=f"Footing: {target.label} ({target.column_header or target.column.value})",
        inputs=[f"{f.label} ({f.id})" for f in components] + [f"Total: {target.label}"],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=reason,
        figure_ids=[f.id for f in all_figs],
        locations=collect_locations(all_figs),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark("F", status),
        metadata={"base_tickmark": "F", "target_figure_id": target.id},
    )


def check_cross_cast(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
) -> CheckResult:
    """Check 2: Row component figures sum horizontally across columns to row total."""
    if len(set(mapping.from_ids)) != len(mapping.from_ids):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.CROSS_CAST,
            description=f"Cross-cast check for mapping {mapping.id}",
            reason="Not performed: duplicate component IDs in cross-cast mapping",
            mapping=mapping,
        )
    components = resolve_figures(run, mapping.from_ids)
    targets = resolve_figures(run, mapping.to_ids)
    if components is None or targets is None or len(targets) != 1:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.CROSS_CAST,
            description=f"Cross-cast check for mapping {mapping.id}",
            reason="Not performed: referenced figure ID not found in run",
            mapping=mapping,
        )

    target = targets[0]
    expected = sum((signed_figure_dollars(f, mapping.signs) for f in components), Decimal("0"))
    actual = target.value_in_dollars
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    all_figs = [*components, target]
    reason = format_status_reason(
        status, diff, run.settings.tolerance, "Cross-cast", run.settings.unit
    )

    return CheckResult(
        id=check_id,
        check_type=CheckType.CROSS_CAST,
        description=f"Cross-cast: {target.label} ({target.column_header or target.column.value})",
        inputs=[f"{f.label} [{f.column_header or f.column.value}]" for f in components]
        + [f"Row total: {target.label} [{target.column_header or target.column.value}]"],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=reason,
        figure_ids=[f.id for f in all_figs],
        locations=collect_locations(all_figs),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark("X", status),
        metadata={"base_tickmark": "X", "target_figure_id": target.id},
    )


def check_note_to_face(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
) -> CheckResult:
    """Check 3: Note table total(s) agree to face statement line(s)."""
    if len(mapping.from_ids) != len(set(mapping.from_ids)) or len(mapping.to_ids) != len(
        set(mapping.to_ids)
    ):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.NOTE_TO_FACE,
            description=f"Note-to-face check for mapping {mapping.id}",
            reason="Not performed: mapping contains duplicate figure IDs",
            mapping=mapping,
        )
    note_figs = resolve_figures(run, mapping.from_ids)
    face_figs = resolve_figures(run, mapping.to_ids)
    if note_figs is None or face_figs is None or not note_figs or not face_figs:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.NOTE_TO_FACE,
            description=f"Note-to-face check for mapping {mapping.id}",
            reason="Not performed: referenced figure ID not found in run",
            mapping=mapping,
        )

    expected = sum((signed_figure_dollars(f, mapping.signs) for f in note_figs), Decimal("0"))
    actual = sum((signed_figure_dollars(f, mapping.signs) for f in face_figs), Decimal("0"))
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    all_figs = [*note_figs, *face_figs]

    note_num = _infer_note_number(run, mapping, note_figs)
    base_tm = f"N{note_num}" if note_num else "N"
    reason = format_status_reason(
        status, diff, run.settings.tolerance, f"Note {note_num or '?'} to face", run.settings.unit
    )

    face_label = ", ".join(f.label for f in face_figs)
    note_label = ", ".join(f.label for f in note_figs)
    return CheckResult(
        id=check_id,
        check_type=CheckType.NOTE_TO_FACE,
        description=f"Note {note_num or '?'} ({note_label}) to face ({face_label})",
        inputs=[f"Note: {f.label} ({f.id})" for f in note_figs]
        + [f"Face: {f.label} ({f.id})" for f in face_figs],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=reason,
        figure_ids=[f.id for f in all_figs],
        locations=collect_locations(all_figs),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark(base_tm, status),
        metadata={"base_tickmark": base_tm, "note_number": note_num},
    )


def check_fs_to_tb(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
    adjusted_tb: dict[str, Decimal] | None = None,
) -> CheckResult:
    """Check 4: FS line agrees to sum of mapped TB accounts plus posted AJEs."""
    fs_figs = resolve_figures(run, mapping.from_ids)
    if fs_figs is None or len(fs_figs) != 1:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.FS_TO_TB,
            description=f"FS to TB check for mapping {mapping.id}",
            reason="Not performed: referenced FS figure ID not found in run",
            mapping=mapping,
        )
    fs_fig = fs_figs[0]

    if not run.tb_accounts:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.FS_TO_TB,
            description=f"FS to TB: {fs_fig.label}",
            reason="Not performed: Trial balance not provided",
            inputs=[f"{fs_fig.label} ({fs_fig.id})"],
            figures=[fs_fig],
            mapping=mapping,
        )

    if len(mapping.to_ids) != len(set(mapping.to_ids)):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.FS_TO_TB,
            description=f"FS to TB: {fs_fig.label}",
            reason="Not performed: mapping contains duplicate TB account references",
            inputs=[f"{fs_fig.label} ({fs_fig.id})"],
            figures=[fs_fig],
            mapping=mapping,
        )

    tb_accounts = _resolve_tb_accounts(run, mapping.to_ids)
    if tb_accounts is None or not tb_accounts:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.FS_TO_TB,
            description=f"FS to TB: {fs_fig.label}",
            reason="Not performed: referenced TB account ID not found in run",
            inputs=[f"{fs_fig.label} ({fs_fig.id})"],
            figures=[fs_fig],
            mapping=mapping,
        )

    if len({a.number for a in tb_accounts}) != len(tb_accounts):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.FS_TO_TB,
            description=f"FS to TB: {fs_fig.label}",
            reason="Not performed: mapping references the same TB account multiple times",
            inputs=[f"{fs_fig.label} ({fs_fig.id})"],
            figures=[fs_fig],
            mapping=mapping,
        )

    adj = adjusted_tb if adjusted_tb is not None else compute_adjusted_tb(run.tb_accounts, run.ajes)
    credit_normal = bool(mapping.metadata.get("credit_normal", False))
    default_sign = -1 if credit_normal else 1

    expected = Decimal("0")
    for acct in tb_accounts:
        acct_bal = adj.get(acct.number, acct.balance)
        sign = mapping.signs.get(acct.id, mapping.signs.get(acct.number, default_sign))
        expected += acct_bal * Decimal(sign)

    actual = fs_fig.value_in_dollars
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    base_tm, tb_refs = format_tb_reference(tb_accounts)
    reason = format_status_reason(
        status, diff, run.settings.tolerance, f"FS to TB ({base_tm})", run.settings.unit
    )

    return CheckResult(
        id=check_id,
        check_type=CheckType.FS_TO_TB,
        description=f"FS to TB ({base_tm}): {fs_fig.label}",
        inputs=[f"FS: {fs_fig.label} ({fs_fig.id})"]
        + [f"TB {a.number} {a.name}" for a in tb_accounts],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=reason,
        figure_ids=[fs_fig.id],
        locations=collect_locations([fs_fig]),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark(base_tm, status),
        tb_refs=tb_refs,
        metadata={
            "base_tickmark": base_tm,
            "tb_account_numbers": [a.number for a in tb_accounts],
        },
    )


def check_tb_integrity(
    run: TieOutRun,
    start_index: int,
) -> list[CheckResult]:
    """Check 5: Trial balance debits equal credits, both before and after posted AJEs."""
    results: list[CheckResult] = []
    if not run.tb_accounts:
        next_idx = start_index
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.TB_INTEGRITY,
                description="Trial balance integrity (pre-AJE)",
                reason="Not performed: Trial balance not provided",
            )
        )
        next_idx += 1

        # Even without a TB, verify every posted AJE itself balances (debits == credits).
        posted_ajes = [aje for aje in run.ajes if aje.status is AJEStatus.POSTED]
        for aje in posted_ajes:
            aje_dr = sum((line.debit for line in aje.lines), Decimal("0"))
            aje_cr = sum((line.credit for line in aje.lines), Decimal("0"))
            diff_aje, status_aje = evaluate_difference(aje_dr, aje_cr, run.settings.tolerance)
            results.append(
                CheckResult(
                    id=f"CHK-{next_idx:03d}",
                    check_type=CheckType.TB_INTEGRITY,
                    description=f"Posted AJE {aje.entry_number} integrity (debits equal credits)",
                    inputs=[f"AJE {aje.entry_number} ({len(aje.lines)} lines)"],
                    expected=aje_dr,
                    actual=aje_cr,
                    difference=diff_aje,
                    status=status_aje,
                    reason=format_status_reason(
                        status_aje,
                        diff_aje,
                        run.settings.tolerance,
                        f"AJE {aje.entry_number}",
                        run.settings.unit,
                    ),
                    tickmark_code=resolve_tickmark("TB", status_aje),
                    metadata={"stage": "posted_aje", "aje_number": aje.entry_number},
                )
            )
            next_idx += 1

        has_aje_input = bool(run.ajes) or run.has_document(DocumentKind.AJE)
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.TB_INTEGRITY,
                description="Trial balance integrity (post-AJE)",
                reason=(
                    "Not performed: Trial balance not provided"
                    if has_aje_input
                    else "Not performed: AJEs not provided"
                ),
            )
        )
        return results

    next_idx = start_index

    # 5a: Pre-AJE TB sum of signed balances must equal 0 (debits == credits)
    pre_net = sum((acct.balance for acct in run.tb_accounts), Decimal("0"))
    pre_debits = sum((acct.debit for acct in run.tb_accounts), Decimal("0"))
    pre_credits = sum((acct.credit for acct in run.tb_accounts), Decimal("0"))
    # If debit/credit columns are populated, compare total debits vs total credits directly;
    # otherwise compare net balance against 0.
    if pre_debits != Decimal("0") or pre_credits != Decimal("0"):
        expected_pre = pre_debits
        actual_pre = pre_credits
        diff_pre, status_pre = evaluate_difference(expected_pre, actual_pre, run.settings.tolerance)
        # Also catch if signed balance net differs from debits - credits
        if status_pre is CheckStatus.PASS and abs(pre_net) > run.settings.tolerance:
            expected_pre = Decimal("0")
            actual_pre = pre_net
            diff_pre, status_pre = evaluate_difference(
                expected_pre, actual_pre, run.settings.tolerance
            )
    else:
        expected_pre = Decimal("0")
        actual_pre = pre_net
        diff_pre, status_pre = evaluate_difference(expected_pre, actual_pre, run.settings.tolerance)

    results.append(
        CheckResult(
            id=f"CHK-{next_idx:03d}",
            check_type=CheckType.TB_INTEGRITY,
            description="Trial balance integrity (pre-AJE: debits equal credits)",
            inputs=[f"{len(run.tb_accounts)} TB accounts"],
            expected=expected_pre,
            actual=actual_pre,
            difference=diff_pre,
            status=status_pre,
            reason=format_status_reason(
                status_pre, diff_pre, run.settings.tolerance, "Pre-AJE TB", run.settings.unit
            ),
            tickmark_code=resolve_tickmark("TB", status_pre),
            metadata={"stage": "pre_aje"},
        )
    )
    next_idx += 1

    # 5b: Each posted AJE must itself balance
    posted_ajes = [aje for aje in run.ajes if aje.status is AJEStatus.POSTED]
    for aje in posted_ajes:
        aje_dr = sum((line.debit for line in aje.lines), Decimal("0"))
        aje_cr = sum((line.credit for line in aje.lines), Decimal("0"))
        diff_aje, status_aje = evaluate_difference(aje_dr, aje_cr, run.settings.tolerance)
        results.append(
            CheckResult(
                id=f"CHK-{next_idx:03d}",
                check_type=CheckType.TB_INTEGRITY,
                description=f"Posted AJE {aje.entry_number} integrity (debits equal credits)",
                inputs=[f"AJE {aje.entry_number} ({len(aje.lines)} lines)"],
                expected=aje_dr,
                actual=aje_cr,
                difference=diff_aje,
                status=status_aje,
                reason=format_status_reason(
                    status_aje,
                    diff_aje,
                    run.settings.tolerance,
                    f"AJE {aje.entry_number}",
                    run.settings.unit,
                ),
                tickmark_code=resolve_tickmark("TB", status_aje),
                metadata={"stage": "posted_aje", "aje_number": aje.entry_number},
            )
        )
        next_idx += 1

    # 5c: Post-AJE adjusted TB must balance to 0 (only when AJE input was provided)
    has_aje_input = bool(run.ajes) or run.has_document(DocumentKind.AJE)
    if not has_aje_input:
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.TB_INTEGRITY,
                description="Trial balance integrity (post-AJE: adjusted debits equal credits)",
                reason="Not performed: AJEs not provided",
            )
        )
    else:
        adjusted = compute_adjusted_tb(run.tb_accounts, run.ajes)
        post_net = sum(adjusted.values(), Decimal("0"))
        diff_post, status_post = evaluate_difference(Decimal("0"), post_net, run.settings.tolerance)
        results.append(
            CheckResult(
                id=f"CHK-{next_idx:03d}",
                check_type=CheckType.TB_INTEGRITY,
                description="Trial balance integrity (post-AJE: adjusted debits equal credits)",
                inputs=[f"{len(adjusted)} adjusted TB accounts", f"{len(posted_ajes)} posted AJEs"],
                expected=Decimal("0"),
                actual=post_net,
                difference=diff_post,
                status=status_post,
                reason=format_status_reason(
                    status_post,
                    diff_post,
                    run.settings.tolerance,
                    "Post-AJE TB",
                    run.settings.unit,
                ),
                tickmark_code=resolve_tickmark("TB", status_post),
                metadata={"stage": "post_aje"},
            )
        )

    return results


def check_py_comparative(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
) -> CheckResult:
    """Check 6: Draft PY comparative figure agrees to PY FS current-year figure."""
    draft_figs = resolve_figures(run, mapping.from_ids)
    py_figs = resolve_figures(run, mapping.to_ids)
    if draft_figs is None or len(draft_figs) != 1:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.PY_COMPARATIVE,
            description=f"PY comparative check for mapping {mapping.id}",
            reason="Not performed: draft PY figure ID not found in run",
            mapping=mapping,
        )
    draft_fig = draft_figs[0]

    if py_figs is None or not py_figs:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.PY_COMPARATIVE,
            description=f"PY comparative: {draft_fig.label}",
            reason="Not performed: Prior year FS not provided",
            inputs=[f"Draft PY: {draft_fig.label}"],
            figures=[draft_fig],
            mapping=mapping,
        )

    # Reject comparing figures from the same document (no genuine PY FS source)
    if any(
        pf.source_location.document_id == draft_fig.source_location.document_id for pf in py_figs
    ):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.PY_COMPARATIVE,
            description=f"PY comparative: {draft_fig.label}",
            reason="Not performed: PY comparative target must come from Prior Year FS document",
            inputs=[f"Draft PY: {draft_fig.label}"],
            figures=[draft_fig],
            mapping=mapping,
        )

    expected = sum((signed_figure_dollars(f, mapping.signs) for f in py_figs), Decimal("0"))
    actual = draft_fig.value_in_dollars
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    all_figs = [draft_fig, *py_figs]

    if status is CheckStatus.EXCEPTION:
        diff_fmt = format_unit_amount(diff, run.settings.unit)
        reason = (
            f"PY comparative mismatch of {diff_fmt} ({run.settings.unit.display_label}) "
            "- possible reclassification or PY adjustment"
        )
    else:
        reason = format_status_reason(
            status, diff, run.settings.tolerance, "PY comparative", run.settings.unit
        )

    return CheckResult(
        id=check_id,
        check_type=CheckType.PY_COMPARATIVE,
        description=f"PY comparative: {draft_fig.label}",
        inputs=[f"Draft PY: {draft_fig.label} ({draft_fig.id})"]
        + [f"PY FS: {f.label} ({f.id})" for f in py_figs],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=reason,
        figure_ids=[f.id for f in all_figs],
        locations=collect_locations(all_figs),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark("PY", status),
        metadata={"base_tickmark": "PY"},
    )


def _resolve_tb_accounts(run: TieOutRun, ids: list[str]) -> list[TBAccount] | None:
    """Resolve TB account IDs from run.tb_accounts OR accounts introduced by posted AJEs."""
    aje_only: dict[str, TBAccount] = {}
    for aje in run.ajes:
        if aje.status is not AJEStatus.POSTED:
            continue
        for line in aje.lines:
            no = line.account_number
            if no not in aje_only:
                aje_only[no] = TBAccount(
                    id=f"tb_{no}",
                    number=no,
                    name=line.account_name or f"AJE Account {no}",
                    balance=Decimal("0"),
                )

    resolved: list[TBAccount] = []
    for tid in ids:
        acct = run.tb_by_id(tid) or run.tb_by_number(tid)
        if acct is None:
            stripped = tid.removeprefix("tb_")
            acct = aje_only.get(stripped) or aje_only.get(tid)
        if acct is None:
            return None
        resolved.append(acct)
    return resolved


def _infer_note_number(
    run: TieOutRun,
    mapping: Mapping,
    note_figs: list[Figure],
) -> str:
    meta_num = mapping.metadata.get("note_number")
    if meta_num:
        return str(meta_num)
    for fig in note_figs:
        if fig.statement_or_note_id:
            note = run.note_by_id(fig.statement_or_note_id)
            if note is not None and note.number:
                return note.number
    return ""
