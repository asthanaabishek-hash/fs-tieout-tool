"""Internal consistency checks (checks 7 through 13 in section 4.5).

7. Balance sheet balances: Assets = Liabilities + Equity.
8. Net income agrees across Income Statement, Equity Statement, Cash Flow, and notes.
9. Cash agreement: Ending cash on CF = Cash (+ Restricted Cash) on BS; Beginning cash = PY ending.
10. Roll-forwards: Opening = PY closing, and Opening + Movements = Closing.
11. Depreciation and amortization agree across PPE/Intangibles notes, CF, and IS.
12. Retained earnings: Opening + Net Income - Dividends +/- Other = Closing.
13. General same_as: every figure linked as same concept must be equal everywhere it appears.
"""

from __future__ import annotations

import re
from decimal import Decimal

from tieout.engine.common import (
    collect_locations,
    evaluate_difference,
    format_status_reason,
    make_not_performed,
    resolve_figures,
    resolve_tickmark,
    signed_figure_dollars,
)
from tieout.model import (
    CheckResult,
    CheckType,
    ColumnPeriod,
    DocumentKind,
    Figure,
    Mapping,
    TieOutRun,
)


def check_balance_sheet_balance(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
) -> CheckResult:
    """Check 7: Total Assets equals Total Liabilities + Total Equity (or Total L&E)."""
    if len(mapping.from_ids) != len(set(mapping.from_ids)) or len(mapping.to_ids) != len(
        set(mapping.to_ids)
    ):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.BALANCE_SHEET_BALANCE,
            description=f"Balance sheet balance for mapping {mapping.id}",
            reason="Not performed: mapping contains duplicate figure IDs",
            mapping=mapping,
        )
    assets_figs = resolve_figures(run, mapping.from_ids)
    le_figs = resolve_figures(run, mapping.to_ids)
    if assets_figs is None or le_figs is None or not assets_figs or not le_figs:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.BALANCE_SHEET_BALANCE,
            description=f"Balance sheet balance for mapping {mapping.id}",
            reason="Not performed: referenced balance sheet figure ID not found in run",
            mapping=mapping,
        )

    expected = sum((signed_figure_dollars(f, mapping.signs) for f in le_figs), Decimal("0"))
    actual = sum((signed_figure_dollars(f, mapping.signs) for f in assets_figs), Decimal("0"))
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    all_figs = [*assets_figs, *le_figs]
    period = assets_figs[0].column_header or assets_figs[0].column.value

    return CheckResult(
        id=check_id,
        check_type=CheckType.BALANCE_SHEET_BALANCE,
        description=f"Balance sheet balances ({period}): Assets = Liabilities + Equity",
        inputs=[f"{f.label} ({f.id})" for f in all_figs],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=format_status_reason(
            status, diff, run.settings.tolerance, "Balance sheet", run.settings.unit
        ),
        figure_ids=[f.id for f in all_figs],
        locations=collect_locations(all_figs),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark("=", status),
        metadata={"base_tickmark": "=", "period": period},
    )


def check_net_income_agreement(
    run: TieOutRun,
    mapping: Mapping,
    start_index: int,
) -> list[CheckResult]:
    """Check 8: Net income agrees across IS, Equity Statement, Cash Flow, and notes."""
    return _check_pairwise_equality(
        run=run,
        mapping=mapping,
        check_type=CheckType.NET_INCOME_AGREEMENT,
        label_prefix="Net income agreement",
        start_index=start_index,
    )


def check_cash_agreement(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
) -> CheckResult:
    """Check 9: Ending cash on CF equals Cash (+ Restricted Cash) on BS; Beginning = PY ending."""
    if len(mapping.from_ids) != len(set(mapping.from_ids)) or len(mapping.to_ids) != len(
        set(mapping.to_ids)
    ):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.CASH_AGREEMENT,
            description=f"Cash agreement for mapping {mapping.id}",
            reason="Not performed: mapping contains duplicate figure IDs",
            mapping=mapping,
        )
    cf_figs = resolve_figures(run, mapping.from_ids)
    bs_figs = resolve_figures(run, mapping.to_ids)
    if cf_figs is None or bs_figs is None or not cf_figs or not bs_figs:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.CASH_AGREEMENT,
            description=f"Cash agreement for mapping {mapping.id}",
            reason="Not performed: referenced cash figure ID not found in run",
            mapping=mapping,
        )

    expected = sum((signed_figure_dollars(f, mapping.signs) for f in bs_figs), Decimal("0"))
    actual = sum((signed_figure_dollars(f, mapping.signs) for f in cf_figs), Decimal("0"))
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    all_figs = [*cf_figs, *bs_figs]
    subtype = str(mapping.metadata.get("subtype", "ending_cash"))
    label = (
        "Beginning cash agrees to PY ending cash"
        if subtype == "beginning_cash"
        else "Ending cash on CF agrees to Balance Sheet cash"
    )

    return CheckResult(
        id=check_id,
        check_type=CheckType.CASH_AGREEMENT,
        description=label,
        inputs=[f"{f.label} ({f.id})" for f in all_figs],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=format_status_reason(status, diff, run.settings.tolerance, label, run.settings.unit),
        figure_ids=[f.id for f in all_figs],
        locations=collect_locations(all_figs),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark("=", status),
        metadata={"base_tickmark": "=", "subtype": subtype},
    )


def check_rollforward(
    run: TieOutRun,
    mapping: Mapping,
    start_index: int,
) -> list[CheckResult]:
    """Check 10: Roll-forward checks (opening = PY closing AND opening + movements = closing)."""
    results: list[CheckResult] = []
    next_idx = start_index

    if len(set(mapping.from_ids)) != len(mapping.from_ids):
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.ROLLFORWARD,
                description=f"Roll-forward check for mapping {mapping.id}",
                reason="Not performed: duplicate component IDs in roll-forward mapping",
                mapping=mapping,
            )
        )
        return results

    components = resolve_figures(run, mapping.from_ids)
    closing_figs = resolve_figures(run, mapping.to_ids)
    if components is None or closing_figs is None or not components or len(closing_figs) != 1:
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.ROLLFORWARD,
                description=f"Roll-forward check for mapping {mapping.id}",
                reason="Not performed: referenced roll-forward figure ID not found in run",
                mapping=mapping,
            )
        )
        return results

    # Identify opening balance deterministically (metadata opening_id -> ColumnPeriod.OPENING ->
    # label containing 'opening'/'beginning' -> fallback components[0]) regardless of LLM order.
    opening_fig = _select_opening_figure(components, mapping)
    closing_fig = closing_figs[0]
    subject = str(mapping.metadata.get("subject", closing_fig.label))

    # 10a: Opening + movements == Closing
    expected_close = sum(
        (signed_figure_dollars(f, mapping.signs) for f in components), Decimal("0")
    )
    actual_close = closing_fig.value_in_dollars
    diff_close, status_close = evaluate_difference(
        expected_close, actual_close, run.settings.tolerance
    )
    all_move_figs = [*components, closing_fig]
    results.append(
        CheckResult(
            id=f"CHK-{next_idx:03d}",
            check_type=CheckType.ROLLFORWARD,
            description=f"Roll-forward movements ({subject}): opening + movements = closing",
            inputs=[f"{f.label} ({f.id})" for f in all_move_figs],
            expected=expected_close,
            actual=actual_close,
            difference=diff_close,
            status=status_close,
            reason=format_status_reason(
                status_close,
                diff_close,
                run.settings.tolerance,
                f"Roll-forward ({subject})",
                run.settings.unit,
            ),
            figure_ids=[f.id for f in all_move_figs],
            locations=collect_locations(all_move_figs),
            mapping_id=mapping.id,
            tickmark_code=resolve_tickmark("X", status_close),
            metadata={"base_tickmark": "X", "subtype": "movements", "subject": subject},
        )
    )
    next_idx += 1

    # 10b: Opening == PY closing (rejecting self-referential py_closing_id!)
    py_closing_id = mapping.metadata.get("py_closing_id")
    if py_closing_id:
        py_cid_str = str(py_closing_id)
        if (
            py_cid_str == opening_fig.id
            or py_cid_str in mapping.from_ids
            or py_cid_str in mapping.to_ids
        ):
            results.append(
                make_not_performed(
                    check_id=f"CHK-{next_idx:03d}",
                    check_type=CheckType.ROLLFORWARD,
                    description=f"Roll-forward opening vs PY closing ({subject})",
                    reason="Not performed: self-referential py_closing_id is invalid",
                    inputs=[f"Opening: {opening_fig.label} ({opening_fig.id})"],
                    figures=[opening_fig],
                    mapping=mapping,
                )
            )
            return results
        py_closing_fig = run.figure_by_id(py_cid_str)
        if py_closing_fig is None:
            results.append(
                make_not_performed(
                    check_id=f"CHK-{next_idx:03d}",
                    check_type=CheckType.ROLLFORWARD,
                    description=f"Roll-forward opening vs PY closing ({subject})",
                    reason="Not performed: PY closing figure not provided",
                    inputs=[f"Opening: {opening_fig.label} ({opening_fig.id})"],
                    figures=[opening_fig],
                    mapping=mapping,
                )
            )
        else:
            expected_open = py_closing_fig.value_in_dollars
            actual_open = opening_fig.value_in_dollars
            diff_open, status_open = evaluate_difference(
                expected_open, actual_open, run.settings.tolerance
            )
            pair = [opening_fig, py_closing_fig]
            results.append(
                CheckResult(
                    id=f"CHK-{next_idx:03d}",
                    check_type=CheckType.ROLLFORWARD,
                    description=f"Roll-forward opening ({subject}) agrees to PY closing",
                    inputs=[
                        f"Opening: {opening_fig.label} ({opening_fig.id})",
                        f"PY closing: {py_closing_fig.label} ({py_closing_fig.id})",
                    ],
                    expected=expected_open,
                    actual=actual_open,
                    difference=diff_open,
                    status=status_open,
                    reason=format_status_reason(
                        status_open,
                        diff_open,
                        run.settings.tolerance,
                        f"Roll-forward opening vs PY closing ({subject})",
                        run.settings.unit,
                    ),
                    figure_ids=[f.id for f in pair],
                    locations=collect_locations(pair),
                    mapping_id=mapping.id,
                    tickmark_code=resolve_tickmark("PY", status_open),
                    metadata={
                        "base_tickmark": "PY",
                        "subtype": "opening_to_py_closing",
                        "subject": subject,
                    },
                )
            )
    else:
        reason = (
            "Not performed: Prior year FS not provided"
            if not run.has_document(DocumentKind.PY_FS)
            else "Not performed: PY closing figure not mapped for roll-forward"
        )
        results.append(
            make_not_performed(
                check_id=f"CHK-{next_idx:03d}",
                check_type=CheckType.ROLLFORWARD,
                description=f"Roll-forward opening vs PY closing ({subject})",
                reason=reason,
                inputs=[f"Opening: {opening_fig.label} ({opening_fig.id})"],
                figures=[opening_fig],
                mapping=mapping,
            )
        )

    return results


def check_depreciation_agreement(
    run: TieOutRun,
    mapping: Mapping,
    start_index: int,
) -> list[CheckResult]:
    """Check 11: Depreciation & amortization agree across PPE/intangibles notes, CF, and IS."""
    return _check_pairwise_equality(
        run=run,
        mapping=mapping,
        check_type=CheckType.DEPRECIATION_AGREEMENT,
        label_prefix="Depreciation and amortization agreement",
        start_index=start_index,
        allow_anchor_sum=True,
    )


def check_retained_earnings(
    run: TieOutRun,
    mapping: Mapping,
    check_id: str,
) -> CheckResult:
    """Check 12: Retained earnings roll-forward (Opening + NI - Dividends +/- Other = Closing)."""
    if len(mapping.from_ids) != len(set(mapping.from_ids)) or len(mapping.to_ids) != len(
        set(mapping.to_ids)
    ):
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.RETAINED_EARNINGS,
            description=f"Retained earnings check for mapping {mapping.id}",
            reason="Not performed: mapping contains duplicate component IDs",
            mapping=mapping,
        )
    components = resolve_figures(run, mapping.from_ids)
    closing_figs = resolve_figures(run, mapping.to_ids)
    if components is None or closing_figs is None or not components or len(closing_figs) != 1:
        return make_not_performed(
            check_id=check_id,
            check_type=CheckType.RETAINED_EARNINGS,
            description=f"Retained earnings check for mapping {mapping.id}",
            reason="Not performed: referenced retained earnings figure ID not found in run",
            mapping=mapping,
        )

    closing = closing_figs[0]
    expected = sum((signed_figure_dollars(f, mapping.signs) for f in components), Decimal("0"))
    actual = closing.value_in_dollars
    diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
    all_figs = [*components, closing]

    return CheckResult(
        id=check_id,
        check_type=CheckType.RETAINED_EARNINGS,
        description="Retained earnings: opening + net income - dividends +/- other = closing",
        inputs=[f"{f.label} ({f.id})" for f in all_figs],
        expected=expected,
        actual=actual,
        difference=diff,
        status=status,
        reason=format_status_reason(
            status, diff, run.settings.tolerance, "Retained earnings", run.settings.unit
        ),
        figure_ids=[f.id for f in all_figs],
        locations=collect_locations(all_figs),
        mapping_id=mapping.id,
        tickmark_code=resolve_tickmark("=", status),
        metadata={"base_tickmark": "="},
    )


def check_same_as(
    run: TieOutRun,
    mapping: Mapping,
    start_index: int,
) -> list[CheckResult]:
    """Check 13: Any figure linked as 'same_as' must be equal everywhere it appears."""
    return _check_pairwise_equality(
        run=run,
        mapping=mapping,
        check_type=CheckType.SAME_AS,
        label_prefix="Internal consistency (same concept)",
        start_index=start_index,
    )


def _check_pairwise_equality(
    *,
    run: TieOutRun,
    mapping: Mapping,
    check_type: CheckType,
    label_prefix: str,
    start_index: int,
    allow_anchor_sum: bool = False,
) -> list[CheckResult]:
    if len(mapping.from_ids) != len(set(mapping.from_ids)) or len(mapping.to_ids) != len(
        set(mapping.to_ids)
    ):
        return [
            make_not_performed(
                check_id=f"CHK-{start_index:03d}",
                check_type=check_type,
                description=f"{label_prefix} for mapping {mapping.id}",
                reason="Not performed: mapping contains duplicate figure IDs",
                mapping=mapping,
            )
        ]
    anchors = resolve_figures(run, mapping.from_ids)
    targets = resolve_figures(run, mapping.to_ids)
    if anchors is None or targets is None or not anchors or not targets:
        return [
            make_not_performed(
                check_id=f"CHK-{start_index:03d}",
                check_type=check_type,
                description=f"{label_prefix} for mapping {mapping.id}",
                reason="Not performed: referenced figure ID not found in run",
                mapping=mapping,
            )
        ]

    # Only allow summing multiple anchor figures when explicitly appropriate (e.g.
    # depreciation + amortization across PPE and intangibles notes). For same_as and
    # net_income_agreement, EVERY linked figure must equal the first anchor individually.
    if allow_anchor_sum and len(anchors) > 1:
        expected = sum((signed_figure_dollars(f, mapping.signs) for f in anchors), Decimal("0"))
        anchor_desc = " + ".join(f"{f.label} ({f.statement_or_note_id or f.id})" for f in anchors)
        compare_anchors = anchors
        compare_targets = targets
    else:
        primary = anchors[0]
        expected = signed_figure_dollars(primary, mapping.signs)
        anchor_desc = f"{primary.label} ({primary.statement_or_note_id or primary.id})"
        compare_anchors = [primary]
        compare_targets = [*anchors[1:], *targets]

    results: list[CheckResult] = []
    next_idx = start_index
    for target in compare_targets:
        actual = signed_figure_dollars(target, mapping.signs)
        diff, status = evaluate_difference(expected, actual, run.settings.tolerance)
        all_figs = [*compare_anchors, target]
        target_desc = f"{target.label} ({target.statement_or_note_id or target.id})"
        results.append(
            CheckResult(
                id=f"CHK-{next_idx:03d}",
                check_type=check_type,
                description=f"{label_prefix}: {anchor_desc} vs {target_desc}",
                inputs=[f"{f.label} ({f.id})" for f in all_figs],
                expected=expected,
                actual=actual,
                difference=diff,
                status=status,
                reason=format_status_reason(
                    status, diff, run.settings.tolerance, label_prefix, run.settings.unit
                ),
                figure_ids=[f.id for f in all_figs],
                locations=collect_locations(all_figs),
                mapping_id=mapping.id,
                tickmark_code=resolve_tickmark("=", status),
                metadata={"base_tickmark": "="},
            )
        )
        next_idx += 1

    return results


_MOVEMENT_WORD_RE = re.compile(
    r"\b(?:"
    r"additions?|disposals?|depreciation|amortization|movements?|draws?|"
    r"repayments?|payments?|purchases?|acquisitions?|sales?|proceeds?|"
    r"issuances?|borrowings?|settlements?|collections?|provisions?|"
    r"retirements?(?!\s+obligation)|"
    r"write[- ]?offs?|changes?|net\s+income|net\s+loss|dividends?|"
    r"transfers?|reclass(?:ification)?s?|impairments?|"
    r"stock\s+compensation|share[- ]based\s+compensation|"
    r"vesting|vested|grants?|granted|exercises?|exercised|"
    r"forfeitures?|forfeited|repurchases?|"
    r"foreign\s+currency|translation|prior\s+year\s+adjustment"
    r")\b",
    re.I,
)
_OPENING_WORD_RE = re.compile(r"\b(?:opening|beginning|jan(?:uary)?\.?\s+1)\b", re.I)
_EXPLICIT_DATE_RE = re.compile(
    r"\b(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|"
    r"jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
    r"\.?\s+\d{1,2},?\s+(?:19|20)\d{2}\b",
    re.I,
)
_MONTH_ORDER = {
    "jan": 1,
    "feb": 2,
    "mar": 3,
    "apr": 4,
    "may": 5,
    "jun": 6,
    "jul": 7,
    "aug": 8,
    "sep": 9,
    "oct": 10,
    "nov": 11,
    "dec": 12,
}


def _date_sort_key(text: str) -> tuple[int, int] | None:
    m_yr = re.search(r"\b(19\d{2}|20\d{2})\b", text)
    if not m_yr:
        return None
    yr = int(m_yr.group(1))
    low = text.lower()
    month = 13
    for abbr, num in _MONTH_ORDER.items():
        if re.search(rf"\b{abbr}[a-z]*\b", low):
            month = num
            break
    return (yr, month)


def _is_movement_row(fig: Figure) -> bool:
    if fig.column is ColumnPeriod.MOVEMENT:
        return True
    low = f"{fig.label} {fig.column_header}".lower()
    return bool(_MOVEMENT_WORD_RE.search(low))


def _select_opening_figure(components: list[Figure], mapping: Mapping) -> Figure:
    """Deterministically select the opening balance figure regardless of LLM component order."""
    explicit_id = mapping.metadata.get("opening_id")
    if explicit_id:
        for f in components:
            if f.id == str(explicit_id):
                return f

    for f in components:
        if f.column is ColumnPeriod.OPENING:
            return f

    # 1. Explicit opening wording ('opening', 'beginning', 'January 1') ALWAYS wins even on
    #    accounts whose name contains a movement word (e.g. 'Accumulated depreciation, beginning
    #    of year' or 'Unvested stock grants, beginning of year').
    for f in components:
        if _OPENING_WORD_RE.search(f"{f.label} {f.column_header}"):
            return f

    # 2. Explicit balance-sheet date in the row label (e.g. 'Accumulated depreciation, December
    #    31, 2024', 'Balance, December 31, 2024', 'Asset retirement obligation, December 31, 2024')
    #    takes priority over movement filters, preferring earliest date.
    explicit_dated = [
        (key, f)
        for f in components
        if _EXPLICIT_DATE_RE.search(f.label) and (key := _date_sort_key(f.label)) is not None
    ]
    if explicit_dated:
        explicit_dated.sort(key=lambda item: item[0])
        return explicit_dated[0][1]

    # 3. Filter out explicit movement rows before checking remaining cues
    non_movements = [f for f in components if not _is_movement_row(f)]
    pool = non_movements or components

    # 4. Prioritize explicit "balance" items
    balance_items = [
        f for f in pool if re.search(r"\bbalance\b", f"{f.label} {f.column_header}", re.I)
    ]
    if balance_items:
        bal_label_dated = [
            (key, f) for f in balance_items if (key := _date_sort_key(f.label)) is not None
        ]
        if bal_label_dated:
            bal_label_dated.sort(key=lambda item: item[0])
            return bal_label_dated[0][1]
        bal_hdr_dated = [
            (key, f) for f in balance_items if (key := _date_sort_key(f.column_header)) is not None
        ]
        if bal_hdr_dated and len({k for k, _ in bal_hdr_dated}) > 1:
            bal_hdr_dated.sort(key=lambda item: item[0])
            return bal_hdr_dated[0][1]
        return balance_items[0]

    # 5. Any remaining label dates
    label_dated = [(key, f) for f in pool if (key := _date_sort_key(f.label)) is not None]
    if label_dated:
        label_dated.sort(key=lambda item: item[0])
        return label_dated[0][1]

    # 6. Prefer explicit PY column (only when NOT all components share the exact same PY column)
    py_items = [f for f in pool if f.column is ColumnPeriod.PY]
    if py_items and len(py_items) < len(pool):
        return py_items[0]

    # 7. Earliest explicit date/year in column headers (for horizontal roll-forwards)
    hdr_dated = [(key, f) for f in pool if (key := _date_sort_key(f.column_header)) is not None]
    if hdr_dated and len({k for k, _ in hdr_dated}) > 1:
        hdr_dated.sort(key=lambda item: item[0])
        return hdr_dated[0][1]

    return pool[0]
