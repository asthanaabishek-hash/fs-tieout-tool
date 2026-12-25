"""Exhaustive unit tests for all 13 tie-out engine check families (M1)."""

from __future__ import annotations

import inspect
import re
from decimal import Decimal

from tieout.engine import (
    check_balance_sheet_balance,
    check_cash_agreement,
    check_cross_cast,
    check_depreciation_agreement,
    check_footing,
    check_fs_to_tb,
    check_net_income_agreement,
    check_note_to_face,
    check_py_comparative,
    check_retained_earnings,
    check_rollforward,
    check_same_as,
    check_tb_integrity,
    compute_adjusted_tb,
    evaluate_difference,
    format_tb_reference,
    run_tie_engine,
)
from tieout.engine.common import (
    format_status_reason,
    format_unit_amount,
    resolve_figures,
)
from tieout.mapping import api_providers, ollama_provider, prompts
from tieout.model import (
    AJE,
    AJELine,
    AJEStatus,
    CheckStatus,
    CheckType,
    ColumnPeriod,
    Document,
    DocumentKind,
    Figure,
    FileFormat,
    Mapping,
    MappingRelation,
    MappingStatus,
    Note,
    PresentationUnit,
    RunSettings,
    SourceLocation,
    TBAccount,
    TieOutRun,
)


def _loc(doc_id: str = "doc_draft", cell: str = "B2") -> SourceLocation:
    return SourceLocation(document_id=doc_id, file_name=f"{doc_id}.xlsx", sheet="FS", cell=cell)


def _fig(
    fid: str,
    val: str,
    label: str,
    *,
    col: ColumnPeriod = ColumnPeriod.CY,
    unit: PresentationUnit = PresentationUnit.DOLLARS,
    parent: str = "stmt_bs",
    doc_id: str = "doc_draft",
) -> Figure:
    return Figure(
        id=fid,
        value=Decimal(val),
        label=label,
        column=col,
        column_header="2025" if col is ColumnPeriod.CY else "2024",
        statement_or_note_id=parent,
        unit=unit,
        source_location=_loc(doc_id=doc_id),
    )


def _base_run(
    figures: list[Figure],
    *,
    tb_accounts: list[TBAccount] | None = None,
    ajes: list[AJE] | None = None,
    notes: list[Note] | None = None,
    mappings: list[Mapping] | None = None,
    tolerance: Decimal = Decimal("1"),
    unit: PresentationUnit = PresentationUnit.DOLLARS,
    include_py_doc: bool = True,
) -> TieOutRun:
    docs = [
        Document(
            id="doc_draft",
            kind=DocumentKind.DRAFT_FS,
            file_name="draft.xlsx",
            file_path="draft.xlsx",
            file_format=FileFormat.XLSX,
            sha256="1" * 64,
        )
    ]
    if include_py_doc:
        docs.append(
            Document(
                id="doc_py",
                kind=DocumentKind.PY_FS,
                file_name="py.xlsx",
                file_path="py.xlsx",
                file_format=FileFormat.XLSX,
                sha256="2" * 64,
            )
        )
    if tb_accounts:
        docs.append(
            Document(
                id="doc_tb",
                kind=DocumentKind.TRIAL_BALANCE,
                file_name="tb.xlsx",
                file_path="tb.xlsx",
                file_format=FileFormat.XLSX,
                sha256="3" * 64,
            )
        )
    return TieOutRun(
        run_id="test_run",
        settings=RunSettings(tolerance=tolerance, unit=unit),
        documents=docs,
        figures=figures,
        tb_accounts=tb_accounts or [],
        ajes=ajes or [],
        notes=notes or [],
        mappings=mappings or [],
    )


def test_evaluate_difference_pass_rounding_exception() -> None:
    diff, st = evaluate_difference(Decimal("100"), Decimal("100"), Decimal("1"))
    assert diff == Decimal("0") and st is CheckStatus.PASS

    diff, st = evaluate_difference(Decimal("100"), Decimal("101"), Decimal("1"))
    assert diff == Decimal("1") and st is CheckStatus.PASS_ROUNDING

    diff, st = evaluate_difference(Decimal("100"), Decimal("99"), Decimal("1"))
    assert diff == Decimal("-1") and st is CheckStatus.PASS_ROUNDING

    diff, st = evaluate_difference(Decimal("100"), Decimal("102"), Decimal("1"))
    assert diff == Decimal("2") and st is CheckStatus.EXCEPTION


def test_format_tb_reference_leadsheet_and_ranges() -> None:
    a1 = TBAccount(id="t1", number="1010", name="Cash", balance=Decimal("10"), lead_sheet_ref="A")
    a2 = TBAccount(
        id="t2", number="1020", name="Petty", balance=Decimal("5"), lead_sheet_ref="LS-A"
    )
    code, refs = format_tb_reference([a1, a2])
    assert code == "LS-A"
    assert refs == ["LS-A"]

    b1 = TBAccount(id="t3", number="1010", name="Cash 1", balance=Decimal("10"))
    b2 = TBAccount(id="t4", number="1020", name="Cash 2", balance=Decimal("10"))
    b3 = TBAccount(id="t5", number="1040", name="Cash 3", balance=Decimal("10"))
    code_r, refs_r = format_tb_reference([b1, b2, b3])
    assert code_r == "TB 1010\u20131040"
    assert len(refs_r) == 3


def test_check_footing_pass_rounding_exception_and_signs() -> None:
    figs = [
        _fig("f_rev", "1000", "Revenue"),
        _fig("f_cogs", "600", "COGS"),
        _fig("f_gp_ok", "400", "Gross Profit"),
        _fig("f_gp_rnd", "401", "Gross Profit Rounding"),
        _fig("f_gp_bad", "425", "Gross Profit Bad"),
    ]
    run = _base_run(figs, tolerance=Decimal("1"))

    m_ok = Mapping(
        id="m1",
        from_ids=["f_rev", "f_cogs"],
        to_ids=["f_gp_ok"],
        relation=MappingRelation.FOOTING,
        confidence=0.99,
        signs={"f_cogs": -1},
    )
    res_ok = check_footing(run, m_ok, "CHK-001")
    assert res_ok.status is CheckStatus.PASS
    assert res_ok.tickmark_code == "F"

    m_rnd = m_ok.model_copy(update={"id": "m2", "to_ids": ["f_gp_rnd"]})
    res_rnd = check_footing(run, m_rnd, "CHK-002")
    assert res_rnd.status is CheckStatus.PASS_ROUNDING
    assert res_rnd.tickmark_code == "R"

    m_bad = m_ok.model_copy(update={"id": "m3", "to_ids": ["f_gp_bad"]})
    res_bad = check_footing(run, m_bad, "CHK-003")
    assert res_bad.status is CheckStatus.EXCEPTION
    assert res_bad.difference == Decimal("25")
    assert res_bad.tickmark_code == "!"


def test_check_cross_cast_pass_and_exception() -> None:
    figs = [
        _fig("c_open", "100", "Opening"),
        _fig("c_add", "50", "Additions"),
        _fig("c_disp", "-20", "Disposals"),
        _fig("c_end", "130", "Ending"),
        _fig("c_end_bad", "135", "Ending Bad"),
    ]
    run = _base_run(figs)
    m_ok = Mapping(
        id="m_cc",
        from_ids=["c_open", "c_add", "c_disp"],
        to_ids=["c_end"],
        relation=MappingRelation.CROSS_CAST,
        confidence=0.95,
    )
    assert check_cross_cast(run, m_ok, "CHK-001").status is CheckStatus.PASS
    assert check_cross_cast(run, m_ok, "CHK-001").tickmark_code == "X"

    m_bad = m_ok.model_copy(update={"to_ids": ["c_end_bad"]})
    res_bad = check_cross_cast(run, m_bad, "CHK-002")
    assert res_bad.status is CheckStatus.EXCEPTION
    assert res_bad.difference == Decimal("5")


def test_check_note_to_face_with_note_number() -> None:
    figs = [
        _fig("n4_tot", "500000", "Total PPE, net", parent="note_4"),
        _fig("bs_ppe", "500000", "Property and equipment, net", parent="stmt_bs"),
        _fig("bs_ppe_bad", "495000", "Property and equipment, net", parent="stmt_bs"),
    ]
    note = Note(id="note_4", document_id="doc_draft", number="4", title="Property and Equipment")
    run = _base_run(figs, notes=[note])

    m_ok = Mapping(
        id="m_nf",
        from_ids=["n4_tot"],
        to_ids=["bs_ppe"],
        relation=MappingRelation.NOTE_TO_FACE,
        confidence=0.98,
    )
    res_ok = check_note_to_face(run, m_ok, "CHK-001")
    assert res_ok.status is CheckStatus.PASS
    assert res_ok.tickmark_code == "N4"

    m_bad = m_ok.model_copy(update={"to_ids": ["bs_ppe_bad"]})
    res_bad = check_note_to_face(run, m_bad, "CHK-002")
    assert res_bad.status is CheckStatus.EXCEPTION
    assert res_bad.difference == Decimal("-5000")


def test_check_fs_to_tb_posted_vs_proposed_ajes_and_thousands() -> None:
    tb = [
        TBAccount(
            id="tb_1010",
            number="1010",
            name="Operating Cash",
            balance=Decimal("100000"),
            debit=Decimal("100000"),
            credit=Decimal("0"),
            lead_sheet_ref="LS-A",
        ),
        TBAccount(
            id="tb_2010",
            number="2010",
            name="Accounts Payable",
            balance=Decimal("-100000"),
            debit=Decimal("0"),
            credit=Decimal("100000"),
            lead_sheet_ref="LS-L",
        ),
    ]
    ajes = [
        AJE(
            id="aje_1",
            entry_number="AJE-01",
            status=AJEStatus.POSTED,
            lines=[
                AJELine(account_number="1010", debit=Decimal("25400"), credit=Decimal("0")),
                AJELine(account_number="2010", debit=Decimal("0"), credit=Decimal("25400")),
            ],
        ),
        AJE(
            id="aje_2",
            entry_number="PAJE-01",
            status=AJEStatus.PROPOSED,
            lines=[
                AJELine(account_number="1010", debit=Decimal("50000"), credit=Decimal("0")),
                AJELine(account_number="2010", debit=Decimal("0"), credit=Decimal("50000")),
            ],
        ),
    ]

    # Verify proposed AJE is NOT applied
    adj = compute_adjusted_tb(tb, ajes)
    assert adj["1010"] == Decimal("125400")
    assert adj["2010"] == Decimal("-125400")

    # FS in thousands with $1,000 tolerance: 125 ($125,000) vs $125,400 = -400 (rounding)
    figs = [
        _fig("fs_cash_k", "125", "Cash", unit=PresentationUnit.THOUSANDS),
        _fig("fs_ap_k", "125", "Accounts Payable", unit=PresentationUnit.THOUSANDS),
        _fig("fs_cash_bad", "100", "Cash Missed AJE", unit=PresentationUnit.THOUSANDS),
    ]
    run = _base_run(
        figs,
        tb_accounts=tb,
        ajes=ajes,
        tolerance=Decimal("1000"),
        unit=PresentationUnit.THOUSANDS,
    )

    m_cash = Mapping(
        id="m_cash",
        from_ids=["fs_cash_k"],
        to_ids=["tb_1010"],
        relation=MappingRelation.FS_TO_TB,
        confidence=0.97,
    )
    res_cash = check_fs_to_tb(run, m_cash, "CHK-001")
    assert res_cash.status is CheckStatus.PASS_ROUNDING
    assert res_cash.difference == Decimal("-400")
    assert res_cash.tb_refs == ["LS-A"]

    m_ap = Mapping(
        id="m_ap",
        from_ids=["fs_ap_k"],
        to_ids=["tb_2010"],
        relation=MappingRelation.FS_TO_TB,
        confidence=0.97,
        metadata={"credit_normal": True},
    )
    res_ap = check_fs_to_tb(run, m_ap, "CHK-002")
    assert res_ap.status is CheckStatus.PASS_ROUNDING
    assert res_ap.expected == Decimal("125400")

    m_bad = Mapping(
        id="m_bad",
        from_ids=["fs_cash_bad"],
        to_ids=["tb_1010"],
        relation=MappingRelation.FS_TO_TB,
        confidence=0.97,
    )
    res_bad = check_fs_to_tb(run, m_bad, "CHK-003")
    assert res_bad.status is CheckStatus.EXCEPTION
    assert res_bad.difference == Decimal("-25400")


def test_check_tb_integrity_balanced_and_unbalanced() -> None:
    tb_ok = [
        TBAccount(
            id="t1", number="1010", name="Cash", balance=Decimal("100"), debit=Decimal("100")
        ),
        TBAccount(
            id="t2", number="3010", name="Equity", balance=Decimal("-100"), credit=Decimal("100")
        ),
    ]
    run_ok = _base_run([], tb_accounts=tb_ok)
    checks_ok = check_tb_integrity(run_ok, 1)
    assert checks_ok[0].status is CheckStatus.PASS
    assert checks_ok[1].status is CheckStatus.NOT_PERFORMED
    assert "ajes not provided" in checks_ok[1].reason.lower()

    tb_bad = [
        TBAccount(
            id="t1", number="1010", name="Cash", balance=Decimal("100"), debit=Decimal("100")
        ),
        TBAccount(
            id="t2", number="3010", name="Equity", balance=Decimal("-90"), credit=Decimal("90")
        ),
    ]
    run_bad = _base_run([], tb_accounts=tb_bad)
    checks_bad = check_tb_integrity(run_bad, 1)
    assert any(c.status is CheckStatus.EXCEPTION for c in checks_bad)


def test_check_py_comparative_pass_and_exception() -> None:
    figs = [
        _fig("draft_py_cash", "80000", "Cash", col=ColumnPeriod.PY, doc_id="doc_draft"),
        _fig("py_fs_cash", "80000", "Cash", col=ColumnPeriod.CY, doc_id="doc_py"),
        _fig("draft_py_ar_bad", "55000", "AR", col=ColumnPeriod.PY, doc_id="doc_draft"),
        _fig("py_fs_ar", "50000", "AR", col=ColumnPeriod.CY, doc_id="doc_py"),
    ]
    run = _base_run(figs)
    m_ok = Mapping(
        id="m_py1",
        from_ids=["draft_py_cash"],
        to_ids=["py_fs_cash"],
        relation=MappingRelation.PY_COMPARATIVE,
        confidence=0.99,
    )
    res_ok = check_py_comparative(run, m_ok, "CHK-001")
    assert res_ok.status is CheckStatus.PASS
    assert res_ok.tickmark_code == "PY"

    m_bad = Mapping(
        id="m_py2",
        from_ids=["draft_py_ar_bad"],
        to_ids=["py_fs_ar"],
        relation=MappingRelation.PY_COMPARATIVE,
        confidence=0.99,
    )
    res_bad = check_py_comparative(run, m_bad, "CHK-002")
    assert res_bad.status is CheckStatus.EXCEPTION
    assert "reclassification" in res_bad.reason.lower()


def test_internal_consistency_checks_7_through_13() -> None:
    figs = [
        # 7. Balance sheet
        _fig("bs_assets", "1000", "Total Assets"),
        _fig("bs_liab", "400", "Total Liabilities"),
        _fig("bs_eq", "600", "Total Equity"),
        # 8. Net income
        _fig("is_ni", "150", "Net Income", parent="stmt_is"),
        _fig("eq_ni", "150", "Net Income", parent="stmt_eq"),
        _fig("cf_ni_bad", "140", "Net Income", parent="stmt_cf"),
        # 9. Cash
        _fig("cf_end_cash", "250", "Ending Cash", parent="stmt_cf"),
        _fig("bs_cash", "200", "Cash", parent="stmt_bs"),
        _fig("bs_rcash", "50", "Restricted Cash", parent="stmt_bs"),
        # 10. Roll-forward
        _fig("rf_open", "500", "PPE Opening", parent="note_4"),
        _fig("rf_add", "100", "Additions", parent="note_4"),
        _fig("rf_disp", "-30", "Disposals", parent="note_4"),
        _fig("rf_close", "570", "PPE Closing", parent="note_4"),
        _fig("py_ppe_close", "490", "PY PPE Closing", parent="doc_py_note_4", doc_id="doc_py"),
        # 11. Depreciation
        _fig("n4_dep", "45", "Depreciation", parent="note_4"),
        _fig("cf_dep", "45", "Depreciation", parent="stmt_cf"),
        # 12. Retained earnings
        _fig("re_open", "300", "Opening RE"),
        _fig("re_div", "20", "Dividends"),
        _fig("re_close", "430", "Closing RE"),
        # 13. Same as
        _fig("sa_a", "75", "Interest Expense (IS)", parent="stmt_is"),
        _fig("sa_b", "75", "Interest Expense (Note 6)", parent="note_6"),
    ]
    run = _base_run(figs)

    # 7. Balance sheet balance
    m_bs = Mapping(
        id="m7",
        from_ids=["bs_assets"],
        to_ids=["bs_liab", "bs_eq"],
        relation=MappingRelation.BALANCE_SHEET_EQUATION,
        confidence=1.0,
    )
    assert check_balance_sheet_balance(run, m_bs, "CHK-007").status is CheckStatus.PASS

    # 8. Net income agreement (1 pass, 1 exception)
    m_ni = Mapping(
        id="m8",
        from_ids=["is_ni"],
        to_ids=["eq_ni", "cf_ni_bad"],
        relation=MappingRelation.NET_INCOME_AGREEMENT,
        confidence=0.95,
    )
    ni_res = check_net_income_agreement(run, m_ni, 8)
    assert [r.status for r in ni_res] == [CheckStatus.PASS, CheckStatus.EXCEPTION]

    # 9. Cash + Restricted cash agreement
    m_cash = Mapping(
        id="m9",
        from_ids=["cf_end_cash"],
        to_ids=["bs_cash", "bs_rcash"],
        relation=MappingRelation.CASH_AGREEMENT,
        confidence=0.96,
    )
    assert check_cash_agreement(run, m_cash, "CHK-009").status is CheckStatus.PASS

    # 10. Roll-forward (movements pass, opening vs PY closing exception!)
    m_rf = Mapping(
        id="m10",
        from_ids=["rf_open", "rf_add", "rf_disp"],
        to_ids=["rf_close"],
        relation=MappingRelation.ROLLFORWARD,
        confidence=0.95,
        metadata={"py_closing_id": "py_ppe_close", "subject": "PPE"},
    )
    rf_res = check_rollforward(run, m_rf, 10)
    assert len(rf_res) == 2
    assert rf_res[0].status is CheckStatus.PASS
    assert rf_res[1].status is CheckStatus.EXCEPTION
    assert rf_res[1].difference == Decimal("10")

    # 11. Depreciation
    m_dep = Mapping(
        id="m11",
        from_ids=["n4_dep"],
        to_ids=["cf_dep"],
        relation=MappingRelation.DEPRECIATION_AGREEMENT,
        confidence=0.95,
    )
    assert check_depreciation_agreement(run, m_dep, 12)[0].status is CheckStatus.PASS

    # 12. Retained earnings (300 + 150 - 20 = 430)
    m_re = Mapping(
        id="m12",
        from_ids=["re_open", "is_ni", "re_div"],
        to_ids=["re_close"],
        relation=MappingRelation.RETAINED_EARNINGS,
        confidence=0.98,
        signs={"re_div": -1},
    )
    assert check_retained_earnings(run, m_re, "CHK-013").status is CheckStatus.PASS

    # 13. Same as
    m_sa = Mapping(
        id="m13",
        from_ids=["sa_a"],
        to_ids=["sa_b"],
        relation=MappingRelation.SAME_AS,
        confidence=0.94,
    )
    assert check_same_as(run, m_sa, 14)[0].status is CheckStatus.PASS


def test_runner_handles_missing_inputs_and_rejected_mappings() -> None:
    figs = [_fig("f1", "100", "A"), _fig("f2", "100", "B")]
    mappings = [
        Mapping(
            id="m_rej",
            from_ids=["f1"],
            to_ids=["f2"],
            relation=MappingRelation.SAME_AS,
            confidence=0.70,
            status=MappingStatus.REJECTED,
        ),
        Mapping(
            id="m_pend",
            from_ids=["f1"],
            to_ids=["f2"],
            relation=MappingRelation.SAME_AS,
            confidence=0.60,
            status=MappingStatus.PENDING_REVIEW,
        ),
    ]
    # No TB and no PY FS
    run = _base_run(figs, mappings=mappings, include_py_doc=False)
    checks = run_tie_engine(run)

    not_perf = [c for c in checks if c.status is CheckStatus.NOT_PERFORMED]
    check_types = {c.check_type for c in not_perf}
    assert CheckType.TB_INTEGRITY in check_types
    assert CheckType.FS_TO_TB in check_types
    assert CheckType.PY_COMPARATIVE in check_types
    assert any("rejected" in c.reason.lower() for c in not_perf)
    assert any("pending" in c.reason.lower() for c in not_perf)
    assert all(c.tickmark_code == "?" for c in not_perf)


def test_engine_edge_cases_and_missing_refs() -> None:
    # Single and two-account TB formatting + empty
    a1 = TBAccount(id="t1", number="1010", name="Cash 1", balance=Decimal("10"))
    a2 = TBAccount(id="t2", number="1020", name="Cash 2", balance=Decimal("10"))
    assert format_tb_reference([]) == ("TB", [])
    assert format_tb_reference([a1]) == ("TB 1010", ["TB 1010"])
    assert format_tb_reference([a1, a2]) == ("TB 1010, 1020", ["TB 1010", "TB 1020"])

    # Unbalanced posted AJE triggers exception in check_tb_integrity
    tb = [
        TBAccount(id="t1", number="1010", name="Cash", balance=Decimal("100")),
        TBAccount(id="t2", number="3010", name="Equity", balance=Decimal("-100")),
    ]
    bad_aje = AJE(
        id="aje_bad",
        entry_number="AJE-BAD",
        status=AJEStatus.POSTED,
        lines=[
            AJELine(account_number="1010", debit=Decimal("50"), credit=Decimal("0")),
            AJELine(account_number="3010", debit=Decimal("0"), credit=Decimal("40")),
        ],
    )
    run_aje = _base_run([], tb_accounts=tb, ajes=[bad_aje])
    tb_res = check_tb_integrity(run_aje, 1)
    assert any(r.status is CheckStatus.EXCEPTION and "AJE-BAD" in r.description for r in tb_res)

    # Missing figure IDs across check functions gracefully return NOT_PERFORMED
    run_empty = _base_run([_fig("only_one", "10", "Only")])
    for rel, fn in (
        (MappingRelation.FOOTING, check_footing),
        (MappingRelation.CROSS_CAST, check_cross_cast),
        (MappingRelation.NOTE_TO_FACE, check_note_to_face),
        (MappingRelation.FS_TO_TB, check_fs_to_tb),
        (MappingRelation.PY_COMPARATIVE, check_py_comparative),
        (MappingRelation.BALANCE_SHEET_EQUATION, check_balance_sheet_balance),
        (MappingRelation.CASH_AGREEMENT, check_cash_agreement),
        (MappingRelation.RETAINED_EARNINGS, check_retained_earnings),
    ):
        m = Mapping(
            id=f"m_miss_{rel.value}",
            from_ids=["missing_a"],
            to_ids=["missing_b"],
            relation=rel,
            confidence=0.9,
        )
        res = fn(run_empty, m, "CHK-099")
        assert res.status is CheckStatus.NOT_PERFORMED

    # Rollforward with missing py_closing_id figure emits NOT_PERFORMED for the PY half
    figs = [_fig("o", "10", "Open"), _fig("m", "5", "Move"), _fig("c", "15", "Close")]
    run_rf = _base_run(figs)
    m_rf = Mapping(
        id="m_rf_miss_py",
        from_ids=["o", "m"],
        to_ids=["c"],
        relation=MappingRelation.ROLLFORWARD,
        confidence=0.9,
        metadata={"py_closing_id": "nonexistent_py", "subject": "Debt"},
    )
    rf_out = check_rollforward(run_rf, m_rf, 1)
    assert rf_out[0].status is CheckStatus.PASS
    assert rf_out[1].status is CheckStatus.NOT_PERFORMED


def test_shared_engine_helpers_and_sanitized_guidance() -> None:
    figs = [_fig("f_a", "100", "A"), _fig("f_b", "50", "B")]
    run = _base_run(figs)

    assert [f.id for f in resolve_figures(run, ["f_b", "f_a"]) or []] == ["f_b", "f_a"]
    assert resolve_figures(run, ["f_a", "missing"]) is None
    assert resolve_figures(run, []) == []

    assert format_unit_amount(Decimal("125000"), PresentationUnit.THOUSANDS) == "125"
    assert format_unit_amount(Decimal("1000"), PresentationUnit.DOLLARS) == "1000"
    assert format_unit_amount(Decimal("-2500000"), PresentationUnit.MILLIONS) == "-2.5"

    assert format_status_reason(CheckStatus.PASS, Decimal("0"), Decimal("1"), "Footing") == ""
    assert (
        format_status_reason(CheckStatus.PASS_ROUNDING, Decimal("500"), Decimal("1000"), "Footing")
        == "Rounding difference of 500 within tolerance of 1000"
    )
    assert (
        format_status_reason(CheckStatus.EXCEPTION, Decimal("25"), Decimal("1"), "Footing")
        == "Footing exception: difference of 25 exceeds tolerance of 1"
    )
    assert format_status_reason(
        CheckStatus.EXCEPTION,
        Decimal("25000"),
        Decimal("1000"),
        "Cross-cast",
        PresentationUnit.THOUSANDS,
    ) == ("Cross-cast exception: difference of 25 exceeds tolerance of 1 (In thousands ($000s))")

    guidance = prompts.SANITIZED_RETRY_GUIDANCE
    assert guidance.strip()
    assert "$" not in guidance
    assert not re.search(r"\d{2,}", guidance)
    assert ollama_provider.SANITIZED_RETRY_GUIDANCE is guidance
    for module in (ollama_provider, api_providers):
        src = inspect.getsource(module)
        assert "PREVIOUS RESPONSE WAS REJECTED" not in src
        assert "SANITIZED_RETRY_GUIDANCE" in src
