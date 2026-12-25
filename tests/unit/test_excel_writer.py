"""Unit tests for the Excel workbook writer (Section 4.6 B)."""

from __future__ import annotations

from datetime import UTC, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
import pytest

from tieout.model import (
    AJE,
    AJELine,
    AJEStatus,
    CheckResult,
    CheckStatus,
    CheckType,
    ColumnPeriod,
    DecisionSource,
    Document,
    DocumentKind,
    Figure,
    FileFormat,
    Mapping,
    MappingRelation,
    MappingStatus,
    PresentationUnit,
    RunSettings,
    SourceLocation,
    TBAccount,
    TieOutRun,
)
from tieout.model.constants import DISCLAIMER, TICKMARK_LEGEND
from tieout.outputs.excel_writer import DefaultExcelWriter, write_tieout_workbook

EXPECTED_SHEETS = [
    "Summary",
    "Checks Performed",
    "Exceptions",
    "Rounding Differences",
    "Not Performed",
    "Mappings",
    "TB & AJEs",
    "Legend",
    "Inputs Log",
]
_FIXED_NOW = datetime(2026, 12, 25, 12, 0, 0, tzinfo=UTC)


def _location(cell: str = "C5") -> SourceLocation:
    return SourceLocation(
        document_id="doc_draft",
        file_name="draft_fs.xlsx",
        sheet="Balance Sheet",
        cell=cell,
    )


def _figure(fig_id: str, label: str, value: str, cell: str = "C5") -> Figure:
    return Figure(
        id=fig_id,
        value=Decimal(value),
        label=label,
        column=ColumnPeriod.CY,
        source_location=_location(cell),
        unit=PresentationUnit.DOLLARS,
    )


def _document(kind: DocumentKind, file_name: str, fmt: FileFormat, char: str) -> Document:
    return Document(
        id=f"doc_{kind.value}",
        kind=kind,
        file_name=file_name,
        file_path=f"inputs/{file_name}",
        file_format=fmt,
        sha256=char * 64,
        ingested_at=_FIXED_NOW,
    )


def _check(
    check_id: str,
    check_type: CheckType,
    status: CheckStatus,
    *,
    expected: str | None,
    actual: str | None,
    difference: str | None,
    tickmark: str,
    reason: str = "",
    mapping_id: str | None = None,
    figure_ids: list[str] | None = None,
) -> CheckResult:
    figs: list[str] = figure_ids or []
    if figs and status is not CheckStatus.NOT_PERFORMED:
        locations = [_location("C5"), _location("C6")]
    else:
        locations = []
    if check_id == "chk_notperf":
        locations = [_location("C9")]
    return CheckResult(
        id=check_id,
        check_type=check_type,
        description=f"Description for {check_id}",
        inputs=["fig_cash", "tb_101"],
        expected=Decimal(expected) if expected is not None else None,
        actual=Decimal(actual) if actual is not None else None,
        difference=Decimal(difference) if difference is not None else None,
        status=status,
        reason=reason,
        figure_ids=figs,
        locations=locations,
        mapping_id=mapping_id,
        tickmark_code=tickmark,
        tb_refs=["TB 101"] if figs else [],
    )


def _make_run(*, planted: bool) -> TieOutRun:
    documents = [
        _document(DocumentKind.DRAFT_FS, "draft_fs.xlsx", FileFormat.XLSX, "a"),
        _document(DocumentKind.TRIAL_BALANCE, "trial_balance.xlsx", FileFormat.XLSX, "b"),
        _document(DocumentKind.AJE, "ajes.xlsx", FileFormat.XLSX, "c"),
    ]
    if planted:
        documents.append(_document(DocumentKind.PY_FS, "py_fs.pdf", FileFormat.PDF, "d"))
    # accounting_policies is intentionally missing in both variants.

    figures = [
        _figure("fig_cash", "Cash and Cash Equivalents", "11000", "C5"),
        _figure("fig_ar", "Accounts Receivable", "5000", "C6"),
        _figure("fig_ap", "Accounts Payable", "5000", "C9"),
    ]
    tb_accounts = [
        TBAccount(
            id="tb_101",
            number="101",
            name="Cash and Cash Equivalents",
            balance=Decimal("10000"),
            debit=Decimal("10000"),
            credit=Decimal("0"),
            lead_sheet_ref="LS-1",
        ),
        TBAccount(
            id="tb_201",
            number="201",
            name="Accounts Payable",
            balance=Decimal("-4000"),
            debit=Decimal("0"),
            credit=Decimal("4000"),
            lead_sheet_ref="LS-2",
        ),
        TBAccount(
            id="tb_301",
            number="301",
            name="Revenue",
            balance=Decimal("-6000"),
            debit=Decimal("0"),
            credit=Decimal("6000"),
            lead_sheet_ref=None,
        ),
    ]
    ajes = [
        AJE(
            id="aje_posted",
            entry_number="AJE-001",
            description="Posted accrual",
            status=AJEStatus.POSTED,
            lines=[
                AJELine(
                    account_number="101",
                    account_name="Cash and Cash Equivalents",
                    debit=Decimal("1000"),
                    credit=Decimal("0"),
                    description="Posted accrual debit",
                ),
                AJELine(
                    account_number="201",
                    account_name="Accounts Payable",
                    debit=Decimal("0"),
                    credit=Decimal("1000"),
                    description="Posted accrual credit",
                ),
            ],
        ),
        AJE(
            id="aje_proposed",
            entry_number="AJE-002",
            description="Proposed adjustment",
            status=AJEStatus.PROPOSED,
            lines=[
                AJELine(
                    account_number="101",
                    account_name="Cash and Cash Equivalents",
                    debit=Decimal("9999"),
                    credit=Decimal("0"),
                    description="Proposed debit not posted",
                ),
                AJELine(
                    account_number="301",
                    account_name="Revenue",
                    debit=Decimal("0"),
                    credit=Decimal("9999"),
                    description="Proposed credit not posted",
                ),
            ],
        ),
    ]
    mappings = [
        Mapping(
            id="m_ai",
            from_ids=["fig_cash"],
            to_ids=["tb_101"],
            relation=MappingRelation.FS_TO_TB,
            confidence=0.95,
            decided_by=DecisionSource.AI,
            status=MappingStatus.ACCEPTED,
            rationale="Labels match",
            decided_at=_FIXED_NOW,
        ),
        Mapping(
            id="m_human",
            from_ids=["fig_ar"],
            to_ids=["tb_201"],
            relation=MappingRelation.FS_TO_TB,
            confidence=0.88,
            decided_by=DecisionSource.HUMAN,
            status=MappingStatus.ACCEPTED,
            rationale="Human confirmed",
            decided_at=_FIXED_NOW,
        ),
    ]
    if planted:
        mappings.append(
            Mapping(
                id="m_pending",
                from_ids=["fig_ap"],
                to_ids=["tb_201"],
                relation=MappingRelation.FS_TO_TB,
                confidence=0.40,
                decided_by=DecisionSource.AI,
                status=MappingStatus.PENDING_REVIEW,
                rationale="Uncertain label",
                decided_at=_FIXED_NOW,
            )
        )

    checks = [
        _check(
            "chk_pass",
            CheckType.FOOTING,
            CheckStatus.PASS,
            expected="16000",
            actual="16000",
            difference="0",
            tickmark="F",
            figure_ids=["fig_cash"],
        ),
        _check(
            "chk_round",
            CheckType.NOTE_TO_FACE,
            CheckStatus.PASS_ROUNDING,
            expected="10000",
            actual="10005",
            difference="5",
            tickmark="R",
            mapping_id="m_ai",
            figure_ids=["fig_cash"],
        ),
    ]
    if planted:
        checks.extend(
            [
                _check(
                    "chk_exc_small",
                    CheckType.FS_TO_TB,
                    CheckStatus.EXCEPTION,
                    expected="5000",
                    actual="4750",
                    difference="-250",
                    tickmark="!",
                    reason="Difference exceeds tolerance",
                    mapping_id="m_human",
                    figure_ids=["fig_ar"],
                ),
                _check(
                    "chk_exc_large",
                    CheckType.CROSS_CAST,
                    CheckStatus.EXCEPTION,
                    expected="11000",
                    actual="16000",
                    difference="5000",
                    tickmark="!",
                    reason="Large cross-cast break",
                    mapping_id="m_ai",
                    figure_ids=["fig_cash"],
                ),
                _check(
                    "chk_notperf",
                    CheckType.PY_COMPARATIVE,
                    CheckStatus.NOT_PERFORMED,
                    expected=None,
                    actual=None,
                    difference=None,
                    tickmark="?",
                    reason="PY financial statements missing and mapping rejected",
                    mapping_id="m_pending",
                    figure_ids=[],
                ),
            ]
        )

    return TieOutRun(
        run_id="run-planted-001" if planted else "run-clean-001",
        tool_version="1.2.3-test",
        created_at=_FIXED_NOW,
        settings=RunSettings(
            reporting_date="2026-12-31",
            py_date="2025-12-31",
            unit=PresentationUnit.DOLLARS,
            tolerance=Decimal("10"),
            provider="ollama",
            model="test-model",
        ),
        documents=documents,
        figures=figures,
        tb_accounts=tb_accounts,
        ajes=ajes,
        mappings=mappings,
        checks=checks,
    )


def _load(path: Path) -> Any:
    return openpyxl.load_workbook(path, data_only=True)


def _rows(ws: Any) -> list[list[Any]]:
    rows: list[list[Any]] = []
    for row in ws.iter_rows(values_only=True):
        rows.append(list(row))
    return rows


def _header_map(ws: Any, row_idx: int = 1) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for col, cell in enumerate(ws[row_idx], start=1):
        if cell.value is not None:
            mapping[str(cell.value)] = col
    return mapping


def _data_rows(ws: Any, headers: dict[str, int], start_row: int = 2) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for row in ws.iter_rows(min_row=start_row, values_only=True):
        values = list(row)
        if all(v is None or v == "" for v in values):
            continue
        out.append(
            {
                name: (values[col - 1] if col - 1 < len(values) else None)
                for name, col in headers.items()
            }
        )
    return out


def _summary_kv(ws: Any) -> dict[str, Any]:
    kv: dict[str, Any] = {}
    for row in ws.iter_rows(values_only=True):
        values = list(row)
        has_pair = (
            values
            and values[0] not in (None, "")
            and len(values) > 1
            and values[1] not in (None, "")
        )
        if has_pair:
            kv[str(values[0])] = values[1]
    return kv


def _all_cell_strings(ws: Any) -> list[str]:
    strings: list[str] = []
    for row in ws.iter_rows(values_only=True):
        for value in row:
            if isinstance(value, str):
                strings.append(value)
    return strings


def _find_section_row(ws: Any, prefix: str) -> int:
    for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        first = row[0] if row else None
        if isinstance(first, str) and first.startswith(prefix):
            return idx
    raise AssertionError(f"section not found: {prefix}")


def _section_data_rows(ws: Any, section_prefix: str, next_prefix: str | None) -> list[list[Any]]:
    start = _find_section_row(ws, section_prefix)  # 1-based sheet row
    end_row = ws.max_row + 1  # 1-based exclusive end
    if next_prefix is not None:
        end_row = _find_section_row(ws, next_prefix)
    rows = _rows(ws)[start - 1 : end_row - 1]
    # rows[0] is section title, rows[1] is header; rest is data until blank title gap.
    data: list[list[Any]] = []
    for row in rows[2:]:
        if row and isinstance(row[0], str) and row[0].startswith("Section "):
            break
        if all(v is None or v == "" for v in row):
            continue
        data.append(row)
    return data


def _as_decimal(value: Any) -> Decimal:
    assert value is not None
    return Decimal(str(value))


@pytest.mark.parametrize("planted", [False, True])
def test_workbook_sheet_names_order_and_no_formulas(tmp_path: Path, planted: bool) -> None:
    run = _make_run(planted=planted)
    out = tmp_path / "tieout_results.xlsx"
    result = write_tieout_workbook(run, out)
    assert result == out
    assert out.exists()

    wb = _load(out)
    assert wb.sheetnames == EXPECTED_SHEETS
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                assert cell.data_type != "f", f"formula cell {ws.title}!{cell.coordinate}"
                if isinstance(cell.value, str):
                    assert not cell.value.startswith("=") or cell.value == "=", (
                        f"possible formula {ws.title}!{cell.coordinate}: {cell.value!r}"
                    )


@pytest.mark.parametrize("planted", [False, True])
def test_summary_disclaimer_counts_and_inputs(tmp_path: Path, planted: bool) -> None:
    run = _make_run(planted=planted)
    out = tmp_path / "summary.xlsx"
    DefaultExcelWriter().write_workbook(run, out)
    wb = _load(out)
    ws = wb["Summary"]

    strings = _all_cell_strings(ws)
    assert DISCLAIMER in strings
    kv = _summary_kv(ws)
    assert kv["Run ID"] == run.run_id
    assert kv["Reporting Date"] == "2026-12-31"
    assert kv["PY Date (Prior Year Date)"] == "2025-12-31"
    assert "dollars" in str(kv["Presentation Unit"])
    assert _as_decimal(kv["Rounding Tolerance ($)"]) == Decimal("10")
    assert kv["AI Provider"] == "ollama"
    assert kv["AI Model"] == "test-model"
    assert kv["Tool Version"] == run.tool_version

    # All five DocumentKind slots are listed explicitly.
    for kind in DocumentKind:
        label = next(k for k in kv if k.startswith(kind.value))
        expected = "Provided" if run.has_document(kind) else "Missing"
        assert kv[label] == expected
    missing_labels = [k for k, v in kv.items() if v == "Missing"]
    assert any("accounting_policies" in label for label in missing_labels)

    expected_counts = {
        CheckStatus.PASS.display_label: sum(1 for c in run.checks if c.status is CheckStatus.PASS),
        CheckStatus.PASS_ROUNDING.display_label: sum(
            1 for c in run.checks if c.status is CheckStatus.PASS_ROUNDING
        ),
        CheckStatus.EXCEPTION.display_label: sum(
            1 for c in run.checks if c.status is CheckStatus.EXCEPTION
        ),
        CheckStatus.NOT_PERFORMED.display_label: sum(
            1 for c in run.checks if c.status is CheckStatus.NOT_PERFORMED
        ),
    }
    for label, count in expected_counts.items():
        assert kv[label] == count
    assert kv["Total"] == len(run.checks)

    assert kv["AI"] == sum(1 for m in run.mappings if m.decided_by is DecisionSource.AI)
    assert kv["Human"] == sum(1 for m in run.mappings if m.decided_by is DecisionSource.HUMAN)
    assert kv["Pending Review"] == sum(
        1 for m in run.mappings if m.status is MappingStatus.PENDING_REVIEW
    )


def test_checks_performed_all_checks_and_locations(tmp_path: Path) -> None:
    run = _make_run(planted=True)
    out = tmp_path / "checks.xlsx"
    write_tieout_workbook(run, out)
    wb = _load(out)
    ws = wb["Checks Performed"]
    headers = _header_map(ws)
    for expected in (
        "Check ID",
        "Type",
        "Description",
        "Inputs",
        "Figures & Locations",
        "Status",
        "Tickmark",
        "TB/LS Refs",
        "Reason",
    ):
        assert expected in headers
    assert any(name.startswith("Expected") for name in headers)
    assert any(name.startswith("Actual") for name in headers)
    assert any(name.startswith("Difference") for name in headers)

    rows = _data_rows(ws, headers)
    assert [r["Check ID"] for r in rows] == [c.id for c in run.checks]
    expected_locations = "draft_fs.xlsx:Balance Sheet!C5; draft_fs.xlsx:Balance Sheet!C6"
    assert rows[0]["Figures & Locations"] == expected_locations
    assert rows[0]["Status"] == CheckStatus.PASS.display_label
    assert rows[1]["Status"] == CheckStatus.PASS_ROUNDING.display_label


def test_exceptions_only_sorted_desc_with_blank_resolution(tmp_path: Path) -> None:
    run = _make_run(planted=True)
    out = tmp_path / "exceptions.xlsx"
    write_tieout_workbook(run, out)
    wb = _load(out)

    ws = wb["Exceptions"]
    assert ws.freeze_panes == "A2"
    headers = _header_map(ws)
    assert "Resolution" in headers
    rows = _data_rows(ws, headers)
    assert [r["Check ID"] for r in rows] == ["chk_exc_large", "chk_exc_small"]
    diff_key = next(k for k in headers if k.startswith("Difference"))
    diffs = [_as_decimal(r[diff_key]) for r in rows]
    assert diffs == [Decimal("5000"), Decimal("-250")]
    assert [abs(d) for d in diffs] == sorted([abs(d) for d in diffs], reverse=True)
    assert all(r["Status"] == CheckStatus.EXCEPTION.display_label for r in rows)
    assert all(r["Resolution"] in (None, "") for r in rows)
    assert all(r["Resolution"] is None or r["Resolution"] == "" for r in rows)

    # Rounding differences never leak into Exceptions.
    assert "chk_round" not in [r["Check ID"] for r in rows]


def test_rounding_differences_only_pass_rounding(tmp_path: Path) -> None:
    run = _make_run(planted=True)
    out = tmp_path / "rounding.xlsx"
    write_tieout_workbook(run, out)
    wb = _load(out)
    ws = wb["Rounding Differences"]
    headers = _header_map(ws)
    rows = _data_rows(ws, headers)
    assert [r["Check ID"] for r in rows] == ["chk_round"]
    assert rows[0]["Status"] == CheckStatus.PASS_ROUNDING.display_label
    diff_key = next(k for k in headers if k.startswith("Difference"))
    assert _as_decimal(rows[0][diff_key]) == Decimal("5")

    zero_run_out = tmp_path / "rounding_clean.xlsx"
    write_tieout_workbook(_make_run(planted=False), zero_run_out)
    wb2 = _load(zero_run_out)
    clean_rows = _data_rows(wb2["Rounding Differences"], _header_map(wb2["Rounding Differences"]))
    # clean run also has a rounding check; this variant asserts filtering purity only.
    assert all(r["Status"] == CheckStatus.PASS_ROUNDING.display_label for r in clean_rows)


def test_clean_run_has_no_exceptions(tmp_path: Path) -> None:
    out = tmp_path / "clean.xlsx"
    write_tieout_workbook(_make_run(planted=False), out)
    wb = _load(out)
    headers = _header_map(wb["Exceptions"])
    assert _data_rows(wb["Exceptions"], headers) == []


def test_not_performed_sheet(tmp_path: Path) -> None:
    run = _make_run(planted=True)
    out = tmp_path / "notperf.xlsx"
    write_tieout_workbook(run, out)
    wb = _load(out)
    ws = wb["Not Performed"]
    headers = _header_map(ws)
    assert set(headers) == {"Check ID", "Type", "Description", "Reason", "Mapping ID"}
    rows = _data_rows(ws, headers)
    assert len(rows) == 1
    assert rows[0]["Check ID"] == "chk_notperf"
    assert rows[0]["Type"] == CheckType.PY_COMPARATIVE.value
    assert "missing" in str(rows[0]["Reason"]).lower()
    assert rows[0]["Mapping ID"] == "m_pending"


def test_mappings_decided_by_ai_vs_human(tmp_path: Path) -> None:
    run = _make_run(planted=True)
    out = tmp_path / "mappings.xlsx"
    write_tieout_workbook(run, out)
    wb = _load(out)
    ws = wb["Mappings"]
    headers = _header_map(ws)
    rows = _data_rows(ws, headers)
    by_id = {r["Mapping ID"]: r for r in rows}
    assert by_id["m_ai"]["Decided By"] == "AI"
    assert by_id["m_human"]["Decided By"] == "Human"
    assert by_id["m_pending"]["Decided By"] == "AI"
    assert by_id["m_pending"]["Status"] == MappingStatus.PENDING_REVIEW.value
    assert "fig_cash" in str(by_id["m_ai"]["From"])
    assert "Cash and Cash Equivalents" in str(by_id["m_ai"]["From"])
    assert "tb_101" in str(by_id["m_ai"]["To"])
    assert by_id["m_ai"]["Relation"] == MappingRelation.FS_TO_TB.value


def test_tb_and_ajes_separation_and_adjusted_balances(tmp_path: Path) -> None:
    run = _make_run(planted=True)
    out = tmp_path / "tb.xlsx"
    write_tieout_workbook(run, out)
    wb = _load(out)
    ws = wb["TB & AJEs"]

    titles = [str(row[0].value) for row in ws.iter_rows() if row and row[0].value]
    assert any(t.startswith("Section 1:") for t in titles)
    assert any(t.startswith("Section 2:") for t in titles)
    assert any(t.startswith("Section 3:") for t in titles)

    tb_rows = _section_data_rows(ws, "Section 1:", "Section 2:")
    by_account = {str(row[0]): row for row in tb_rows}
    # Pre-AJE, Posted Net, Adjusted — proposed AJE-002 (9999) must NOT be applied.
    assert _as_decimal(by_account["101"][3]) == Decimal("10000")
    assert _as_decimal(by_account["101"][4]) == Decimal("1000")
    assert _as_decimal(by_account["101"][5]) == Decimal("11000")
    assert _as_decimal(by_account["201"][5]) == Decimal("-5000")
    assert _as_decimal(by_account["301"][5]) == Decimal("-6000")
    assert by_account["101"][2] == "LS-1"

    posted_rows = _section_data_rows(ws, "Section 2:", "Section 3:")
    proposed_rows = _section_data_rows(ws, "Section 3:", None)
    assert {str(r[0]) for r in posted_rows} == {"AJE-001"}
    assert {str(r[0]) for r in proposed_rows} == {"AJE-002"}
    assert {str(r[1]) for r in posted_rows} == {"101", "201"}
    assert {str(r[1]) for r in proposed_rows} == {"101", "301"}
    # Debit/credit values in posted section.
    posted_101 = next(r for r in posted_rows if str(r[1]) == "101")
    assert _as_decimal(posted_101[2]) == Decimal("1000")
    assert _as_decimal(posted_101[3]) == Decimal("0")


def test_tb_money_number_format(tmp_path: Path) -> None:
    out = tmp_path / "fmt.xlsx"
    write_tieout_workbook(_make_run(planted=True), out)
    wb = _load(out)
    ws = wb["TB & AJEs"]
    # Section 1 adjusted balance for account 101 is row 3, column F.
    cell = ws.cell(row=3, column=6)
    assert cell.value == 11000
    assert "$#,##0" in cell.number_format


def test_legend_matches_tickmark_legend(tmp_path: Path) -> None:
    out = tmp_path / "legend.xlsx"
    write_tieout_workbook(_make_run(planted=False), out)
    wb = _load(out)
    ws = wb["Legend"]
    headers = _header_map(ws)
    rows = _data_rows(ws, headers)
    meaning_key = "Meaning" if "Meaning" in headers else next(iter(headers))
    tick_key = "Tickmark" if "Tickmark" in headers else next(k for k in headers if k != meaning_key)
    actual = [(str(r[tick_key]), str(r[meaning_key])) for r in rows]
    assert actual == [(code, meaning) for code, meaning in TICKMARK_LEGEND]


def test_inputs_log_hashes_and_tool_version(tmp_path: Path) -> None:
    run = _make_run(planted=True)
    out = tmp_path / "inputs.xlsx"
    write_tieout_workbook(run, out)
    wb = _load(out)
    ws = wb["Inputs Log"]
    headers = _header_map(ws)
    rows = _data_rows(ws, headers)
    assert len(rows) == len(run.documents)
    hashes = {str(r["SHA-256 Hash"]) for r in rows}
    assert hashes == {d.sha256 for d in run.documents}
    assert all(len(h) == 64 for h in hashes)
    assert all(r["Tool Version"] == run.tool_version for r in rows)
    assert {r["Document Kind"] for r in rows} == {d.kind.value for d in run.documents}
    assert {r["File Name"] for r in rows} == {d.file_name for d in run.documents}
