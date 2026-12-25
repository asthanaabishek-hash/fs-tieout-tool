"""Unit tests for the frozen canonical data model (M0)."""

from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

import pytest
from pydantic import ValidationError

from tieout.model import (
    AJE,
    DISCLAIMER,
    SCHEMA_VERSION,
    TICKMARK_LEGEND,
    AJELine,
    AJEStatus,
    BoundingBox,
    CheckResult,
    CheckStatus,
    CheckType,
    Column,
    ColumnPeriod,
    DecisionSource,
    Document,
    DocumentKind,
    Figure,
    FileFormat,
    Mapping,
    MappingContext,
    MappingItemSummary,
    MappingProposal,
    MappingRelation,
    MappingResponse,
    MappingStatus,
    MappingTaskType,
    Note,
    PresentationUnit,
    Row,
    RunSettings,
    SourceLocation,
    Statement,
    StatementType,
    Table,
    TBAccount,
    TieOutRun,
)


def _sample_location() -> SourceLocation:
    return SourceLocation(
        document_id="doc_draft",
        file_name="draft.pdf",
        page=1,
        bbox=BoundingBox(x0=100.0, y0=200.0, x1=180.0, y1=214.0),
    )


def test_decimal_enforced_rejects_float() -> None:
    with pytest.raises(ValidationError):
        Figure(
            id="fig_1",
            value=100.50,  # type: ignore[arg-type]
            label="Cash",
            source_location=_sample_location(),
        )

    with pytest.raises(ValidationError):
        TBAccount(
            id="tb_1010",
            number="1010",
            name="Cash",
            balance=100.0,  # type: ignore[arg-type]
        )

    with pytest.raises(ValidationError):
        AJELine(
            account_number="1010",
            debit=10.25,  # type: ignore[arg-type]
        )

    with pytest.raises(ValidationError):
        RunSettings(tolerance=1.5)  # type: ignore[arg-type]


def test_decimal_accepts_decimal_int_and_str() -> None:
    fig_dec = Figure(
        id="fig_1",
        value=Decimal("12345.67"),
        label="Cash",
        source_location=_sample_location(),
    )
    fig_int = Figure(
        id="fig_2",
        value=500,  # type: ignore[arg-type]
        label="AR",
        source_location=_sample_location(),
    )
    fig_str = Figure(
        id="fig_3",
        value="-999.05",  # type: ignore[arg-type]
        label="Allowance",
        source_location=_sample_location(),
    )
    assert fig_dec.value == Decimal("12345.67")
    assert fig_int.value == Decimal("500")
    assert fig_str.value == Decimal("-999.05")


def test_decimal_rejects_bool_nan_and_inf() -> None:
    for bad in (True, "NaN", "Infinity", "-Infinity", Decimal("NaN")):
        with pytest.raises(ValidationError):
            Figure(
                id="fig_bad",
                value=bad,  # type: ignore[arg-type]
                label="Bad",
                source_location=_sample_location(),
            )


def test_presentation_unit_scaling() -> None:
    fig = Figure(
        id="fig_k",
        value=Decimal("250"),
        label="Revenue",
        unit=PresentationUnit.THOUSANDS,
        source_location=_sample_location(),
    )
    assert fig.value_in_dollars == Decimal("250000")
    assert PresentationUnit.DOLLARS.multiplier == Decimal("1")
    assert PresentationUnit.MILLIONS.multiplier == Decimal("1000000")


def test_canonical_run_round_trip_json(tmp_path: Path) -> None:
    loc = _sample_location()
    doc = Document(
        id="doc_draft",
        kind=DocumentKind.DRAFT_FS,
        file_name="draft.pdf",
        file_path="/tmp/draft.pdf",
        file_format=FileFormat.PDF,
        sha256="a" * 64,
        page_count=5,
    )
    stmt = Statement(
        id="stmt_bs",
        document_id="doc_draft",
        statement_type=StatementType.BALANCE_SHEET,
        title="Balance Sheet",
        table_ids=["tbl_bs"],
        pages=[1],
    )
    note = Note(
        id="note_4",
        document_id="doc_draft",
        number="4",
        title="Property and Equipment",
        table_ids=["tbl_n4"],
        pages=[3],
    )
    tbl = Table(
        id="tbl_bs",
        title="Balance Sheet",
        document_id="doc_draft",
        statement_or_note_id="stmt_bs",
        columns=[Column(id="col_cy", index=1, header="2025", period=ColumnPeriod.CY)],
        rows=[Row(id="row_cash", index=0, label="Cash", figure_ids=["fig_cash_cy"])],
        page=1,
    )
    fig = Figure(
        id="fig_cash_cy",
        value=Decimal("100000.25"),
        raw_text="$100,000.25",
        column=ColumnPeriod.CY,
        column_header="2025",
        label="Cash",
        statement_or_note_id="stmt_bs",
        table_id="tbl_bs",
        row_id="row_cash",
        col_id="col_cy",
        source_location=loc,
    )
    tb = TBAccount(
        id="tb_1010",
        number="1010",
        name="Cash - Operating",
        balance=Decimal("95000.25"),
        debit=Decimal("95000.25"),
        credit=Decimal("0"),
        lead_sheet_ref="LS-A",
    )
    aje = AJE(
        id="aje_1",
        entry_number="AJE-01",
        description="Record wire in transit",
        status=AJEStatus.POSTED,
        lines=[
            AJELine(account_number="1010", debit=Decimal("5000"), credit=Decimal("0")),
            AJELine(account_number="1200", debit=Decimal("0"), credit=Decimal("5000")),
        ],
    )
    mapping = Mapping(
        id="map_1",
        from_ids=["fig_cash_cy"],
        to_ids=["tb_1010"],
        relation=MappingRelation.FS_TO_TB,
        confidence=0.96,
        decided_by=DecisionSource.AI,
        status=MappingStatus.ACCEPTED,
        rationale="Cash line maps to Cash - Operating account",
    )
    check = CheckResult(
        id="chk_1",
        check_type=CheckType.FS_TO_TB,
        description="Cash agrees to TB + posted AJEs",
        inputs=["Cash (CY)", "TB 1010"],
        expected=Decimal("100000.25"),
        actual=Decimal("100000.25"),
        difference=Decimal("0"),
        status=CheckStatus.PASS,
        figure_ids=["fig_cash_cy"],
        locations=[loc],
        mapping_id="map_1",
        tickmark_code="LS-A",
        tb_refs=["LS-A"],
    )

    run = TieOutRun(
        run_id="run_test_001",
        settings=RunSettings(
            reporting_date="2025-12-31",
            py_date="2024-12-31",
            unit=PresentationUnit.DOLLARS,
            tolerance=Decimal("1"),
        ),
        documents=[doc],
        statements=[stmt],
        notes=[note],
        tables=[tbl],
        figures=[fig],
        tb_accounts=[tb],
        ajes=[aje],
        mappings=[mapping],
        checks=[check],
    )

    out_file = tmp_path / "run.json"
    run.save(out_file)
    reloaded = TieOutRun.load(out_file)

    assert reloaded.schema_version == SCHEMA_VERSION
    assert reloaded.figure_by_id("fig_cash_cy") is not None
    assert reloaded.figure_by_id("fig_cash_cy").value == Decimal("100000.25")  # type: ignore[union-attr]
    assert reloaded.tb_by_number("1010") is not None
    assert reloaded.statement_by_id("stmt_bs") is not None
    assert reloaded.note_by_id("note_4") is not None
    assert reloaded.table_by_id("tbl_bs") is not None
    assert reloaded.has_document(DocumentKind.DRAFT_FS)
    assert not reloaded.has_document(DocumentKind.TRIAL_BALANCE)
    assert reloaded.ajes[0].lines[0].net_amount == Decimal("5000")


def test_interrupted_save_preserves_existing_file_and_leaves_no_temp(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    original = TieOutRun(run_id="run_original")
    run_file = tmp_path / "run.json"
    original.save(run_file)
    original_text = run_file.read_text(encoding="utf-8")

    def failing_fsync(fd: int) -> None:
        raise OSError("simulated I/O failure during save")

    monkeypatch.setattr("tieout.model.schema.os.fsync", failing_fsync)
    updated = TieOutRun(run_id="run_updated")
    with pytest.raises(OSError, match="simulated I/O failure"):
        updated.save(run_file)

    assert run_file.read_text(encoding="utf-8") == original_text
    reloaded = TieOutRun.load(run_file)
    assert reloaded.run_id == "run_original"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["run.json"]


def test_mapping_signs_and_llm_boundary_have_no_money_fields() -> None:
    with pytest.raises(ValidationError):
        Mapping(
            id="map_bad",
            from_ids=["f1"],
            to_ids=["f2"],
            relation=MappingRelation.FOOTING,
            confidence=0.9,
            signs={"f1": 2},
        )

    ctx = MappingContext(
        task=MappingTaskType.NOTE_TO_FACE,
        source_items=[MappingItemSummary(id="fig_n4_tot", label="Total PPE, net", is_total=True)],
        target_items=[MappingItemSummary(id="fig_bs_ppe", label="Property and equipment, net")],
        allowed_ids=["fig_n4_tot", "fig_bs_ppe"],
    )
    resp = MappingResponse(
        mappings=[
            MappingProposal(
                from_ids=["fig_n4_tot"],
                to_ids=["fig_bs_ppe"],
                relation=MappingRelation.NOTE_TO_FACE,
                confidence=0.95,
                rationale="Note total matches face PPE line.",
            )
        ]
    )
    assert len(ctx.allowed_ids) == 2
    assert resp.mappings[0].from_ids == ["fig_n4_tot"]
    assert "value" not in MappingItemSummary.model_fields


def test_checked_in_schema_v1_matches_live_model() -> None:
    schema_path = (
        Path(__file__).resolve().parents[2] / "src" / "tieout" / "model" / "schema_v1.json"
    )
    checked_in = json.loads(schema_path.read_text(encoding="utf-8"))
    assert checked_in == TieOutRun.model_json_schema()


def test_export_json_schema_and_constants(tmp_path: Path) -> None:
    schema_path = tmp_path / "tieout_schema.json"
    schema = TieOutRun.export_json_schema(schema_path)
    assert schema_path.exists()
    assert schema["title"] == "TieOutRun"
    assert "not an audit" in DISCLAIMER.lower()
    assert len(TICKMARK_LEGEND) == 9
