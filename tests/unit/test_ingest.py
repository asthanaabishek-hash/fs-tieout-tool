"""Unit tests for PDF, DOCX, XLSX, CSV ingestion, coordinates, and scanned PDF detection (M3)."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pymupdf
import pytest
from docx import Document as DocxDocument
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas

from tieout.ingest import (
    ScannedPDFError,
    ingest_ajes,
    ingest_docx_fs,
    ingest_inputs,
    ingest_pdf_fs,
    ingest_trial_balance,
    ingest_xlsx_fs,
)
from tieout.model import (
    AJEStatus,
    ColumnPeriod,
    DocumentKind,
    PresentationUnit,
    RunSettings,
    StatementType,
)

_SYNTH = Path(__file__).resolve().parents[2] / "testdata" / "synthetic"


def test_ingest_synthetic_pdf_extracts_figures_and_bboxes() -> None:
    pdf_path = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    bundle = ingest_pdf_fs(pdf_path, reporting_year=2025, py_year=2024)

    assert bundle.document.page_count and bundle.document.page_count >= 1
    assert len(bundle.statements) >= 4
    assert len(bundle.notes) >= 7
    assert len(bundle.figures) >= 50

    # Every extracted figure must have exact PDF page + valid bounding box
    for fig in bundle.figures:
        assert fig.source_location.page is not None
        assert fig.source_location.bbox is not None
        bbox = fig.source_location.bbox
        assert bbox.x1 > bbox.x0
        assert bbox.y1 > bbox.y0

    stmt_types = {s.statement_type for s in bundle.statements}
    assert StatementType.BALANCE_SHEET in stmt_types
    assert StatementType.INCOME_STATEMENT in stmt_types
    assert StatementType.CASH_FLOW in stmt_types
    assert StatementType.EQUITY in stmt_types

    # Verify CY and PY figures exist
    periods = {f.column for f in bundle.figures}
    assert ColumnPeriod.CY in periods
    assert ColumnPeriod.PY in periods


def test_ingest_synthetic_docx_maps_rendered_pdf_coordinates(tmp_path: Path) -> None:
    docx_path = _SYNTH / "beacon_advisory" / "clean" / "draft_fs.docx"
    rendered_pdf = tmp_path / "rendered_docx.pdf"
    bundle, out_pdf = ingest_docx_fs(
        docx_path,
        reporting_year=2025,
        py_year=2024,
        rendered_pdf_path=rendered_pdf,
    )

    assert out_pdf is not None and out_pdf.exists()
    assert len(bundle.figures) >= 50
    mapped_count = sum(
        1
        for f in bundle.figures
        if f.source_location.rendered_pdf_page is not None
        and f.source_location.rendered_pdf_bbox is not None
    )
    assert mapped_count == len(bundle.figures)


def test_ingest_synthetic_xlsx_keeps_cell_refs_and_detects_thousands(tmp_path: Path) -> None:
    xlsx_path = _SYNTH / "crestline_manufacturing" / "clean" / "draft_fs.xlsx"
    rendered_pdf = tmp_path / "rendered_xlsx.pdf"
    bundle, out_pdf = ingest_xlsx_fs(
        xlsx_path,
        reporting_year=2025,
        py_year=2024,
        rendered_pdf_path=rendered_pdf,
    )

    assert out_pdf is not None and out_pdf.exists()
    assert bundle.detected_unit is PresentationUnit.THOUSANDS
    assert len(bundle.figures) >= 50
    assert all(f.unit is PresentationUnit.THOUSANDS for f in bundle.figures)
    assert all(f.source_location.sheet and f.source_location.cell for f in bundle.figures)
    assert all(f.source_location.rendered_pdf_page is not None for f in bundle.figures)


def test_ingest_pdf_and_docx_detect_thousands_on_crestline() -> None:
    pdf_bundle = ingest_pdf_fs(_SYNTH / "crestline_manufacturing" / "clean" / "draft_fs.pdf")
    docx_bundle, _ = ingest_docx_fs(_SYNTH / "crestline_manufacturing" / "clean" / "draft_fs.docx")
    assert pdf_bundle.detected_unit is PresentationUnit.THOUSANDS
    assert docx_bundle.detected_unit is PresentationUnit.THOUSANDS


def test_ingest_tb_and_ajes_xlsx_and_csv() -> None:
    base = _SYNTH / "apex_distribution" / "clean"
    _doc_x, tb_x = ingest_trial_balance(base / "trial_balance.xlsx")
    _doc_c, tb_c = ingest_trial_balance(base / "trial_balance.csv")
    assert len(tb_x) == len(tb_c) > 5
    assert sum((a.balance for a in tb_x), Decimal("0")) == Decimal("0")
    assert sum((a.balance for a in tb_c), Decimal("0")) == Decimal("0")
    assert all(a.lead_sheet_ref for a in tb_x)

    _ad_x, ajes_x = ingest_ajes(base / "ajes.xlsx")
    _ad_c, ajes_c = ingest_ajes(base / "ajes.csv")
    assert len(ajes_x) == len(ajes_c) >= 2
    assert {a.status for a in ajes_x} == {AJEStatus.POSTED, AJEStatus.PROPOSED}
    assert {a.status for a in ajes_c} == {AJEStatus.POSTED, AJEStatus.PROPOSED}


def test_scanned_pdf_detection_raises_clear_error(tmp_path: Path) -> None:
    scanned = tmp_path / "scanned.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)
    # Draw a graphic shape with zero text layer (mimics scanned page)
    page.draw_rect(pymupdf.Rect(50, 50, 400, 400), color=(0, 0, 0))
    doc.save(str(scanned))
    doc.close()

    with pytest.raises(ScannedPDFError, match="Scanned PDF not supported yet"):
        ingest_pdf_fs(scanned)


def test_borderless_pdf_fallback_extracts_figures_and_bboxes(tmp_path: Path) -> None:
    pdf_path = tmp_path / "borderless_10k.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(72, 740, "Consolidated Balance Sheet (in thousands)")
    c.setFont("Helvetica", 10)
    c.drawString(360, 715, "2025")
    c.drawString(440, 715, "2024")
    c.drawString(72, 695, "Cash and cash equivalents")
    c.drawString(360, 695, "$12,500")
    c.drawString(440, 695, "$10,200")
    c.drawString(72, 675, "Total Assets")
    c.drawString(360, 675, "45,000")
    c.drawString(440, 675, "40,000")
    c.save()

    bundle = ingest_pdf_fs(pdf_path)
    assert bundle.detected_unit is PresentationUnit.THOUSANDS
    assert len(bundle.figures) == 4
    values = [f.value for f in bundle.figures]
    assert values == [Decimal("12500"), Decimal("10200"), Decimal("45000"), Decimal("40000")]
    assert all(f.source_location.bbox is not None for f in bundle.figures)


def test_unified_ingest_inputs_handles_optional_files_and_policies(tmp_path: Path) -> None:
    base = _SYNTH / "apex_distribution" / "clean"
    policies_path = tmp_path / "policies.docx"
    pdoc = DocxDocument()
    pdoc.add_heading("Accounting Policies", level=1)
    pdoc.add_paragraph("Revenue is recognized upon transfer of control.")
    pdoc.save(policies_path)

    run, draft_pdf = ingest_inputs(
        draft_fs=base / "draft_fs.pdf",
        py_fs=base / "py_fs.pdf",
        tb=base / "trial_balance.xlsx",
        aje=base / "ajes.csv",
        policies=policies_path,
        settings=RunSettings(reporting_date="2025-12-31", py_date="2024-12-31"),
        pdf_work_dir=tmp_path,
    )
    assert draft_pdf.exists()
    assert run.has_document(DocumentKind.DRAFT_FS)
    assert run.has_document(DocumentKind.PY_FS)
    assert run.has_document(DocumentKind.TRIAL_BALANCE)
    assert run.has_document(DocumentKind.AJE)
    assert run.has_document(DocumentKind.ACCOUNTING_POLICIES)

    # Draft-only run (all optional inputs omitted) must work cleanly
    minimal_run, _ = ingest_inputs(draft_fs=base / "draft_fs.docx", pdf_work_dir=tmp_path)
    assert minimal_run.has_document(DocumentKind.DRAFT_FS)
    assert not minimal_run.has_document(DocumentKind.TRIAL_BALANCE)
    assert not minimal_run.has_document(DocumentKind.PY_FS)
