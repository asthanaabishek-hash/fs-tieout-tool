"""Unit tests for the PDF markup renderer (M5)."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pymupdf

from tieout.ingest import ingest_pdf_fs
from tieout.model import (
    CheckResult,
    CheckStatus,
    CheckType,
    DocumentKind,
    RunSettings,
    TieOutRun,
)
from tieout.model.constants import DISCLAIMER, TICKMARK_LEGEND
from tieout.outputs.pdf_markup import DefaultPDFMarkupRenderer, render_marked_pdf

_SYNTH = Path(__file__).resolve().parents[2] / "testdata" / "synthetic"


def _pick_figures_with_pdf_bbox(run: TieOutRun, count: int = 8):
    picked = []
    for fig in run.figures:
        loc = fig.source_location
        if loc.page is not None and loc.bbox is not None:
            picked.append(fig)
        if len(picked) >= count:
            break
    assert len(picked) >= count, "Synthetic draft FS PDF did not yield enough figures with bboxes"
    return picked


def _build_run_with_checks(source_pdf: Path) -> tuple[TieOutRun, list[CheckResult]]:
    bundle = ingest_pdf_fs(source_pdf, reporting_year=2025, py_year=2024)
    run = TieOutRun(
        run_id="run_pdf_markup_test",
        settings=RunSettings(
            reporting_date="2025-12-31",
            py_date="2024-12-31",
            tolerance=Decimal("1"),
            provider="ollama",
            model="llama3.2",
        ),
        documents=[bundle.document],
        statements=bundle.statements,
        notes=bundle.notes,
        tables=bundle.tables,
        figures=bundle.figures,
    )

    figs = _pick_figures_with_pdf_bbox(run, count=8)
    # Assign checks covering required statuses/tickmarks.
    checks: list[CheckResult] = [
        CheckResult(
            id="chk_pass_f",
            check_type=CheckType.FOOTING,
            description="Cash and cash equivalents footing",
            inputs=[figs[0].id],
            expected=Decimal("1000"),
            actual=Decimal("1000"),
            difference=Decimal("0"),
            status=CheckStatus.PASS,
            figure_ids=[figs[0].id],
            locations=[figs[0].source_location],
            tickmark_code="F",
        ),
        CheckResult(
            id="chk_pass_ls",
            check_type=CheckType.FS_TO_TB,
            description="Accounts receivable agrees to TB",
            inputs=[figs[1].id],
            expected=Decimal("2000"),
            actual=Decimal("2000"),
            difference=Decimal("0"),
            status=CheckStatus.PASS,
            figure_ids=[figs[1].id],
            locations=[figs[1].source_location],
            tickmark_code="LS-A",
            tb_refs=["LS-A"],
        ),
        CheckResult(
            id="chk_pass_py",
            check_type=CheckType.PY_COMPARATIVE,
            description="PY comparative agrees",
            inputs=[figs[2].id],
            expected=Decimal("3000"),
            actual=Decimal("3000"),
            difference=Decimal("0"),
            status=CheckStatus.PASS,
            figure_ids=[figs[2].id],
            locations=[figs[2].source_location],
            tickmark_code="PY",
        ),
        CheckResult(
            id="chk_pass_n1",
            check_type=CheckType.NOTE_TO_FACE,
            description="Note 1 agrees to face statement",
            inputs=[figs[3].id],
            expected=Decimal("4000"),
            actual=Decimal("4000"),
            difference=Decimal("0"),
            status=CheckStatus.PASS,
            figure_ids=[figs[3].id],
            locations=[figs[3].source_location],
            tickmark_code="N1",
        ),
        CheckResult(
            id="chk_pass_eq",
            check_type=CheckType.SAME_AS,
            description="Internal consistency tie",
            inputs=[figs[4].id],
            expected=Decimal("5000"),
            actual=Decimal("5000"),
            difference=Decimal("0"),
            status=CheckStatus.PASS,
            figure_ids=[figs[4].id],
            locations=[figs[4].source_location],
            tickmark_code="=",
        ),
        CheckResult(
            id="chk_rounding",
            check_type=CheckType.CROSS_CAST,
            description="Revenue cross-cast rounding difference",
            inputs=[figs[5].id],
            expected=Decimal("6001"),
            actual=Decimal("6000"),
            difference=Decimal("-1"),
            status=CheckStatus.PASS_ROUNDING,
            figure_ids=[figs[5].id],
            locations=[figs[5].source_location],
            tickmark_code="R",
        ),
        CheckResult(
            id="chk_exception",
            check_type=CheckType.FS_TO_TB,
            description="Inventory does not agree to TB",
            inputs=[figs[6].id],
            expected=Decimal("12345"),
            actual=Decimal("12000"),
            difference=Decimal("-345"),
            status=CheckStatus.EXCEPTION,
            figure_ids=[figs[6].id],
            locations=[figs[6].source_location],
            tickmark_code="!",
            reason="Unreconciled difference",
            tb_refs=["LS-B"],
        ),
        CheckResult(
            id="chk_not_performed",
            check_type=CheckType.PY_COMPARATIVE,
            description="PY figure missing for comparison",
            inputs=[figs[7].id],
            expected=None,
            actual=None,
            difference=None,
            status=CheckStatus.NOT_PERFORMED,
            figure_ids=[figs[7].id],
            locations=[figs[7].source_location],
            tickmark_code="?",
            reason="PY figure missing",
        ),
    ]

    run.checks.extend(checks)
    return run, checks


def test_render_marked_pdf_adds_legend_and_tickmarks(tmp_path: Path) -> None:
    source_pdf = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    run, _checks = _build_run_with_checks(source_pdf)
    out_pdf = tmp_path / "marked.pdf"

    renderer = DefaultPDFMarkupRenderer()
    result = renderer.render_marked_pdf(run, source_pdf, out_pdf)

    assert result == out_pdf
    assert out_pdf.exists()

    src_doc = pymupdf.open(str(source_pdf))
    out_doc = pymupdf.open(str(out_pdf))
    try:
        # Page count = source + 1 legend page
        assert out_doc.page_count == src_doc.page_count + 1

        # Legend page is page 1 (index 0)
        legend_text = out_doc[0].get_text("text")
        assert "Financial Statement Tie-Out" in legend_text
        assert "Marked-Up Draft FS" in legend_text
        assert DISCLAIMER in legend_text
        assert "Run ID: run_pdf_markup_test" in legend_text
        assert "Reporting Date: 2025-12-31" in legend_text
        assert "PY Date: 2024-12-31" in legend_text
        assert "Presentation Unit:" in legend_text
        assert "Rounding Tolerance:" in legend_text
        assert "AI Provider / Model: ollama / llama3.2" in legend_text
        assert "Pass=5" in legend_text
        assert "Rounding=1" in legend_text
        assert "Exceptions=1" in legend_text
        assert "Not Performed=1" in legend_text

        # Legend contains all tickmark symbols/meanings
        for symbol, meaning in TICKMARK_LEGEND:
            assert symbol in legend_text
            normalized_meaning = meaning.replace("\u2014", "-").replace("\u2013", "-")
            assert normalized_meaning[:25] in legend_text

        # Annotated draft pages contain placed tickmark strings.
        all_text = ""
        for i in range(1, out_doc.page_count):
            all_text += "\n" + out_doc[i].get_text("text")
        for token in ("LS-A", "PY", "F", "R", "!", "?", "N1", "="):
            assert token in all_text

        # Exception figure page contains at least one annotation with expected/actual/difference.
        exception_annots = []
        for i in range(out_doc.page_count):
            page = out_doc[i]
            for annot in page.annots() or []:
                info = annot.info or {}
                content = (info.get("content") or "").strip()
                if "Expected:" in content and "Actual:" in content and "Difference:" in content:
                    exception_annots.append((i, content))
        assert exception_annots, "Expected at least one exception annotation with amounts"
        # Verify the specific exception amounts are present
        assert any(
            "12345" in content and "12000" in content and "-345" in content
            for _, content in exception_annots
        )
        assert any("Inventory does not agree to TB" in content for _, content in exception_annots)
    finally:
        out_doc.close()
        src_doc.close()


def test_module_level_render_function(tmp_path: Path) -> None:
    source_pdf = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    run, _checks = _build_run_with_checks(source_pdf)
    out_pdf = tmp_path / "marked_func.pdf"

    result = render_marked_pdf(run, source_pdf, out_pdf)
    assert result == out_pdf
    assert out_pdf.exists()

    with pymupdf.open(str(out_pdf)) as doc:
        assert doc.page_count >= 2
        assert "Tickmark Legend" in doc[0].get_text("text")


def _normalized_page_text(page: pymupdf.Page) -> str:
    return " ".join(page.get_text("text").split())


def _assert_page_text_within_bounds(page: pymupdf.Page) -> None:
    page_rect = page.rect
    for block in page.get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                x0, y0, x1, y1 = span["bbox"]
                assert x0 >= page_rect.x0 - 0.5, f"text starts left of page: {span['text']!r}"
                assert y0 >= page_rect.y0 - 0.5, f"text starts above page: {span['text']!r}"
                assert x1 <= page_rect.x1 + 0.5, f"text overflows right of page: {span['text']!r}"
                assert y1 <= page_rect.y1 + 0.5, f"text overflows bottom of page: {span['text']!r}"


def test_ocr_notice_shown_when_draft_fs_used_ocr(tmp_path: Path) -> None:
    source_pdf = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    run, _checks = _build_run_with_checks(source_pdf)
    run.documents[0].metadata = {"ocr_used": True, "ocr_backend": "rapidocr"}
    out_pdf = tmp_path / "marked_draft_ocr.pdf"

    render_marked_pdf(run, source_pdf, out_pdf)

    with pymupdf.open(str(out_pdf)) as doc:
        page = doc[0]
        legend_text = _normalized_page_text(page)
        assert "OCR Verification Notice" in legend_text
        assert "rapidocr" in legend_text
        assert "verify material figures" in legend_text
        _assert_page_text_within_bounds(page)


def test_ocr_notice_shown_when_py_fs_used_ocr(tmp_path: Path) -> None:
    source_pdf = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    run, _checks = _build_run_with_checks(source_pdf)
    run.documents[0].metadata = {}
    py_doc = run.documents[0].model_copy(
        update={
            "id": "doc_py_ocr",
            "kind": DocumentKind.PY_FS,
            "metadata": {"ocr_used": True, "extraction_method": "ocr:docling"},
        }
    )
    run.documents.append(py_doc)
    out_pdf = tmp_path / "marked_py_ocr.pdf"

    render_marked_pdf(run, source_pdf, out_pdf)

    with pymupdf.open(str(out_pdf)) as doc:
        page = doc[0]
        legend_text = _normalized_page_text(page)
        assert "OCR Verification Notice" in legend_text
        assert "docling" in legend_text
        _assert_page_text_within_bounds(page)


def test_ocr_notice_absent_for_non_ocr_run(tmp_path: Path) -> None:
    source_pdf = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    run, _checks = _build_run_with_checks(source_pdf)
    out_pdf = tmp_path / "marked_no_ocr.pdf"

    render_marked_pdf(run, source_pdf, out_pdf)

    with pymupdf.open(str(out_pdf)) as doc:
        legend_text = _normalized_page_text(doc[0])
        assert "OCR Verification Notice" not in legend_text
