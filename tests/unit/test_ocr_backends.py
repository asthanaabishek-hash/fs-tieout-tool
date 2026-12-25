"""Unit tests for the opt-in plug-and-play OCR & PDF layout backend architecture.

All tests are fast, offline, and never invoke real pip installs or third-party OCR
libraries.
"""

from __future__ import annotations

import io
import json
import sys
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import openpyxl
import pymupdf
import pytest
from pydantic import ValidationError
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas

import tieout.ingest.ocr as ocr_module
from tieout.ingest import (
    DoclingBackend,
    OCRBackend,
    OCRPageResult,
    OCRTable,
    OCRWord,
    RapidOCRBackend,
    ScannedPDFError,
    TesseractBackend,
    ingest_pdf_fs,
    is_scanned_pdf,
)
from tieout.ingest.ocr import (
    INSTALLABLE_OCR_BACKENDS,
    CommandOCRBackend,
    count_scanned_pages,
    inspect_pdf,
    install_ocr_backend,
    list_ocr_backends,
    register_ocr_backend,
    resolve_ocr_backend,
    unregister_ocr_backend,
)
from tieout.model import (
    ColumnPeriod,
    DocumentKind,
    MappingContext,
    MappingResponse,
    MappingTaskType,
    PresentationUnit,
    RunSettings,
)
from tieout.pipeline import execute_run


@pytest.fixture(autouse=True)
def _isolated_custom_backends() -> Any:
    """Keep the global custom backend registry clean between tests."""
    saved = dict(ocr_module._CUSTOM_BACKENDS)
    ocr_module._CUSTOM_BACKENDS.clear()
    try:
        yield
    finally:
        ocr_module._CUSTOM_BACKENDS.clear()
        ocr_module._CUSTOM_BACKENDS.update(saved)


def _make_scanned_balance_sheet_pdf(tmp_path: Path, name: str = "scanned_bs.pdf") -> Path:
    """Render a balance sheet to an image and wrap it as a real image-only PDF."""
    source_pdf = tmp_path / f"_source_{name}"
    c = canvas.Canvas(str(source_pdf), pagesize=LETTER)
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

    source_doc = pymupdf.open(str(source_pdf))
    pix = source_doc[0].get_pixmap(dpi=150)
    scanned_doc = pymupdf.open()
    page = scanned_doc.new_page(width=612, height=792)
    page.insert_image(page.rect, pixmap=pix)
    output = tmp_path / name
    scanned_doc.save(str(output))
    scanned_doc.close()
    source_doc.close()
    return output


def _balance_sheet_page_result() -> OCRPageResult:
    words: list[OCRWord] = []

    def add_line(y0: float, y1: float, tokens: list[tuple[str, float, float]]) -> None:
        for text, x0, x1 in tokens:
            words.append(OCRWord(text=text, x0=x0, y0=y0, x1=x1, y1=y1))

    add_line(
        40.0,
        52.0,
        [
            ("Consolidated", 72.0, 155.0),
            ("Balance", 160.0, 212.0),
            ("Sheet", 217.0, 255.0),
            ("(in", 262.0, 280.0),
            ("thousands)", 284.0, 345.0),
        ],
    )
    add_line(62.0, 72.0, [("2025", 360.0, 380.0), ("2024", 440.0, 460.0)])
    add_line(
        82.0,
        92.0,
        [
            ("Cash", 72.0, 100.0),
            ("and", 104.0, 119.0),
            ("cash", 122.0, 142.0),
            ("equivalents", 146.0, 205.0),
            ("$12,500", 360.0, 402.0),
            ("$10,200", 440.0, 482.0),
        ],
    )
    add_line(
        102.0,
        112.0,
        [
            ("Total", 72.0, 100.0),
            ("Assets", 104.0, 142.0),
            ("45,000", 360.0, 400.0),
            ("40,000", 440.0, 480.0),
        ],
    )
    return OCRPageResult(page_number=1, width=612.0, height=792.0, words=words)


class _MockWordBackend:
    name = "mock-words"
    display_name = "Mock Word OCR"
    description = "Test word-level OCR backend"
    supports_tables = False
    pip_packages: tuple[str, ...] = ()
    approx_size_mb = 0
    install_hint = "none"

    def __init__(self, pages: list[OCRPageResult] | None = None) -> None:
        self._pages = pages if pages is not None else [_balance_sheet_page_result()]
        self.calls = 0

    def is_available(self) -> bool:
        return True

    def extract_pdf(self, pdf_path: Path) -> list[OCRPageResult]:
        self.calls += 1
        return self._pages


class _MockTableBackend(_MockWordBackend):
    name = "mock-tables"
    display_name = "Mock Table OCR"
    description = "Test table-level OCR backend"
    supports_tables = True

    def __init__(self) -> None:
        heading_words = [
            OCRWord("Consolidated", 72.0, 40.0, 155.0, 52.0),
            OCRWord("Balance", 160.0, 40.0, 212.0, 52.0),
            OCRWord("Sheet", 217.0, 40.0, 255.0, 52.0),
            OCRWord("(in", 262.0, 40.0, 280.0, 52.0),
            OCRWord("thousands)", 284.0, 40.0, 345.0, 52.0),
        ]
        table = OCRTable(
            bbox=(60.0, 60.0, 500.0, 180.0),
            rows=[
                ["Line Item", "2025", "2024"],
                ["Cash and cash equivalents", "$12,500", "$10,200"],
                ["Total Assets", "45,000", "40,000"],
            ],
            cell_bboxes=[
                [
                    (60.0, 60.0, 160.0, 72.0),
                    (360.0, 60.0, 400.0, 72.0),
                    (440.0, 60.0, 480.0, 72.0),
                ],
                [
                    (60.0, 80.0, 210.0, 92.0),
                    (360.0, 80.0, 402.0, 92.0),
                    (440.0, 80.0, 482.0, 92.0),
                ],
                [
                    (60.0, 100.0, 160.0, 112.0),
                    (360.0, 100.0, 400.0, 112.0),
                    (440.0, 100.0, 480.0, 112.0),
                ],
            ],
        )
        page = OCRPageResult(
            page_number=1,
            width=612.0,
            height=792.0,
            words=heading_words,
            tables=[table],
        )
        super().__init__([page])


class _EmptyProvider:
    provider_name = "mock"
    model_name = "mock-v1"
    is_local = True

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        return MappingResponse(mappings=[])


def test_pyproject_contains_no_prepackaged_ocr_dependencies() -> None:
    pyproject_path = Path(__file__).resolve().parents[2] / "pyproject.toml"
    text = pyproject_path.read_text(encoding="utf-8").lower()
    for package in ("rapidocr", "docling", "pytesseract", "easyocr", "paddleocr"):
        assert package not in text, f"Unexpected pre-packaged OCR dependency: {package}"


def test_list_ocr_backends_works_with_no_optional_ocr_libraries() -> None:
    infos = list_ocr_backends()
    names = [info.name for info in infos]
    assert names[:3] == ["docling", "rapidocr", "tesseract"]
    assert names[-1] == "command"

    by_name = {info.name: info for info in infos}
    for info in infos:
        assert isinstance(info.available, bool)
        assert isinstance(info.supports_tables, bool)
        assert isinstance(info.pip_packages, tuple)

    assert by_name["docling"].installable is True
    assert by_name["docling"].supports_tables is True
    assert by_name["rapidocr"].pip_packages == ("rapidocr-onnxruntime",)
    assert by_name["rapidocr"].approx_size_mb == 25
    assert by_name["tesseract"].pip_packages == ("pytesseract", "pillow")
    assert by_name["command"].installable is False
    assert by_name["command"].available is False


def test_custom_plugin_registration_and_resolution() -> None:
    mock = _MockWordBackend()
    assert isinstance(mock, OCRBackend)
    register_ocr_backend(mock)

    by_name = {info.name: info for info in list_ocr_backends()}
    assert "mock-words" in by_name
    assert by_name["mock-words"].available is True
    assert by_name["mock-words"].installable is False

    assert resolve_ocr_backend("MOCK-WORDS") is mock
    assert resolve_ocr_backend(mock) is mock
    assert resolve_ocr_backend(None) is None
    assert resolve_ocr_backend("") is None
    assert resolve_ocr_backend("none") is None
    assert resolve_ocr_backend("auto", for_scanned=False) is None

    with pytest.raises(ValueError, match="Unknown OCR backend"):
        resolve_ocr_backend("does-not-exist")

    unregister_ocr_backend("mock-words")
    assert "mock-words" not in {info.name for info in list_ocr_backends()}
    with pytest.raises(ValueError, match="Unknown OCR backend"):
        resolve_ocr_backend("mock-words")


def test_auto_scanned_resolution_and_unavailable_install_hint(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    mock = _MockWordBackend()
    register_ocr_backend(mock)
    monkeypatch.setattr(ocr_module.DoclingBackend, "is_available", lambda self: False)
    monkeypatch.setattr(ocr_module.RapidOCRBackend, "is_available", lambda self: False)
    monkeypatch.setattr(ocr_module.TesseractBackend, "is_available", lambda self: False)

    assert resolve_ocr_backend("auto", for_scanned=True) is mock
    assert resolve_ocr_backend("auto", for_scanned=False) is None

    with pytest.raises(RuntimeError, match="tieout ocr install rapidocr"):
        resolve_ocr_backend("rapidocr", for_scanned=True)


def test_inspect_scanned_pdf_and_default_error_is_actionable(tmp_path: Path) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path)

    doc = pymupdf.open(str(pdf))
    try:
        assert doc[0].get_text("text").strip() == ""
        assert doc[0].get_images()
    finally:
        doc.close()

    inspection = inspect_pdf(pdf)
    assert inspection.file_name == pdf.name
    assert inspection.page_count == 1
    assert inspection.is_scanned is True
    assert inspection.scanned_pages == 1
    assert inspection.has_bordered_tables is False
    assert inspection.layout_mode == "scanned"
    assert inspection.recommended_backend is not None
    assert ".docx" in inspection.message

    with pytest.raises(ScannedPDFError) as exc_info:
        ingest_pdf_fs(pdf)
    message = str(exc_info.value)
    assert "Scanned PDF not supported yet" in message
    assert ".docx" in message
    assert "--ocr-backend" in message or "tieout ocr install rapidocr" in message


def test_ingest_scanned_pdf_with_word_backend_and_auto(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path)
    mock = _MockWordBackend()
    register_ocr_backend(mock)

    bundle = ingest_pdf_fs(pdf, ocr_backend="mock-words")
    assert mock.calls == 1
    assert bundle.document.metadata["ocr_used"] is True
    assert bundle.document.metadata["ocr_backend"] == "mock-words"
    assert bundle.document.metadata["extraction_method"] == "ocr:mock-words"
    assert bundle.document.metadata["pdf_layout_mode"] == "ocr_backend"
    assert bundle.detected_unit is PresentationUnit.THOUSANDS
    assert len(bundle.statements) == 1
    assert bundle.statements[0].statement_type.value == "balance_sheet"
    assert len(bundle.tables) == 1
    assert len(bundle.figures) == 4

    values = {(fig.label, fig.column): fig.value for fig in bundle.figures}
    assert values[("Cash and cash equivalents", ColumnPeriod.CY)] == Decimal("12500")
    assert values[("Cash and cash equivalents", ColumnPeriod.PY)] == Decimal("10200")
    assert values[("Total Assets", ColumnPeriod.CY)] == Decimal("45000")
    assert values[("Total Assets", ColumnPeriod.PY)] == Decimal("40000")
    for fig in bundle.figures:
        assert isinstance(fig.value, Decimal)
        assert fig.source_location.page == 1
        assert fig.source_location.bbox is not None

    cash_cy = next(
        fig
        for fig in bundle.figures
        if fig.label == "Cash and cash equivalents" and fig.column is ColumnPeriod.CY
    )
    assert cash_cy.source_location.bbox is not None
    assert cash_cy.source_location.bbox.x0 == pytest.approx(360.0)
    assert cash_cy.source_location.bbox.y0 == pytest.approx(82.0)
    assert cash_cy.source_location.bbox.x1 == pytest.approx(402.0)
    assert cash_cy.source_location.bbox.y1 == pytest.approx(92.0)

    monkeypatch.setattr(ocr_module.DoclingBackend, "is_available", lambda self: False)
    monkeypatch.setattr(ocr_module.RapidOCRBackend, "is_available", lambda self: False)
    monkeypatch.setattr(ocr_module.TesseractBackend, "is_available", lambda self: False)
    auto_bundle = ingest_pdf_fs(pdf, ocr_backend="auto")
    assert mock.calls == 2
    assert auto_bundle.document.metadata["ocr_backend"] == "mock-words"
    assert len(auto_bundle.figures) == 4


def test_ingest_scanned_pdf_with_table_backend(tmp_path: Path) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path)
    mock = _MockTableBackend()
    register_ocr_backend(mock)

    bundle = ingest_pdf_fs(pdf, ocr_backend="mock-tables")
    assert bundle.document.metadata["ocr_used"] is True
    assert bundle.document.metadata["ocr_backend"] == "mock-tables"
    assert len(bundle.statements) == 1
    assert bundle.statements[0].statement_type.value == "balance_sheet"
    assert len(bundle.tables) == 1
    assert len(bundle.figures) == 4
    assert {fig.value for fig in bundle.figures} == {
        Decimal("12500"),
        Decimal("10200"),
        Decimal("45000"),
        Decimal("40000"),
    }

    cash_cy = next(
        fig
        for fig in bundle.figures
        if fig.label == "Cash and cash equivalents" and fig.column is ColumnPeriod.CY
    )
    assert cash_cy.source_location.bbox is not None
    assert cash_cy.source_location.bbox.x0 == pytest.approx(360.0)
    assert cash_cy.source_location.bbox.y0 == pytest.approx(80.0)
    assert cash_cy.source_location.bbox.x1 == pytest.approx(402.0)
    assert cash_cy.source_location.bbox.y1 == pytest.approx(92.0)


def test_command_ocr_backend_end_to_end(tmp_path: Path) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path)
    page = _balance_sheet_page_result()
    payload = {
        "pages": [
            {
                "page_number": page.page_number,
                "width": page.width,
                "height": page.height,
                "words": [
                    {
                        "text": word.text,
                        "x0": word.x0,
                        "y0": word.y0,
                        "x1": word.x1,
                        "y1": word.y1,
                        "confidence": word.confidence,
                    }
                    for word in page.words
                ],
                "tables": [],
            }
        ]
    }
    payload_json = json.dumps(payload)
    script = tmp_path / "mock_ocr.py"
    script.write_text(
        f"import sys\nassert len(sys.argv) >= 2, sys.argv\nprint({payload_json!r})\n",
        encoding="utf-8",
    )
    template = f'"{sys.executable}" "{script}" {{input}}'
    backend = CommandOCRBackend(template)
    assert backend.is_available() is True

    extracted = backend.extract_pdf(pdf)
    assert len(extracted) == 1
    assert extracted[0].page_number == 1
    assert len(extracted[0].words) == len(page.words)

    bundle = ingest_pdf_fs(pdf, ocr_backend="command", ocr_command=template)
    assert bundle.document.metadata["ocr_used"] is True
    assert bundle.document.metadata["ocr_backend"] == "command"
    assert bundle.document.metadata["extraction_method"] == "ocr:command"
    assert len(bundle.figures) == 4
    assert {fig.value for fig in bundle.figures} == {
        Decimal("12500"),
        Decimal("10200"),
        Decimal("45000"),
        Decimal("40000"),
    }

    fail_script = tmp_path / "fail_ocr.py"
    fail_script.write_text(
        "import sys\nsys.stderr.write('mock OCR failure detail')\nsys.exit(3)\n",
        encoding="utf-8",
    )
    fail_template = f'"{sys.executable}" "{fail_script}" {{input}}'
    with pytest.raises(RuntimeError, match="mock OCR failure detail"):
        CommandOCRBackend(fail_template).extract_pdf(pdf)


def test_install_ocr_backend_requires_consent_and_allowlist() -> None:
    with pytest.raises(PermissionError, match="consent"):
        install_ocr_backend("rapidocr")
    with pytest.raises(PermissionError, match="consent"):
        install_ocr_backend("rapidocr", consent=False)

    for bad_name in ("evil-package", "rapidocr; echo hacked", "requests", "pip"):
        with pytest.raises(ValueError, match="Unsupported installable OCR backend"):
            install_ocr_backend(bad_name, consent=True)

    assert frozenset({"rapidocr", "docling", "tesseract"}) == INSTALLABLE_OCR_BACKENDS


def test_install_ocr_backend_invokes_allowlisted_pip_without_shell(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    calls: list[tuple[tuple[Any, ...], dict[str, Any]]] = []

    class _SuccessProc:
        returncode = 0
        stdout = ""
        stderr = ""

    def fake_run(cmd: list[str], **kwargs: Any) -> _SuccessProc:
        calls.append((tuple(cmd), kwargs))
        return _SuccessProc()

    monkeypatch.setattr(ocr_module.subprocess, "run", fake_run)
    ok, message = install_ocr_backend("  RAPIDOCR ", consent=True)
    assert ok is True
    assert "rapidocr" in message
    assert len(calls) == 1
    cmd, kwargs = calls[0]
    assert cmd == (sys.executable, "-m", "pip", "install", "rapidocr-onnxruntime")
    assert kwargs["shell"] is False
    assert kwargs["check"] is False
    assert kwargs["capture_output"] is True
    assert kwargs["text"] is True

    class _FailProc:
        returncode = 1
        stdout = ""
        stderr = "simulated pip failure detail"

    def failing_run(cmd: list[str], **kwargs: Any) -> _FailProc:
        calls.append((tuple(cmd), kwargs))
        return _FailProc()

    monkeypatch.setattr(ocr_module.subprocess, "run", failing_run)
    ok_fail, fail_message = install_ocr_backend("docling", consent=True)
    assert ok_fail is False
    assert "simulated pip failure detail" in fail_message
    assert calls[1][0] == (sys.executable, "-m", "pip", "install", "docling")

    monkeypatch.setattr(ocr_module.subprocess, "run", fake_run)
    monkeypatch.setattr(ocr_module.shutil, "which", lambda name: None)
    ok_tess, tess_message = install_ocr_backend("tesseract", consent=True)
    assert ok_tess is True
    assert "tesseract" in tess_message
    assert "binary" in tess_message.lower()
    assert calls[2][0] == (
        sys.executable,
        "-m",
        "pip",
        "install",
        "pytesseract",
        "pillow",
    )


def test_run_settings_ocr_fields_validation_and_backward_compat() -> None:
    defaults = RunSettings()
    assert defaults.ocr_backend == ""
    assert defaults.ocr_command == ""

    legacy = RunSettings.model_validate_json(
        '{"provider": "ollama", "model": "legacy", "unit": "dollars"}'
    )
    assert legacy.ocr_backend == ""
    assert legacy.ocr_command == ""

    assert RunSettings(ocr_backend="  RAPIDOCR ").ocr_backend == "rapidocr"
    assert RunSettings(ocr_backend="none").ocr_backend == "none"
    assert RunSettings(ocr_backend="auto").ocr_backend == "auto"

    command_from_cmd = RunSettings(ocr_command="  my-ocr --flag {input}  ")
    assert command_from_cmd.ocr_backend == "command"
    assert command_from_cmd.ocr_command == "my-ocr --flag {input}"

    explicit = RunSettings(ocr_backend=" Command ", ocr_command=" tool {input} ")
    assert explicit.ocr_backend == "command"
    assert explicit.ocr_command == "tool {input}"

    with pytest.raises(ValidationError):
        RunSettings(ocr_backend="command")
    with pytest.raises(ValidationError):
        RunSettings(ocr_backend="rapidocr", ocr_command="tool {input}")


def test_execute_run_ocr_warning_and_excel_summary_notice(tmp_path: Path) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path)
    mock = _MockWordBackend()
    register_ocr_backend(mock)
    warnings: list[str] = []
    out_dir = tmp_path / "out"

    run, summary = execute_run(
        draft_fs=pdf,
        out_dir=out_dir,
        settings=RunSettings(
            ocr_backend="mock-words",
            reporting_date="2025-12-31",
            unit=PresentationUnit.THOUSANDS,
        ),
        provider=_EmptyProvider(),
        warning_callback=warnings.append,
    )

    ocr_warnings = [w for w in warnings if w.startswith("OCR extraction notice:")]
    assert len(ocr_warnings) == 1
    notice = ocr_warnings[0]
    assert pdf.name in notice
    assert "mock-words" in notice
    assert "verify material figures against the source document" in notice

    draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
    assert draft_doc is not None
    assert draft_doc.metadata["ocr_used"] is True

    assert summary.excel_path is not None
    assert summary.excel_path.exists()
    wb = openpyxl.load_workbook(summary.excel_path, data_only=True)
    summary_ws = wb["Summary"]
    summary_texts = [
        str(cell.value)
        for row in summary_ws.iter_rows()
        for cell in row
        if isinstance(cell.value, str)
    ]
    assert any("OCR verification notice" in text for text in summary_texts)
    assert any(
        "verify material figures against the source document" in text for text in summary_texts
    )
    assert any("mock-words" in text for text in summary_texts)


def _assert_figure_bbox(
    fig: Any,
    expected: tuple[float, float, float, float],
) -> None:
    bbox = fig.source_location.bbox
    assert bbox is not None
    assert bbox.x0 == pytest.approx(expected[0])
    assert bbox.y0 == pytest.approx(expected[1])
    assert bbox.x1 == pytest.approx(expected[2])
    assert bbox.y1 == pytest.approx(expected[3])


def test_rapidocr_backend_extract_pdf_with_stub(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path, "rapidocr_stub.pdf")
    rapid_results: list[Any] = [
        (
            [[200, 100], [900, 100], [900, 145], [200, 145]],
            "Consolidated Balance Sheet (in thousands)",
            0.95,
        ),
        ([[1000, 175], [1050, 175], [1050, 200], [1000, 200]], "2025", 0.97),
        ([[1200, 175], [1250, 175], [1250, 200], [1200, 200]], "2024", 0.96),
        (
            [[200, 225], [600, 225], [600, 260], [200, 260]],
            "Cash and cash equivalents",
            0.93,
        ),
        ([[1000, 225], [1150, 225], [1150, 260], [1000, 260]], "$12,500", 0.99),
        ([[1225, 225], [1375, 225], [1375, 260], [1225, 260]], "$10,200", 0.98),
        ([[200, 275], [400, 275], [400, 310], [200, 310]], "Total Assets", 0.92),
        ([[1000, 275], [1150, 275], [1150, 310], [1000, 310]], "45,000", 0.94),
        ([[1225, 275], [1375, 275], [1375, 310], [1225, 310]], "40,000", 0.91),
        ([[50, 50], [100, 50], [100, 90], [50, 90]], "   ", 0.5),
    ]
    engine_calls: list[bytes] = []

    class _FakeRapidOCR:
        def __call__(self, image_bytes: bytes) -> tuple[list[Any], list[float]]:
            engine_calls.append(image_bytes)
            return rapid_results, [0.12]

    def fake_import(name: str) -> Any:
        if name == "rapidocr_onnxruntime":
            return SimpleNamespace(RapidOCR=_FakeRapidOCR)
        if name == "pymupdf":
            return pymupdf
        raise AssertionError(f"Unexpected optional import: {name}")

    monkeypatch.setattr(ocr_module, "_import_optional", fake_import)

    pages = RapidOCRBackend().extract_pdf(pdf)
    assert len(engine_calls) == 1
    assert engine_calls[0].startswith(b"\x89PNG")
    assert len(pages) == 1
    page = pages[0]
    assert page.page_number == 1
    assert page.width == pytest.approx(612.0)
    assert page.height == pytest.approx(792.0)
    assert page.tables == []
    assert len(page.words) == 17
    assert [word.text for word in page.words] == [
        "Consolidated",
        "Balance",
        "Sheet",
        "(in",
        "thousands)",
        "2025",
        "2024",
        "Cash",
        "and",
        "cash",
        "equivalents",
        "$12,500",
        "$10,200",
        "Total",
        "Assets",
        "45,000",
        "40,000",
    ]

    words_by_text = {word.text: word for word in page.words}

    heading = page.words[:5]
    heading_scale = 72.0 / 200.0
    heading_x0 = 200 * heading_scale
    heading_x1 = 900 * heading_scale
    heading_y0 = 100 * heading_scale
    heading_y1 = 145 * heading_scale
    heading_weights = [13, 8, 6, 4, 11]
    heading_total_weight = sum(heading_weights)
    heading_edges = [heading_x0]
    cumulative_weight = 0
    for weight in heading_weights:
        cumulative_weight += weight
        heading_edges.append(
            heading_x0 + (heading_x1 - heading_x0) * (cumulative_weight / heading_total_weight)
        )
    assert heading_edges[-1] == pytest.approx(heading_x1)
    for idx, word in enumerate(heading):
        assert word.x0 == pytest.approx(heading_edges[idx])
        assert word.x1 == pytest.approx(heading_edges[idx + 1])
        assert word.y0 == pytest.approx(heading_y0)
        assert word.y1 == pytest.approx(heading_y1)
        assert word.confidence == pytest.approx(0.95)

    scale = 72.0 / 200.0
    cash_x0 = 200 * scale
    cash_x1 = 600 * scale
    cash_y0 = 225 * scale
    cash_y1 = 260 * scale
    cash_weights = [5, 4, 5, 12]
    cash_total_weight = sum(cash_weights)
    cash_edges = [cash_x0]
    cumulative_weight = 0
    for weight in cash_weights:
        cumulative_weight += weight
        cash_edges.append(cash_x0 + (cash_x1 - cash_x0) * (cumulative_weight / cash_total_weight))
    assert cash_edges[-1] == pytest.approx(cash_x1)
    for idx, token in enumerate(("Cash", "and", "cash", "equivalents")):
        word = words_by_text[token]
        assert word.x0 == pytest.approx(cash_edges[idx])
        assert word.x1 == pytest.approx(cash_edges[idx + 1])
        assert word.y0 == pytest.approx(cash_y0)
        assert word.y1 == pytest.approx(cash_y1)
        assert word.confidence == pytest.approx(0.93)

    cash_cy_word = words_by_text["$12,500"]
    assert cash_cy_word.x0 == pytest.approx(1000 * scale)
    assert cash_cy_word.y0 == pytest.approx(225 * scale)
    assert cash_cy_word.x1 == pytest.approx(1150 * scale)
    assert cash_cy_word.y1 == pytest.approx(260 * scale)
    assert cash_cy_word.confidence == pytest.approx(0.99)

    cash_py_word = words_by_text["$10,200"]
    assert cash_py_word.x0 == pytest.approx(1225 * scale)
    assert cash_py_word.y0 == pytest.approx(225 * scale)
    assert cash_py_word.x1 == pytest.approx(1375 * scale)
    assert cash_py_word.y1 == pytest.approx(260 * scale)
    assert cash_py_word.confidence == pytest.approx(0.98)

    total_cy_word = words_by_text["45,000"]
    assert total_cy_word.x0 == pytest.approx(1000 * scale)
    assert total_cy_word.y0 == pytest.approx(275 * scale)
    assert total_cy_word.x1 == pytest.approx(1150 * scale)
    assert total_cy_word.y1 == pytest.approx(310 * scale)
    assert total_cy_word.confidence == pytest.approx(0.94)

    bundle = ingest_pdf_fs(pdf, ocr_backend=RapidOCRBackend())
    assert len(engine_calls) == 2
    assert bundle.document.metadata["ocr_used"] is True
    assert bundle.document.metadata["ocr_backend"] == "rapidocr"
    assert bundle.detected_unit is PresentationUnit.THOUSANDS
    assert len(bundle.statements) == 1
    assert bundle.statements[0].statement_type.value == "balance_sheet"
    assert len(bundle.figures) == 4
    values = {(fig.label, fig.column): fig.value for fig in bundle.figures}
    assert values[("Cash and cash equivalents", ColumnPeriod.CY)] == Decimal("12500")
    assert values[("Cash and cash equivalents", ColumnPeriod.PY)] == Decimal("10200")
    assert values[("Total Assets", ColumnPeriod.CY)] == Decimal("45000")
    assert values[("Total Assets", ColumnPeriod.PY)] == Decimal("40000")
    for fig in bundle.figures:
        assert isinstance(fig.value, Decimal)
        assert fig.source_location.page == 1

    cash_cy = next(
        fig
        for fig in bundle.figures
        if fig.label == "Cash and cash equivalents" and fig.column is ColumnPeriod.CY
    )
    _assert_figure_bbox(cash_cy, (360.0, 81.0, 414.0, 93.6))
    cash_py = next(
        fig
        for fig in bundle.figures
        if fig.label == "Cash and cash equivalents" and fig.column is ColumnPeriod.PY
    )
    _assert_figure_bbox(cash_py, (441.0, 81.0, 495.0, 93.6))
    total_cy = next(
        fig
        for fig in bundle.figures
        if fig.label == "Total Assets" and fig.column is ColumnPeriod.CY
    )
    _assert_figure_bbox(total_cy, (360.0, 99.0, 414.0, 111.6))
    total_py = next(
        fig
        for fig in bundle.figures
        if fig.label == "Total Assets" and fig.column is ColumnPeriod.PY
    )
    _assert_figure_bbox(total_py, (441.0, 99.0, 495.0, 111.6))


def test_docling_backend_extract_pdf_with_stub(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path, "docling_stub.pdf")

    def make_bbox(
        left: float,
        top: float,
        right: float,
        bottom: float,
        origin: str = "BOTTOMLEFT",
    ) -> Any:
        return SimpleNamespace(
            l=left,
            t=top,
            r=right,
            b=bottom,
            coord_origin=origin,
        )

    def make_cell(text: str, cell_bbox: Any = None) -> Any:
        return SimpleNamespace(text=text, bbox=cell_bbox)

    class _FakeValues:
        def __init__(self, rows: list[list[Any]]) -> None:
            self._rows = rows

        def tolist(self) -> list[list[Any]]:
            return self._rows

    class _FakeDataFrame:
        def __init__(self, columns: list[str], rows: list[list[Any]]) -> None:
            self.columns = columns
            self.values = _FakeValues(rows)

    class _FakeTable:
        def __init__(
            self,
            table_bbox: Any,
            *,
            grid: list[list[Any]] | None = None,
            dataframe: Any = None,
        ) -> None:
            self.prov = [SimpleNamespace(page_no=1, bbox=table_bbox)]
            if grid is None:
                self.data = SimpleNamespace()
            else:
                self.data = SimpleNamespace(grid=grid)
            self._dataframe = dataframe
            self.exported_docs: list[Any] = []

        def export_to_dataframe(self, doc: Any = None) -> Any:
            self.exported_docs.append(doc)
            return self._dataframe

    table1_grid = [
        [
            make_cell("Line Item", make_bbox(60, 700, 220, 685)),
            make_cell("2025", make_bbox(360, 700, 420, 685)),
            make_cell("2024", make_bbox(440, 700, 500, 685)),
        ],
        [
            make_cell("Cash and cash equivalents", make_bbox(60, 680, 220, 660)),
            make_cell("$12,500", make_bbox(360, 680, 420, 660)),
            make_cell("$10,200", make_bbox(440, 680, 500, 660)),
        ],
        [
            make_cell("Total Assets", make_bbox(60, 655, 220, 640)),
            make_cell("45,000", make_bbox(360, 655, 420, 640)),
            make_cell("40,000", make_bbox(440, 655, 500, 640)),
        ],
    ]
    table1 = _FakeTable(make_bbox(60, 700, 520, 620), grid=table1_grid)
    dataframe = _FakeDataFrame(
        ["Label", "Amount"],
        [["Revenue", "100"], ["Cost", None]],
    )
    table2 = _FakeTable(
        make_bbox(60, 192, 400, 242, "TOPLEFT"),
        dataframe=dataframe,
    )

    fake_doc = SimpleNamespace(
        texts=[
            SimpleNamespace(
                text="Consolidated Balance Sheet (in thousands)",
                prov=[SimpleNamespace(page_no=1, bbox=make_bbox(72, 750, 340, 730))],
            ),
            SimpleNamespace(
                text="TopLeftNote",
                prov=[SimpleNamespace(page_no=1, bbox=make_bbox(72, 20, 200, 35, "TOPLEFT"))],
            ),
            SimpleNamespace(
                text="   ",
                prov=[SimpleNamespace(page_no=1, bbox=make_bbox(72, 750, 340, 730))],
            ),
            SimpleNamespace(text="NoProv", prov=[]),
        ],
        tables=[table1, table2],
    )

    converter_paths: list[str] = []

    class _FakeDocumentConverter:
        def convert(self, path: str) -> Any:
            converter_paths.append(path)
            return SimpleNamespace(document=fake_doc)

    docling_mod = SimpleNamespace(DocumentConverter=_FakeDocumentConverter)

    def fake_import(name: str) -> Any:
        if name == "docling.document_converter":
            return docling_mod
        if name == "pymupdf":
            return pymupdf
        raise AssertionError(f"Unexpected optional import: {name}")

    monkeypatch.setattr(ocr_module, "_import_optional", fake_import)

    pages = DoclingBackend().extract_pdf(pdf)
    assert converter_paths == [str(pdf)]
    assert len(pages) == 1
    page = pages[0]
    assert page.page_number == 1
    assert page.width == pytest.approx(612.0)
    assert page.height == pytest.approx(792.0)
    assert [word.text for word in page.words] == [
        "Consolidated",
        "Balance",
        "Sheet",
        "(in",
        "thousands)",
        "TopLeftNote",
    ]
    assert len(page.words) == 6

    heading = page.words[:5]
    heading_x0 = 72.0
    heading_x1 = 340.0
    heading_y0 = 42.0
    heading_y1 = 62.0
    heading_weights = [13, 8, 6, 4, 11]
    heading_total_weight = sum(heading_weights)
    heading_edges = [heading_x0]
    cumulative_weight = 0
    for weight in heading_weights:
        cumulative_weight += weight
        heading_edges.append(
            heading_x0 + (heading_x1 - heading_x0) * (cumulative_weight / heading_total_weight)
        )
    assert heading_edges[-1] == pytest.approx(heading_x1)
    for idx, word in enumerate(heading):
        assert word.x0 == pytest.approx(heading_edges[idx])
        assert word.x1 == pytest.approx(heading_edges[idx + 1])
        assert word.y0 == pytest.approx(heading_y0)
        assert word.y1 == pytest.approx(heading_y1)
        assert word.confidence is None

    top_left = page.words[5]
    assert top_left.x0 == pytest.approx(72.0)
    assert top_left.y0 == pytest.approx(20.0)
    assert top_left.x1 == pytest.approx(200.0)
    assert top_left.y1 == pytest.approx(35.0)
    assert top_left.confidence is None

    assert len(page.tables) == 2
    table1_result, table2_result = page.tables
    assert table1_result.bbox == (60.0, 92.0, 520.0, 172.0)
    assert table1_result.rows == [
        ["Line Item", "2025", "2024"],
        ["Cash and cash equivalents", "$12,500", "$10,200"],
        ["Total Assets", "45,000", "40,000"],
    ]
    assert table1_result.cell_bboxes == [
        [
            (60.0, 92.0, 220.0, 107.0),
            (360.0, 92.0, 420.0, 107.0),
            (440.0, 92.0, 500.0, 107.0),
        ],
        [
            (60.0, 112.0, 220.0, 132.0),
            (360.0, 112.0, 420.0, 132.0),
            (440.0, 112.0, 500.0, 132.0),
        ],
        [
            (60.0, 137.0, 220.0, 152.0),
            (360.0, 137.0, 420.0, 152.0),
            (440.0, 137.0, 500.0, 152.0),
        ],
    ]
    assert table2_result.bbox == (60.0, 192.0, 400.0, 242.0)
    assert table2_result.rows == [
        ["Label", "Amount"],
        ["Revenue", "100"],
        ["Cost", ""],
    ]
    assert table2_result.cell_bboxes is None
    assert table2.exported_docs == [fake_doc]

    bundle = ingest_pdf_fs(pdf, ocr_backend=DoclingBackend())
    assert bundle.document.metadata["ocr_used"] is True
    assert bundle.document.metadata["ocr_backend"] == "docling"
    assert bundle.detected_unit is PresentationUnit.THOUSANDS
    assert len(bundle.statements) == 1
    assert bundle.statements[0].statement_type.value == "balance_sheet"
    assert len(bundle.tables) == 2
    assert len(bundle.figures) == 5
    values = {(fig.label, fig.column): fig.value for fig in bundle.figures}
    assert values[("Cash and cash equivalents", ColumnPeriod.CY)] == Decimal("12500")
    assert values[("Cash and cash equivalents", ColumnPeriod.PY)] == Decimal("10200")
    assert values[("Total Assets", ColumnPeriod.CY)] == Decimal("45000")
    assert values[("Total Assets", ColumnPeriod.PY)] == Decimal("40000")

    cash_cy = next(
        fig
        for fig in bundle.figures
        if fig.label == "Cash and cash equivalents" and fig.column is ColumnPeriod.CY
    )
    _assert_figure_bbox(cash_cy, (360.0, 112.0, 420.0, 132.0))
    cash_py = next(
        fig
        for fig in bundle.figures
        if fig.label == "Cash and cash equivalents" and fig.column is ColumnPeriod.PY
    )
    _assert_figure_bbox(cash_py, (440.0, 112.0, 500.0, 132.0))
    total_cy = next(
        fig
        for fig in bundle.figures
        if fig.label == "Total Assets" and fig.column is ColumnPeriod.CY
    )
    _assert_figure_bbox(total_cy, (360.0, 137.0, 420.0, 152.0))
    total_py = next(
        fig
        for fig in bundle.figures
        if fig.label == "Total Assets" and fig.column is ColumnPeriod.PY
    )
    _assert_figure_bbox(total_py, (440.0, 137.0, 500.0, 152.0))

    revenue = next(fig for fig in bundle.figures if fig.label == "Revenue")
    assert revenue.value == Decimal("100")
    _assert_figure_bbox(revenue, (60.0, 192.0, 400.0, 242.0))


def test_tesseract_backend_extract_pdf_with_stub(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pdf = _make_scanned_balance_sheet_pdf(tmp_path, "tesseract_stub.pdf")

    tess_data: dict[str, list[Any]] = {
        "text": ["Cash", "", "and", "   ", "Noise", "12,500"],
        "conf": ["95", "-1", "80", "90", "-1", "92.5"],
        "left": [200, 0, 250, 0, 300, 400],
        "top": [100, 0, 100, 0, 200, 100],
        "width": [80, 0, 60, 0, 100, 120],
        "height": [20, 0, 20, 0, 20, 20],
    }
    calls: list[dict[str, Any]] = []

    def fake_image_to_data(image: Any, *, output_type: Any = None) -> dict[str, list[Any]]:
        calls.append({"image": image, "output_type": output_type})
        return tess_data

    class _FakePILImageModule:
        @staticmethod
        def open(stream: Any) -> Any:
            return SimpleNamespace(stream=stream)

    pytesseract_stub = SimpleNamespace(
        Output=SimpleNamespace(DICT="dict"),
        image_to_data=fake_image_to_data,
    )

    def fake_import(name: str) -> Any:
        if name == "pytesseract":
            return pytesseract_stub
        if name == "PIL.Image":
            return _FakePILImageModule
        if name == "io":
            return io
        if name == "pymupdf":
            return pymupdf
        raise AssertionError(f"Unexpected optional import: {name}")

    monkeypatch.setattr(ocr_module, "_import_optional", fake_import)

    pages = TesseractBackend().extract_pdf(pdf)
    assert len(calls) == 1
    assert calls[0]["output_type"] == "dict"
    assert calls[0]["image"].stream.getvalue().startswith(b"\x89PNG")
    assert len(pages) == 1
    page = pages[0]
    assert page.page_number == 1
    assert page.width == pytest.approx(612.0)
    assert page.height == pytest.approx(792.0)
    assert page.tables == []
    assert [word.text for word in page.words] == ["Cash", "and", "Noise", "12,500"]

    cash, and_word, noise, amount = page.words
    scale = 72.0 / 200.0
    assert cash.confidence == pytest.approx(0.95)
    assert cash.x0 == pytest.approx(200 * scale)
    assert cash.y0 == pytest.approx(100 * scale)
    assert cash.x1 == pytest.approx((200 + 80) * scale)
    assert cash.y1 == pytest.approx((100 + 20) * scale)

    assert and_word.confidence == pytest.approx(0.80)
    assert and_word.x0 == pytest.approx(250 * scale)
    assert and_word.y0 == pytest.approx(100 * scale)
    assert and_word.x1 == pytest.approx((250 + 60) * scale)
    assert and_word.y1 == pytest.approx((100 + 20) * scale)

    assert noise.confidence is None
    assert noise.x0 == pytest.approx(300 * scale)
    assert noise.y0 == pytest.approx(200 * scale)
    assert noise.x1 == pytest.approx((300 + 100) * scale)
    assert noise.y1 == pytest.approx((200 + 20) * scale)

    assert amount.confidence == pytest.approx(0.925)
    assert amount.x0 == pytest.approx(400 * scale)
    assert amount.y0 == pytest.approx(100 * scale)
    assert amount.x1 == pytest.approx((400 + 120) * scale)
    assert amount.y1 == pytest.approx((100 + 20) * scale)


def test_is_scanned_pdf_and_inspect_pdf_share_scanned_page_counter(tmp_path: Path) -> None:
    scanned = _make_scanned_balance_sheet_pdf(tmp_path, "scanned_counter.pdf")

    digital = tmp_path / "digital_counter.pdf"
    c = canvas.Canvas(str(digital), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Consolidated Balance Sheet (in thousands)")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Cash and cash equivalents 12,500")
    c.save()

    minimal = tmp_path / "minimal_counter.pdf"
    c = canvas.Canvas(str(minimal), pagesize=LETTER)
    c.setFont("Helvetica", 10)
    c.drawString(50, 740, "Hi")
    c.save()

    zero_page = tmp_path / "zero_page_counter.pdf"
    zero_page.write_bytes(
        b"%PDF-1.4\n"
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n"
        b"2 0 obj\n<< /Type /Pages /Kids [] /Count 0 >>\nendobj\n"
        b"trailer\n<< /Root 1 0 R >>\n%%EOF\n"
    )

    cases = [
        (scanned, 1, 1, True),
        (digital, 1, 0, False),
        (minimal, 1, 0, True),
        (zero_page, 0, 0, False),
    ]
    for path, expected_pages, expected_scanned, expected_is_scanned in cases:
        page_count, scanned_pages, is_scanned = count_scanned_pages(path)
        assert page_count == expected_pages
        assert scanned_pages == expected_scanned
        assert is_scanned is expected_is_scanned

        inspection = inspect_pdf(path)
        assert inspection.page_count == page_count
        assert inspection.scanned_pages == scanned_pages
        assert inspection.is_scanned == is_scanned
        assert is_scanned_pdf(path) == inspection.is_scanned


class _DigitalMirrorBackend(_MockWordBackend):
    """Return pdfplumber's own word extraction as OCR output to compare both paths."""

    name = "digital-mirror"
    display_name = "Digital Mirror"
    description = "Mirrors pdfplumber word extraction as OCR output"
    supports_tables = False

    def __init__(self, source_pdf: Path) -> None:
        import pdfplumber

        pages: list[OCRPageResult] = []
        with pdfplumber.open(str(source_pdf)) as pdf:
            for idx, page in enumerate(pdf.pages, start=1):
                words = [
                    OCRWord(
                        text=str(word["text"]),
                        x0=float(word["x0"]),
                        y0=float(word["top"]),
                        x1=float(word["x1"]),
                        y1=float(word["bottom"]),
                    )
                    for word in page.extract_words(keep_blank_chars=False, use_text_flow=False)
                ]
                pages.append(
                    OCRPageResult(
                        page_number=idx,
                        width=float(page.width),
                        height=float(page.height),
                        words=words,
                    )
                )
        super().__init__(pages)


def test_digital_and_ocr_backend_ingestion_share_page_loop(tmp_path: Path) -> None:
    pdf_path = tmp_path / "digital_balance_sheet.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Consolidated Balance Sheets (in thousands)")
    c.setFont("Helvetica-Bold", 10)
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Cash and cash equivalents")
    c.drawRightString(380, 700, "$12,500")
    c.drawRightString(470, 700, "$10,200")
    c.drawString(50, 680, "Total Assets")
    c.drawRightString(380, 680, "45,000")
    c.drawRightString(470, 680, "40,000")
    c.save()

    register_ocr_backend(_DigitalMirrorBackend(pdf_path))

    digital_bundle = ingest_pdf_fs(pdf_path)
    ocr_bundle = ingest_pdf_fs(pdf_path, ocr_backend="digital-mirror")

    assert len(digital_bundle.figures) == 4
    assert digital_bundle.statements == ocr_bundle.statements
    assert digital_bundle.tables == ocr_bundle.tables
    assert digital_bundle.figures == ocr_bundle.figures
    assert digital_bundle.detected_unit is PresentationUnit.THOUSANDS
    assert ocr_bundle.detected_unit is PresentationUnit.THOUSANDS
    assert digital_bundle.document.metadata["ocr_used"] is False
    assert digital_bundle.document.metadata["extraction_method"] == "builtin"
    assert ocr_bundle.document.metadata["ocr_used"] is True
    assert ocr_bundle.document.metadata["ocr_backend"] == "digital-mirror"
    assert ocr_bundle.document.metadata["extraction_method"] == "ocr:digital-mirror"
    assert ocr_bundle.document.metadata["pdf_layout_mode"] == "ocr_backend"
