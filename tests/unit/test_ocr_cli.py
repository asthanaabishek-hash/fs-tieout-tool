"""Unit tests for Wave 2 OCR CLI commands and interactive `run` consent flow."""

from __future__ import annotations

import re
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pymupdf
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas
from typer.testing import CliRunner

import tieout.cli as cli_module
from tieout.cli import app
from tieout.ingest.ocr import OCRBackendInfo, PDFInspectionResult


def _write_digital_pdf(path: Path, *, bordered: bool = False) -> Path:
    c = canvas.Canvas(str(path), pagesize=LETTER)
    c.setFont("Helvetica", 10)
    c.drawString(72, 740, "Consolidated Balance Sheet")
    c.drawString(72, 710, "Cash and cash equivalents")
    c.drawString(360, 710, "12,500")
    c.drawString(72, 690, "Total assets")
    c.drawString(360, 690, "45,000")
    if bordered:
        x_positions = [60, 260, 420, 560]
        y_positions = [670, 700, 730, 755]
        for x in x_positions:
            c.line(x, y_positions[0], x, y_positions[-1])
        for y in y_positions:
            c.line(x_positions[0], y, x_positions[-1], y)
    c.save()
    return path


def _write_scanned_pdf(tmp_path: Path, name: str = "scanned.pdf") -> Path:
    source_pdf = _write_digital_pdf(tmp_path / f"_src_{name}")
    source_doc = pymupdf.open(str(source_pdf))
    pix = source_doc[0].get_pixmap(dpi=100)
    scanned_doc = pymupdf.open()
    page = scanned_doc.new_page(width=612, height=792)
    page.insert_image(page.rect, pixmap=pix)
    out = tmp_path / name
    scanned_doc.save(str(out))
    scanned_doc.close()
    source_doc.close()
    return out


def _fake_summary() -> SimpleNamespace:
    return SimpleNamespace(
        run_id="test-run",
        total_checks=0,
        passed=0,
        rounding=0,
        exceptions=0,
        not_performed=0,
        pending_review=0,
        run_json_path=Path("run.json"),
        excel_path=None,
        marked_pdf_path=None,
    )


def test_run_help_shows_ocr_options() -> None:
    runner = CliRunner()
    res = runner.invoke(
        app, ["run", "--help"], env={"NO_COLOR": "1", "TERM": "dumb", "COLUMNS": "200"}
    )
    assert res.exit_code == 0, res.output
    plain = re.sub(r"\x1b\[[0-9;]*m", "", res.output)
    assert "--ocr-backend" in plain
    assert "--ocr-command" in plain


def test_ocr_list_shows_builtin_backends() -> None:
    runner = CliRunner()
    res = runner.invoke(app, ["ocr", "list"])
    assert res.exit_code == 0, res.output
    for name in ("rapidocr", "docling", "tesseract", "command"):
        assert name in res.output


def test_ocr_inspect_scanned_and_bordered_digital(tmp_path: Path) -> None:
    runner = CliRunner()
    scanned = _write_scanned_pdf(tmp_path)
    res_scanned = runner.invoke(app, ["ocr", "inspect", str(scanned)])
    assert res_scanned.exit_code == 0, res_scanned.output
    assert "scanned" in res_scanned.output.lower()

    bordered = _write_digital_pdf(tmp_path / "bordered.pdf", bordered=True)
    res_bordered = runner.invoke(app, ["ocr", "inspect", str(bordered)])
    assert res_bordered.exit_code == 0, res_bordered.output
    assert "bordered_digital" in res_bordered.output


def test_ocr_install_declined_does_not_install(monkeypatch: Any) -> None:
    calls: list[tuple[str, bool]] = []

    def fake_install(name: str, *, consent: bool = False) -> tuple[bool, str]:
        calls.append((name, consent))
        return True, "installed"

    monkeypatch.setattr(cli_module, "install_ocr_backend", fake_install)
    runner = CliRunner()
    res = runner.invoke(app, ["ocr", "install", "rapidocr"], input="n\n")
    assert res.exit_code == 0, res.output
    assert "cancelled" in res.output.lower()
    assert calls == []


def test_ocr_install_yes_calls_installer(monkeypatch: Any) -> None:
    calls: list[tuple[str, bool]] = []

    def fake_install(name: str, *, consent: bool = False) -> tuple[bool, str]:
        calls.append((name, consent))
        return True, f"Installed OCR backend '{name}'."

    monkeypatch.setattr(cli_module, "install_ocr_backend", fake_install)
    runner = CliRunner()
    res = runner.invoke(app, ["ocr", "install", "rapidocr", "--yes"])
    assert res.exit_code == 0, res.output
    assert calls == [("rapidocr", True)]
    assert "Installed" in res.output


def test_ocr_install_unknown_backend_exits_nonzero() -> None:
    runner = CliRunner()
    res = runner.invoke(app, ["ocr", "install", "unknown_pkg", "--yes"])
    assert res.exit_code != 0
    assert res.exit_code == 1
    assert "Traceback" not in res.output


def test_run_rejects_command_backend_without_command(tmp_path: Path) -> None:
    draft = _write_digital_pdf(tmp_path / "draft.pdf")
    runner = CliRunner()
    res = runner.invoke(
        app,
        [
            "run",
            "--draft",
            str(draft),
            "--ocr-backend",
            "command",
            "--out",
            str(tmp_path / "out"),
        ],
    )
    assert res.exit_code == 1
    assert "Invalid settings" in res.output
    assert "Traceback" not in res.output


def test_run_interactive_consent_uses_installed_backend(tmp_path: Path, monkeypatch: Any) -> None:
    draft = _write_digital_pdf(tmp_path / "draft.pdf")
    mock_backend = OCRBackendInfo(
        name="rapidocr",
        display_name="RapidOCR (Local ONNX)",
        description="mock",
        supports_tables=False,
        available=True,
        installable=True,
        pip_packages=("rapidocr-onnxruntime",),
        approx_size_mb=25,
        install_hint="pip install rapidocr-onnxruntime",
    )
    inspection = PDFInspectionResult(
        file_name=draft.name,
        page_count=1,
        is_scanned=True,
        scanned_pages=1,
        has_bordered_tables=False,
        layout_mode="scanned",
        installed_backends=[mock_backend],
        installable_backends=[],
        recommended_backend="rapidocr",
        message="scanned",
    )
    captured: dict[str, Any] = {}

    def fake_inspect(pdf_path: Path, *, command: str = "") -> PDFInspectionResult:
        captured["inspected"] = pdf_path
        return inspection

    def fake_execute_run(**kwargs: Any) -> tuple[Any, SimpleNamespace]:
        captured["settings"] = kwargs["settings"]
        return SimpleNamespace(), _fake_summary()

    monkeypatch.setattr(cli_module, "inspect_pdf", fake_inspect)
    monkeypatch.setattr(cli_module, "execute_run", fake_execute_run)
    fake_sys = SimpleNamespace(stdin=SimpleNamespace(isatty=lambda: True))
    monkeypatch.setattr(cli_module, "sys", fake_sys)

    runner = CliRunner()
    res = runner.invoke(
        app,
        ["run", "--draft", str(draft), "--out", str(tmp_path / "out")],
        input="y\n",
    )
    assert res.exit_code == 0, res.output
    assert captured["inspected"] == draft
    assert captured["settings"].ocr_backend == "rapidocr"
