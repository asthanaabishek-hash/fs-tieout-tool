"""Unit tests for Wave 2 OCR / PDF inspection endpoints and offline Web UI wiring."""

from __future__ import annotations

import importlib
import json
import subprocess
from pathlib import Path
from typing import Any

import pymupdf
import pytest
from fastapi.testclient import TestClient
from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

from tieout.ingest.ocr import (
    OCRPageResult,
    OCRWord,
    register_ocr_backend,
    unregister_ocr_backend,
)
from tieout.model import (
    MappingContext,
    MappingProposal,
    MappingRelation,
    MappingResponse,
    MappingTaskType,
)
from tieout.pipeline import RUN_STATE_FILENAME
from tieout.web.app import create_app

web_app_module = importlib.import_module("tieout.web.app")

_SYNTH = (
    Path(__file__).resolve().parents[2] / "testdata" / "synthetic" / "apex_distribution" / "clean"
)


class _StubProvider:
    provider_name = "stub"
    model_name = "stub-v1"
    is_local = True

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        return MappingResponse(mappings=[])


class _LowConfidenceProvider(_StubProvider):
    """Provider yielding one pending mapping so review endpoints are exercisable."""

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        if task is MappingTaskType.FS_TO_TB and context.source_items and context.target_items:
            return MappingResponse(
                mappings=[
                    MappingProposal(
                        from_ids=[context.source_items[0].id],
                        to_ids=[context.target_items[0].id],
                        relation=MappingRelation.FS_TO_TB,
                        confidence=0.5,
                        rationale="uncertain test mapping",
                    )
                ]
            )
        return MappingResponse(mappings=[])


class _MockWordBackend:
    name = "web-mock-ocr"
    display_name = "Web Mock OCR"
    description = "Test word-level OCR backend for web UI tests"
    supports_tables = False
    pip_packages: tuple[str, ...] = ()
    approx_size_mb = 0
    install_hint = "none"

    def __init__(self) -> None:
        self.calls = 0

    def is_available(self) -> bool:
        return True

    def extract_pdf(self, pdf_path: Path) -> list[OCRPageResult]:
        self.calls += 1
        return [_balance_sheet_page_result()]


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


def _make_scanned_pdf(tmp_path: Path, name: str = "scanned_bs.pdf") -> Path:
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


def _make_bordered_pdf(tmp_path: Path, name: str = "bordered.pdf") -> Path:
    output = tmp_path / name
    doc = SimpleDocTemplate(str(output), pagesize=LETTER)
    styles = getSampleStyleSheet()
    story: list[Any] = [
        Paragraph("Consolidated Balance Sheet (in thousands)", styles["Heading2"]),
        Paragraph("As of December 31, 2025 and 2024 (unaudited)", styles["Normal"]),
        Table(
            [
                ["Line Item", "2025", "2024"],
                ["Cash and cash equivalents", "$12,500", "$10,200"],
                ["Total Assets", "45,000", "40,000"],
            ],
            colWidths=[260, 110, 110],
            style=TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 1, colors.black),
                    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ]
            ),
        ),
    ]
    doc.build(story)
    return output


def _make_tiny_pdf(tmp_path: Path, name: str = "tiny.pdf") -> Path:
    output = tmp_path / name
    c = canvas.Canvas(str(output), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(72, 740, "Consolidated Balance Sheet")
    c.setFont("Helvetica", 10)
    c.drawString(360, 715, "2025")
    c.drawString(72, 695, "Cash")
    c.drawString(360, 695, "100")
    c.save()
    return output


def _make_client(tmp_path: Path) -> TestClient:
    app = create_app(
        workspace_dir=tmp_path / "workspace",
        provider_override=_StubProvider(),
    )
    return TestClient(app, base_url="http://localhost")


def _create_run(client: TestClient) -> dict[str, Any]:
    with (
        (_SYNTH / "draft_fs.pdf").open("rb") as draft,
        (_SYNTH / "py_fs.pdf").open("rb") as py,
        (_SYNTH / "trial_balance.xlsx").open("rb") as tb,
        (_SYNTH / "ajes.xlsx").open("rb") as aje,
    ):
        resp = client.post(
            "/api/runs",
            files={
                "draft_fs": ("draft_fs.pdf", draft, "application/pdf"),
                "py_fs": ("py_fs.pdf", py, "application/pdf"),
                "tb": ("trial_balance.xlsx", tb, "application/octet-stream"),
                "aje": ("ajes.xlsx", aje, "application/octet-stream"),
            },
            data={
                "reporting_date": "2025-12-31",
                "py_date": "2024-12-31",
                "unit": "dollars",
                "tolerance": "1",
                "provider": "ollama",
            },
        )
    assert resp.status_code == 200, resp.text
    return resp.json()  # type: ignore[no-any-return]


def _send_state_changing(
    client: TestClient,
    draft: Path,
    endpoint: str,
    headers: dict[str, str],
    *,
    run_id: str = "run_fake",
    mapping_id: str = "map_fake",
) -> Any:
    if endpoint == "runs":
        with draft.open("rb") as fh:
            return client.post(
                "/api/runs",
                files={"draft_fs": ("draft.pdf", fh, "application/pdf")},
                data={"provider": "ollama"},
                headers=headers,
            )
    if endpoint == "install":
        return client.post(
            "/api/ocr/install",
            json={"backend": "rapidocr", "consent": True},
            headers=headers,
        )
    if endpoint == "inspect":
        with draft.open("rb") as fh:
            return client.post(
                "/api/pdf/inspect",
                files={"file": ("draft.pdf", fh, "application/pdf")},
                headers=headers,
            )
    if endpoint == "review":
        return client.post(
            f"/api/runs/{run_id}/review/{mapping_id}",
            json={"action": "accept"},
            headers=headers,
        )
    if endpoint == "rerun":
        return client.post(f"/api/runs/{run_id}/rerun", headers=headers)
    raise AssertionError(f"Unknown endpoint: {endpoint}")


def _post_file(client: TestClient, path: Path, name: str | None = None) -> Any:
    filename = name or path.name
    with path.open("rb") as fh:
        return client.post(
            "/api/pdf/inspect",
            files={"file": (filename, fh, "application/octet-stream")},
        )


def test_list_ocr_backends_endpoint(tmp_path: Path) -> None:
    client = _make_client(tmp_path)
    resp = client.get("/api/ocr/backends")
    assert resp.status_code == 200, resp.text
    backends = resp.json()["backends"]
    names = {b["name"] for b in backends}
    assert {"rapidocr", "docling", "tesseract"}.issubset(names)
    assert "command" not in names
    expected_keys = {
        "name",
        "display_name",
        "description",
        "supports_tables",
        "available",
        "installable",
        "pip_packages",
        "approx_size_mb",
        "install_hint",
    }
    for backend in backends:
        assert expected_keys.issubset(backend.keys())
        assert isinstance(backend["pip_packages"], list)


def test_pdf_inspect_scanned_bordered_and_docx(tmp_path: Path) -> None:
    client = _make_client(tmp_path)

    scanned = _make_scanned_pdf(tmp_path)
    resp = _post_file(client, scanned)
    assert resp.status_code == 200, resp.text
    scanned_data = resp.json()
    assert scanned_data["is_pdf"] is True
    assert scanned_data["layout_mode"] == "scanned"
    assert scanned_data["is_scanned"] is True
    assert scanned_data["file_name"] == "scanned_bs.pdf"

    bordered = _make_bordered_pdf(tmp_path)
    resp = _post_file(client, bordered)
    assert resp.status_code == 200, resp.text
    bordered_data = resp.json()
    assert bordered_data["is_pdf"] is True
    assert bordered_data["layout_mode"] == "bordered_digital"

    docx_path = _SYNTH / "draft_fs.docx"
    resp = _post_file(client, docx_path)
    assert resp.status_code == 200, resp.text
    docx_data = resp.json()
    assert docx_data["is_pdf"] is False
    assert docx_data["layout_mode"] == "native_document"
    assert docx_data["recommended_backend"] is None
    assert "without OCR" in docx_data["message"]


def test_ocr_install_requires_consent_and_allowlist(tmp_path: Path) -> None:
    client = _make_client(tmp_path)

    no_consent = client.post("/api/ocr/install", json={"backend": "rapidocr", "consent": False})
    assert no_consent.status_code == 400
    assert "consent" in no_consent.json()["detail"].lower()

    bad_backend = client.post("/api/ocr/install", json={"backend": "evil-package", "consent": True})
    assert bad_backend.status_code == 422


def test_ocr_install_with_consent_returns_ok_and_refreshed_backends(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[tuple[str, bool]] = []

    def fake_install(name: str, *, consent: bool = False, timeout: int = 600) -> tuple[bool, str]:
        calls.append((name, consent))
        return True, f"Installed OCR backend '{name.strip().lower()}'."

    monkeypatch.setattr(web_app_module, "install_ocr_backend", fake_install)
    client = _make_client(tmp_path)
    resp = client.post("/api/ocr/install", json={"backend": "  RAPIDOCR ", "consent": True})
    assert resp.status_code == 200, resp.text
    data = resp.json()
    assert data["ok"] is True
    assert data["backend"] == "rapidocr"
    assert calls == [("  RAPIDOCR ", True)]
    assert {"rapidocr", "docling", "tesseract"}.issubset({b["name"] for b in data["backends"]})
    assert "command" not in {b["name"] for b in data["backends"]}


@pytest.mark.parametrize(
    ("ocr_backend", "ocr_command"),
    [
        ("command", "python -c print(1)"),
        ("command", ""),
        ("", "python -c print(1)"),
        ("  COMMAND ", "  echo hi  "),
    ],
)
def test_post_run_rejects_command_backend_and_ocr_command(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    ocr_backend: str,
    ocr_command: str,
) -> None:
    calls: list[Any] = []

    def fail_run(*args: Any, **kwargs: Any) -> Any:
        calls.append((args, kwargs))
        raise AssertionError("subprocess.run must never be reached from the web UI")

    monkeypatch.setattr(subprocess, "run", fail_run)
    client = _make_client(tmp_path)
    draft = _make_tiny_pdf(tmp_path, "blocked.pdf")
    with draft.open("rb") as fh:
        resp = client.post(
            "/api/runs",
            files={"draft_fs": ("draft.pdf", fh, "application/pdf")},
            data={
                "provider": "ollama",
                "ocr_backend": ocr_backend,
                "ocr_command": ocr_command,
            },
        )
    assert resp.status_code == 422, resp.text
    assert "disabled in the web UI" in resp.json()["detail"]
    assert calls == []
    workspace = tmp_path / "workspace"
    assert not workspace.exists() or not any(workspace.iterdir())


def test_post_run_rejects_command_backend_without_command(tmp_path: Path) -> None:
    client = _make_client(tmp_path)
    draft = _make_tiny_pdf(tmp_path)
    with draft.open("rb") as fh:
        resp = client.post(
            "/api/runs",
            files={"draft_fs": ("draft.pdf", fh, "application/pdf")},
            data={
                "provider": "ollama",
                "ocr_backend": "command",
                "ocr_command": "",
            },
        )
    assert resp.status_code == 422
    assert "disabled in the web UI" in resp.json()["detail"]


@pytest.mark.parametrize(
    ("ocr_backend", "ocr_command"),
    [
        ("command", "python -c print(1)"),
        ("command", "  echo hi  "),
    ],
)
def test_rerun_rejects_saved_command_settings(
    tmp_path: Path,
    ocr_backend: str,
    ocr_command: str,
) -> None:
    client = _make_client(tmp_path)
    run_data = _create_run(client)
    run_id = run_data["run_id"]
    run_path = tmp_path / "workspace" / run_id / RUN_STATE_FILENAME
    raw = json.loads(run_path.read_text(encoding="utf-8"))
    raw["settings"]["ocr_backend"] = ocr_backend
    raw["settings"]["ocr_command"] = ocr_command
    run_path.write_text(json.dumps(raw), encoding="utf-8")

    resp = client.post(f"/api/runs/{run_id}/rerun")
    assert resp.status_code == 422, resp.text
    assert "Refusing to rerun" in resp.json()["detail"]


def test_end_to_end_scanned_pdf_run_with_custom_backend(tmp_path: Path) -> None:
    scanned = _make_scanned_pdf(tmp_path)
    mock = _MockWordBackend()
    register_ocr_backend(mock)
    try:
        client = _make_client(tmp_path)
        with scanned.open("rb") as fh:
            resp = client.post(
                "/api/runs",
                files={"draft_fs": ("scanned_bs.pdf", fh, "application/pdf")},
                data={
                    "provider": "ollama",
                    "unit": "thousands",
                    "reporting_date": "2025-12-31",
                    "ocr_backend": "web-mock-ocr",
                    "ocr_command": "",
                },
            )
        assert resp.status_code == 200, resp.text
        data = resp.json()
        assert mock.calls == 1
        assert data["ocr_used"] is True
        assert data["extraction_method"] == "ocr:web-mock-ocr"
        assert data["warnings"]
        assert any("OCR" in warning for warning in data["warnings"])

        excel = client.get(data["download_urls"]["excel"])
        assert excel.status_code == 200, excel.text
        assert excel.content[:2] == b"PK"

        pdf = client.get(data["download_urls"]["pdf"])
        assert pdf.status_code == 200, pdf.text
        assert pdf.content[:4] == b"%PDF"
    finally:
        unregister_ocr_backend("web-mock-ocr")


def test_docx_draft_with_scanned_py_fs_reports_ocr_used_on_reload_and_rerun(
    tmp_path: Path,
) -> None:
    scanned = _make_scanned_pdf(tmp_path, "scanned_py_fs.pdf")
    mock = _MockWordBackend()
    register_ocr_backend(mock)
    try:
        client = _make_client(tmp_path)
        with (
            (_SYNTH / "draft_fs.docx").open("rb") as draft,
            scanned.open("rb") as py,
            (_SYNTH / "trial_balance.xlsx").open("rb") as tb,
            (_SYNTH / "ajes.xlsx").open("rb") as aje,
        ):
            resp = client.post(
                "/api/runs",
                files={
                    "draft_fs": (
                        "draft_fs.docx",
                        draft,
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    ),
                    "py_fs": ("scanned_py_fs.pdf", py, "application/pdf"),
                    "tb": ("trial_balance.xlsx", tb, "application/octet-stream"),
                    "aje": ("ajes.xlsx", aje, "application/octet-stream"),
                },
                data={
                    "provider": "ollama",
                    "unit": "thousands",
                    "reporting_date": "2025-12-31",
                    "py_date": "2024-12-31",
                    "ocr_backend": "web-mock-ocr",
                    "ocr_command": "",
                },
            )
        assert resp.status_code == 200, resp.text
        data = resp.json()
        assert mock.calls >= 1
        assert data["ocr_used"] is True
        assert data["extraction_method"] == "ocr:web-mock-ocr"
        assert any("OCR" in warning for warning in data["warnings"])
        run_id = data["run_id"]

        reloaded = client.get(f"/api/runs/{run_id}")
        assert reloaded.status_code == 200, reloaded.text
        reloaded_data = reloaded.json()
        assert reloaded_data["ocr_used"] is True
        assert reloaded_data["extraction_method"] == "ocr:web-mock-ocr"

        rerun_resp = client.post(f"/api/runs/{run_id}/rerun")
        assert rerun_resp.status_code == 200, rerun_resp.text
        rerun_data = rerun_resp.json()
        assert rerun_data["ocr_used"] is True
        assert rerun_data["extraction_method"] == "ocr:web-mock-ocr"
    finally:
        unregister_ocr_backend("web-mock-ocr")


def test_index_html_has_ocr_controls_and_no_external_urls(tmp_path: Path) -> None:
    client = _make_client(tmp_path)
    resp = client.get("/")
    assert resp.status_code == 200
    html = resp.text
    for token in (
        'id="ocr_backend"',
        'id="pdf-inspect-banner"',
        'id="run-warnings"',
    ):
        assert token in html
    assert 'id="ocr_command"' not in html
    assert 'value="command"' not in html
    assert "http://" not in html
    assert "https://" not in html


def test_install_ocr_from_ui_only_refreshes_backends_in_else_branch(tmp_path: Path) -> None:
    client = _make_client(tmp_path)
    resp = client.get("/")
    assert resp.status_code == 200
    html = resp.text
    assert "http://" not in html
    assert "https://" not in html

    marker = "async function installOcrFromUi("
    start = html.index(marker)
    end = html.index("\nfunction addInstalledBackendButtons(", start)
    body = html[start:end]

    expected = (
        "if (Array.isArray(data.backends)) {\n"
        "      ocrBackends = data.backends;\n"
        "      syncOcrOptionLabels();\n"
        "    } else {\n"
        "      await refreshOcrBackends();\n"
        "    }"
    )
    assert expected in body
    assert body.count("await refreshOcrBackends();") == 1
    assert body.count("syncOcrOptionLabels();") == 1


_STATE_CHANGING_ENDPOINTS = ("runs", "install", "inspect", "review", "rerun")


@pytest.mark.parametrize("endpoint", _STATE_CHANGING_ENDPOINTS)
@pytest.mark.parametrize(
    ("headers", "expected_status"),
    [
        ({"Origin": "https://evil.example"}, 403),
        ({"Origin": "http://evil.example"}, 403),
        ({"Origin": "null"}, 403),
        ({"Origin": "http://localhost:9999"}, 403),
        ({"Sec-Fetch-Site": "cross-site"}, 403),
        ({"Sec-Fetch-Site": "same-site"}, 403),
        ({"Referer": "https://evil.example/page"}, 403),
        ({"Referer": "http://localhost:9999/page"}, 403),
        ({"Host": "evil.example"}, 400),
    ],
)
def test_cross_origin_state_changing_requests_blocked(
    tmp_path: Path,
    endpoint: str,
    headers: dict[str, str],
    expected_status: int,
) -> None:
    client = _make_client(tmp_path)
    draft = _make_tiny_pdf(tmp_path, f"csrf_{endpoint}.pdf")
    resp = _send_state_changing(client, draft, endpoint, headers)
    assert resp.status_code == expected_status, resp.text


def test_same_origin_localhost_state_changing_requests_allowed(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def fake_install(name: str, *, consent: bool = False, timeout: int = 600) -> tuple[bool, str]:
        return True, f"Installed OCR backend '{name.strip().lower()}'."

    monkeypatch.setattr(web_app_module, "install_ocr_backend", fake_install)
    app = create_app(
        workspace_dir=tmp_path / "workspace",
        provider_override=_LowConfidenceProvider(),
    )
    client = TestClient(app, base_url="http://localhost")
    good_headers = {
        "Origin": "http://localhost",
        "Sec-Fetch-Site": "same-origin",
    }
    draft = _make_tiny_pdf(tmp_path, "same_origin_localhost.pdf")

    inspect_resp = _send_state_changing(client, draft, "inspect", good_headers)
    assert inspect_resp.status_code == 200, inspect_resp.text

    install_resp = _send_state_changing(client, draft, "install", good_headers)
    assert install_resp.status_code == 200, install_resp.text

    run_resp = client.post(
        "/api/runs",
        files={
            "draft_fs": (
                "draft_fs.pdf",
                (_SYNTH / "draft_fs.pdf").read_bytes(),
                "application/pdf",
            ),
            "py_fs": (
                "py_fs.pdf",
                (_SYNTH / "py_fs.pdf").read_bytes(),
                "application/pdf",
            ),
            "tb": (
                "trial_balance.xlsx",
                (_SYNTH / "trial_balance.xlsx").read_bytes(),
                "application/octet-stream",
            ),
            "aje": (
                "ajes.xlsx",
                (_SYNTH / "ajes.xlsx").read_bytes(),
                "application/octet-stream",
            ),
        },
        data={"provider": "ollama", "reporting_date": "2025-12-31"},
        headers=good_headers,
    )
    assert run_resp.status_code == 200, run_resp.text
    run_data = run_resp.json()
    run_id = run_data["run_id"]
    pending = run_data["pending_mappings"]
    assert pending
    mapping_id = pending[0]["id"]

    review_resp = _send_state_changing(
        client,
        draft,
        "review",
        good_headers,
        run_id=run_id,
        mapping_id=mapping_id,
    )
    assert review_resp.status_code == 200, review_resp.text

    rerun_resp = _send_state_changing(
        client,
        draft,
        "rerun",
        good_headers,
        run_id=run_id,
    )
    assert rerun_resp.status_code == 200, rerun_resp.text


def test_same_origin_127_0_0_1_with_port_state_changing_requests_allowed(tmp_path: Path) -> None:
    app = create_app(
        workspace_dir=tmp_path / "workspace",
        provider_override=_LowConfidenceProvider(),
    )
    client = TestClient(app, base_url="http://127.0.0.1:8765")
    good_headers = {
        "Origin": "http://127.0.0.1:8765",
        "Sec-Fetch-Site": "same-origin",
    }
    draft = _make_tiny_pdf(tmp_path, "same_origin_127.pdf")

    inspect_resp = _send_state_changing(client, draft, "inspect", good_headers)
    assert inspect_resp.status_code == 200, inspect_resp.text

    run_resp = client.post(
        "/api/runs",
        files={
            "draft_fs": ("draft.pdf", draft.read_bytes(), "application/pdf"),
        },
        data={"provider": "ollama"},
        headers=good_headers,
    )
    assert run_resp.status_code == 200, run_resp.text
    run_id = run_resp.json()["run_id"]

    rerun_resp = _send_state_changing(
        client,
        draft,
        "rerun",
        good_headers,
        run_id=run_id,
    )
    assert rerun_resp.status_code == 200, rerun_resp.text
