"""Unit tests for wiring Trial Balance column overrides into CLI and local Web UI."""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path
from typing import Any

from fastapi.testclient import TestClient
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas
from typer.testing import CliRunner

from tieout.cli import app
from tieout.model import (
    MappingContext,
    MappingResponse,
    MappingTaskType,
    TieOutRun,
)
from tieout.pipeline import RUN_STATE_FILENAME
from tieout.web.app import create_app


class _StubProvider:
    """Stub LLM provider that performs no mappings."""

    provider_name = "stub"
    model_name = "stub-v1"
    is_local = True

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        return MappingResponse(mappings=[])


def _write_tiny_draft(path: Path) -> Path:
    c = canvas.Canvas(str(path), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(72, 740, "Consolidated Balance Sheet")
    c.setFont("Helvetica", 10)
    c.drawString(360, 715, "2025")
    c.drawString(72, 695, "Cash")
    c.drawString(360, 695, "100")
    c.save()
    return path


def _write_override_tb(path: Path) -> Path:
    path.write_text(
        "Account,Name,Final,New FINAL\n1010,Cash,50,100\n2010,Accounts Payable,-50,-100\n",
        encoding="utf-8",
    )
    return path


def _client(tmp_path: Path) -> TestClient:
    web_app = create_app(
        workspace_dir=tmp_path / "workspace",
        provider_override=_StubProvider(),
    )
    return TestClient(web_app, base_url="http://localhost")


def _files(draft: Path, tb: Path) -> dict[str, Any]:
    handles = [draft.open("rb"), tb.open("rb")]
    return {
        "handles": handles,
        "files": {
            "draft_fs": ("draft_fs.pdf", handles[0], "application/pdf"),
            "tb": ("trial_balance.csv", handles[1], "text/csv"),
        },
    }


def test_web_run_uses_tb_balance_col_override(tmp_path: Path) -> None:
    draft = _write_tiny_draft(tmp_path / "draft.pdf")
    tb = _write_override_tb(tmp_path / "tb.csv")
    client = _client(tmp_path)
    payload = _files(draft, tb)
    try:
        resp = client.post(
            "/api/runs",
            files=payload["files"],
            data={
                "provider": "ollama",
                "tb_balance_col": "New FINAL",
            },
        )
    finally:
        for fh in payload["handles"]:
            fh.close()

    assert resp.status_code == 200, resp.text
    run_id = resp.json()["run_id"]
    run = TieOutRun.load(tmp_path / "workspace" / run_id / RUN_STATE_FILENAME)
    assert run.settings.tb_balance_col == "New FINAL"
    balance_by_number = {acct.number: acct.balance for acct in run.tb_accounts}
    assert balance_by_number["1010"] == Decimal("100")
    assert balance_by_number["2010"] == Decimal("-100")


def test_web_run_rejects_conflicting_tb_column_overrides(tmp_path: Path) -> None:
    draft = _write_tiny_draft(tmp_path / "draft.pdf")
    tb = _write_override_tb(tmp_path / "tb.csv")
    client = _client(tmp_path)
    payload = _files(draft, tb)
    try:
        resp = client.post(
            "/api/runs",
            files=payload["files"],
            data={
                "provider": "ollama",
                "tb_balance_col": "New FINAL",
                "tb_debit_col": "Final",
                "tb_credit_col": "New FINAL",
            },
        )
    finally:
        for fh in payload["handles"]:
            fh.close()

    assert resp.status_code == 422, resp.text
    detail = resp.json()["detail"]
    assert "not both" in detail


def test_index_html_has_tb_override_fields_and_no_external_urls(tmp_path: Path) -> None:
    client = _client(tmp_path)
    resp = client.get("/")
    assert resp.status_code == 200
    html = resp.text
    for field_id in ("tb_balance_col", "tb_debit_col", "tb_credit_col"):
        assert field_id in html
    assert "TB Balance Column (optional)" in html
    assert "TB Debit Column (optional)" in html
    assert "TB Credit Column (optional)" in html
    assert "http://" not in html
    assert "https://" not in html


def test_cli_run_help_lists_tb_column_options() -> None:
    runner = CliRunner()
    res = runner.invoke(
        app, ["run", "--help"], env={"NO_COLOR": "1", "TERM": "dumb", "COLUMNS": "200"}
    )
    assert res.exit_code == 0, res.output
    plain = re.sub(r"\x1b\[[0-9;]*m", "", res.stdout)
    for option in ("--tb-balance-col", "--tb-debit-col", "--tb-credit-col"):
        assert option in plain


def test_cli_run_rejects_conflicting_tb_column_overrides_cleanly(tmp_path: Path) -> None:
    draft = _write_tiny_draft(tmp_path / "draft.pdf")
    tb = _write_override_tb(tmp_path / "tb.csv")
    out_dir = tmp_path / "out"
    runner = CliRunner()
    res = runner.invoke(
        app,
        [
            "run",
            "--draft",
            str(draft),
            "--tb",
            str(tb),
            "--tb-balance-col",
            "New FINAL",
            "--tb-debit-col",
            "Final",
            "--tb-credit-col",
            "New FINAL",
            "--out",
            str(out_dir),
        ],
    )
    assert res.exit_code != 0
    assert res.exit_code == 1
    assert "Invalid settings" in res.stdout
    assert "Traceback" not in res.stdout
    assert not out_dir.exists()
