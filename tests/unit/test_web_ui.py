"""Unit tests for the M6 thin local web UI (FastAPI TestClient, mock provider)."""

from __future__ import annotations

import json
import time
from concurrent.futures import ThreadPoolExecutor
from decimal import Decimal
from pathlib import Path
from typing import Any

import pytest
from fastapi.testclient import TestClient

from tieout.mapping.review import describe_item_id
from tieout.model import (
    DISCLAIMER,
    TOOL_VERSION,
    ColumnPeriod,
    Figure,
    Mapping,
    MappingContext,
    MappingProposal,
    MappingRelation,
    MappingResponse,
    MappingStatus,
    MappingTaskType,
    SourceLocation,
    TBAccount,
    TieOutRun,
)
from tieout.web.app import (
    _candidates_payload,
    _label_lookup,
    _pending_payloads,
    create_app,
    serve,
)

_SYNTH = (
    Path(__file__).resolve().parents[2] / "testdata" / "synthetic" / "apex_distribution" / "clean"
)


class _MockMixedConfidenceProvider:
    """Mock provider: one high-confidence mapping, one low-confidence (pending)."""

    provider_name = "mock"
    model_name = "mock-v1"
    is_local = True

    def __init__(self) -> None:
        self.call_count = 0

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        self.call_count += 1
        if task is MappingTaskType.FS_TO_TB and context.source_items and context.target_items:
            cash_fs = next(
                (i for i in context.source_items if i.label.strip().lower() == "cash"),
                context.source_items[0],
            )
            cash_tb = next(
                (i for i in context.target_items if "cash" in i.label.lower()),
                context.target_items[0],
            )
            ar_fs = next(
                (i for i in context.source_items if "receivable" in i.label.lower()),
                None,
            )
            ar_tb = next(
                (i for i in context.target_items if "receivable" in i.label.lower()),
                None,
            )
            proposals = [
                MappingProposal(
                    from_ids=[cash_fs.id],
                    to_ids=[cash_tb.id],
                    relation=MappingRelation.FS_TO_TB,
                    confidence=0.95,
                    rationale="Cash line maps to cash account.",
                )
            ]
            if ar_fs and ar_tb:
                proposals.append(
                    MappingProposal(
                        from_ids=[ar_fs.id],
                        to_ids=[ar_tb.id],
                        relation=MappingRelation.FS_TO_TB,
                        confidence=0.62,
                        rationale="Uncertain receivable grouping.",
                    )
                )
            return MappingResponse(mappings=proposals)
        return MappingResponse(mappings=[])


def _make_client(tmp_path: Path) -> tuple[TestClient, _MockMixedConfidenceProvider]:
    provider = _MockMixedConfidenceProvider()
    app = create_app(workspace_dir=tmp_path / "workspace", provider_override=provider)
    return TestClient(app, base_url="http://localhost"), provider


def _post_run(client: TestClient, confidence_threshold: str = "0.85") -> dict[str, Any]:
    handles = []
    try:
        draft = (_SYNTH / "draft_fs.pdf").open("rb")
        py = (_SYNTH / "py_fs.pdf").open("rb")
        tb = (_SYNTH / "trial_balance.xlsx").open("rb")
        aje = (_SYNTH / "ajes.xlsx").open("rb")
        handles = [draft, py, tb, aje]
        files = {
            "draft_fs": ("draft_fs.pdf", draft, "application/pdf"),
            "py_fs": ("py_fs.pdf", py, "application/pdf"),
            "tb": ("trial_balance.xlsx", tb, "application/octet-stream"),
            "aje": ("ajes.xlsx", aje, "application/octet-stream"),
        }
        resp = client.post(
            "/api/runs",
            files=files,
            data={
                "reporting_date": "2025-12-31",
                "py_date": "2024-12-31",
                "unit": "dollars",
                "tolerance": "1",
                "provider": "ollama",
                "model": "",
                "confidence_threshold": confidence_threshold,
            },
        )
    finally:
        for fh in handles:
            fh.close()
    assert resp.status_code == 200, resp.text
    return resp.json()  # type: ignore[no-any-return]


def test_index_html_offline_labels_and_disclaimer(tmp_path: Path) -> None:
    client, _provider = _make_client(tmp_path)
    resp = client.get("/")
    assert resp.status_code == 200
    assert "text/html" in resp.headers["content-type"]
    html = resp.text
    assert DISCLAIMER in html
    for label in (
        "Draft FS *required",
        "Prior Year FS",
        "Trial Balance",
        "AJEs",
        "Accounting Policies",
    ):
        assert label in html
    assert "http://" not in html
    assert "https://" not in html
    # Settings + privacy warning + review/results affordances are present.
    assert "Reporting Date" in html
    assert "PY Date" in html
    assert "Presentation Unit" in html
    assert "Rounding Tolerance" in html
    assert "AI Provider" in html
    assert "Confidence Threshold" in html
    assert "Run Tie-Out" in html
    assert "Rerun Checks" in html
    assert "will be sent to" in html
    for label in ("Pass", "Rounding", "Exceptions", "Not Performed"):
        assert label in html


def test_health_endpoint(tmp_path: Path) -> None:
    client, _provider = _make_client(tmp_path)
    resp = client.get("/api/health")
    assert resp.status_code == 200
    payload = resp.json()
    assert payload["status"] == "ok"
    assert payload["version"] == TOOL_VERSION
    assert payload["disclaimer"] == DISCLAIMER


def test_post_run_returns_summary_pending_and_candidates(tmp_path: Path) -> None:
    client, provider = _make_client(tmp_path)
    data = _post_run(client)
    assert provider.call_count >= 1
    assert data["run_id"]
    summary = data["summary"]
    assert summary["total_checks"] > 0
    assert (
        summary["passed"] + summary["rounding"] + summary["exceptions"] + summary["not_performed"]
        == summary["total_checks"]
    )
    assert summary["pending_review"] == 1
    assert len(data["pending_mappings"]) == 1
    pending = data["pending_mappings"][0]
    assert pending["from_ids"] and pending["to_ids"]
    assert pending["from_labels"] and pending["to_labels"]
    assert pending["confidence"] < 0.85
    assert data["figures"] and data["tb_accounts"]
    assert data["candidates"]["figures"] == data["figures"]
    assert data["download_urls"]["excel"] == f"/api/runs/{data['run_id']}/download/excel"
    assert data["download_urls"]["pdf"] == f"/api/runs/{data['run_id']}/download/pdf"
    assert (tmp_path / "workspace" / data["run_id"] / "run.json").exists()

    fetched = client.get(f"/api/runs/{data['run_id']}")
    assert fetched.status_code == 200
    assert fetched.json()["summary"]["pending_review"] == 1
    assert fetched.json()["pending_mappings"][0]["mapping_id"] == pending["mapping_id"]


@pytest.mark.parametrize(
    "action,expected_status",
    [("accept", "accepted"), ("reject", "rejected"), ("edit", "accepted")],
)
def test_review_decisions_update_run_json(
    tmp_path: Path, action: str, expected_status: str
) -> None:
    client, _provider = _make_client(tmp_path)
    data = _post_run(client)
    pending = data["pending_mappings"][0]
    mapping_id = pending["mapping_id"]
    payload: dict[str, Any] = {"action": action, "rationale": "Human checked this mapping."}
    if action == "edit":
        replacement = next(
            (c["id"] for c in data["tb_accounts"] if c["id"] not in pending["to_ids"]),
            pending["to_ids"][0],
        )
        payload["from_ids"] = pending["from_ids"]
        payload["to_ids"] = [replacement]

    resp = client.post(f"/api/runs/{data['run_id']}/review/{mapping_id}", json=payload)
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert body["mapping"]["decided_by"] == "human"
    assert body["mapping"]["status"] == expected_status
    assert body["mapping"]["rationale"] == "Human checked this mapping."
    assert body["pending_count"] == 0
    if action == "edit":
        assert body["mapping"]["to_ids"] == payload["to_ids"]

    run_json = tmp_path / "workspace" / data["run_id"] / "run.json"
    saved = json.loads(run_json.read_text(encoding="utf-8"))
    saved_mapping = next(m for m in saved["mappings"] if m["id"] == mapping_id)
    assert saved_mapping["decided_by"] == "human"
    assert saved_mapping["status"] == expected_status


def test_concurrent_review_decisions_do_not_lose_updates(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client, _provider = _make_client(tmp_path)
    data = _post_run(client, confidence_threshold="0.99")
    pending = data["pending_mappings"]
    assert len(pending) >= 2, "expected at least two pending mappings"
    mapping_ids = [p["mapping_id"] for p in pending[:2]]
    run_id = data["run_id"]

    original_save = TieOutRun.save

    def slow_save(self: TieOutRun, path: Path) -> Path:
        time.sleep(0.25)
        return original_save(self, path)

    monkeypatch.setattr(TieOutRun, "save", slow_save)

    def review(mapping_id: str) -> Any:
        return client.post(
            f"/api/runs/{run_id}/review/{mapping_id}",
            json={"action": "accept", "rationale": f"Concurrent approval for {mapping_id}."},
        )

    with ThreadPoolExecutor(max_workers=len(mapping_ids)) as pool:
        futures = [pool.submit(review, mid) for mid in mapping_ids]
        responses = [future.result(timeout=30) for future in futures]

    for resp in responses:
        assert resp.status_code == 200, resp.text

    run_json = tmp_path / "workspace" / run_id / "run.json"
    saved = json.loads(run_json.read_text(encoding="utf-8"))
    saved_by_id = {m["id"]: m for m in saved["mappings"]}
    for mapping_id in mapping_ids:
        saved_mapping = saved_by_id[mapping_id]
        assert saved_mapping["decided_by"] == "human"
        assert saved_mapping["status"] == "accepted"
        assert saved_mapping["rationale"] == f"Concurrent approval for {mapping_id}."


def test_rerun_without_llm_refreshes_counts(tmp_path: Path) -> None:
    client, provider = _make_client(tmp_path)
    data = _post_run(client)
    mapping_id = data["pending_mappings"][0]["mapping_id"]
    accepted = client.post(
        f"/api/runs/{data['run_id']}/review/{mapping_id}", json={"action": "accept"}
    )
    assert accepted.status_code == 200, accepted.text
    calls_before = provider.call_count

    resp = client.post(f"/api/runs/{data['run_id']}/rerun")
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert provider.call_count == calls_before
    assert body["run_id"] == data["run_id"]
    assert body["summary"]["pending_review"] == 0
    assert body["pending_mappings"] == []
    assert body["summary"]["total_checks"] > 0


def test_download_excel_and_pdf(tmp_path: Path) -> None:
    client, _provider = _make_client(tmp_path)
    data = _post_run(client)

    excel = client.get(data["download_urls"]["excel"])
    assert excel.status_code == 200, excel.text
    assert excel.content[:2] == b"PK"

    pdf = client.get(data["download_urls"]["pdf"])
    assert pdf.status_code == 200, pdf.text
    assert pdf.content[:4] == b"%PDF"


def test_get_run_rejects_invalid_run_id(tmp_path: Path) -> None:
    client, _provider = _make_client(tmp_path)
    resp = client.get("/api/runs/bad.id")
    assert resp.status_code == 400
    missing = client.get("/api/runs/run_missing1")
    assert missing.status_code == 404


def test_serve_refuses_non_localhost() -> None:
    with pytest.raises(ValueError, match="non-localhost"):
        serve(host="0.0.0.0")


def _large_run() -> TieOutRun:
    location = SourceLocation(document_id="doc_1", file_name="draft_fs.pdf")
    figures = [
        Figure(
            id=f"fig_{i}",
            value=Decimal(i),
            label=f"Line {i}",
            section=f"Section {i % 7}" if i % 2 == 0 else "",
            statement_or_note_id=f"note_{i % 5}",
            column_header=f"CY {i % 3}" if i % 2 else "",
            column=ColumnPeriod.CY if i % 3 else ColumnPeriod.PY,
            source_location=location,
        )
        for i in range(500)
    ]
    accounts = [
        TBAccount(
            id=f"tb_{i}",
            number=f"{1000 + i}",
            name=f"Account {i}",
            balance=Decimal(i),
            lead_sheet_ref=f"LS-{i % 10}" if i % 3 else None,
        )
        for i in range(300)
    ]
    return TieOutRun(
        run_id="run_large",
        figures=figures,
        tb_accounts=accounts,
        mappings=[
            Mapping(
                id="map_1",
                from_ids=["fig_0", "fig_1"],
                to_ids=["tb_0", "1001", "missing_id"],
                relation=MappingRelation.FS_TO_TB,
                confidence=0.5,
                status=MappingStatus.PENDING_REVIEW,
            )
        ],
    )


def test_candidates_payload_avoids_quadratic_lookup_and_matches_describe(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    run = _large_run()
    expected_figures = {fig.id: describe_item_id(run, fig.id) for fig in run.figures}
    expected_tb = {acct.id: describe_item_id(run, acct.id) for acct in run.tb_accounts}
    expected_pending = _pending_payloads(run)

    counts = {"figure_by_id": 0, "tb_by_id": 0, "tb_by_number": 0}
    original_figure_by_id = TieOutRun.figure_by_id
    original_tb_by_id = TieOutRun.tb_by_id
    original_tb_by_number = TieOutRun.tb_by_number

    def counted_figure_by_id(self: TieOutRun, figure_id: str) -> Figure | None:
        counts["figure_by_id"] += 1
        return original_figure_by_id(self, figure_id)

    def counted_tb_by_id(self: TieOutRun, tb_id: str) -> TBAccount | None:
        counts["tb_by_id"] += 1
        return original_tb_by_id(self, tb_id)

    def counted_tb_by_number(self: TieOutRun, number: str) -> TBAccount | None:
        counts["tb_by_number"] += 1
        return original_tb_by_number(self, number)

    monkeypatch.setattr(TieOutRun, "figure_by_id", counted_figure_by_id)
    monkeypatch.setattr(TieOutRun, "tb_by_id", counted_tb_by_id)
    monkeypatch.setattr(TieOutRun, "tb_by_number", counted_tb_by_number)

    candidates = _candidates_payload(run)
    assert counts == {"figure_by_id": 0, "tb_by_id": 0, "tb_by_number": 0}
    assert len(candidates["figures"]) == 500
    assert len(candidates["tb_accounts"]) == 300
    for item in candidates["figures"]:
        assert item["label"] == expected_figures[item["id"]]
    for item in candidates["tb_accounts"]:
        assert item["label"] == expected_tb[item["id"]]

    pending = _pending_payloads(run, label_lookup=_label_lookup(run))
    assert counts == {"figure_by_id": 0, "tb_by_id": 0, "tb_by_number": 0}
    assert pending == expected_pending
    assert pending[0]["from_labels"] == [
        expected_figures["fig_0"],
        expected_figures["fig_1"],
    ]
    assert pending[0]["to_labels"] == [
        expected_tb["tb_0"],
        expected_tb["tb_1"],
        "missing_id",
    ]
