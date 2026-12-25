"""Unit tests for M4: AI mapping guardrails, Ollama provider, review queue, and CLI."""

from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

import httpx
import pytest
from typer.testing import CliRunner

from tieout.cli import app
from tieout.mapping import (
    MappingValidationError,
    NumberInLLMOutputError,
    OllamaProvider,
    PrivacyViolationError,
    ProviderConfig,
    apply_review_decision,
    build_mapping_contexts,
    export_review_queue,
    get_pending_mappings,
    import_review_decisions,
    run_ai_mapping,
    sanitize_label_for_llm,
    validate_mapping_response,
)
from tieout.model import (
    CheckStatus,
    DecisionSource,
    DocumentKind,
    Mapping,
    MappingContext,
    MappingItemSummary,
    MappingProposal,
    MappingRelation,
    MappingResponse,
    MappingStatus,
    MappingTaskType,
    PresentationUnit,
    RunSettings,
    Statement,
    StatementType,
    TBAccount,
    TieOutRun,
)
from tieout.pipeline import RUN_STATE_FILENAME, execute_run, rerun_existing

_SYNTH = Path(__file__).resolve().parents[2] / "testdata" / "synthetic"


def _sample_context() -> MappingContext:
    return MappingContext(
        task=MappingTaskType.FS_TO_TB,
        source_items=[
            MappingItemSummary(id="doc_draft_fig_0001", label="Cash", context="Balance Sheet"),
            MappingItemSummary(
                id="doc_draft_fig_0002", label="Accounts Payable", context="Balance Sheet"
            ),
        ],
        target_items=[
            MappingItemSummary(id="tb_1010", label="1010 Cash - Operating", group_ref="LS-A"),
            MappingItemSummary(id="tb_2010", label="2010 Accounts Payable", group_ref="LS-L"),
        ],
        allowed_ids=["doc_draft_fig_0001", "doc_draft_fig_0002", "tb_1010", "tb_2010"],
    )


def test_validation_accepts_valid_ids_confidence_and_signs() -> None:
    ctx = _sample_context()
    raw = json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["doc_draft_fig_0001"],
                    "to_ids": ["tb_1010"],
                    "relation": "fs_to_tb",
                    "confidence": 0.96,
                    "rationale": "doc_draft_fig_0001 maps directly to tb_1010 cash account.",
                    "signs": {},
                },
                {
                    "from_ids": ["doc_draft_fig_0002"],
                    "to_ids": ["tb_2010"],
                    "relation": "fs_to_tb",
                    "confidence": 0.91,
                    "rationale": "Credit-normal payable line maps to tb_2010.",
                    "signs": {"tb_2010": -1},
                },
            ]
        }
    )
    resp = validate_mapping_response(raw, ctx)
    assert len(resp.mappings) == 2
    assert resp.mappings[1].signs == {"tb_2010": -1}


def test_validation_rejects_numbers_in_rationale_or_payload() -> None:
    ctx = _sample_context()

    # Stray dollar number in rationale MUST be rejected
    bad_rationale = json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["doc_draft_fig_0001"],
                    "to_ids": ["tb_1010"],
                    "relation": "fs_to_tb",
                    "confidence": 0.95,
                    "rationale": "Cash matches 125000 in trial balance.",
                    "signs": {},
                }
            ]
        }
    )
    with pytest.raises(NumberInLLMOutputError):
        validate_mapping_response(bad_rationale, ctx)

    # Unknown ID MUST be rejected
    bad_id = json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["doc_draft_fig_9999"],
                    "to_ids": ["tb_1010"],
                    "relation": "fs_to_tb",
                    "confidence": 0.95,
                    "rationale": "Invalid figure reference.",
                    "signs": {},
                }
            ]
        }
    )
    with pytest.raises(MappingValidationError):
        validate_mapping_response(bad_id, ctx)

    # Invalid sign (e.g. 2 instead of +1/-1) MUST be rejected
    bad_sign = json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["doc_draft_fig_0001"],
                    "to_ids": ["tb_1010"],
                    "relation": "fs_to_tb",
                    "confidence": 0.95,
                    "rationale": "Cash maps to cash.",
                    "signs": {"tb_1010": 2},
                }
            ]
        }
    )
    with pytest.raises(NumberInLLMOutputError):
        validate_mapping_response(bad_sign, ctx)


def test_ollama_provider_enforces_localhost_and_retries_once() -> None:
    # Non-localhost URL MUST be refused in local mode
    bad_cfg = ProviderConfig(provider="ollama", ollama_base_url="https://remote.example.com")
    with pytest.raises(PrivacyViolationError):
        OllamaProvider(bad_cfg)

    # API keys must never appear in repr
    secret_cfg = ProviderConfig(
        provider="gemini",
        gemini_api_key="SUPER_SECRET_KEY_12345",
        anthropic_api_key="ANTHROPIC_SECRET_999",
        openai_api_key="OPENAI_SECRET_888",
    )
    assert "SUPER_SECRET_KEY_12345" not in repr(secret_cfg)

    # Retry once on invalid LLM response, succeed on 2nd attempt
    calls: list[dict[str, object]] = []

    def handler(request: httpx.Request) -> httpx.Response:
        assert request.url.host in ("localhost", "127.0.0.1")
        body = json.loads(request.content.decode("utf-8"))
        calls.append(body)
        if len(calls) == 1:
            # First attempt violates No-Numbers rule
            bad = {
                "mappings": [
                    {
                        "from_ids": ["doc_draft_fig_0001"],
                        "to_ids": ["tb_1010"],
                        "relation": "fs_to_tb",
                        "confidence": 0.95,
                        "rationale": "Both equal 50000",
                        "signs": {},
                    }
                ]
            }
            return httpx.Response(200, json={"message": {"content": json.dumps(bad)}})
        good = {
            "mappings": [
                {
                    "from_ids": ["doc_draft_fig_0001"],
                    "to_ids": ["tb_1010"],
                    "relation": "fs_to_tb",
                    "confidence": 0.95,
                    "rationale": "Cash maps to operating cash account.",
                    "signs": {},
                }
            ]
        }
        return httpx.Response(200, json={"message": {"content": json.dumps(good)}})

    client = httpx.Client(transport=httpx.MockTransport(handler))
    provider = OllamaProvider(ProviderConfig(provider="ollama"), client=client)
    resp = provider.map(MappingTaskType.FS_TO_TB, _sample_context())

    assert len(calls) == 2
    assert len(resp.mappings) == 1
    assert resp.mappings[0].to_ids == ["tb_1010"]


def _lead_sheet_run(refs: list[str]) -> TieOutRun:
    from tieout.model import Document, Figure, FileFormat, SourceLocation

    loc = SourceLocation(document_id="doc_draft", file_name="d.docx")
    return TieOutRun(
        run_id="r_lead_sheet",
        documents=[
            Document(
                id="doc_draft",
                kind=DocumentKind.DRAFT_FS,
                file_name="d.docx",
                file_path="d.docx",
                file_format=FileFormat.DOCX,
                sha256="a" * 64,
            )
        ],
        statements=[
            Statement(
                id="stmt_1",
                document_id="doc_draft",
                statement_type=StatementType.BALANCE_SHEET,
                title="Balance Sheet",
            )
        ],
        figures=[
            Figure(
                id="f_cash",
                value=Decimal("1000"),
                label="Cash",
                statement_or_note_id="stmt_1",
                source_location=loc,
            )
        ],
        tb_accounts=[
            TBAccount(
                id=f"tb_{idx}",
                number=str(1000 + idx),
                name=f"Account {idx}",
                balance=Decimal("100"),
                lead_sheet_ref=ref,
            )
            for idx, ref in enumerate(refs)
        ],
    )


def test_lead_sheet_codes_preserved_in_group_ref() -> None:
    codes = ["LS-100", "LS-200", "A-10", "B100", "LS-100A", "LS-A"]
    run = _lead_sheet_run(codes)
    fs_ctx = next(c for c in build_mapping_contexts(run) if c.task is MappingTaskType.FS_TO_TB)
    by_id = {item.id: item for item in fs_ctx.target_items}
    assert [by_id[f"tb_{i}"].group_ref for i in range(len(codes))] == codes


def test_monetary_leaks_in_lead_sheet_ref_still_redacted() -> None:
    leaks = [
        "$100",
        "USD 500",
        "USD500",
        "EUR 1200",
        "LS-12,345",
        "LS-12.50",
        "LS-12345",
        "50000",
        "100k",
        "Cash 1,250,000",
        "A-10 ($5,000)",
    ]
    run = _lead_sheet_run(leaks)
    fs_ctx = next(c for c in build_mapping_contexts(run) if c.task is MappingTaskType.FS_TO_TB)
    by_id = {item.id: item for item in fs_ctx.target_items}
    for i, raw in enumerate(leaks):
        group_ref = by_id[f"tb_{i}"].group_ref
        assert "[AMOUNT]" in group_ref, f"{raw!r} was not redacted: {group_ref!r}"
        assert not any(ch.isdigit() for ch in group_ref), (
            f"Digits leaked for {raw!r}: {group_ref!r}"
        )


def test_sanitize_label_still_redacts_tb_account_names_and_fs_labels() -> None:
    cleaned_tb = sanitize_label_for_llm("Operating Cash 50000")
    assert "50000" not in cleaned_tb
    assert "[AMOUNT]" in cleaned_tb
    cleaned_fs = sanitize_label_for_llm("Accounts receivable, net of allowance of $125,000")
    assert "125,000" not in cleaned_fs
    assert "[AMOUNT]" in cleaned_fs

    from tieout.model import Document, Figure, FileFormat, SourceLocation

    loc = SourceLocation(document_id="doc_draft", file_name="d.docx")
    run = TieOutRun(
        run_id="r_tb_label",
        documents=[
            Document(
                id="doc_draft",
                kind=DocumentKind.DRAFT_FS,
                file_name="d.docx",
                file_path="d.docx",
                file_format=FileFormat.DOCX,
                sha256="a" * 64,
            )
        ],
        statements=[
            Statement(
                id="stmt_1",
                document_id="doc_draft",
                statement_type=StatementType.BALANCE_SHEET,
                title="Balance Sheet",
            )
        ],
        figures=[
            Figure(
                id="f_ar",
                value=Decimal("500000"),
                label="Accounts receivable, net of allowance of $125,000",
                statement_or_note_id="stmt_1",
                source_location=loc,
            )
        ],
        tb_accounts=[
            TBAccount(
                id="tb_1010",
                number="1010",
                name="Cash 50000",
                balance=Decimal("500000"),
                lead_sheet_ref="LS-100",
            )
        ],
    )
    fs_ctx = next(c for c in build_mapping_contexts(run) if c.task is MappingTaskType.FS_TO_TB)
    dumped = json.dumps(fs_ctx.model_dump())
    assert "125,000" not in dumped
    assert "50000" not in dumped
    tb_item = next(i for i in fs_ctx.target_items if i.id == "tb_1010")
    assert tb_item.group_ref == "LS-100"


def test_mapping_contexts_contain_zero_monetary_values() -> None:
    run = TieOutRun.load(_SYNTH / "apex_distribution" / "clean" / "canonical_run.json")
    contexts = build_mapping_contexts(run)
    assert len(contexts) >= 4
    # Confirm none of the large unique monetary amounts appear in any MappingContext payload
    dumped = json.dumps([c.model_dump() for c in contexts])
    for fig in run.figures:
        if abs(fig.value) >= Decimal("10000"):
            assert str(fig.value) not in dumped


class _MockMixedConfidenceProvider:
    """Mock provider returning one high-confidence mapping and one low-confidence mapping."""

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
                        confidence=0.62,  # Below 0.85 threshold -> PENDING_REVIEW
                        rationale="Uncertain receivable grouping.",
                    )
                )
            return MappingResponse(mappings=proposals)
        return MappingResponse(mappings=[])


def test_end_to_end_run_review_export_import_and_rerun_without_llm(tmp_path: Path) -> None:
    base = _SYNTH / "apex_distribution" / "clean"
    out_dir = tmp_path / "results"
    mock_provider = _MockMixedConfidenceProvider()

    run, summary = execute_run(
        draft_fs=base / "draft_fs.pdf",
        py_fs=base / "py_fs.pdf",
        tb=base / "trial_balance.xlsx",
        aje=base / "ajes.xlsx",
        settings=RunSettings(
            reporting_date="2025-12-31",
            py_date="2024-12-31",
            unit=PresentationUnit.DOLLARS,
            tolerance=Decimal("1"),
            confidence_threshold=0.85,
        ),
        out_dir=out_dir,
        provider=mock_provider,
    )

    assert (out_dir / RUN_STATE_FILENAME).exists()
    assert summary.pending_review == 1
    assert mock_provider.call_count >= 1
    calls_before_rerun = mock_provider.call_count

    # Pending mapping produces Not performed until reviewed
    assert any(
        c.status is CheckStatus.NOT_PERFORMED and "pending" in c.reason.lower() for c in run.checks
    )

    # Export review queue, modify decision to accept, re-import
    queue_file = tmp_path / "queue.json"
    export_review_queue(run, queue_file)
    exported = json.loads(queue_file.read_text(encoding="utf-8"))
    assert len(exported["items"]) == 1
    exported["items"][0]["action"] = "accept"
    queue_file.write_text(json.dumps(exported), encoding="utf-8")

    applied = import_review_decisions(run, queue_file)
    assert applied == 1
    assert get_pending_mappings(run) == []
    reviewed_map = next(m for m in run.mappings if m.decided_by is DecisionSource.HUMAN)
    assert reviewed_map.status is MappingStatus.ACCEPTED
    run.save(out_dir / RUN_STATE_FILENAME)

    # Rerun MUST NOT call the LLM again
    rerun_obj, rerun_summary = rerun_existing(out_dir)
    assert mock_provider.call_count == calls_before_rerun
    assert rerun_summary.pending_review == 0
    assert any(m.decided_by is DecisionSource.HUMAN for m in rerun_obj.mappings)


def test_cli_version_review_and_rerun(tmp_path: Path) -> None:
    runner = CliRunner()
    res_ver = runner.invoke(app, ["version"])
    assert res_ver.exit_code == 0
    assert "not an audit" in res_ver.stdout.lower()

    # Seed a results directory via execute_run with mock provider, then test CLI review + rerun
    base = _SYNTH / "beacon_advisory" / "clean"
    out_dir = tmp_path / "cli_results"
    execute_run(
        draft_fs=base / "draft_fs.docx",
        tb=base / "trial_balance.csv",
        aje=base / "ajes.csv",
        out_dir=out_dir,
        provider=_MockMixedConfidenceProvider(),
    )

    res_rev = runner.invoke(app, ["review", str(out_dir), "--accept-all"])
    assert res_rev.exit_code == 0
    assert "Accepted" in res_rev.stdout

    res_rerun = runner.invoke(app, ["rerun", str(out_dir)])
    assert res_rerun.exit_code == 0
    assert "tieout Run Summary" in res_rerun.stdout


def test_external_provider_emits_privacy_warning_and_validation_failure_routes_to_review() -> None:
    class _ExternalFailingProvider:
        provider_name = "openai"
        model_name = "gpt-test"
        is_local = False

        def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
            raise MappingValidationError("Simulated invalid output after retry")

    run = TieOutRun.load(_SYNTH / "apex_distribution" / "clean" / "canonical_run.json")
    warnings: list[str] = []
    mappings = run_ai_mapping(run, _ExternalFailingProvider(), warning_callback=warnings.append)

    assert any("external" in w.lower() for w in warnings)
    assert any("failed validation" in w.lower() for w in warnings)
    # Must NOT fabricate bogus self-mappings on validation failure
    assert mappings == []
    draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
    assert draft_doc is not None
    assert draft_doc.metadata.get("failed_mapping_tasks")

    # Also test reject decision explicitly on an actual pending mapping
    run.mappings = [
        Mapping(
            id="map_test_pending",
            from_ids=[run.figures[0].id],
            to_ids=[run.figures[1].id],
            relation=MappingRelation.SAME_AS,
            confidence=0.60,
            status=MappingStatus.PENDING_REVIEW,
        )
    ]
    rejected = apply_review_decision(run, "map_test_pending", "reject", rationale="Not a valid tie")
    assert rejected.status is MappingStatus.REJECTED
    assert rejected.decided_by is DecisionSource.HUMAN
