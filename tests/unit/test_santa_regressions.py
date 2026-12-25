"""Targeted regression tests for every critical issue found in Santa Round 1 adversarial review."""

from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

import httpx
import openpyxl
import pymupdf
import pytest
from fastapi.testclient import TestClient
from pydantic import ValidationError
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas

from tieout.engine import check_same_as, evaluate_difference, run_tie_engine
from tieout.ingest import (
    ScannedPDFError,
    ingest_ajes,
    ingest_pdf_fs,
    ingest_trial_balance,
    ingest_xlsx_fs,
    parse_number,
)
from tieout.ingest.common import classify_title
from tieout.mapping import (
    MappingValidationError,
    NumberInLLMOutputError,
    OllamaProvider,
    apply_review_decision,
    build_mapping_contexts,
    export_review_queue,
    import_review_decisions,
    run_ai_mapping,
    sanitize_label_for_llm,
    validate_mapping_response,
)
from tieout.mapping.prompts import build_user_prompt
from tieout.model import (
    AJEStatus,
    CheckStatus,
    CheckType,
    ColumnPeriod,
    Document,
    DocumentKind,
    Figure,
    FileFormat,
    Mapping,
    MappingContext,
    MappingItemSummary,
    MappingRelation,
    MappingResponse,
    MappingTaskType,
    SourceLocation,
    StatementType,
    TieOutRun,
)
from tieout.outputs.excel_writer import write_tieout_workbook
from tieout.outputs.pdf_markup import render_marked_pdf
from tieout.pipeline import MARKED_PDF_FILENAME, execute_run
from tieout.web.app import create_app

_SYNTH = Path(__file__).resolve().parents[2] / "testdata" / "synthetic"


def test_decimal_strictness_on_assignment_parse_and_engine() -> None:
    fig = Figure(
        id="f1",
        value=Decimal("100"),
        label="Cash",
        source_location=SourceLocation(document_id="d", file_name="d.pdf"),
    )
    with pytest.raises(ValidationError):
        fig.value = 100.5  # type: ignore[assignment]

    with pytest.raises(TypeError):
        parse_number(0.1 + 0.2)  # type: ignore[arg-type]

    with pytest.raises(TypeError):
        evaluate_difference(0.1 + 0.2, 0.3, 0)  # type: ignore[arg-type]


def test_validation_rejects_prose_numbers_arrays_duplicate_keys_and_self_maps() -> None:
    ctx = MappingContext(
        task=MappingTaskType.FS_TO_TB,
        source_items=[MappingItemSummary(id="fig_1", label="Cash")],
        target_items=[MappingItemSummary(id="tb_1010", label="Cash")],
        allowed_ids=["fig_1", "tb_1010"],
    )

    # Prose containing numbers around JSON MUST be rejected
    with pytest.raises(NumberInLLMOutputError):
        validate_mapping_response('The total is $5,432,100. {"mappings": []}', ctx)

    # Top-level JSON array MUST be rejected
    with pytest.raises(MappingValidationError):
        validate_mapping_response('[{"mappings": []}]', ctx)

    # Empty object {} without 'mappings' key MUST be rejected
    with pytest.raises(MappingValidationError):
        validate_mapping_response("{}", ctx)

    # Duplicate keys smuggling a number MUST be rejected
    dup_json = '{"mappings": [], "mappings": [{"amount": 500}]}'
    with pytest.raises(MappingValidationError):
        validate_mapping_response(dup_json, ctx)

    # Self-mapping (from_ids overlaps to_ids) MUST be rejected
    self_map = json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["fig_1"],
                    "to_ids": ["fig_1"],
                    "relation": "same_as",
                    "confidence": 0.99,
                    "rationale": "Self match.",
                }
            ]
        }
    )
    with pytest.raises(MappingValidationError):
        validate_mapping_response(self_map, ctx)


def test_label_monetary_redaction_and_sanitized_retry_prompt() -> None:
    sanitized = sanitize_label_for_llm(
        "Accounts receivable, net of allowance of $125,000 and $98,000 (Note 1)"
    )
    assert "125,000" not in sanitized
    assert "98,000" not in sanitized
    assert "Note 1" in sanitized

    # Verify retry prompt does NOT echo rejected numeric content from attempt 1
    seen_prompts: list[str] = []

    def handler(request: httpx.Request) -> httpx.Response:
        body = json.loads(request.content.decode("utf-8"))
        seen_prompts.append(body["messages"][1]["content"])
        if len(seen_prompts) == 1:
            bad = json.dumps(
                {
                    "mappings": [
                        {
                            "from_ids": ["fig_1"],
                            "to_ids": ["tb_1010"],
                            "relation": "fs_to_tb",
                            "confidence": 0.95,
                            "rationale": "Matches $987654 exactly",
                        }
                    ]
                }
            )
            return httpx.Response(200, json={"message": {"content": bad}})
        good = json.dumps({"mappings": []})
        return httpx.Response(200, json={"message": {"content": good}})

    ctx = MappingContext(
        task=MappingTaskType.FS_TO_TB,
        source_items=[MappingItemSummary(id="fig_1", label=sanitized)],
        target_items=[MappingItemSummary(id="tb_1010", label="Cash")],
        allowed_ids=["fig_1", "tb_1010"],
    )
    assert "125,000" not in build_user_prompt(ctx)

    provider = OllamaProvider(client=httpx.Client(transport=httpx.MockTransport(handler)))
    provider.map(MappingTaskType.FS_TO_TB, ctx)
    assert len(seen_prompts) == 2
    assert "987654" not in seen_prompts[1]


def test_tb_description_column_does_not_match_cr_and_preserves_cell_coords(tmp_path: Path) -> None:
    tb_path = tmp_path / "tb.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append([None, None, None, None])  # blank row 1
    ws.append([None, "Account", "Description", "Balance"])  # header at row 2, col B
    ws.append([None, "1010", "Cash on hand", 5000])  # row 3, col B
    ws.append([None, "3010", "Common stock", -5000])  # row 4, col B
    wb.save(tb_path)

    _doc, accts = ingest_trial_balance(tb_path)
    assert len(accts) == 2
    assert accts[0].balance == Decimal("5000")
    assert accts[1].balance == Decimal("-5000")
    assert accts[0].source_location is not None
    assert accts[0].source_location.cell == "B3"

    # Malformed monetary text in TB MUST raise ValueError (never silently 0)
    bad_tb = tmp_path / "bad_tb.csv"
    bad_tb.write_text("Account,Description,Balance\n1010,Cash,NOT_A_NUMBER\n", encoding="utf-8")
    with pytest.raises(ValueError, match="Malformed monetary value"):
        ingest_trial_balance(bad_tb)


def test_aje_strict_status_parsing_and_mixed_status_rejection(tmp_path: Path) -> None:
    # Unposted / Draft / Pending / No MUST NOT be treated as posted
    aje_csv = tmp_path / "ajes.csv"
    aje_csv.write_text(
        "Entry,Posted,Account,Debit,Credit,Description\n"
        "AJE-1,Yes,1010,100,0,Posted wire\n"
        "AJE-1,Yes,1200,0,100,Posted wire\n"
        "AJE-2,No,6100,50,0,Unposted accrual\n"
        "AJE-2,No,2010,0,50,Unposted accrual\n"
        "AJE-3,Draft,6100,25,0,Draft accrual\n"
        "AJE-3,Draft,2010,0,25,Draft accrual\n",
        encoding="utf-8",
    )
    _doc, ajes = ingest_ajes(aje_csv)
    by_no = {a.entry_number: a.status for a in ajes}
    assert by_no == {
        "AJE-1": AJEStatus.POSTED,
        "AJE-2": AJEStatus.PROPOSED,
        "AJE-3": AJEStatus.PROPOSED,
    }

    # Conflicting statuses within the same entry number MUST raise ValueError
    mixed_csv = tmp_path / "mixed.csv"
    mixed_csv.write_text(
        "Entry,Status,Account,Debit,Credit\nAJE-9,posted,1010,100,0\nAJE-9,proposed,1200,0,100\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="conflicting statuses"):
        ingest_ajes(mixed_csv)


def test_uncached_xlsx_formula_raises_clear_error(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Balance Sheet"
    ws.append(["Line Item", "2025"])
    ws.append(["Cash", 100])
    ws.append(["Total Assets", "=B2"])
    path = tmp_path / "formula_fs.xlsx"
    wb.save(path)

    with pytest.raises(ValueError, match="Uncached Excel formula"):
        ingest_xlsx_fs(path)


def test_borderless_pdf_split_dollar_sign_and_statement_title_classification(
    tmp_path: Path,
) -> None:
    assert (
        classify_title("Consolidated Statements of Operations")[1] is StatementType.INCOME_STATEMENT
    )
    assert classify_title("Consolidated Statement of Income")[1] is StatementType.INCOME_STATEMENT
    assert classify_title("Statements of Earnings")[1] is StatementType.INCOME_STATEMENT

    pdf_path = tmp_path / "split_dollar.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Consolidated Balance Sheets (in thousands)")
    c.setFont("Helvetica-Bold", 10)
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Cash and cash equivalents")
    c.drawString(330, 700, "$")
    c.drawRightString(380, 700, "48,250")
    c.drawString(420, 700, "$")
    c.drawRightString(470, 700, "39,100")
    c.save()

    bundle = ingest_pdf_fs(pdf_path)
    assert len(bundle.figures) == 2
    assert bundle.figures[0].label == "Cash and cash equivalents"
    assert bundle.figures[0].value == Decimal("48250")
    assert bundle.figures[0].column is ColumnPeriod.CY
    assert bundle.figures[1].value == Decimal("39100")
    assert bundle.figures[1].column is ColumnPeriod.PY


def test_scanned_page_behind_text_cover_is_detected(tmp_path: Path) -> None:
    pdf_path = tmp_path / "cover_plus_scan.pdf"
    doc = pymupdf.open()
    p1 = doc.new_page(width=612, height=792)
    p1.insert_text((72, 100), "Annual Financial Statements - Cover Page 2025")
    p2 = doc.new_page(width=612, height=792)
    # Insert a raster image on page 2 with zero text layer
    pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 20, 20), 0)
    p2.insert_image(pymupdf.Rect(50, 50, 400, 400), pixmap=pix)
    doc.save(str(pdf_path))
    doc.close()

    with pytest.raises(ScannedPDFError, match="Scanned PDF not supported yet"):
        ingest_pdf_fs(pdf_path)


def test_excel_scales_thousands_correctly_no_1000x_overstatement(tmp_path: Path) -> None:
    run = TieOutRun.load(
        _SYNTH / "crestline_manufacturing" / "planted_errors" / "canonical_run.json"
    )
    run_tie_engine(run)
    out_xlsx = tmp_path / "crestline.xlsx"
    write_tieout_workbook(run, out_xlsx)

    wb = openpyxl.load_workbook(out_xlsx, data_only=True)
    # Rounding Differences!H2 should be -1 ($ in thousands), NOT -1000!
    rnd_ws = wb["Rounding Differences"]
    assert rnd_ws["H2"].value == -1
    # TB & AJEs Cash Pre-AJE balance should be 153 ($ in thousands), NOT 153000!
    tb_ws = wb["TB & AJEs"]
    assert tb_ws["D3"].value == 153
    assert tb_ws["F3"].value == 165


def test_same_as_does_not_sum_multiple_anchors_and_empty_mappings_emits_not_performed() -> None:
    loc = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    f40 = Figure(id="f40", value=Decimal("40"), label="A", source_location=loc)
    f60 = Figure(id="f60", value=Decimal("60"), label="B", source_location=loc)
    f100 = Figure(id="f100", value=Decimal("100"), label="C", source_location=loc)
    run = TieOutRun(
        run_id="r_same",
        documents=[
            Document(
                id="doc_draft",
                kind=DocumentKind.DRAFT_FS,
                file_name="d.pdf",
                file_path="d.pdf",
                file_format=FileFormat.PDF,
                sha256="a" * 64,
            )
        ],
        figures=[f40, f60, f100],
    )
    m = Mapping(
        id="m_sa",
        from_ids=["f40", "f60"],
        to_ids=["f100"],
        relation=MappingRelation.SAME_AS,
        confidence=0.95,
    )
    results = check_same_as(run, m, 1)
    assert all(r.status is CheckStatus.EXCEPTION for r in results)

    # Empty mappings on a run with figures must emit explicit Not performed for core check families
    checks = run_tie_engine(run)
    np_types = {c.check_type for c in checks if c.status is CheckStatus.NOT_PERFORMED}
    assert CheckType.FOOTING in np_types
    assert CheckType.BALANCE_SHEET_BALANCE in np_types
    assert CheckType.NET_INCOME_AGREEMENT in np_types


def test_review_import_checks_run_id_and_default_action_is_pending(tmp_path: Path) -> None:
    loc = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    run = TieOutRun(
        run_id="run_original",
        figures=[
            Figure(id="f1", value=Decimal("10"), label="A", source_location=loc),
            Figure(id="f2", value=Decimal("10"), label="B", source_location=loc),
        ],
        mappings=[
            Mapping(
                id="m1",
                from_ids=["f1"],
                to_ids=["f2"],
                relation=MappingRelation.SAME_AS,
                confidence=0.5,
                status="pending_review",  # type: ignore[arg-type]
            )
        ],
    )
    qpath = tmp_path / "queue.json"
    export_review_queue(run, qpath)
    data = json.loads(qpath.read_text(encoding="utf-8"))
    assert data["items"][0]["action"] == "pending"

    # Mismatched run_id MUST be rejected
    data["run_id"] = "run_someone_else"
    data["items"][0]["action"] = "accept"
    qpath.write_text(json.dumps(data), encoding="utf-8")
    with pytest.raises(ValueError, match="run_id"):
        import_review_decisions(run, qpath)

    # Invalid edited ID MUST be rejected
    with pytest.raises(ValueError, match="Unknown item ID"):
        apply_review_decision(run, "m1", "edit", from_ids=["nonexistent"], to_ids=["f2"])


def test_pipeline_and_pdf_markup_never_overwrite_client_draft(tmp_path: Path) -> None:
    src = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    colliding_draft = tmp_path / MARKED_PDF_FILENAME
    colliding_draft.write_bytes(src.read_bytes())

    class _EmptyProvider:
        provider_name = "mock"
        model_name = "m"
        is_local = True

        def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
            return MappingResponse(mappings=[])

    with pytest.raises(ValueError, match="collides with a client input file"):
        execute_run(draft_fs=colliding_draft, out_dir=tmp_path, provider=_EmptyProvider())

    run = TieOutRun(run_id="r_col")
    with pytest.raises(ValueError, match="never modifies client source files"):
        render_marked_pdf(run, colliding_draft, colliding_draft)


def test_web_ui_isolates_same_filename_uploads_and_blocks_evil_host(tmp_path: Path) -> None:
    class _EmptyProvider:
        provider_name = "mock"
        model_name = "m"
        is_local = True

        def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
            return MappingResponse(mappings=[])

    app = create_app(workspace_dir=tmp_path / "ws", provider_override=_EmptyProvider())
    client = TestClient(app, base_url="http://localhost")

    # DNS rebinding guard: evil Host header and default testserver Host MUST be rejected (HTTP 400)
    bad_host = client.get("/api/health", headers={"host": "evil.example.com"})
    assert bad_host.status_code == 400
    testserver_host = client.get("/api/health", headers={"host": "testserver"})
    assert testserver_host.status_code == 400
    # Offline hardening: CDN Swagger/ReDoc docs endpoints MUST be disabled (404)
    assert client.get("/docs").status_code == 404
    assert client.get("/redoc").status_code == 404

    # Uploading distinct Draft FS and PY FS files BOTH named "financials.pdf" must NOT collide
    base = _SYNTH / "apex_distribution" / "clean"
    draft_bytes = (base / "draft_fs.pdf").read_bytes()
    py_bytes = (base / "py_fs.pdf").read_bytes()
    assert draft_bytes != py_bytes

    resp = client.post(
        "/api/runs",
        files={
            "draft_fs": ("financials.pdf", draft_bytes, "application/pdf"),
            "py_fs": ("financials.pdf", py_bytes, "application/pdf"),
        },
    )
    assert resp.status_code == 200
    run_id = resp.json()["run_id"]
    saved_run = TieOutRun.load(tmp_path / "ws" / run_id / "run.json")
    draft_doc = saved_run.document_by_kind(DocumentKind.DRAFT_FS)
    py_doc = saved_run.document_by_kind(DocumentKind.PY_FS)
    assert draft_doc is not None and py_doc is not None
    assert draft_doc.sha256 != py_doc.sha256


def test_failed_mapping_task_never_fabricates_self_mapping() -> None:
    class _AlwaysFailProvider:
        provider_name = "ollama"
        model_name = "bad"
        is_local = True

        def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
            raise MappingValidationError("bad json")

    run = TieOutRun.load(_SYNTH / "apex_distribution" / "clean" / "canonical_run.json")
    mappings = run_ai_mapping(run, _AlwaysFailProvider())
    assert mappings == []
    draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
    assert draft_doc is not None
    assert draft_doc.metadata.get("failed_mapping_tasks")


def test_mapping_contexts_redact_money_from_embedded_labels() -> None:
    loc = SourceLocation(document_id="doc_draft", file_name="d.docx")
    run = TieOutRun(
        run_id="r_redact",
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
        figures=[
            Figure(
                id="f1",
                value=Decimal("500000"),
                label="Accounts receivable, net of allowance of $125,000 and $98,000",
                source_location=loc,
            )
        ],
    )
    ctxs = build_mapping_contexts(run)
    dumped = json.dumps([c.model_dump() for c in ctxs])
    assert "125,000" not in dumped
    assert "98,000" not in dumped


# ---------------------------------------------------------------------------
# Santa Round 2 targeted regression tests
# ---------------------------------------------------------------------------


def test_round2_policy_paragraph_m_does_not_trigger_millions_and_year_ending_period(
    tmp_path: Path,
) -> None:
    from tieout.ingest.numbers import classify_column_period, detect_unit
    from tieout.model import PresentationUnit

    assert detect_unit("(m) Property and equipment are stated at cost.") is PresentationUnit.DOLLARS
    assert detect_unit("Consolidated Balance Sheets ($M)") is PresentationUnit.MILLIONS
    headers = ["Year Ending December 31, 2025", "Year Ending December 31, 2024"]
    assert classify_column_period(headers[0], headers) is ColumnPeriod.CY
    assert classify_column_period(headers[1], headers) is ColumnPeriod.PY

    pdf_path = tmp_path / "policy_m.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    c.setFont("Helvetica", 10)
    c.drawString(50, 740, "(m) Property and equipment are stated at cost.")
    c.drawString(50, 720, "Balance Sheet")
    c.drawRightString(360, 700, "Year Ending Dec 31, 2025")
    c.drawRightString(540, 700, "Year Ending Dec 31, 2024")
    c.drawString(50, 680, "Total cash")
    c.drawRightString(360, 680, "1,000")
    c.drawRightString(540, 680, "900")
    c.save()

    bundle = ingest_pdf_fs(pdf_path)
    assert len(bundle.figures) == 2
    assert bundle.figures[0].unit is PresentationUnit.DOLLARS
    assert bundle.figures[0].value == Decimal("1000")
    assert bundle.figures[0].column is ColumnPeriod.CY
    assert bundle.figures[1].value == Decimal("900")
    assert bundle.figures[1].column is ColumnPeriod.PY


def test_round2_xlsx_exact_17_digit_decimal_and_tb_aje_uncached_formulas(tmp_path: Path) -> None:
    import zipfile

    from tieout.ingest.xlsx_ingest import _parse_excel_value

    with pytest.raises(TypeError, match="Float values are prohibited"):
        _parse_excel_value(0.1 + 0.2)

    # Exact 17-digit monetary XML value must NOT suffer IEEE-754 float rounding (.13 -> .12)
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Balance Sheet"
    ws.append(["Line Item", "2025"])
    ws.append(["Cash", 1])
    raw_path = tmp_path / "exact_17_raw.xlsx"
    wb.save(raw_path)

    exact_path = tmp_path / "exact_17.xlsx"
    with zipfile.ZipFile(raw_path, "r") as zin, zipfile.ZipFile(exact_path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml_txt = data.decode("utf-8").replace("<v>1</v>", "<v>123456789012345.13</v>", 1)
                data = xml_txt.encode("utf-8")
            zout.writestr(item, data)

    bundle, _pdf = ingest_xlsx_fs(exact_path)
    assert len(bundle.figures) == 1
    assert bundle.figures[0].value == Decimal("123456789012345.13")

    # Uncached formula in Trial Balance XLSX must raise ValueError (never silently 0)
    tb_wb = openpyxl.Workbook()
    tb_ws = tb_wb.active
    assert tb_ws is not None
    tb_ws.append(["Account", "Name", "Balance"])
    tb_ws.append(["1010", "Cash", "=500+500"])
    tb_ws.append(["3010", "Equity", "=-1000"])
    tb_path = tmp_path / "formula_tb.xlsx"
    tb_wb.save(tb_path)
    with pytest.raises(ValueError, match="Uncached Excel formula"):
        ingest_trial_balance(tb_path)

    # Uncached formula in AJE XLSX must raise ValueError (never silently 0)
    aje_wb = openpyxl.Workbook()
    aje_ws = aje_wb.active
    assert aje_ws is not None
    aje_ws.append(["Entry", "Status", "Account", "Debit", "Credit", "Description"])
    aje_ws.append(["AJE-1", "posted", "1010", "=100+25", 0, "Formula debit"])
    aje_ws.append(["AJE-1", "posted", "1200", 0, "=100+25", "Formula credit"])
    aje_path = tmp_path / "formula_aje.xlsx"
    aje_wb.save(aje_path)
    with pytest.raises(ValueError, match="Uncached Excel formula"):
        ingest_ajes(aje_path)


def test_round2_label_redaction_validation_retry_and_api_error_wrapping() -> None:
    from tieout.mapping import ProviderConfig, ProviderConnectionError
    from tieout.mapping.api_providers import AnthropicProvider, GeminiProvider, OpenAIProvider

    for raw_label, forbidden in [
        ("Revolving credit facility, 5 million limit", "5 million"),
        ("Reserve of 42 million dollars", "42 million"),
        ("1500k facility", "1500"),
        ("Bonus of 50 thousand", "50 thousand"),
        ("Deposits 45", "45"),
        ("Loan 1950", "1950"),
        ("Budget $58,000", "58,000"),
    ]:
        cleaned = sanitize_label_for_llm(raw_label)
        assert forbidden not in cleaned, f"{forbidden!r} leaked in {cleaned!r}"
    assert "Note 2" in sanitize_label_for_llm("Property and equipment, net (Note 2) - $50,000")

    # Validation rejects duplicate IDs in from_ids and self-referential py_closing_id
    ctx = MappingContext(
        task=MappingTaskType.TABLE_STRUCTURE,
        source_items=[
            MappingItemSummary(id="f_open", label="Opening"),
            MappingItemSummary(id="f_add", label="Additions"),
            MappingItemSummary(id="f_close", label="Closing"),
        ],
        target_items=[],
        allowed_ids=["f_open", "f_add", "f_close"],
    )
    dup_from = json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["f_open", "f_open"],
                    "to_ids": ["f_close"],
                    "relation": "footing",
                    "confidence": 0.95,
                    "rationale": "Duplicate component.",
                }
            ]
        }
    )
    with pytest.raises(MappingValidationError, match="duplicate IDs"):
        validate_mapping_response(dup_from, ctx)

    self_py_rf = json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["f_open", "f_add"],
                    "to_ids": ["f_close"],
                    "relation": "rollforward",
                    "confidence": 0.95,
                    "rationale": "Self PY closing.",
                    "py_closing_id": "f_open",
                }
            ]
        }
    )
    with pytest.raises(MappingValidationError, match="self-referential py_closing_id"):
        validate_mapping_response(self_py_rf, ctx)

    # OllamaProvider retries once on empty JSON envelope {}
    calls = 0

    def ollama_handler(request: httpx.Request) -> httpx.Response:
        nonlocal calls
        calls += 1
        if calls == 1:
            return httpx.Response(200, json={})
        return httpx.Response(200, json={"message": {"content": json.dumps({"mappings": []})}})

    ol = OllamaProvider(client=httpx.Client(transport=httpx.MockTransport(ollama_handler)))
    resp = ol.map(MappingTaskType.TABLE_STRUCTURE, ctx)
    assert resp.mappings == []
    assert calls == 2

    # External API providers wrap ConnectError & HTTPStatusError into ProviderConnectionError
    def fail_connect(request: httpx.Request) -> httpx.Response:
        raise httpx.ConnectError("connection refused", request=request)

    def fail_401(request: httpx.Request) -> httpx.Response:
        return httpx.Response(401, json={"error": "unauthorized"}, request=request)

    secret = "sk-super-secret-value-999"
    for prov_cls, cfg in [
        (GeminiProvider, ProviderConfig(provider="gemini", gemini_api_key=secret)),
        (AnthropicProvider, ProviderConfig(provider="anthropic", anthropic_api_key=secret)),
        (OpenAIProvider, ProviderConfig(provider="openai", openai_api_key=secret)),
    ]:
        p_conn = prov_cls(cfg, client=httpx.Client(transport=httpx.MockTransport(fail_connect)))
        with pytest.raises(ProviderConnectionError) as exc_conn:
            p_conn.map(MappingTaskType.TABLE_STRUCTURE, ctx)
        assert secret not in str(exc_conn.value)

        p_http = prov_cls(cfg, client=httpx.Client(transport=httpx.MockTransport(fail_401)))
        with pytest.raises(ProviderConnectionError) as exc_http:
            p_http.map(MappingTaskType.TABLE_STRUCTURE, ctx)
        assert "401" in str(exc_http.value)
        assert secret not in str(exc_http.value)


def test_round2_engine_aje_only_account_rollforward_order_py_same_doc_and_failed_tasks() -> None:
    from tieout.engine import check_footing, check_fs_to_tb, check_py_comparative, check_rollforward
    from tieout.model import AJE, AJELine, PresentationUnit, RunSettings, TBAccount

    loc_draft = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    f_fs = Figure(id="f_fs", value=Decimal("100"), label="New Reserve", source_location=loc_draft)
    f_open = Figure(
        id="f_open",
        value=Decimal("100"),
        label="PPE Opening",
        column=ColumnPeriod.OPENING,
        source_location=loc_draft,
    )
    f_add = Figure(
        id="f_add",
        value=Decimal("20"),
        label="PPE Additions",
        column=ColumnPeriod.MOVEMENT,
        source_location=loc_draft,
    )
    f_close = Figure(
        id="f_close",
        value=Decimal("120"),
        label="PPE Closing",
        column=ColumnPeriod.CLOSING,
        source_location=loc_draft,
    )
    run = TieOutRun(
        run_id="r_r2_eng",
        settings=RunSettings(unit=PresentationUnit.DOLLARS, tolerance=Decimal("1")),
        documents=[
            Document(
                id="doc_draft",
                kind=DocumentKind.DRAFT_FS,
                file_name="d.pdf",
                file_path="d.pdf",
                file_format=FileFormat.PDF,
                sha256="a" * 64,
                metadata={"failed_mapping_tasks": ["note_to_face"]},
            )
        ],
        figures=[f_fs, f_open, f_add, f_close],
        tb_accounts=[TBAccount(id="tb_1010", number="1010", name="Cash", balance=Decimal("-100"))],
        ajes=[
            AJE(
                id="aje_1",
                entry_number="AJE-1",
                status=AJEStatus.POSTED,
                lines=[
                    AJELine(account_number="9999", debit=Decimal("100"), credit=Decimal("0")),
                    AJELine(account_number="1010", debit=Decimal("0"), credit=Decimal("100")),
                ],
            )
        ],
    )

    # Check 4 resolves posted AJE-only account tb_9999
    m_aje_only = Mapping(
        id="m_aje_only",
        from_ids=["f_fs"],
        to_ids=["tb_9999"],
        relation=MappingRelation.FS_TO_TB,
        confidence=0.95,
    )
    res_tb = check_fs_to_tb(run, m_aje_only, "chk_tb_1")
    assert res_tb.status is CheckStatus.PASS

    # Human review edit accepts tb_9999 and validates signs keys
    run.mappings.append(
        Mapping(
            id="m_edit",
            from_ids=["f_fs"],
            to_ids=["tb_1010"],
            relation=MappingRelation.FS_TO_TB,
            confidence=0.5,
            status="pending_review",  # type: ignore[arg-type]
        )
    )
    apply_review_decision(
        run, "m_edit", "edit", from_ids=["f_fs"], to_ids=["tb_9999"], signs={"tb_9999": 1}
    )
    with pytest.raises(ValueError, match="not in edited mapping"):
        apply_review_decision(
            run, "m_edit", "edit", from_ids=["f_fs"], to_ids=["tb_9999"], signs={"tb_1010": -1}
        )

    # Check 10 roll-forward selects ColumnPeriod.OPENING regardless of from_ids order
    m_rf_reordered = Mapping(
        id="m_rf",
        from_ids=["f_add", "f_open"],
        to_ids=["f_close"],
        relation=MappingRelation.ROLLFORWARD,
        confidence=0.95,
        metadata={"py_closing_id": "f_open"},  # self-referential -> must be rejected
    )
    rf_results = check_rollforward(run, m_rf_reordered, 1)
    assert rf_results[0].status is CheckStatus.PASS
    assert rf_results[1].status is CheckStatus.NOT_PERFORMED
    assert "self-referential" in rf_results[1].reason.lower()

    # Check 5 PY comparative rejects comparing two figures from the same document
    m_py_bad = Mapping(
        id="m_py_bad",
        from_ids=["f_open"],
        to_ids=["f_close"],
        relation=MappingRelation.PY_COMPARATIVE,
        confidence=0.95,
    )
    py_res = check_py_comparative(run, m_py_bad, "chk_py_1")
    assert py_res.status is CheckStatus.NOT_PERFORMED

    # Check 1 footing rejects duplicate component IDs
    m_dup_foot = Mapping(
        id="m_dup",
        from_ids=["f_open", "f_open"],
        to_ids=["f_close"],
        relation=MappingRelation.FOOTING,
        confidence=0.95,
    )
    assert check_footing(run, m_dup_foot, "chk_foot_1").status is CheckStatus.NOT_PERFORMED

    # Runner surfaces ALL 12 mapping families + failed_mapping_tasks + missing AJE when TB absent
    from tieout.model import Note

    run_draft_only = TieOutRun(
        run_id="r_draft_only",
        documents=[run.documents[0]],
        notes=[Note(id="note_1", document_id="doc_draft", number="1", title="Receivables")],
        figures=[f_fs],
    )
    checks = run_tie_engine(run_draft_only)
    np_by_type = {c.check_type for c in checks if c.status is CheckStatus.NOT_PERFORMED}
    for expected_ct in (
        CheckType.FOOTING,
        CheckType.CROSS_CAST,
        CheckType.NOTE_TO_FACE,
        CheckType.ROLLFORWARD,
        CheckType.DEPRECIATION_AGREEMENT,
        CheckType.RETAINED_EARNINGS,
        CheckType.SAME_AS,
        CheckType.TB_INTEGRITY,
    ):
        assert expected_ct in np_by_type
    assert any(
        c.check_type is CheckType.TB_INTEGRITY and "AJEs not provided" in c.reason for c in checks
    )
    assert any(
        c.check_type is CheckType.NOTE_TO_FACE and "mapping task" in c.reason.lower()
        for c in checks
    )


def test_round2_duplicate_tb_rows_dense_pdf_no_overlap_and_collision_guards(
    tmp_path: Path,
) -> None:
    from tieout.model import CheckResult, PresentationUnit, RunSettings, TBAccount

    # Duplicate TB rows aggregate cleanly in both ingest_trial_balance and excel_writer
    tb_csv = tmp_path / "dup_tb.csv"
    tb_csv.write_text(
        "Account,Name,Balance\n1010,Cash Operating,400\n1010,Cash Savings,600\n3010,Equity,-1000\n",
        encoding="utf-8",
    )
    _doc, accts = ingest_trial_balance(tb_csv)
    assert len(accts) == 2
    by_no = {a.number: a.balance for a in accts}
    assert by_no["1010"] == Decimal("1000")

    # Even if a TieOutRun manually contains duplicate TBAccount entries, excel_writer sums them
    run_dup = TieOutRun(
        run_id="r_dup_xl",
        settings=RunSettings(unit=PresentationUnit.DOLLARS, tolerance=Decimal("1")),
        tb_accounts=[
            TBAccount(id="tb_1010_a", number="1010", name="Cash A", balance=Decimal("400")),
            TBAccount(id="tb_1010_b", number="1010", name="Cash B", balance=Decimal("600")),
        ],
    )
    xl_path = tmp_path / "dup_tb.xlsx"
    write_tieout_workbook(run_dup, xl_path)
    wb = openpyxl.load_workbook(xl_path, data_only=True)
    ws = wb["TB & AJEs"]
    assert ws["D3"].value == 1000
    assert ws["E3"].value == 0  # NO phantom posted adjustment!
    assert ws["F3"].value == 1000

    # Policy stored_inputs collision guard & render_marked_pdf all-document guard
    src = _SYNTH / "apex_distribution" / "clean" / "draft_fs.pdf"
    stored_dir = tmp_path / "out_col" / "stored_inputs"
    stored_dir.mkdir(parents=True)
    colliding_draft = stored_dir / "policies.pdf"
    colliding_draft.write_bytes(src.read_bytes())
    policy_src = tmp_path / "policies.pdf"
    policy_src.write_bytes(src.read_bytes())

    class _EmptyProv:
        provider_name = "mock"
        model_name = "m"
        is_local = True

        def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
            return MappingResponse(mappings=[])

    with pytest.raises(ValueError, match="collides with a client input file"):
        execute_run(
            draft_fs=colliding_draft,
            policies=policy_src,
            out_dir=tmp_path / "out_col",
            provider=_EmptyProv(),
        )

    # render_marked_pdf refuses overwriting any client doc path even if source_pdf_path differs
    orig_draft = tmp_path / "orig_draft.pdf"
    orig_draft.write_bytes(src.read_bytes())
    temp_base = tmp_path / "temp_base.pdf"
    temp_base.write_bytes(src.read_bytes())
    run_guard = TieOutRun(
        run_id="r_pdf_guard",
        documents=[
            Document(
                id="doc_draft",
                kind=DocumentKind.DRAFT_FS,
                file_name="orig_draft.pdf",
                file_path=str(orig_draft),
                file_format=FileFormat.PDF,
                sha256="a" * 64,
            )
        ],
    )
    with pytest.raises(ValueError, match="never modifies client source files"):
        render_marked_pdf(run_guard, temp_base, orig_draft)

    # Dense bottom-of-page 4-column PDF has ZERO overlapping badges or annotation icons
    dense_pdf = tmp_path / "dense_bottom.pdf"
    c = canvas.Canvas(str(dense_pdf), pagesize=LETTER)
    c.setFont("Helvetica", 9)
    for row_idx in range(3):
        y = 32 - row_idx * 10
        c.drawString(50, y, f"Row {row_idx}")
        for col_idx in range(4):
            c.drawRightString(320 + col_idx * 65, y, str((row_idx + 1) * 100 + col_idx))
    c.save()

    bundle = ingest_pdf_fs(dense_pdf)
    run_dense = TieOutRun(
        run_id="r_dense",
        documents=[bundle.document],
        figures=bundle.figures,
        checks=[
            CheckResult(
                id=f"c_{i}",
                check_type=CheckType.FOOTING,
                status=CheckStatus.EXCEPTION,
                tickmark_code="!",
                description=f"Check {i}",
                expected=Decimal("100"),
                actual=Decimal("90"),
                difference=Decimal("-10"),
                figure_ids=[f.id],
                reason="Dense test exception",
            )
            for i, f in enumerate(bundle.figures)
        ],
    )
    out_dense = tmp_path / "dense_marked.pdf"
    render_marked_pdf(run_dense, dense_pdf, out_dense)
    pdoc = pymupdf.open(str(out_dense))
    try:
        page = pdoc[1]
        annot_rects = [a.rect for a in (page.annots() or [])]
        assert len(annot_rects) == len(bundle.figures)
        for i in range(len(annot_rects)):
            for j in range(i + 1, len(annot_rects)):
                assert not annot_rects[i].intersects(annot_rects[j])
    finally:
        pdoc.close()


def test_round2_web_ui_policy_path_persists_and_thousands_default_tolerance(tmp_path: Path) -> None:
    class _EmptyProv:
        provider_name = "mock"
        model_name = "m"
        is_local = True

        def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
            return MappingResponse(mappings=[])

    app = create_app(workspace_dir=tmp_path / "ws", provider_override=_EmptyProv())
    client = TestClient(app, base_url="http://localhost")
    base = _SYNTH / "crestline_manufacturing" / "clean"
    resp = client.post(
        "/api/runs",
        files={
            "draft_fs": ("draft_fs.pdf", (base / "draft_fs.pdf").read_bytes(), "application/pdf"),
            "policies": ("policies.pdf", (base / "py_fs.pdf").read_bytes(), "application/pdf"),
        },
        data={"unit": "thousands", "tolerance": ""},
    )
    assert resp.status_code == 200, resp.text
    payload = resp.json()
    run_id = payload["run_id"]
    assert "warnings" in payload
    saved = TieOutRun.load(tmp_path / "ws" / run_id / "run.json")
    # Blank tolerance with unit=thousands MUST default to $1,000
    assert saved.settings.tolerance == Decimal("1000")
    # Stored policy path recorded in run.json MUST exist on disk
    pol_doc = saved.document_by_kind(DocumentKind.ACCOUNTING_POLICIES)
    assert pol_doc is not None
    assert Path(pol_doc.file_path).exists()


def test_round2_cli_review_defaults_skip_and_preserves_prior_decisions_on_invalid_edit(
    tmp_path: Path,
) -> None:
    from typer.testing import CliRunner

    from tieout.cli import app as cli_app
    from tieout.model import MappingStatus

    loc = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    run = TieOutRun(
        run_id="r_cli_rev",
        figures=[
            Figure(id="f1", value=Decimal("100"), label="Cash", source_location=loc),
            Figure(id="f2", value=Decimal("100"), label="Cash B", source_location=loc),
        ],
        mappings=[
            Mapping(
                id="m1",
                from_ids=["f1"],
                to_ids=["f2"],
                relation=MappingRelation.SAME_AS,
                confidence=0.2,
                status=MappingStatus.PENDING_REVIEW,
            ),
            Mapping(
                id="m2",
                from_ids=["f1"],
                to_ids=["f2"],
                relation=MappingRelation.SAME_AS,
                confidence=0.2,
                status=MappingStatus.PENDING_REVIEW,
            ),
        ],
    )
    run_path = tmp_path / "run.json"
    run.save(run_path)

    runner = CliRunner()
    # Blank Enter skips both (does NOT silently accept!)
    res_skip = runner.invoke(cli_app, ["review", str(tmp_path)], input="\n\n")
    assert res_skip.exit_code == 0, res_skip.output
    reloaded = TieOutRun.load(run_path)
    assert all(m.status is MappingStatus.PENDING_REVIEW for m in reloaded.mappings)

    # Reject m1, mistype edit ID on m2, then skip m2 -> m1 rejection is preserved cleanly
    res_edit = runner.invoke(
        cli_app,
        ["review", str(tmp_path)],
        input="r\ne\nbad_id\nf2\n\ns\n",
    )
    assert res_edit.exit_code == 0, res_edit.output
    reloaded2 = TieOutRun.load(run_path)
    assert reloaded2.mappings[0].status is MappingStatus.REJECTED
    assert reloaded2.mappings[1].status is MappingStatus.PENDING_REVIEW


# ---------------------------------------------------------------------------
# Santa Round 3 targeted regression tests
# ---------------------------------------------------------------------------


def test_round3_label_redaction_currency_scale_attached_and_note_payable() -> None:
    exact_cases = [
        ("Term loan facility of 12bn", "Term loan facility of [AMOUNT]"),
        ("Revolver EUR500000", "Revolver [AMOUNT]"),
        ("Bridge loan 1500000USD", "Bridge loan [AMOUNT]"),
        ("Senior notes 2.5mm tranche", "Senior notes [AMOUNT] tranche"),
        ("Facility 1,500,000USD", "Facility [AMOUNT]"),
        ("Note 5000000 payable", "Note [AMOUNT] payable"),
        ("Note 12,500 payable", "Note [AMOUNT] payable"),
        ("Note 2.5M payable", "Note [AMOUNT] payable"),
        ("Note 50 million", "Note [AMOUNT]"),
        ("Note 15000", "Note [AMOUNT]"),
        ("Note 2M payable", "Note [AMOUNT] payable"),
    ]
    for raw, expected in exact_cases:
        cleaned = sanitize_label_for_llm(raw)
        assert cleaned == expected, f"Got {cleaned!r}, expected {expected!r} for {raw!r}"
        assert not any(ch.isdigit() for ch in cleaned), f"Digit leaked in {cleaned!r}"

    # With keep_years=True, currency-prefixed years MUST still be redacted
    assert sanitize_label_for_llm("$2025", keep_years=True) == "[AMOUNT]"
    assert sanitize_label_for_llm("EUR 1999", keep_years=True) == "[AMOUNT]"
    assert sanitize_label_for_llm("December 31, 2025", keep_years=True) == "December [AMOUNT], 2025"

    assert (
        sanitize_label_for_llm("Property and equipment, net (Note 2) - EUR500000")
        == "Property and equipment, net (Note 2) - [AMOUNT]"
    )
    assert (
        sanitize_label_for_llm("Commitments (Note 12A) up to 2.5mm")
        == "Commitments (Note 12A) up to [AMOUNT]"
    )


def test_round4_opus_fixes_aje_booked_pdf_due_year_rollforward_and_review_import(
    tmp_path: Path,
) -> None:
    from typer.testing import CliRunner

    from tieout.cli import app as cli_app
    from tieout.engine import check_retained_earnings, check_rollforward
    from tieout.ingest.numbers import classify_column_period, detect_unit
    from tieout.model import MappingStatus, PresentationUnit

    # 1. detect_unit variants + January 10 != OPENING
    for txt in ("(thousands)", "('000)", "(000's omitted)"):
        assert detect_unit(txt) is PresentationUnit.THOUSANDS
    assert (
        classify_column_period("January 10, 2025", ["January 10, 2025", "December 31, 2024"])
        is ColumnPeriod.CY
    )
    assert (
        classify_column_period("January 1, 2025", ["January 1, 2025", "December 31, 2025"])
        is ColumnPeriod.OPENING
    )

    # 2. 'Booked?' with 'Waived'/'Rejected'/'Not booked' -> PROPOSED; unknown 'Maybe' -> raises!
    booked_csv = tmp_path / "booked_aje.csv"
    booked_csv.write_text(
        "Entry,Reversing?,Booked?,Account,Debit,Credit\n"
        "AJE-1,Y,No,1010,500,0\n"
        "AJE-1,Y,No,2010,0,500\n"
        "AJE-2,N,Waived,1010,100,0\n"
        "AJE-2,N,Waived,2010,0,100\n"
        "AJE-3,N,Not booked,1010,200,0\n"
        "AJE-3,N,Not booked,2010,0,200\n",
        encoding="utf-8",
    )
    _doc_b, ajes_b = ingest_ajes(booked_csv)
    assert [a.status for a in ajes_b] == [AJEStatus.PROPOSED] * 3

    unknown_aje = tmp_path / "unknown_aje.csv"
    unknown_aje.write_text(
        "Entry,Approval,Account,Debit,Credit\n"
        "AJE-1,Posted,1010,100,0\n"
        "AJE-1,Posted,2010,0,100\n"
        "AJE-2,Maybe,1010,50,0\n"
        "AJE-2,Maybe,2010,0,50\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="Unrecognized AJE status"):
        ingest_ajes(unknown_aje)

    # AJE with blank entry + blank account + non-zero amount MUST raise ValueError
    blank_cont_aje = tmp_path / "blank_cont_aje.csv"
    blank_cont_aje.write_text(
        "Entry,Status,Account,Debit,Credit,Description\n"
        "AJE-1,posted,1010,100,0,Cash\n"
        ",,,,500,Rent expense missing acct\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="missing an account number"):
        ingest_ajes(blank_cont_aje)

    # AJE with entry number but blank account number MUST raise ValueError
    no_acct_aje = tmp_path / "no_acct_aje.csv"
    no_acct_aje.write_text(
        "Entry,Status,Account,Debit,Credit\nAJE-1,posted,,100,0\n", encoding="utf-8"
    )
    with pytest.raises(ValueError, match="missing an account number"):
        ingest_ajes(no_acct_aje)

    # 3. Borderless PDF: 'Senior notes due 2030  45  50' MUST NOT become a year header!
    pdf_due = tmp_path / "due_2030.pdf"
    c = canvas.Canvas(str(pdf_due), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Balance Sheet (in thousands)")
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Senior notes due 2030")
    c.drawRightString(380, 700, "45")
    c.drawRightString(470, 700, "50")
    c.drawString(50, 680, "Accounts payable")
    c.drawRightString(380, 680, "300")
    c.drawRightString(470, 680, "280")
    c.drawString(50, 660, "Term loan due 2028")
    c.drawRightString(380, 660, "-")
    c.drawRightString(470, 660, "-")
    c.save()
    b_due = ingest_pdf_fs(pdf_due)
    assert len(b_due.figures) == 6
    notes_figs = [f for f in b_due.figures if "senior notes due 2030" in f.label.lower()]
    assert [(f.value, f.column) for f in notes_figs] == [
        (Decimal("45"), ColumnPeriod.CY),
        (Decimal("50"), ColumnPeriod.PY),
    ]

    # 4. Borderless PPE roll-forward header preserves ALL 4 columns + January 1, 2025 = OPENING
    pdf_rf = tmp_path / "borderless_rf.pdf"
    c2 = canvas.Canvas(str(pdf_rf), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 11)
    c2.drawString(50, 740, "Note 2 - Property and Equipment")
    c2.setFont("Helvetica-Bold", 9)
    c2.drawRightString(270, 720, "January 1, 2025")
    c2.drawRightString(355, 720, "Additions")
    c2.drawRightString(435, 720, "Disposals")
    c2.drawRightString(545, 720, "December 31, 2025")
    c2.setFont("Helvetica", 9)
    c2.drawString(50, 700, "Buildings")
    c2.drawRightString(270, 700, "1,000")
    c2.drawRightString(355, 700, "200")
    c2.drawRightString(435, 700, "(100)")
    c2.drawRightString(545, 700, "1,100")
    c2.save()
    b_rf = ingest_pdf_fs(pdf_rf)
    assert len(b_rf.figures) == 4
    assert [(f.value, f.column) for f in b_rf.figures] == [
        (Decimal("1000"), ColumnPeriod.OPENING),
        (Decimal("200"), ColumnPeriod.MOVEMENT),
        (Decimal("-100"), ColumnPeriod.MOVEMENT),
        (Decimal("1100"), ColumnPeriod.CY),
    ]

    # 5. Roll-forward with shared dated column header ('December 31, 2025') is order-independent
    loc_d = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    loc_py = SourceLocation(document_id="doc_py", file_name="py.pdf")
    f0 = Figure(
        id="rf_open",
        value=Decimal("1000"),
        label="Balance, December 31, 2024",
        column=ColumnPeriod.CY,
        column_header="December 31, 2025",
        source_location=loc_d,
    )
    f1 = Figure(
        id="rf_purch",
        value=Decimal("200"),
        label="Purchases",
        column=ColumnPeriod.CY,
        column_header="December 31, 2025",
        source_location=loc_d,
    )
    f2 = Figure(
        id="rf_pay",
        value=Decimal("-50"),
        label="Payments",
        column=ColumnPeriod.CY,
        column_header="December 31, 2025",
        source_location=loc_d,
    )
    f_end = Figure(
        id="rf_end",
        value=Decimal("1150"),
        label="Balance, December 31, 2025",
        column=ColumnPeriod.CY,
        column_header="December 31, 2025",
        source_location=loc_d,
    )
    f_py = Figure(id="py_close", value=Decimal("1000"), label="Balance", source_location=loc_py)
    run_rf = TieOutRun(run_id="r_rf_shared", figures=[f0, f1, f2, f_end, f_py])
    for order in (
        ["rf_open", "rf_purch", "rf_pay"],
        ["rf_purch", "rf_open", "rf_pay"],
        ["rf_pay", "rf_purch", "rf_open"],
    ):
        m = Mapping(
            id="m_rf_ord",
            from_ids=order,
            to_ids=["rf_end"],
            relation=MappingRelation.ROLLFORWARD,
            confidence=0.95,
            metadata={"py_closing_id": "py_close"},
        )
        res = check_rollforward(run_rf, m, 1)
        assert all(r.status is CheckStatus.PASS for r in res), f"Failed for order {order}: {res}"

    # Duplicate IDs in retained earnings check MUST be rejected
    m_re_dup = Mapping(
        id="m_re_dup",
        from_ids=["rf_open", "rf_purch", "rf_purch"],
        to_ids=["rf_end"],
        relation=MappingRelation.RETAINED_EARNINGS,
        confidence=0.95,
    )
    assert check_retained_earnings(run_rf, m_re_dup, "CHK-RE").status is CheckStatus.NOT_PERFORMED

    # 6. CLI `tieout review --import-file` gives clean exit=1 (no uncaught KeyError/AttributeError)
    run_dir = tmp_path / "cli_imp"
    run_dir.mkdir()
    run_imp = TieOutRun(
        run_id="run_imp_1",
        figures=[f0, f1],
        mappings=[
            Mapping(
                id="m_1",
                from_ids=["rf_open"],
                to_ids=["rf_purch"],
                relation=MappingRelation.SAME_AS,
                confidence=0.4,
                status=MappingStatus.PENDING_REVIEW,
            )
        ],
    )
    run_imp.save(run_dir / "run.json")
    runner = CliRunner()
    bad_payloads: list[object] = [
        {"run_id": "run_imp_1", "items": [{"mapping_id": "map_999", "action": "accept"}]},
        {"run_id": "run_imp_1", "items": [{"action": "accept"}]},
        {
            "run_id": "run_imp_1",
            "items": [{"mapping_id": "m_1", "action": "edit", "signs": ["bad"]}],
        },
        [{"mapping_id": "m_1", "action": "accept"}],
        {"run_id": "run_imp_1", "items": [{"mapping_id": "m_1", "action": "aprove"}]},
        {
            "run_id": "run_imp_1",
            "items": [{"mapping_id": "m_1", "action": "accept", "from_ids": ["rf_purch"]}],
        },
    ]
    for i, bad in enumerate(bad_payloads):
        p = tmp_path / f"bad_imp_{i}.json"
        p.write_text(json.dumps(bad), encoding="utf-8")
        res = runner.invoke(cli_app, ["review", str(run_dir), "--import-file", str(p)])
        assert res.exit_code == 1
        assert res.exception is None or isinstance(res.exception, SystemExit)
        assert "Error:" in res.output


def test_round5_opus2_cached_empty_formula_subtitles_maturity_plan_year_and_rationale_type(
    tmp_path: Path,
) -> None:
    import zipfile

    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, TableStyle
    from reportlab.platypus import Table as RLTable
    from typer.testing import CliRunner

    from tieout.cli import app as cli_app
    from tieout.engine import check_depreciation_agreement, check_rollforward
    from tieout.model import MappingStatus

    # 1. Residual redaction checks
    assert sanitize_label_for_llm("Note 60 dollars") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 45 USD") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 90 thousands") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("1950 million", keep_years=True) == "[AMOUNT]"

    # 2. Cached empty-string formula (<c t="str"><f>...</f><v/></c>) MUST be accepted
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Balance Sheet"
    ws.append(["Line Item", "2025"])
    ws.append(["Cash", 100])
    ws.append(["Note", "x"])
    raw_xl = tmp_path / "cached_str_raw.xlsx"
    wb.save(raw_xl)
    cached_xl = tmp_path / "cached_str.xlsx"
    with zipfile.ZipFile(raw_xl, "r") as zin, zipfile.ZipFile(cached_xl, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml_s = data.decode("utf-8").replace(
                    '<c r="B3" t="inlineStr"><is><t>x</t></is></c>',
                    '<c r="B3" t="str"><f>IF(TRUE,"","")</f><v/></c>',
                )
                data = xml_s.encode("utf-8")
            zout.writestr(item, data)
    b_xl, _pdf = ingest_xlsx_fs(cached_xl)
    assert len(b_xl.figures) == 1 and b_xl.figures[0].value == Decimal("100")

    # 3. Ruled PDF subtitles '(thousands)', "('000)", 'December 31, 2025 and 2024' skipped cleanly
    for sub_text in ("(thousands)", "('000)", "(000's omitted)", "December 31, 2025 and 2024"):
        pdf_p = tmp_path / f"sub_{abs(hash(sub_text))}.pdf"
        doc = SimpleDocTemplate(str(pdf_p), pagesize=LETTER)
        styles = getSampleStyleSheet()
        t1 = RLTable([["Line Item", "2025", "2024"], ["Cash", "100", "90"]])
        t1.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, (0, 0, 0))]))
        t2 = RLTable([["Line Item", "2025", "2024"], ["Revenue", "500", "450"]])
        t2.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, (0, 0, 0))]))
        doc.build(
            [
                Paragraph("Balance Sheet", styles["Heading2"]),
                Paragraph(sub_text, styles["Normal"]),
                t1,
                Paragraph("Note 5 - Revenue", styles["Heading2"]),
                Paragraph(sub_text, styles["Normal"]),
                t2,
            ]
        )
        b_sub = ingest_pdf_fs(pdf_p)
        assert any(s.statement_type is StatementType.BALANCE_SHEET for s in b_sub.statements)
        assert len(b_sub.notes) == 1 and b_sub.notes[0].number == "5"

    # 4. Borderless 'Note  2025  2024' header & debt maturity rows '2026 100', '2027 200'
    pdf_mat = tmp_path / "note_hdr_and_maturity.pdf"
    c = canvas.Canvas(str(pdf_mat), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Balance Sheet")
    c.drawRightString(260, 720, "Note")
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Cash")
    c.drawRightString(380, 700, "100")
    c.drawRightString(470, 700, "90")
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 640, "Note 3 - Debt Maturities")
    c.drawRightString(380, 620, "2025")
    c.setFont("Helvetica", 10)
    c.drawString(50, 600, "2026")
    c.drawRightString(380, 600, "100")
    c.drawString(50, 580, "2027")
    c.drawRightString(380, 580, "200")
    c.save()
    b_mat = ingest_pdf_fs(pdf_mat)
    assert any(s.statement_type is StatementType.BALANCE_SHEET for s in b_mat.statements)
    mat_labels = {f.label: f.value for f in b_mat.figures}
    assert mat_labels.get("2026") == Decimal("100")
    assert mat_labels.get("2027") == Decimal("200")

    # 5. Roll-forward picks 'Balance, December 31, 2024' over 'Stock compensation - 2019 Plan'
    loc_d = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    loc_py = SourceLocation(document_id="doc_py", file_name="py.pdf")
    f_bal = Figure(
        id="eq_open",
        value=Decimal("1000"),
        label="Balance, December 31, 2024",
        column=ColumnPeriod.CY,
        column_header="Total Equity",
        source_location=loc_d,
    )
    f_sbc = Figure(
        id="eq_sbc",
        value=Decimal("200"),
        label="Stock compensation - 2019 Plan",
        column=ColumnPeriod.CY,
        column_header="Total Equity",
        source_location=loc_d,
    )
    f_ni = Figure(
        id="eq_ni",
        value=Decimal("50"),
        label="Net income",
        column=ColumnPeriod.CY,
        column_header="Total Equity",
        source_location=loc_d,
    )
    f_end = Figure(
        id="eq_end",
        value=Decimal("1250"),
        label="Balance, December 31, 2025",
        column=ColumnPeriod.CY,
        column_header="Total Equity",
        source_location=loc_d,
    )
    f_py = Figure(id="py_eq", value=Decimal("1000"), label="Total Equity", source_location=loc_py)
    run_eq = TieOutRun(run_id="r_eq_plan", figures=[f_bal, f_sbc, f_ni, f_end, f_py])
    for order in (["eq_open", "eq_sbc", "eq_ni"], ["eq_sbc", "eq_ni", "eq_open"]):
        m = Mapping(
            id="m_eq",
            from_ids=order,
            to_ids=["eq_end"],
            relation=MappingRelation.ROLLFORWARD,
            confidence=0.95,
            metadata={"py_closing_id": "py_eq"},
        )
        assert all(r.status is CheckStatus.PASS for r in check_rollforward(run_eq, m, 1))

    # Duplicate IDs rejected in pairwise equality (depreciation_agreement)
    m_dep_dup = Mapping(
        id="m_dep_dup",
        from_ids=["eq_sbc", "eq_sbc"],
        to_ids=["eq_end"],
        relation=MappingRelation.DEPRECIATION_AGREEMENT,
        confidence=0.95,
    )
    assert check_depreciation_agreement(run_eq, m_dep_dup, 1)[0].status is CheckStatus.NOT_PERFORMED

    # Zero draft figures + PY figures MUST still surface note_to_face/rollforward/depreciation
    run_py_only = TieOutRun(
        run_id="r_py_only",
        documents=[
            Document(
                id="doc_draft",
                kind=DocumentKind.DRAFT_FS,
                file_name="empty.pdf",
                file_path="empty.pdf",
                file_format=FileFormat.PDF,
                sha256="a" * 64,
            ),
            Document(
                id="doc_py",
                kind=DocumentKind.PY_FS,
                file_name="py.pdf",
                file_path="py.pdf",
                file_format=FileFormat.PDF,
                sha256="b" * 64,
            ),
        ],
        figures=[f_py],
    )
    py_only_checks = run_tie_engine(run_py_only)
    np_types = {c.check_type for c in py_only_checks if c.status is CheckStatus.NOT_PERFORMED}
    assert {
        CheckType.NOTE_TO_FACE,
        CheckType.ROLLFORWARD,
        CheckType.DEPRECIATION_AGREEMENT,
    }.issubset(np_types)

    # 6. Non-string rationale & changed signs under accept fail cleanly without corrupting run.json
    rdir = tmp_path / "rev_safe"
    rdir.mkdir()
    run_s = TieOutRun(
        run_id="run_safe_1",
        figures=[f_bal, f_end],
        mappings=[
            Mapping(
                id="m1",
                from_ids=["eq_open"],
                to_ids=["eq_end"],
                relation=MappingRelation.SAME_AS,
                confidence=0.4,
                status=MappingStatus.PENDING_REVIEW,
            )
        ],
    )
    run_s.save(rdir / "run.json")
    runner = CliRunner()
    for bad_item in (
        {"mapping_id": "m1", "action": "accept", "rationale": 5},
        {"mapping_id": "m1", "action": "accept", "signs": {"eq_end": -1}},
    ):
        fp = tmp_path / f"bad_rev_{abs(hash(json.dumps(bad_item)))}.json"
        fp.write_text(json.dumps({"run_id": "run_safe_1", "items": [bad_item]}), encoding="utf-8")
        res = runner.invoke(cli_app, ["review", str(rdir), "--import-file", str(fp)])
        assert res.exit_code == 1
        assert "Error:" in res.output
    # run.json MUST still load cleanly!
    assert TieOutRun.load(rdir / "run.json").mappings[0].status is MappingStatus.PENDING_REVIEW


def test_round6_opus3_inverted_aje_nested_xlsx_pdf_prose_subtotals_rollforward_and_web_rerun(
    tmp_path: Path,
) -> None:
    from itertools import permutations

    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, TableStyle
    from reportlab.platypus import Table as RLTable

    from tieout.engine import check_rollforward

    # 1. Inverted-polarity AJE headers ('Not Posted', 'Proposed?', 'Unposted?', 'Waived?')
    for hdr in ("Not Posted", "Not booked", "Proposed?", "Unposted?", "Waived?", "Rejected"):
        p = tmp_path / f"inv_{abs(hash(hdr))}.csv"
        p.write_text(
            f"Entry,{hdr},Account,Debit,Credit\n"
            "AJE-1,Y,1010,100,0\n"
            "AJE-1,Y,2010,0,100\n"
            "AJE-2,N,1010,50,0\n"
            "AJE-2,N,2010,0,50\n",
            encoding="utf-8",
        )
        _doc, ajes = ingest_ajes(p)
        by_no = {a.entry_number: a.status for a in ajes}
        assert by_no == {"AJE-1": AJEStatus.PROPOSED, "AJE-2": AJEStatus.POSTED}, hdr

    # Dual conflicting status columns ('Posted?' + 'Approval') MUST raise ValueError
    dual_aje = tmp_path / "dual_status.csv"
    dual_aje.write_text(
        "Entry,Posted?,Approval,Account,Debit,Credit\n"
        "AJE-1,Y,Rejected,1010,100,0\n"
        "AJE-1,Y,Rejected,2010,0,100\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="Ambiguous AJE status columns"):
        ingest_ajes(dual_aje)

    # Unrecognized values in 'Outcome' column ('Void') MUST raise ValueError (not default POSTED)
    outcome_aje = tmp_path / "outcome_void.csv"
    outcome_aje.write_text(
        "Entry,Outcome,Account,Debit,Credit\nAJE-1,Void,1010,100,0\nAJE-1,Void,2010,0,100\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="Unrecognized AJE status"):
        ingest_ajes(outcome_aje)

    # 2. Nested QuickBooks-style XLSX (section in Col A, line items in Col B, values in Col C/D)
    qb_wb = openpyxl.Workbook()
    qb_ws = qb_wb.active
    assert qb_ws is not None
    qb_ws.title = "Balance Sheet"
    qb_ws.append(["", "", "2025", "2024"])
    qb_ws.append(["Assets", None, None, None])
    qb_ws.append([None, "Cash", 100, 90])
    qb_ws.append([None, "Receivables", 200, 180])
    qb_ws.append(["Total assets", None, 300, 270])
    qb_path = tmp_path / "quickbooks_nested.xlsx"
    qb_wb.save(qb_path)
    qb_bundle, _pdf = ingest_xlsx_fs(qb_path)
    qb_labels = {f.label for f in qb_bundle.figures}
    assert {"Cash", "Receivables", "Total assets"} == qb_labels
    assert len(qb_bundle.figures) == 6

    # 3. Borderless PDF: prose date, 'At Dec 31', 'In thousands 2025 2024', & unlabelled subtotal
    pdf_edge = tmp_path / "pdf_edges.pdf"
    c = canvas.Canvas(str(pdf_edge), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 750, "Balance Sheet")
    c.setFont("Helvetica", 9)
    c.drawString(50, 735, "At December 31, 2025 and 2024")
    c.drawString(50, 720, "The Company adopted the standard on January 1, 2023")
    c.setFont("Helvetica-Bold", 10)
    c.drawString(50, 700, "In thousands")
    c.drawRightString(380, 700, "2025")
    c.drawRightString(470, 700, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 680, "Cash")
    c.drawRightString(380, 680, "100")
    c.drawRightString(470, 680, "90")
    c.drawString(50, 660, "Receivables")
    c.drawRightString(380, 660, "50")
    c.drawRightString(470, 660, "40")
    c.drawRightString(380, 640, "150")
    c.drawRightString(470, 640, "130")
    c.save()
    b_edge = ingest_pdf_fs(pdf_edge)
    assert all(f.value not in (Decimal("2023"), Decimal("2024")) for f in b_edge.figures)
    assert all(f.unit.value == "thousands" for f in b_edge.figures)
    sub_vals = [(f.value, f.column) for f in b_edge.figures if f.label == "Subtotal"]
    assert sub_vals == [(Decimal("150"), ColumnPeriod.CY), (Decimal("130"), ColumnPeriod.PY)]

    # 4. Ruled PDF: single date or intro sentence between heading and table keeps heading/note!
    pdf_intro = tmp_path / "ruled_intro.pdf"
    doc = SimpleDocTemplate(str(pdf_intro), pagesize=LETTER)
    styles = getSampleStyleSheet()
    t_bs = RLTable([["Line Item", "2025"], ["Cash", "100"]])
    t_bs.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, (0, 0, 0))]))
    t_n4 = RLTable([["Asset", "2025"], ["Equipment", "500"]])
    t_n4.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, (0, 0, 0))]))
    doc.build(
        [
            Paragraph("Balance Sheet", styles["Heading2"]),
            Paragraph("December 31, 2025", styles["Normal"]),
            t_bs,
            Paragraph("Note 4 - Property and equipment", styles["Heading2"]),
            Paragraph(
                "Property and equipment consisted of the following as of December 31:",
                styles["Normal"],
            ),
            t_n4,
        ]
    )
    b_intro = ingest_pdf_fs(pdf_intro)
    assert any(s.statement_type is StatementType.BALANCE_SHEET for s in b_intro.statements)
    assert len(b_intro.notes) == 1 and b_intro.notes[0].number == "4"

    # 5. Roll-forward opening selection across ALL 6 permutations for tricky US GAAP captions
    loc_d = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    loc_py = SourceLocation(document_id="doc_py", file_name="py.pdf")
    f_py = Figure(id="py_100", value=Decimal("100"), label="PY", source_location=loc_py)
    tricky_sets = [
        ("Balance, December 31, 2024", "Additions for tax positions of prior years", "Settlements"),
        (
            "Balance at January 1, 2025",
            "Additions for tax positions of prior years",
            "Prior year adjustment",
        ),
        (
            "Property, plant and equipment, December 31, 2024",
            "Acquisitions",
            "Foreign currency translation",
        ),
        ("Warranty accrual, December 31, 2024", "Provision", "Settlements"),
        ("Accrued expenses balance, December 31, 2024", "Additions", "Payments"),
        ("Asset retirement obligation, December 31, 2024", "Additions", "Settlements"),
    ]
    for open_lbl, m1_lbl, m2_lbl in tricky_sets:
        fo = Figure(id="fo", value=Decimal("100"), label=open_lbl, source_location=loc_d)
        fm1 = Figure(id="fm1", value=Decimal("20"), label=m1_lbl, source_location=loc_d)
        fm2 = Figure(id="fm2", value=Decimal("-10"), label=m2_lbl, source_location=loc_d)
        fc = Figure(id="fc", value=Decimal("110"), label="Closing", source_location=loc_d)
        r_rf = TieOutRun(run_id="r_rf6", figures=[fo, fm1, fm2, fc, f_py])
        for perm in permutations(["fo", "fm1", "fm2"]):
            mp = Mapping(
                id="m_rf6",
                from_ids=list(perm),
                to_ids=["fc"],
                relation=MappingRelation.ROLLFORWARD,
                confidence=0.95,
                metadata={"py_closing_id": "py_100"},
            )
            res = check_rollforward(r_rf, mp, 1)
            assert all(r.status is CheckStatus.PASS for r in res), (open_lbl, perm, res)

    # 6. Web POST /api/runs/{run_id}/rerun returns clean HTTP 400 (NOT 500) on corrupt run.json
    class _EmptyP:
        provider_name = "mock"
        model_name = "m"
        is_local = True

        def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
            return MappingResponse(mappings=[])

    ws_dir = tmp_path / "ws_corrupt"
    bad_dir = ws_dir / "run_corrupt1"
    bad_dir.mkdir(parents=True)
    app = create_app(workspace_dir=ws_dir, provider_override=_EmptyP())
    client = TestClient(app, base_url="http://localhost")
    for bad_txt in ("{", "[]", "null", '{"run_id": 1}'):
        (bad_dir / "run.json").write_text(bad_txt, encoding="utf-8")
        assert client.post("/api/runs/run_corrupt1/rerun").status_code == 400

    # 7. Residual redaction polish
    assert sanitize_label_for_llm("Note 45 US dollars") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 45 cents") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 60 (USD)") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 60 $") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 12 CNY") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("INR 2025", keep_years=True) == "[AMOUNT]"
    assert sanitize_label_for_llm("2025€", keep_years=True) == "[AMOUNT]"


def test_round7_opus4_accum_dep_rollforward_unlisted_bool_aje_and_leading_pdf_header(
    tmp_path: Path,
) -> None:
    from itertools import permutations

    from tieout.engine import check_rollforward

    # 1. Roll-forward: accumulated depreciation & unvested stock grants across ALL permutations
    loc_d = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    loc_py = SourceLocation(document_id="doc_py", file_name="py.pdf")
    f_py = Figure(id="py_500", value=Decimal("500"), label="PY", source_location=loc_py)

    for open_lbl, m1_lbl, m2_lbl in [
        ("Accumulated depreciation, beginning of year", "Depreciation expense", "Retirements"),
        ("Accumulated depreciation, December 31, 2024", "Depreciation expense", "Retirements"),
        ("Unvested stock grants, beginning of year", "Granted", "Forfeited"),
    ]:
        fo = Figure(id="fo", value=Decimal("500"), label=open_lbl, source_location=loc_d)
        fm1 = Figure(id="fm1", value=Decimal("100"), label=m1_lbl, source_location=loc_d)
        fm2 = Figure(id="fm2", value=Decimal("-50"), label=m2_lbl, source_location=loc_d)
        fc = Figure(id="fc", value=Decimal("550"), label="Ending balance", source_location=loc_d)
        r_rf = TieOutRun(run_id="r_rf7", figures=[fo, fm1, fm2, fc, f_py])
        for perm in permutations(["fo", "fm1", "fm2"]):
            mp = Mapping(
                id="m_rf7",
                from_ids=list(perm),
                to_ids=["fc"],
                relation=MappingRelation.ROLLFORWARD,
                confidence=0.95,
                metadata={"py_closing_id": "py_500"},
            )
            res = check_rollforward(r_rf, mp, 1)
            assert all(r.status is CheckStatus.PASS for r in res), (open_lbl, perm, res)

    # 2. Inverted AJE headers ('Unrecorded?', 'Not yet posted', 'Un-posted?', 'Pending?', 'Draft?')
    for hdr in (
        "Unrecorded?",
        "Not yet posted",
        "Un-posted?",
        "Not Approved",
        "Pending?",
        "Draft?",
    ):
        p = tmp_path / f"inv7_{abs(hash(hdr))}.csv"
        p.write_text(
            f"Entry,{hdr},Account,Debit,Credit\nAJE-1,Yes,1010,100,0\nAJE-1,Yes,2010,0,100\n",
            encoding="utf-8",
        )
        _doc, ajes = ingest_ajes(p)
        assert ajes[0].status is AJEStatus.PROPOSED, hdr

    # Any unlisted boolean column header (e.g. 'Deferred?') MUST raise rather than silently post!
    unlisted_bool = tmp_path / "unlisted_bool_aje.csv"
    unlisted_bool.write_text(
        "Entry,Deferred?,Account,Debit,Credit\nAJE-1,Yes,1010,100,0\nAJE-1,Yes,2010,0,100\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="Unrecognized boolean AJE status column"):
        ingest_ajes(unlisted_bool)

    # 3. Borderless PDF with leading header labels ('ASSETS', 'Years ended December 31,')
    for lead_hdr in ("ASSETS", "Current assets", "Years ended December 31,", "As of December 31,"):
        pdf_p = tmp_path / f"lead_{abs(hash(lead_hdr))}.pdf"
        c = canvas.Canvas(str(pdf_p), pagesize=LETTER)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(50, 740, lead_hdr)
        c.drawRightString(380, 740, "2025")
        c.drawRightString(470, 740, "2024")
        c.setFont("Helvetica", 10)
        c.drawString(50, 720, "Senior notes due 2030")
        c.drawRightString(380, 720, "45")
        c.drawRightString(470, 720, "50")
        c.drawString(50, 700, "Cash")
        c.drawRightString(380, 700, "105")
        c.drawRightString(470, 700, "80")
        c.drawRightString(380, 680, "150")
        c.drawRightString(470, 680, "130")
        c.save()
        b = ingest_pdf_fs(pdf_p)
        assert all(f.value != Decimal("2030") for f in b.figures), lead_hdr
        sub_vals = [(f.value, f.column) for f in b.figures if f.label == "Subtotal"]
        assert sub_vals == [(Decimal("150"), ColumnPeriod.CY), (Decimal("130"), ColumnPeriod.PY)], (
            lead_hdr,
            sub_vals,
        )

    # 4. XLSX 'Note' reference column is skipped (not ingested as money) & TB prefers Ending Balance
    wb_n = openpyxl.Workbook()
    ws_n = wb_n.active
    assert ws_n is not None
    ws_n.title = "Balance Sheet"
    ws_n.append(["Line Item", "Note", "2025"])
    ws_n.append(["Cash", 3, 1000])
    p_n = tmp_path / "xlsx_note_col.xlsx"
    wb_n.save(p_n)
    b_n, _ = ingest_xlsx_fs(p_n)
    assert [f.value for f in b_n.figures] == [Decimal("1000")]

    tb_end = tmp_path / "tb_ending.csv"
    tb_end.write_text(
        "Account,Name,Beginning Balance,Debit,Credit,Ending Balance\n"
        "1010,Cash,500,30,20,510\n"
        "3010,Equity,-500,20,30,-510\n",
        encoding="utf-8",
    )
    _tdoc, taccts = ingest_trial_balance(tb_end)
    assert {a.number: a.balance for a in taccts} == {
        "1010": Decimal("510"),
        "3010": Decimal("-510"),
    }


def test_round8_opus5_negated_aje_tb_dr_cr_ending_and_pdf_geometric_header_labels(
    tmp_path: Path,
) -> None:
    # 1. Negated / future / awaiting AJE headers MUST NOT silently post Yes entries
    for hdr in (
        "Not Yet Booked",
        "Not Yet Recorded",
        "Not Yet Approved",
        "Not Yet Applied",
        "To be recorded",
        "Un-booked",
        "Un-recorded",
        "Un-approved",
        "Non-posted",
        "Awaiting approval",
        "Approval required?",
    ):
        p = tmp_path / f"neg_{abs(hash(hdr))}.csv"
        p.write_text(
            f"Entry,{hdr},Account,Debit,Credit\nAJE-1,Yes,1010,100,0\nAJE-1,Yes,2010,0,100\n",
            encoding="utf-8",
        )
        _doc, ajes = ingest_ajes(p)
        assert ajes[0].status is AJEStatus.PROPOSED, hdr

    # 2. TB with 'Ending Balance Dr | Ending Balance Cr' AND 'Prior Year Ending Balance | Dr | Cr'
    tb_drcr = tmp_path / "tb_end_drcr.csv"
    tb_drcr.write_text(
        "Account,Name,Ending Balance Dr,Ending Balance Cr\n1010,Cash,510,0\n2010,AP,0,510\n",
        encoding="utf-8",
    )
    _d1, a1 = ingest_trial_balance(tb_drcr)
    assert {a.number: a.balance for a in a1} == {"1010": Decimal("510"), "2010": Decimal("-510")}

    tb_py = tmp_path / "tb_py_end.csv"
    tb_py.write_text(
        "Account,Name,Prior Year Ending Balance,Debit,Credit\n"
        "1010,Cash,500,510,0\n"
        "2010,AP,-500,0,510\n",
        encoding="utf-8",
    )
    _d2, a2 = ingest_trial_balance(tb_py)
    assert {a.number: a.balance for a in a2} == {"1010": Decimal("510"), "2010": Decimal("-510")}

    # 3. Borderless PDF geometric left-margin header drop ('For the years ending...', etc.)
    for lead_hdr in (
        "For the years ending December 31,",
        "Years ending December 31,",
        "(All amounts in thousands)",
        "Dollar amounts in thousands",
        "Balance at December 31,",
    ):
        pdf_p = tmp_path / f"geo_{abs(hash(lead_hdr))}.pdf"
        c = canvas.Canvas(str(pdf_p), pagesize=LETTER)
        c.setFont("Helvetica-Bold", 9)
        c.drawString(50, 740, lead_hdr)
        c.drawRightString(380, 740, "2025")
        c.drawRightString(470, 740, "2024")
        c.setFont("Helvetica", 9)
        c.drawString(50, 720, "Senior notes due 2030")
        c.drawRightString(380, 720, "45")
        c.drawRightString(470, 720, "50")
        c.drawString(50, 700, "Cash")
        c.drawRightString(380, 700, "105")
        c.drawRightString(470, 700, "80")
        c.drawRightString(380, 680, "150")
        c.drawRightString(470, 680, "130")
        c.save()
        b = ingest_pdf_fs(pdf_p)
        assert all(f.value != Decimal("2030") for f in b.figures), lead_hdr
        sub_vals = [(f.value, f.column) for f in b.figures if f.label == "Subtotal"]
        assert sub_vals == [(Decimal("150"), ColumnPeriod.CY), (Decimal("130"), ColumnPeriod.PY)], (
            lead_hdr,
            sub_vals,
        )

    # 4. Normalized XLSX Note-reference columns ('Note No.', 'Note #', 'Ref.', 'Footnote') skipped
    for note_col in ("Note No.", "Note #", "Ref.", "Footnote"):
        wb_nc = openpyxl.Workbook()
        ws_nc = wb_nc.active
        assert ws_nc is not None
        ws_nc.title = "Balance Sheet"
        ws_nc.append(["Line Item", note_col, "2025"])
        ws_nc.append(["Cash", 3, 1000])
        p_nc = tmp_path / f"nc_{abs(hash(note_col))}.xlsx"
        wb_nc.save(p_nc)
        b_nc, _ = ingest_xlsx_fs(p_nc)
        assert [f.value for f in b_nc.figures] == [Decimal("1000")], note_col

    # 5. Residual currency redaction
    assert sanitize_label_for_llm("Note 12 SEK") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 12 PLN") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 12%") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("₹2025", keep_years=True) == "[AMOUNT]"
    assert sanitize_label_for_llm("2025 PLN", keep_years=True) == "[AMOUNT]"


def test_round9_opus6_tb_drcr_signed_aje_non_status_cols_and_borderless_data_driven_geometry(
    tmp_path: Path,
) -> None:
    # 1. TB: single signed 'Ending Balance Dr/(Cr)', 'Net Change | Balance',
    #    'Opening Dr/Cr | Closing Dr/Cr', 'PY Dr/Cr | CY Dr/Cr', 'Debits | Credits'
    for csv_txt, expected in [
        (
            "Account,Name,Ending Balance Dr/(Cr)\n1010,Cash,510\n2010,AP,-510\n",
            {"1010": Decimal("510"), "2010": Decimal("-510")},
        ),
        (
            "Account,Name,Net Change,Balance\n1010,Cash,10,510\n2010,AP,-10,-510\n",
            {"1010": Decimal("510"), "2010": Decimal("-510")},
        ),
        (
            "Account,Name,Opening Balance Dr,Opening Balance Cr,"
            "Closing Balance Dr,Closing Balance Cr\n"
            "1010,Cash,500,0,510,0\n2010,AP,0,500,0,510\n",
            {"1010": Decimal("510"), "2010": Decimal("-510")},
        ),
        (
            "Account,Name,PY Debit,PY Credit,CY Debit,CY Credit\n"
            "1010,Cash,500,0,510,0\n2010,AP,0,500,0,510\n",
            {"1010": Decimal("510"), "2010": Decimal("-510")},
        ),
        (
            "Account,Name,Debits,Credits\n1010,Cash,510,0\n2010,AP,0,510\n",
            {"1010": Decimal("510"), "2010": Decimal("-510")},
        ),
    ]:
        p = tmp_path / f"tb9_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == expected

    # 2. AJE: 'Non-cash=Yes', 'Needs Reversal=Yes', 'Tax Return Required=Yes' MUST raise as
    #    unrecognized boolean columns (NEVER silently un-post!), while 'WP Ref No.', 'Line No.',
    #    'Posted Date', 'Approved By' are cleanly ignored as metadata!
    for bad_bool_hdr in ("Non-cash", "Non-recurring", "Needs Reversal", "Tax Return Required"):
        p = tmp_path / f"aje_bad_{abs(hash(bad_bool_hdr))}.csv"
        p.write_text(
            f"Entry,{bad_bool_hdr},Account,Debit,Credit\n"
            "AJE-1,Yes,1010,100,0\nAJE-1,Yes,2010,0,100\n",
            encoding="utf-8",
        )
        with pytest.raises(ValueError, match="Unrecognized boolean AJE status column"):
            ingest_ajes(p)

    meta_aje = tmp_path / "aje_meta.csv"
    meta_aje.write_text(
        "Entry,Status,Line No.,WP Ref No.,Posted Date,Approved By,Account,Debit,Credit\n"
        "AJE-1,Posted,1,,2025-12-31,CFO,1010,100,0\n"
        "AJE-1,Posted,2,,2025-12-31,CFO,2010,0,100\n",
        encoding="utf-8",
    )
    _da, ajes_meta = ingest_ajes(meta_aje)
    assert len(ajes_meta) == 1 and ajes_meta[0].status is AJEStatus.POSTED

    # 3. Borderless PDF: sparse 'Senior notes due 2030   45   [blank PY]' -> CY=45 only, NO 2030!
    pdf_sparse = tmp_path / "sparse_due_2030.pdf"
    c = canvas.Canvas(str(pdf_sparse), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 10)
    c.drawString(50, 740, "Balance Sheet")
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Senior notes due 2030")
    c.drawRightString(380, 700, "45")
    c.drawString(50, 680, "Cash")
    c.drawRightString(380, 680, "100")
    c.drawRightString(470, 680, "90")
    c.save()
    b_sp = ingest_pdf_fs(pdf_sparse)
    notes_sp = [f for f in b_sp.figures if "senior notes" in f.label.lower()]
    assert [(f.value, f.column) for f in notes_sp] == [(Decimal("45"), ColumnPeriod.CY)]
    assert all(f.value != Decimal("2030") for f in b_sp.figures)

    # 4. Borderless equity statement WITHOUT years in headers ('Common Stock | APIC | RE | Total')
    pdf_eq = tmp_path / "borderless_equity.pdf"
    c2 = canvas.Canvas(str(pdf_eq), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 10)
    c2.drawString(50, 740, "Statement of Stockholders Equity")
    c2.drawRightString(290, 720, "Common Stock")
    c2.drawRightString(365, 720, "APIC")
    c2.drawRightString(460, 720, "Retained Earnings")
    c2.drawRightString(545, 720, "Total")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 700, "Balance at December 31, 2023")
    c2.drawRightString(290, 700, "100")
    c2.drawRightString(365, 700, "500")
    c2.drawRightString(460, 700, "600")
    c2.drawRightString(545, 700, "1,200")
    c2.save()
    b_eq = ingest_pdf_fs(pdf_eq)
    assert all(f.value != Decimal("2023") for f in b_eq.figures)
    assert [f.value for f in b_eq.figures] == [
        Decimal("100"),
        Decimal("500"),
        Decimal("600"),
        Decimal("1200"),
    ]

    # 5. Data-driven geometry: compact roll-forward ('Opening' at x<150) keeps Opening, AND
    #    'December 31,' at x=170 (left of numbers at x=380) is dropped so subtotal keeps CY=150!
    pdf_compact = tmp_path / "compact_rf.pdf"
    c3 = canvas.Canvas(str(pdf_compact), pagesize=LETTER)
    c3.setFont("Helvetica-Bold", 9)
    c3.drawString(50, 740, "Note 2 - PPE")
    c3.drawString(115, 720, "Opening")
    c3.drawString(185, 720, "Additions")
    c3.drawString(260, 720, "Disposals")
    c3.drawString(335, 720, "December 31, 2025")
    c3.setFont("Helvetica", 9)
    c3.drawString(50, 700, "Land")
    c3.drawString(115, 700, "100")
    c3.drawString(185, 700, "20")
    c3.drawString(260, 700, "(5)")
    c3.drawString(335, 700, "115")
    c3.save()
    b_cmp = ingest_pdf_fs(pdf_compact)
    assert [f.value for f in b_cmp.figures] == [
        Decimal("100"),
        Decimal("20"),
        Decimal("-5"),
        Decimal("115"),
    ]

    pdf_x170 = tmp_path / "hdr_x170.pdf"
    c4 = canvas.Canvas(str(pdf_x170), pagesize=LETTER)
    c4.setFont("Helvetica-Bold", 10)
    c4.drawString(170, 740, "December 31,")
    c4.drawRightString(380, 740, "2025")
    c4.drawRightString(470, 740, "2024")
    c4.setFont("Helvetica", 10)
    c4.drawString(50, 720, "Cash")
    c4.drawRightString(380, 720, "100")
    c4.drawRightString(470, 720, "90")
    c4.drawRightString(380, 700, "150")
    c4.drawRightString(470, 700, "130")
    c4.save()
    b_x170 = ingest_pdf_fs(pdf_x170)
    assert [(f.value, f.column) for f in b_x170.figures if f.label == "Subtotal"] == [
        (Decimal("150"), ColumnPeriod.CY),
        (Decimal("130"), ColumnPeriod.PY),
    ]


def test_round10_opus7_signed_aje_comparative_tb_stacked_pdf_and_long_due_year(
    tmp_path: Path,
) -> None:
    from tieout.engine import check_tb_integrity, compute_adjusted_tb

    # 1. Signed AJE columns ('Dr/(Cr)', 'Amount Dr/(Cr)', 'Dr (Cr)', 'Debit (Credit)',
    #    'Debit / Credit'): unbalanced posted AJE MUST surface in AJE & post-AJE TB integrity!
    tb_p = tmp_path / "tb_base10.csv"
    tb_p.write_text("Account,Name,Balance\n1010,Cash,100\n2010,AP,-100\n", encoding="utf-8")
    _dtb, accts = ingest_trial_balance(tb_p)

    for hdr in ("Dr/(Cr)", "Amount Dr/(Cr)", "Dr (Cr)", "Debit (Credit)", "Debit / Credit"):
        aje_p = tmp_path / f"aje_signed_{abs(hash(hdr))}.csv"
        aje_p.write_text(
            f"Entry,Status,Account,{hdr}\n1,Posted,1010,50\n1,Posted,2010,(20)\n",
            encoding="utf-8",
        )
        _da, ajes = ingest_ajes(aje_p)
        assert len(ajes) == 1, hdr
        assert ajes[0].lines[0].debit == Decimal("50") and ajes[0].lines[0].credit == Decimal("0")
        assert ajes[0].lines[1].debit == Decimal("0") and ajes[0].lines[1].credit == Decimal("20")
        run = TieOutRun(run_id="r_aje10", tb_accounts=accts, ajes=ajes)
        adj = compute_adjusted_tb(accts, ajes)
        assert adj["1010"] == Decimal("150") and adj["2010"] == Decimal("-120")
        integ = check_tb_integrity(run, 0)
        aje_res = [r for r in integ if "aje 1" in r.description.lower()]
        post_res = [r for r in integ if "post-aje" in r.description.lower()]
        assert aje_res and aje_res[0].status is CheckStatus.EXCEPTION
        assert abs(aje_res[0].difference) == Decimal("30")
        assert post_res and post_res[0].status is CheckStatus.EXCEPTION
        assert abs(post_res[0].difference) == Decimal("30")

    # 2. Comparative TB column selection & rejecting prior/change-only TBs
    for csv_txt, expected in [
        (
            "Account,Name,Balance 12/31/2024,Balance 12/31/2025\n"
            "1010,Cash,10,100\n2010,AP,-10,-100\n",
            {"1010": Decimal("100"), "2010": Decimal("-100")},
        ),
        (
            "Account,Name,2024 Balance,2025 Balance\n1010,Cash,10,100\n2010,AP,-10,-100\n",
            {"1010": Decimal("100"), "2010": Decimal("-100")},
        ),
        (
            "Account,Name,Last Year Balance,This Year Balance\n"
            "1010,Cash,10,100\n2010,AP,-10,-100\n",
            {"1010": Decimal("100"), "2010": Decimal("-100")},
        ),
        (
            "Account,Name,Previous Balance,Balance\n1010,Cash,10,100\n2010,AP,-10,-100\n",
            {"1010": Decimal("100"), "2010": Decimal("-100")},
        ),
        (
            "Account,Name,Beg Balance,End Balance\n1010,Cash,10,100\n2010,AP,-10,-100\n",
            {"1010": Decimal("100"), "2010": Decimal("-100")},
        ),
        (
            "Account,Name,FY2024 Dr,FY2024 Cr,FY2025 Dr,FY2025 Cr\n"
            "1010,Cash,10,0,100,0\n2010,AP,0,10,0,100\n",
            {"1010": Decimal("100"), "2010": Decimal("-100")},
        ),
    ]:
        p = tmp_path / f"tb_cmp_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, a = ingest_trial_balance(p)
        assert {x.number: x.balance for x in a} == expected, csv_txt

    for bad_tb in (
        "Account,Name,Prior Balance\n1010,Cash,100\n2010,AP,-100\n",
        "Account,Name,Net Change\n1010,Cash,10\n2010,AP,-10\n",
    ):
        p = tmp_path / f"tb_bad_{abs(hash(bad_tb))}.csv"
        p.write_text(bad_tb, encoding="utf-8")
        with pytest.raises(ValueError, match="missing recognized"):
            ingest_trial_balance(p)

    # 3. Blank cell under an inverted AJE flag column ('Waived', 'Void', 'Passed', 'Unposted')
    #    means NOT waived/unposted -> POSTED (while 'Yes' -> PROPOSED)
    for inv_hdr in ("Waived", "Passed", "Void", "Unposted"):
        p = tmp_path / f"aje_blank_{inv_hdr}.csv"
        p.write_text(
            f"Entry,{inv_hdr},Account,Debit,Credit\n"
            "AJE-1,,1010,100,0\n"
            "AJE-1,,2010,0,100\n"
            "AJE-2,Yes,1010,50,0\n"
            "AJE-2,Yes,2010,0,50\n",
            encoding="utf-8",
        )
        _da, aj = ingest_ajes(p)
        by_no = {e.entry_number: e.status for e in aj}
        assert by_no == {"AJE-1": AJEStatus.POSTED, "AJE-2": AJEStatus.PROPOSED}, inv_hdr

    # 4. Borderless PDF: two-line stacked equity header & 'Products | Services | Total'
    #    MUST NOT extract label years (2023 / 2025) as monetary figures!
    pdf_stacked = tmp_path / "stacked_equity.pdf"
    c1 = canvas.Canvas(str(pdf_stacked), pagesize=LETTER)
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 750, "Statement of Stockholders Equity")
    c1.drawRightString(290, 730, "Common")
    c1.drawRightString(365, 730, "Paid-in")
    c1.drawRightString(460, 730, "Retained")
    c1.drawRightString(290, 718, "Stock")
    c1.drawRightString(365, 718, "Capital")
    c1.drawRightString(460, 718, "Earnings")
    c1.drawRightString(545, 718, "Total")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 698, "Balance at December 31, 2023")
    c1.drawRightString(290, 698, "100")
    c1.drawRightString(365, 698, "500")
    c1.drawRightString(460, 698, "600")
    c1.drawRightString(545, 698, "1,200")
    c1.save()
    b_st = ingest_pdf_fs(pdf_stacked)
    assert all(f.value != Decimal("2023") for f in b_st.figures)
    assert [f.value for f in b_st.figures] == [
        Decimal("100"),
        Decimal("500"),
        Decimal("600"),
        Decimal("1200"),
    ]

    pdf_seg = tmp_path / "products_services.pdf"
    c2 = canvas.Canvas(str(pdf_seg), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 10)
    c2.drawRightString(300, 720, "Products")
    c2.drawRightString(400, 720, "Services")
    c2.drawRightString(500, 720, "Total")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 700, "Revenue 2025")
    c2.drawRightString(300, 700, "100")
    c2.drawRightString(400, 700, "500")
    c2.drawRightString(500, 700, "600")
    c2.save()
    b_seg = ingest_pdf_fs(pdf_seg)
    assert all(f.value != Decimal("2025") for f in b_seg.figures)
    assert [f.value for f in b_seg.figures] == [Decimal("100"), Decimal("500"), Decimal("600")]

    # 5. Borderless PDF: long label ending near value column ('... due 2030') with CY or PY blank
    for col_x, expected_period in ((380, ColumnPeriod.CY), (470, ColumnPeriod.PY)):
        pdf_long = tmp_path / f"long_due_2030_{col_x}.pdf"
        c3 = canvas.Canvas(str(pdf_long), pagesize=LETTER)
        c3.setFont("Helvetica-Bold", 10)
        c3.drawString(50, 740, "Balance Sheet")
        c3.drawRightString(380, 720, "2025")
        c3.drawRightString(470, 720, "2024")
        c3.setFont("Helvetica", 10)
        c3.drawString(
            50, 700, "Senior secured convertible notes payable to related parties due 2030"
        )
        c3.drawRightString(col_x, 700, "45")
        c3.drawString(50, 680, "Cash")
        c3.drawRightString(380, 680, "100")
        c3.drawRightString(470, 680, "90")
        c3.save()
        b_lng = ingest_pdf_fs(pdf_long)
        assert all(f.value != Decimal("2030") for f in b_lng.figures), col_x
        notes_lng = [f for f in b_lng.figures if "senior secured" in f.label.lower()]
        assert [(f.value, f.column) for f in notes_lng] == [(Decimal("45"), expected_period)]

    # 6. Residual LLM label redaction (LKR, PKR, Mio, shares)
    assert sanitize_label_for_llm("Note 12 LKR") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 12 PKR") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 12 Mio") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 50 shares") == "Note [AMOUNT]"
    assert sanitize_label_for_llm("Note 2 PPE") == "Note 2 PPE"


def test_round11_opus8_activity_tb_2digit_years_dual_status_aje_and_spanning_pdf_headers(
    tmp_path: Path,
) -> None:
    from tieout.model import StatementType

    # 1. Working TB with activity Debit/Credit + CY Balance MUST read CY Balance (100), not 40!
    for csv_txt in (
        "Account,Name,Balance 12/31/2024,Debit,Credit,Balance 12/31/2025\n"
        "1010,Cash,60,50,10,100\n2010,AP,-60,10,50,-100\n",
        "Account,Name,Beginning Balance,Debit,Credit,Balance\n"
        "1010,Cash,60,50,10,100\n2010,AP,-60,10,50,-100\n",
        "Account,Name,Unadjusted Balance,Adj Dr,Adj Cr,Adjusted Balance\n"
        "1010,Cash,60,50,10,100\n2010,AP,-60,10,50,-100\n",
    ):
        p = tmp_path / f"tb_act_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 2. Comparative TB with 2-digit years ('12/31/24 | 12/31/25', 'FY24 | FY25', 'FY24/25 Dr/Cr')
    for csv_txt in (
        "Account,Name,Balance 12/31/24,Balance 12/31/25\n1010,Cash,10,100\n2010,AP,-10,-100\n",
        "Account,Name,FY24 Balance,FY25 Balance\n1010,Cash,10,100\n2010,AP,-10,-100\n",
        "Account,Name,FY24 Dr,FY24 Cr,FY25 Dr,FY25 Cr\n1010,Cash,10,0,100,0\n2010,AP,0,10,0,100\n",
    ):
        p = tmp_path / f"tb_2yr_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 3. Dual-choice AJE header 'Posted/Proposed' with blank cell MUST stay PROPOSED (not inverted!)
    aje_dual = tmp_path / "aje_dual_status.csv"
    aje_dual.write_text(
        "Entry,Posted/Proposed,Account,Debit,Credit\nAJE-1,,1010,30,0\nAJE-1,,2010,0,30\n",
        encoding="utf-8",
    )
    _da, ajes_dual = ingest_ajes(aje_dual)
    assert len(ajes_dual) == 1 and ajes_dual[0].status is AJEStatus.PROPOSED

    # 4. AJE with Type ('Debit'/'Credit') + unsigned Amount splits accurately; plain unsigned
    #    Amount with no Dr/Cr indicator raises clearly instead of loading both lines as debits!
    aje_side = tmp_path / "aje_side_amt.csv"
    aje_side.write_text(
        "Entry,Status,Account,Type,Amount\n1,Posted,1010,Debit,100\n1,Posted,2010,Credit,100\n",
        encoding="utf-8",
    )
    _ds, ajes_side = ingest_ajes(aje_side)
    assert len(ajes_side) == 1
    assert ajes_side[0].lines[0].debit == Decimal("100") and ajes_side[0].lines[
        0
    ].credit == Decimal("0")
    assert ajes_side[0].lines[1].debit == Decimal("0") and ajes_side[0].lines[1].credit == Decimal(
        "100"
    )

    aje_unsigned_bad = tmp_path / "aje_unsigned_bad.csv"
    aje_unsigned_bad.write_text(
        "Entry,Status,Account,Type,Amount\n1,Posted,1010,Accrual,100\n1,Posted,2010,Accrual,100\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="missing Debit/Credit"):
        ingest_ajes(aje_unsigned_bad)

    # 5. Borderless PDF spanning date headers above '2025  2024' MUST preserve ALL CY & PY figures
    #    across line spacings (10, 12, 14, 18pt) and column x-positions (zero CY drops!)
    for hdr_txt in (
        "Year Ended December 31,",
        "Years Ended December 31,",
        "As of December 31,",
        "For the Years Ended",
    ):
        for spacing in (10, 12, 14, 18):
            for cy_x, py_x in ((360, 450), (410, 500)):
                pdf_p = tmp_path / f"span_{abs(hash((hdr_txt, spacing, cy_x)))}.pdf"
                c = canvas.Canvas(str(pdf_p), pagesize=LETTER)
                c.setFont("Helvetica-Bold", 10)
                c.drawCentredString((cy_x + py_x) / 2.0, 740, hdr_txt)
                y_yr = 740 - spacing
                c.drawRightString(cy_x, y_yr, "2025")
                c.drawRightString(py_x, y_yr, "2024")
                c.setFont("Helvetica", 10)
                c.drawString(50, y_yr - 20, "Cash")
                c.drawRightString(cy_x, y_yr - 20, "100")
                c.drawRightString(py_x, y_yr - 20, "90")
                c.save()
                b = ingest_pdf_fs(pdf_p)
                cash_vals = [(f.value, f.column) for f in b.figures if f.label == "Cash"]
                assert cash_vals == [
                    (Decimal("100"), ColumnPeriod.CY),
                    (Decimal("90"), ColumnPeriod.PY),
                ], (hdr_txt, spacing, cy_x, b.figures)

    # 6. Statement titles within 12-18pt of '2025  2024' MUST NOT be swallowed into header!
    pdf_multi = tmp_path / "multi_stmt_close_title.pdf"
    cm = canvas.Canvas(str(pdf_multi), pagesize=LETTER)
    cm.setFont("Helvetica-Bold", 11)
    cm.drawCentredString(306, 740, "Consolidated Balance Sheets")
    cm.setFont("Helvetica-Bold", 10)
    cm.drawRightString(380, 726, "2025")
    cm.drawRightString(470, 726, "2024")
    cm.setFont("Helvetica", 10)
    cm.drawString(50, 706, "Cash")
    cm.drawRightString(380, 706, "100")
    cm.drawRightString(470, 706, "90")
    cm.setFont("Helvetica-Bold", 11)
    cm.drawCentredString(306, 650, "Consolidated Statements of Operations and Comprehensive Income")
    cm.setFont("Helvetica-Bold", 10)
    cm.drawRightString(380, 636, "2025")
    cm.drawRightString(470, 636, "2024")
    cm.setFont("Helvetica", 10)
    cm.drawString(50, 616, "Revenue")
    cm.drawRightString(380, 616, "500")
    cm.drawRightString(470, 616, "450")
    cm.save()
    bm = ingest_pdf_fs(pdf_multi)
    stypes = {s.statement_type for s in bm.statements}
    assert StatementType.BALANCE_SHEET in stypes
    assert StatementType.COMPREHENSIVE_INCOME in stypes
    assert [(f.label, f.value, f.column) for f in bm.figures] == [
        ("Cash", Decimal("100"), ColumnPeriod.CY),
        ("Cash", Decimal("90"), ColumnPeriod.PY),
        ("Revenue", Decimal("500"), ColumnPeriod.CY),
        ("Revenue", Decimal("450"), ColumnPeriod.PY),
    ]


def test_round12_opus9_full_dates_tb_data_profiles_dual_aje_and_at_rows_single_year_pdf(
    tmp_path: Path,
) -> None:
    # 1. Full date comparison ('1/1/2025' vs '12/31/2025', '31-Dec-24/25', 'Dec-24/25',
    #    '12.31.24/25', 'YE24/YE25') MUST select the latest current-year column (100)!
    for csv_txt in (
        "Account,Name,Balance 1/1/2025,Debit,Credit,Balance 12/31/2025\n"
        "1010,Cash,60,50,10,100\n2010,AP,-60,10,50,-100\n",
        "Account,Name,Balance 31-Dec-24,Debit,Credit,Balance 31-Dec-25\n"
        "1010,Cash,60,50,10,100\n2010,AP,-60,10,50,-100\n",
        "Account,Name,Balance Dec-24,Balance Dec-25\n1010,Cash,10,100\n2010,AP,-10,-100\n",
        "Account,Name,Balance 12.31.24,Balance 12.31.25\n1010,Cash,10,100\n2010,AP,-10,-100\n",
        "Account,Name,YE24 Balance,YE25 Balance\n1010,Cash,10,100\n2010,AP,-10,-100\n",
    ):
        p = tmp_path / f"tb_dt12_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 2. Data-aware TB fallback: blank Balance, unsigned display Balance, left comparative
    #    Balance, and text Normal Balance MUST all read Debit/Credit accurately!
    for csv_txt in (
        "Account,Name,Debit,Credit,Balance\n1010,Cash,100,0,\n2010,AP,0,100,\n",
        "Account,Name,Balance 12/31/2024,Debit,Credit\n1010,Cash,50,100,0\n2010,AP,-50,0,100\n",
        "Account,Name,Debit,Credit,Balance\n1010,Cash,100,0,100\n2010,AP,0,100,100\n",
        "Account,Name,Normal Balance,Debit,Credit\n1010,Cash,Debit,100,0\n2010,AP,Credit,0,100\n",
    ):
        p = tmp_path / f"tb_fb12_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 3. Dual-choice AJE status headers ('Draft/Final', 'Proposed/Final', 'Approved/Pending')
    #    with blank cells MUST stay PROPOSED (never silently posted!)
    for hdr in ("Draft/Final", "Proposed/Final", "Approved/Pending"):
        p = tmp_path / f"aje_dual12_{abs(hash(hdr))}.csv"
        p.write_text(
            f"Entry,{hdr},Account,Debit,Credit\nAJE-1,,1010,30,0\nAJE-1,,2010,0,30\n",
            encoding="utf-8",
        )
        _da, aj = ingest_ajes(p)
        assert len(aj) == 1 and aj[0].status is AJEStatus.PROPOSED, hdr

    # 4. AJE side column headed 'Dr/Cr' or 'Debit/Credit' holding text 'Dr'/'Cr' + 'Amount'
    for side_hdr, dr_v, cr_v in (
        ("Dr/Cr", "Dr", "Cr"),
        ("Debit/Credit", "Debit", "Credit"),
    ):
        p = tmp_path / f"aje_side12_{abs(hash(side_hdr))}.csv"
        p.write_text(
            f"Entry,Status,Account,{side_hdr},Amount\n"
            f"1,Posted,1010,{dr_v},100\n1,Posted,2010,{cr_v},100\n",
            encoding="utf-8",
        )
        _da, aj = ingest_ajes(p)
        assert aj[0].lines[0].debit == Decimal("100") and aj[0].lines[0].credit == Decimal("0")
        assert aj[0].lines[1].debit == Decimal("0") and aj[0].lines[1].credit == Decimal("100")

    # 5. Borderless PDF: 'At beginning of year', 'At end of year', 'At January 1, 2025',
    #    'At December 31, 2025' rows with trailing figures MUST NOT be dropped by _DATE_SUBTITLE_RE!
    pdf_cf = tmp_path / "cf_at_rows.pdf"
    c1 = canvas.Canvas(str(pdf_cf), pagesize=LETTER)
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 740, "Statements of Cash Flows")
    c1.drawRightString(380, 720, "2025")
    c1.drawRightString(470, 720, "2024")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 700, "Net change in cash")
    c1.drawRightString(380, 700, "10")
    c1.drawRightString(470, 700, "20")
    c1.drawString(50, 680, "At beginning of year")
    c1.drawRightString(380, 680, "90")
    c1.drawRightString(470, 680, "70")
    c1.drawString(50, 660, "At end of year")
    c1.drawRightString(380, 660, "100")
    c1.drawRightString(470, 660, "90")
    c1.save()
    b_cf = ingest_pdf_fs(pdf_cf)
    assert [(f.label, f.value, f.column) for f in b_cf.figures] == [
        ("Net change in cash", Decimal("10"), ColumnPeriod.CY),
        ("Net change in cash", Decimal("20"), ColumnPeriod.PY),
        ("At beginning of year", Decimal("90"), ColumnPeriod.CY),
        ("At beginning of year", Decimal("70"), ColumnPeriod.PY),
        ("At end of year", Decimal("100"), ColumnPeriod.CY),
        ("At end of year", Decimal("90"), ColumnPeriod.PY),
    ]

    pdf_rf = tmp_path / "ppe_at_dates.pdf"
    c2 = canvas.Canvas(str(pdf_rf), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 10)
    c2.drawString(50, 740, "Note 2 - Property and Equipment")
    c2.drawRightString(320, 720, "Cost")
    c2.drawRightString(410, 720, "Accum")
    c2.drawRightString(500, 720, "Total")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 700, "At January 1, 2025")
    c2.drawRightString(320, 700, "100")
    c2.drawRightString(410, 700, "50")
    c2.drawRightString(500, 700, "150")
    c2.drawString(50, 680, "Additions")
    c2.drawRightString(320, 680, "20")
    c2.drawRightString(410, 680, "10")
    c2.drawRightString(500, 680, "30")
    c2.drawString(50, 660, "At December 31, 2025")
    c2.drawRightString(320, 660, "120")
    c2.drawRightString(410, 660, "60")
    c2.drawRightString(500, 660, "180")
    c2.save()
    b_rf = ingest_pdf_fs(pdf_rf)
    assert all(f.value != Decimal("2025") for f in b_rf.figures)
    assert [f.value for f in b_rf.figures] == [
        Decimal("100"),
        Decimal("50"),
        Decimal("150"),
        Decimal("20"),
        Decimal("10"),
        Decimal("30"),
        Decimal("120"),
        Decimal("60"),
        Decimal("180"),
    ]

    # 6. Single-year stacked borderless PDF header ('December 31,' above '2025')
    pdf_1yr = tmp_path / "single_year_stacked.pdf"
    c3 = canvas.Canvas(str(pdf_1yr), pagesize=LETTER)
    c3.setFont("Helvetica-Bold", 10)
    c3.drawString(50, 750, "Balance Sheet")
    c3.drawRightString(420, 730, "December 31,")
    c3.drawRightString(420, 718, "2025")
    c3.setFont("Helvetica", 10)
    c3.drawString(50, 698, "Cash")
    c3.drawRightString(420, 698, "100")
    c3.save()
    b_1yr = ingest_pdf_fs(pdf_1yr)
    assert len(b_1yr.tables) == 1
    assert b_1yr.tables[0].columns[1].header == "December 31, 2025"
    assert [(f.label, f.value, f.column) for f in b_1yr.figures] == [
        ("Cash", Decimal("100"), ColumnPeriod.CY)
    ]


def test_round13_opus10_fye_mm_yy_budget_tax_unsigned_ending_tb_and_pdf_year_group_rows(
    tmp_path: Path,
) -> None:
    from tieout.engine import check_tb_integrity

    # 1. TB period tags ('FYE25/FYE24', 'Dec25/Dec24', '12/25 vs 12/24', '12/2025 vs 01/2025')
    #    and excluding Budget / Tax columns MUST pick current-year GAAP actuals (100/-100)!
    for csv_txt in (
        "Account,Name,FYE25 Balance,FYE24 Balance\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Balance Dec25,Balance Dec24\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Balance 12/25,Balance 12/24\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Balance 12/2025,Balance 01/2025\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Balance,Budget Balance\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Debit,Credit,Tax Debit,Tax Credit\n"
        "1010,Cash,100,0,77,0\n2010,AP,0,100,0,77\n",
    ):
        p = tmp_path / f"tb13_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # Truly ambiguous undated duplicate balance columns MUST raise rather than silently guess!
    ambig_tb = tmp_path / "tb13_ambig.csv"
    ambig_tb.write_text(
        "Account,Name,Group A Balance,Group B Balance\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="Ambiguous current-year trial balance"):
        ingest_trial_balance(ambig_tb)

    # 2. Unsigned Ending Balance with activity Debit/Credit MUST NOT silently substitute activity!
    #    Loads Ending Balance (100/100) so TB integrity loudly reports an EXCEPTION (diff=200).
    for csv_txt in (
        "Account,Name,Beginning Balance,Debit,Credit,Ending Balance\n"
        "1010,Cash,60,50,10,100\n2010,AP,60,10,50,100\n",
        "Account,Name,Balance 1/1/2025,Debit,Credit,Balance 12/31/2025\n"
        "1010,Cash,60,50,10,100\n2010,AP,60,10,50,100\n",
    ):
        p = tmp_path / f"tb13_unsign_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("100"),
        }, csv_txt
        run = TieOutRun(run_id="r13", tb_accounts=accts)
        pre = [r for r in check_tb_integrity(run, 0) if "pre-aje" in r.description.lower()]
        assert pre and pre[0].status is CheckStatus.EXCEPTION

    # 3. Borderless PDF: standalone year group rows ('2025' / '2024') under multi-column headers
    #    ('Cost | Amortization | Net', 'Level 1 | Level 2 | Level 3 | Total') MUST NOT corrupt!
    pdf_intang = tmp_path / "intang_year_group.pdf"
    c1 = canvas.Canvas(str(pdf_intang), pagesize=LETTER)
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 740, "Note 3 - Intangible Assets")
    c1.drawRightString(330, 720, "Cost")
    c1.drawRightString(420, 720, "Amortization")
    c1.drawRightString(500, 720, "Net")
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 700, "2025")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 680, "Customer lists")
    c1.drawRightString(330, 680, "500")
    c1.drawRightString(420, 680, "100")
    c1.drawRightString(500, 680, "400")
    c1.save()
    b_int = ingest_pdf_fs(pdf_intang)
    assert [(f.label, f.value) for f in b_int.figures] == [
        ("Customer lists", Decimal("500")),
        ("Customer lists", Decimal("100")),
        ("Customer lists", Decimal("400")),
    ]

    # 4. Borderless PDF: wrapped left-margin '2025' above a headerless 2-column table MUST NOT
    #    create a bogus 1-column header that drops column 1!
    pdf_wrap = tmp_path / "wrapped_year_headerless.pdf"
    c2 = canvas.Canvas(str(pdf_wrap), pagesize=LETTER)
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 720, "2025")
    c2.drawString(50, 700, "Term loan")
    c2.drawRightString(380, 700, "100")
    c2.drawRightString(470, 700, "90")
    c2.save()
    b_wr = ingest_pdf_fs(pdf_wrap)
    assert [(f.label, f.value) for f in b_wr.figures] == [
        ("Term loan", Decimal("100")),
        ("Term loan", Decimal("90")),
    ]


def test_round14_opus11_unified_tb_dates_mmdd_mirror_total_and_single_year_pdf_transitions(
    tmp_path: Path,
) -> None:
    # 1. Unified TB date-first pool: CY unadjusted/plain ALWAYS beats PY adjusted/final/ending!
    for csv_txt in (
        "Account,Name,12/31/2025 Unadjusted Balance,12/31/2024 Adjusted Balance\n"
        "1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,2025 Balance,2024 Final Balance\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Balance 2025,Ending Balance 2024\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,FY25 Preliminary Balance,FY24 Closing Balance\n"
        "1010,Cash,100,77\n2010,AP,-100,-77\n",
        # Combined year + MM/DD (never read 12/31 as year 2031!)
        "Account,Name,2025 Balance (12/31),2024 Balance (12/31)\n"
        "1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,FY25 Balance 12/31,FY24 Balance 12/31\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Balance 12/31 2025,Balance 12/31 2024\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        # Yearless MM/DD ('8/31 | 9/30', '5/31 | 6/30', fiscal '9/30 | 12/31 | 3/31 | 6/30')
        "Account,Name,Balance 8/31,Balance 9/30\n1010,Cash,77,100\n2010,AP,-77,-100\n",
        "Account,Name,5/31 Balance,6/30 Balance\n1010,Cash,77,100\n2010,AP,-77,-100\n",
        "Account,Name,Balance 9/30,Balance 12/31,Balance 3/31,Balance 6/30\n"
        "1010,Cash,60,71,85,100\n2010,AP,-60,-71,-85,-100\n",
        # MTD/YTD activity columns alongside clear Ending Balance
        "Account,Name,Beginning Balance,MTD Debit,MTD Credit,YTD Debit,YTD Credit,Ending Balance\n"
        "1010,Cash,50,10,0,50,0,100\n2010,AP,-50,0,10,0,50,-100\n",
    ):
        p = tmp_path / f"tb14_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 2. Mixed undated + PY-dated TB: raises without reporting_year, resolves cleanly with it!
    for csv_txt in (
        "Account,Name,Balance,2024 Balance\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Balance,FY24 Balance\n1010,Cash,100,77\n2010,AP,-100,-77\n",
        "Account,Name,Debit,Credit,2024 Debit,2024 Credit\n"
        "1010,Cash,100,0,77,0\n2010,AP,0,100,0,77\n",
    ):
        p = tmp_path / f"tb14_mix_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        with pytest.raises(ValueError, match="Ambiguous current-year trial balance"):
            ingest_trial_balance(p)
        _d, accts = ingest_trial_balance(p, reporting_year=2025, py_year=2024)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 3. Unsigned mirror Balance with Total row and with $0.40 rounding -> uses Debit/Credit!
    for csv_txt, expected in (
        (
            "Account,Name,Debit,Credit,Balance\n"
            "1010,Cash,100,0,100\n2010,AP,0,100,100\nTotal,,100,100,200\n",
            {"1010": Decimal("100"), "2010": Decimal("-100")},
        ),
        (
            "Account,Name,Debit,Credit,Balance\n1010,Cash,100.40,0,100\n2010,AP,0,100.40,100\n",
            {"1010": Decimal("100.40"), "2010": Decimal("-100.40")},
        ),
    ):
        p = tmp_path / f"tb14_mir_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == expected

    # 4. Borderless PDF (a)/(b): multi-col table followed by right-aligned single-year '2025' table
    pdf_ab = tmp_path / "multi_then_single_2025.pdf"
    c1 = canvas.Canvas(str(pdf_ab), pagesize=LETTER)
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 740, "Note 4 - Debt")
    c1.drawRightString(380, 720, "2025")
    c1.drawRightString(470, 720, "2024")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 700, "Term loan")
    c1.drawRightString(380, 700, "100")
    c1.drawRightString(470, 700, "90")
    c1.drawString(50, 675, "Supplemental cash flow information:")
    c1.setFont("Helvetica-Bold", 10)
    c1.drawRightString(470, 655, "2025")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 635, "Interest paid")
    c1.drawRightString(470, 635, "7")
    c1.drawString(50, 615, "Fees paid")
    c1.drawRightString(470, 615, "3")
    c1.save()
    b_ab = ingest_pdf_fs(pdf_ab)
    supp = [(f.label, f.value, f.column) for f in b_ab.figures if "paid" in f.label.lower()]
    assert supp == [
        ("Interest paid", Decimal("7"), ColumnPeriod.CY),
        ("Fees paid", Decimal("3"), ColumnPeriod.CY),
    ]

    # 5. Borderless PDF (c): single '2025' header with unlabelled note refs ('Cash 4 100')
    pdf_c = tmp_path / "single_2025_note_refs.pdf"
    c2 = canvas.Canvas(str(pdf_c), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 10)
    c2.drawString(50, 740, "Balance Sheet")
    c2.drawRightString(420, 720, "2025")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 700, "Cash")
    c2.drawRightString(280, 700, "4")
    c2.drawRightString(420, 700, "100")
    c2.drawString(50, 680, "Receivables")
    c2.drawRightString(280, 680, "5")
    c2.drawRightString(420, 680, "200")
    c2.drawString(50, 660, "Total assets")
    c2.drawRightString(420, 660, "300")
    c2.save()
    b_c = ingest_pdf_fs(pdf_c)
    assert [(f.value, f.column) for f in b_c.figures] == [
        (Decimal("100"), ColumnPeriod.CY),
        (Decimal("200"), ColumnPeriod.CY),
        (Decimal("300"), ColumnPeriod.CY),
    ]

    # 6. Borderless PDF (d): single-year '2025' IS followed closely by Note 1 '2025 | 2024' table
    pdf_d = tmp_path / "single_is_then_note.pdf"
    c3 = canvas.Canvas(str(pdf_d), pagesize=LETTER)
    c3.setFont("Helvetica-Bold", 10)
    c3.drawString(50, 740, "Income Statement")
    c3.drawRightString(420, 720, "2025")
    c3.setFont("Helvetica", 10)
    c3.drawString(50, 700, "Revenue")
    c3.drawRightString(420, 700, "500")
    c3.drawString(50, 680, "Net income")
    c3.drawRightString(420, 680, "80")
    c3.setFont("Helvetica-Bold", 10)
    c3.drawString(50, 650, "Note 1 - Cash")
    c3.drawRightString(380, 630, "2025")
    c3.drawRightString(470, 630, "2024")
    c3.setFont("Helvetica", 10)
    c3.drawString(50, 610, "Cash")
    c3.drawRightString(380, 610, "100")
    c3.drawRightString(470, 610, "90")
    c3.save()
    b_d = ingest_pdf_fs(pdf_d)
    rev = [(f.value, f.column) for f in b_d.figures if f.label in ("Revenue", "Net income")]
    assert rev == [
        (Decimal("500"), ColumnPeriod.CY),
        (Decimal("80"), ColumnPeriod.CY),
    ]


def test_round15_opus12_period_end_ytd_tb_reporting_year_and_cf_section_caption_pdf(
    tmp_path: Path,
) -> None:
    # 1. 'Period End Balance', 'Period Ending Balance', 'Balance End of Period',
    #    'End of Period Balance', 'Current Period Balance', 'YTD Balance', 'Closing YTD Balance'
    #    MUST all select the ending balance (100/-100), both alongside activity Dr/Cr and solo!
    for hdr in (
        "Period End Balance",
        "Period Ending Balance",
        "Balance End of Period",
        "End of Period Balance",
        "Current Period Balance",
        "YTD Balance",
        "Closing YTD Balance",
    ):
        p = tmp_path / f"tb15_act_{abs(hash(hdr))}.csv"
        p.write_text(
            f"Account,Name,Beginning Balance,Debit,Credit,{hdr}\n"
            "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
            encoding="utf-8",
        )
        _d, accts = ingest_trial_balance(p)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, hdr

        p_solo = tmp_path / f"tb15_solo_{abs(hash(hdr))}.csv"
        p_solo.write_text(
            f"Account,Name,{hdr}\n1010,Cash,100\n2010,AP,-100\n",
            encoding="utf-8",
        )
        _d2, accts2 = ingest_trial_balance(p_solo)
        assert {a.number: a.balance for a in accts2} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, hdr

    # 2. Date-first between Balance and Dr/Cr pair + explicit reporting_year exact selection
    for csv_txt, rep_y, py_y in (
        (
            "Account,Name,2025 Debit,2025 Credit,2024 Ending Balance\n"
            "1010,Cash,100,0,77\n2010,AP,0,100,-77\n",
            None,
            None,
        ),
        (
            "Account,Name,2025 Debit,2025 Credit,2024 Adjusted Balance\n"
            "1010,Cash,100,0,77\n2010,AP,0,100,-77\n",
            None,
            None,
        ),
        (
            "Account,Name,Debit,Credit,2024 Balance\n1010,Cash,100,0,77\n2010,AP,0,100,-77\n",
            2025,
            2024,
        ),
        (
            "Account,Name,Debit,Credit,Final Balance 2024\n1010,Cash,100,0,77\n2010,AP,0,100,-77\n",
            2025,
            2024,
        ),
        (
            "Account,Name,2023 Balance,2024 Balance,2025 Balance\n"
            "1010,Cash,50,100,150\n2010,AP,-50,-100,-150\n",
            2024,
            2023,
        ),
        (
            "Account,Name,Balance 12/31/2025,Balance 1/31/2026\n"
            "1010,Cash,100,150\n2010,AP,-100,-150\n",
            2025,
            2024,
        ),
        (
            "Account,Name,2025 Debit,2025 Credit,2026 Debit,2026 Credit\n"
            "1010,Cash,100,0,150,0\n2010,AP,0,100,0,150\n",
            2025,
            2024,
        ),
    ):
        p = tmp_path / f"tb15_yr_{abs(hash((csv_txt, rep_y)))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p, reporting_year=rep_y, py_year=py_y)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, (csv_txt, rep_y)

    # 3. Single-year borderless PDF Cash Flow / BS / Equity / CI starting with section captions
    pdf_cf = tmp_path / "single_yr_cf_caption.pdf"
    c1 = canvas.Canvas(str(pdf_cf), pagesize=LETTER)
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 740, "Statement of Cash Flows")
    c1.drawRightString(450, 720, "2025")
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 700, "Cash flows from operating activities")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 680, "Net income")
    c1.drawRightString(450, 680, "80")
    c1.drawString(50, 660, "Depreciation")
    c1.drawRightString(450, 660, "20")
    c1.drawString(50, 640, "Net cash provided by operating activities")
    c1.drawRightString(450, 640, "100")
    c1.save()
    b_cf = ingest_pdf_fs(pdf_cf, reporting_year=2025)
    assert [(f.value, f.column) for f in b_cf.figures] == [
        (Decimal("80"), ColumnPeriod.CY),
        (Decimal("20"), ColumnPeriod.CY),
        (Decimal("100"), ColumnPeriod.CY),
    ]

    # 4. Single-year '2025' IS closely followed by 'Operating | Finance | Total' header
    pdf_next = tmp_path / "single_is_then_non_year_hdr.pdf"
    c2 = canvas.Canvas(str(pdf_next), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 10)
    c2.drawString(50, 740, "Income Statement")
    c2.drawRightString(450, 720, "2025")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 700, "Revenue")
    c2.drawRightString(450, 700, "500")
    c2.drawString(50, 680, "Net income")
    c2.drawRightString(450, 680, "80")
    c2.setFont("Helvetica-Bold", 10)
    c2.drawRightString(330, 650, "Operating")
    c2.drawRightString(410, 650, "Finance")
    c2.drawRightString(490, 650, "Total")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 630, "Lease cost")
    c2.drawRightString(330, 630, "10")
    c2.drawRightString(410, 630, "20")
    c2.drawRightString(490, 630, "30")
    c2.save()
    b_nx = ingest_pdf_fs(pdf_next, reporting_year=2025)
    is_figs = [(f.value, f.column) for f in b_nx.figures if f.label in ("Revenue", "Net income")]
    assert is_figs == [(Decimal("500"), ColumnPeriod.CY), (Decimal("80"), ColumnPeriod.CY)]


def test_round16_opus13_non_dec_year_end_tb_current_period_vs_ytd_and_pdf_consolidated_row(
    tmp_path: Path,
) -> None:
    # 1. Non-December year ends with year-tagged activity Dr/Cr MUST pick Ending Balance (100/-100)
    #    and 'Current Period' Dr/Cr or Balance MUST lose to Balance / YTD!
    for csv_txt, rep_y in (
        (
            "Account,Name,Beginning Balance,2025 Debit,2025 Credit,Ending Balance 9/30/2025\n"
            "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
            2025,
        ),
        (
            "Account,Name,FY25 Debit,FY25 Credit,Ending Balance 6/30/25\n"
            "1010,Cash,60,10,100\n2010,AP,10,60,-100\n",
            None,
        ),
        (
            "Account,Name,Current Period Debit,Current Period Credit,Balance\n"
            "1010,Cash,5,0,100\n2010,AP,0,5,-100\n",
            None,
        ),
        (
            "Account,Name,Current Period Debit,Current Period Credit,YTD Debit,YTD Credit\n"
            "1010,Cash,5,0,100,0\n2010,AP,0,5,0,100\n",
            None,
        ),
        (
            "Account,Name,Current Period Balance,YTD Balance\n1010,Cash,5,100\n2010,AP,-5,-100\n",
            None,
        ),
    ):
        p = tmp_path / f"tb16_{abs(hash((csv_txt, rep_y)))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p, reporting_year=rep_y)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 2. Single-year borderless PDF whose first row contains 'Consolidated', or has a 2-cluster
    #    sub-header ('Assets   (in thousands)', 'Assets   (Unaudited)', 'Assets   Notes'), or
    #    in-table captions ('Reconciliation to the statement of operations') MUST keep CY!
    pdf_cons = tmp_path / "single_yr_consolidated_row.pdf"
    c1 = canvas.Canvas(str(pdf_cons), pagesize=LETTER)
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 740, "Income Statement")
    c1.drawRightString(450, 720, "2025")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 700, "Consolidated revenue")
    c1.drawRightString(450, 700, "500")
    c1.drawString(50, 680, "Operating expenses")
    c1.drawRightString(450, 680, "420")
    c1.drawString(50, 660, "Net income")
    c1.drawRightString(450, 660, "80")
    c1.save()
    b_cons = ingest_pdf_fs(pdf_cons, reporting_year=2025)
    assert [(f.value, f.column) for f in b_cons.figures] == [
        (Decimal("500"), ColumnPeriod.CY),
        (Decimal("420"), ColumnPeriod.CY),
        (Decimal("80"), ColumnPeriod.CY),
    ]

    for sub_right in ("(in thousands)", "(Unaudited)", "Notes"):
        pdf_sub = tmp_path / f"single_yr_sub_{abs(hash(sub_right))}.pdf"
        c2 = canvas.Canvas(str(pdf_sub), pagesize=LETTER)
        c2.setFont("Helvetica-Bold", 10)
        c2.drawString(50, 740, "Balance Sheet")
        c2.drawRightString(450, 720, "2025")
        c2.setFont("Helvetica-Bold", 9)
        c2.drawString(50, 700, "Assets")
        c2.drawString(180, 700, sub_right)
        c2.setFont("Helvetica", 10)
        c2.drawString(50, 680, "Cash")
        c2.drawRightString(450, 680, "100")
        c2.save()
        b_sub = ingest_pdf_fs(pdf_sub, reporting_year=2025)
        assert [(f.value, f.column) for f in b_sub.figures] == [(Decimal("100"), ColumnPeriod.CY)]

    pdf_cap = tmp_path / "single_yr_recon_caption.pdf"
    c3 = canvas.Canvas(str(pdf_cap), pagesize=LETTER)
    c3.setFont("Helvetica-Bold", 10)
    c3.drawString(50, 740, "Note 6 - Cash")
    c3.drawRightString(450, 720, "2025")
    c3.setFont("Helvetica", 10)
    c3.drawString(50, 700, "Reconciliation to the statement of operations")
    c3.drawString(50, 680, "Cash per consolidated balance sheet")
    c3.drawRightString(450, 680, "100")
    c3.save()
    b_cap = ingest_pdf_fs(pdf_cap, reporting_year=2025)
    assert [(f.value, f.column) for f in b_cap.figures] == [(Decimal("100"), ColumnPeriod.CY)]


def test_round17_opus14_ytd_current_activity_tb_and_pdf_bare_year_stop_and_py_only_table(
    tmp_path: Path,
) -> None:
    # 1. Working TB with Beginning/Opening + YTD/Current/Current Year Dr/Cr + Balance
    #    MUST select ending Balance (100/-100), never activity (50/-50)!
    for csv_txt in (
        "Account,Name,Beginning Balance,YTD Debit,YTD Credit,Balance\n"
        "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
        "Account,Name,Opening Balance,YTD Debits,YTD Credits,Balance 12/31/2025\n"
        "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
        "Account,Name,Beginning Balance,Current Debit,Current Credit,Balance\n"
        "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
        "Account,Name,Beginning Balance,Current Year Debit,Current Year Credit,Balance\n"
        "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
    ):
        p = tmp_path / f"tb17_{abs(hash(csv_txt))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p, reporting_year=2025)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 2. Single-year borderless PDF table followed within 12 lines by bare '2025  2024' header
    #    MUST keep CY period on the single-year table!
    pdf_bare = tmp_path / "single_yr_then_bare_2025_2024.pdf"
    c1 = canvas.Canvas(str(pdf_bare), pagesize=LETTER)
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 740, "Income Statement")
    c1.drawRightString(450, 720, "2025")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 700, "Revenue")
    c1.drawRightString(450, 700, "5,000")
    c1.drawString(50, 680, "Net income")
    c1.drawRightString(450, 680, "800")
    c1.setFont("Helvetica-Bold", 10)
    c1.drawString(50, 650, "Supplemental disclosures")
    c1.drawRightString(380, 630, "2025")
    c1.drawRightString(470, 630, "2024")
    c1.setFont("Helvetica", 10)
    c1.drawString(50, 610, "Interest paid")
    c1.drawRightString(380, 610, "400")
    c1.drawRightString(470, 610, "300")
    c1.save()
    b_bare = ingest_pdf_fs(pdf_bare, reporting_year=2025)
    rev_figs = [(f.value, f.column) for f in b_bare.figures if f.label in ("Revenue", "Net income")]
    assert rev_figs == [(Decimal("5000"), ColumnPeriod.CY), (Decimal("800"), ColumnPeriod.CY)]

    # 3. 2024-only table with reporting_year=2025 (no py_year passed) MUST classify as PY, not CY!
    pdf_py = tmp_path / "py_only_2024.pdf"
    c2 = canvas.Canvas(str(pdf_py), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 10)
    c2.drawString(50, 740, "Balance Sheet")
    c2.drawRightString(450, 720, "2024")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 700, "Cash")
    c2.drawRightString(450, 700, "100")
    c2.save()
    b_py = ingest_pdf_fs(pdf_py, reporting_year=2025)
    assert [(f.value, f.column) for f in b_py.figures] == [(Decimal("100"), ColumnPeriod.PY)]

    # 4. In-note captions 'Balance sheet classification' / 'Income statement presentation'
    #    MUST stay under the Note and preserve CY!
    pdf_nc = tmp_path / "note_bs_classification.pdf"
    c3 = canvas.Canvas(str(pdf_nc), pagesize=LETTER)
    c3.setFont("Helvetica-Bold", 10)
    c3.drawString(50, 740, "Note 5 - Leases")
    c3.drawRightString(450, 720, "2025")
    c3.setFont("Helvetica-Bold", 9)
    c3.drawString(50, 700, "Balance sheet classification")
    c3.setFont("Helvetica", 10)
    c3.drawString(50, 680, "ROU asset")
    c3.drawRightString(450, 680, "250")
    c3.save()
    b_nc = ingest_pdf_fs(pdf_nc, reporting_year=2025)
    assert len(b_nc.notes) == 1 and b_nc.notes[0].number == "5"
    assert [(f.value, f.column) for f in b_nc.figures] == [(Decimal("250"), ColumnPeriod.CY)]


def test_round18_opus15_cy_drcr_vs_py_bal_beg_end_bal_multi_year_header_stop_and_company_titles(
    tmp_path: Path,
) -> None:
    from tieout.ingest.common import classify_title
    from tieout.model import StatementType

    # 1. Current Year / YTD / CY / Adjusted Dr/Cr with a prior/unadjusted Balance (no opening col)
    #    AND abbreviated 'Beg Bal | Debit | Credit | End Bal' / 'Ending Bal'
    for csv_txt, rep_y in (
        (
            "Account,Name,Current Year Debit,Current Year Credit,2024 Balance\n"
            "1010,Cash,100,0,70\n2010,AP,0,100,-70\n",
            None,
        ),
        (
            "Account,Name,Current Year Debit,Current Year Credit,Balance 12/31/2024\n"
            "1010,Cash,100,0,70\n2010,AP,0,100,-70\n",
            None,
        ),
        (
            "Account,Name,YTD Debit,YTD Credit,Balance 12/31/2024\n"
            "1010,Cash,100,0,70\n2010,AP,0,100,-70\n",
            None,
        ),
        (
            "Account,Name,CY Debit,CY Credit,2024 Balance\n1010,Cash,100,0,70\n2010,AP,0,100,-70\n",
            None,
        ),
        (
            "Account,Name,Adjusted Debit,Adjusted Credit,Unadjusted Balance\n"
            "1010,Cash,100,0,70\n2010,AP,0,100,-70\n",
            2025,
        ),
        (
            "Account,Name,Beg Bal,Debit,Credit,End Bal\n"
            "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
            None,
        ),
        (
            "Account,Name,Beginning Balance,Debit,Credit,Ending Bal\n"
            "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
            None,
        ),
    ):
        p = tmp_path / f"tb18_{abs(hash((csv_txt, rep_y)))}.csv"
        p.write_text(csv_txt, encoding="utf-8")
        _d, accts = ingest_trial_balance(p, reporting_year=rep_y)
        assert {a.number: a.balance for a in accts} == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, csv_txt

    # 2. Single-year PDF followed by labelled 2-year headers ('(in thousands)  2025  2024',
    #    'December 31,  2025  2024', 'Years ended December 31,  2025  2024',
    #    'Description  2025  2024', 'Supplemental disclosures  2025  2024') MUST keep CY!
    for lead in (
        "(in thousands)",
        "December 31,",
        "Years ended December 31,",
        "Description",
        "Supplemental disclosures",
    ):
        pdf_p = tmp_path / f"lead_2yr_{abs(hash(lead))}.pdf"
        c1 = canvas.Canvas(str(pdf_p), pagesize=LETTER)
        c1.setFont("Helvetica-Bold", 10)
        c1.drawString(50, 740, "Income Statement")
        c1.drawRightString(450, 720, "2025")
        c1.setFont("Helvetica", 10)
        c1.drawString(50, 700, "Revenue")
        c1.drawRightString(450, 700, "5,000")
        c1.drawString(50, 680, "Net income")
        c1.drawRightString(450, 680, "800")
        c1.setFont("Helvetica-Bold", 10)
        c1.drawString(50, 650, lead)
        c1.drawRightString(380, 650, "2025")
        c1.drawRightString(470, 650, "2024")
        c1.setFont("Helvetica", 10)
        c1.drawString(50, 630, "Interest paid")
        c1.drawRightString(380, 630, "400")
        c1.drawRightString(470, 630, "300")
        c1.save()
        b = ingest_pdf_fs(pdf_p, reporting_year=2025)
        rev = [(f.value, f.column) for f in b.figures if f.label in ("Revenue", "Net income")]
        assert rev == [(Decimal("5000"), ColumnPeriod.CY), (Decimal("800"), ColumnPeriod.CY)], lead

    # 3. Genuine statement titles with 'Impact' in company name or 'and Supplemental Disclosures'
    #    MUST classify as face statements (NOT downgraded to OTHER)!
    assert classify_title("Impact Holdings, Inc. Balance Sheets")[1] is StatementType.BALANCE_SHEET
    assert (
        classify_title("Impact Holdings, Inc. Consolidated Statements of Operations")[1]
        is StatementType.INCOME_STATEMENT
    )
    assert (
        classify_title("Apex Co Statements of Cash Flows and Supplemental Disclosures")[1]
        is StatementType.CASH_FLOW
    )
    assert (
        classify_title(
            "Unaudited Condensed Combined Statements of Cash Flows and Supplemental Disclosure"
        )[1]
        is StatementType.CASH_FLOW
    )
    assert classify_title("Balance sheet classification")[1] is StatementType.OTHER
    assert classify_title("Income statement presentation")[1] is StatementType.OTHER


def test_round19_opus16_prior_prev_start_working_tb_adj_bal_and_leading_qualifier_note_captions(
    tmp_path: Path,
) -> None:
    from tieout.ingest.common import classify_title
    from tieout.model import StatementType

    # 1. Working TB with Prior/Previous/Prev/Starting/Start/Last/PY/Forward Balance +
    #    Current/YTD/CY/Current Year Dr/Cr + Balance/Bal MUST pick right-hand Balance (100/-100)!
    for open_hdr in (
        "Prior Balance",
        "Previous Balance",
        "Prev Balance",
        "Starting Balance",
        "Start Balance",
        "Last Balance",
        "PY Balance",
    ):
        for act_pref in ("Current", "YTD", "CY", "Current Year"):
            for end_hdr in ("Balance", "Bal"):
                csv_txt = (
                    f"Account,Name,{open_hdr},{act_pref} Debit,{act_pref} Credit,{end_hdr}\n"
                    "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n"
                )
                p = tmp_path / f"tb19_{abs(hash(csv_txt))}.csv"
                p.write_text(csv_txt, encoding="utf-8")
                _d, accts = ingest_trial_balance(p, reporting_year=2025)
                assert {a.number: a.balance for a in accts} == {
                    "1010": Decimal("100"),
                    "2010": Decimal("-100"),
                }, csv_txt

    # 'Unadj Bal, AJE Dr, AJE Cr, Adj Bal' MUST pick Adj Bal (100/-100), not Unadj Bal!
    p_adj = tmp_path / "tb19_adj_bal.csv"
    p_adj.write_text(
        "Account,Name,Unadj Bal,AJE Dr,AJE Cr,Adj Bal\n"
        "1010,Cash,50,60,10,100\n2010,AP,-50,10,60,-100\n",
        encoding="utf-8",
    )
    _d, accts_adj = ingest_trial_balance(p_adj)
    assert {a.number: a.balance for a in accts_adj} == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }

    # 2. Leading-qualifier note captions MUST classify as OTHER (stay inside Note, NEVER merge
    #    into face statements!), while company-name titles stay face statements!
    for cap in (
        "Impact of adoption on the consolidated balance sheets",
        "Impact on consolidated balance sheet",
        "Effect on balance sheet",
        "Location of leases in the balance sheet",
        "Effect of adoption on consolidated statements of operations",
        "Supplemental cash flow disclosures",
        "Supplemental disclosures of cash flow information",
    ):
        assert classify_title(cap)[1] is StatementType.OTHER, cap

    pdf_note_imp = tmp_path / "note2_adoption_impact.pdf"
    c = canvas.Canvas(str(pdf_note_imp), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Consolidated Balance Sheets")
    c.setFont("Helvetica-Bold", 10)
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Total assets")
    c.drawRightString(380, 700, "500")
    c.drawRightString(470, 700, "450")
    c.showPage()
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Note 2: Adoption of New Standard")
    c.setFont("Helvetica-Bold", 10)
    c.drawString(50, 720, "Impact of adoption on the consolidated balance sheets")
    c.drawRightString(380, 700, "2025")
    c.drawRightString(470, 700, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 680, "Total assets")
    c.drawRightString(380, 680, "77")
    c.drawRightString(470, 680, "66")
    c.save()
    b_ni = ingest_pdf_fs(pdf_note_imp, reporting_year=2025)
    bs_stmts = [s for s in b_ni.statements if s.statement_type is StatementType.BALANCE_SHEET]
    assert len(bs_stmts) == 1 and len(bs_stmts[0].table_ids) == 1
    assert len(b_ni.notes) == 1 and b_ni.notes[0].number == "2"

    # 3. Single-year PDF followed by 'FY2025  FY2024', '12/31/2025  12/31/2024', or
    #    'For the 12 months ended  2025  2024' MUST preserve CY!
    for hdr_2 in (
        "FY2025  FY2024",
        "12/31/2025  12/31/2024",
        "For the 12 months ended  2025  2024",
    ):
        pdf_h2 = tmp_path / f"single_yr_h2_{abs(hash(hdr_2))}.pdf"
        c2 = canvas.Canvas(str(pdf_h2), pagesize=LETTER)
        c2.setFont("Helvetica-Bold", 10)
        c2.drawString(50, 740, "Income Statement")
        c2.drawRightString(450, 720, "2025")
        c2.setFont("Helvetica", 10)
        c2.drawString(50, 700, "Revenue")
        c2.drawRightString(450, 700, "5,000")
        c2.setFont("Helvetica-Bold", 10)
        parts = hdr_2.split("  ")
        if len(parts) == 3:
            c2.drawString(50, 660, parts[0])
            c2.drawRightString(380, 660, parts[1])
            c2.drawRightString(470, 660, parts[2])
        else:
            c2.drawRightString(380, 660, parts[0])
            c2.drawRightString(470, 660, parts[1])
        c2.setFont("Helvetica", 10)
        c2.drawString(50, 640, "Interest paid")
        c2.drawRightString(380, 640, "400")
        c2.drawRightString(470, 640, "300")
        c2.save()
        b_h2 = ingest_pdf_fs(pdf_h2, reporting_year=2025)
        rev = [(f.value, f.column) for f in b_h2.figures if f.label == "Revenue"]
        assert rev == [(Decimal("5000"), ColumnPeriod.CY)], hdr_2


def test_round3_xlsx_scientific_notation_array_formulas_dates_shifted_col_and_units(
    tmp_path: Path,
) -> None:
    import datetime
    import zipfile

    from openpyxl.worksheet.formula import ArrayFormula

    from tieout.ingest.numbers import detect_unit
    from tieout.model import PresentationUnit

    # Unit phrases: (in 000s), (000s omitted), ($ thousands)
    for txt in ("(in 000s)", "(000s omitted)", "($ thousands)"):
        assert detect_unit(txt) is PresentationUnit.THOUSANDS

    # Exact-XML scientific notation in TB & FS (Excel formula residue + large exponent)
    tb_wb = openpyxl.Workbook()
    tb_ws = tb_wb.active
    assert tb_ws is not None
    tb_ws.append(["Account", "Name", "Balance"])
    tb_ws.append(["1010", "Cash", 100])
    tb_ws.append(["2010", "Rounding residue", 1])
    tb_ws.append(["3010", "Equity", -100])
    raw_tb = tmp_path / "sci_tb_raw.xlsx"
    tb_wb.save(raw_tb)
    sci_tb = tmp_path / "sci_tb.xlsx"
    with zipfile.ZipFile(raw_tb, "r") as zin, zipfile.ZipFile(sci_tb, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = (
                    data.decode("utf-8")
                    .replace("<v>1</v>", "<v>5.8207660913467407E-11</v>", 1)
                    .encode("utf-8")
                )
            zout.writestr(item, data)
    _doc, accts = ingest_trial_balance(sci_tb)
    by_no = {a.number: a.balance for a in accts}
    assert by_no["2010"] == Decimal("5.8207660913467407E-11")

    # FS with scientific notation, date cell (must NOT become 46934), shifted col B, header unit
    fs_wb = openpyxl.Workbook()
    fs_ws = fs_wb.active
    assert fs_ws is not None
    fs_ws.title = "Balance Sheet"
    fs_ws.append([None, "Line Item (in thousands)", "2025", "Maturity Date"])
    fs_ws.append([None, "Goodwill", 1, datetime.date(2028, 6, 30)])
    raw_fs = tmp_path / "sci_fs_raw.xlsx"
    fs_wb.save(raw_fs)
    sci_fs = tmp_path / "sci_fs.xlsx"
    with zipfile.ZipFile(raw_fs, "r") as zin, zipfile.ZipFile(sci_fs, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data.decode("utf-8").replace("<v>1</v>", "<v>1.5E+20</v>", 1).encode("utf-8")
            zout.writestr(item, data)
    bundle, _pdf = ingest_xlsx_fs(sci_fs)
    assert len(bundle.figures) == 1
    assert bundle.figures[0].label == "Goodwill"
    assert bundle.figures[0].value == Decimal("1.5E+20")
    assert bundle.figures[0].unit is PresentationUnit.THOUSANDS

    # Uncached ArrayFormula in TB XLSX MUST raise ValueError (never silently 0)
    arr_wb = openpyxl.Workbook()
    arr_ws = arr_wb.active
    assert arr_ws is not None
    arr_ws.append(["Account", "Name", "Balance"])
    arr_ws["A2"] = "1010"
    arr_ws["B2"] = "Cash"
    arr_ws["C2"] = ArrayFormula("C2:C2", "=SUM(100,200)")
    arr_path = tmp_path / "array_tb.xlsx"
    arr_wb.save(arr_path)
    with pytest.raises(ValueError, match="Uncached Excel formula"):
        ingest_trial_balance(arr_path)


def test_round3_aje_status_headers_continuation_lines_and_tb_blank_acct(tmp_path: Path) -> None:
    # Headers with punctuation / synonyms ('Posted?', 'Status:', 'Type') MUST be detected
    for hdr, val in [("Posted?", "No"), ("Status:", "No"), ("Type", "Proposed")]:
        aje_csv = tmp_path / f"aje_{val}_{hdr.replace('?', '').replace(':', '')}.csv"
        aje_csv.write_text(
            f"Entry,{hdr},Account,Debit,Credit,Description\n"
            f"AJE-1,{val},1010,100,0,First line\n"
            f",,1200,0,100,Continuation line with blank entry and status\n",
            encoding="utf-8",
        )
        _doc, ajes = ingest_ajes(aje_csv)
        assert len(ajes) == 1
        assert ajes[0].status is AJEStatus.PROPOSED
        assert len(ajes[0].lines) == 2

    # TB row with monetary balance but blank account number MUST raise ValueError
    bad_tb = tmp_path / "blank_acct_tb.csv"
    bad_tb.write_text("Account,Name,Balance\n,Missing Acct Cash,500\n", encoding="utf-8")
    with pytest.raises(ValueError, match="missing an account number"):
        ingest_trial_balance(bad_tb)


def test_round3_pdf_mixed_ruled_borderless_unit_subtitle_and_multi_notes(tmp_path: Path) -> None:
    from reportlab.platypus import SimpleDocTemplate, TableStyle
    from reportlab.platypus import Table as RLTable

    # 1. Ruled table with "(in thousands)" subtitle above it MUST preserve Balance Sheet & Note 5
    pdf_sub = tmp_path / "unit_subtitle.pdf"
    doc = SimpleDocTemplate(str(pdf_sub), pagesize=LETTER)
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph

    styles = getSampleStyleSheet()
    t1 = RLTable([["Line Item", "2025", "2024"], ["Cash", "100", "90"]])
    t1.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, (0, 0, 0))]))
    t2 = RLTable([["Line Item", "2025", "2024"], ["Product Revenue", "500", "450"]])
    t2.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, (0, 0, 0))]))
    doc.build(
        [
            Paragraph("Balance Sheet", styles["Heading2"]),
            Paragraph("(in thousands)", styles["Normal"]),
            t1,
            Paragraph("Note 5 - Revenue", styles["Heading2"]),
            Paragraph("(in thousands)", styles["Normal"]),
            t2,
        ]
    )
    b_sub = ingest_pdf_fs(pdf_sub)
    assert any(s.statement_type is StatementType.BALANCE_SHEET for s in b_sub.statements)
    assert len(b_sub.notes) == 1
    assert b_sub.notes[0].number == "5"
    assert all(f.unit.value == "thousands" for f in b_sub.figures)

    # 2. Mixed page: borderless Balance Sheet + ruled Note table on the SAME page
    pdf_mix = tmp_path / "mixed_page.pdf"
    c = canvas.Canvas(str(pdf_mix), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Balance Sheet")
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Cash")
    c.drawRightString(380, 700, "1,200")
    c.drawRightString(470, 700, "1,000")
    # Ruled table lower on same page
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 560, "Note 3 - Debt")
    c.rect(50, 500, 300, 40)
    c.line(50, 520, 350, 520)
    c.line(220, 500, 220, 540)
    c.setFont("Helvetica", 10)
    c.drawString(55, 526, "Facility")
    c.drawString(230, 526, "2025")
    c.drawString(55, 506, "Term Loan")
    c.drawString(230, 506, "500")
    c.save()
    b_mix = ingest_pdf_fs(pdf_mix)
    labels_mix = {f.label for f in b_mix.figures}
    assert "Cash" in labels_mix
    assert "Term Loan" in labels_mix

    # 3. Two borderless notes on one page MUST split into Note 5 and Note 6 (no 2025/2024 figures!)
    pdf_multi = tmp_path / "two_borderless_notes.pdf"
    c2 = canvas.Canvas(str(pdf_multi), pagesize=LETTER)
    c2.setFont("Helvetica-Bold", 11)
    c2.drawString(50, 740, "Note 5 - Revenue")
    c2.drawString(280, 720, "December 31, 2025")
    c2.drawString(420, 720, "2024")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 700, "Service revenue")
    c2.drawRightString(350, 700, "800")
    c2.drawRightString(450, 700, "700")
    c2.setFont("Helvetica-Bold", 11)
    c2.drawString(50, 640, "Note 6 - Leases")
    c2.drawString(280, 620, "December 31, 2025")
    c2.drawString(420, 620, "2024")
    c2.setFont("Helvetica", 10)
    c2.drawString(50, 600, "Lease liability")
    c2.drawRightString(350, 600, "300")
    c2.drawRightString(450, 600, "250")
    c2.save()
    b_multi = ingest_pdf_fs(pdf_multi)
    assert {n.number for n in b_multi.notes} == {"5", "6"}
    assert all(f.value not in (Decimal("2025"), Decimal("2024")) for f in b_multi.figures)
    lease_figs = [f for f in b_multi.figures if "lease" in f.label.lower()]
    assert lease_figs and all(f.statement_or_note_id.endswith("_note_6") for f in lease_figs)


def test_round3_engine_no_tb_with_ajes_dup_tb_refs_date_rollforward_and_zero_figs() -> None:
    from tieout.engine import check_fs_to_tb, check_rollforward, check_tb_integrity
    from tieout.model import AJE, AJELine, PresentationUnit, RunSettings, TBAccount

    loc_d = SourceLocation(document_id="doc_draft", file_name="d.pdf")
    loc_py = SourceLocation(document_id="doc_py", file_name="py.pdf")

    # 1. AJEs without TB: FS_TO_TB -> Not performed (no false exception), unbalanced AJE caught
    f_cash = Figure(id="f_cash", value=Decimal("1000"), label="Cash", source_location=loc_d)
    run_no_tb = TieOutRun(
        run_id="r_no_tb_aje",
        settings=RunSettings(unit=PresentationUnit.DOLLARS, tolerance=Decimal("1")),
        figures=[f_cash],
        ajes=[
            AJE(
                id="aje_1",
                entry_number="AJE-1",
                status=AJEStatus.POSTED,
                lines=[
                    AJELine(account_number="1010", debit=Decimal("50"), credit=Decimal("0")),
                    AJELine(account_number="2010", debit=Decimal("0"), credit=Decimal("75")),
                ],
            )
        ],
    )
    m_tb = Mapping(
        id="m_tb",
        from_ids=["f_cash"],
        to_ids=["tb_1010"],
        relation=MappingRelation.FS_TO_TB,
        confidence=0.95,
    )
    res_no_tb = check_fs_to_tb(run_no_tb, m_tb, "CHK-1")
    assert res_no_tb.status is CheckStatus.NOT_PERFORMED
    assert "Trial balance not provided" in res_no_tb.reason

    tb_int = check_tb_integrity(run_no_tb, 1)
    assert any(c.status is CheckStatus.EXCEPTION and "AJE-1" in c.description for c in tb_int)
    assert any(
        c.status is CheckStatus.NOT_PERFORMED and "post-AJE" in c.description for c in tb_int
    )

    # 2. Duplicate TB account reference (e.g. ["tb_1010", "1010"]) MUST NOT double-count into Pass
    run_dup_ref = TieOutRun(
        run_id="r_dup_ref",
        figures=[Figure(id="f_200", value=Decimal("200"), label="Cash", source_location=loc_d)],
        tb_accounts=[TBAccount(id="tb_1010", number="1010", name="Cash", balance=Decimal("100"))],
    )
    m_dup_ref = Mapping(
        id="m_dup_ref",
        from_ids=["f_200"],
        to_ids=["tb_1010", "1010"],
        relation=MappingRelation.FS_TO_TB,
        confidence=0.95,
    )
    assert check_fs_to_tb(run_dup_ref, m_dup_ref, "CHK-2").status is CheckStatus.NOT_PERFORMED

    # 3. Date-headed roll-forward with Additions listed BEFORE Opening MUST still pick Opening
    f_add = Figure(
        id="f_add",
        value=Decimal("100"),
        label="Equipment",
        column=ColumnPeriod.MOVEMENT,
        column_header="Additions",
        source_location=loc_d,
    )
    f_open = Figure(
        id="f_open",
        value=Decimal("500"),
        label="Equipment",
        column=ColumnPeriod.PY,
        column_header="Balance, December 31, 2024",
        source_location=loc_d,
    )
    f_close = Figure(
        id="f_close",
        value=Decimal("600"),
        label="Equipment",
        column=ColumnPeriod.CY,
        column_header="Balance, December 31, 2025",
        source_location=loc_d,
    )
    f_py = Figure(id="f_py", value=Decimal("500"), label="Equipment", source_location=loc_py)
    run_rf = TieOutRun(run_id="r_rf_date", figures=[f_add, f_open, f_close, f_py])
    m_rf = Mapping(
        id="m_rf",
        from_ids=["f_add", "f_open"],
        to_ids=["f_close"],
        relation=MappingRelation.ROLLFORWARD,
        confidence=0.95,
        metadata={"py_closing_id": "f_py"},
    )
    rf_res = check_rollforward(run_rf, m_rf, 1)
    assert all(r.status is CheckStatus.PASS for r in rf_res)

    # 4. Zero-figure draft MUST still emit Not Performed records for core check families
    run_zero = TieOutRun(run_id="r_zero")
    zero_checks = run_tie_engine(run_zero)
    zero_types = {c.check_type for c in zero_checks if c.status is CheckStatus.NOT_PERFORMED}
    for req in (
        CheckType.FOOTING,
        CheckType.BALANCE_SHEET_BALANCE,
        CheckType.CASH_AGREEMENT,
        CheckType.NET_INCOME_AGREEMENT,
        CheckType.RETAINED_EARNINGS,
    ):
        assert req in zero_types
