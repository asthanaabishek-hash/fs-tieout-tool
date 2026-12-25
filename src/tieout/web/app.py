"""Thin localhost web UI over the tieout pipeline (Milestone M6, Section 5).

No tie-out math lives here: all execution goes through
``tieout.pipeline`` and all review decisions through ``tieout.mapping.review``.
The server refuses to bind anywhere except localhost.
"""

from __future__ import annotations

import re
import shutil
import tempfile
import threading
import uuid
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Literal
from urllib.parse import urlparse

import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.trustedhost import TrustedHostMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from pydantic import BaseModel, ValidationError

from tieout.ingest.ocr import (
    OCRBackendInfo,
    inspect_pdf,
    install_ocr_backend,
    list_ocr_backends,
)
from tieout.mapping.review import (
    apply_review_decision,
    describe_item_id,
    get_pending_mappings,
)
from tieout.model import (
    DISCLAIMER,
    TOOL_VERSION,
    DocumentKind,
    Figure,
    LLMProvider,
    Mapping,
    PresentationUnit,
    RunSettings,
    TBAccount,
    TieOutRun,
)
from tieout.pipeline import (
    EXCEL_FILENAME,
    MARKED_PDF_FILENAME,
    RUN_STATE_FILENAME,
    RunSummary,
    execute_run,
    rerun_existing,
    summarize_run,
)

_RUN_ID_RE = re.compile(r"^[A-Za-z0-9_-]+$")
_ALLOWED_HOSTS = frozenset({"127.0.0.1", "localhost", "::1"})
_ALLOWED_PROVIDERS = frozenset({"ollama", "gemini", "anthropic", "openai"})
_STATIC_INDEX = Path(__file__).parent / "static" / "index.html"


class ReviewRequest(BaseModel):
    """JSON body for a human mapping-review decision."""

    action: Literal["accept", "reject", "edit"]
    from_ids: list[str] | None = None
    to_ids: list[str] | None = None
    signs: dict[str, int] | None = None
    rationale: str | None = None


class InstallOCRRequest(BaseModel):
    """JSON body for a consent-gated OCR backend installation request."""

    backend: str
    consent: bool = False


def _web_ocr_backends() -> list[OCRBackendInfo]:
    """Return OCR backends exposed by the web UI, excluding the CLI-only command backend."""
    return [info for info in list_ocr_backends() if info.name != "command"]


def _backend_info_payload(info: OCRBackendInfo) -> dict[str, Any]:
    return {
        "name": info.name,
        "display_name": info.display_name,
        "description": info.description,
        "supports_tables": info.supports_tables,
        "available": info.available,
        "installable": info.installable,
        "pip_packages": list(info.pip_packages),
        "approx_size_mb": info.approx_size_mb,
        "install_hint": info.install_hint,
    }


def _ocr_backend_names() -> tuple[list[str], list[str]]:
    infos = _web_ocr_backends()
    installed = [info.name for info in infos if info.available and info.name != "command"]
    installable = [info.name for info in infos if info.installable and not info.available]
    return installed, installable


def _validate_run_id(run_id: str) -> str:
    if not _RUN_ID_RE.fullmatch(run_id):
        raise HTTPException(status_code=400, detail=f"Invalid run_id: {run_id!r}")
    return run_id


def _run_dir(workspace: Path, run_id: str) -> Path:
    return workspace / _validate_run_id(run_id)


def _load_run(run_dir: Path) -> TieOutRun:
    run_path = run_dir / RUN_STATE_FILENAME
    if not run_path.exists():
        raise HTTPException(status_code=404, detail=f"Run not found: {run_dir.name!r}")
    try:
        return TieOutRun.load(run_path)
    except (ValueError, OSError) as exc:
        raise HTTPException(status_code=400, detail=f"Corrupt run state: {exc}") from None


def _summary_payload(summary: RunSummary) -> dict[str, Any]:
    return {
        "run_id": summary.run_id,
        "total_checks": summary.total_checks,
        "total": summary.total_checks,
        "passed": summary.passed,
        "pass": summary.passed,
        "pass_count": summary.passed,
        "rounding": summary.rounding,
        "rounding_count": summary.rounding,
        "exceptions": summary.exceptions,
        "exception_count": summary.exceptions,
        "not_performed": summary.not_performed,
        "not_performed_count": summary.not_performed,
        "pending_review": summary.pending_review,
        "pending_count": summary.pending_review,
    }


def _figure_label(fig: Figure) -> str:
    col = fig.column_header or fig.column.value
    return f"{fig.label} [{fig.section or fig.statement_or_note_id} / {col}] ({fig.id})"


def _tb_account_label(acct: TBAccount) -> str:
    ls = f" / {acct.lead_sheet_ref}" if acct.lead_sheet_ref else ""
    return f"TB {acct.number} {acct.name}{ls} ({acct.id})"


def _label_lookup(run: TieOutRun) -> dict[str, str]:
    """Build O(N + M) ID-to-label map matching ``describe_item_id`` precedence."""
    lookup: dict[str, str] = {}
    for fig in run.figures:
        lookup.setdefault(fig.id, _figure_label(fig))
    for acct in run.tb_accounts:
        lookup.setdefault(acct.id, _tb_account_label(acct))
    for acct in run.tb_accounts:
        lookup.setdefault(acct.number, _tb_account_label(acct))
    return lookup


def _describe_with_lookup(
    run: TieOutRun,
    item_id: str,
    label_lookup: dict[str, str] | None,
) -> str:
    if label_lookup is not None:
        return label_lookup.get(item_id, item_id)
    return describe_item_id(run, item_id)


def _mapping_payload(
    run: TieOutRun,
    mapping: Mapping,
    *,
    label_lookup: dict[str, str] | None = None,
) -> dict[str, Any]:
    return {
        "id": mapping.id,
        "mapping_id": mapping.id,
        "relation": mapping.relation.value,
        "confidence": mapping.confidence,
        "status": mapping.status.value,
        "decided_by": mapping.decided_by.value,
        "rationale": mapping.rationale,
        "from_ids": list(mapping.from_ids),
        "from_labels": [_describe_with_lookup(run, fid, label_lookup) for fid in mapping.from_ids],
        "to_ids": list(mapping.to_ids),
        "to_labels": [_describe_with_lookup(run, tid, label_lookup) for tid in mapping.to_ids],
        "signs": dict(mapping.signs),
    }


def _pending_payloads(
    run: TieOutRun,
    *,
    label_lookup: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    return [_mapping_payload(run, m, label_lookup=label_lookup) for m in get_pending_mappings(run)]


def _candidates_payload(run: TieOutRun) -> dict[str, list[dict[str, Any]]]:
    figures: list[dict[str, Any]] = [
        {
            "id": fig.id,
            "label": _figure_label(fig),
            "name": fig.label,
            "section": fig.section,
            "statement_or_note_id": fig.statement_or_note_id,
            "column_header": fig.column_header,
            "column": fig.column.value,
        }
        for fig in run.figures
    ]
    tb_accounts: list[dict[str, Any]] = [
        {
            "id": acct.id,
            "label": _tb_account_label(acct),
            "number": acct.number,
            "name": acct.name,
            "lead_sheet_ref": acct.lead_sheet_ref,
        }
        for acct in run.tb_accounts
    ]
    return {"figures": figures, "tb_accounts": tb_accounts}


def _run_payload(
    run: TieOutRun,
    run_id: str,
    summary: RunSummary,
    *,
    warnings: list[str] | None = None,
) -> dict[str, Any]:
    candidates = _candidates_payload(run)
    labels = _label_lookup(run)
    excel_url = f"/api/runs/{run_id}/download/excel"
    pdf_url = f"/api/runs/{run_id}/download/pdf"
    draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
    ocr_docs = [doc for doc in run.documents if bool(doc.metadata.get("ocr_used"))]
    ocr_used = bool(ocr_docs)
    draft_used_ocr = bool(draft_doc and draft_doc.metadata.get("ocr_used"))
    if ocr_used and not draft_used_ocr:
        extraction_method = str(ocr_docs[0].metadata.get("extraction_method", "builtin"))
    elif draft_doc is not None:
        extraction_method = str(draft_doc.metadata.get("extraction_method", "builtin"))
    else:
        extraction_method = "builtin"
    return {
        "run_id": run_id,
        "summary": _summary_payload(summary),
        "warnings": list(warnings or []),
        "ocr_used": ocr_used,
        "extraction_method": extraction_method,
        "pending_mappings": _pending_payloads(run, label_lookup=labels),
        "figures": candidates["figures"],
        "tb_accounts": candidates["tb_accounts"],
        "candidates": candidates,
        "download_urls": {"excel": excel_url, "pdf": pdf_url},
        "excel_download_url": excel_url,
        "pdf_download_url": pdf_url,
        "disclaimer": DISCLAIMER,
    }


def _save_upload(upload: UploadFile | None, dest_dir: Path, slot_name: str) -> Path | None:
    if upload is None or not upload.filename:
        return None
    # Isolate each upload slot in its own subdirectory so same-named files never collide
    slot_dir = dest_dir / slot_name
    slot_dir.mkdir(parents=True, exist_ok=True)
    safe_name = Path(upload.filename).name or slot_name
    dest = slot_dir / safe_name
    with dest.open("wb") as out:
        shutil.copyfileobj(upload.file, out)
    return dest


def _summary_for(run: TieOutRun, run_dir: Path) -> RunSummary:
    return summarize_run(
        run,
        run_dir,
        excel_path=run_dir / EXCEL_FILENAME,
        marked_pdf_path=run_dir / MARKED_PDF_FILENAME,
    )


def create_app(
    workspace_dir: Path | None = None,
    provider_override: LLMProvider | None = None,
) -> FastAPI:
    """Create the strictly offline localhost FastAPI app."""
    workspace = workspace_dir if workspace_dir is not None else Path.cwd() / "results"
    fastapi_app = FastAPI(
        title="tieout",
        version=TOOL_VERSION,
        docs_url=None,
        redoc_url=None,
        openapi_url=None,
    )
    fastapi_app.add_middleware(
        TrustedHostMiddleware,
        allowed_hosts=["localhost", "127.0.0.1", "[::1]"],
    )

    @fastapi_app.middleware("http")
    async def csrf_protection(request: Request, call_next: Any) -> Any:
        if request.method not in {"GET", "HEAD", "OPTIONS"}:
            sec_fetch_site = request.headers.get("sec-fetch-site")
            if sec_fetch_site is not None and sec_fetch_site.strip().lower() not in {
                "same-origin",
                "none",
            }:
                return JSONResponse(
                    status_code=403,
                    content={"detail": "Cross-origin request blocked (Sec-Fetch-Site)."},
                )
            host_header = request.headers.get("host")
            host_norm = host_header.strip().lower() if host_header else None
            origin = request.headers.get("origin")
            if origin is not None:
                origin_stripped = origin.strip()
                if origin_stripped.lower() == "null":
                    return JSONResponse(
                        status_code=403,
                        content={"detail": "Cross-origin request blocked (Origin)."},
                    )
                parsed_origin = urlparse(origin_stripped)
                if (
                    parsed_origin.scheme not in {"http", "https"}
                    or (parsed_origin.hostname or "").lower() not in _ALLOWED_HOSTS
                    or (host_norm is not None and parsed_origin.netloc.lower() != host_norm)
                ):
                    return JSONResponse(
                        status_code=403,
                        content={"detail": "Cross-origin request blocked (Origin)."},
                    )
            elif sec_fetch_site is None:
                referer = request.headers.get("referer")
                if referer is not None:
                    parsed_referer = urlparse(referer.strip())
                    if (
                        parsed_referer.scheme not in {"http", "https"}
                        or (parsed_referer.hostname or "").lower() not in _ALLOWED_HOSTS
                        or (host_norm is not None and parsed_referer.netloc.lower() != host_norm)
                    ):
                        return JSONResponse(
                            status_code=403,
                            content={"detail": "Cross-origin request blocked (Referer)."},
                        )
        return await call_next(request)

    fastapi_app.state.workspace_dir = workspace
    fastapi_app.state.provider_override = provider_override

    locks_guard = threading.Lock()
    run_locks: dict[str, threading.Lock] = {}
    fastapi_app.state.run_locks_guard = locks_guard
    fastapi_app.state.run_locks = run_locks

    def _lock_for_run(run_id: str) -> threading.Lock:
        _validate_run_id(run_id)
        lock = run_locks.get(run_id)
        if lock is not None:
            return lock
        with locks_guard:
            lock = run_locks.get(run_id)
            if lock is None:
                lock = threading.Lock()
                run_locks[run_id] = lock
            return lock

    @fastapi_app.get("/", response_class=HTMLResponse)
    def index() -> HTMLResponse:
        if not _STATIC_INDEX.exists():
            raise HTTPException(status_code=404, detail="UI not found")
        return HTMLResponse(content=_STATIC_INDEX.read_text(encoding="utf-8"))

    @fastapi_app.get("/api/health")
    def health() -> dict[str, str]:
        return {"status": "ok", "version": TOOL_VERSION, "disclaimer": DISCLAIMER}

    @fastapi_app.get("/api/ocr/backends")
    def ocr_backends() -> dict[str, Any]:
        return {"backends": [_backend_info_payload(b) for b in _web_ocr_backends()]}

    @fastapi_app.post("/api/pdf/inspect")
    def inspect_pdf_upload(file: UploadFile = File(...)) -> dict[str, Any]:
        safe_name = Path(file.filename or "upload").name or "upload"
        with tempfile.TemporaryDirectory(prefix="tieout_inspect_") as tmp_str:
            dest = Path(tmp_str) / safe_name
            with dest.open("wb") as out:
                shutil.copyfileobj(file.file, out)
            if not safe_name.lower().endswith(".pdf"):
                installed, installable = _ocr_backend_names()
                return {
                    "is_pdf": False,
                    "file_name": safe_name,
                    "layout_mode": "native_document",
                    "is_scanned": False,
                    "has_bordered_tables": True,
                    "installed_backends": installed,
                    "installable_backends": installable,
                    "recommended_backend": None,
                    "message": (
                        "Native document format — table structure will be extracted directly "
                        "without OCR."
                    ),
                }
            try:
                result = inspect_pdf(dest)
            except Exception as exc:
                raise HTTPException(
                    status_code=400, detail=f"Could not inspect PDF: {exc}"
                ) from None
        return {
            "is_pdf": True,
            "file_name": result.file_name,
            "page_count": result.page_count,
            "is_scanned": result.is_scanned,
            "scanned_pages": result.scanned_pages,
            "has_bordered_tables": result.has_bordered_tables,
            "layout_mode": result.layout_mode,
            "installed_backends": [
                b.name for b in result.installed_backends if b.name != "command"
            ],
            "installable_backends": [
                b.name for b in result.installable_backends if b.name != "command"
            ],
            "recommended_backend": result.recommended_backend,
            "message": result.message,
        }

    @fastapi_app.post("/api/ocr/install")
    def install_ocr(payload: InstallOCRRequest) -> dict[str, Any]:
        if not payload.consent:
            raise HTTPException(
                status_code=400,
                detail=(
                    "Explicit user consent (consent=true) is required before installing "
                    "an OCR backend."
                ),
            )
        try:
            ok, msg = install_ocr_backend(payload.backend, consent=True)
        except PermissionError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from None
        except ValueError as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from None
        return {
            "ok": ok,
            "backend": payload.backend.strip().lower(),
            "message": msg,
            "backends": [_backend_info_payload(b) for b in _web_ocr_backends()],
        }

    @fastapi_app.post("/api/runs")
    def create_run(
        draft_fs: UploadFile = File(...),
        py_fs: UploadFile | None = File(None),
        tb: UploadFile | None = File(None),
        aje: UploadFile | None = File(None),
        policies: UploadFile | None = File(None),
        reporting_date: str = Form(""),
        py_date: str = Form(""),
        unit: str = Form("dollars"),
        tolerance: str = Form(""),
        provider: str = Form("ollama"),
        model: str = Form(""),
        confidence_threshold: float = Form(0.85),
        tb_balance_col: str = Form(""),
        tb_debit_col: str = Form(""),
        tb_credit_col: str = Form(""),
        ocr_backend: str = Form(""),
        ocr_command: str = Form(""),
    ) -> dict[str, Any]:
        if ocr_backend.strip().lower() == "command" or ocr_command.strip() != "":
            raise HTTPException(
                status_code=422,
                detail=(
                    "Custom OCR commands ('command' / ocr_command) are disabled in the web UI "
                    "for security; use the local CLI instead."
                ),
            )
        provider_norm = provider.strip().lower() or "ollama"
        if provider_norm not in _ALLOWED_PROVIDERS:
            raise HTTPException(
                status_code=422,
                detail=f"Unsupported provider {provider!r}; "
                f"expected one of {sorted(_ALLOWED_PROVIDERS)}",
            )
        try:
            presentation_unit = PresentationUnit(unit.strip().lower() or "dollars")
        except ValueError as exc:
            raise HTTPException(status_code=422, detail=f"Invalid unit: {unit!r}") from exc
        tolerance_str = tolerance.strip()
        if not tolerance_str:
            tolerance_dec = presentation_unit.multiplier
        else:
            try:
                tolerance_dec = Decimal(tolerance_str)
            except InvalidOperation as exc:
                raise HTTPException(
                    status_code=422, detail=f"Invalid tolerance: {tolerance!r}"
                ) from exc
        if not tolerance_dec.is_finite() or tolerance_dec < Decimal("0"):
            raise HTTPException(status_code=422, detail=f"Invalid tolerance: {tolerance!r}")
        if not 0.0 <= confidence_threshold <= 1.0:
            raise HTTPException(
                status_code=422, detail="confidence_threshold must be between 0 and 1"
            )

        workspace.mkdir(parents=True, exist_ok=True)
        run_id = f"run_{uuid.uuid4().hex[:12]}"
        out_dir = workspace / run_id
        try:
            settings = RunSettings(
                reporting_date=reporting_date,
                py_date=py_date,
                unit=presentation_unit,
                tolerance=tolerance_dec,
                confidence_threshold=confidence_threshold,
                provider=provider_norm,
                model=model,
                tb_balance_col=tb_balance_col,
                tb_debit_col=tb_debit_col,
                tb_credit_col=tb_credit_col,
                ocr_backend=ocr_backend,
                ocr_command=ocr_command,
            )
        except (ValidationError, ValueError) as exc:
            raise HTTPException(status_code=422, detail=f"Invalid settings: {exc}") from None
        run_warnings: list[str] = []
        with _lock_for_run(run_id):
            try:
                with tempfile.TemporaryDirectory(prefix="tieout_upload_") as tmp_str:
                    tmp_dir = Path(tmp_str)
                    draft_path = _save_upload(draft_fs, tmp_dir, "draft_fs")
                    if draft_path is None:
                        raise HTTPException(status_code=422, detail="draft_fs file is required")
                    run, summary = execute_run(
                        draft_fs=draft_path,
                        py_fs=_save_upload(py_fs, tmp_dir, "py_fs"),
                        tb=_save_upload(tb, tmp_dir, "tb"),
                        aje=_save_upload(aje, tmp_dir, "aje"),
                        policies=_save_upload(policies, tmp_dir, "policies"),
                        settings=settings,
                        provider=provider_override,
                        out_dir=out_dir,
                        warning_callback=run_warnings.append,
                        run_id=run_id,
                    )
            except HTTPException:
                shutil.rmtree(out_dir, ignore_errors=True)
                raise
            except Exception as exc:
                shutil.rmtree(out_dir, ignore_errors=True)
                raise HTTPException(status_code=400, detail=str(exc)) from exc

        return _run_payload(run, run_id, summary, warnings=run_warnings)

    @fastapi_app.get("/api/runs/{run_id}")
    def get_run(run_id: str) -> dict[str, Any]:
        run_dir = _run_dir(workspace, run_id)
        with _lock_for_run(run_id):
            run = _load_run(run_dir)
            return _run_payload(run, run_id, _summary_for(run, run_dir))

    @fastapi_app.post("/api/runs/{run_id}/review/{mapping_id}")
    def review_mapping(run_id: str, mapping_id: str, payload: ReviewRequest) -> dict[str, Any]:
        run_dir = _run_dir(workspace, run_id)
        with _lock_for_run(run_id):
            run = _load_run(run_dir)
            existing = next((m for m in run.mappings if m.id == mapping_id), None)
            if (
                existing is not None
                and payload.action == "accept"
                and (
                    (
                        payload.from_ids is not None
                        and list(payload.from_ids) != list(existing.from_ids)
                    )
                    or (
                        payload.to_ids is not None and list(payload.to_ids) != list(existing.to_ids)
                    )
                    or (payload.signs is not None and dict(payload.signs) != dict(existing.signs))
                )
            ):
                raise HTTPException(
                    status_code=422,
                    detail="Modified from_ids/to_ids/signs require action='edit', not 'accept'.",
                )
            try:
                mapping = apply_review_decision(
                    run,
                    mapping_id,
                    payload.action,
                    from_ids=payload.from_ids,
                    to_ids=payload.to_ids,
                    signs=payload.signs,
                    rationale=payload.rationale,
                )
            except KeyError as exc:
                raise HTTPException(status_code=404, detail=str(exc)) from exc
            except ValueError as exc:
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            run.save(run_dir / RUN_STATE_FILENAME)
            summary = _summary_for(run, run_dir)
            labels = _label_lookup(run)
            return {
                "run_id": run_id,
                "mapping": _mapping_payload(run, mapping, label_lookup=labels),
                "pending_count": summary.pending_review,
                "remaining_pending": summary.pending_review,
                "remaining_pending_count": summary.pending_review,
                "pending_mappings": _pending_payloads(run, label_lookup=labels),
                "summary": _summary_payload(summary),
                "disclaimer": DISCLAIMER,
            }

    @fastapi_app.post("/api/runs/{run_id}/rerun")
    def rerun(run_id: str) -> dict[str, Any]:
        run_dir = _run_dir(workspace, run_id)
        with _lock_for_run(run_id):
            if not (run_dir / RUN_STATE_FILENAME).exists():
                raise HTTPException(status_code=404, detail=f"Run not found: {run_id!r}")
            saved_run = _load_run(run_dir)
            if saved_run.settings.ocr_backend.strip().lower() == "command" or bool(
                saved_run.settings.ocr_command.strip()
            ):
                raise HTTPException(
                    status_code=422,
                    detail=(
                        "Refusing to rerun a run configured with a custom OCR command in the web "
                        "UI; use the local CLI instead."
                    ),
                )
            try:
                run, summary = rerun_existing(run_dir)
            except FileNotFoundError as exc:
                raise HTTPException(status_code=404, detail=str(exc)) from exc
            except (ValueError, OSError) as exc:
                raise HTTPException(status_code=400, detail=f"Corrupt run state: {exc}") from None
            except Exception as exc:
                raise HTTPException(
                    status_code=409,
                    detail=f"Could not write rerun output ({type(exc).__name__}): {exc}",
                ) from None
            return _run_payload(run, run_id, summary)

    @fastapi_app.get("/api/runs/{run_id}/download/excel")
    def download_excel(run_id: str) -> FileResponse:
        run_dir = _run_dir(workspace, run_id)
        with _lock_for_run(run_id):
            path = run_dir / EXCEL_FILENAME
            if not path.exists():
                raise HTTPException(status_code=404, detail="Excel workbook not found")
            return FileResponse(
                path,
                media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=EXCEL_FILENAME,
            )

    @fastapi_app.get("/api/runs/{run_id}/download/pdf")
    def download_pdf(run_id: str) -> FileResponse:
        run_dir = _run_dir(workspace, run_id)
        with _lock_for_run(run_id):
            path = run_dir / MARKED_PDF_FILENAME
            if not path.exists():
                raise HTTPException(status_code=404, detail="Marked PDF not found")
            return FileResponse(path, media_type="application/pdf", filename=MARKED_PDF_FILENAME)

    return fastapi_app


def serve(host: str = "127.0.0.1", port: int = 8765) -> None:
    """Serve the UI on localhost only; refuse any non-local binding."""
    if host not in _ALLOWED_HOSTS:
        raise ValueError(
            f"Refusing to serve on non-localhost host {host!r}; "
            "the tieout UI only binds to 127.0.0.1, localhost, or ::1"
        )
    uvicorn.run(app, host=host, port=port)


app = create_app()
