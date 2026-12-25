"""Unified ingestion pipeline assembling a canonical TieOutRun from raw input files."""

from __future__ import annotations

import re
import uuid
from pathlib import Path

from tieout.ingest.common import detect_file_format, sha256_file
from tieout.ingest.docx_ingest import ingest_docx_fs
from tieout.ingest.ocr import OCRBackend
from tieout.ingest.pdf_ingest import IngestedDocumentBundle, ingest_pdf_fs
from tieout.ingest.xlsx_ingest import ingest_ajes, ingest_trial_balance, ingest_xlsx_fs
from tieout.model import (
    AJE,
    Document,
    DocumentKind,
    FileFormat,
    PresentationUnit,
    RunSettings,
    TBAccount,
    TieOutRun,
)


def ingest_inputs(
    *,
    draft_fs: Path,
    py_fs: Path | None = None,
    tb: Path | None = None,
    aje: Path | None = None,
    policies: Path | None = None,
    settings: RunSettings | None = None,
    pdf_work_dir: Path | None = None,
    run_id: str | None = None,
) -> tuple[TieOutRun, Path]:
    """Ingest all supplied files into a canonical TieOutRun and return (run, draft_pdf_path).

    - Draft FS is required (PDF, DOCX, or XLSX).
    - PY FS, TB, AJEs, and Accounting Policies are all optional.
    - Accounting Policies are accepted, hashed, and stored with the run in v1 (not checked).
    - For DOCX/XLSX Draft FS, converts to a PDF inside `pdf_work_dir` (or alongside draft)
      so the markup renderer always has a PDF base layer with mapped coordinates.
    """
    run_settings = settings or RunSettings()
    rep_year = _extract_year(run_settings.reporting_date)
    py_year = _extract_year(run_settings.py_date)

    work_dir = pdf_work_dir or draft_fs.parent
    draft_pdf_target = work_dir / f"{draft_fs.stem}_rendered.pdf"

    draft_bundle, draft_pdf = _ingest_fs_document(
        draft_fs,
        kind=DocumentKind.DRAFT_FS,
        doc_id="doc_draft",
        default_unit=run_settings.unit,
        reporting_year=rep_year,
        py_year=py_year,
        rendered_pdf_path=draft_pdf_target,
        ocr_backend=run_settings.ocr_backend or None,
        ocr_command=run_settings.ocr_command,
    )
    assert draft_pdf is not None
    draft_bundle.document.metadata["detected_unit"] = draft_bundle.detected_unit.value

    documents = [draft_bundle.document]
    statements = list(draft_bundle.statements)
    notes = list(draft_bundle.notes)
    tables = list(draft_bundle.tables)
    figures = list(draft_bundle.figures)

    if py_fs is not None:
        py_bundle, _ = _ingest_fs_document(
            py_fs,
            kind=DocumentKind.PY_FS,
            doc_id="doc_py",
            default_unit=run_settings.unit,
            reporting_year=py_year,
            py_year=(py_year - 1) if py_year is not None else None,
            rendered_pdf_path=None,
            ocr_backend=run_settings.ocr_backend or None,
            ocr_command=run_settings.ocr_command,
        )
        documents.append(py_bundle.document)
        statements.extend(py_bundle.statements)
        notes.extend(py_bundle.notes)
        tables.extend(py_bundle.tables)
        figures.extend(py_bundle.figures)

    tb_accounts: list[TBAccount] = []
    if tb is not None:
        tb_doc, tb_accounts = ingest_trial_balance(
            tb,
            doc_id="doc_tb",
            reporting_year=rep_year,
            py_year=py_year,
            balance_col=run_settings.tb_balance_col or None,
            debit_col=run_settings.tb_debit_col or None,
            credit_col=run_settings.tb_credit_col or None,
        )
        documents.append(tb_doc)

    ajes: list[AJE] = []
    if aje is not None:
        aje_doc, ajes = ingest_ajes(aje, doc_id="doc_aje")
        documents.append(aje_doc)

    if policies is not None:
        pol_fmt = detect_file_format(policies)
        if pol_fmt not in (FileFormat.PDF, FileFormat.DOCX):
            raise ValueError(f"Accounting policies must be PDF or DOCX, got {pol_fmt.value}")
        documents.append(
            Document(
                id="doc_policies",
                kind=DocumentKind.ACCOUNTING_POLICIES,
                file_name=policies.name,
                file_path=str(policies),
                file_format=pol_fmt,
                sha256=sha256_file(policies),
                metadata={"v1_status": "stored_not_checked"},
            )
        )

    run = TieOutRun(
        run_id=run_id or f"run_{uuid.uuid4().hex[:10]}",
        settings=run_settings,
        documents=documents,
        statements=statements,
        notes=notes,
        tables=tables,
        figures=figures,
        tb_accounts=tb_accounts,
        ajes=ajes,
    )
    return run, draft_pdf


def _ingest_fs_document(
    path: Path,
    *,
    kind: DocumentKind,
    doc_id: str,
    default_unit: PresentationUnit,
    reporting_year: int | None,
    py_year: int | None,
    rendered_pdf_path: Path | None,
    ocr_backend: str | OCRBackend | None = None,
    ocr_command: str = "",
) -> tuple[IngestedDocumentBundle, Path | None]:
    fmt = detect_file_format(path)
    if fmt is FileFormat.PDF:
        bundle = ingest_pdf_fs(
            path,
            kind=kind,
            doc_id=doc_id,
            default_unit=default_unit,
            reporting_year=reporting_year,
            py_year=py_year,
            ocr_backend=ocr_backend,
            ocr_command=ocr_command,
        )
        return bundle, path
    if fmt is FileFormat.DOCX:
        return ingest_docx_fs(
            path,
            kind=kind,
            doc_id=doc_id,
            default_unit=default_unit,
            reporting_year=reporting_year,
            py_year=py_year,
            rendered_pdf_path=rendered_pdf_path,
        )
    if fmt is FileFormat.XLSX:
        return ingest_xlsx_fs(
            path,
            kind=kind,
            doc_id=doc_id,
            default_unit=default_unit,
            reporting_year=reporting_year,
            py_year=py_year,
            rendered_pdf_path=rendered_pdf_path,
        )
    raise ValueError(f"Financial statement must be PDF, DOCX, or XLSX; got {fmt.value}")


def _extract_year(date_str: str) -> int | None:
    if not date_str:
        return None
    m = re.search(r"\b(19\d{2}|20\d{2})\b", date_str)
    return int(m.group(1)) if m else None
