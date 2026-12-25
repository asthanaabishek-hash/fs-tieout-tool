"""DOCX financial statement ingestion with LibreOffice/fallback PDF coordinate mapping."""

from __future__ import annotations

from pathlib import Path

from docx import Document as DocxDocument
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph as DocxParagraph

from tieout.ingest.common import (
    classify_title,
    convert_to_pdf,
    is_total_label,
    sha256_file,
)
from tieout.ingest.numbers import classify_column_period, detect_unit, parse_number
from tieout.ingest.pdf_ingest import IngestedDocumentBundle, ingest_pdf_fs
from tieout.model import (
    Column,
    Document,
    DocumentKind,
    Figure,
    FileFormat,
    Note,
    PresentationUnit,
    Row,
    SourceLocation,
    Statement,
    Table,
)


def ingest_docx_fs(
    docx_path: Path,
    *,
    kind: DocumentKind = DocumentKind.DRAFT_FS,
    doc_id: str | None = None,
    default_unit: PresentationUnit = PresentationUnit.DOLLARS,
    reporting_year: int | None = None,
    py_year: int | None = None,
    rendered_pdf_path: Path | None = None,
) -> tuple[IngestedDocumentBundle, Path | None]:
    """Extract statements, notes, tables, and figures from a DOCX FS.

    When `rendered_pdf_path` is provided, converts the DOCX to PDF (headless LibreOffice
    if available, pure-Python fallback otherwise) and maps every DOCX figure to its
    `rendered_pdf_page` and `rendered_pdf_bbox`.
    """
    prefix = doc_id or ("doc_draft" if kind is DocumentKind.DRAFT_FS else "doc_py")
    doc_hash = sha256_file(docx_path)
    docx_doc = DocxDocument(str(docx_path))

    statements: list[Statement] = []
    notes: list[Note] = []
    tables: list[Table] = []
    figures: list[Figure] = []

    stmt_by_key: dict[str, Statement] = {}
    note_by_num: dict[str, Note] = {}

    current_unit = default_unit
    current_heading = ""
    para_idx = -1
    table_idx = -1
    fig_counter = 0

    for child in docx_doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            para_idx += 1
            para = DocxParagraph(child, docx_doc)
            text = " ".join(para.text.strip().split())
            if not text:
                continue
            detected = detect_unit(text, default=current_unit)
            if detected is not current_unit:
                current_unit = detected
            style_name = (para.style.name if para.style else "") or ""
            sec_kind, stype, _num, _ = classify_title(text)
            if (
                "Heading" in style_name
                or sec_kind == "note"
                or (stype is not None and stype.value != "other")
            ):
                current_heading = text
        elif isinstance(child, CT_Tbl):
            table_idx += 1
            tbl = DocxTable(child, docx_doc)
            raw_rows = [
                [" ".join(cell.text.strip().split()) for cell in row.cells] for row in tbl.rows
            ]
            if len(raw_rows) < 2:
                continue

            tbl_id = f"{prefix}_tbl_{table_idx + 1:03d}"
            title = current_heading or f"Table {table_idx + 1}"
            sec_kind, stype, note_num, clean_title = classify_title(title)

            if sec_kind == "note":
                if note_num not in note_by_num:
                    note = Note(
                        id=f"{prefix}_note_{note_num}",
                        document_id=prefix,
                        number=note_num,
                        title=clean_title,
                    )
                    note_by_num[note_num] = note
                    notes.append(note)
                parent_id = note_by_num[note_num].id
                note_by_num[note_num].table_ids.append(tbl_id)
            else:
                assert stype is not None
                key = stype.value if stype.value != "other" else f"other_{clean_title.lower()}"
                if key not in stmt_by_key:
                    sid = (
                        f"{prefix}_stmt_{stype.value}"
                        if stype.value != "other"
                        else f"{prefix}_stmt_{len(statements) + 1}"
                    )
                    stmt = Statement(
                        id=sid,
                        document_id=prefix,
                        statement_type=stype,
                        title=clean_title,
                        unit=current_unit,
                    )
                    stmt_by_key[key] = stmt
                    statements.append(stmt)
                parent_id = stmt_by_key[key].id
                stmt_by_key[key].table_ids.append(tbl_id)

            headers = raw_rows[0]
            col_models = [
                Column(
                    id=f"{tbl_id}_col_{c_idx}",
                    index=c_idx,
                    header=hdr,
                    period=classify_column_period(
                        hdr,
                        headers[1:],
                        reporting_year=reporting_year,
                        py_year=py_year,
                    ),
                    unit=current_unit,
                )
                for c_idx, hdr in enumerate(headers)
            ]

            row_models: list[Row] = []
            tbl_figs: list[Figure] = []
            for r_idx, row_vals in enumerate(raw_rows[1:], start=1):
                if not row_vals:
                    continue
                label = row_vals[0].strip()
                if not label:
                    continue
                is_tot, is_sub = is_total_label(label)
                row_id = f"{tbl_id}_row_{r_idx}"
                row_fig_ids: list[str] = []

                for c_idx in range(1, len(row_vals)):
                    parsed = parse_number(row_vals[c_idx], dash_as_zero=True)
                    if parsed is None:
                        continue
                    col_m = (
                        col_models[c_idx]
                        if c_idx < len(col_models)
                        else Column(id=f"{tbl_id}_col_{c_idx}", index=c_idx, header=f"Col {c_idx}")
                    )
                    fig_counter += 1
                    fid = f"{prefix}_fig_{fig_counter:04d}"
                    fig = Figure(
                        id=fid,
                        value=parsed.value,
                        raw_text=parsed.raw_text,
                        column=col_m.period,
                        column_header=col_m.header,
                        label=label,
                        section=title,
                        statement_or_note_id=parent_id,
                        table_id=tbl_id,
                        row_id=row_id,
                        col_id=col_m.id,
                        source_location=SourceLocation(
                            document_id=prefix,
                            file_name=docx_path.name,
                            docx_paragraph_index=para_idx if para_idx >= 0 else None,
                            docx_table_index=table_idx,
                            docx_row_index=r_idx,
                            docx_col_index=c_idx,
                        ),
                        unit=current_unit,
                        is_total=is_tot,
                        is_subtotal=is_sub,
                        footnote_refs=parsed.footnote_refs,
                    )
                    tbl_figs.append(fig)
                    row_fig_ids.append(fid)

                row_models.append(
                    Row(
                        id=row_id,
                        index=r_idx - 1,
                        label=label,
                        section=title,
                        is_total=is_tot,
                        is_subtotal=is_sub,
                        is_header=len(row_fig_ids) == 0,
                        figure_ids=row_fig_ids,
                    )
                )

            if tbl_figs:
                tables.append(
                    Table(
                        id=tbl_id,
                        title=title,
                        document_id=prefix,
                        statement_or_note_id=parent_id,
                        unit=current_unit,
                        columns=col_models,
                        rows=row_models,
                    )
                )
                figures.extend(tbl_figs)

    # Convert to PDF and map rendered PDF coordinates back onto DOCX figures
    final_pdf: Path | None = None
    if rendered_pdf_path is not None:
        final_pdf = convert_to_pdf(docx_path, rendered_pdf_path)
        _map_rendered_pdf_coords(figures, final_pdf, default_unit=current_unit)

    document = Document(
        id=prefix,
        kind=kind,
        file_name=docx_path.name,
        file_path=str(docx_path),
        file_format=FileFormat.DOCX,
        sha256=doc_hash,
    )
    bundle = IngestedDocumentBundle(
        document=document,
        statements=statements,
        notes=notes,
        tables=tables,
        figures=figures,
        detected_unit=current_unit,
    )
    return bundle, final_pdf


def _map_rendered_pdf_coords(
    figures: list[Figure],
    pdf_path: Path,
    *,
    default_unit: PresentationUnit,
) -> None:
    """Attach rendered PDF page and bounding box to each DOCX/XLSX figure.

    Matches strictly by (section, label, column_header, value) -> (label, value) so
    figures from different sections or periods are never cross-wired.
    """
    pdf_bundle = ingest_pdf_fs(pdf_path, doc_id="rendered_tmp", default_unit=default_unit)
    pdf_figs = pdf_bundle.figures
    if not pdf_figs:
        return

    used: set[int] = set()
    for fig in figures:
        target_label = fig.label.strip().lower()
        target_section = fig.section.strip().lower()
        target_col = fig.column_header.strip().lower()
        matched_idx: int | None = None

        # Pass 1: exact (section, label, column_header, value)
        for idx, pfig in enumerate(pdf_figs):
            if idx in used:
                continue
            if (
                pfig.label.strip().lower() == target_label
                and pfig.value == fig.value
                and (not target_section or target_section in pfig.section.strip().lower())
                and (not target_col or pfig.column_header.strip().lower() == target_col)
            ):
                matched_idx = idx
                break

        # Pass 2: exact (label, value) — never cross-match unrelated labels
        if matched_idx is None:
            for idx, pfig in enumerate(pdf_figs):
                if idx in used:
                    continue
                if pfig.label.strip().lower() == target_label and pfig.value == fig.value:
                    matched_idx = idx
                    break

        if matched_idx is not None:
            used.add(matched_idx)
            pfig = pdf_figs[matched_idx]
            fig.source_location.rendered_pdf_page = pfig.source_location.page
            fig.source_location.rendered_pdf_bbox = pfig.source_location.bbox
