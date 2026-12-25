"""PDF financial statement ingestion with exact figure bounding boxes and scanned-PDF detection."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import cast

import pdfplumber

from tieout.ingest.common import ScannedPDFError, classify_title, is_total_label, sha256_file
from tieout.ingest.numbers import classify_column_period, detect_unit, parse_number
from tieout.ingest.ocr import (
    OCRBackend,
    OCRPageResult,
    OCRTable,
    OCRWord,
    count_scanned_pages,
    list_ocr_backends,
    resolve_ocr_backend,
)
from tieout.model import (
    BoundingBox,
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


@dataclass
class IngestedDocumentBundle:
    """Structured extraction output for a single FS document (Draft FS or PY FS)."""

    document: Document
    statements: list[Statement] = field(default_factory=list)
    notes: list[Note] = field(default_factory=list)
    tables: list[Table] = field(default_factory=list)
    figures: list[Figure] = field(default_factory=list)
    detected_unit: PresentationUnit = PresentationUnit.DOLLARS


@dataclass
class _NormalizedPDFTable:
    bbox: tuple[float, float, float, float]
    raw_rows: list[list[str | None]]
    cell_bboxes: list[list[BoundingBox | None]]


@dataclass
class _NormalizedPDFPage:
    page_number: int
    page_text: str
    word_dicts: list[dict[str, object]]
    tables: list[_NormalizedPDFTable] = field(default_factory=list)


def is_scanned_pdf(pdf_path: Path) -> bool:
    """Detect whether a PDF (or any image-bearing page) lacks an extractable text layer."""
    return count_scanned_pages(pdf_path)[2]


def ingest_pdf_fs(
    pdf_path: Path,
    *,
    kind: DocumentKind = DocumentKind.DRAFT_FS,
    doc_id: str | None = None,
    default_unit: PresentationUnit = PresentationUnit.DOLLARS,
    reporting_year: int | None = None,
    py_year: int | None = None,
    ocr_backend: str | OCRBackend | None = None,
    ocr_command: str = "",
) -> IngestedDocumentBundle:
    """Extract statements, notes, tables, figures, and PDF bounding boxes from a PDF FS."""
    if is_scanned_pdf(pdf_path):
        backend = resolve_ocr_backend(ocr_backend, command=ocr_command, for_scanned=True)
        if backend is None:
            raise ScannedPDFError(_scanned_pdf_help_message(pdf_path, command=ocr_command))
        return _ingest_pdf_via_backend(
            pdf_path,
            backend=backend,
            kind=kind,
            doc_id=doc_id,
            default_unit=default_unit,
            reporting_year=reporting_year,
            py_year=py_year,
        )

    if _is_explicit_ocr_backend(ocr_backend):
        explicit_backend = resolve_ocr_backend(ocr_backend, command=ocr_command, for_scanned=False)
        if explicit_backend is not None:
            return _ingest_pdf_via_backend(
                pdf_path,
                backend=explicit_backend,
                kind=kind,
                doc_id=doc_id,
                default_unit=default_unit,
                reporting_year=reporting_year,
                py_year=py_year,
            )

    with pdfplumber.open(str(pdf_path)) as pdf:
        normalized_pages: list[_NormalizedPDFPage] = []
        for page_num, page in enumerate(pdf.pages, start=1):
            page_text = page.extract_text() or ""
            words = page.extract_words(keep_blank_chars=False, use_text_flow=False)
            found_tables = page.find_tables()
            normalized_tables: list[_NormalizedPDFTable] = []
            for tbl_obj in found_tables:
                raw_rows = cast("list[list[str | None]]", tbl_obj.extract() or [])
                # Extract cell bounding boxes aligned to raw_rows
                cell_bboxes: list[list[BoundingBox | None]] = []
                for row_obj in tbl_obj.rows:
                    row_boxes: list[BoundingBox | None] = []
                    for cell_box in row_obj.cells:
                        if cell_box is None:
                            row_boxes.append(None)
                        else:
                            row_boxes.append(_tight_word_bbox(words, cell_box))
                    cell_bboxes.append(row_boxes)
                normalized_tables.append(
                    _NormalizedPDFTable(
                        bbox=(
                            float(tbl_obj.bbox[0]),
                            float(tbl_obj.bbox[1]),
                            float(tbl_obj.bbox[2]),
                            float(tbl_obj.bbox[3]),
                        ),
                        raw_rows=raw_rows,
                        cell_bboxes=cell_bboxes,
                    )
                )
            normalized_pages.append(
                _NormalizedPDFPage(
                    page_number=page_num,
                    page_text=page_text,
                    word_dicts=words,
                    tables=normalized_tables,
                )
            )
    return _ingest_normalized_pages(
        normalized_pages,
        pdf_path=pdf_path,
        kind=kind,
        doc_id=doc_id,
        default_unit=default_unit,
        reporting_year=reporting_year,
        py_year=py_year,
    )


def _is_explicit_ocr_backend(requested: str | OCRBackend | None) -> bool:
    if requested is None:
        return False
    if not isinstance(requested, str):
        return True
    return requested.strip().lower() not in ("", "none", "auto")


def _scanned_pdf_help_message(pdf_path: Path, *, command: str = "") -> str:
    infos = list_ocr_backends(command=command)
    installed = [
        info.name
        for info in infos
        if info.available and (info.name != "command" or bool(command.strip()))
    ]
    if installed:
        guidance = (
            f"Installed local OCR backend(s): {', '.join(installed)}. "
            f"Re-run with --ocr-backend {installed[0]} to extract this scanned PDF, "
            "or upload the original .docx / a text-based PDF."
        )
    elif command.strip():
        guidance = (
            "Provide a valid --ocr-command template or install a local OCR backend with "
            "`tieout ocr install rapidocr`, or upload the original .docx / a text-based PDF."
        )
    else:
        guidance = (
            "No local OCR backend is installed. Install one with "
            "`tieout ocr install rapidocr` (or `tieout ocr install docling` / "
            "`tieout ocr install tesseract`), then re-run with --ocr-backend rapidocr, "
            "or upload the original .docx / a text-based PDF."
        )
    return (
        f"Scanned PDF not supported yet: {pdf_path.name} contains no extractable text layer. "
        + guidance
    )


def _ocr_word_to_dict(word: OCRWord) -> dict[str, object]:
    return {
        "text": str(word.text),
        "x0": float(word.x0),
        "top": float(word.y0),
        "x1": float(word.x1),
        "bottom": float(word.y1),
    }


def _ocr_page_words_to_dicts(page_res: OCRPageResult) -> list[dict[str, object]]:
    return [_ocr_word_to_dict(w) for w in page_res.words]


def _ocr_page_text(word_dicts: list[dict[str, object]]) -> str:
    lines = _cluster_words_into_lines(word_dicts)
    return "\n".join(" ".join(str(w["text"]) for w in line_words) for _top, line_words in lines)


def _ocr_table_cell_bboxes(
    tbl: OCRTable,
) -> list[list[BoundingBox | None]]:
    """Convert OCRTable cell bboxes to model BoundingBoxes, falling back to table bbox."""
    tx0, ty0, tx1, ty1 = tbl.bbox
    table_bbox = BoundingBox(x0=float(tx0), y0=float(ty0), x1=float(tx1), y1=float(ty1))
    boxes: list[list[BoundingBox | None]] = []
    for row_idx, row in enumerate(tbl.rows):
        row_boxes: list[BoundingBox | None] = []
        for col_idx in range(len(row)):
            cell_box: tuple[float, float, float, float] | None = None
            if (
                tbl.cell_bboxes is not None
                and row_idx < len(tbl.cell_bboxes)
                and col_idx < len(tbl.cell_bboxes[row_idx])
            ):
                cell_box = tbl.cell_bboxes[row_idx][col_idx]
            if cell_box is None:
                row_boxes.append(table_bbox)
            else:
                cx0, cy0, cx1, cy1 = cell_box
                row_boxes.append(
                    BoundingBox(
                        x0=float(cx0),
                        y0=float(cy0),
                        x1=float(cx1),
                        y1=float(cy1),
                    )
                )
        boxes.append(row_boxes)
    return boxes


def _ingest_normalized_pages(
    pages: list[_NormalizedPDFPage],
    *,
    pdf_path: Path,
    kind: DocumentKind,
    doc_id: str | None,
    default_unit: PresentationUnit,
    reporting_year: int | None,
    py_year: int | None,
    ocr_backend_name: str | None = None,
) -> IngestedDocumentBundle:
    """Shared statement/note/table/figure extraction loop for digital and OCR pages."""
    prefix = doc_id or ("doc_draft" if kind is DocumentKind.DRAFT_FS else "doc_py")
    doc_hash = sha256_file(pdf_path)

    statements: list[Statement] = []
    notes: list[Note] = []
    tables: list[Table] = []
    figures: list[Figure] = []

    stmt_by_key: dict[str, Statement] = {}
    note_by_num: dict[str, Note] = {}

    current_unit = default_unit
    current_heading = ""
    last_headers: list[str] = []
    table_counter = 0
    fig_counter = 0
    had_bordered_tables = False

    # First scan page 1 text for document-wide unit banner
    if pages:
        current_unit = detect_unit(pages[0].page_text, default=default_unit)

    for page in pages:
        page_num = page.page_number
        word_dicts = page.word_dicts
        page_text = page.page_text
        page_unit = detect_unit(page_text, default=current_unit)

        outside_words = word_dicts
        if page.tables:
            had_bordered_tables = True
            # Extract non-table text lines above each table to associate headings accurately
            table_bboxes = [tbl.bbox for tbl in page.tables]
            outside_words = _filter_outside_words(word_dicts, table_bboxes)
            heading_lines = _words_to_heading_lines(outside_words)

            prev_tbl_bottom = 0.0
            for tbl_obj in page.tables:
                tbl_top = float(tbl_obj.bbox[1])
                heading_above, subtitle_text = _closest_heading_and_subtitle_above(
                    heading_lines, tbl_top, min_top=prev_tbl_bottom - 2.0
                )
                prev_tbl_bottom = float(tbl_obj.bbox[3])
                if heading_above:
                    current_heading = heading_above
                tbl_unit = detect_unit(
                    f"{heading_above} {subtitle_text}".strip() or page_text,
                    default=page_unit,
                )

                raw_rows = tbl_obj.raw_rows
                if not raw_rows:
                    continue

                table_counter += 1
                tbl_id = f"{prefix}_tbl_{table_counter:03d}"
                parent_id = _ensure_parent_section(
                    title=current_heading or f"Table {table_counter}",
                    doc_id=prefix,
                    page_num=page_num,
                    unit=tbl_unit,
                    stmt_by_key=stmt_by_key,
                    note_by_num=note_by_num,
                    statements=statements,
                    notes=notes,
                )

                tbl_model, new_figs, fig_counter = _build_table_and_figures(
                    raw_rows=raw_rows,
                    cell_bboxes=tbl_obj.cell_bboxes,
                    tbl_id=tbl_id,
                    title=current_heading or f"Table {table_counter}",
                    doc_id=prefix,
                    file_name=pdf_path.name,
                    parent_id=parent_id,
                    page_num=page_num,
                    unit=tbl_unit,
                    fig_counter=fig_counter,
                    reporting_year=reporting_year,
                    py_year=py_year,
                    inherited_headers=last_headers if not heading_above else None,
                )
                if tbl_model is not None:
                    last_headers = [c.header for c in tbl_model.columns]
                    tables.append(tbl_model)
                    figures.extend(new_figs)
                    _attach_table_to_parent(parent_id, tbl_id, statements, notes)

        # Also extract any borderless statements/notes on the page (either the entire page
        # when no ruled tables exist, or non-table regions alongside ruled tables).
        borderless_blocks = _extract_borderless_tables(outside_words)
        for blk_heading, blk_unit_opt, raw_rows, cell_bboxes in borderless_blocks:
            if blk_heading:
                current_heading = blk_heading
            blk_unit = blk_unit_opt or page_unit
            if not raw_rows:
                continue
            table_counter += 1
            tbl_id = f"{prefix}_tbl_{table_counter:03d}"
            parent_id = _ensure_parent_section(
                title=current_heading or f"Page {page_num}",
                doc_id=prefix,
                page_num=page_num,
                unit=blk_unit,
                stmt_by_key=stmt_by_key,
                note_by_num=note_by_num,
                statements=statements,
                notes=notes,
            )
            tbl_model, new_figs, fig_counter = _build_table_and_figures(
                raw_rows=raw_rows,
                cell_bboxes=cell_bboxes,
                tbl_id=tbl_id,
                title=current_heading or f"Page {page_num}",
                doc_id=prefix,
                file_name=pdf_path.name,
                parent_id=parent_id,
                page_num=page_num,
                unit=blk_unit,
                fig_counter=fig_counter,
                reporting_year=reporting_year,
                py_year=py_year,
            )
            if tbl_model is not None:
                tables.append(tbl_model)
                figures.extend(new_figs)
                _attach_table_to_parent(parent_id, tbl_id, statements, notes)

    document = Document(
        id=prefix,
        kind=kind,
        file_name=pdf_path.name,
        file_path=str(pdf_path),
        file_format=FileFormat.PDF,
        sha256=doc_hash,
        page_count=len(pages),
    )
    if ocr_backend_name is not None:
        document.metadata["extraction_method"] = f"ocr:{ocr_backend_name}"
        document.metadata["ocr_used"] = True
        document.metadata["ocr_backend"] = ocr_backend_name
        document.metadata["pdf_layout_mode"] = "ocr_backend"
    else:
        document.metadata["pdf_layout_mode"] = (
            "bordered_digital" if had_bordered_tables else "borderless_heuristic"
        )
        document.metadata["extraction_method"] = "builtin"
        document.metadata["ocr_used"] = False
    return IngestedDocumentBundle(
        document=document,
        statements=statements,
        notes=notes,
        tables=tables,
        figures=figures,
        detected_unit=current_unit,
    )


def _ingest_pdf_via_backend(
    pdf_path: Path,
    *,
    backend: OCRBackend,
    kind: DocumentKind,
    doc_id: str | None,
    default_unit: PresentationUnit,
    reporting_year: int | None,
    py_year: int | None,
) -> IngestedDocumentBundle:
    """Extract FS data from a PDF using a plug-and-play local OCR/layout backend."""
    pages = backend.extract_pdf(pdf_path)
    normalized_pages: list[_NormalizedPDFPage] = []
    for page_res in pages:
        word_dicts = _ocr_page_words_to_dicts(page_res)
        sorted_tables = sorted(page_res.tables, key=lambda t: (t.bbox[1], t.bbox[0]))
        normalized_tables = [
            _NormalizedPDFTable(
                bbox=tbl.bbox,
                raw_rows=cast("list[list[str | None]]", [list(row) for row in tbl.rows]),
                cell_bboxes=_ocr_table_cell_bboxes(tbl),
            )
            for tbl in sorted_tables
        ]
        normalized_pages.append(
            _NormalizedPDFPage(
                page_number=page_res.page_number,
                page_text=_ocr_page_text(word_dicts),
                word_dicts=word_dicts,
                tables=normalized_tables,
            )
        )
    return _ingest_normalized_pages(
        normalized_pages,
        pdf_path=pdf_path,
        kind=kind,
        doc_id=doc_id,
        default_unit=default_unit,
        reporting_year=reporting_year,
        py_year=py_year,
        ocr_backend_name=backend.name,
    )


_UNIT_SUBTITLE_RE = re.compile(
    r"^\s*\(?\s*(?:dollars|amounts|US\$|\$)?\s*(?:"
    r"in\s+(?:US\$|\$)?\s*(?:thousands|millions|['\u2019]?000['\u2019]?s?)|"
    r"000['\u2019]?s?\s+omitted|millions\s+omitted|"
    r"(?:US\$|\$)?\s*['\u2019]?000['\u2019]?s?|"
    r"(?:US\$|\$)\s*M\b|"
    r"(?:US\$|\$)?\s*(?:thousands|millions)"
    r")(?:,\s*except[^)]*)?\)?\s*$",
    re.I,
)
_DATE_SUBTITLE_RE = re.compile(
    r"^\s*(?:(?:as\s+of|at|for\s+the\s+years?\s+(?:ended|ending)|years?\s+(?:ended|ending))\b|"
    r"(?:january|february|march|april|may|june|july|august|september|october|november|december|"
    r"jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)\.?\s+\d{1,2},?\s+(?:19|20)\d{2}"
    r"(?:,?\s+and\b|\s*$))",
    re.I,
)


def _is_non_heading_subtitle(txt: str) -> bool:
    """Return True if a line is a page number, unit subtitle, or date subtitle (not a title)."""
    s = txt.strip()
    if not s:
        return True
    if re.fullmatch(r"(?:page\s*)?\d+(?:\s+of\s+\d+)?", s, re.I):
        return True
    if _UNIT_SUBTITLE_RE.match(s):
        return True
    return bool(_DATE_SUBTITLE_RE.match(s))


def _filter_outside_words(
    words: list[dict[str, object]],
    table_bboxes: list[tuple[float, float, float, float]],
) -> list[dict[str, object]]:
    """Return words whose center lies outside all ruled table bounding boxes."""
    outside: list[dict[str, object]] = []
    for w in words:
        wx0 = float(w["x0"])  # type: ignore[arg-type]
        wtop = float(w["top"])  # type: ignore[arg-type]
        wx1 = float(w["x1"])  # type: ignore[arg-type]
        wbot = float(w["bottom"])  # type: ignore[arg-type]
        cx = (wx0 + wx1) / 2.0
        cy = (wtop + wbot) / 2.0
        in_table = any(
            tx0 - 1 <= cx <= tx1 + 1 and ty0 - 1 <= cy <= ty1 + 1
            for tx0, ty0, tx1, ty1 in table_bboxes
        )
        if not in_table:
            outside.append(w)
    return outside


def _words_to_heading_lines(words: list[dict[str, object]]) -> list[tuple[float, str]]:
    lines = _cluster_words_into_lines(words)
    return [(top, " ".join(str(w["text"]) for w in line_words)) for top, line_words in lines]


def _extract_non_table_lines(
    words: list[dict[str, object]],
    table_bboxes: list[tuple[float, float, float, float]],
) -> list[tuple[float, str]]:
    """Group non-table words into (top_y, text) lines for heading matching."""
    return _words_to_heading_lines(_filter_outside_words(words, table_bboxes))


def _closest_heading_and_subtitle_above(
    lines: list[tuple[float, str]], table_top: float, *, min_top: float = -1e9
) -> tuple[str, str]:
    """Return (primary_heading, subtitle_text) above a table, skipping unit/date/intro text."""
    candidates = [
        (top, txt.strip()) for top, txt in lines if min_top <= top < table_top + 2.0 and txt.strip()
    ]
    if not candidates:
        return "", ""
    candidates.sort(key=lambda item: item[0], reverse=True)
    subtitles: list[str] = []
    first_non_sub: str | None = None
    for _top, txt in candidates:
        if _is_non_heading_subtitle(txt):
            subtitles.append(txt)
            continue
        if first_non_sub is None:
            first_non_sub = txt
        # Climb past introductory prose sentences to find an explicit Statement / Note heading
        kind, stype, _note_num, _ = classify_title(txt)
        if kind == "note" or (stype is not None and stype.value != "other"):
            return txt, " ".join(subtitles)
    return (first_non_sub or candidates[0][1]), " ".join(subtitles)


def _closest_heading_above(lines: list[tuple[float, str]], table_top: float) -> str:
    """Return the closest meaningful heading line located above a table."""
    heading, _sub = _closest_heading_and_subtitle_above(lines, table_top)
    return heading


def _tight_word_bbox(
    words: list[dict[str, object]],
    cell_box: tuple[float, float, float, float],
) -> BoundingBox:
    """Find tight word bounding box inside a pdfplumber cell box, falling back to cell_box."""
    cx0, ctop, cx1, cbot = cell_box
    inside = [
        w
        for w in words
        if float(w["x0"]) >= cx0 - 2.0  # type: ignore[arg-type]
        and float(w["x1"]) <= cx1 + 2.0  # type: ignore[arg-type]
        and float(w["top"]) >= ctop - 2.0  # type: ignore[arg-type]
        and float(w["bottom"]) <= cbot + 2.0  # type: ignore[arg-type]
    ]
    if not inside:
        return BoundingBox(x0=float(cx0), y0=float(ctop), x1=float(cx1), y1=float(cbot))
    return BoundingBox(
        x0=min(float(w["x0"]) for w in inside),  # type: ignore[arg-type]
        y0=min(float(w["top"]) for w in inside),  # type: ignore[arg-type]
        x1=max(float(w["x1"]) for w in inside),  # type: ignore[arg-type]
        y1=max(float(w["bottom"]) for w in inside),  # type: ignore[arg-type]
    )


def _cluster_words_into_lines(
    words: list[dict[str, object]],
    y_tol: float = 3.5,
) -> list[tuple[float, list[dict[str, object]]]]:
    if not words:
        return []
    sorted_words = sorted(
        words,
        key=lambda w: (float(w["top"]), float(w["x0"])),  # type: ignore[arg-type]
    )
    lines: list[tuple[float, list[dict[str, object]]]] = []
    for w in sorted_words:
        wtop = float(w["top"])  # type: ignore[arg-type]
        if lines and abs(wtop - lines[-1][0]) <= y_tol:
            lines[-1][1].append(w)
        else:
            lines.append((wtop, [w]))
    for _top, line_words in lines:
        line_words.sort(key=lambda w: float(w["x0"]))  # type: ignore[arg-type]
    return lines


_CURRENCY_TOKENS = frozenset({"$", "US$", "USD"})


def _merge_currency_tokens(line_words: list[dict[str, object]]) -> list[dict[str, object]]:
    """Merge standalone currency symbols ('$', 'US$') into the following numeric token."""
    merged: list[dict[str, object]] = []
    i = 0
    while i < len(line_words):
        cur = line_words[i]
        tok = str(cur["text"]).strip()
        if (
            tok in _CURRENCY_TOKENS
            and i + 1 < len(line_words)
            and parse_number(str(line_words[i + 1]["text"]), dash_as_zero=True) is not None
        ):
            nxt = line_words[i + 1]
            merged.append(
                {
                    "text": f"{tok}{nxt['text']}",
                    "x0": float(cur["x0"]),  # type: ignore[arg-type]
                    "top": min(float(cur["top"]), float(nxt["top"])),  # type: ignore[arg-type]
                    "x1": float(nxt["x1"]),  # type: ignore[arg-type]
                    "bottom": max(float(cur["bottom"]), float(nxt["bottom"])),  # type: ignore[arg-type]
                }
            )
            i += 2
            continue
        merged.append(cur)
        i += 1
    return merged


_MONTH_WORDS = frozenset(
    {
        "jan",
        "jan.",
        "january",
        "feb",
        "feb.",
        "february",
        "mar",
        "mar.",
        "march",
        "apr",
        "apr.",
        "april",
        "may",
        "jun",
        "jun.",
        "june",
        "jul",
        "jul.",
        "july",
        "aug",
        "aug.",
        "august",
        "sep",
        "sep.",
        "sept",
        "sept.",
        "september",
        "oct",
        "oct.",
        "october",
        "nov",
        "nov.",
        "november",
        "dec",
        "dec.",
        "december",
    }
)
_HEADER_DATE_WORDS = _MONTH_WORDS | frozenset(
    {
        "as",
        "of",
        "for",
        "the",
        "year",
        "years",
        "ended",
        "ending",
        "months",
        "period",
        "balance",
        "opening",
        "beginning",
        "closing",
        "fiscal",
        "fy",
        "cy",
        "py",
        "prior",
        "current",
        "and",
        "at",
    }
)
_LABEL_COL_HEADERS = frozenset(
    {
        "line item",
        "description",
        "account",
        "category",
        "asset",
        "item",
        "particulars",
        "note",
        "notes",
        "ref",
        "reference",
    }
)


_YEAR_HDR_TOK_RE = re.compile(
    r"^(?:"
    r"(?:(?:fye|fy|cy|py|ye)\s*)?(?:\d{1,2}[./-]\d{1,2}[./-])?(?:19|20)\d{2},?"
    r"|(?:fye|fy|cy|py|ye)\s*\d{2},?"
    r"|\d{1,2}[./-]\d{1,2}[./-]\d{2},?"
    r"|(?:19|20)\d{2}-\d{2}-\d{2},?"
    r")$",
    re.I,
)
_YEAR_HDR_TOK_2DIGIT_ONLY_RE = re.compile(
    r"^(?:(?:fye|fy|cy|py|ye)\s*\d{2}|\d{1,2}[./-]\d{1,2}[./-]\d{2}),?$",
    re.I,
)
_FULL_DATE_TOK_RE = re.compile(
    r"^(?:"
    r"\d{1,2}[./-]\d{1,2}[./-](?:(?:19|20)\d{2}|\d{2})"
    r"|(?:19|20)\d{2}-\d{2}-\d{2}"
    r"),?$"
)
_DATE_ROW_LABEL_RE = re.compile(
    r"\b(?:maturity|expiration|expiry|due|issued|effective|inception|commencement|originated)\b",
    re.I,
)
_HEADER_NUMBER_WORDS = frozenset(
    {"one", "two", "three", "four", "six", "nine", "twelve", "twelve-month"}
)


def _allow_two_digit_year_header(texts: list[str]) -> bool:
    """Two-digit year tokens ('FY25', '12/31/25') are valid only in a multi-year header row."""
    return sum(1 for t in texts if _YEAR_HDR_TOK_RE.fullmatch(t)) >= 2


def _is_year_header_token(tok: str, *, allow_two_digit: bool) -> bool:
    """Return True if token is a year/date header token under the row's 2-digit gate."""
    if not _YEAR_HDR_TOK_RE.fullmatch(tok):
        return False
    return allow_two_digit or not _YEAR_HDR_TOK_2DIGIT_ONLY_RE.fullmatch(tok)


def _is_allowed_header_label_cluster(cl_text: str) -> bool:
    """Return True if a leading header cluster is a label/date header, not a data-row label."""
    low = " ".join(cl_text.lower().split())
    if low in _LABEL_COL_HEADERS:
        return True
    if _UNIT_SUBTITLE_RE.match(cl_text):
        return True
    tokens = re.findall(r"[a-z]+|\d+", low)
    if not tokens:
        return True
    for tok in tokens:
        if tok in _HEADER_DATE_WORDS or tok in _HEADER_NUMBER_WORDS:
            continue
        if re.fullmatch(r"(?:[1-9]|[12]\d|3[01])", tok):
            continue
        if re.fullmatch(r"(?:19|20)\d{2}", tok):
            continue
        return False
    return True


_PERIOD_UNIT_WORDS = frozenset(
    {"month", "months", "quarter", "quarters", "week", "weeks", "year", "years", "day", "days"}
)


_NON_YEAR_HEADER_CUES = (
    "common stock",
    "preferred stock",
    "apic",
    "additional paid",
    "paid-in",
    "paid in",
    "retained earnings",
    "accumulated",
    "treasury",
    "aoci",
    "comprehensive",
    "total",
    "opening",
    "beginning",
    "additions",
    "disposals",
    "depreciation",
    "amortization",
    "closing",
    "ending",
    "current",
    "prior",
    "gross",
    "net",
)


def _line_word_space_thresh(line_words: list[dict[str, object]]) -> float:
    """Compute single-word-space threshold for a line (~0.55 * average word height, min 5.0pt)."""
    if not line_words:
        return 5.5
    heights = [
        max(1.0, float(w["bottom"]) - float(w["top"]))  # type: ignore[arg-type]
        for w in line_words
    ]
    return max(5.0, 0.55 * (sum(heights) / len(heights)))


def _is_space_glued_to_text(
    line_words: list[dict[str, object]],
    idx: int,
    word_space_thresh: float,
) -> bool:
    """Return True if token `idx` belongs to a single-space-connected run containing label text.

    Catches inline label numbers regardless of commas or intervening day numbers, e.g.:
    - 'Senior ... due 2030' ('2030' glued to 'due')
    - 'Balance at December 31, 2023' ('2023' glued to '31,' glued to 'December')
    - 'Balance at December 31 2023' ('2023' glued to '31' glued to 'December')
    - 'Revenue 2025' ('2025' glued to 'Revenue')
    """
    j = idx
    while j >= 1:
        gap = float(line_words[j]["x0"]) - float(line_words[j - 1]["x1"])  # type: ignore[arg-type]
        if gap >= word_space_thresh:
            return False
        prev_tok = str(line_words[j - 1]["text"]).strip()
        if prev_tok not in _CURRENCY_TOKENS and parse_number(prev_tok, dash_as_zero=True) is None:
            return True
        j -= 1
    return False


def _cluster_numeric_support_below(
    cluster_spans: list[tuple[float, float, float]],
    upcoming_lines: list[tuple[float, list[dict[str, object]]]],
) -> list[int]:
    """Count how many genuine value-column numeric tokens below align closest to each cluster.

    Excludes numbers that are single-space-connected to label text (e.g. 'due 2030',
    'December 31, 2023') so embedded label numbers never fabricate support for a label column.
    """
    counts = [0] * len(cluster_spans)
    if not cluster_spans or not upcoming_lines:
        return counts

    def _dist_to_span(
        w_x0: float, w_x1: float, _w_xc: float, span: tuple[float, float, float]
    ) -> float:
        sx0, sx1, _sxc = span
        if w_x1 >= sx0 and w_x0 <= sx1:
            return 0.0
        return min(abs(w_x0 - sx1), abs(sx0 - w_x1))

    for _top, raw_w in upcoming_lines[:25]:
        lw = _merge_currency_tokens(raw_w)
        if not lw:
            continue
        word_space_thresh = _line_word_space_thresh(lw)
        idx = len(lw) - 1
        while idx >= 0:
            tok = str(lw[idx]["text"]).strip()
            if tok in _CURRENCY_TOKENS:
                idx -= 1
                continue
            if parse_number(tok, dash_as_zero=True) is None:
                break
            if _is_space_glued_to_text(lw, idx, word_space_thresh) and not tok.startswith(
                ("$", "US$", "USD")
            ):
                break
            # Skip index 0 when it is a bare 4-digit maturity year (e.g. "2026  100")
            if idx == 0 and len(lw) >= 2 and re.fullmatch(r"(?:19|20)\d{2}", tok):
                break
            wx0 = float(lw[idx]["x0"])  # type: ignore[arg-type]
            wx1 = float(lw[idx]["x1"])  # type: ignore[arg-type]
            wxc = (wx0 + wx1) / 2.0
            best_i = min(
                range(len(cluster_spans)),
                key=lambda i: (
                    _dist_to_span(wx0, wx1, wxc, cluster_spans[i]),
                    abs(wxc - cluster_spans[i][2]),
                ),
            )
            counts[best_i] += 1
            idx -= 1
    return counts


def _group_header_clusters(
    line_words: list[dict[str, object]],
) -> list[list[dict[str, object]]]:
    """Group header-line words into horizontal column clusters separated by inter-column gutters."""
    col_gap_thresh = _line_word_space_thresh(line_words)
    clusters: list[list[dict[str, object]]] = []
    for w in line_words:
        if not clusters:
            clusters.append([w])
            continue
        prev = clusters[-1][-1]
        gap = float(w["x0"]) - float(prev["x1"])  # type: ignore[arg-type]
        if gap >= col_gap_thresh:
            clusters.append([w])
        else:
            clusters[-1].append(w)
    return clusters


def _combine_stacked_header_lines(
    top_words: list[dict[str, object]],
    bot_words: list[dict[str, object]],
) -> list[dict[str, object]]:
    """Combine a genuine two-line stacked column header (e.g. 'Common / Paid-in / Retained' over
    'Stock / Capital / Earnings / Total') into aligned synthetic column-header word dicts.

    Strict guards prevent spanning date headers ('Year Ended December 31,') or statement titles
    ('Consolidated Balance Sheets') from ever being merged into a column header row:
    - Both lines must have >= 2 distinct horizontal clusters.
    - No top cluster may span across > 1 bottom cluster.
    - At least 2 distinct top clusters must align 1-to-1 with bottom clusters.
    """
    top_clusters = _group_header_clusters(top_words)
    bot_clusters = _group_header_clusters(bot_words)
    if len(top_clusters) < 2 or len(bot_clusters) < 2:
        return []

    def _span(cl: list[dict[str, object]]) -> tuple[float, float, float, float, float, str]:
        x0 = float(cl[0]["x0"])  # type: ignore[arg-type]
        x1 = float(cl[-1]["x1"])  # type: ignore[arg-type]
        top = min(float(w["top"]) for w in cl)  # type: ignore[arg-type]
        bot = max(float(w["bottom"]) for w in cl)  # type: ignore[arg-type]
        txt = " ".join(str(w["text"]).strip() for w in cl).strip()
        return x0, x1, (x0 + x1) / 2.0, top, bot, txt

    t_spans = [_span(cl) for cl in top_clusters]
    b_spans = [_span(cl) for cl in bot_clusters]

    # Reject if any top cluster spans across 2+ bottom clusters (spanning super-header)
    for tx0, tx1, _txc, _ttop, _tbot, _ttxt in t_spans:
        hit_count = sum(
            1
            for bx0, bx1, _bxc, _btop, _bbot, _btxt in b_spans
            if tx1 >= bx0 - 4.0 and tx0 <= bx1 + 4.0
        )
        if hit_count > 1:
            return []

    used_top: set[int] = set()
    merged: list[dict[str, object]] = []

    for bx0, bx1, bxc, btop, bbot, btxt in b_spans:
        best_ti: int | None = None
        best_dist = 1e9
        for ti, (tx0, tx1, txc, _ttop, _tbot, _ttxt) in enumerate(t_spans):
            if ti in used_top:
                continue
            overlaps = tx1 >= bx0 - 12.0 and tx0 <= bx1 + 12.0
            dist = abs(txc - bxc)
            if overlaps and dist < best_dist:
                best_dist = dist
                best_ti = ti
        if best_ti is not None:
            used_top.add(best_ti)
            tx0, tx1, _txc, ttop, _tbot, ttxt = t_spans[best_ti]
            merged.append(
                {
                    "text": f"{ttxt} {btxt}".strip(),
                    "x0": min(tx0, bx0),
                    "x1": max(tx1, bx1),
                    "top": min(ttop, btop),
                    "bottom": bbot,
                }
            )
        else:
            merged.append(
                {
                    "text": btxt,
                    "x0": bx0,
                    "x1": bx1,
                    "top": btop,
                    "bottom": bbot,
                }
            )

    if len(used_top) < 2:
        return []
    merged.sort(key=lambda w: float(w["x0"]))  # type: ignore[arg-type]
    return merged


def _parse_borderless_header_row(
    line_words: list[dict[str, object]],
    full_text: str,
    upcoming_lines: list[tuple[float, list[dict[str, object]]]] | None = None,
    *,
    pre_clustered: bool = False,
    active_col_count: int = 0,
) -> list[tuple[str, float, float, float]]:
    """Detect a borderless column-header row and return [(label, x_center, x0, x1), ...].

    Supports dated headers ('2025  2024'), non-year multi-column headers
    ('Common Stock  APIC  Retained Earnings  Total', 'Products  Services  Total'), and
    two-line stacked headers. Uses data-driven column-alignment support from upcoming rows
    (never a hardcoded pixel cutoff) to drop leading label/title headers and reject left-margin
    year group rows ('2025' / '2024') under multi-column tables.
    """
    if not line_words or len(full_text) >= 160:
        return []

    texts = [tok for w in line_words for tok in str(w["text"]).strip().split()]
    allow_two_digit = _allow_two_digit_year_header(texts)

    def _is_year_tok(tok: str) -> bool:
        return _is_year_header_token(tok, allow_two_digit=allow_two_digit)

    year_bearing_tokens = [t for t in texts if _is_year_tok(t) or _FULL_DATE_TOK_RE.fullmatch(t)]
    has_year = bool(year_bearing_tokens)

    # Reject any line containing non-year numbers or dashes (except a day 1..31 right after a
    # month or a 1-2 digit period count immediately followed by a period unit word)
    for idx, tok in enumerate(texts):
        if _is_year_tok(tok) or _FULL_DATE_TOK_RE.fullmatch(tok):
            continue
        prev_low = texts[idx - 1].lower() if idx > 0 else ""
        next_low = texts[idx + 1].lower() if idx + 1 < len(texts) else ""
        if re.fullmatch(r"(?:[1-9]|[12]\d|3[01]),?", tok) and prev_low in _MONTH_WORDS:
            continue
        if re.fullmatch(r"\d{1,2},?", tok) and next_low in _PERIOD_UNIT_WORDS:
            continue
        if parse_number(tok, dash_as_zero=True) is not None:
            return []

    clusters = [[w] for w in line_words] if pre_clustered else _group_header_clusters(line_words)

    # Regression guard: a data row whose only year-bearing tokens are full numeric dates
    # (e.g. 'Maturity date   6/30/2028', 'Lease expiration date   12/31/2030') is NEVER a new
    # column header inside an active multi-column table, and is only a single-column header when
    # it has no date-row label and upcoming rows really expose one aligned numeric value column.
    full_date_tokens = [t for t in texts if _FULL_DATE_TOK_RE.fullmatch(t)]
    only_full_dates = bool(year_bearing_tokens) and all(
        _FULL_DATE_TOK_RE.fullmatch(t) for t in year_bearing_tokens
    )
    distinct_full_dates = {t.rstrip(",") for t in full_date_tokens}
    if only_full_dates and len(distinct_full_dates) < 2:
        if active_col_count >= 2:
            return []
        non_date_text = " ".join(t for t in texts if not _FULL_DATE_TOK_RE.fullmatch(t))
        if _DATE_ROW_LABEL_RE.search(non_date_text):
            return []
        date_words = [w for w in line_words if _FULL_DATE_TOK_RE.fullmatch(str(w["text"]).strip())]
        if not date_words:
            return []
        date_x0 = min(float(w["x0"]) for w in date_words)  # type: ignore[arg-type]
        date_x1 = max(float(w["x1"]) for w in date_words)  # type: ignore[arg-type]
        aligned_hits = 0
        for _t, raw_w in (upcoming_lines or [])[:15]:
            lw = _merge_currency_tokens(raw_w)
            if not lw:
                continue
            lw_toks = [str(w["text"]).strip() for w in lw]
            row_txt = " ".join(lw_toks).strip()
            row_low = row_txt.lower()
            lw_allow_two = _allow_two_digit_year_header(lw_toks)
            lw_year_count = sum(
                1 for tk in lw_toks if _is_year_header_token(tk, allow_two_digit=lw_allow_two)
            )
            if lw_year_count >= 2:
                has_other_num = False
                for ti_k, tk_k in enumerate(lw_toks):
                    if _is_year_header_token(tk_k, allow_two_digit=lw_allow_two):
                        continue
                    if _FULL_DATE_TOK_RE.fullmatch(tk_k):
                        continue
                    prev_l = lw_toks[ti_k - 1].lower() if ti_k > 0 else ""
                    next_l = lw_toks[ti_k + 1].lower() if ti_k + 1 < len(lw_toks) else ""
                    if re.fullmatch(r"(?:[1-9]|[12]\d|3[01]),?", tk_k) and prev_l in _MONTH_WORDS:
                        continue
                    if re.fullmatch(r"\d{1,2},?", tk_k) and next_l in _PERIOD_UNIT_WORDS:
                        continue
                    if parse_number(tk_k, dash_as_zero=True) is not None:
                        has_other_num = True
                        break
                if not has_other_num:
                    break
            ws_th = _line_word_space_thresh(lw)
            date_row_vals: list[dict[str, object]] = []
            if len(lw) >= 2:
                j = len(lw) - 1
                while j >= 1:
                    tk = lw_toks[j]
                    if tk in _CURRENCY_TOKENS:
                        j -= 1
                        continue
                    if parse_number(tk, dash_as_zero=True) is None:
                        break
                    if _is_space_glued_to_text(lw, j, ws_th) and not tk.startswith(
                        ("$", "US$", "USD")
                    ):
                        break
                    date_row_vals.append(lw[j])
                    j -= 1
            if not date_row_vals:
                if not row_txt.endswith(":"):
                    rk, rst, _rn, _rt = classify_title(row_txt)
                    is_stmt_title = (
                        rst is not None
                        and rst.value != "other"
                        and bool(
                            re.search(
                                r"\b(?:balance\s+sheets?|statements?\s+of\b|"
                                r"income\s+statements?|cash\s+flows?\s+statements?)\b",
                                row_low,
                            )
                        )
                    )
                    if rk == "note" or is_stmt_title:
                        break
                continue
            if len(date_row_vals) >= 2:
                return []
            if any(
                float(v["x1"]) >= date_x0 - 25.0 and float(v["x0"]) <= date_x1 + 25.0  # type: ignore[arg-type]
                for v in date_row_vals
            ):
                aligned_hits += 1
        if aligned_hits == 0:
            return []

    # Regression guard: inside an already-open multi-column table, a row with full date values
    # and a real line-item label cluster (e.g. 'Maturity date   6/30/2028   6/30/2029') is a
    # date-valued data row, NEVER a replacement column header.
    if active_col_count >= 2 and full_date_tokens and len(clusters) >= 2:
        first_cl_text = " ".join(str(w["text"]).strip() for w in clusters[0]).strip()
        first_cl_tokens = first_cl_text.split()
        first_is_header = _is_allowed_header_label_cluster(first_cl_text) or all(
            _FULL_DATE_TOK_RE.fullmatch(t)
            or _is_year_header_token(t, allow_two_digit=allow_two_digit)
            for t in first_cl_tokens
        )
        if not first_is_header:
            return []

    # Reject narrative sentences (single cluster with non-date prose like "adopted in 2023")
    # AND reject left-margin standalone year group rows ('2025' / '2024') when a multi-column
    # header is already active or upcoming rows have multiple value columns / don't align!
    if len(clusters) == 1:
        if not has_year:
            return []
        cluster_tokens = [re.sub(r"[^a-z0-9.]", "", t.lower()) for t in texts]
        non_date = [
            t
            for t in cluster_tokens
            if t
            and t not in _HEADER_DATE_WORDS
            and not re.fullmatch(r"(?:19|20)\d{2}", t)
            and not re.fullmatch(r"(?:[1-9]|[12]\d|3[01])", t)
        ]
        if non_date:
            return []
        if "and" in cluster_tokens:
            return []
        is_single_year = len(texts) == 1 and bool(re.fullmatch(r"(?:19|20)\d{2},?", texts[0]))
        if is_single_year:
            # Verify the standalone year sits above a real value column (not at the left label
            # margin). Stop lookahead at the next statement/note heading or multi-column header!
            cl_x0 = float(clusters[0][0]["x0"])  # type: ignore[arg-type]
            cl_x1 = float(clusters[0][-1]["x1"])  # type: ignore[arg-type]
            aligned_hits = 0
            multi_val_rows = 0
            label_x0s: list[float] = []
            for _t, raw_w in (upcoming_lines or [])[:12]:
                lw = _merge_currency_tokens(raw_w)
                if not lw:
                    continue
                row_txt = " ".join(str(w["text"]) for w in lw).strip()
                row_low = row_txt.lower()
                lw_toks = [str(w["text"]).strip() for w in lw]
                # Stop lookahead IMMEDIATELY on ANY subsequent multi-year header row (e.g.
                # '2025  2024', '(in thousands)  2025  2024', 'December 31,  2025  2024',
                # 'Description  2025  2024', 'Supplemental disclosures  2025  2024') BEFORE
                # scanning row_vals (otherwise the years parse as multiple monetary values!).
                lw_allow_two = _allow_two_digit_year_header(lw_toks)
                year_tok_count = sum(
                    1 for tk in lw_toks if _is_year_header_token(tk, allow_two_digit=lw_allow_two)
                )
                if year_tok_count >= 2:
                    has_other_num = False
                    for ti_k, tk_k in enumerate(lw_toks):
                        if _is_year_header_token(tk_k, allow_two_digit=lw_allow_two):
                            continue
                        prev_l = lw_toks[ti_k - 1].lower() if ti_k > 0 else ""
                        next_l = lw_toks[ti_k + 1].lower() if ti_k + 1 < len(lw_toks) else ""
                        if (
                            re.fullmatch(r"(?:[1-9]|[12]\d|3[01]),?", tk_k)
                            and prev_l in _MONTH_WORDS
                        ):
                            continue
                        if re.fullmatch(r"\d{1,2},?", tk_k) and next_l in _PERIOD_UNIT_WORDS:
                            continue
                        if parse_number(tk_k, dash_as_zero=True) is not None:
                            has_other_num = True
                            break
                    if not has_other_num:
                        break

                ws_th = _line_word_space_thresh(lw)
                row_vals: list[dict[str, object]] = []
                if len(lw) >= 2:
                    j = len(lw) - 1
                    while j >= 1:
                        tk = str(lw[j]["text"]).strip()
                        if tk in _CURRENCY_TOKENS:
                            j -= 1
                            continue
                        if parse_number(tk, dash_as_zero=True) is None:
                            break
                        if _is_space_glued_to_text(lw, j, ws_th) and not tk.startswith(
                            ("$", "US$", "USD")
                        ):
                            break
                        row_vals.append(lw[j])
                        j -= 1

                # NEVER treat a data row carrying monetary values (e.g. 'Consolidated revenue 500')
                # as a section heading or column header!
                if not row_vals:
                    if not row_txt.endswith(":"):
                        rk, rst, _rn, _rt = classify_title(row_txt)
                        is_standalone_stmt_title = (
                            rst is not None
                            and rst.value != "other"
                            and bool(
                                re.search(
                                    r"\b(?:balance\s+sheets?|statements?\s+of\b|"
                                    r"income\s+statements?|cash\s+flows?\s+statements?)\b",
                                    row_low,
                                )
                            )
                        )
                        if rk == "note" or is_standalone_stmt_title:
                            break
                    # Stop lookahead ONLY on a genuine subsequent multi-column header row
                    # (has year column(s) OR multi-column table header cues — NOT sub-headers like
                    # 'Assets   (in thousands)' or 'Assets   (Unaudited)').
                    lw_clusters = _group_header_clusters(lw)
                    if len(lw_clusters) >= 2:
                        has_non_year_num = False
                        for ti_k, tk_k in enumerate(lw_toks):
                            if _is_year_header_token(tk_k, allow_two_digit=lw_allow_two):
                                continue
                            prev_l = lw_toks[ti_k - 1].lower() if ti_k > 0 else ""
                            next_l = lw_toks[ti_k + 1].lower() if ti_k + 1 < len(lw_toks) else ""
                            if (
                                re.fullmatch(r"(?:[1-9]|[12]\d|3[01]),?", tk_k)
                                and prev_l in _MONTH_WORDS
                            ):
                                continue
                            if re.fullmatch(r"\d{1,2},?", tk_k) and next_l in _PERIOD_UNIT_WORDS:
                                continue
                            if parse_number(tk_k, dash_as_zero=True) is not None:
                                has_non_year_num = True
                                break
                        if not has_non_year_num:
                            lw_has_year = any(
                                _is_year_header_token(tk_k, allow_two_digit=lw_allow_two)
                                for tk_k in lw_toks
                            )
                            lw_cl_txts = [
                                " ".join(str(w["text"]).strip() for w in cl).strip().lower()
                                for cl in lw_clusters
                            ]
                            lw_cues = sum(
                                1
                                for ct in lw_cl_txts
                                if any(cue in ct for cue in _NON_YEAR_HEADER_CUES)
                            )
                            if (
                                lw_has_year
                                or lw_cues >= 2
                                or (lw_cues >= 1 and len(lw_clusters) >= 3)
                            ):
                                break
                    continue

                if row_vals:
                    label_x0s.append(float(lw[0]["x0"]))  # type: ignore[arg-type]
                    # Count non-note-ref value tokens (note refs sit left of the year column
                    # as small positive integers 1..99 when the rightmost value aligns)
                    aligned_on_row = [
                        rv
                        for rv in row_vals
                        if float(rv["x1"]) >= cl_x0 - 25.0 and float(rv["x0"]) <= cl_x1 + 25.0  # type: ignore[arg-type]
                    ]
                    if aligned_on_row:
                        aligned_hits += 1
                    other_vals = [rv for rv in row_vals if rv not in aligned_on_row]
                    non_note_others = [
                        rv
                        for rv in other_vals
                        if not (
                            aligned_on_row
                            and float(rv["x1"]) < cl_x0 - 25.0  # type: ignore[arg-type]
                            and re.fullmatch(r"\d{1,2}", str(rv["text"]).strip())
                        )
                    ]
                    if len(aligned_on_row) + len(non_note_others) >= 2:
                        multi_val_rows += 1
            if aligned_hits == 0:
                return []
            if label_x0s:
                label_x0s.sort()
                med_label_x0 = label_x0s[len(label_x0s) // 2]
                if cl_x0 <= med_label_x0 + 25.0:
                    return []
            if multi_val_rows > 0:
                return []

    cluster_spans = [
        (
            float(cl[0]["x0"]),  # type: ignore[arg-type]
            float(cl[-1]["x1"]),  # type: ignore[arg-type]
            (float(cl[0]["x0"]) + float(cl[-1]["x1"])) / 2.0,  # type: ignore[arg-type]
        )
        for cl in clusters
    ]
    support_counts = _cluster_numeric_support_below(cluster_spans, upcoming_lines or [])

    if not has_year:
        # Recognize non-year multi-column headers (equity statements, roll-forwards, segment tables)
        if len(clusters) < 2:
            return []
        cluster_texts = [
            " ".join(str(w["text"]).strip() for w in cl).strip().lower() for cl in clusters
        ]
        cue_hits = sum(1 for ct in cluster_texts if any(cue in ct for cue in _NON_YEAR_HEADER_CUES))
        supported_cols = sum(1 for c in support_counts if c > 0)
        if cue_hits < 2 and not (cue_hits >= 1 and supported_cols >= 2):
            return []

    # Build (header_text, x_center, x0, x1) per cluster.
    # Drop a leading non-year cluster when it is a known label/unit header OR has zero aligned
    # numeric values beneath it while later columns DO have aligned numeric values.
    cols: list[tuple[str, float, float, float]] = []
    for cl_i, cl in enumerate(clusters):
        cl_text = " ".join(str(w["text"]).strip() for w in cl).strip()
        if not cl_text:
            continue
        cl_x0, cl_x1, cl_xc = cluster_spans[cl_i]
        cl_has_year = bool(
            _is_year_tok(cl_text)
            or _FULL_DATE_TOK_RE.fullmatch(cl_text)
            or re.search(
                r"(?:\b(?:fye|fy|cy|py|ye)|(?<![A-Za-z0-9]))(?:19|20)\d{2}\b",
                cl_text,
                re.I,
            )
        )
        if not cols and not cl_has_year and cl_i < len(clusters) - 1:
            low_cl = cl_text.lower()
            is_known_lbl = low_cl in _LABEL_COL_HEADERS or bool(_UNIT_SUBTITLE_RE.match(cl_text))
            has_no_values_below = support_counts[cl_i] == 0 and sum(support_counts[cl_i + 1 :]) > 0
            if is_known_lbl or has_no_values_below:
                continue
        # Split tightly spaced year tokens in a single cluster (e.g. "2025 2024", "FY2025 FY2024")
        if len(cl) >= 2 and all(
            _is_year_tok(str(w["text"]).strip())
            or _FULL_DATE_TOK_RE.fullmatch(str(w["text"]).strip())
            for w in cl
        ):
            for w in cl:
                wx0 = float(w["x0"])  # type: ignore[arg-type]
                wx1 = float(w["x1"])  # type: ignore[arg-type]
                cols.append((str(w["text"]).strip().rstrip(","), (wx0 + wx1) / 2.0, wx0, wx1))
        else:
            cols.append((cl_text, cl_xc, cl_x0, cl_x1))

    return cols


def _extract_borderless_tables(
    words: list[dict[str, object]],
) -> list[
    tuple[str, PresentationUnit | None, list[list[str | None]], list[list[BoundingBox | None]]]
]:
    """Extract one or more borderless tables/notes from PDF words (supports multi-section pages)."""
    lines = _cluster_words_into_lines(words)
    blocks: list[
        tuple[str, PresentationUnit | None, list[list[str | None]], list[list[BoundingBox | None]]]
    ] = []

    heading = ""
    block_unit: PresentationUnit | None = None
    header_cols: list[tuple[str, float, float, float]] = []
    raw_rows: list[list[str | None]] = []
    cell_bboxes: list[list[BoundingBox | None]] = []

    def _flush() -> None:
        nonlocal header_cols, raw_rows, cell_bboxes
        if len(raw_rows) > 1:
            blocks.append((heading, block_unit, raw_rows, cell_bboxes))
        header_cols = []
        raw_rows = []
        cell_bboxes = []

    skip_next_line = False
    pending_date_prefix: tuple[float, float, float, str] | None = None
    for line_idx, (top_y, raw_line_words) in enumerate(lines):
        if skip_next_line:
            skip_next_line = False
            continue
        line_words = _merge_currency_tokens(raw_line_words)
        texts = [str(w["text"]) for w in line_words]
        full = " ".join(texts).strip()
        if not full:
            continue

        # Skip pure page numbers, NEVER discarding a standalone 4-digit calendar year ('2025')
        # that may be a single-column table header!
        if re.fullmatch(r"(?:page\s*)?\d+(?:\s+of\s+\d+)?", full, re.I) and not re.fullmatch(
            r"(?:19|20)\d{2}", full
        ):
            continue

        # 1. Detect single-line column-header row FIRST (captures 'In thousands  2025  2024',
        #    'Note  2025  2024', single-year '2025', and single-line non-year headers).
        detected_cols = _parse_borderless_header_row(
            line_words,
            full,
            upcoming_lines=lines[line_idx + 1 :],
            active_col_count=len(header_cols),
        )
        if detected_cols:
            # Enrich a single-column bare-year header ('2025') with an immediately preceding
            # aligned month-day prefix ('December 31,') WITHOUT shifting the column's x-bounds.
            if (
                len(detected_cols) == 1
                and pending_date_prefix is not None
                and re.fullmatch(r"(?:19|20)\d{2}", detected_cols[0][0].strip())
            ):
                p_top, p_x0, p_x1, p_txt = pending_date_prefix
                h_lbl, h_xc, h_x0, h_x1 = detected_cols[0]
                if 0.0 <= top_y - p_top <= 20.0 and p_x1 >= h_x0 - 20.0 and p_x0 <= h_x1 + 20.0:
                    detected_cols = [(f"{p_txt} {h_lbl}".strip(), h_xc, h_x0, h_x1)]
            pending_date_prefix = None
            if raw_rows:
                _flush()
            u_in_hdr = detect_unit(full, default=PresentationUnit.DOLLARS)
            if u_in_hdr is not PresentationUnit.DOLLARS:
                block_unit = u_in_hdr
            header_cols = detected_cols
            continue

        # 2. Pure unit-only subtitle line (no column years)
        if _UNIT_SUBTITLE_RE.match(full):
            pending_date_prefix = None
            detected = detect_unit(full, default=PresentationUnit.DOLLARS)
            if detected is not PresentationUnit.DOLLARS:
                block_unit = detected
            continue

        # 3. Detect statement/note heading line BEFORE stacked-header merging so statement titles
        #    within 18pt of a column header are NEVER swallowed into the header row.
        if not full.endswith(":"):
            kind, stype, _note_num, _ = classify_title(full)
            is_note_heading = kind == "note"
            is_stmt_heading = (
                stype is not None
                and stype.value != "other"
                and (
                    not raw_rows
                    or any(
                        kw in full.lower()
                        for kw in (
                            "balance sheet",
                            "statement of",
                            "statements of",
                            "consolidated",
                            "income statement",
                            "cash flow",
                        )
                    )
                )
            )
            if is_note_heading or is_stmt_heading:
                last_tok = texts[-1].strip()
                last_is_money = (
                    parse_number(last_tok, dash_as_zero=False) is not None
                    and not re.fullmatch(r"(?:19|20)\d{2},?", last_tok)
                    and not (is_note_heading and len(texts) <= 2)
                )
                if not last_is_money:
                    pending_date_prefix = None
                    if raw_rows:
                        _flush()
                    heading = full
                    u_in_title = detect_unit(full, default=PresentationUnit.DOLLARS)
                    block_unit = u_in_title if u_in_title is not PresentationUnit.DOLLARS else None
                    continue

        # 4. Skip bare date-subtitle lines ONLY when they carry NO trailing monetary figures!
        #    Rows like 'At beginning of year   90   70' or 'At January 1, 2025   100  50  150'
        #    have gutter-separated numeric columns and MUST be kept as data rows.
        line_ws_thresh = _line_word_space_thresh(line_words)
        last_tok_clean = str(line_words[-1]["text"]).strip()
        has_trailing_value = (
            len(line_words) >= 2
            and parse_number(last_tok_clean, dash_as_zero=True) is not None
            and not _is_space_glued_to_text(line_words, len(line_words) - 1, line_ws_thresh)
        )
        is_month_day_prefix = bool(
            re.fullmatch(
                r"(?:january|february|march|april|may|june|july|august|september|"
                r"october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|"
                r"oct|nov|dec)\.?\s+\d{1,2},?",
                full,
                re.I,
            )
        )
        if not has_trailing_value and (_DATE_SUBTITLE_RE.match(full) or is_month_day_prefix):
            if is_month_day_prefix:
                pending_date_prefix = (
                    top_y,
                    float(line_words[0]["x0"]),  # type: ignore[arg-type]
                    float(line_words[-1]["x1"]),  # type: ignore[arg-type]
                    full,
                )
            else:
                pending_date_prefix = None
            continue
        pending_date_prefix = None

        # 5. Detect two-line stacked multi-column non-year headers (e.g. 'Common / Paid-in /
        #    Retained' over 'Stock / Capital / Earnings / Total') ONLY after ruling out titles
        #    and subtitles, and NEVER merge into a next line containing bare year headers.
        if line_idx + 1 < len(lines):
            next_top, next_raw = lines[line_idx + 1]
            if 0.0 <= next_top - top_y <= 18.0:
                next_words = _merge_currency_tokens(next_raw)
                next_texts = [str(w["text"]).strip() for w in next_words]
                next_allow_two = _allow_two_digit_year_header(next_texts)
                next_has_year = any(
                    _is_year_header_token(t, allow_two_digit=next_allow_two) for t in next_texts
                )
                if not next_has_year:
                    combined_words = _combine_stacked_header_lines(line_words, next_words)
                    if combined_words:
                        combined_full = " ".join(str(w["text"]) for w in combined_words).strip()
                        stacked_cols = _parse_borderless_header_row(
                            combined_words,
                            combined_full,
                            upcoming_lines=lines[line_idx + 2 :],
                            pre_clustered=True,
                        )
                        if stacked_cols:
                            if raw_rows:
                                _flush()
                            u_in_hdr = detect_unit(combined_full, default=PresentationUnit.DOLLARS)
                            if u_in_hdr is not PresentationUnit.DOLLARS:
                                block_unit = u_in_hdr
                            header_cols = stacked_cols
                            skip_next_line = True
                            continue

        # Scan from RIGHT TO LEFT for contiguous trailing numeric tokens.
        # Keep index 0 as a label for maturity rows like "2026  100", EXCEPT when all tokens
        # sit under the value columns (an unlabelled subtotal row like "150  130").
        max_cols = len(header_cols) if header_cols else len(line_words)
        tok0 = str(line_words[0]["text"]).strip()
        tok0_xc = (float(line_words[0]["x0"]) + float(line_words[0]["x1"])) / 2.0  # type: ignore[arg-type]
        is_unlabelled_subtotal = (
            bool(header_cols)
            and len(line_words) == len(header_cols)
            and not re.fullmatch(r"(?:19|20)\d{2}", tok0)
            and abs(tok0_xc - header_cols[0][1]) <= 60.0
            and all(
                parse_number(str(w["text"]).strip(), dash_as_zero=True) is not None
                for w in line_words
            )
        )
        min_idx = 0 if is_unlabelled_subtotal else 1
        # Compute leftmost value-column boundary when column headers exist AND apply the
        # single-word-space label-run guard unconditionally (even when no header was detected)
        # so numbers embedded inside row labels ('due 2030', 'December 31, 2023', 'Revenue 2025')
        # are NEVER consumed as monetary figures.
        min_val_x: float | None = None
        if header_cols:
            first_hdr_x = min(xc for _, xc, _x0, _x1 in header_cols)
            if len(header_cols) >= 2:
                xs_sorted = sorted(xc for _, xc, _x0, _x1 in header_cols)
                col_spacing = max(xs_sorted[1] - xs_sorted[0], 40.0)
                min_val_x = first_hdr_x - min(col_spacing * 0.65, 55.0)
            else:
                min_val_x = first_hdr_x - 55.0

        word_space_thresh = _line_word_space_thresh(line_words)
        val_words: list[dict[str, object]] = []
        idx = len(line_words) - 1
        while idx >= min_idx and len(val_words) < max_cols:
            tok = str(line_words[idx]["text"]).strip()
            if tok in _CURRENCY_TOKENS:
                idx -= 1
                continue
            if parse_number(tok, dash_as_zero=True) is None:
                break
            w_x0 = float(line_words[idx]["x0"])  # type: ignore[arg-type]
            w_x1 = float(line_words[idx]["x1"])  # type: ignore[arg-type]
            w_xc = (w_x0 + w_x1) / 2.0
            if min_val_x is not None and w_xc < min_val_x:
                break
            if _is_space_glued_to_text(line_words, idx, word_space_thresh):
                is_bare_year = bool(re.fullmatch(r"(?:19|20)\d{2},?", tok))
                overlaps_hdr = any(
                    w_x1 >= hx0 - 2.0 and w_x0 <= hx1 + 2.0 for _h, _hxc, hx0, hx1 in header_cols
                )
                is_explicit_money = tok.startswith(("$", "US$", "USD")) or "," in tok
                if is_bare_year or not (is_explicit_money or overlaps_hdr):
                    break
            val_words.append(line_words[idx])
            idx -= 1
        if not val_words:
            continue
        val_words.reverse()
        label_words = [
            w for w in line_words[: idx + 1] if str(w["text"]).strip() not in _CURRENCY_TOKENS
        ]
        label = (
            "Subtotal"
            if is_unlabelled_subtotal and not label_words
            else " ".join(str(w["text"]) for w in label_words).strip()
        )
        # Reject spurious single-number prose/date lines like "... on January 1, 2023",
        # "... in 2023", "Bonds due 2031", or "December 31".
        if len(val_words) == 1:
            single_tok = str(val_words[0]["text"]).strip().rstrip(",")
            lbl_parts = label.split()
            last_lbl_word = lbl_parts[-1].lower().rstrip(",") if lbl_parts else ""
            prev_lbl_word = lbl_parts[-2].lower().rstrip(",") if len(lbl_parts) >= 2 else ""
            if re.fullmatch(r"(?:19|20)\d{2}", single_tok) and (
                last_lbl_word
                in (
                    "in",
                    "on",
                    "at",
                    "due",
                    "of",
                    "through",
                    "by",
                    "until",
                    "from",
                    "to",
                    "since",
                    "fiscal",
                    "and",
                    "before",
                    "after",
                )
                or (
                    re.fullmatch(r"(?:[1-9]|[12]\d|3[01])", last_lbl_word)
                    and prev_lbl_word in _MONTH_WORDS
                )
                or last_lbl_word in _MONTH_WORDS
            ):
                continue
            if (
                re.fullmatch(r"(?:[1-9]|[12]\d|3[01])", single_tok)
                and last_lbl_word in _MONTH_WORDS
            ):
                continue
        if not label or (
            len(val_words) == 1
            and re.fullmatch(
                r"(?:note|schedule|exhibit|table|section|part|item|footnote|appendix|page)",
                label,
                re.I,
            )
        ):
            continue

        if not raw_rows:
            if header_cols:
                cols = [hdr for hdr, _x, _x0, _x1 in header_cols]
            else:
                cols = [f"Col {k + 1}" for k in range(len(val_words))]
            raw_rows.append(["Line Item", *cols])
            cell_bboxes.append([None] * (len(cols) + 1))

        num_cols = len(raw_rows[0]) - 1
        row_cells: list[str | None] = [label] + [None] * num_cols
        row_boxes: list[BoundingBox | None] = [None for _ in range(num_cols + 1)]

        if header_cols and len(val_words) < len(header_cols):
            # Align sparse rows to the closest column header by x-coordinate
            for w in val_words:
                wx = (float(w["x0"]) + float(w["x1"])) / 2.0  # type: ignore[arg-type]
                best_col = min(range(len(header_cols)), key=lambda ci: abs(header_cols[ci][1] - wx))
                row_cells[best_col + 1] = str(w["text"])
                row_boxes[best_col + 1] = BoundingBox(
                    x0=float(w["x0"]),  # type: ignore[arg-type]
                    y0=float(w["top"]),  # type: ignore[arg-type]
                    x1=float(w["x1"]),  # type: ignore[arg-type]
                    y1=float(w["bottom"]),  # type: ignore[arg-type]
                )
        else:
            for ci, w in enumerate(val_words[:num_cols]):
                row_cells[ci + 1] = str(w["text"])
                row_boxes[ci + 1] = BoundingBox(
                    x0=float(w["x0"]),  # type: ignore[arg-type]
                    y0=float(w["top"]),  # type: ignore[arg-type]
                    x1=float(w["x1"]),  # type: ignore[arg-type]
                    y1=float(w["bottom"]),  # type: ignore[arg-type]
                )

        raw_rows.append(row_cells)
        cell_bboxes.append(row_boxes)

    _flush()
    return blocks


def _extract_borderless_table(
    words: list[dict[str, object]],
) -> tuple[str, list[list[str | None]], list[list[BoundingBox | None]]]:
    """Compatibility wrapper returning the first borderless table block on a page."""
    blocks = _extract_borderless_tables(words)
    if not blocks:
        return "", [], []
    heading, _unit, raw_rows, cell_bboxes = blocks[0]
    return heading, raw_rows, cell_bboxes


def _ensure_parent_section(
    *,
    title: str,
    doc_id: str,
    page_num: int,
    unit: PresentationUnit,
    stmt_by_key: dict[str, Statement],
    note_by_num: dict[str, Note],
    statements: list[Statement],
    notes: list[Note],
) -> str:
    sec_kind, stype, note_num, clean_title = classify_title(title)
    if sec_kind == "note":
        if note_num not in note_by_num:
            note = Note(
                id=f"{doc_id}_note_{note_num}",
                document_id=doc_id,
                number=note_num,
                title=clean_title,
                pages=[page_num],
            )
            note_by_num[note_num] = note
            notes.append(note)
        else:
            if page_num not in note_by_num[note_num].pages:
                note_by_num[note_num].pages.append(page_num)
        return note_by_num[note_num].id

    assert stype is not None
    key = stype.value if stype.value != "other" else f"other_{clean_title.lower()}"
    if key not in stmt_by_key:
        stmt_id = (
            f"{doc_id}_stmt_{stype.value}"
            if stype.value != "other"
            else f"{doc_id}_stmt_{len(statements) + 1}"
        )
        stmt = Statement(
            id=stmt_id,
            document_id=doc_id,
            statement_type=stype,
            title=clean_title,
            unit=unit,
            pages=[page_num],
        )
        stmt_by_key[key] = stmt
        statements.append(stmt)
    else:
        if page_num not in stmt_by_key[key].pages:
            stmt_by_key[key].pages.append(page_num)
    return stmt_by_key[key].id


def _attach_table_to_parent(
    parent_id: str,
    tbl_id: str,
    statements: list[Statement],
    notes: list[Note],
) -> None:
    for s in statements:
        if s.id == parent_id and tbl_id not in s.table_ids:
            s.table_ids.append(tbl_id)
            return
    for n in notes:
        if n.id == parent_id and tbl_id not in n.table_ids:
            n.table_ids.append(tbl_id)
            return


def _build_table_and_figures(
    *,
    raw_rows: list[list[str | None]],
    cell_bboxes: list[list[BoundingBox | None]],
    tbl_id: str,
    title: str,
    doc_id: str,
    file_name: str,
    parent_id: str,
    page_num: int,
    unit: PresentationUnit,
    fig_counter: int,
    reporting_year: int | None,
    py_year: int | None,
    inherited_headers: list[str] | None = None,
) -> tuple[Table | None, list[Figure], int]:
    cleaned_rows: list[list[str]] = [
        [(" ".join((c or "").split())) for c in row] for row in raw_rows
    ]
    if not cleaned_rows:
        return None, [], fig_counter

    # If row 0 already contains non-year monetary figures (e.g. page-break table continuation),
    # treat row 0 as data rather than swallowing it as column headers.
    first_row = cleaned_rows[0]
    first_row_has_data = len(first_row) >= 2 and any(
        parse_number(c, dash_as_zero=False) is not None
        and not re.fullmatch(r"(?:19|20)\d{2}", c.strip())
        for c in first_row[1:]
    )
    if first_row_has_data:
        if inherited_headers and len(inherited_headers) == len(first_row):
            headers = list(inherited_headers)
        else:
            headers = ["Line Item", *[f"Col {k}" for k in range(1, len(first_row))]]
        data_rows = cleaned_rows
        data_boxes = cell_bboxes
        row_start_idx = 0
    else:
        if len(cleaned_rows) < 2:
            return None, [], fig_counter
        headers = first_row
        data_rows = cleaned_rows[1:]
        data_boxes = cell_bboxes[1:]
        row_start_idx = 1

    col_models: list[Column] = []
    for c_idx, hdr in enumerate(headers):
        period = classify_column_period(
            hdr,
            headers[1:],
            reporting_year=reporting_year,
            py_year=py_year,
        )
        col_models.append(
            Column(id=f"{tbl_id}_col_{c_idx}", index=c_idx, header=hdr, period=period, unit=unit)
        )

    row_models: list[Row] = []
    figures: list[Figure] = []

    for offset, row_vals in enumerate(data_rows):
        r_idx = offset + row_start_idx
        if not row_vals:
            continue
        label = row_vals[0].strip()
        if not label:
            continue
        is_tot, is_sub = is_total_label(label)
        row_id = f"{tbl_id}_row_{r_idx}"
        row_fig_ids: list[str] = []

        for c_idx in range(1, len(row_vals)):
            cell_txt = row_vals[c_idx]
            parsed = parse_number(cell_txt, dash_as_zero=True)
            if parsed is None:
                continue
            col_model = (
                col_models[c_idx]
                if c_idx < len(col_models)
                else Column(id=f"{tbl_id}_col_{c_idx}", index=c_idx, header=f"Col {c_idx}")
            )
            bbox = (
                data_boxes[offset][c_idx]
                if offset < len(data_boxes) and c_idx < len(data_boxes[offset])
                else None
            )
            fig_counter += 1
            fid = f"{doc_id}_fig_{fig_counter:04d}"
            fig = Figure(
                id=fid,
                value=parsed.value,
                raw_text=parsed.raw_text,
                column=col_model.period,
                column_header=col_model.header,
                label=label,
                section=title,
                statement_or_note_id=parent_id,
                table_id=tbl_id,
                row_id=row_id,
                col_id=col_model.id,
                source_location=SourceLocation(
                    document_id=doc_id,
                    file_name=file_name,
                    page=page_num,
                    bbox=bbox,
                ),
                unit=unit,
                is_total=is_tot,
                is_subtotal=is_sub,
                footnote_refs=parsed.footnote_refs,
            )
            figures.append(fig)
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

    if not figures:
        return None, [], fig_counter

    table = Table(
        id=tbl_id,
        title=title,
        document_id=doc_id,
        statement_or_note_id=parent_id,
        unit=unit,
        columns=col_models,
        rows=row_models,
        page=page_num,
    )
    return table, figures, fig_counter
