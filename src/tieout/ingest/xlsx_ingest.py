"""XLSX and CSV ingestion for Financial Statements, Trial Balance, and AJEs."""

from __future__ import annotations

import csv
import datetime
import re
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from tieout.ingest.common import (
    classify_title,
    convert_to_pdf,
    detect_file_format,
    is_total_label,
    sha256_file,
)
from tieout.ingest.docx_ingest import _map_rendered_pdf_coords
from tieout.ingest.numbers import ParsedNumber, classify_column_period, detect_unit, parse_number
from tieout.ingest.pdf_ingest import IngestedDocumentBundle
from tieout.model import (
    AJE,
    AJELine,
    AJEStatus,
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
    TBAccount,
)


def _scan_xlsx_xml(
    xlsx_path: Path,
) -> tuple[dict[tuple[str, str], str], set[tuple[str, str]]]:
    """Single ZipFile pass collecting exact numeric XML values and validating cached formulas."""
    exact: dict[tuple[str, str], str] = {}
    cached_empty_str_cells: set[tuple[str, str]] = set()
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            names = set(zf.namelist())
            if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
                return exact, cached_empty_str_cells
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rel_map: dict[str, str] = {}
            for rel in rels_root:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rel_map[rid] = target.lstrip("/")
            ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            for elem in wb_root.iter():
                if not (elem.tag.endswith("}sheet") or elem.tag == "sheet"):
                    continue
                sname = elem.attrib.get("name", "")
                rid = elem.attrib.get(ns_r, "")
                target = rel_map.get(rid, "")
                if not sname or not target:
                    continue
                member = target if target.startswith("xl/") else f"xl/{target}"
                if member not in names:
                    continue
                ws_root = ET.fromstring(zf.read(member))
                for c_elem in ws_root.iter():
                    if not (c_elem.tag.endswith("}c") or c_elem.tag == "c"):
                        continue
                    ctype = c_elem.attrib.get("t", "n")
                    cref_xml = c_elem.attrib.get("r", "?")
                    has_f = False
                    f_text = ""
                    has_v = False
                    for child in c_elem:
                        if child.tag.endswith("}f") or child.tag == "f":
                            has_f = True
                            f_text = (child.text or "").strip()
                        elif child.tag.endswith("}v") or child.tag == "v":
                            if ctype == "str" or (
                                child.text is not None and child.text.strip() != ""
                            ):
                                has_v = True
                                if ctype == "str" and (
                                    child.text is None or child.text.strip() == ""
                                ):
                                    cached_empty_str_cells.add((sname, cref_xml))
                            if ctype in ("n", "") and child.text:
                                cref = c_elem.attrib.get("r", "")
                                if cref and (sname, cref) not in exact:
                                    exact[(sname, cref)] = child.text.strip()
                    if has_f and not has_v:
                        raise ValueError(
                            f"Uncached Excel formula at {xlsx_path.name}:{sname}!{cref_xml} "
                            f"({f_text!r}). Re-save the workbook so cached values exist."
                        )
    except ValueError:
        raise
    except Exception:
        return {}, set()
    return exact, cached_empty_str_cells


def _load_validated_xlsx(
    xlsx_path: Path,
) -> tuple[openpyxl.Workbook, dict[tuple[str, str], str]]:
    """Validate formulas via one XML scan and return an open data-only workbook."""
    exact_xml_nums, cached_empty_str_cells = _scan_xlsx_xml(xlsx_path)
    wb_val = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        wb_frm = openpyxl.load_workbook(xlsx_path, data_only=False)
        try:
            for sname in wb_val.sheetnames:
                ws_val = wb_val[sname]
                ws_frm = wb_frm[sname]
                for r_i, (row_v, row_f) in enumerate(
                    zip(
                        ws_val.iter_rows(values_only=True),
                        ws_frm.iter_rows(values_only=True),
                        strict=False,
                    ),
                    start=1,
                ):
                    for c_i, (val_cell, frm_cell) in enumerate(
                        zip(row_v, row_f, strict=False), start=1
                    ):
                        is_formula = (
                            isinstance(frm_cell, str) and frm_cell.strip().startswith("=")
                        ) or isinstance(frm_cell, (ArrayFormula, DataTableFormula))
                        ref = f"{get_column_letter(c_i)}{r_i}"
                        if (
                            val_cell is None
                            and is_formula
                            and (sname, ref) not in cached_empty_str_cells
                        ):
                            frm_repr = (
                                getattr(frm_cell, "text", None)
                                if isinstance(frm_cell, (ArrayFormula, DataTableFormula))
                                else frm_cell
                            )
                            raise ValueError(
                                f"Uncached Excel formula at {xlsx_path.name}:{sname}!{ref} "
                                f"({frm_repr!r}). Open and re-save the workbook so cached values "
                                "exist."
                            )
        finally:
            wb_frm.close()
    except Exception:
        wb_val.close()
        raise
    return wb_val, exact_xml_nums


def ingest_xlsx_fs(
    xlsx_path: Path,
    *,
    kind: DocumentKind = DocumentKind.DRAFT_FS,
    doc_id: str | None = None,
    default_unit: PresentationUnit = PresentationUnit.DOLLARS,
    reporting_year: int | None = None,
    py_year: int | None = None,
    rendered_pdf_path: Path | None = None,
) -> tuple[IngestedDocumentBundle, Path | None]:
    """Ingest a multi-sheet XLSX financial statement keeping exact sheet and cell references."""
    prefix = doc_id or ("doc_draft" if kind is DocumentKind.DRAFT_FS else "doc_py")
    doc_hash = sha256_file(xlsx_path)
    wb, exact_xml_nums = _load_validated_xlsx(xlsx_path)

    statements: list[Statement] = []
    notes: list[Note] = []
    tables: list[Table] = []
    figures: list[Figure] = []

    stmt_by_key: dict[str, Statement] = {}
    note_by_num: dict[str, Note] = {}

    detected_doc_unit = default_unit
    fig_counter = 0

    try:
        for sheet_idx, sheet_name in enumerate(wb.sheetnames, start=1):
            ws = wb[sheet_name]
            all_rows: list[tuple[int, list[Any]]] = []
            for r_idx, row_vals in enumerate(ws.iter_rows(values_only=True), start=1):
                if any(v is not None and str(v).strip() != "" for v in row_vals):
                    all_rows.append((r_idx, list(row_vals)))
            if len(all_rows) < 2:
                continue

            # Scan preamble rows (title/unit banner) before the column header row
            banner_texts: list[str] = []
            header_pos = 0
            for idx, (_excel_row, vals) in enumerate(all_rows):
                non_empty = [v for v in vals if v is not None and str(v).strip() != ""]
                if len(non_empty) >= 2:
                    header_pos = idx
                    break
                banner_texts.append(" ".join(str(v).strip() for v in non_empty))

            _hdr_excel_row, hdr_vals = all_rows[header_pos]
            headers = [str(v).strip() if v is not None else "" for v in hdr_vals]
            # Detect the label column dynamically (supports statements shifted to column B, etc.)
            data_rows = all_rows[header_pos + 1 :]
            label_col = _detect_label_col(headers, data_rows)

            banner_and_hdr = " ".join([*banner_texts, *headers])
            sheet_unit = detect_unit(banner_and_hdr, default=detected_doc_unit)
            if sheet_unit is not detected_doc_unit and sheet_idx == 1:
                detected_doc_unit = sheet_unit

            tbl_id = f"{prefix}_tbl_{sheet_idx:03d}"
            sec_kind, stype, note_num, clean_title = classify_title(sheet_name)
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
                        unit=sheet_unit,
                    )
                    stmt_by_key[key] = stmt
                    statements.append(stmt)
                parent_id = stmt_by_key[key].id
                stmt_by_key[key].table_ids.append(tbl_id)

            # Support single-column, shifted col-B, and nested QuickBooks-style multi-column labels
            first_val_col = _detect_first_value_col(headers, data_rows, label_col)
            col_models = [
                Column(
                    id=f"{tbl_id}_col_{c_idx}",
                    index=c_idx,
                    header=hdr,
                    period=classify_column_period(
                        hdr,
                        headers[first_val_col:],
                        reporting_year=reporting_year,
                        py_year=py_year,
                    ),
                    unit=sheet_unit,
                )
                for c_idx, hdr in enumerate(headers)
            ]

            row_models: list[Row] = []
            sheet_figs: list[Figure] = []

            for r_order, (excel_row, vals) in enumerate(data_rows):
                if not vals or label_col >= len(vals):
                    continue
                label = ""
                indent_level = 0
                for lc in range(label_col, min(first_val_col, len(vals))):
                    raw_lbl = vals[lc]
                    if raw_lbl is None or isinstance(
                        raw_lbl, (datetime.date, datetime.datetime, datetime.time)
                    ):
                        continue
                    cand = str(raw_lbl).strip()
                    if cand:
                        label = cand
                        indent_level = lc - label_col
                if not label:
                    continue
                is_tot, is_sub = is_total_label(label)
                row_id = f"{tbl_id}_row_{excel_row}"
                row_fig_ids: list[str] = []

                for c_idx in range(first_val_col, len(vals)):
                    # Never ingest a Note / Note No. / Ref. / Footnote column as money
                    if c_idx < len(headers):
                        norm_hdr = " ".join(
                            re.sub(r"[^a-z0-9]+", " ", headers[c_idx].lower()).split()
                        )
                        if norm_hdr in (
                            "note",
                            "notes",
                            "note s",
                            "note no",
                            "note num",
                            "note number",
                            "note ref",
                            "ref",
                            "reference",
                            "footnote",
                            "footnotes",
                        ):
                            continue
                    cell_val = vals[c_idx]
                    # Never overwrite Excel date/time cells with their raw XML numeric serials
                    if isinstance(cell_val, (datetime.date, datetime.datetime, datetime.time)):
                        continue
                    cell_ref = f"{get_column_letter(c_idx + 1)}{excel_row}"
                    raw_val = exact_xml_nums.get((sheet_name, cell_ref), cell_val)
                    parsed = _parse_excel_value(raw_val)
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
                        section=sheet_name,
                        statement_or_note_id=parent_id,
                        table_id=tbl_id,
                        row_id=row_id,
                        col_id=col_m.id,
                        source_location=SourceLocation(
                            document_id=prefix,
                            file_name=xlsx_path.name,
                            sheet=sheet_name,
                            cell=cell_ref,
                        ),
                        unit=sheet_unit,
                        is_total=is_tot,
                        is_subtotal=is_sub,
                        footnote_refs=parsed.footnote_refs,
                    )
                    sheet_figs.append(fig)
                    row_fig_ids.append(fid)

                row_models.append(
                    Row(
                        id=row_id,
                        index=r_order,
                        label=label,
                        indent_level=indent_level,
                        section=sheet_name,
                        is_total=is_tot,
                        is_subtotal=is_sub,
                        is_header=len(row_fig_ids) == 0,
                        figure_ids=row_fig_ids,
                    )
                )

            if sheet_figs:
                tables.append(
                    Table(
                        id=tbl_id,
                        title=sheet_name,
                        document_id=prefix,
                        statement_or_note_id=parent_id,
                        unit=sheet_unit,
                        columns=col_models,
                        rows=row_models,
                        sheet=sheet_name,
                    )
                )
                figures.extend(sheet_figs)

    finally:
        wb.close()

    final_pdf: Path | None = None
    if rendered_pdf_path is not None:
        final_pdf = convert_to_pdf(xlsx_path, rendered_pdf_path)
        _map_rendered_pdf_coords(figures, final_pdf, default_unit=detected_doc_unit)

    document = Document(
        id=prefix,
        kind=kind,
        file_name=xlsx_path.name,
        file_path=str(xlsx_path),
        file_format=FileFormat.XLSX,
        sha256=doc_hash,
    )
    bundle = IngestedDocumentBundle(
        document=document,
        statements=statements,
        notes=notes,
        tables=tables,
        figures=figures,
        detected_unit=detected_doc_unit,
    )
    return bundle, final_pdf


_TB_EXCLUDED_PERIOD_TOKS = (
    "prior",
    "py",
    "previous",
    "prev",
    "last",
    "beginning",
    "beg",
    "opening",
    "open",
    "start",
    "starting",
    "change",
    "changes",
    "activity",
    "movement",
    "movements",
    "variance",
    "diff",
    "difference",
    "adjustment",
    "adjustments",
    "aje",
    "ajes",
    "reclass",
    "reclassification",
    "budget",
    "budgeted",
    "forecast",
    "plan",
    "planned",
    "projected",
    "tax",
    "eliminations",
    "elimination",
    "elim",
    "intercompany",
    "statutory",
    "proforma",
    "memo",
    "target",
    "mtd",
    "qtd",
    "monthly",
    "quarterly",
)
_TB_PREFERRED_CY_TOKS = (
    "ending",
    "end",
    "closing",
    "close",
    "current",
    "cy",
    "this",
    "ytd",
    "adjusted",
    "final",
)
_DR_TOKS = ("debit", "debits", "dr")
_CR_TOKS = ("credit", "credits", "cr")


def _has_norm_tok(norm_h: str, toks: tuple[str, ...]) -> bool:
    return any(re.search(rf"(?:^|\s){re.escape(t)}(?:\s|$)", norm_h) for t in toks)


def is_bal_adj_col(raw_h: str, norm_h: str) -> bool:
    """Return True only for suffix adjustment columns like 'Balance Adj' / 'Bal. Adj.'.

    Never matches 'Balance (Adj)' (parenthesized = Adjusted Balance), 'Adj Trial Balance',
    'Adj Ending Balance', 'Adj 2025 Balance', 'Adj. TB Balance', or 'Adj Bal'.
    """
    return bool(re.search(r"\b(?:balance|bal)\.?\s+adj\.?\b", raw_h.lower()))


def _has_preferred_cy_tok(norm_h: str, *, is_bal_adj: bool = False) -> bool:
    """Return True for ending/cumulative CY prefixes (excluding plain 'current period')."""
    if _has_norm_tok(norm_h, ("current period",)) and not _has_norm_tok(
        norm_h, ("end", "ending", "closing", "close", "ytd", "adjusted", "final", "adj")
    ):
        return False
    if not is_bal_adj and _has_norm_tok(norm_h, ("adj",)):
        return True
    return _has_norm_tok(norm_h, _TB_PREFERRED_CY_TOKS)


def _resolve_explicit_tb_col(spec: str, raw_hdr_cells: list[Any], role: str) -> int:
    """Resolve an explicit user-specified TB column override to a 0-based column index."""
    target = spec.strip()
    if not target:
        raise ValueError(f"Specified TB {role} column must be non-empty.")

    # 1. Exact case-insensitive header match.
    exact_matches = [
        i
        for i, h in enumerate(raw_hdr_cells)
        if h is not None and str(h).strip().lower() == target.lower()
    ]
    if len(exact_matches) == 1:
        return exact_matches[0]
    if len(exact_matches) > 1:
        raise ValueError(
            f"Multiple TB columns match {spec!r}; specify by Excel column letter (e.g. 'col:G')."
        )

    # 2. Normalized header match.
    norm_target = _normalize_header(target)
    if norm_target:
        norm_matches = [
            i
            for i, h in enumerate(raw_hdr_cells)
            if h is not None and _normalize_header(str(h)) == norm_target
        ]
        if len(norm_matches) == 1:
            return norm_matches[0]
        if len(norm_matches) > 1:
            raise ValueError(
                f"Multiple TB columns match {spec!r}; specify by Excel column letter "
                "(e.g. 'col:G')."
            )

    # 3. Excel column letter: 'col:G', 'column:G', or bare 1-2 ASCII letters.
    col_idx: int | None = None
    m = re.fullmatch(r"(?:col|column):\s*([A-Za-z]{1,2})", target, re.I)
    if m and m.group(1):
        col_idx = column_index_from_string(m.group(1).upper()) - 1
    elif re.fullmatch(r"[A-Za-z]{1,2}", target):
        col_idx = column_index_from_string(target.upper()) - 1
    if col_idx is not None:
        if 0 <= col_idx < len(raw_hdr_cells):
            return col_idx
        raise ValueError(
            f"Specified TB {role} column {spec!r} not found. "
            f"Available headers: {_format_available_tb_headers(raw_hdr_cells)}"
        )

    raise ValueError(
        f"Specified TB {role} column {spec!r} not found. "
        f"Available headers: {_format_available_tb_headers(raw_hdr_cells)}"
    )


def _format_available_tb_headers(raw_hdr_cells: list[Any]) -> str:
    parts: list[str] = []
    for i, h in enumerate(raw_hdr_cells):
        text = str(h).strip() if h is not None else ""
        parts.append(f"{get_column_letter(i + 1)}={text!r}")
    return ", ".join(parts)


def _is_signed_drcr_header(norm_h: str) -> bool:
    return _has_norm_tok(norm_h, _DR_TOKS) and _has_norm_tok(norm_h, _CR_TOKS)


_MONTH_TO_NUM = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}
_MON_PAT = "|".join(sorted(_MONTH_TO_NUM, key=len, reverse=True))


def _expand_year(raw_y: str) -> int:
    y = int(raw_y)
    if len(raw_y) == 2:
        return 1900 + y if y >= 70 else 2000 + y
    return y


_MONTH_END_DAYS = frozenset(
    {
        (1, 31),
        (2, 28),
        (2, 29),
        (3, 31),
        (4, 30),
        (5, 31),
        (6, 30),
        (7, 31),
        (8, 31),
        (9, 30),
        (10, 31),
        (11, 30),
        (12, 31),
    }
)


def _header_date_key(raw_h: str) -> tuple[int, int, int] | None:
    """Extract a comparable (year, month, day) date key from a TB column header.

    Handles full dates ('1/1/2025', '12/31/2025', '12.31.24', '2025-12-31', '31-Dec-24',
    'December 31, 2025'), combined year + MM/DD ('2025 Balance (12/31)', 'FY25 Balance 12/31',
    'Balance 12/31 2025'), month-year ('Dec-24', 'Dec25', '12/2025', '12/25'), fiscal/year tags
    ('FY24', 'FYE25', 'YE25', '2025', "'25"), and yearless month/day ('8/31', '9/30', '6/30').
    """
    candidates: list[tuple[int, int, int]] = []
    # 1. ISO YYYY[-/.]MM[-/.]DD
    for m in re.finditer(r"(?<!\d)((?:19|20)\d{2})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)", raw_h):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            candidates.append((y, mo, d))
    # 2. Numeric MM[-/.]DD[-/.](YYYY|YY) or DD[-/.]MM[-/.](YYYY|YY)
    for m in re.finditer(r"(?<!\d)(\d{1,2})[-/.](\d{1,2})[-/.]((?:19|20)\d{2}|\d{2})(?!\d)", raw_h):
        a, b, y = int(m.group(1)), int(m.group(2)), _expand_year(m.group(3))
        if 1 <= a <= 12 and 1 <= b <= 31:
            candidates.append((y, a, b))
        elif 1 <= b <= 12 and 1 <= a <= 31:
            candidates.append((y, b, a))
    # 3. DD[-/.\s]+Mon[-/.\s]+(YYYY|YY) (e.g. '31-Dec-24', '31 Dec 2025')
    for m in re.finditer(
        rf"(?<!\d)(\d{{1,2}})[-/\s.,]+({_MON_PAT})\.?[-/\s.,']*(((?:19|20)\d{{2}})|\d{{2}})(?!\d)",
        raw_h,
        re.I,
    ):
        d, mo, y = int(m.group(1)), _MONTH_TO_NUM[m.group(2).lower()], _expand_year(m.group(3))
        if 1 <= d <= 31:
            candidates.append((y, mo, d))
    # 4. Mon\.?[\s-]+DD,?\s+(YYYY|YY) (e.g. 'December 31, 2025', "Dec 31, '25")
    for m in re.finditer(
        rf"\b({_MON_PAT})\.?[\s-]+(\d{{1,2}}),?[\s'\u2019-]+(((?:19|20)\d{{2}})|\d{{2}})(?!\d)",
        raw_h,
        re.I,
    ):
        mo, d, y = _MONTH_TO_NUM[m.group(1).lower()], int(m.group(2)), _expand_year(m.group(3))
        if 1 <= d <= 31:
            candidates.append((y, mo, d))
    # 5. Mon[-/\s']*(YYYY|YY) (e.g. 'Dec-24', 'Dec-25', 'Dec25', 'Dec 2025')
    if not candidates:
        for m in re.finditer(
            rf"\b({_MON_PAT})\.?[-/\s'\u2019]*(((?:19|20)\d{{2}})|\d{{2}})(?!\d)",
            raw_h,
            re.I,
        ):
            mo, y = _MONTH_TO_NUM[m.group(1).lower()], _expand_year(m.group(2))
            candidates.append((y, mo, 31))
    # 6. Numeric MM[-/.]YYYY with explicit 4-digit year (e.g. '12/2025', '01/2025')
    if not candidates:
        for m in re.finditer(r"(?<![\d/-])(\d{1,2})[-/.]((?:19|20)\d{2})(?![\d/-])", raw_h):
            mo, y = int(m.group(1)), int(m.group(2))
            if 1 <= mo <= 12:
                candidates.append((y, mo, 31))
    # 7. Explicit year (FY/FYE/YE/CY/PY, standalone 4-digit year, or 'YY) — checked BEFORE
    #    ambiguous 2-part MM/YY so '2025 Balance (12/31)' and 'FY25 Balance 12/31' NEVER treat
    #    '12/31' as year 2031! Also combines with any MM/DD in the same header.
    if not candidates:
        explicit_years: list[int] = []
        for m in re.finditer(
            r"\b(?:fye|fy|cy|py|ye|y/e)[\s'/\u2019-]*((?:19|20)\d{2}|\d{2})(?!\d)",
            raw_h,
            re.I,
        ):
            explicit_years.append(_expand_year(m.group(1)))
        for y_str in re.findall(r"(?<!\d)((?:19|20)\d{2})(?!\d)", raw_h):
            explicit_years.append(int(y_str))
        if not explicit_years:
            for m in re.finditer(r"['\u2019](\d{2})(?!\d)", raw_h):
                explicit_years.append(_expand_year(m.group(1)))
        if explicit_years:
            yr = max(explicit_years)
            md_match = re.search(r"(?<![\d/-])(\d{1,2})[-/.](\d{1,2})(?![\d/-])", raw_h)
            if md_match:
                mo, d = int(md_match.group(1)), int(md_match.group(2))
                if 1 <= mo <= 12 and 1 <= d <= 31:
                    candidates.append((yr, mo, d))
            if not candidates:
                # Year-only tag ('2025', 'FY25', 'FYE25'): month=0, day=0 so a year-only activity
                # header NEVER falsely beats a non-December year-end date like '9/30/2025'!
                candidates.append((yr, 0, 0))
    # 8. Two-part numeric a/b WITHOUT any explicit year in header:
    #    distinguish month/day ('8/31', '9/30', '6/30', '12/31') from MM/YY ('12/25', '12/24').
    if not candidates:
        for m in re.finditer(r"(?<![\d/-])(\d{1,2})[-/.](\d{2})(?![\d/-])", raw_h):
            a, b = int(m.group(1)), int(m.group(2))
            if 1 <= a <= 12:
                if (a, b) in _MONTH_END_DAYS or b > 29:
                    candidates.append((0, a, b))
                else:
                    candidates.append((_expand_year(m.group(2)), a, 31))
    return max(candidates) if candidates else None


def _date_is_strictly_newer(a: tuple[int, int, int], b: tuple[int, int, int]) -> bool:
    """Return True iff date key `a` is strictly later than `b`, comparing years only when
    either side is a year-only tag (month == 0).
    """
    if a[0] != b[0]:
        return a[0] > b[0]
    if a[1] == 0 or b[1] == 0:
        return False
    return (a[1], a[2]) > (b[1], b[2])


def _pick_best_cy_col(
    candidates: list[int],
    raw_headers: list[str],
    norm_headers: list[str],
    *,
    role_label: str = "balance",
    reporting_year: int | None = None,
    py_year: int | None = None,
) -> int | None:
    """Pick the best current-year column among candidates, comparing dates BEFORE keywords.

    - When `reporting_year` is provided, columns explicitly tagged with an older year (or
      `py_year`) are dropped immediately.
    - When all candidates are dated, the latest date ALWAYS wins (a 2025 column always beats a
      2024 column regardless of 'Final'/'Adjusted'/'Closing' keywords).
    - When yearless month/day columns wrap across year-end in chronological column order
      (e.g. '9/30, 12/31, 3/31, 6/30'), fiscal-year ordering selects the final period ('6/30').
    - Never silently picks a dated column over an undated column (e.g. 'Balance, 2024 Balance')
      when `reporting_year` is unknown — raises ValueError on genuine ambiguity.
    """
    if not candidates:
        return None
    dates: dict[int, tuple[int, int, int] | None] = {
        c: _header_date_key(raw_headers[c]) for c in candidates
    }

    # Drop columns explicitly belonging to a DIFFERENT year when reporting_year/py_year is known.
    # Never keep a prior-year or future-year column just because no other balance column matched!
    if reporting_year is not None or py_year is not None:
        filtered = []
        for c in candidates:
            d = dates[c]
            if d is not None and d[0] > 0:
                if reporting_year is not None and d[0] != reporting_year:
                    continue
                if py_year is not None and d[0] == py_year and d[0] != reporting_year:
                    continue
            filtered.append(c)
        candidates = filtered
        if not candidates:
            return None

    # Handle yearless month/day sequences (e.g. '8/31, 9/30' or fiscal '9/30, 12/31, 3/31, 6/30')
    yearless_dates: dict[int, tuple[int, int, int]] = {
        c: d for c in candidates if (d := dates[c]) is not None and d[0] == 0
    }
    if candidates and len(yearless_dates) == len(candidates):
        ordered = sorted(candidates)
        wrap_y = 0
        prev_mo: int | None = None
        adjusted_dates: dict[int, tuple[int, int, int]] = {}
        for c in ordered:
            _y, mo, day = yearless_dates[c]
            if prev_mo is not None and mo < prev_mo and (mo + 12 - prev_mo) <= 6:
                wrap_y += 1
            adjusted_dates[c] = (wrap_y, mo, day)
            prev_mo = mo
        max_adj = max(adjusted_dates.values())
        candidates = [c for c in ordered if adjusted_dates[c] == max_adj]
    else:
        dated_map: dict[int, tuple[int, int, int]] = {
            c: d for c in candidates if (d := dates[c]) is not None and d[0] > 0
        }
        dated = list(dated_map.keys())
        undated = [c for c in candidates if c not in dated_map]
        if dated and undated:
            # If reporting_year matches a dated column, prefer that column;
            # otherwise raise on an ambiguous dated+undated mix ('Balance, 2024 Balance').
            rep_matches = (
                [c for c, d in dated_map.items() if d[0] == reporting_year]
                if reporting_year is not None
                else []
            )
            _ending_toks = ("ending", "end", "closing", "close", "adjusted", "final")
            if rep_matches:
                jan1_openers = [
                    c
                    for c in rep_matches
                    if (d := dates[c]) is not None
                    and d[1] == 1
                    and d[2] == 1
                    and not _has_norm_tok(norm_headers[c], _ending_toks)
                ]
                explicit_end_undated = [
                    c for c in undated if _has_norm_tok(norm_headers[c], _ending_toks)
                ]
                right_undated = (
                    [c for c in undated if c > max(jan1_openers)] if jan1_openers else []
                )
                if jan1_openers and len(jan1_openers) == len(rep_matches):
                    if explicit_end_undated:
                        candidates = explicit_end_undated
                    elif right_undated:
                        candidates = right_undated
                    else:
                        candidates = rep_matches
                else:
                    candidates = rep_matches
            elif reporting_year is None:
                # Without a reporting year, Jan-1 openers covering ALL dated candidates
                # can still pair with right-hand yearless-dated columns (e.g. 'Balance 12/31').
                jan1_openers = [
                    c
                    for c in dated
                    if (d := dates[c]) is not None
                    and d[1] == 1
                    and d[2] == 1
                    and not _has_norm_tok(norm_headers[c], _ending_toks)
                ]
                right_yearless = (
                    [
                        c
                        for c in undated
                        if c > max(jan1_openers) and (d := dates[c]) is not None and d[0] == 0
                    ]
                    if jan1_openers
                    else []
                )
                if jan1_openers and len(jan1_openers) == len(dated) and right_yearless:
                    candidates = right_yearless
                else:
                    names = ", ".join(repr(raw_headers[c]) for c in candidates)
                    raise ValueError(
                        f"Ambiguous current-year trial balance {role_label} columns ({names}); "
                        "pass --reporting-date or label the current-year column clearly, or "
                        f"specify --tb-{role_label}-col (use --tb-balance-col, "
                        "--tb-debit-col, or --tb-credit-col)."
                    )
            else:
                names = ", ".join(repr(raw_headers[c]) for c in candidates)
                raise ValueError(
                    f"Ambiguous current-year trial balance {role_label} columns ({names}); "
                    "pass --reporting-date or label the current-year column clearly, or "
                    f"specify --tb-{role_label}-col (use --tb-balance-col, "
                    "--tb-debit-col, or --tb-credit-col)."
                )
        elif dated:
            max_y = max(d[0] for d in dated_map.values())
            same_y = {c: d for c, d in dated_map.items() if d[0] == max_y}
            if all(d[1] > 0 for d in same_y.values()):
                max_md = max((d[1], d[2]) for d in same_y.values())
                candidates = [c for c, d in same_y.items() if (d[1], d[2]) == max_md]
            else:
                candidates = list(same_y.keys())

    # Among candidates tied on the latest date (or all undated), prefer explicit ending/YTD keywords
    def _pref_score(c: int) -> int:
        return (
            1
            if _has_preferred_cy_tok(
                norm_headers[c],
                is_bal_adj=is_bal_adj_col(raw_headers[c], norm_headers[c]),
            )
            else 0
        )

    best_pref = max(_pref_score(c) for c in candidates)
    top = [c for c in candidates if _pref_score(c) == best_pref]
    if len(top) > 1:
        names = ", ".join(repr(raw_headers[c]) for c in top)
        raise ValueError(
            f"Ambiguous current-year trial balance {role_label} columns ({names}); "
            "label the current-year column clearly (e.g. 'Ending Balance' or '2025 Balance'), "
            f"or specify --tb-{role_label}-col (use --tb-balance-col, "
            "--tb-debit-col, or --tb-credit-col)."
        )
    return top[0]


def _column_numeric_profile(
    col_idx: int,
    data_rows: list[tuple[int, list[Any]]],
) -> tuple[int, int, int, int]:
    """Inspect a candidate TB column's data cells without mutating or raising.

    Returns (non_empty_count, numeric_count, nonzero_count, negative_count).
    """
    non_empty = 0
    numeric = 0
    nonzero = 0
    negative = 0
    for _r_idx, row in data_rows:
        if col_idx >= len(row):
            continue
        raw = row[col_idx]
        if raw is None or (isinstance(raw, str) and not raw.strip()):
            continue
        non_empty += 1
        try:
            val = _cell_to_decimal(raw, field_label="probe")
        except ValueError:
            continue
        numeric += 1
        if val != Decimal("0"):
            nonzero += 1
        if val < Decimal("0"):
            negative += 1
    return non_empty, numeric, nonzero, negative


def _is_non_numeric_text_col(
    col_idx: int,
    data_rows: list[tuple[int, list[Any]]],
) -> bool:
    """Return True if a column holds Dr/Cr text labels (e.g. Normal Balance = 'Debit'/'Credit').

    Does NOT swallow malformed monetary text like 'NOT_A_NUMBER' in the sole Balance column.
    """
    side_labels = frozenset({"debit", "credit", "dr", "cr", "d", "c"})
    vals: list[str] = []
    for _r_idx, row in data_rows:
        if col_idx >= len(row):
            continue
        raw = row[col_idx]
        if raw is None or (isinstance(raw, str) and not raw.strip()):
            continue
        vals.append(str(raw).strip().lower())
    return bool(vals) and all(v in side_labels for v in vals)


def ingest_trial_balance(
    tb_path: Path,
    *,
    doc_id: str = "doc_tb",
    reporting_year: int | None = None,
    py_year: int | None = None,
    balance_col: str | None = None,
    debit_col: str | None = None,
    credit_col: str | None = None,
) -> tuple[Document, list[TBAccount]]:
    """Ingest a Trial Balance from XLSX or CSV into canonical TBAccount models."""
    explicit_bal_spec = balance_col.strip() if balance_col and balance_col.strip() else None
    explicit_dr_spec = debit_col.strip() if debit_col and debit_col.strip() else None
    explicit_cr_spec = credit_col.strip() if credit_col and credit_col.strip() else None
    if explicit_bal_spec and (explicit_dr_spec or explicit_cr_spec):
        raise ValueError("Specify either balance_col OR debit_col + credit_col, not both.")
    if bool(explicit_dr_spec) != bool(explicit_cr_spec):
        raise ValueError("Both debit_col and credit_col must be provided together.")

    fmt = detect_file_format(tb_path)
    sheet_name, numbered_rows = _read_tabular_file(tb_path, fmt)
    if not numbered_rows:
        raise ValueError(f"Trial balance file is empty: {tb_path.name}")

    _hdr_row_num, hdr_cells = numbered_rows[0]
    headers = [str(c).strip().lower() if c is not None else "" for c in hdr_cells]
    col_acct = _find_col(
        headers, ("account", "acct", "account number", "acct no", "account no", "number")
    )
    col_name = _find_col(headers, ("name", "account name", "description", "title"))
    col_ls = _find_col(
        headers, ("lead sheet", "leadsheet", "lead_sheet", "group", "grouping", "ref")
    )
    norm_tb_headers = [_normalize_header(h) for h in headers]
    tb_data_rows = numbered_rows[1:]

    # 1. Unified pool of ALL valid signed-balance candidates (comparing dates FIRST across all
    #    balance columns so a 2025 unadjusted/plain balance ALWAYS beats a 2024 adjusted/final/
    #    ending balance before keyword preferences are applied!).
    col_bal: int | None = None
    col_end_bal: int | None = None
    col_dr: int | None = None
    col_cr: int | None = None

    if explicit_bal_spec is not None:
        # Explicit user override: bypass ALL auto-detection heuristics.
        col_bal = _resolve_explicit_tb_col(explicit_bal_spec, hdr_cells, "balance")
        col_end_bal = col_bal
    elif explicit_dr_spec is not None and explicit_cr_spec is not None:
        # Explicit user override: bypass ALL auto-detection heuristics.
        col_dr = _resolve_explicit_tb_col(explicit_dr_spec, hdr_cells, "debit")
        col_cr = _resolve_explicit_tb_col(explicit_cr_spec, hdr_cells, "credit")
        if col_dr == col_cr:
            raise ValueError(
                f"Trial balance debit and credit resolved to the same column: {hdr_cells[col_dr]!r}"
            )
    else:
        for alias_group in (("balance", "bal"), ("amount",), ("net",)):
            bal_cands = [
                c_idx
                for c_idx, nh in enumerate(norm_tb_headers)
                if nh
                and not _has_norm_tok(nh, _TB_EXCLUDED_PERIOD_TOKS)
                and not _has_norm_tok(nh, ("normal",))
                and not is_bal_adj_col(headers[c_idx], nh)
                and not (_has_norm_tok(nh, _DR_TOKS) ^ _has_norm_tok(nh, _CR_TOKS))
                and _has_norm_tok(nh, alias_group)
                and not _is_non_numeric_text_col(c_idx, tb_data_rows)
            ]
            if bal_cands:
                col_bal = _pick_best_cy_col(
                    bal_cands,
                    headers,
                    norm_tb_headers,
                    role_label="balance",
                    reporting_year=reporting_year,
                    py_year=py_year,
                )
                break

        if col_bal is not None and (
            _has_norm_tok(
                norm_tb_headers[col_bal],
                (
                    "ending balance",
                    "end balance",
                    "ending bal",
                    "end bal",
                    "period end balance",
                    "period ending balance",
                    "period end bal",
                    "end of period balance",
                    "balance end of period",
                    "ytd balance",
                    "ytd bal",
                    "closing ytd balance",
                    "closing balance",
                    "closing bal",
                    "close balance",
                    "close bal",
                    "current year balance",
                    "current balance",
                    "cy balance",
                    "this year balance",
                    "adjusted balance",
                    "adjusted bal",
                    "adj balance",
                    "adj bal",
                    "final balance",
                    "final bal",
                    "post aje balance",
                ),
            )
            or (
                _has_norm_tok(norm_tb_headers[col_bal], ("adj",))
                and not is_bal_adj_col(headers[col_bal], norm_tb_headers[col_bal])
            )
        ):
            col_end_bal = col_bal

        # 2. Current-year Debit & Credit columns: exclude prior/opening/beginning/change/MTD/YTD
        #    columns AND combined signed "Dr/(Cr)" columns. If an unambiguous populated ending
        #    balance column already exists, do not crash on ambiguous unused activity Dr/Cr columns.
        dr_cands = [
            c_idx
            for c_idx, nh in enumerate(norm_tb_headers)
            if nh
            and not _has_norm_tok(nh, _TB_EXCLUDED_PERIOD_TOKS)
            and not _has_norm_tok(nh, ("adj",))
            and not _is_signed_drcr_header(nh)
            and _has_norm_tok(nh, _DR_TOKS)
            and not _is_non_numeric_text_col(c_idx, tb_data_rows)
        ]
        cr_cands = [
            c_idx
            for c_idx, nh in enumerate(norm_tb_headers)
            if nh
            and not _has_norm_tok(nh, _TB_EXCLUDED_PERIOD_TOKS)
            and not _has_norm_tok(nh, ("adj",))
            and not _is_signed_drcr_header(nh)
            and _has_norm_tok(nh, _CR_TOKS)
            and not _is_non_numeric_text_col(c_idx, tb_data_rows)
        ]
        try:
            col_dr = _pick_best_cy_col(
                dr_cands,
                headers,
                norm_tb_headers,
                role_label="debit",
                reporting_year=reporting_year,
                py_year=py_year,
            )
            col_cr = _pick_best_cy_col(
                cr_cands,
                headers,
                norm_tb_headers,
                role_label="credit",
                reporting_year=reporting_year,
                py_year=py_year,
            )
        except ValueError:
            if col_end_bal is None:
                raise
            col_dr = None
            col_cr = None
        if col_dr is not None and col_dr == col_cr:
            raise ValueError(
                f"Trial balance debit and credit resolved to the same column: {hdr_cells[col_dr]!r}"
            )

    if col_acct is None:
        raise ValueError(f"Trial balance missing Account column: headers={hdr_cells!r}")
    if col_dr is None and col_cr is None and col_bal is None:
        raise ValueError(
            f"Trial balance missing recognized Debit/Credit/Balance column: headers={hdr_cells!r}"
        )

    # Decide whether to use the signed Balance column or the Debit/Credit pair using both
    # header semantics AND actual column contents/order:
    # - Never choose a blank Balance column when Debit/Credit are populated.
    # - Never choose an unsigned display Balance (all >= 0 while Credit > 0) over Debit/Credit
    #   when Debit/Credit mirror abs(Balance) across non-total account rows (within $1 rounding).
    # - A plain/dated Balance to the LEFT of Debit/Credit (e.g. 'Balance 12/31/2024 | Dr | Cr')
    #   is comparative/opening unless it carries an explicit ending/adjusted keyword.
    use_signed_bal = False
    bal_col_cand = col_end_bal if col_end_bal is not None else col_bal
    if explicit_bal_spec is not None:
        use_signed_bal = True
    elif explicit_dr_spec is not None and explicit_cr_spec is not None:
        use_signed_bal = False
    elif bal_col_cand is not None and col_dr is None and col_cr is None:
        use_signed_bal = True
    elif bal_col_cand is not None:
        _b_ne, _b_num, b_nz, b_neg = _column_numeric_profile(bal_col_cand, tb_data_rows)
        dr_nz = _column_numeric_profile(col_dr, tb_data_rows)[2] if col_dr is not None else 0
        cr_nz = _column_numeric_profile(col_cr, tb_data_rows)[2] if col_cr is not None else 0
        drcr_populated = (dr_nz + cr_nz) > 0
        bal_is_blank = b_nz == 0 and drcr_populated
        bal_is_unsigned_display = False
        if b_nz > 0 and b_neg == 0 and cr_nz > 0:
            compared = 0
            matched = 0
            for _ri, row in tb_data_rows:
                if not row:
                    continue
                acct_s = _clean_acct_str(row[col_acct] if col_acct < len(row) else None)
                name_s = (
                    str(row[col_name]).strip().lower()
                    if col_name is not None and col_name < len(row) and row[col_name] is not None
                    else ""
                )
                if acct_s.lower() in ("total", "totals") or (
                    not acct_s
                    and (
                        name_s.startswith("total")
                        or any(
                            isinstance(c, str) and c.strip().lower() in ("total", "totals")
                            for c in row
                        )
                    )
                ):
                    continue
                b_raw = row[bal_col_cand] if bal_col_cand < len(row) else None
                dr_raw = row[col_dr] if col_dr is not None and col_dr < len(row) else None
                cr_raw = row[col_cr] if col_cr is not None and col_cr < len(row) else None
                try:
                    b_v = _cell_to_decimal(b_raw, field_label="probe")
                    dr_v = _cell_to_decimal(dr_raw, field_label="probe")
                    cr_v = _cell_to_decimal(cr_raw, field_label="probe")
                except ValueError:
                    continue
                if b_v != Decimal("0") or dr_v != Decimal("0") or cr_v != Decimal("0"):
                    compared += 1
                    if abs(abs(dr_v - cr_v) - abs(b_v)) <= Decimal("1"):
                        matched += 1
            bal_is_unsigned_display = compared > 0 and matched == compared
        if not bal_is_blank and not bal_is_unsigned_display:
            bal_dt = _header_date_key(headers[bal_col_cand]) or (0, 0, 0)
            drcr_cols = [c for c in (col_dr, col_cr) if c is not None]
            drcr_dt = max(
                (_header_date_key(headers[c]) or (0, 0, 0) for c in drcr_cols),
                default=(0, 0, 0),
            )
            # Date-first rule applies BETWEEN the Balance column and the Dr/Cr pair too:
            # a 2025 Debit/Credit pair beats a 2024 Ending/Adjusted Balance, while a year-only
            # '2025 Debit' (2025, 0, 0) NEVER falsely beats 'Ending Balance 9/30/2025'!
            drcr_is_newer = (
                drcr_dt[0] > 0 and bal_dt[0] > 0 and _date_is_strictly_newer(drcr_dt, bal_dt)
            )
            if not drcr_is_newer:
                if col_end_bal is not None:
                    use_signed_bal = True
                else:
                    bal_is_balance = _has_norm_tok(
                        norm_tb_headers[bal_col_cand], ("balance", "bal")
                    )
                    bal_has_pref = _has_preferred_cy_tok(
                        norm_tb_headers[bal_col_cand],
                        is_bal_adj=is_bal_adj_col(
                            headers[bal_col_cand], norm_tb_headers[bal_col_cand]
                        ),
                    )
                    # When a Beginning/Opening column exists, YTD/Current/Current Year Dr/Cr
                    # alongside a right-hand Balance column are period activity and MUST NOT
                    # override the ending Balance. Without an opening column, explicit CY/YTD/
                    # Adjusted/Ending Dr/Cr beat an unpreferred (or prior-dated) Balance!
                    has_opening_col = any(
                        _has_norm_tok(
                            nh,
                            (
                                "beginning",
                                "beg",
                                "opening",
                                "open",
                                "start",
                                "starting",
                                "prior",
                                "previous",
                                "prev",
                                "last",
                                "py",
                                "forward",
                                "fwd",
                                "b f",
                                "brought forward",
                            ),
                        )
                        for nh in norm_tb_headers
                    )
                    if not has_opening_col and drcr_cols:
                        min_drcr = min(drcr_cols)
                        for c_idx, _nh in enumerate(norm_tb_headers):
                            if (
                                c_idx == bal_col_cand
                                or c_idx in drcr_cols
                                or c_idx >= min_drcr
                                or c_idx in (col_acct, col_name, col_ls)
                            ):
                                continue
                            other_dt = _header_date_key(headers[c_idx])
                            if other_dt is None:
                                continue
                            if bal_dt[0] > 0 or bal_dt[1] > 0:
                                is_older = _date_is_strictly_newer(bal_dt, other_dt)
                                # Jan-1 opener vs later-month balance (e.g. 'Balance 1/1/2025'
                                # against 'Balance 12/31' / 'Dec 31' ending balance).
                                if other_dt[1] == 1 and other_dt[2] == 1 and bal_dt[1] > 1:
                                    is_older = True
                            elif reporting_year is not None:
                                is_older = (
                                    other_dt[0] > 0 and other_dt[0] < reporting_year
                                ) or other_dt == (reporting_year, 1, 1)
                            else:
                                # Yearless/undated balance with a dated column to its left
                                # (e.g. '12/31/2024, CY Dr, CY Cr, Balance') is an opening col.
                                is_older = other_dt[0] > 0
                            if is_older:
                                has_opening_col = True
                                break
                    drcr_has_pref = any(
                        _has_preferred_cy_tok(norm_tb_headers[c]) for c in drcr_cols
                    )
                    is_left_of_drcr = bal_col_cand < min(drcr_cols)
                    if (
                        bal_is_balance
                        and not is_left_of_drcr
                        and not (drcr_has_pref and not bal_has_pref and not has_opening_col)
                    ):
                        use_signed_bal = True

    acct_col_letter = get_column_letter(col_acct + 1)
    by_acct_no: dict[str, TBAccount] = {}
    for r_idx, row in numbered_rows[1:]:
        if not row:
            continue
        name = (
            str(row[col_name]).strip()
            if col_name is not None and col_name < len(row) and row[col_name] is not None
            else ""
        )
        raw_acct = row[col_acct] if col_acct < len(row) else None
        acct_no = _clean_acct_str(raw_acct)
        if acct_no.lower() in ("total", "totals"):
            continue
        if not acct_no:
            # Skip explicit total rows (e.g. blank account col with "Total" in description),
            # but NEVER silently drop a data row carrying a non-zero monetary amount.
            is_total_row = name.lower().startswith("total") or any(
                isinstance(c, str) and c.strip().lower() in ("total", "totals") for c in row
            )
            if is_total_row:
                continue
            has_nonzero = False
            for amt_col in (col_dr, col_cr, col_bal):
                if amt_col is not None and amt_col < len(row) and row[amt_col] is not None:
                    val = _cell_to_decimal(row[amt_col], field_label=f"TB row {r_idx}")
                    if val != Decimal("0"):
                        has_nonzero = True
                        break
            if has_nonzero:
                raise ValueError(
                    f"Trial balance row {r_idx} has a monetary balance "
                    "but is missing an account number."
                )
            continue
        ls_raw = row[col_ls] if col_ls is not None and col_ls < len(row) else None
        ls_ref = str(ls_raw).strip() if ls_raw is not None and str(ls_raw).strip() else None

        if use_signed_bal:
            bal_col_idx = col_end_bal if col_end_bal is not None else col_bal
            assert bal_col_idx is not None
            balance = _cell_to_decimal(
                row[bal_col_idx] if bal_col_idx < len(row) else None,
                field_label=f"TB row {r_idx} Balance",
            )
            debit = balance if balance > 0 else Decimal("0")
            credit = -balance if balance < 0 else Decimal("0")
        else:
            debit = _cell_to_decimal(
                row[col_dr] if col_dr is not None and col_dr < len(row) else None,
                field_label=f"TB row {r_idx} Debit",
            )
            credit = _cell_to_decimal(
                row[col_cr] if col_cr is not None and col_cr < len(row) else None,
                field_label=f"TB row {r_idx} Credit",
            )
            balance = debit - credit

        loc = SourceLocation(
            document_id=doc_id,
            file_name=tb_path.name,
            sheet=sheet_name,
            cell=f"{acct_col_letter}{r_idx}" if fmt is FileFormat.XLSX else f"row:{r_idx}",
        )
        if acct_no in by_acct_no:
            existing = by_acct_no[acct_no]
            existing.balance = existing.balance + balance
            existing.debit = existing.debit + debit
            existing.credit = existing.credit + credit
            if not existing.lead_sheet_ref and ls_ref:
                existing.lead_sheet_ref = ls_ref
        else:
            by_acct_no[acct_no] = TBAccount(
                id=f"tb_{acct_no}",
                number=acct_no,
                name=name,
                balance=balance,
                debit=debit,
                credit=credit,
                lead_sheet_ref=ls_ref,
                source_location=loc,
            )

    accounts = list(by_acct_no.values())

    doc = Document(
        id=doc_id,
        kind=DocumentKind.TRIAL_BALANCE,
        file_name=tb_path.name,
        file_path=str(tb_path),
        file_format=fmt,
        sha256=sha256_file(tb_path),
    )
    return doc, accounts


_POSTED_STATUS_VALUES = frozenset(
    {"posted", "post", "yes", "y", "true", "final", "approved", "booked", "recorded", "applied"}
)
_PROPOSED_STATUS_VALUES = frozenset(
    {
        "proposed",
        "unposted",
        "not posted",
        "not booked",
        "unbooked",
        "not recorded",
        "not applied",
        "draft",
        "pending",
        "passed",
        "waived",
        "rejected",
        "declined",
        "unapproved",
        "open",
        "no",
        "n",
        "false",
    }
)
_STRONG_STATUS_VALUES = frozenset(
    {
        "posted",
        "post",
        "booked",
        "recorded",
        "applied",
        "proposed",
        "unposted",
        "not posted",
        "not booked",
        "unbooked",
        "draft",
        "pending",
        "passed",
        "waived",
        "rejected",
        "declined",
        "unapproved",
    }
)
_NON_STATUS_FLAG_HEADERS = frozenset(
    {"reversing", "auto reversing", "recurring", "accrual", "tax", "reclass", "material", "flagged"}
)


_NEGATION_OR_FUTURE_RE = re.compile(
    r"\b(?:not|un|non|never|to\s+be|yet|awaiting|needs|need|required|require|"
    r"pending|draft|proposed|waived|passed|rejected|declined|void|"
    r"unposted|unbooked|unrecorded|unapproved)\b",
    re.I,
)
_POSTING_STEM_RE = re.compile(
    r"\b(?:post(?:ed|ing)?|book(?:ed|ing)?|record(?:ed|ing)?|approv(?:al|ed|ing)?|"
    r"appl(?:y|ied)|status|state|disposition|outcome|decision|"
    r"proposed|unposted|unbooked|unrecorded|unapproved|"
    r"pending|draft|waived|passed|rejected|declined|void)\b",
    re.I,
)
_STATUS_META_EXCLUDE_RE = re.compile(r"\b(?:date|by|user|time|timestamp|at|on|who)\b", re.I)
_EXACT_POSITIVE_STATUS_HEADERS = frozenset(
    {
        "status",
        "state",
        "posted",
        "is posted",
        "posting status",
        "booked",
        "is booked",
        "recorded",
        "is recorded",
        "applied",
        "is applied",
        "approval",
        "approved",
        "is approved",
        "disposition",
        "outcome",
        "decision",
    }
)
_BOOL_YES_VALUES = frozenset({"yes", "y", "true"})
_BOOL_NO_VALUES = frozenset({"no", "n", "false"})


def _normalize_header(header: str) -> str:
    return " ".join(re.sub(r"[^a-z0-9]+", " ", header.lower()).split())


_POSITIVE_POST_WORDS = frozenset(
    {
        "posted",
        "booked",
        "recorded",
        "approved",
        "applied",
        "final",
        "finalized",
        "accepted",
        "complete",
        "completed",
    }
)
_PREFIX_NEG_WORDS = frozenset({"not", "un", "non", "never", "yet", "awaiting", "be"})
_SUFFIX_NEG_WORDS = frozenset({"required", "needed", "pending"})
_DUAL_CHOICE_SEP_RE = re.compile(r"[/|]|\b(?:or|vs\.?)\b", re.I)


def _has_unnegated_positive_post_word(norm: str) -> bool:
    """Return True if `norm` contains a positive posting word not negated by a neighbor.

    Distinguishes dual-choice status headers ('Posted/Proposed', 'Draft/Final',
    'Approved/Pending', 'Booked / Unbooked') from genuinely inverted headers
    ('Not Yet Posted', 'Un-posted', 'To be recorded', 'Waived').
    """
    toks = norm.split()
    for i, tok in enumerate(toks):
        if tok in _POSITIVE_POST_WORDS:
            prev_window = set(toks[max(0, i - 2) : i])
            next_tok = toks[i + 1] if i + 1 < len(toks) else ""
            if not (prev_window & _PREFIX_NEG_WORDS) and next_tok not in _SUFFIX_NEG_WORDS:
                return True
    return False


def _is_inverted_header(header: str) -> bool:
    norm = _normalize_header(header)
    if not (_POSTING_STEM_RE.search(norm) and _NEGATION_OR_FUTURE_RE.search(norm)):
        return False
    # Explicit dual-choice separator ('Draft/Final', 'Proposed/Final', 'Approved/Pending',
    # 'Posted/Proposed', 'Booked or Unbooked') is a multi-value status column, NEVER inverted!
    if _DUAL_CHOICE_SEP_RE.search(header):
        toks = set(norm.split())
        if toks & _POSITIVE_POST_WORDS:
            return False
    return not _has_unnegated_positive_post_word(norm)


def _parse_aje_status(
    raw_val: Any,
    *,
    has_status_col: bool,
    inverted: bool = False,
    allow_boolean: bool = True,
    header_name: str = "",
    entry_no: str,
    row_idx: int,
) -> AJEStatus:
    """Strictly parse AJE status; boolean Yes/No is allowed ONLY under unambiguous headers."""
    if not has_status_col:
        return AJEStatus.POSTED
    text = str(raw_val).strip().lower() if raw_val is not None else ""
    if text in (_BOOL_YES_VALUES | _BOOL_NO_VALUES) and not allow_boolean:
        raise ValueError(
            f"Ambiguous boolean AJE status {raw_val!r} under column {header_name!r} "
            f"(entry {entry_no!r}, row {row_idx}). Rename column to 'Status' or 'Posted'."
        )
    if inverted:
        if text in _BOOL_YES_VALUES:
            return AJEStatus.PROPOSED
        if text in _BOOL_NO_VALUES or not text:
            return AJEStatus.POSTED
    if text in _POSTED_STATUS_VALUES:
        return AJEStatus.POSTED
    if text in _PROPOSED_STATUS_VALUES or not text:
        # Blank status when a Status/Posted column is explicitly present is unposted/proposed
        return AJEStatus.PROPOSED
    raise ValueError(
        f"Unrecognized AJE status {raw_val!r} on entry {entry_no!r} (row {row_idx}). "
        "Expected 'posted' or 'proposed'."
    )


def ingest_ajes(
    aje_path: Path,
    *,
    doc_id: str = "doc_aje",
) -> tuple[Document, list[AJE]]:
    """Ingest Adjusting Journal Entries (posted & proposed) from XLSX or CSV."""
    fmt = detect_file_format(aje_path)
    sheet_name, numbered_rows = _read_tabular_file(aje_path, fmt)
    if not numbered_rows:
        raise ValueError(f"AJE file is empty: {aje_path.name}")

    _hdr_row_num, hdr_cells = numbered_rows[0]
    headers = [str(c).strip().lower() if c is not None else "" for c in hdr_cells]
    norm_aje_headers = [_normalize_header(h) for h in headers]
    col_entry = _find_col(headers, ("entry", "entry number", "aje", "aje number", "je", "id"))
    col_acct = _find_col(headers, ("account", "acct", "account number", "acct no", "account no"))
    col_name = _find_col(headers, ("account name", "name"))
    col_desc = _find_col(headers, ("description", "memo", "narrative"))

    # Resolve separate Debit/Credit columns (excluding combined signed "Dr/(Cr)" columns),
    # or fall back to a single signed amount column ("Dr/(Cr)", "Amount Dr/(Cr)", "Debit (Credit)").
    col_dr: int | None = None
    col_cr: int | None = None
    for c_idx, nh in enumerate(norm_aje_headers):
        if not nh or _is_signed_drcr_header(nh):
            continue
        if col_dr is None and _has_norm_tok(nh, _DR_TOKS):
            col_dr = c_idx
        if col_cr is None and _has_norm_tok(nh, _CR_TOKS):
            col_cr = c_idx
    if col_dr is not None and col_dr == col_cr:
        raise ValueError(f"AJE debit and credit resolved to the same column: {hdr_cells[col_dr]!r}")

    col_signed: int | None = None
    col_side: int | None = None
    col_unsigned_amt: int | None = None
    _side_dr_vals = frozenset({"debit", "dr"})
    _side_cr_vals = frozenset({"credit", "cr"})
    _side_all_vals = _side_dr_vals | _side_cr_vals

    def _is_side_indicator_col(c_idx: int) -> bool:
        vals = [
            str(r[c_idx]).strip().lower()
            for _ri, r in numbered_rows[1:]
            if c_idx < len(r) and r[c_idx] is not None and str(r[c_idx]).strip()
        ]
        return bool(vals) and all(v in _side_all_vals for v in vals)

    if col_dr is None and col_cr is None:
        # 1. Explicit signed Dr/(Cr) or Signed/Net Amount column — EXCLUDING text side columns
        #    (e.g. a column headed 'Dr/Cr' or 'Debit/Credit' whose values are 'Dr'/'Cr' text!).
        for c_idx, nh in enumerate(norm_aje_headers):
            if nh and _is_signed_drcr_header(nh) and not _is_side_indicator_col(c_idx):
                col_signed = c_idx
                break
        if col_signed is None:
            for c_idx, nh in enumerate(norm_aje_headers):
                if (
                    nh
                    and _has_norm_tok(nh, ("signed amount", "net amount", "signed"))
                    and not _is_side_indicator_col(c_idx)
                ):
                    col_signed = c_idx
                    break
        # 2. If no explicit signed Dr/(Cr) amount column, check for a Dr/Cr Side/Type column
        #    ('Type', 'Dr/Cr', 'Debit/Credit', 'Side') paired with an Amount column.
        if col_signed is None:
            for c_idx, nh in enumerate(norm_aje_headers):
                if c_idx in {col_entry, col_acct, col_name, col_desc}:
                    continue
                if (
                    nh
                    and _has_norm_tok(nh, ("amount", "balance"))
                    and not _is_side_indicator_col(c_idx)
                ):
                    col_unsigned_amt = c_idx
                    break
            if col_unsigned_amt is not None:
                for c_idx in range(len(headers)):
                    if c_idx in {col_entry, col_acct, col_name, col_desc, col_unsigned_amt}:
                        continue
                    if _is_side_indicator_col(c_idx):
                        col_side = c_idx
                        break
                if col_side is None:
                    # Do NOT silently treat a plain unsigned 'Amount' column as all-debits!
                    col_unsigned_amt = None

    if col_entry is None or col_acct is None:
        raise ValueError(f"AJE file missing Entry or Account column: headers={hdr_cells!r}")
    if col_dr is None and col_cr is None and col_signed is None and col_unsigned_amt is None:
        raise ValueError(f"AJE file missing Debit/Credit columns: headers={hdr_cells!r}")

    mapped_core = {
        c
        for c in (
            col_entry,
            col_acct,
            col_name,
            col_dr,
            col_cr,
            col_signed,
            col_side,
            col_unsigned_amt,
            col_desc,
        )
        if c is not None
    }
    # Match ALL status columns: exact positive headers OR headers with an explicit posting/status
    # stem (excluding audit-trail metadata like 'Posted Date' / 'Posted By' / 'Approved By').
    # Unrelated headers like 'Non-cash', 'Needs Reversal', 'WP Ref No.', or 'Line No.' never match!
    matched_status_cols: list[int] = []
    for c_idx, raw_h in enumerate(headers):
        if c_idx in mapped_core:
            continue
        norm_h = _normalize_header(raw_h)
        if not norm_h or norm_h in _NON_STATUS_FLAG_HEADERS:
            continue
        if _STATUS_META_EXCLUDE_RE.search(norm_h):
            continue
        if norm_h in _EXACT_POSITIVE_STATUS_HEADERS or _POSTING_STEM_RE.search(norm_h) is not None:
            matched_status_cols.append(c_idx)

    if len(matched_status_cols) > 1:
        names_str = ", ".join(repr(hdr_cells[c]) for c in matched_status_cols)
        raise ValueError(
            f"Ambiguous AJE status columns ({names_str}); provide a single posting status column."
        )
    col_status: int | None = matched_status_cols[0] if matched_status_cols else None

    # Fallback scan over remaining unmapped columns when no status header matched.
    # Self-describing status words ('posted', 'proposed', etc.) can be adopted safely;
    # boolean yes/no values under an UNRECOGNIZED header MUST raise rather than guess polarity!
    if col_status is None:
        bool_tokens = _BOOL_YES_VALUES | _BOOL_NO_VALUES
        strong_candidates: list[int] = []
        ambiguous_bool_cols: list[int] = []
        for c_idx in range(len(headers)):
            if c_idx in mapped_core:
                continue
            norm_h = _normalize_header(headers[c_idx])
            if norm_h in _NON_STATUS_FLAG_HEADERS:
                continue
            col_vals = [
                str(r[c_idx]).strip().lower()
                for _ri, r in numbered_rows[1:]
                if c_idx < len(r) and r[c_idx] is not None and str(r[c_idx]).strip()
            ]
            if any(v in _STRONG_STATUS_VALUES for v in col_vals):
                strong_candidates.append(c_idx)
            elif any(v in bool_tokens for v in col_vals) or headers[c_idx].endswith("?"):
                ambiguous_bool_cols.append(c_idx)
        if len(strong_candidates) > 1:
            names_str = ", ".join(repr(hdr_cells[c]) for c in strong_candidates)
            raise ValueError(
                f"Ambiguous AJE status columns ({names_str}); "
                "rename the posting status column to 'Status'."
            )
        if len(strong_candidates) == 1:
            col_status = strong_candidates[0]
        elif ambiguous_bool_cols:
            names_str = ", ".join(repr(hdr_cells[c]) for c in ambiguous_bool_cols)
            raise ValueError(
                f"Unrecognized boolean AJE status column ({names_str}); polarity is ambiguous. "
                "Rename to 'Status' (posted/proposed) or 'Posted' (yes/no)."
            )

    status_header_raw = str(hdr_cells[col_status]) if col_status is not None else ""
    status_norm = _normalize_header(headers[col_status]) if col_status is not None else ""
    status_inverted = _is_inverted_header(headers[col_status]) if col_status is not None else False
    # Boolean Yes/No is ONLY permitted under an exact allow-listed positive header or an
    # explicitly inverted header (never a positive word buried inside an unknown phrase).
    allow_bool_status = (
        status_inverted or status_norm in _EXACT_POSITIVE_STATUS_HEADERS
        if col_status is not None
        else False
    )

    entry_col_letter = get_column_letter(col_entry + 1)
    aje_map: dict[str, AJE] = {}
    last_entry_no: str | None = None
    for r_idx, row in numbered_rows[1:]:
        if not row:
            continue
        raw_entry = row[col_entry] if col_entry < len(row) else None
        entry_no = str(raw_entry).strip() if raw_entry is not None else ""
        if entry_no.lower() in ("total", "totals"):
            last_entry_no = None
            continue
        acct_no = _clean_acct_str(row[col_acct]) if col_acct < len(row) else ""
        if not entry_no:
            if not acct_no:
                # Never silently drop a continuation row that carries a non-zero monetary amount
                is_total_row = any(
                    isinstance(c, str) and c.strip().lower().startswith("total") for c in row
                )
                if not is_total_row:
                    dr_check = _cell_to_decimal(
                        row[col_dr] if col_dr is not None and col_dr < len(row) else None,
                        field_label=f"AJE row {r_idx} Debit",
                    )
                    cr_check = _cell_to_decimal(
                        row[col_cr] if col_cr is not None and col_cr < len(row) else None,
                        field_label=f"AJE row {r_idx} Credit",
                    )
                    signed_check = _cell_to_decimal(
                        row[col_signed]
                        if col_signed is not None and col_signed < len(row)
                        else None,
                        field_label=f"AJE row {r_idx} Amount",
                    )
                    unsigned_check = _cell_to_decimal(
                        row[col_unsigned_amt]
                        if col_unsigned_amt is not None and col_unsigned_amt < len(row)
                        else None,
                        field_label=f"AJE row {r_idx} Amount",
                    )
                    if (
                        dr_check != Decimal("0")
                        or cr_check != Decimal("0")
                        or signed_check != Decimal("0")
                        or unsigned_check != Decimal("0")
                    ):
                        raise ValueError(
                            f"AJE row {r_idx} has a monetary amount "
                            "but is missing an account number."
                        )
                continue
            if last_entry_no is None:
                raise ValueError(
                    f"AJE row {r_idx} has account {acct_no!r} but is missing an entry number."
                )
            entry_no = last_entry_no
        else:
            last_entry_no = entry_no
        if not acct_no:
            raise ValueError(f"AJE {entry_no!r} (row {r_idx}) is missing an account number.")

        raw_status = row[col_status] if col_status is not None and col_status < len(row) else None
        is_continuation_blank_status = (
            col_status is not None
            and (raw_status is None or not str(raw_status).strip())
            and entry_no in aje_map
            and (raw_entry is None or not str(raw_entry).strip())
        )
        if is_continuation_blank_status:
            status = aje_map[entry_no].status
        else:
            status = _parse_aje_status(
                raw_status,
                has_status_col=(col_status is not None),
                inverted=status_inverted,
                allow_boolean=allow_bool_status,
                header_name=status_header_raw,
                entry_no=entry_no,
                row_idx=r_idx,
            )

        desc = (
            str(row[col_desc]).strip()
            if col_desc is not None and col_desc < len(row) and row[col_desc] is not None
            else ""
        )
        acct_name = (
            str(row[col_name]).strip()
            if col_name is not None and col_name < len(row) and row[col_name] is not None
            else ""
        )
        if col_signed is not None and col_dr is None and col_cr is None:
            signed_amt = _cell_to_decimal(
                row[col_signed] if col_signed < len(row) else None,
                field_label=f"AJE {entry_no} row {r_idx} Amount",
            )
            debit = signed_amt if signed_amt > 0 else Decimal("0")
            credit = -signed_amt if signed_amt < 0 else Decimal("0")
        elif col_unsigned_amt is not None and col_side is not None:
            raw_amt = _cell_to_decimal(
                row[col_unsigned_amt] if col_unsigned_amt < len(row) else None,
                field_label=f"AJE {entry_no} row {r_idx} Amount",
            )
            side_txt = (
                str(row[col_side]).strip().lower()
                if col_side < len(row) and row[col_side] is not None
                else ""
            )
            if raw_amt < 0:
                raise ValueError(
                    f"AJE {entry_no!r} row {r_idx} has negative amount {raw_amt} "
                    f"alongside Dr/Cr side indicator {side_txt!r}."
                )
            if side_txt in _side_dr_vals:
                debit, credit = raw_amt, Decimal("0")
            elif side_txt in _side_cr_vals:
                debit, credit = Decimal("0"), raw_amt
            elif raw_amt == Decimal("0"):
                debit, credit = Decimal("0"), Decimal("0")
            else:
                raise ValueError(
                    f"AJE {entry_no!r} row {r_idx} missing or invalid Debit/Credit side "
                    f"{side_txt!r}."
                )
        else:
            debit = _cell_to_decimal(
                row[col_dr] if col_dr is not None and col_dr < len(row) else None,
                field_label=f"AJE {entry_no} row {r_idx} Debit",
            )
            credit = _cell_to_decimal(
                row[col_cr] if col_cr is not None and col_cr < len(row) else None,
                field_label=f"AJE {entry_no} row {r_idx} Credit",
            )

        if entry_no not in aje_map:
            aje_map[entry_no] = AJE(
                id=f"aje_{entry_no}",
                entry_number=entry_no,
                description=desc,
                status=status,
            )
        elif aje_map[entry_no].status is not status:
            raise ValueError(
                f"AJE {entry_no!r} has conflicting statuses across lines "
                f"({aje_map[entry_no].status.value!r} vs {status.value!r} at row {r_idx})."
            )

        aje_map[entry_no].lines.append(
            AJELine(
                account_number=acct_no,
                account_name=acct_name,
                debit=debit,
                credit=credit,
                description=desc,
                source_location=SourceLocation(
                    document_id=doc_id,
                    file_name=aje_path.name,
                    sheet=sheet_name,
                    cell=f"{entry_col_letter}{r_idx}" if fmt is FileFormat.XLSX else f"row:{r_idx}",
                ),
            )
        )

    doc = Document(
        id=doc_id,
        kind=DocumentKind.AJE,
        file_name=aje_path.name,
        file_path=str(aje_path),
        file_format=fmt,
        sha256=sha256_file(aje_path),
    )
    return doc, list(aje_map.values())


def _read_tabular_file(
    path: Path, fmt: FileFormat
) -> tuple[str | None, list[tuple[int, list[Any]]]]:
    """Read XLSX or CSV preserving exact 1-indexed physical row numbers."""
    if fmt is FileFormat.CSV:
        with path.open("r", encoding="utf-8-sig", newline="") as fh:
            csv_rows: list[tuple[int, list[Any]]] = [
                (idx, list(row))
                for idx, row in enumerate(csv.reader(fh), start=1)
                if any(c.strip() for c in row)
            ]
            return None, csv_rows
    if fmt is FileFormat.XLSX:
        wb, exact_xml_nums = _load_validated_xlsx(path)
        try:
            ws = wb.active
            assert ws is not None
            sheet_title = ws.title
            xlsx_rows: list[tuple[int, list[Any]]] = []
            for idx, r in enumerate(ws.iter_rows(values_only=True), start=1):
                if any(c is not None and str(c).strip() != "" for c in r):
                    row_vals = [
                        val
                        if isinstance(val, (datetime.date, datetime.datetime, datetime.time))
                        else exact_xml_nums.get((sheet_title, f"{get_column_letter(ci)}{idx}"), val)
                        for ci, val in enumerate(r, start=1)
                    ]
                    xlsx_rows.append((idx, row_vals))
            return sheet_title, xlsx_rows
        finally:
            wb.close()
    raise ValueError(f"Expected XLSX or CSV file, got {fmt.value}: {path.name}")


def _detect_label_col(headers: list[str], data_rows: list[tuple[int, list[Any]]]) -> int:
    """Return the 0-based index of the primary row-label column (supports shifted col B layouts)."""
    max_cols = max([len(headers), *(len(r) for _, r in data_rows)], default=0)
    for col_idx in range(max_cols):
        if col_idx < len(headers) and headers[col_idx]:
            return col_idx
        for _excel_row, vals in data_rows:
            if col_idx >= len(vals):
                continue
            v = vals[col_idx]
            if v is None or isinstance(v, (datetime.date, datetime.datetime, datetime.time)):
                continue
            s = str(v).strip()
            if s and parse_number(s, dash_as_zero=False) is None:
                return col_idx
    return 0


def _detect_first_value_col(
    headers: list[str], data_rows: list[tuple[int, list[Any]]], label_col: int
) -> int:
    """Return the first 0-based numeric value column (supports nested QuickBooks label columns)."""
    max_cols = max([len(headers), *(len(r) for _, r in data_rows)], default=0)
    for c_idx in range(label_col + 1, max_cols):
        hdr = headers[c_idx] if c_idx < len(headers) else ""
        has_numeric_data = False
        has_text_only_data = False
        for _excel_row, vals in data_rows:
            if c_idx >= len(vals):
                continue
            v = vals[c_idx]
            if v is None or isinstance(v, (datetime.date, datetime.datetime, datetime.time)):
                continue
            s = str(v).strip()
            if not s:
                continue
            if parse_number(s, dash_as_zero=False) is not None:
                has_numeric_data = True
                break
            has_text_only_data = True
        if has_numeric_data:
            return c_idx
        if hdr and not has_text_only_data:
            return c_idx
    return label_col + 1


def _find_all_cols(headers: list[str], aliases: tuple[str, ...]) -> list[int]:
    """Return every column index matching any alias (whole-word, never substring)."""
    norm_headers = [" ".join(re.sub(r"[^a-z0-9]+", " ", h.lower()).split()) for h in headers]
    norm_aliases = [" ".join(re.sub(r"[^a-z0-9]+", " ", a.lower()).split()) for a in aliases]
    matched: list[int] = []
    for idx, hdr in enumerate(norm_headers):
        if not hdr:
            continue
        if hdr in norm_aliases or any(
            re.search(rf"(?:^|\s){re.escape(alias)}(?:\s|$)", hdr) for alias in norm_aliases
        ):
            matched.append(idx)
    return matched


def _find_col(headers: list[str], aliases: tuple[str, ...]) -> int | None:
    """Match column headers by exact match first, then whole-word token match (never substrings)."""
    norm_headers = [" ".join(re.sub(r"[^a-z0-9]+", " ", h.lower()).split()) for h in headers]
    norm_aliases = [" ".join(re.sub(r"[^a-z0-9]+", " ", a.lower()).split()) for a in aliases]

    for alias in norm_aliases:
        if alias in norm_headers:
            return norm_headers.index(alias)

    for alias in norm_aliases:
        pattern = re.compile(rf"(?:^|\s){re.escape(alias)}(?:\s|$)")
        for idx, hdr in enumerate(norm_headers):
            if pattern.search(hdr):
                return idx
    return None


def _clean_acct_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _parse_excel_value(raw: Any) -> ParsedNumber | None:
    """Parse an exact XML string / int / Decimal cell value; reject raw Python floats."""
    if raw is None or isinstance(raw, (bool, datetime.date, datetime.datetime, datetime.time)):
        return None
    if isinstance(raw, float):
        raise TypeError(
            "Float values are prohibited for monetary Excel cells; use exact XML string or Decimal."
        )
    return parse_number(raw, dash_as_zero=True)


def _cell_to_decimal(raw: Any, *, field_label: str = "cell") -> Decimal:
    """Convert a TB/AJE monetary cell to Decimal; reject non-empty malformed text."""
    if raw is None:
        return Decimal("0")
    if isinstance(raw, str) and not raw.strip():
        return Decimal("0")
    parsed = _parse_excel_value(raw)
    if parsed is None:
        raise ValueError(f"Malformed monetary value in {field_label}: {raw!r}")
    return parsed.value
