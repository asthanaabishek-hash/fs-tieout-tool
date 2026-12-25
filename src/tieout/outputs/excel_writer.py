"""Excel workbook writer for tie-out results (Section 4.6 B).

Writes actual numeric values (never copied formulas) with monetary amounts
kept in ``Decimal`` and formatted per the run's presentation unit.
"""

from __future__ import annotations

from collections import Counter
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from tieout.engine.common import compute_adjusted_tb
from tieout.model.constants import DISCLAIMER, TICKMARK_LEGEND
from tieout.model.enums import (
    AJEStatus,
    CheckStatus,
    DecisionSource,
    DocumentKind,
    MappingStatus,
    PresentationUnit,
)
from tieout.model.schema import CheckResult, TieOutRun

MONEY_FORMAT = '$#,##0;($#,##0);"-"'
MONEY_FORMAT_DEC = '$#,##0.##;($#,##0.##);"-"'
SHEET_NAMES: tuple[str, ...] = (
    "Summary",
    "Checks Performed",
    "Exceptions",
    "Rounding Differences",
    "Not Performed",
    "Mappings",
    "TB & AJEs",
    "Legend",
    "Inputs Log",
)

_NAVY = "1F3864"
_HEADER_FILL = PatternFill(start_color=_NAVY, end_color=_NAVY, fill_type="solid")
_HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
_SECTION_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
_LABEL_FONT = Font(name="Calibri", bold=True, size=11)
_TITLE_FONT = Font(name="Calibri", bold=True, color=_NAVY, size=16)
_DISCLAIMER_FONT = Font(name="Calibri", bold=True, size=11)
_DISCLAIMER_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
_OCR_WARNING_FONT = Font(name="Calibri", bold=True, color="7F6000", size=11)
_OCR_WARNING_FILL = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
_THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)
_HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)
_WRAP_ALIGNMENT = Alignment(vertical="top", wrap_text=True)
_STATUS_FILL_COLORS: dict[CheckStatus, str] = {
    CheckStatus.PASS: "C6EFCE",
    CheckStatus.PASS_ROUNDING: "FFEB9C",
    CheckStatus.EXCEPTION: "FFC7CE",
    CheckStatus.NOT_PERFORMED: "D9D9D9",
}
_DOCUMENT_KIND_LABELS: dict[DocumentKind, str] = {
    DocumentKind.DRAFT_FS: "Draft FS",
    DocumentKind.PY_FS: "PY FS",
    DocumentKind.TRIAL_BALANCE: "Trial Balance",
    DocumentKind.AJE: "AJE",
    DocumentKind.ACCOUNTING_POLICIES: "Accounting Policies",
}


def _set_cell(
    ws: Any,
    row: int,
    col: int,
    value: Any,
    *,
    number_format: str | None = None,
    font: Any = None,
    fill: Any = None,
    alignment: Any = None,
    border: Any = None,
) -> Any:
    """Set a cell value, forcing string type for values starting with ``=``."""
    cell = ws.cell(row=row, column=col, value=value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"
    if number_format is not None:
        cell.number_format = number_format
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border
    return cell


def _money_value(
    value: Decimal | None,
    unit: PresentationUnit = PresentationUnit.DOLLARS,
) -> int | Decimal | None:
    """Scale whole-dollar Decimal by presentation unit; keep integral values as int."""
    if value is None:
        return None
    scaled = value / unit.multiplier
    if scaled == scaled.to_integral_value():
        return int(scaled)
    return scaled


def _write_money(
    ws: Any,
    row: int,
    col: int,
    value: Decimal | None,
    *,
    unit: PresentationUnit = PresentationUnit.DOLLARS,
) -> Any:
    val = _money_value(value, unit)
    num_fmt = MONEY_FORMAT_DEC if isinstance(val, Decimal) else MONEY_FORMAT
    return _set_cell(ws, row, col, val, number_format=num_fmt)


def _money_suffix(unit: PresentationUnit) -> str:
    if unit is PresentationUnit.THOUSANDS:
        return "($ in thousands)"
    if unit is PresentationUnit.MILLIONS:
        return "($ in millions)"
    return "($)"


def _money_header(base: str, unit: PresentationUnit) -> str:
    return f"{base} {_money_suffix(unit)}"


def _presentation_unit_text(unit: PresentationUnit) -> str:
    if unit is PresentationUnit.DOLLARS:
        return f"{unit.display_label} ({unit.value})"
    return f"{unit.display_label} ({unit.value}) — amounts shown {_money_suffix(unit)}"


def _style_header_row(ws: Any, row: int, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = _HEADER_ALIGNMENT
        cell.border = _THIN_BORDER
    ws.row_dimensions[row].height = 30


def _write_header_row(ws: Any, row: int, headers: list[str]) -> None:
    for col, header in enumerate(headers, start=1):
        _set_cell(ws, row, col, header)
    _style_header_row(ws, row, len(headers))


def _write_section_title(ws: Any, row: int, ncols: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = _HEADER_FILL
        cell.border = _THIN_BORDER
    cell = _set_cell(
        ws,
        row,
        1,
        text,
        font=_SECTION_FONT,
        fill=_HEADER_FILL,
        alignment=Alignment(horizontal="left", vertical="center"),
    )
    cell.data_type = "s" if isinstance(text, str) and text.startswith("=") else cell.data_type
    ws.row_dimensions[row].height = 22


def _autofit(ws: Any, *, max_width: int = 62, min_width: int = 12) -> None:
    max_col = ws.max_column or 1
    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        longest = 0
        for row_cells in ws[letter]:
            value = row_cells.value
            if value is not None:
                longest = max(longest, len(str(value)))
        width = min(max(longest + 2, min_width), max_width) if longest else min_width
        ws.column_dimensions[letter].width = width


def _apply_status_fill(cell: Any, status: CheckStatus) -> None:
    color = _STATUS_FILL_COLORS.get(status)
    if color is not None:
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    cell.font = Font(name="Calibri", bold=True, size=11)


def _locations_text(check: CheckResult) -> str:
    if check.locations:
        return "; ".join(loc.short_ref() for loc in check.locations)
    return ", ".join(check.figure_ids)


def _check_headers(unit: PresentationUnit, *, include_resolution: bool) -> list[str]:
    headers = [
        "Check ID",
        "Type",
        "Description",
        "Inputs",
        "Figures & Locations",
        _money_header("Expected", unit),
        _money_header("Actual", unit),
        _money_header("Difference", unit),
        "Status",
        "Tickmark",
        "TB/LS Refs",
        "Reason",
    ]
    if include_resolution:
        headers.append("Resolution")
    return headers


def _write_check_row(
    ws: Any,
    row: int,
    check: CheckResult,
    *,
    unit: PresentationUnit = PresentationUnit.DOLLARS,
    include_resolution: bool = False,
) -> None:
    _set_cell(ws, row, 1, check.id, border=_THIN_BORDER)
    _set_cell(ws, row, 2, check.check_type.value, border=_THIN_BORDER)
    _set_cell(ws, row, 3, check.description, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
    _set_cell(ws, row, 4, ", ".join(check.inputs), border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
    _set_cell(ws, row, 5, _locations_text(check), border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
    _write_money(ws, row, 6, check.expected, unit=unit)
    ws.cell(row=row, column=6).border = _THIN_BORDER
    _write_money(ws, row, 7, check.actual, unit=unit)
    ws.cell(row=row, column=7).border = _THIN_BORDER
    _write_money(ws, row, 8, check.difference, unit=unit)
    ws.cell(row=row, column=8).border = _THIN_BORDER
    status_cell = _set_cell(ws, row, 9, check.status.display_label, border=_THIN_BORDER)
    _apply_status_fill(status_cell, check.status)
    _set_cell(ws, row, 10, check.tickmark_code, border=_THIN_BORDER)
    _set_cell(ws, row, 11, ", ".join(check.tb_refs), border=_THIN_BORDER)
    _set_cell(ws, row, 12, check.reason, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
    if include_resolution:
        _set_cell(ws, row, 13, "", border=_THIN_BORDER)


def _exception_sort_key(check: CheckResult) -> Decimal:
    if check.difference is None:
        return Decimal("0")
    return abs(check.difference)


def _build_summary(wb: Any, run: TieOutRun) -> None:
    ws = wb.create_sheet("Summary")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    _set_cell(ws, 1, 1, "Tie-Out Results — Summary", font=_TITLE_FONT)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=2)
    for col in (1, 2):
        cell = ws.cell(row=2, column=col)
        cell.fill = _DISCLAIMER_FILL
        cell.border = _THIN_BORDER
    _set_cell(
        ws,
        2,
        1,
        DISCLAIMER,
        font=_DISCLAIMER_FONT,
        fill=_DISCLAIMER_FILL,
        alignment=Alignment(horizontal="left", vertical="center", wrap_text=True),
        border=_THIN_BORDER,
    )
    ws.row_dimensions[2].height = 32

    ocr_backends: list[str] = []
    for doc in run.documents:
        if doc.metadata.get("ocr_used"):
            raw_backend = str(
                doc.metadata.get("ocr_backend") or doc.metadata.get("extraction_method") or "ocr"
            )
            if raw_backend.startswith("ocr:"):
                raw_backend = raw_backend[4:]
            if raw_backend not in ocr_backends:
                ocr_backends.append(raw_backend)
    if ocr_backends:
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=2)
        for col in (1, 2):
            cell = ws.cell(row=3, column=col)
            cell.fill = _OCR_WARNING_FILL
            cell.border = _THIN_BORDER
        _set_cell(
            ws,
            3,
            1,
            "OCR verification notice: one or more source documents were extracted using "
            f"local OCR backend(s): {', '.join(ocr_backends)}. OCR can misread digits or "
            "signs; verify material figures against the source document.",
            font=_OCR_WARNING_FONT,
            fill=_OCR_WARNING_FILL,
            alignment=Alignment(horizontal="left", vertical="center", wrap_text=True),
            border=_THIN_BORDER,
        )
        ws.row_dimensions[3].height = 32

    row = 4

    def section(title: str) -> None:
        nonlocal row
        _write_section_title(ws, row, 2, title)
        row += 1

    def item(label: str, value: Any, *, money: bool = False) -> None:
        nonlocal row
        _set_cell(ws, row, 1, label, font=_LABEL_FONT, border=_THIN_BORDER)
        if money and isinstance(value, Decimal):
            _write_money(ws, row, 2, value, unit=run.settings.unit)
            ws.cell(row=row, column=2).border = _THIN_BORDER
        else:
            _set_cell(ws, row, 2, value, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
        row += 1

    section("Run Information")
    item("Run ID", run.run_id)
    item("Created At", run.created_at.isoformat())
    item("Reporting Date", run.settings.reporting_date)
    item("PY Date (Prior Year Date)", run.settings.py_date)
    item("Presentation Unit", _presentation_unit_text(run.settings.unit))
    item(_money_header("Rounding Tolerance", run.settings.unit), run.settings.tolerance, money=True)
    item("AI Provider", run.settings.provider)
    item("AI Model", run.settings.model)
    item("Tool Version", run.tool_version)
    row += 1

    section("Inputs Provided vs Missing")
    for kind in DocumentKind:
        provided = run.has_document(kind)
        label = f"{kind.value} ({_DOCUMENT_KIND_LABELS[kind]})"
        item(label, "Provided" if provided else "Missing")
    row += 1

    section("Check Counts by Status")
    counts: Counter[CheckStatus] = Counter(check.status for check in run.checks)
    for status in (
        CheckStatus.PASS,
        CheckStatus.PASS_ROUNDING,
        CheckStatus.EXCEPTION,
        CheckStatus.NOT_PERFORMED,
    ):
        item(status.display_label, counts.get(status, 0))
    item("Total", len(run.checks))
    row += 1

    section("Mapping Counts")
    item("AI", sum(1 for m in run.mappings if m.decided_by is DecisionSource.AI))
    item("Human", sum(1 for m in run.mappings if m.decided_by is DecisionSource.HUMAN))
    item(
        "Pending Review",
        sum(1 for m in run.mappings if m.status is MappingStatus.PENDING_REVIEW),
    )

    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 66
    ws.freeze_panes = "A3"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _build_check_table(
    wb: Any,
    run: TieOutRun,
    sheet_name: str,
    checks: list[CheckResult],
    *,
    include_resolution: bool = False,
) -> None:
    ws = wb.create_sheet(sheet_name)
    headers = _check_headers(run.settings.unit, include_resolution=include_resolution)
    _write_header_row(ws, 1, headers)
    row = 2
    for check in checks:
        _write_check_row(
            ws,
            row,
            check,
            unit=run.settings.unit,
            include_resolution=include_resolution,
        )
        row += 1
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"
    _autofit(ws, max_width=55)


def _build_not_performed(wb: Any, run: TieOutRun) -> None:
    ws = wb.create_sheet("Not Performed")
    _write_header_row(
        ws,
        1,
        ["Check ID", "Type", "Description", "Reason", "Mapping ID"],
    )
    row = 2
    for check in run.checks:
        if check.status is not CheckStatus.NOT_PERFORMED:
            continue
        _set_cell(ws, row, 1, check.id, border=_THIN_BORDER)
        _set_cell(ws, row, 2, check.check_type.value, border=_THIN_BORDER)
        _set_cell(ws, row, 3, check.description, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
        _set_cell(ws, row, 4, check.reason, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
        _set_cell(ws, row, 5, check.mapping_id or "", border=_THIN_BORDER)
        row += 1
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    _autofit(ws, max_width=62)


def _label_map(run: TieOutRun) -> dict[str, str]:
    labels: dict[str, str] = {}
    for fig in run.figures:
        labels[fig.id] = fig.label
    for acct in run.tb_accounts:
        labels[acct.id] = acct.name
        labels.setdefault(acct.number, acct.name)
    for stmt in run.statements:
        labels[stmt.id] = stmt.title
    for note in run.notes:
        labels[note.id] = note.title or f"Note {note.number}"
    for table in run.tables:
        labels[table.id] = table.title
        for table_row in table.rows:
            labels.setdefault(table_row.id, table_row.label)
        for column in table.columns:
            labels.setdefault(column.id, column.header)
    for doc in run.documents:
        labels.setdefault(doc.id, doc.file_name)
    return labels


def _format_side(ids: list[str], labels: dict[str, str]) -> str:
    parts: list[str] = []
    for item_id in ids:
        label = labels.get(item_id)
        if label:
            parts.append(f"{item_id} ({label})")
        else:
            parts.append(item_id)
    return "; ".join(parts)


def _build_mappings(wb: Any, run: TieOutRun) -> None:
    ws = wb.create_sheet("Mappings")
    _write_header_row(
        ws,
        1,
        [
            "Mapping ID",
            "From",
            "To",
            "Relation",
            "Confidence",
            "Status",
            "Decided By",
            "Decided At",
            "Rationale",
        ],
    )
    labels = _label_map(run)
    row = 2
    for mapping in run.mappings:
        _set_cell(ws, row, 1, mapping.id, border=_THIN_BORDER)
        _set_cell(
            ws,
            row,
            2,
            _format_side(mapping.from_ids, labels),
            border=_THIN_BORDER,
            alignment=_WRAP_ALIGNMENT,
        )
        _set_cell(
            ws,
            row,
            3,
            _format_side(mapping.to_ids, labels),
            border=_THIN_BORDER,
            alignment=_WRAP_ALIGNMENT,
        )
        _set_cell(ws, row, 4, mapping.relation.value, border=_THIN_BORDER)
        conf_cell = _set_cell(ws, row, 5, mapping.confidence, border=_THIN_BORDER)
        conf_cell.number_format = "0.00"
        _set_cell(ws, row, 6, mapping.status.value, border=_THIN_BORDER)
        decided_by = "AI" if mapping.decided_by is DecisionSource.AI else "Human"
        _set_cell(ws, row, 7, decided_by, border=_THIN_BORDER)
        _set_cell(ws, row, 8, mapping.decided_at.isoformat(), border=_THIN_BORDER)
        _set_cell(ws, row, 9, mapping.rationale, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
        row += 1
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    _autofit(ws, max_width=55)


def _write_aje_section(
    ws: Any,
    run: TieOutRun,
    start_row: int,
    title: str,
    status: AJEStatus,
) -> int:
    _write_section_title(ws, start_row, 5, title)
    header_row = start_row + 1
    _write_header_row(
        ws,
        header_row,
        [
            "Entry",
            "Account",
            _money_header("Debit", run.settings.unit),
            _money_header("Credit", run.settings.unit),
            "Description",
        ],
    )
    row = header_row + 1
    for aje in run.ajes:
        if aje.status is not status:
            continue
        for line in aje.lines:
            _set_cell(ws, row, 1, aje.entry_number, border=_THIN_BORDER)
            _set_cell(ws, row, 2, line.account_number, border=_THIN_BORDER)
            _write_money(ws, row, 3, line.debit, unit=run.settings.unit)
            ws.cell(row=row, column=3).border = _THIN_BORDER
            _write_money(ws, row, 4, line.credit, unit=run.settings.unit)
            ws.cell(row=row, column=4).border = _THIN_BORDER
            _set_cell(
                ws,
                row,
                5,
                line.description or aje.description,
                border=_THIN_BORDER,
                alignment=_WRAP_ALIGNMENT,
            )
            row += 1
    return row


def _build_tb_and_ajes(wb: Any, run: TieOutRun) -> None:
    ws = wb.create_sheet("TB & AJEs")
    unit = run.settings.unit
    _write_section_title(ws, 1, 6, f"Section 1: Trial Balance & Adjusted TB {_money_suffix(unit)}")
    _write_header_row(
        ws,
        2,
        [
            "Account",
            "Name",
            "Lead Sheet",
            _money_header("Pre-AJE Balance", unit),
            _money_header("Posted AJEs Net", unit),
            _money_header("Adjusted Balance", unit),
        ],
    )
    adjusted_by_number = compute_adjusted_tb(run.tb_accounts, run.ajes)
    # Aggregate TB rows by account number so duplicate TB rows never duplicate adjusted balances
    tb_agg: dict[str, tuple[str, str, Decimal]] = {}
    for acct in run.tb_accounts:
        if acct.number in tb_agg:
            prev_name, prev_ls, prev_bal = tb_agg[acct.number]
            tb_agg[acct.number] = (
                prev_name or acct.name,
                prev_ls or (acct.lead_sheet_ref or ""),
                prev_bal + acct.balance,
            )
        else:
            tb_agg[acct.number] = (acct.name, acct.lead_sheet_ref or "", acct.balance)

    row = 3
    seen_numbers: set[str] = set()
    for acct_num, (acct_name, acct_ls, pre_balance) in tb_agg.items():
        seen_numbers.add(acct_num)
        adjusted = adjusted_by_number.get(acct_num, pre_balance)
        posted_net = adjusted - pre_balance
        _set_cell(ws, row, 1, acct_num, border=_THIN_BORDER)
        _set_cell(ws, row, 2, acct_name, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
        _set_cell(ws, row, 3, acct_ls, border=_THIN_BORDER)
        _write_money(ws, row, 4, pre_balance, unit=unit)
        ws.cell(row=row, column=4).border = _THIN_BORDER
        _write_money(ws, row, 5, posted_net, unit=unit)
        ws.cell(row=row, column=5).border = _THIN_BORDER
        _write_money(ws, row, 6, adjusted, unit=unit)
        ws.cell(row=row, column=6).border = _THIN_BORDER
        row += 1
    for number in sorted(set(adjusted_by_number) - seen_numbers):
        adjusted = adjusted_by_number[number]
        _set_cell(ws, row, 1, number, border=_THIN_BORDER)
        _set_cell(ws, row, 2, "", border=_THIN_BORDER)
        _set_cell(ws, row, 3, "", border=_THIN_BORDER)
        _write_money(ws, row, 4, Decimal("0"), unit=unit)
        ws.cell(row=row, column=4).border = _THIN_BORDER
        _write_money(ws, row, 5, adjusted, unit=unit)
        ws.cell(row=row, column=5).border = _THIN_BORDER
        _write_money(ws, row, 6, adjusted, unit=unit)
        ws.cell(row=row, column=6).border = _THIN_BORDER
        row += 1

    row += 1
    row = _write_aje_section(ws, run, row, "Section 2: Posted AJEs Applied", AJEStatus.POSTED)
    row += 1
    _write_aje_section(
        ws,
        run,
        row,
        "Section 3: Proposed (Unposted) AJEs — Not Applied",
        AJEStatus.PROPOSED,
    )

    ws.freeze_panes = "A3"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    _autofit(ws, max_width=55)


def _build_legend(wb: Any) -> None:
    ws = wb.create_sheet("Legend")
    _write_header_row(ws, 1, ["Tickmark", "Meaning"])
    row = 2
    for code, meaning in TICKMARK_LEGEND:
        _set_cell(ws, row, 1, code, border=_THIN_BORDER)
        _set_cell(ws, row, 2, meaning, border=_THIN_BORDER, alignment=_WRAP_ALIGNMENT)
        row += 1
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    _autofit(ws, max_width=80)


def _build_inputs_log(wb: Any, run: TieOutRun) -> None:
    ws = wb.create_sheet("Inputs Log")
    _write_header_row(
        ws,
        1,
        [
            "Document Kind",
            "File Name",
            "Format",
            "SHA-256 Hash",
            "Ingested At",
            "Tool Version",
        ],
    )
    row = 2
    for doc in run.documents:
        _set_cell(ws, row, 1, doc.kind.value, border=_THIN_BORDER)
        _set_cell(ws, row, 2, doc.file_name, border=_THIN_BORDER)
        _set_cell(ws, row, 3, doc.file_format.value, border=_THIN_BORDER)
        _set_cell(ws, row, 4, doc.sha256, border=_THIN_BORDER)
        _set_cell(ws, row, 5, doc.ingested_at.isoformat(), border=_THIN_BORDER)
        _set_cell(ws, row, 6, run.tool_version, border=_THIN_BORDER)
        row += 1
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"
    _autofit(ws, max_width=70)


class DefaultExcelWriter:
    """Default ExcelWriter producing the 9-sheet ``tieout_results.xlsx`` workbook."""

    def write_workbook(self, run: TieOutRun, output_path: Path) -> Path:
        wb = openpyxl.Workbook()
        if wb.active is not None:
            wb.remove(wb.active)

        _build_summary(wb, run)
        _build_check_table(wb, run, "Checks Performed", list(run.checks))
        exceptions = sorted(
            (c for c in run.checks if c.status is CheckStatus.EXCEPTION),
            key=_exception_sort_key,
            reverse=True,
        )
        _build_check_table(wb, run, "Exceptions", exceptions, include_resolution=True)
        rounding = [c for c in run.checks if c.status is CheckStatus.PASS_ROUNDING]
        _build_check_table(wb, run, "Rounding Differences", rounding)
        _build_not_performed(wb, run)
        _build_mappings(wb, run)
        _build_tb_and_ajes(wb, run)
        _build_legend(wb)
        _build_inputs_log(wb, run)

        wb.active = wb.sheetnames.index("Summary")
        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_path)
        return output_path


def write_tieout_workbook(run: TieOutRun, output_path: Path) -> Path:
    """Write a TieOutRun to an Excel workbook via :class:`DefaultExcelWriter`."""
    return DefaultExcelWriter().write_workbook(run, output_path)
