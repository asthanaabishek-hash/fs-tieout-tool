"""Render a canonical TieOutRun into synthetic source files (XLSX/DOCX/PDF/CSV).

Renderers are pure consumers of TieOutRun figures/TB/AJEs: they never compute
tie-out checks. Monetary values stay Decimal; spreadsheet cells receive ints.
"""

from __future__ import annotations

import csv
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

from docx import Document as DocxDocument
from openpyxl.workbook import Workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from tieout.model import TieOutRun

TB_HEADERS = ["Account", "Name", "Lead Sheet", "Debit", "Credit"]
AJE_HEADERS = ["Entry", "Status", "Account", "Debit", "Credit", "Description"]

Cell = Decimal | str


@dataclass
class Block:
    """One rendered statement/note table (title, headers, mixed cells)."""

    title: str
    headers: list[str]
    rows: list[list[Cell]]


def format_money(value: Decimal) -> str:
    """Format a Decimal amount for DOCX/PDF display (negatives in parentheses)."""
    if value == Decimal("0"):
        return "0"
    formatted = f"{abs(value):,.0f}"
    return f"({formatted})" if value < 0 else formatted


def _plain(value: Decimal) -> str:
    """Plain (no commas) decimal string for CSV cells."""
    if value == value.to_integral_value():
        return str(int(value))
    return format(value.normalize(), "f")


def _figval(run: TieOutRun, figure_id: str) -> Decimal:
    fig = run.figure_by_id(figure_id)
    if fig is None:
        raise KeyError(f"missing figure {figure_id!r}")
    return fig.value


def _cell_text(cell: Cell) -> str:
    return format_money(cell) if isinstance(cell, Decimal) else cell


def _bs_lines(run: TieOutRun, py_only: bool) -> list[list[Cell]]:
    if py_only:
        rows: list[tuple[str, str]] = [
            ("Cash", "py_cash"),
            ("Accounts Receivable, net", "py_ar"),
            ("Inventory", "py_inv"),
            ("Property and Equipment, net", "py_ppe"),
            ("Total Assets", "py_tot_assets"),
            ("Accounts Payable", "py_ap"),
            ("Operating Lease Liabilities", "py_lease"),
            ("Long-Term Debt", "py_debt"),
            ("Total Liabilities", "py_tot_liab"),
            ("Common Stock", "py_cs"),
            ("Retained Earnings", "py_re"),
            ("Total Equity", "py_tot_eq"),
            ("Total Liabilities and Equity", "py_tot_le"),
        ]
        return [[label, _figval(run, fid)] for label, fid in rows]
    pairs: list[tuple[str, str, str]] = [
        ("Cash", "bs_cash_cy", "bs_cash_py"),
        ("Accounts Receivable, net", "bs_ar_cy", "bs_ar_py"),
        ("Inventory", "bs_inv_cy", "bs_inv_py"),
        ("Property and Equipment, net", "bs_ppe_cy", "bs_ppe_py"),
        ("Total Assets", "bs_tot_assets_cy", "bs_tot_assets_py"),
        ("Accounts Payable", "bs_ap_cy", "bs_ap_py"),
        ("Operating Lease Liabilities", "bs_lease_cy", "bs_lease_py"),
        ("Long-Term Debt", "bs_debt_cy", "bs_debt_py"),
        ("Total Liabilities", "bs_tot_liab_cy", "bs_tot_liab_py"),
        ("Common Stock", "bs_cs_cy", "bs_cs_py"),
        ("Retained Earnings", "bs_re_cy", "bs_re_py"),
        ("Total Equity", "bs_tot_eq_cy", "bs_tot_eq_py"),
        ("Total Liabilities and Equity", "bs_tot_le_cy", "bs_tot_le_py"),
    ]
    return [[label, _figval(run, cy), _figval(run, py)] for label, cy, py in pairs]


def _is_lines(run: TieOutRun) -> list[list[Cell]]:
    pairs: list[tuple[str, str, str]] = [
        ("Revenue", "is_rev_cy", "is_rev_py"),
        ("Cost of Goods Sold", "is_cogs_cy", "is_cogs_py"),
        ("Gross Profit", "is_gp_cy", "is_gp_py"),
        ("Operating Expenses", "is_opex_cy", "is_opex_py"),
        ("Depreciation Expense", "is_dep_cy", "is_dep_py"),
        ("Income Tax Expense", "is_tax_cy", "is_tax_py"),
        ("Net Income", "is_ni_cy", "is_ni_py"),
    ]
    return [[label, _figval(run, cy), _figval(run, py)] for label, cy, py in pairs]


def _eq_lines(run: TieOutRun) -> list[list[Cell]]:
    zero = Decimal("0")
    return [
        [
            "Beginning Balance",
            _figval(run, "eq_open_cs"),
            _figval(run, "eq_open_re"),
            _figval(run, "eq_open_tot"),
        ],
        ["Net Income", zero, _figval(run, "eq_ni_re"), _figval(run, "eq_ni_re")],
        ["Dividends", zero, _figval(run, "eq_div_re"), _figval(run, "eq_div_re")],
        [
            "Ending Balance",
            _figval(run, "eq_end_cs"),
            _figval(run, "eq_end_re"),
            _figval(run, "eq_end_tot"),
        ],
    ]


def _cf_lines(run: TieOutRun) -> list[list[Cell]]:
    pairs: list[tuple[str, str]] = [
        ("Net Income", "cf_ni"),
        ("Depreciation", "cf_dep"),
        ("Changes in Working Capital", "cf_wc"),
        ("Operating Cash Flow", "cf_ocf"),
        ("Capital Expenditures", "cf_capex"),
        ("Debt Draws / (Repayments), net", "cf_debt_net"),
        ("Dividends Paid", "cf_div"),
        ("Net Change in Cash", "cf_net_change"),
        ("Beginning Cash", "cf_beg_cash"),
        ("Ending Cash", "cf_end_cash"),
    ]
    return [[label, _figval(run, fid)] for label, fid in pairs]


def build_draft_blocks(run: TieOutRun) -> list[Block]:
    """Face statements + notes for the draft (current-year) FS document."""
    return [
        Block("Balance Sheet", ["Line Item", "2025", "2024"], _bs_lines(run, py_only=False)),
        Block("Income Statement", ["Line Item", "2025", "2024"], _is_lines(run)),
        Block(
            "Statement of Stockholders' Equity",
            ["Line Item", "Common Stock", "Retained Earnings", "Total Equity"],
            _eq_lines(run),
        ),
        Block("Statement of Cash Flows", ["Line Item", "2025"], _cf_lines(run)),
        Block(
            "Note 1 Receivables",
            ["Line Item", "Amount"],
            [
                ["Accounts Receivable, gross", _figval(run, "n1_gross_cy")],
                ["Less: Allowance for Doubtful Accounts", _figval(run, "n1_allow_close")],
                ["Accounts Receivable, net", _figval(run, "n1_net_cy")],
            ],
        ),
        Block(
            "Note 1 Allowance Roll-forward",
            ["Line Item", "Amount"],
            [
                ["Beginning Balance", _figval(run, "n1_allow_open")],
                ["Provision for Doubtful Accounts", _figval(run, "n1_prov")],
                ["Write-offs", _figval(run, "n1_wo")],
                ["Ending Balance", _figval(run, "n1_allow_close")],
            ],
        ),
        Block(
            "Note 2 PPE Roll-forward",
            ["Category", "Opening", "Additions", "Depreciation", "Closing"],
            [
                [
                    "Equipment (net)",
                    _figval(run, "n2_open"),
                    _figval(run, "n2_add"),
                    _figval(run, "n2_dep"),
                    _figval(run, "n2_close"),
                ]
            ],
        ),
        Block(
            "Note 3 Debt Roll-forward",
            ["Line Item", "Amount"],
            [
                ["Beginning Balance", _figval(run, "n3_open")],
                ["Draws", _figval(run, "n3_draw")],
                ["Repayments", _figval(run, "n3_repay")],
                ["Ending Balance", _figval(run, "n3_close")],
            ],
        ),
        Block(
            "Note 4 Leases",
            ["Line Item", "Amount"],
            [
                ["Operating Lease ROU Assets", _figval(run, "n4_rou_cy")],
                ["Operating Lease Liabilities", _figval(run, "n4_lease_cy")],
            ],
        ),
        Block(
            "Note 5 Revenue",
            ["Line Item", "Amount"],
            [["Total Revenue", _figval(run, "n5_rev_cy")]],
        ),
        Block(
            "Note 6 Income Taxes",
            ["Line Item", "Amount"],
            [["Income Tax Expense", _figval(run, "n6_tax_cy")]],
        ),
        Block(
            "Note 7 Equity",
            ["Line Item", "Amount"],
            [
                ["Common Stock", _figval(run, "n7_cs_cy")],
                ["Retained Earnings", _figval(run, "n7_re_cy")],
            ],
        ),
    ]


def build_py_blocks(run: TieOutRun) -> list[Block]:
    """Prior-year FS document (balance sheet as reported for 2024)."""
    return [Block("Balance Sheet", ["Line Item", "2024"], _bs_lines(run, py_only=True))]


def company_name(run: TieOutRun) -> str:
    doc = run.documents[0] if run.documents else None
    name = doc.metadata.get("company") if doc else None
    return str(name) if name else "Synthetic Company"


def _xlsx_cell(cell: Cell) -> Cell:
    if isinstance(cell, Decimal) and cell == cell.to_integral_value():
        return int(cell)
    return cell


def _write_xlsx(blocks: list[Block], title: str, path: Path, company: str) -> Path:
    wb = Workbook()
    for idx, block in enumerate(blocks):
        ws = wb.active if idx == 0 else wb.create_sheet()
        assert ws is not None
        ws.title = block.title[:31]
        ws.append([company])
        ws.append([title])
        ws.append(block.headers)
        for row in block.rows:
            ws.append([_xlsx_cell(c) for c in row])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _write_docx(blocks: list[Block], title: str, path: Path, company: str) -> Path:
    doc = DocxDocument()
    doc.add_heading(company, level=0)
    doc.add_paragraph(title)
    for block in blocks:
        doc.add_heading(block.title, level=1)
        table = doc.add_table(rows=1, cols=len(block.headers))
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        for j, header in enumerate(block.headers):
            hdr[j].text = header
        for row in block.rows:
            cells = table.add_row().cells
            for j, cell in enumerate(row):
                cells[j].text = _cell_text(cell)
        doc.add_paragraph("")
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    return path


def _write_pdf(blocks: list[Block], title: str, path: Path, company: str) -> Path:
    styles = getSampleStyleSheet()
    story: list[object] = [
        Paragraph(company, styles["Title"]),
        Paragraph(title, styles["Heading1"]),
    ]
    for block in blocks:
        story.append(Paragraph(block.title, styles["Heading2"]))
        data = [block.headers] + [[_cell_text(c) for c in row] for row in block.rows]
        table = Table(data, hAlign="LEFT")
        table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 9),
                ]
            )
        )
        story.append(table)
        story.append(Spacer(1, 12))
    path.parent.mkdir(parents=True, exist_ok=True)
    SimpleDocTemplate(str(path), pagesize=LETTER).build(story)  # type: ignore[arg-type]
    return path


def _tb_rows(run: TieOutRun) -> list[list[Cell]]:
    rows: list[list[Cell]] = []
    for acct in run.tb_accounts:
        debit = max(acct.balance, Decimal("0"))
        credit = max(-acct.balance, Decimal("0"))
        rows.append([acct.number, acct.name, acct.lead_sheet_ref or "", debit, credit])
    return rows


def _aje_rows(run: TieOutRun) -> list[list[Cell]]:
    rows: list[list[Cell]] = []
    for aje in run.ajes:
        for line in aje.lines:
            rows.append(
                [
                    aje.entry_number,
                    aje.status.value,
                    line.account_number,
                    line.debit,
                    line.credit,
                    line.description or aje.description,
                ]
            )
    return rows


def _write_flat_xlsx(headers: list[str], rows: list[list[Cell]], path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(headers)
    for row in rows:
        ws.append([_xlsx_cell(c) for c in row])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _write_csv(headers: list[str], rows: list[list[Cell]], path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        for row in rows:
            writer.writerow([_plain(c) if isinstance(c, Decimal) else c for c in row])
    return path


def render_variant_files(run: TieOutRun, out_dir: Path) -> dict[str, Path]:
    """Render all synthetic source files for one company/variant into out_dir."""
    out_dir.mkdir(parents=True, exist_ok=True)
    company = company_name(run)
    unit_banner = run.settings.unit.display_label
    draft_title = f"Draft Financial Statements ({unit_banner})"
    py_title = f"Prior Year Financial Statements ({unit_banner})"
    draft_blocks = build_draft_blocks(run)
    py_blocks = build_py_blocks(run)
    written: dict[str, Path] = {
        "draft_fs.xlsx": _write_xlsx(draft_blocks, draft_title, out_dir / "draft_fs.xlsx", company),
        "draft_fs.docx": _write_docx(draft_blocks, draft_title, out_dir / "draft_fs.docx", company),
        "draft_fs.pdf": _write_pdf(draft_blocks, draft_title, out_dir / "draft_fs.pdf", company),
        "py_fs.xlsx": _write_xlsx(py_blocks, py_title, out_dir / "py_fs.xlsx", company),
        "py_fs.docx": _write_docx(py_blocks, py_title, out_dir / "py_fs.docx", company),
        "py_fs.pdf": _write_pdf(py_blocks, py_title, out_dir / "py_fs.pdf", company),
        "trial_balance.xlsx": _write_flat_xlsx(
            TB_HEADERS, _tb_rows(run), out_dir / "trial_balance.xlsx"
        ),
        "trial_balance.csv": _write_csv(TB_HEADERS, _tb_rows(run), out_dir / "trial_balance.csv"),
        "ajes.xlsx": _write_flat_xlsx(AJE_HEADERS, _aje_rows(run), out_dir / "ajes.xlsx"),
        "ajes.csv": _write_csv(AJE_HEADERS, _aje_rows(run), out_dir / "ajes.csv"),
    }
    return written
