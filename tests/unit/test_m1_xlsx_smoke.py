"""M1 milestone test: hand-made synthetic company in XLSX with hand-supplied mappings.

Proves the tie engine executes all 13 checks cleanly on real XLSX fixtures:
- Clean company: 0 exceptions, 100% pass.
- Mutated company with planted errors: catches every planted error, classifies rounding
  difference separately from exceptions, and reports zero false exceptions.
"""

from __future__ import annotations

import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest
from openpyxl.worksheet.formula import ArrayFormula

from tieout.engine import run_tie_engine
from tieout.ingest import ingest_trial_balance, ingest_xlsx_fs
from tieout.model import (
    AJE,
    AJELine,
    AJEStatus,
    CheckStatus,
    CheckType,
    ColumnPeriod,
    Document,
    DocumentKind,
    Figure,
    FileFormat,
    Mapping,
    MappingRelation,
    Note,
    PresentationUnit,
    RunSettings,
    SourceLocation,
    Statement,
    StatementType,
    TBAccount,
    TieOutRun,
)


def _create_mini_company_xlsx(
    tmp_path: Path, overrides: dict[str, int] | None = None
) -> dict[str, Path]:
    """Create a complete, balanced private company in XLSX (Draft FS, PY FS, TB, AJEs)."""
    ov = overrides or {}

    # --- Draft FS (XLSX) ---
    draft_wb = openpyxl.Workbook()

    # Sheet 1: Balance Sheet
    bs = draft_wb.active
    assert bs is not None
    bs.title = "Balance Sheet"
    bs.append(["Line Item", "2025", "2024"])
    bs.append(["Cash", ov.get("bs_cash_cy", 125000), ov.get("bs_cash_py", 90000)])
    bs.append(["Accounts Receivable", ov.get("bs_ar_cy", 85000), ov.get("bs_ar_py", 70000)])
    bs.append(
        ["Property and Equipment, net", ov.get("bs_ppe_cy", 320000), ov.get("bs_ppe_py", 300000)]
    )
    bs.append(
        ["Total Assets", ov.get("bs_tot_assets_cy", 530000), ov.get("bs_tot_assets_py", 460000)]
    )
    bs.append(["Accounts Payable", ov.get("bs_ap_cy", 60000), ov.get("bs_ap_py", 50000)])
    bs.append(["Long-Term Debt", ov.get("bs_debt_cy", 150000), ov.get("bs_debt_py", 160000)])
    bs.append(
        ["Total Liabilities", ov.get("bs_tot_liab_cy", 210000), ov.get("bs_tot_liab_py", 210000)]
    )
    bs.append(["Common Stock", ov.get("bs_cs_cy", 100000), ov.get("bs_cs_py", 100000)])
    bs.append(["Retained Earnings", ov.get("bs_re_cy", 220000), ov.get("bs_re_py", 150000)])
    bs.append(["Total Equity", ov.get("bs_tot_eq_cy", 320000), ov.get("bs_tot_eq_py", 250000)])
    bs.append(
        [
            "Total Liabilities and Equity",
            ov.get("bs_tot_le_cy", 530000),
            ov.get("bs_tot_le_py", 460000),
        ]
    )

    # Sheet 2: Income Statement
    inc = draft_wb.create_sheet("Income Statement")
    inc.append(["Line Item", "2025", "2024"])
    inc.append(["Revenue", ov.get("is_rev_cy", 600000), ov.get("is_rev_py", 520000)])
    inc.append(["Cost of Goods Sold", ov.get("is_cogs_cy", 350000), ov.get("is_cogs_py", 310000)])
    inc.append(["Gross Profit", ov.get("is_gp_cy", 250000), ov.get("is_gp_py", 210000)])
    inc.append(["Operating Expenses", ov.get("is_opex_cy", 120000), ov.get("is_opex_py", 110000)])
    inc.append(["Depreciation Expense", ov.get("is_dep_cy", 40000), ov.get("is_dep_py", 35000)])
    inc.append(["Net Income", ov.get("is_ni_cy", 90000), ov.get("is_ni_py", 65000)])

    # Sheet 3: Equity Statement
    eq = draft_wb.create_sheet("Equity Statement")
    eq.append(["Line Item", "Common Stock", "Retained Earnings", "Total Equity"])
    eq.append(["Beginning Balance", 100000, 150000, 250000])
    eq.append(["Net Income", 0, ov.get("eq_ni", 90000), ov.get("eq_ni_tot", 90000)])
    eq.append(["Dividends", 0, -20000, -20000])
    eq.append(["Ending Balance", 100000, 220000, ov.get("eq_end_tot", 320000)])

    # Sheet 4: Cash Flow
    cf = draft_wb.create_sheet("Cash Flow")
    cf.append(["Line Item", "2025"])
    cf.append(["Net Income", ov.get("cf_ni", 90000)])
    cf.append(["Depreciation", ov.get("cf_dep", 40000)])
    cf.append(["Working Capital Change", -5000])
    cf.append(["Operating Cash Flow", 125000])
    cf.append(["Capital Expenditures", -60000])
    cf.append(["Debt Repayment", -10000])
    cf.append(["Dividends Paid", -20000])
    cf.append(["Net Change in Cash", 35000])
    cf.append(["Beginning Cash", 90000])
    cf.append(["Ending Cash", ov.get("cf_end_cash", 125000)])

    # Sheet 5: Note 4 PPE Roll-forward
    n4 = draft_wb.create_sheet("Note 4 PPE")
    n4.append(["Category", "Opening", "Additions", "Depreciation", "Closing"])
    n4.append(
        [
            "Equipment (net)",
            ov.get("n4_open", 300000),
            60000,
            ov.get("n4_dep", -40000),
            ov.get("n4_close", 320000),
        ]
    )

    draft_path = tmp_path / "draft_fs.xlsx"
    draft_wb.save(draft_path)

    # --- PY FS (XLSX) ---
    py_wb = openpyxl.Workbook()
    py_bs = py_wb.active
    assert py_bs is not None
    py_bs.title = "Balance Sheet"
    py_bs.append(["Line Item", "2024"])
    py_bs.append(["Cash", 90000])
    py_bs.append(["Accounts Receivable", 70000])
    py_bs.append(["Property and Equipment, net", 300000])
    py_bs.append(["Total Assets", 460000])
    py_path = tmp_path / "py_fs.xlsx"
    py_wb.save(py_path)

    # --- TB (XLSX) ---
    tb_wb = openpyxl.Workbook()
    tb_ws = tb_wb.active
    assert tb_ws is not None
    tb_ws.title = "Trial Balance"
    tb_ws.append(["Account", "Name", "Lead Sheet", "Debit", "Credit"])
    # Pre-AJE TB (Cash is 120,000 before AJE-01 adds 5,000 to Cash and -5,000 to AR)
    tb_rows = [
        ("1010", "Cash", "LS-A", 120000, 0),
        ("1200", "Accounts Receivable", "LS-B", 90000, 0),
        ("1500", "Property and Equipment, net", "LS-E", 320000, 0),
        ("2010", "Accounts Payable", "LS-L", 0, 60000),
        ("2500", "Long-Term Debt", "LS-N", 0, 150000),
        ("3010", "Common Stock", "LS-Q", 0, 100000),
        ("3200", "Retained Earnings (Opening less Div)", "LS-Q", 0, 130000),
        ("4000", "Revenue", "LS-R", 0, 600000),
        ("5000", "Cost of Goods Sold", "LS-C", 350000, 0),
        ("6100", "Operating Expenses", "LS-X", 120000, 0),
        ("6200", "Depreciation Expense", "LS-D", 40000, 0),
    ]
    for row in tb_rows:
        tb_ws.append(list(row))
    tb_path = tmp_path / "tb.xlsx"
    tb_wb.save(tb_path)

    # --- AJEs (XLSX) ---
    aje_wb = openpyxl.Workbook()
    aje_ws = aje_wb.active
    assert aje_ws is not None
    aje_ws.title = "AJEs"
    aje_ws.append(["Entry", "Status", "Account", "Debit", "Credit", "Description"])
    aje_ws.append(["AJE-01", "posted", "1010", 5000, 0, "Wire received Dec 31"])
    aje_ws.append(["AJE-01", "posted", "1200", 0, 5000, "Wire received Dec 31"])
    aje_ws.append(["PAJE-01", "proposed", "6100", 15000, 0, "Unposted bonus accrual"])
    aje_ws.append(["PAJE-01", "proposed", "2010", 0, 15000, "Unposted bonus accrual"])
    aje_path = tmp_path / "ajes.xlsx"
    aje_wb.save(aje_path)

    return {"draft": draft_path, "py": py_path, "tb": tb_path, "aje": aje_path}


def _load_mini_company_to_run(paths: dict[str, Path]) -> TieOutRun:
    """Minimal M1 XLSX loader with hand-supplied mappings (full ingestion comes in M3)."""
    draft_wb = openpyxl.load_workbook(paths["draft"], data_only=True)
    py_wb = openpyxl.load_workbook(paths["py"], data_only=True)
    tb_wb = openpyxl.load_workbook(paths["tb"], data_only=True)
    aje_wb = openpyxl.load_workbook(paths["aje"], data_only=True)

    figures: list[Figure] = []

    def add_cell(
        fid: str,
        wb: openpyxl.Workbook,
        sheet: str,
        cell: str,
        label: str,
        *,
        col: ColumnPeriod = ColumnPeriod.CY,
        parent: str = "",
        doc_id: str = "doc_draft",
        fname: str = "draft_fs.xlsx",
    ) -> None:
        val = wb[sheet][cell].value
        assert val is not None
        figures.append(
            Figure(
                id=fid,
                value=Decimal(str(val)),
                raw_text=str(val),
                column=col,
                column_header="2025" if col is ColumnPeriod.CY else "2024",
                label=label,
                statement_or_note_id=parent,
                source_location=SourceLocation(
                    document_id=doc_id, file_name=fname, sheet=sheet, cell=cell
                ),
            )
        )

    # Draft BS
    add_cell("bs_cash_cy", draft_wb, "Balance Sheet", "B2", "Cash", parent="stmt_bs")
    add_cell("bs_ar_cy", draft_wb, "Balance Sheet", "B3", "Accounts Receivable", parent="stmt_bs")
    add_cell("bs_ppe_cy", draft_wb, "Balance Sheet", "B4", "PPE, net", parent="stmt_bs")
    add_cell("bs_tot_assets_cy", draft_wb, "Balance Sheet", "B5", "Total Assets", parent="stmt_bs")
    add_cell("bs_ap_cy", draft_wb, "Balance Sheet", "B6", "Accounts Payable", parent="stmt_bs")
    add_cell("bs_debt_cy", draft_wb, "Balance Sheet", "B7", "Long-Term Debt", parent="stmt_bs")
    add_cell(
        "bs_tot_liab_cy", draft_wb, "Balance Sheet", "B8", "Total Liabilities", parent="stmt_bs"
    )
    add_cell("bs_cs_cy", draft_wb, "Balance Sheet", "B9", "Common Stock", parent="stmt_bs")
    add_cell("bs_re_cy", draft_wb, "Balance Sheet", "B10", "Retained Earnings", parent="stmt_bs")
    add_cell("bs_tot_eq_cy", draft_wb, "Balance Sheet", "B11", "Total Equity", parent="stmt_bs")
    add_cell("bs_tot_le_cy", draft_wb, "Balance Sheet", "B12", "Total L&E", parent="stmt_bs")
    add_cell(
        "bs_cash_py",
        draft_wb,
        "Balance Sheet",
        "C2",
        "Cash (PY)",
        col=ColumnPeriod.PY,
        parent="stmt_bs",
    )
    add_cell(
        "bs_ar_py",
        draft_wb,
        "Balance Sheet",
        "C3",
        "AR (PY)",
        col=ColumnPeriod.PY,
        parent="stmt_bs",
    )
    add_cell(
        "bs_ppe_py",
        draft_wb,
        "Balance Sheet",
        "C4",
        "PPE (PY)",
        col=ColumnPeriod.PY,
        parent="stmt_bs",
    )
    add_cell(
        "bs_tot_assets_py",
        draft_wb,
        "Balance Sheet",
        "C5",
        "Total Assets (PY)",
        col=ColumnPeriod.PY,
        parent="stmt_bs",
    )
    add_cell(
        "bs_re_py",
        draft_wb,
        "Balance Sheet",
        "C10",
        "RE (PY)",
        col=ColumnPeriod.PY,
        parent="stmt_bs",
    )

    # Draft IS
    add_cell("is_rev_cy", draft_wb, "Income Statement", "B2", "Revenue", parent="stmt_is")
    add_cell("is_cogs_cy", draft_wb, "Income Statement", "B3", "COGS", parent="stmt_is")
    add_cell("is_gp_cy", draft_wb, "Income Statement", "B4", "Gross Profit", parent="stmt_is")
    add_cell("is_opex_cy", draft_wb, "Income Statement", "B5", "OpEx", parent="stmt_is")
    add_cell("is_dep_cy", draft_wb, "Income Statement", "B6", "Depreciation", parent="stmt_is")
    add_cell("is_ni_cy", draft_wb, "Income Statement", "B7", "Net Income", parent="stmt_is")

    # Draft Equity
    add_cell("eq_open_cs", draft_wb, "Equity Statement", "B2", "Open CS", parent="stmt_eq")
    add_cell("eq_open_re", draft_wb, "Equity Statement", "C2", "Open RE", parent="stmt_eq")
    add_cell("eq_open_tot", draft_wb, "Equity Statement", "D2", "Open Equity", parent="stmt_eq")
    add_cell("eq_ni_re", draft_wb, "Equity Statement", "C3", "Net Income (Eq)", parent="stmt_eq")
    add_cell("eq_div_re", draft_wb, "Equity Statement", "C4", "Dividends", parent="stmt_eq")
    add_cell("eq_end_cs", draft_wb, "Equity Statement", "B5", "End CS", parent="stmt_eq")
    add_cell("eq_end_re", draft_wb, "Equity Statement", "C5", "End RE", parent="stmt_eq")
    add_cell("eq_end_tot", draft_wb, "Equity Statement", "D5", "End Equity", parent="stmt_eq")

    # Draft CF
    add_cell("cf_ni", draft_wb, "Cash Flow", "B2", "Net Income (CF)", parent="stmt_cf")
    add_cell("cf_dep", draft_wb, "Cash Flow", "B3", "Depreciation (CF)", parent="stmt_cf")
    add_cell("cf_beg_cash", draft_wb, "Cash Flow", "B10", "Beginning Cash", parent="stmt_cf")
    add_cell("cf_end_cash", draft_wb, "Cash Flow", "B11", "Ending Cash", parent="stmt_cf")

    # Draft Note 4 PPE
    add_cell("n4_open", draft_wb, "Note 4 PPE", "B2", "PPE Opening", parent="note_4")
    add_cell("n4_add", draft_wb, "Note 4 PPE", "C2", "PPE Additions", parent="note_4")
    add_cell("n4_dep", draft_wb, "Note 4 PPE", "D2", "PPE Depreciation", parent="note_4")
    add_cell("n4_close", draft_wb, "Note 4 PPE", "E2", "PPE Closing", parent="note_4")

    # PY FS
    add_cell(
        "py_cash", py_wb, "Balance Sheet", "B2", "Cash (PY FS)", doc_id="doc_py", fname="py_fs.xlsx"
    )
    add_cell(
        "py_ar", py_wb, "Balance Sheet", "B3", "AR (PY FS)", doc_id="doc_py", fname="py_fs.xlsx"
    )
    add_cell(
        "py_ppe", py_wb, "Balance Sheet", "B4", "PPE (PY FS)", doc_id="doc_py", fname="py_fs.xlsx"
    )

    # TB
    tb_accounts: list[TBAccount] = []
    tb_ws = tb_wb["Trial Balance"]
    for idx, row in enumerate(tb_ws.iter_rows(min_row=2, values_only=True), start=2):
        acct_no, name, ls, dr, cr = row
        dr_dec = Decimal(str(dr or 0))
        cr_dec = Decimal(str(cr or 0))
        tb_accounts.append(
            TBAccount(
                id=f"tb_{acct_no}",
                number=str(acct_no),
                name=str(name),
                balance=dr_dec - cr_dec,
                debit=dr_dec,
                credit=cr_dec,
                lead_sheet_ref=str(ls),
                source_location=SourceLocation(
                    document_id="doc_tb", file_name="tb.xlsx", sheet="Trial Balance", cell=f"A{idx}"
                ),
            )
        )

    # AJEs
    aje_map: dict[str, AJE] = {}
    aje_ws = aje_wb["AJEs"]
    for row in aje_ws.iter_rows(min_row=2, values_only=True):
        entry, status_s, acct_no, dr, cr, desc = row
        entry_s = str(entry)
        if entry_s not in aje_map:
            aje_map[entry_s] = AJE(
                id=f"aje_{entry_s}",
                entry_number=entry_s,
                description=str(desc or ""),
                status=AJEStatus(str(status_s).lower()),
            )
        aje_map[entry_s].lines.append(
            AJELine(
                account_number=str(acct_no),
                debit=Decimal(str(dr or 0)),
                credit=Decimal(str(cr or 0)),
                description=str(desc or ""),
            )
        )

    mappings = [
        # 1. Footing
        Mapping(
            id="m_foot_assets",
            from_ids=["bs_cash_cy", "bs_ar_cy", "bs_ppe_cy"],
            to_ids=["bs_tot_assets_cy"],
            relation=MappingRelation.FOOTING,
            confidence=1.0,
        ),
        Mapping(
            id="m_foot_liab",
            from_ids=["bs_ap_cy", "bs_debt_cy"],
            to_ids=["bs_tot_liab_cy"],
            relation=MappingRelation.FOOTING,
            confidence=1.0,
        ),
        Mapping(
            id="m_foot_eq",
            from_ids=["bs_cs_cy", "bs_re_cy"],
            to_ids=["bs_tot_eq_cy"],
            relation=MappingRelation.FOOTING,
            confidence=1.0,
        ),
        Mapping(
            id="m_foot_le",
            from_ids=["bs_tot_liab_cy", "bs_tot_eq_cy"],
            to_ids=["bs_tot_le_cy"],
            relation=MappingRelation.FOOTING,
            confidence=1.0,
        ),
        Mapping(
            id="m_foot_gp",
            from_ids=["is_rev_cy", "is_cogs_cy"],
            to_ids=["is_gp_cy"],
            relation=MappingRelation.FOOTING,
            confidence=1.0,
            signs={"is_cogs_cy": -1},
        ),
        Mapping(
            id="m_foot_ni",
            from_ids=["is_gp_cy", "is_opex_cy", "is_dep_cy"],
            to_ids=["is_ni_cy"],
            relation=MappingRelation.FOOTING,
            confidence=1.0,
            signs={"is_opex_cy": -1, "is_dep_cy": -1},
        ),
        # 2. Cross-cast
        Mapping(
            id="m_cc_eq_end",
            from_ids=["eq_end_cs", "eq_end_re"],
            to_ids=["eq_end_tot"],
            relation=MappingRelation.CROSS_CAST,
            confidence=1.0,
        ),
        # 3. Note to face
        Mapping(
            id="m_n4_face",
            from_ids=["n4_close"],
            to_ids=["bs_ppe_cy"],
            relation=MappingRelation.NOTE_TO_FACE,
            confidence=1.0,
        ),
        # 4. FS to TB + posted AJEs
        Mapping(
            id="m_tb_cash",
            from_ids=["bs_cash_cy"],
            to_ids=["tb_1010"],
            relation=MappingRelation.FS_TO_TB,
            confidence=1.0,
        ),
        Mapping(
            id="m_tb_ar",
            from_ids=["bs_ar_cy"],
            to_ids=["tb_1200"],
            relation=MappingRelation.FS_TO_TB,
            confidence=1.0,
        ),
        Mapping(
            id="m_tb_ppe",
            from_ids=["bs_ppe_cy"],
            to_ids=["tb_1500"],
            relation=MappingRelation.FS_TO_TB,
            confidence=1.0,
        ),
        Mapping(
            id="m_tb_ap",
            from_ids=["bs_ap_cy"],
            to_ids=["tb_2010"],
            relation=MappingRelation.FS_TO_TB,
            confidence=1.0,
            metadata={"credit_normal": True},
        ),
        Mapping(
            id="m_tb_rev",
            from_ids=["is_rev_cy"],
            to_ids=["tb_4000"],
            relation=MappingRelation.FS_TO_TB,
            confidence=1.0,
            metadata={"credit_normal": True},
        ),
        # 6. PY comparatives
        Mapping(
            id="m_py_cash",
            from_ids=["bs_cash_py"],
            to_ids=["py_cash"],
            relation=MappingRelation.PY_COMPARATIVE,
            confidence=1.0,
        ),
        Mapping(
            id="m_py_ar",
            from_ids=["bs_ar_py"],
            to_ids=["py_ar"],
            relation=MappingRelation.PY_COMPARATIVE,
            confidence=1.0,
        ),
        Mapping(
            id="m_py_ppe",
            from_ids=["bs_ppe_py"],
            to_ids=["py_ppe"],
            relation=MappingRelation.PY_COMPARATIVE,
            confidence=1.0,
        ),
        # 7. Balance sheet equation
        Mapping(
            id="m_bs_bal",
            from_ids=["bs_tot_assets_cy"],
            to_ids=["bs_tot_le_cy"],
            relation=MappingRelation.BALANCE_SHEET_EQUATION,
            confidence=1.0,
        ),
        # 8. Net income agreement
        Mapping(
            id="m_ni",
            from_ids=["is_ni_cy"],
            to_ids=["eq_ni_re", "cf_ni"],
            relation=MappingRelation.NET_INCOME_AGREEMENT,
            confidence=1.0,
        ),
        # 9. Cash agreement
        Mapping(
            id="m_cash_end",
            from_ids=["cf_end_cash"],
            to_ids=["bs_cash_cy"],
            relation=MappingRelation.CASH_AGREEMENT,
            confidence=1.0,
            metadata={"subtype": "ending_cash"},
        ),
        Mapping(
            id="m_cash_beg",
            from_ids=["cf_beg_cash"],
            to_ids=["bs_cash_py"],
            relation=MappingRelation.CASH_AGREEMENT,
            confidence=1.0,
            metadata={"subtype": "beginning_cash"},
        ),
        # 10. Roll-forward (PPE)
        Mapping(
            id="m_rf_ppe",
            from_ids=["n4_open", "n4_add", "n4_dep"],
            to_ids=["n4_close"],
            relation=MappingRelation.ROLLFORWARD,
            confidence=1.0,
            metadata={"py_closing_id": "py_ppe", "subject": "PPE"},
        ),
        # 11. Depreciation agreement
        Mapping(
            id="m_dep",
            from_ids=["n4_dep"],
            to_ids=["cf_dep", "is_dep_cy"],
            relation=MappingRelation.DEPRECIATION_AGREEMENT,
            confidence=1.0,
            signs={"n4_dep": -1},
        ),
        # 12. Retained earnings
        Mapping(
            id="m_re",
            from_ids=["eq_open_re", "eq_ni_re", "eq_div_re"],
            to_ids=["eq_end_re"],
            relation=MappingRelation.RETAINED_EARNINGS,
            confidence=1.0,
        ),
        # 13. Same as (ending equity on Equity Statement == Balance Sheet Total Equity)
        Mapping(
            id="m_sa_eq",
            from_ids=["eq_end_tot"],
            to_ids=["bs_tot_eq_cy"],
            relation=MappingRelation.SAME_AS,
            confidence=1.0,
        ),
    ]

    return TieOutRun(
        run_id="m1_smoke",
        settings=RunSettings(
            reporting_date="2025-12-31",
            py_date="2024-12-31",
            unit=PresentationUnit.DOLLARS,
            tolerance=Decimal("1"),
        ),
        documents=[
            Document(
                id="doc_draft",
                kind=DocumentKind.DRAFT_FS,
                file_name="draft_fs.xlsx",
                file_path=str(paths["draft"]),
                file_format=FileFormat.XLSX,
                sha256="a" * 64,
            ),
            Document(
                id="doc_py",
                kind=DocumentKind.PY_FS,
                file_name="py_fs.xlsx",
                file_path=str(paths["py"]),
                file_format=FileFormat.XLSX,
                sha256="b" * 64,
            ),
            Document(
                id="doc_tb",
                kind=DocumentKind.TRIAL_BALANCE,
                file_name="tb.xlsx",
                file_path=str(paths["tb"]),
                file_format=FileFormat.XLSX,
                sha256="c" * 64,
            ),
            Document(
                id="doc_aje",
                kind=DocumentKind.AJE,
                file_name="ajes.xlsx",
                file_path=str(paths["aje"]),
                file_format=FileFormat.XLSX,
                sha256="d" * 64,
            ),
        ],
        statements=[
            Statement(
                id="stmt_bs",
                document_id="doc_draft",
                statement_type=StatementType.BALANCE_SHEET,
                title="Balance Sheet",
            ),
            Statement(
                id="stmt_is",
                document_id="doc_draft",
                statement_type=StatementType.INCOME_STATEMENT,
                title="Income Statement",
            ),
            Statement(
                id="stmt_eq",
                document_id="doc_draft",
                statement_type=StatementType.EQUITY,
                title="Equity Statement",
            ),
            Statement(
                id="stmt_cf",
                document_id="doc_draft",
                statement_type=StatementType.CASH_FLOW,
                title="Cash Flow",
            ),
        ],
        notes=[
            Note(id="note_4", document_id="doc_draft", number="4", title="Property and Equipment"),
        ],
        figures=figures,
        tb_accounts=tb_accounts,
        ajes=list(aje_map.values()),
        mappings=mappings,
    )


def test_m1_clean_xlsx_company_zero_exceptions(tmp_path: Path) -> None:
    paths = _create_mini_company_xlsx(tmp_path)
    run = _load_mini_company_to_run(paths)
    checks = run_tie_engine(run)

    assert len(checks) >= 25
    exceptions = [c for c in checks if c.status is CheckStatus.EXCEPTION]
    not_perf = [c for c in checks if c.status is CheckStatus.NOT_PERFORMED]
    assert exceptions == []
    assert not_perf == []
    assert all(c.status is CheckStatus.PASS for c in checks)


def test_m1_planted_errors_and_rounding_all_caught(tmp_path: Path) -> None:
    paths = _create_mini_company_xlsx(
        tmp_path,
        overrides={
            "bs_tot_assets_cy": 531000,  # Footing error + BS balance error
            "eq_end_tot": 325000,  # Cross-cast error + same_as error
            "n4_close": 318000,  # Note-to-face error + Roll-forward movements error
            "n4_open": 295000,  # Roll-forward opening != PY closing
            "bs_ar_cy": 90000,  # Missed AJE-01 on AR (should be 85,000)
            "bs_ar_py": 72500,  # PY comparative error
            "cf_ni": 88000,  # Net income error on CF
            "cf_dep": 42000,  # Depreciation error on CF
            "is_gp_cy": 250001,  # Rounding-only difference ($1 <= tolerance $1)
        },
    )
    run = _load_mini_company_to_run(paths)
    checks = run_tie_engine(run)

    exc_types = {c.check_type for c in checks if c.status is CheckStatus.EXCEPTION}
    rounding = [c for c in checks if c.status is CheckStatus.PASS_ROUNDING]

    assert CheckType.FOOTING in exc_types
    assert CheckType.CROSS_CAST in exc_types
    assert CheckType.NOTE_TO_FACE in exc_types
    assert CheckType.FS_TO_TB in exc_types
    assert CheckType.PY_COMPARATIVE in exc_types
    assert CheckType.BALANCE_SHEET_BALANCE in exc_types
    assert CheckType.NET_INCOME_AGREEMENT in exc_types
    assert CheckType.DEPRECIATION_AGREEMENT in exc_types
    assert CheckType.ROLLFORWARD in exc_types
    assert CheckType.SAME_AS in exc_types

    # Gross Profit $1 diff MUST be rounding, NOT an exception
    assert any(c.mapping_id == "m_foot_gp" for c in rounding)
    assert not any(
        c.mapping_id == "m_foot_gp" and c.status is CheckStatus.EXCEPTION for c in checks
    )


def _save_minimal_balance_sheet(path: Path, *, value: object = 100) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Balance Sheet"
    ws.append(["Line Item", "2025"])
    ws.append(["Cash", value])
    wb.save(path)
    wb.close()


def test_ingest_xlsx_single_xml_scan_single_load_and_closes_workbooks(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from types import SimpleNamespace

    import tieout.ingest.xlsx_ingest as xlsx_ingest_mod

    fs_path = tmp_path / "single_scan_fs.xlsx"
    _save_minimal_balance_sheet(fs_path)

    real_zip_cls = zipfile.ZipFile
    zip_opens = 0

    def counting_zipfile(*args: object, **kwargs: object) -> zipfile.ZipFile:
        nonlocal zip_opens
        zip_opens += 1
        return real_zip_cls(*args, **kwargs)  # type: ignore[arg-type]

    real_load = openpyxl.load_workbook
    data_only_opens = 0
    all_opens = 0
    live_ids: list[int] = []
    closed_ids: list[int] = []

    def tracking_load_workbook(*args: object, **kwargs: object) -> openpyxl.Workbook:
        nonlocal data_only_opens, all_opens
        all_opens += 1
        if kwargs.get("data_only") is True:
            data_only_opens += 1
        loaded = real_load(*args, **kwargs)  # type: ignore[arg-type]
        live_ids.append(id(loaded))
        real_close = loaded.close

        def tracking_close() -> None:
            closed_ids.append(id(loaded))
            real_close()

        loaded.close = tracking_close  # type: ignore[method-assign]
        return loaded

    monkeypatch.setattr(xlsx_ingest_mod, "zipfile", SimpleNamespace(ZipFile=counting_zipfile))
    monkeypatch.setattr(xlsx_ingest_mod.openpyxl, "load_workbook", tracking_load_workbook)

    bundle, _pdf = ingest_xlsx_fs(fs_path)

    assert len(bundle.figures) == 1
    assert bundle.figures[0].value == Decimal("100")
    assert zip_opens == 1
    assert data_only_opens == 1
    assert all_opens == 2
    assert sorted(closed_ids) == sorted(live_ids)

    # Trial balance path also scans XML once, loads data_only once, and closes each workbook.
    tb_path = tmp_path / "single_scan_tb.xlsx"
    tb_wb = openpyxl.Workbook()
    tb_ws = tb_wb.active
    assert tb_ws is not None
    tb_ws.title = "Trial Balance"
    tb_ws.append(["Account", "Name", "Debit", "Credit"])
    tb_ws.append(["1010", "Cash", 100, 0])
    tb_wb.save(tb_path)
    tb_wb.close()

    zip_opens = 0
    data_only_opens = 0
    all_opens = 0
    live_ids.clear()
    closed_ids.clear()

    _doc, accounts = ingest_trial_balance(tb_path)
    assert len(accounts) == 1
    assert zip_opens == 1
    assert data_only_opens == 1
    assert all_opens == 2
    assert sorted(closed_ids) == sorted(live_ids)


def test_ingest_xlsx_preserves_exact_xml_numeric_precision_and_formula_checks(
    tmp_path: Path,
) -> None:
    raw_path = tmp_path / "exact_raw.xlsx"
    _save_minimal_balance_sheet(raw_path, value=1)

    exact_path = tmp_path / "exact.xlsx"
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

    # Regular uncached formula is rejected.
    formula_path = tmp_path / "formula.xlsx"
    _save_minimal_balance_sheet(formula_path, value="=100+200")
    with pytest.raises(ValueError, match="Uncached Excel formula"):
        ingest_xlsx_fs(formula_path)

    # Uncached array formula is rejected.
    array_path = tmp_path / "array.xlsx"
    array_wb = openpyxl.Workbook()
    array_ws = array_wb.active
    assert array_ws is not None
    array_ws.title = "Balance Sheet"
    array_ws.append(["Line Item", "2025"])
    array_ws["A2"] = "Cash"
    array_ws["B2"] = ArrayFormula("B2:B2", "=SUM(100,200)")
    array_wb.save(array_path)
    array_wb.close()
    with pytest.raises(ValueError, match="Uncached Excel formula"):
        ingest_xlsx_fs(array_path)

    # Cached empty-string formula (<c t="str"><f>...</f><v/></c>) is accepted.
    cached_raw = tmp_path / "cached_raw.xlsx"
    cached_wb = openpyxl.Workbook()
    cached_ws = cached_wb.active
    assert cached_ws is not None
    cached_ws.title = "Balance Sheet"
    cached_ws.append(["Line Item", "2025"])
    cached_ws.append(["Cash", 100])
    cached_ws.append(["Note", "x"])
    cached_wb.save(cached_raw)
    cached_wb.close()

    cached_path = tmp_path / "cached.xlsx"
    with zipfile.ZipFile(cached_raw, "r") as zin, zipfile.ZipFile(cached_path, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml_s = data.decode("utf-8").replace(
                    '<c r="B3" t="inlineStr"><is><t>x</t></is></c>',
                    '<c r="B3" t="str"><f>IF(TRUE,"","")</f><v/></c>',
                )
                data = xml_s.encode("utf-8")
            zout.writestr(item, data)

    cached_bundle, _pdf = ingest_xlsx_fs(cached_path)
    assert len(cached_bundle.figures) == 1
    assert cached_bundle.figures[0].value == Decimal("100")
