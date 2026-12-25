"""Deterministic synthetic-company generator for the tieout M2 harness.

Builds three US GAAP private companies (clean + planted_errors variants),
renders source files via synthetic_renderers, and writes canonical_run.json
(valid TieOutRun) plus expected_exceptions.json answer keys per variant.
All money is Decimal; spec amounts are integer presentation units.
"""

from __future__ import annotations

import argparse
import hashlib
import json
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

from synthetic_renderers import render_variant_files
from tieout.model import (
    AJE,
    AJELine,
    AJEStatus,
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

VARIANTS = ("clean", "planted_errors")

_SHEETS = {
    "stmt_bs": "Balance Sheet",
    "stmt_is": "Income Statement",
    "stmt_eq": "Equity Statement",
    "stmt_cf": "Cash Flow",
    "note_1": "Note 1 Receivables",
    "note_2": "Note 2 PPE",
    "note_3": "Note 3 Debt",
    "note_4": "Note 4 Leases",
    "note_5": "Note 5 Revenue",
    "note_6": "Note 6 Income Taxes",
    "note_7": "Note 7 Equity",
    "stmt_py_bs": "Balance Sheet",
}

_LABELS: dict[str, str] = {
    "bs_cash_cy": "Cash",
    "bs_ar_cy": "Accounts Receivable, net",
    "bs_inv_cy": "Inventory",
    "bs_ppe_cy": "Property and Equipment, net",
    "bs_tot_assets_cy": "Total Assets",
    "bs_ap_cy": "Accounts Payable",
    "bs_lease_cy": "Operating Lease Liabilities",
    "bs_debt_cy": "Long-Term Debt",
    "bs_tot_liab_cy": "Total Liabilities",
    "bs_cs_cy": "Common Stock",
    "bs_re_cy": "Retained Earnings",
    "bs_tot_eq_cy": "Total Equity",
    "bs_tot_le_cy": "Total Liabilities and Equity",
    "is_rev_cy": "Revenue",
    "is_cogs_cy": "Cost of Goods Sold",
    "is_gp_cy": "Gross Profit",
    "is_opex_cy": "Operating Expenses",
    "is_dep_cy": "Depreciation Expense",
    "is_tax_cy": "Income Tax Expense",
    "is_ni_cy": "Net Income",
    "eq_open_cs": "Beginning Common Stock",
    "eq_open_re": "Beginning Retained Earnings",
    "eq_open_tot": "Beginning Total Equity",
    "eq_ni_re": "Net Income",
    "eq_div_re": "Dividends",
    "eq_end_cs": "Ending Common Stock",
    "eq_end_re": "Ending Retained Earnings",
    "eq_end_tot": "Ending Total Equity",
    "cf_ni": "Net Income",
    "cf_dep": "Depreciation",
    "cf_wc": "Changes in Working Capital",
    "cf_ocf": "Operating Cash Flow",
    "cf_capex": "Capital Expenditures",
    "cf_debt_net": "Debt Draws / (Repayments), net",
    "cf_div": "Dividends Paid",
    "cf_net_change": "Net Change in Cash",
    "cf_beg_cash": "Beginning Cash",
    "cf_end_cash": "Ending Cash",
    "n1_gross_cy": "Accounts Receivable, gross",
    "n1_allow_close": "Allowance, Ending",
    "n1_net_cy": "Accounts Receivable, net",
    "n1_allow_open": "Allowance, Beginning",
    "n1_prov": "Provision for Doubtful Accounts",
    "n1_wo": "Write-offs",
    "n2_open": "Equipment, Opening",
    "n2_add": "Equipment, Additions",
    "n2_dep": "Equipment, Depreciation",
    "n2_close": "Equipment, Closing",
    "n3_open": "Debt, Beginning",
    "n3_draw": "Debt Draws",
    "n3_repay": "Debt Repayments",
    "n3_close": "Debt, Ending",
    "n4_rou_cy": "Operating Lease ROU Assets",
    "n4_lease_cy": "Operating Lease Liabilities",
    "n5_rev_cy": "Total Revenue",
    "n6_tax_cy": "Income Tax Expense",
    "n7_cs_cy": "Common Stock",
    "n7_re_cy": "Retained Earnings",
    "py_cash": "Cash (PY FS)",
    "py_ar": "Accounts Receivable, net (PY FS)",
    "py_inv": "Inventory (PY FS)",
    "py_ppe": "Property and Equipment, net (PY FS)",
    "py_tot_assets": "Total Assets (PY FS)",
    "py_ap": "Accounts Payable (PY FS)",
    "py_lease": "Operating Lease Liabilities (PY FS)",
    "py_debt": "Long-Term Debt (PY FS)",
    "py_tot_liab": "Total Liabilities (PY FS)",
    "py_cs": "Common Stock (PY FS)",
    "py_re": "Retained Earnings (PY FS)",
    "py_tot_eq": "Total Equity (PY FS)",
    "py_tot_le": "Total Liabilities and Equity (PY FS)",
    "py_allow": "Allowance (PY FS)",
}


@dataclass(frozen=True)
class CompanySpec:
    """One synthetic company; amounts are integer presentation units."""

    key: str
    name: str
    descriptor: str
    unit: PresentationUnit
    py_cash: int
    py_ar_net: int
    py_allow: int
    py_inv: int
    py_ppe: int
    py_ap: int
    py_lease: int
    py_debt: int
    py_cs: int
    py_re: int
    cy_cash: int
    cy_ar_gross: int
    allow_prov: int
    allow_wo: int
    cy_inv: int
    ppe_add: int
    dep_amt: int
    cy_ap: int
    cy_lease: int
    debt_draw: int
    debt_repay: int
    rev: int
    cogs: int
    opex: int
    tax_amt: int
    div_amt: int
    aje1: int
    aje2: int
    paje: int
    capex_amt: int
    py_rev: int
    py_cogs: int
    py_opex: int
    py_dep: int
    py_tax: int

    @property
    def tolerance(self) -> Decimal:
        return Decimal("1000") if self.unit is PresentationUnit.THOUSANDS else Decimal("1")

    @property
    def error_delta_units(self) -> int:
        return 5 if self.unit is PresentationUnit.THOUSANDS else 5000


COMPANIES: tuple[CompanySpec, ...] = (
    CompanySpec(
        key="apex_distribution",
        name="Apex Distribution LLC",
        descriptor="Wholesale distributor",
        unit=PresentationUnit.DOLLARS,
        py_cash=90000,
        py_ar_net=70000,
        py_allow=5000,
        py_inv=200000,
        py_ppe=300000,
        py_ap=80000,
        py_lease=20000,
        py_debt=160000,
        py_cs=100000,
        py_re=300000,
        cy_cash=125000,
        cy_ar_gross=95000,
        allow_prov=8000,
        allow_wo=3000,
        cy_inv=235000,
        ppe_add=60000,
        dep_amt=40000,
        cy_ap=90000,
        cy_lease=25000,
        debt_draw=30000,
        debt_repay=40000,
        rev=1200000,
        cogs=700000,
        opex=240000,
        tax_amt=45000,
        div_amt=75000,
        aje1=7000,
        aje2=10000,
        paje=15000,
        capex_amt=60000,
        py_rev=1000000,
        py_cogs=620000,
        py_opex=230000,
        py_dep=35000,
        py_tax=40000,
    ),
    CompanySpec(
        key="beacon_advisory",
        name="Beacon Advisory Group Inc.",
        descriptor="Advisory services firm",
        unit=PresentationUnit.DOLLARS,
        py_cash=60000,
        py_ar_net=45000,
        py_allow=3000,
        py_inv=5000,
        py_ppe=80000,
        py_ap=15000,
        py_lease=30000,
        py_debt=40000,
        py_cs=50000,
        py_re=55000,
        cy_cash=95000,
        cy_ar_gross=68000,
        allow_prov=4500,
        allow_wo=1500,
        cy_inv=8000,
        ppe_add=25000,
        dep_amt=20000,
        cy_ap=22000,
        cy_lease=35000,
        debt_draw=20000,
        debt_repay=15000,
        rev=650000,
        cogs=120000,
        opex=380000,
        tax_amt=39000,
        div_amt=48000,
        aje1=8000,
        aje2=6000,
        paje=12000,
        capex_amt=25000,
        py_rev=560000,
        py_cogs=105000,
        py_opex=330000,
        py_dep=18000,
        py_tax=33000,
    ),
    CompanySpec(
        key="crestline_manufacturing",
        name="Crestline Manufacturing Co.",
        descriptor="Small manufacturer (presented in thousands)",
        unit=PresentationUnit.THOUSANDS,
        py_cash=120,
        py_ar_net=95,
        py_allow=8,
        py_inv=180,
        py_ppe=420,
        py_ap=70,
        py_lease=30,
        py_debt=280,
        py_cs=200,
        py_re=235,
        cy_cash=165,
        cy_ar_gross=140,
        allow_prov=14,
        allow_wo=6,
        cy_inv=229,
        ppe_add=85,
        dep_amt=55,
        cy_ap=95,
        cy_lease=35,
        debt_draw=60,
        debt_repay=75,
        rev=1850,
        cogs=1150,
        opex=360,
        tax_amt=62,
        div_amt=85,
        aje1=12,
        aje2=10,
        paje=25,
        capex_amt=85,
        py_rev=1600,
        py_cogs=1020,
        py_opex=320,
        py_dep=48,
        py_tax=54,
    ),
)


@dataclass
class _Derived:
    allow_close: int
    ar_net: int
    ppe_close: int
    debt_close: int
    gp: int
    ni: int
    re_end: int
    tot_assets: int
    tot_liab: int
    tot_eq: int
    py_assets: int
    py_liab: int
    py_eq: int
    py_gp: int
    py_ni: int
    wc: int
    ocf: int


def _derive(s: CompanySpec) -> _Derived:
    allow_close = s.py_allow + s.allow_prov - s.allow_wo
    ar_net = s.cy_ar_gross - allow_close
    ppe_close = s.py_ppe + s.ppe_add - s.dep_amt
    debt_close = s.py_debt + s.debt_draw - s.debt_repay
    gp = s.rev - s.cogs
    ni = gp - s.opex - s.dep_amt - s.tax_amt
    re_end = s.py_re + ni - s.div_amt
    tot_assets = s.cy_cash + ar_net + s.cy_inv + ppe_close
    tot_liab = s.cy_ap + s.cy_lease + debt_close
    tot_eq = s.py_cs + re_end
    py_assets = s.py_cash + s.py_ar_net + s.py_inv + s.py_ppe
    py_liab = s.py_ap + s.py_lease + s.py_debt
    py_eq = s.py_cs + s.py_re
    py_gp = s.py_rev - s.py_cogs
    py_ni = py_gp - s.py_opex - s.py_dep - s.py_tax
    debt_net = s.debt_draw - s.debt_repay
    wc = (s.cy_cash - s.py_cash) - ni - s.dep_amt + s.capex_amt - debt_net + s.div_amt
    ocf = ni + s.dep_amt + wc
    assert py_assets == py_liab + py_eq, f"{s.key}: PY balance sheet does not balance"
    assert tot_assets == tot_liab + tot_eq, f"{s.key}: CY balance sheet does not balance"
    assert allow_close > 0 and ar_net > 0 and ppe_close > 0 and debt_close > 0
    return _Derived(
        allow_close=allow_close,
        ar_net=ar_net,
        ppe_close=ppe_close,
        debt_close=debt_close,
        gp=gp,
        ni=ni,
        re_end=re_end,
        tot_assets=tot_assets,
        tot_liab=tot_liab,
        tot_eq=tot_eq,
        py_assets=py_assets,
        py_liab=py_liab,
        py_eq=py_eq,
        py_gp=py_gp,
        py_ni=py_ni,
        wc=wc,
        ocf=ocf,
    )


def _parent(fid: str) -> str:
    if fid.startswith("py_"):
        return "stmt_py_bs"
    prefix = fid.split("_")[0]
    return {"bs": "stmt_bs", "is": "stmt_is", "eq": "stmt_eq", "cf": "stmt_cf"}.get(
        prefix, f"note_{prefix[1:]}"
    )


def _figure_values(s: CompanySpec, d: _Derived, planted: bool) -> dict[str, int]:
    vals: dict[str, int] = {
        "bs_cash_cy": s.cy_cash,
        "bs_ar_cy": d.ar_net,
        "bs_inv_cy": s.cy_inv,
        "bs_ppe_cy": d.ppe_close,
        "bs_tot_assets_cy": d.tot_assets,
        "bs_ap_cy": s.cy_ap,
        "bs_lease_cy": s.cy_lease,
        "bs_debt_cy": d.debt_close,
        "bs_tot_liab_cy": d.tot_liab,
        "bs_cs_cy": s.py_cs,
        "bs_re_cy": d.re_end,
        "bs_tot_eq_cy": d.tot_eq,
        "bs_tot_le_cy": d.tot_assets,
        "bs_cash_py": s.py_cash,
        "bs_ar_py": s.py_ar_net,
        "bs_inv_py": s.py_inv,
        "bs_ppe_py": s.py_ppe,
        "bs_tot_assets_py": d.py_assets,
        "bs_ap_py": s.py_ap,
        "bs_lease_py": s.py_lease,
        "bs_debt_py": s.py_debt,
        "bs_tot_liab_py": d.py_liab,
        "bs_cs_py": s.py_cs,
        "bs_re_py": s.py_re,
        "bs_tot_eq_py": d.py_eq,
        "bs_tot_le_py": d.py_assets,
        "is_rev_cy": s.rev,
        "is_cogs_cy": s.cogs,
        "is_gp_cy": d.gp,
        "is_opex_cy": s.opex,
        "is_dep_cy": s.dep_amt,
        "is_tax_cy": s.tax_amt,
        "is_ni_cy": d.ni,
        "is_rev_py": s.py_rev,
        "is_cogs_py": s.py_cogs,
        "is_gp_py": d.py_gp,
        "is_opex_py": s.py_opex,
        "is_dep_py": s.py_dep,
        "is_tax_py": s.py_tax,
        "is_ni_py": d.py_ni,
        "eq_open_cs": s.py_cs,
        "eq_open_re": s.py_re,
        "eq_open_tot": d.py_eq,
        "eq_ni_re": d.ni,
        "eq_div_re": -s.div_amt,
        "eq_end_cs": s.py_cs,
        "eq_end_re": d.re_end,
        "eq_end_tot": d.tot_eq,
        "cf_ni": d.ni,
        "cf_dep": s.dep_amt,
        "cf_wc": d.wc,
        "cf_ocf": d.ocf,
        "cf_capex": -s.capex_amt,
        "cf_debt_net": s.debt_draw - s.debt_repay,
        "cf_div": -s.div_amt,
        "cf_net_change": s.cy_cash - s.py_cash,
        "cf_beg_cash": s.py_cash,
        "cf_end_cash": s.cy_cash,
        "n1_gross_cy": s.cy_ar_gross,
        "n1_allow_close": d.allow_close,
        "n1_net_cy": d.ar_net,
        "n1_allow_open": s.py_allow,
        "n1_prov": s.allow_prov,
        "n1_wo": -s.allow_wo,
        "n2_open": s.py_ppe,
        "n2_add": s.ppe_add,
        "n2_dep": -s.dep_amt,
        "n2_close": d.ppe_close,
        "n3_open": s.py_debt,
        "n3_draw": s.debt_draw,
        "n3_repay": -s.debt_repay,
        "n3_close": d.debt_close,
        "n4_rou_cy": s.cy_lease,
        "n4_lease_cy": s.cy_lease,
        "n5_rev_cy": s.rev,
        "n6_tax_cy": s.tax_amt,
        "n7_cs_cy": s.py_cs,
        "n7_re_cy": d.re_end,
        "py_cash": s.py_cash,
        "py_ar": s.py_ar_net,
        "py_inv": s.py_inv,
        "py_ppe": s.py_ppe,
        "py_tot_assets": d.py_assets,
        "py_ap": s.py_ap,
        "py_lease": s.py_lease,
        "py_debt": s.py_debt,
        "py_tot_liab": d.py_liab,
        "py_cs": s.py_cs,
        "py_re": s.py_re,
        "py_tot_eq": d.py_eq,
        "py_tot_le": d.py_assets,
        "py_allow": s.py_allow,
    }
    if planted:
        delta = s.error_delta_units
        vals["n1_net_cy"] += delta  # 1 note_to_face
        vals["bs_tot_assets_cy"] += delta  # 2 footing (+ balance-sheet cascade)
        vals["eq_end_cs"] += delta  # 3 cross_cast
        vals["bs_ar_cy"] += s.aje1  # 4 fs_to_tb: misses posted AJE-01
        vals["bs_ar_py"] += delta  # 5 py_comparative
        vals["cf_ni"] += delta  # 6 net_income_agreement
        vals["cf_dep"] += delta  # 7 depreciation_agreement
        vals["n2_open"] -= delta  # 8 rollforward opening != PY closing
        vals["n5_rev_cy"] += 1  # 9 rounding only (1 presentation unit)
    return vals


def _build_figures(s: CompanySpec, vals: dict[str, int]) -> list[Figure]:
    figures: list[Figure] = []
    for fid, units in vals.items():
        parent = _parent(fid)
        is_py_col = fid.startswith(("bs_", "is_")) and fid.endswith("_py")
        column = ColumnPeriod.PY if is_py_col else ColumnPeriod.CY
        doc_id = "doc_py" if fid.startswith("py_") else "doc_draft"
        fname = "py_fs.xlsx" if doc_id == "doc_py" else "draft_fs.xlsx"
        header = "2024" if (is_py_col or doc_id == "doc_py") else "2025"
        figures.append(
            Figure(
                id=fid,
                value=Decimal(units),
                raw_text=f"{units:,}",
                column=column,
                column_header=header,
                label=(
                    _LABELS.get(fid)
                    or _LABELS.get(fid.removesuffix("_py") + "_cy")
                    or _LABELS.get(fid.removesuffix("_py"))
                    or fid
                ),
                statement_or_note_id=parent,
                source_location=SourceLocation(
                    document_id=doc_id, file_name=fname, sheet=_SHEETS.get(parent, parent)
                ),
                unit=s.unit,
            )
        )
    return figures


def _dollars(s: CompanySpec, units: int) -> Decimal:
    return Decimal(units) * s.unit.multiplier


def _tb_accounts(s: CompanySpec, d: _Derived) -> list[TBAccount]:
    # (number, name, lead sheet, pre-AJE signed units, adjusted signed units)
    spec_rows = [
        ("1010", "Cash", "LS-A", s.cy_cash - s.aje1, s.cy_cash),
        ("1200", "Accounts Receivable, gross", "LS-B", s.cy_ar_gross + s.aje1, s.cy_ar_gross),
        ("1210", "Allowance for Doubtful Accounts", "LS-B", -d.allow_close, -d.allow_close),
        ("1300", "Inventory", "LS-C", s.cy_inv + s.aje2, s.cy_inv),
        ("1500", "Property and Equipment, net", "LS-E", d.ppe_close, d.ppe_close),
        ("2010", "Accounts Payable", "LS-L", -s.cy_ap, -s.cy_ap),
        ("2100", "Operating Lease Liabilities", "LS-M", -s.cy_lease, -s.cy_lease),
        ("2500", "Long-Term Debt", "LS-N", -d.debt_close, -d.debt_close),
        ("3010", "Common Stock", "LS-Q", -s.py_cs, -s.py_cs),
        (
            "3200",
            "Retained Earnings (opening less dividends)",
            "LS-Q",
            -(s.py_re - s.div_amt),
            -(s.py_re - s.div_amt),
        ),
        ("4000", "Revenue", "LS-R", -s.rev, -s.rev),
        ("5000", "Cost of Goods Sold", "LS-S", s.cogs - s.aje2, s.cogs),
        ("6100", "Operating Expenses", "LS-T", s.opex, s.opex),
        ("6200", "Depreciation Expense", "LS-E", s.dep_amt, s.dep_amt),
        ("6300", "Income Tax Expense", "LS-U", s.tax_amt, s.tax_amt),
    ]
    assert sum(r[3] for r in spec_rows) == 0, f"{s.key}: pre-AJE TB does not balance"
    assert sum(r[4] for r in spec_rows) == 0, f"{s.key}: adjusted TB does not balance"
    accounts: list[TBAccount] = []
    for number, name, lead, pre_units, _adj in spec_rows:
        balance = _dollars(s, pre_units)
        accounts.append(
            TBAccount(
                id=f"tb_{number}",
                number=number,
                name=name,
                balance=balance,
                debit=max(balance, Decimal("0")),
                credit=max(-balance, Decimal("0")),
                lead_sheet_ref=lead,
                source_location=SourceLocation(
                    document_id="doc_tb",
                    file_name="trial_balance.xlsx",
                    sheet="Trial Balance",
                ),
            )
        )
    return accounts


def _build_ajes(s: CompanySpec) -> list[AJE]:
    def line(number: str, name: str, dr: int, cr: int, desc: str) -> AJELine:
        return AJELine(
            account_number=number,
            account_name=name,
            debit=_dollars(s, dr),
            credit=_dollars(s, cr),
            description=desc,
        )

    return [
        AJE(
            id="aje_AJE-01",
            entry_number="AJE-01",
            description="Customer wire received 12/31",
            status=AJEStatus.POSTED,
            lines=[
                line("1010", "Cash", s.aje1, 0, "Customer wire received 12/31"),
                line(
                    "1200", "Accounts Receivable, gross", 0, s.aje1, "Customer wire received 12/31"
                ),
            ],
        ),
        AJE(
            id="aje_AJE-02",
            entry_number="AJE-02",
            description="Year-end COGS / inventory accrual",
            status=AJEStatus.POSTED,
            lines=[
                line("5000", "Cost of Goods Sold", s.aje2, 0, "Year-end accrual"),
                line("1300", "Inventory", 0, s.aje2, "Year-end accrual"),
            ],
        ),
        AJE(
            id="aje_PAJE-01",
            entry_number="PAJE-01",
            description="Unposted bonus accrual",
            status=AJEStatus.PROPOSED,
            lines=[
                line("6100", "Operating Expenses", s.paje, 0, "Unposted bonus accrual"),
                line("2010", "Accounts Payable", 0, s.paje, "Unposted bonus accrual"),
            ],
        ),
    ]


def _m(
    mid: str,
    frm: list[str],
    to: list[str],
    rel: MappingRelation,
    signs: dict[str, int] | None = None,
    meta: dict[str, Any] | None = None,
) -> Mapping:
    return Mapping(
        id=mid,
        from_ids=frm,
        to_ids=to,
        relation=rel,
        confidence=1.0,
        signs=signs or {},
        metadata=meta or {},
    )


def _credit(mid: str, fig: str, tb: str) -> Mapping:
    return _m(mid, [fig], [tb], MappingRelation.FS_TO_TB, meta={"credit_normal": True})


def _build_mappings() -> list[Mapping]:
    rel = MappingRelation
    f, cc, ntf = rel.FOOTING, rel.CROSS_CAST, rel.NOTE_TO_FACE
    ftb, pyc, bse = rel.FS_TO_TB, rel.PY_COMPARATIVE, rel.BALANCE_SHEET_EQUATION
    nia, ca, rf = rel.NET_INCOME_AGREEMENT, rel.CASH_AGREEMENT, rel.ROLLFORWARD
    da, re_, sa = rel.DEPRECIATION_AGREEMENT, rel.RETAINED_EARNINGS, rel.SAME_AS
    return [
        _m(
            "m_foot_assets",
            ["bs_cash_cy", "bs_ar_cy", "bs_inv_cy", "bs_ppe_cy"],
            ["bs_tot_assets_cy"],
            f,
        ),
        _m("m_foot_liab", ["bs_ap_cy", "bs_lease_cy", "bs_debt_cy"], ["bs_tot_liab_cy"], f),
        _m("m_foot_eq", ["bs_cs_cy", "bs_re_cy"], ["bs_tot_eq_cy"], f),
        _m("m_foot_le", ["bs_tot_liab_cy", "bs_tot_eq_cy"], ["bs_tot_le_cy"], f),
        _m("m_foot_gp", ["is_rev_cy", "is_cogs_cy"], ["is_gp_cy"], f, {"is_cogs_cy": -1}),
        _m(
            "m_foot_ni",
            ["is_gp_cy", "is_opex_cy", "is_dep_cy", "is_tax_cy"],
            ["is_ni_cy"],
            f,
            {"is_opex_cy": -1, "is_dep_cy": -1, "is_tax_cy": -1},
        ),
        _m("m_cc_end", ["eq_end_cs", "eq_end_re"], ["eq_end_tot"], cc),
        _m("m_n1_face", ["n1_net_cy"], ["bs_ar_cy"], ntf),
        _m("m_n2_face", ["n2_close"], ["bs_ppe_cy"], ntf),
        _m("m_n3_face", ["n3_close"], ["bs_debt_cy"], ntf),
        _m("m_n4_face", ["n4_lease_cy"], ["bs_lease_cy"], ntf),
        _m("m_n5_face", ["n5_rev_cy"], ["is_rev_cy"], ntf),
        _m("m_n6_face", ["n6_tax_cy"], ["is_tax_cy"], ntf),
        _m("m_n7_face", ["n7_cs_cy"], ["bs_cs_cy"], ntf),
        _m("m_tb_cash", ["bs_cash_cy"], ["tb_1010"], ftb),
        _m("m_tb_ar", ["bs_ar_cy"], ["tb_1200", "tb_1210"], ftb),
        _m("m_tb_inv", ["bs_inv_cy"], ["tb_1300"], ftb),
        _m("m_tb_ppe", ["bs_ppe_cy"], ["tb_1500"], ftb),
        _credit("m_tb_ap", "bs_ap_cy", "tb_2010"),
        _credit("m_tb_lease", "bs_lease_cy", "tb_2100"),
        _credit("m_tb_debt", "bs_debt_cy", "tb_2500"),
        _credit("m_tb_cs", "bs_cs_cy", "tb_3010"),
        _credit("m_tb_rev", "is_rev_cy", "tb_4000"),
        _m("m_tb_cogs", ["is_cogs_cy"], ["tb_5000"], ftb),
        _m("m_tb_opex", ["is_opex_cy"], ["tb_6100"], ftb),
        _m("m_tb_dep", ["is_dep_cy"], ["tb_6200"], ftb),
        _m("m_tb_tax", ["is_tax_cy"], ["tb_6300"], ftb),
        _m("m_py_cash", ["bs_cash_py"], ["py_cash"], pyc),
        _m("m_py_ar", ["bs_ar_py"], ["py_ar"], pyc),
        _m("m_py_inv", ["bs_inv_py"], ["py_inv"], pyc),
        _m("m_py_ppe", ["bs_ppe_py"], ["py_ppe"], pyc),
        _m("m_py_ap", ["bs_ap_py"], ["py_ap"], pyc),
        _m("m_py_lease", ["bs_lease_py"], ["py_lease"], pyc),
        _m("m_py_debt", ["bs_debt_py"], ["py_debt"], pyc),
        _m("m_py_cs", ["bs_cs_py"], ["py_cs"], pyc),
        _m("m_py_re", ["bs_re_py"], ["py_re"], pyc),
        _m("m_bs_bal", ["bs_tot_assets_cy"], ["bs_tot_le_cy"], bse),
        _m("m_ni", ["is_ni_cy"], ["eq_ni_re", "cf_ni"], nia),
        _m("m_cash_end", ["cf_end_cash"], ["bs_cash_cy"], ca, meta={"subtype": "ending_cash"}),
        _m("m_cash_beg", ["cf_beg_cash"], ["bs_cash_py"], ca, meta={"subtype": "beginning_cash"}),
        _m(
            "m_rf_ppe",
            ["n2_open", "n2_add", "n2_dep"],
            ["n2_close"],
            rf,
            meta={"py_closing_id": "py_ppe", "subject": "PPE"},
        ),
        _m(
            "m_rf_allow",
            ["n1_allow_open", "n1_prov", "n1_wo"],
            ["n1_allow_close"],
            rf,
            meta={"py_closing_id": "py_allow", "subject": "Allowance"},
        ),
        _m(
            "m_rf_debt",
            ["n3_open", "n3_draw", "n3_repay"],
            ["n3_close"],
            rf,
            meta={"py_closing_id": "py_debt", "subject": "Debt"},
        ),
        _m("m_dep", ["n2_dep"], ["cf_dep", "is_dep_cy"], da, {"n2_dep": -1}),
        _m("m_re", ["eq_open_re", "eq_ni_re", "eq_div_re"], ["eq_end_re"], re_),
        _m("m_sa_eq", ["eq_end_tot"], ["bs_tot_eq_cy"], sa),
    ]


def build_run(spec: CompanySpec, variant: str) -> TieOutRun:
    """Build the canonical TieOutRun for one company/variant (no rendered files yet)."""
    if variant not in VARIANTS:
        raise ValueError(f"unknown variant {variant!r}")
    planted = variant == "planted_errors"
    derived = _derive(spec)
    vals = _figure_values(spec, derived, planted)
    meta = {"company": spec.name, "variant": variant, "descriptor": spec.descriptor}

    def doc(doc_id: str, kind: DocumentKind, fname: str, fmt: FileFormat) -> Document:
        return Document(
            id=doc_id,
            kind=kind,
            file_name=fname,
            file_path=fname,
            file_format=fmt,
            sha256="0" * 64,
            metadata=dict(meta),
        )

    return TieOutRun(
        run_id=f"{spec.key}-{variant}",
        settings=RunSettings(
            reporting_date="2025-12-31",
            py_date="2024-12-31",
            unit=spec.unit,
            tolerance=spec.tolerance,
            provider="synthetic",
            model="",
        ),
        documents=[
            doc("doc_draft", DocumentKind.DRAFT_FS, "draft_fs.xlsx", FileFormat.XLSX),
            doc("doc_py", DocumentKind.PY_FS, "py_fs.xlsx", FileFormat.XLSX),
            doc("doc_tb", DocumentKind.TRIAL_BALANCE, "trial_balance.xlsx", FileFormat.XLSX),
            doc("doc_aje", DocumentKind.AJE, "ajes.xlsx", FileFormat.XLSX),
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
                title="Statement of Stockholders' Equity",
            ),
            Statement(
                id="stmt_cf",
                document_id="doc_draft",
                statement_type=StatementType.CASH_FLOW,
                title="Statement of Cash Flows",
            ),
            Statement(
                id="stmt_py_bs",
                document_id="doc_py",
                statement_type=StatementType.BALANCE_SHEET,
                title="Balance Sheet (Prior Year)",
            ),
        ],
        notes=[
            Note(id="note_1", document_id="doc_draft", number="1", title="Receivables"),
            Note(id="note_2", document_id="doc_draft", number="2", title="Property and Equipment"),
            Note(id="note_3", document_id="doc_draft", number="3", title="Debt"),
            Note(id="note_4", document_id="doc_draft", number="4", title="Leases"),
            Note(id="note_5", document_id="doc_draft", number="5", title="Revenue"),
            Note(id="note_6", document_id="doc_draft", number="6", title="Income Taxes"),
            Note(id="note_7", document_id="doc_draft", number="7", title="Equity"),
        ],
        figures=_build_figures(spec, vals),
        tb_accounts=_tb_accounts(spec, derived),
        ajes=_build_ajes(spec),
        mappings=_build_mappings(),
    )


def expected_payload(spec: CompanySpec, variant: str) -> dict[str, Any]:
    """Answer key for one variant (exact expected differences derived from engine checks)."""
    exceptions: list[dict[str, str]] = []
    rounding: list[dict[str, str]] = []
    if variant == "planted_errors":
        mult = spec.unit.multiplier
        delta_dec = Decimal(spec.error_delta_units) * mult
        aje1_dec = Decimal(spec.aje1) * mult
        # Planted AR error adds aje1_dec to bs_ar_cy while Note 1 subtracts delta_dec from n1_net_cy
        # Wait: compute exact signed differences directly from the actual planted values so the
        # answer key is mathematically exact for every company (dollars or thousands).
        n1_diff = str(
            aje1_dec - delta_dec
        )  # bs_ar_cy(+aje1) vs n1_net_cy(+delta) -> actual - expected
        foot_diff = str(delta_dec - aje1_dec)  # tot_assets(+delta) vs components(+aje1)

        def exc(
            check: CheckType,
            mid: str,
            desc: str,
            diff: str,
            subtype: str = "",
        ) -> None:
            entry: dict[str, str] = {
                "check_type": check.value,
                "mapping_id": mid,
                "description": desc,
                "expected_difference": diff,
            }
            if subtype:
                entry["subtype"] = subtype
            exceptions.append(entry)

        exc(
            CheckType.NOTE_TO_FACE,
            "m_n1_face",
            "Note 1 net receivables does not agree to Balance Sheet (planted)",
            n1_diff,
        )
        exc(
            CheckType.FOOTING,
            "m_foot_assets",
            "Total Assets does not foot to asset components (planted)",
            foot_diff,
        )
        exc(
            CheckType.BALANCE_SHEET_BALANCE,
            "m_bs_bal",
            "Balance sheet does not balance due to Total Assets footing error",
            str(delta_dec),
        )
        exc(
            CheckType.CROSS_CAST,
            "m_cc_end",
            "Equity statement ending common stock does not cross-cast (planted)",
            str(-delta_dec),
        )
        exc(
            CheckType.FS_TO_TB,
            "m_tb_ar",
            "Balance Sheet AR misses posted AJE-01 (planted)",
            str(aje1_dec),
        )
        exc(
            CheckType.PY_COMPARATIVE,
            "m_py_ar",
            "Draft PY comparative AR does not match PY FS (planted)",
            str(delta_dec),
        )
        exc(
            CheckType.NET_INCOME_AGREEMENT,
            "m_ni",
            "Net income on Cash Flow statement differs from Income Statement (planted)",
            str(delta_dec),
        )
        exc(
            CheckType.DEPRECIATION_AGREEMENT,
            "m_dep",
            "Depreciation on Cash Flow statement differs from PPE note (planted)",
            str(delta_dec),
        )
        exc(
            CheckType.ROLLFORWARD,
            "m_rf_ppe",
            "PPE roll-forward movements fail due to planted opening error",
            str(delta_dec),
            subtype="movements",
        )
        exc(
            CheckType.ROLLFORWARD,
            "m_rf_ppe",
            "PPE roll-forward opening does not equal PY closing (planted)",
            str(-delta_dec),
            subtype="opening_to_py_closing",
        )
        rounding.append(
            {
                "check_type": CheckType.NOTE_TO_FACE.value,
                "mapping_id": "m_n5_face",
                "description": "Note 5 revenue rounding-only difference within tolerance (planted)",
            }
        )
    return {
        "company": spec.key,
        "variant": variant,
        "unit": spec.unit.value,
        "tolerance": str(spec.tolerance),
        "expected_exceptions": exceptions,
        "expected_rounding": rounding,
    }


_DOC_FILES = {
    "doc_draft": "draft_fs.xlsx",
    "doc_py": "py_fs.xlsx",
    "doc_tb": "trial_balance.xlsx",
    "doc_aje": "ajes.xlsx",
}


def generate_variant(spec: CompanySpec, variant: str, out_root: Path) -> Path:
    """Generate one company/variant folder under out_root; return its path."""
    run = build_run(spec, variant)
    out_dir = out_root / spec.key / variant
    out_dir.mkdir(parents=True, exist_ok=True)
    written = render_variant_files(run, out_dir)
    for document in run.documents:
        fname = _DOC_FILES[document.id]
        document.sha256 = hashlib.sha256(written[fname].read_bytes()).hexdigest()
        document.file_path = fname
    run.save(out_dir / "canonical_run.json")
    payload = expected_payload(spec, variant)
    (out_dir / "expected_exceptions.json").write_text(
        json.dumps(payload, indent=2), encoding="utf-8"
    )
    return out_dir


def generate_all(out_root: Path) -> list[Path]:
    """Generate clean + planted_errors variants for all three companies."""
    return [generate_variant(spec, variant, out_root) for spec in COMPANIES for variant in VARIANTS]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Generate synthetic tieout companies")
    parser.add_argument("--out", type=Path, default=Path("testdata/synthetic"))
    args = parser.parse_args(argv)
    for out_dir in generate_all(args.out):
        print(f"generated {out_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
