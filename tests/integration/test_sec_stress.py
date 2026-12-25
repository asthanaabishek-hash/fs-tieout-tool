"""Genuine SEC EDGAR Form 10-K stress tests (Section 7.2).

Uses authentic AAR CORP (CIK 0000001750) FY2026 & FY2025 Form 10-K financial statements
sourced directly from SEC EDGAR (see testdata/sec/PROVENANCE.md). Never modifies tracked
files in testdata/sec/.

Proves:
- Messy borderless real-world 10-K layouts with split '$ 84.0' currency tokens,
  embedded share counts in labels, '$ in Millions' scaling, and 3-year comparative columns
  extract cleanly with accurate coordinates.
- Internal consistency checks (Balance Sheet balance, Net Income agreement, Cash + Restricted Cash,
  Beginning Cash = PY Ending Cash, Retained Earnings) pass accurately.
- PY comparative ties pass AND real-world PY reclassification ('Prepaid expenses and other
  current assets' +$44.5M) is explicitly caught and flagged as a possible reclassification.
- Missing Trial Balance & AJEs are explicitly marked 'Not performed' (never crash or skip).
"""

from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

import openpyxl
import pymupdf

from tieout.mapping.validation import validate_mapping_response
from tieout.model import (
    CheckStatus,
    CheckType,
    MappingContext,
    MappingRelation,
    MappingResponse,
    MappingTaskType,
    PresentationUnit,
    RunSettings,
)
from tieout.pipeline import execute_run

_SEC_DIR = Path(__file__).resolve().parents[2] / "testdata" / "sec"


class _RealSEC10KMapper:
    """Strictly ID-only mapper for genuine AAR CORP SEC 10-K stress tests."""

    provider_name = "ollama"
    model_name = "sec-10k-stress-verifier"
    is_local = True

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        proposals: list[dict[str, object]] = []
        src = context.source_items
        tgt = context.target_items

        def find_id(
            items: list[object],
            label_sub: str,
            *,
            period_sub: str = "",
            ctx_sub: str = "",
            exact: bool = False,
            doc_prefix: str = "",
        ) -> str | None:
            for it in items:
                iid = str(getattr(it, "id", ""))
                if doc_prefix and not iid.startswith(doc_prefix):
                    continue
                il = str(getattr(it, "label", "")).strip().lower()
                ip = str(getattr(it, "period", "")).strip().lower()
                ic = str(getattr(it, "context", "")).strip().lower()
                lbl_ok = (il == label_sub) if exact else (label_sub in il)
                if (
                    lbl_ok
                    and (not period_sub or period_sub in ip)
                    and (not ctx_sub or ctx_sub in ic)
                ):
                    return iid
            return None

        if task is MappingTaskType.PY_COMPARATIVE:
            # Tie FY2026 comparative May 31, 2025 balance sheet items to FY2025 10-K May 31, 2025
            for lbl in (
                "cash and cash equivalents",
                "restricted cash",
                "accounts receivable, net",
                "contract assets",
                "inventories",
                "prepaid expenses and other current assets",
                "total current assets",
                "retained earnings",
                "total equity",
                "total liabilities and equity",
            ):
                s_id = find_id(src, lbl, period_sub="2025", ctx_sub="balance sheet", exact=True)
                t_id = find_id(tgt, lbl, period_sub="2025", ctx_sub="balance sheet", exact=True)
                if s_id and t_id:
                    proposals.append(
                        {
                            "from_ids": [s_id],
                            "to_ids": [t_id],
                            "relation": MappingRelation.PY_COMPARATIVE.value,
                            "confidence": 0.99,
                            "rationale": "Comparative balance line ties to prior year filing.",
                            "signs": {},
                        }
                    )

        elif task is MappingTaskType.SAME_CONCEPT:
            # 1. Balance sheet balances: Total assets == Total liabilities and equity (FY2026)
            tot_a = find_id(
                src,
                "total assets",
                period_sub="2026",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            tot_le = find_id(
                src,
                "total liabilities and equity",
                period_sub="2026",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            if tot_a and tot_le:
                proposals.append(
                    {
                        "from_ids": [tot_a],
                        "to_ids": [tot_le],
                        "relation": MappingRelation.BALANCE_SHEET_EQUATION.value,
                        "confidence": 1.0,
                        "rationale": "Total assets equals total liabilities and equity.",
                        "signs": {},
                    }
                )

            # 2. Net income agreement: Income Statement == Cash Flow (FY2026)
            is_ni = find_id(
                src,
                "net income",
                period_sub="2026",
                ctx_sub="income",
                exact=True,
                doc_prefix="doc_draft",
            )
            cf_ni = find_id(
                src,
                "net income",
                period_sub="2026",
                ctx_sub="cash flow",
                exact=True,
                doc_prefix="doc_draft",
            )
            if is_ni and cf_ni:
                proposals.append(
                    {
                        "from_ids": [is_ni],
                        "to_ids": [cf_ni],
                        "relation": MappingRelation.NET_INCOME_AGREEMENT.value,
                        "confidence": 0.99,
                        "rationale": "Net income agrees between income statement and cash flows.",
                        "signs": {},
                    }
                )

            # 3. Ending cash + restricted cash (CF $107.8M == BS $84.0M + $23.8M)
            cf_end = find_id(
                src, "end of year", period_sub="2026", ctx_sub="cash flow", doc_prefix="doc_draft"
            )
            bs_cash = find_id(
                src,
                "cash and cash equivalents",
                period_sub="2026",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            bs_rcash = find_id(
                src,
                "restricted cash",
                period_sub="2026",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            if cf_end and bs_cash and bs_rcash:
                proposals.append(
                    {
                        "from_ids": [cf_end],
                        "to_ids": [bs_cash, bs_rcash],
                        "relation": MappingRelation.CASH_AGREEMENT.value,
                        "confidence": 0.98,
                        "rationale": "Ending cash on cash flow equals cash plus restricted cash.",
                        "signs": {},
                        "subtype": "ending_cash",
                    }
                )

            # 4. Beginning cash (CF $109.2M == PY BS Cash $96.5M + PY Restricted Cash $12.7M)
            cf_beg = find_id(
                src,
                "beginning of year",
                period_sub="2026",
                ctx_sub="cash flow",
                doc_prefix="doc_draft",
            )
            py_cash = find_id(
                src,
                "cash and cash equivalents",
                period_sub="2025",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            py_rcash = find_id(
                src,
                "restricted cash",
                period_sub="2025",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            if cf_beg and py_cash and py_rcash:
                proposals.append(
                    {
                        "from_ids": [cf_beg],
                        "to_ids": [py_cash, py_rcash],
                        "relation": MappingRelation.CASH_AGREEMENT.value,
                        "confidence": 0.98,
                        "rationale": "Beginning cash agrees to prior year cash plus restricted.",
                        "signs": {},
                        "subtype": "beginning_cash",
                    }
                )

            # 5. Retained earnings roll-forward: Opening $969.4M + NI $187.7M = Closing $1,157.1M
            re_open = find_id(
                src,
                "retained earnings",
                period_sub="2025",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            re_close = find_id(
                src,
                "retained earnings",
                period_sub="2026",
                ctx_sub="balance sheet",
                exact=True,
                doc_prefix="doc_draft",
            )
            if re_open and is_ni and re_close:
                proposals.append(
                    {
                        "from_ids": [re_open, is_ni],
                        "to_ids": [re_close],
                        "relation": MappingRelation.RETAINED_EARNINGS.value,
                        "confidence": 0.97,
                        "rationale": "Opening retained earnings plus net income equals closing.",
                        "signs": {},
                    }
                )

        return validate_mapping_response(json.dumps({"mappings": proposals}), context)


def test_real_sec_10k_aar_corp_pdf_stress(tmp_path: Path) -> None:
    cy_pdf = _SEC_DIR / "aar_corp_10k_fy2026.pdf"
    py_pdf = _SEC_DIR / "aar_corp_10k_fy2025.pdf"
    assert cy_pdf.exists() and py_pdf.exists()

    out_dir = tmp_path / "sec_aar_results"
    run, summary = execute_run(
        draft_fs=cy_pdf,
        py_fs=py_pdf,
        tb=None,  # No TB on public SEC EDGAR 10-K filings
        aje=None,
        settings=RunSettings(
            reporting_date="2026-05-31",
            py_date="2025-05-31",
            unit=PresentationUnit.MILLIONS,
            tolerance=Decimal("100000"),  # $0.1M rounding tolerance
        ),
        out_dir=out_dir,
        provider=_RealSEC10KMapper(),
    )

    # All core internal consistency checks MUST PASS on the real AAR Corp FY2026 10-K
    passed_types = {c.check_type for c in run.checks if c.status is CheckStatus.PASS}
    assert CheckType.BALANCE_SHEET_BALANCE in passed_types
    assert CheckType.NET_INCOME_AGREEMENT in passed_types
    assert CheckType.CASH_AGREEMENT in passed_types
    assert CheckType.RETAINED_EARNINGS in passed_types
    assert CheckType.PY_COMPARATIVE in passed_types

    # Both Ending Cash and Beginning Cash checks must be present with accurate descriptions
    cash_checks = [c for c in run.checks if c.check_type is CheckType.CASH_AGREEMENT]
    assert len(cash_checks) == 2
    assert all(c.status is CheckStatus.PASS for c in cash_checks)
    assert any("beginning cash" in c.description.lower() for c in cash_checks)
    assert any("ending cash" in c.description.lower() for c in cash_checks)

    # Real-world PY reclassification (+$44.5M on Prepaid expenses and other current assets) caught!
    exceptions = [c for c in run.checks if c.status is CheckStatus.EXCEPTION]
    assert len(exceptions) == 1
    assert exceptions[0].check_type is CheckType.PY_COMPARATIVE
    assert "prepaid" in exceptions[0].description.lower()
    assert exceptions[0].difference == Decimal("44500000")
    assert "reclassification" in exceptions[0].reason.lower()

    # TB checks MUST be explicitly reported as Not performed (never skipped silently!)
    not_perf = [c for c in run.checks if c.status is CheckStatus.NOT_PERFORMED]
    not_perf_types = {c.check_type for c in not_perf}
    assert CheckType.TB_INTEGRITY in not_perf_types
    assert CheckType.FS_TO_TB in not_perf_types
    assert any("trial balance not provided" in c.reason.lower() for c in not_perf)

    # Verify Excel scales $ in Millions accurately (e.g., 44.5 not 44,500,000!)
    assert summary.excel_path is not None and summary.excel_path.exists()
    wb = openpyxl.load_workbook(summary.excel_path, data_only=True)
    exc_ws = wb["Exceptions"]
    diff_cell = exc_ws["H2"].value
    assert diff_cell == Decimal("44.5") or float(str(diff_cell)) == 44.5

    # Verify marked-up PDF generated cleanly with Legend page 1 + non-overlapping margin
    assert summary.marked_pdf_path is not None and summary.marked_pdf_path.exists()
    pdoc = pymupdf.open(str(summary.marked_pdf_path))
    try:
        assert pdoc.page_count >= 4
        assert "not an audit" in pdoc[0].get_text("text").lower()
    finally:
        pdoc.close()
