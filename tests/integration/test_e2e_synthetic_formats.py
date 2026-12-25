"""End-to-end synthetic verification across ALL 3 companies x 2 variants x 3 formats (18 runs).

Validates the full Definition of Done (Section 12):
- `execute_run` works end to end on every synthetic company in PDF, DOCX, and XLSX form.
- Uses a strictly ID-only provider (zero monetary numbers ever read!) validated through
  `validate_mapping_response` (No-Numbers guardrail).
- Achieves 100% recall of planted errors, 0 false exceptions, 0 exceptions on clean variants,
  and classifies rounding-only differences as `pass_rounding`.
- Verifies both the 9-sheet Excel workbook and the marked-up PDF (legend page, PY tags,
  LS/TB references, and red `!` exception annotations).
"""

from __future__ import annotations

import json
import re
from decimal import Decimal
from pathlib import Path

import openpyxl
import pymupdf
import pytest

from tieout.mapping.validation import validate_mapping_response
from tieout.model import (
    CheckStatus,
    CheckType,
    MappingContext,
    MappingItemSummary,
    MappingRelation,
    MappingResponse,
    MappingTaskType,
    PresentationUnit,
    RunSettings,
)
from tieout.outputs.excel_writer import SHEET_NAMES
from tieout.pipeline import execute_run

_SYNTH = Path(__file__).resolve().parents[2] / "testdata" / "synthetic"

_COMPANIES = (
    ("apex_distribution", PresentationUnit.DOLLARS, Decimal("1")),
    ("beacon_advisory", PresentationUnit.DOLLARS, Decimal("1")),
    ("crestline_manufacturing", PresentationUnit.THOUSANDS, Decimal("1000")),
)


class _StrictIDOnlySyntheticMapper:
    """Deterministic ID-only mapper reading ONLY MappingContext labels/sections/periods.

    Never sees any monetary value, and passes every generated JSON response through
    `validate_mapping_response` to enforce the exact same No-Numbers guardrail as an LLM.
    """

    provider_name = "ollama"
    model_name = "id-only-synthetic-verifier"
    is_local = True

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        proposals: list[dict[str, object]] = []
        src = context.source_items
        tgt = context.target_items

        def find_item(
            items: list[MappingItemSummary],
            label_sub: str,
            *,
            ctx_sub: str = "",
            period_sub: str = "",
            exact_label: bool = False,
        ) -> MappingItemSummary | None:
            ls = label_sub.lower()
            cs = ctx_sub.lower()
            ps = period_sub.lower()
            for it in items:
                il = it.label.strip().lower()
                ic = it.context.strip().lower()
                ip = it.period.strip().lower()
                label_ok = (il == ls) if exact_label else (ls in il)
                ctx_ok = (not cs) or (cs in ic)
                per_ok = (not ps) or (ps in ip)
                if label_ok and ctx_ok and per_ok:
                    return it
            return None

        if task is MappingTaskType.TABLE_STRUCTURE:
            # Balance sheet footings (CY)
            bs_assets = [
                find_item(src, lbl, ctx_sub="balance sheet", period_sub="2025", exact_label=True)
                for lbl in (
                    "cash",
                    "accounts receivable, net",
                    "inventory",
                    "property and equipment, net",
                )
            ]
            bs_tot_a = find_item(
                src, "total assets", ctx_sub="balance sheet", period_sub="2025", exact_label=True
            )
            if all(bs_assets) and bs_tot_a:
                proposals.append(
                    {
                        "from_ids": [x.id for x in bs_assets if x],
                        "to_ids": [bs_tot_a.id],
                        "relation": MappingRelation.FOOTING.value,
                        "confidence": 0.99,
                        "rationale": "Asset lines foot to total assets.",
                        "signs": {},
                    }
                )

            # Equity statement ending balance cross-cast
            eq_cs = find_item(
                src,
                "ending balance",
                ctx_sub="stockholders",
                period_sub="common stock",
                exact_label=True,
            )
            eq_re = find_item(
                src,
                "ending balance",
                ctx_sub="stockholders",
                period_sub="retained earnings",
                exact_label=True,
            )
            eq_tot = find_item(
                src,
                "ending balance",
                ctx_sub="stockholders",
                period_sub="total equity",
                exact_label=True,
            )
            if eq_cs and eq_re and eq_tot:
                proposals.append(
                    {
                        "from_ids": [eq_cs.id, eq_re.id],
                        "to_ids": [eq_tot.id],
                        "relation": MappingRelation.CROSS_CAST.value,
                        "confidence": 0.99,
                        "rationale": "Ending equity columns cross-cast to total equity.",
                        "signs": {},
                    }
                )

            # Note 2 PPE roll-forward (Opening + Additions + Depreciation = Closing + py_closing_id)
            p_open = find_item(src, "equipment (net)", ctx_sub="note 2", period_sub="opening")
            p_add = find_item(src, "equipment (net)", ctx_sub="note 2", period_sub="additions")
            p_dep = find_item(src, "equipment (net)", ctx_sub="note 2", period_sub="depreciation")
            p_close = find_item(src, "equipment (net)", ctx_sub="note 2", period_sub="closing")
            py_ppe_tbl = next(
                (
                    it
                    for it in src
                    if it.id.startswith("doc_py_") and "property and equipment" in it.label.lower()
                ),
                None,
            )
            if p_open and p_add and p_dep and p_close:
                proposals.append(
                    {
                        "from_ids": [p_open.id, p_add.id, p_dep.id],
                        "to_ids": [p_close.id],
                        "relation": MappingRelation.ROLLFORWARD.value,
                        "confidence": 0.98,
                        "rationale": "PPE roll-forward opening plus movements equals closing.",
                        "signs": {},
                        "py_closing_id": py_ppe_tbl.id if py_ppe_tbl else None,
                    }
                )

        elif task is MappingTaskType.NOTE_TO_FACE:
            pairs = [
                ("accounts receivable, net", "note 1", "accounts receivable, net", "balance sheet"),
                ("equipment (net)", "note 2", "property and equipment, net", "balance sheet"),
                ("ending balance", "note 3", "long-term debt", "balance sheet"),
                (
                    "operating lease liabilities",
                    "note 4",
                    "operating lease liabilities",
                    "balance sheet",
                ),
                ("total revenue", "note 5", "revenue", "income statement"),
                ("income tax expense", "note 6", "income tax expense", "income statement"),
            ]
            for n_lbl, n_ctx, f_lbl, f_ctx in pairs:
                n_period = "closing" if n_ctx == "note 2" else ""
                nf = find_item(src, n_lbl, ctx_sub=n_ctx, period_sub=n_period)
                ff = find_item(tgt, f_lbl, ctx_sub=f_ctx, period_sub="2025", exact_label=True)
                if nf and ff:
                    proposals.append(
                        {
                            "from_ids": [nf.id],
                            "to_ids": [ff.id],
                            "relation": MappingRelation.NOTE_TO_FACE.value,
                            "confidence": 0.97,
                            "rationale": "Note summary total ties to face statement line.",
                            "signs": {},
                        }
                    )

        elif task is MappingTaskType.FS_TO_TB:
            # Map CY Balance Sheet & IS lines to TB accounts by lead sheet / name
            fs_tb_rules: list[tuple[str, str, list[str], bool]] = [
                ("cash", "balance sheet", ["cash"], False),
                ("accounts receivable, net", "balance sheet", ["receivable", "allowance"], False),
                ("inventory", "balance sheet", ["inventory"], False),
                (
                    "property and equipment, net",
                    "balance sheet",
                    ["property", "equipment", "accumulated depreciation"],
                    False,
                ),
                ("accounts payable", "balance sheet", ["accounts payable"], True),
                ("operating lease liabilities", "balance sheet", ["lease"], True),
                ("long-term debt", "balance sheet", ["debt"], True),
                ("common stock", "balance sheet", ["common stock"], True),
                ("revenue", "income statement", ["revenue"], True),
                ("cost of goods sold", "income statement", ["cost of goods"], False),
                ("operating expenses", "income statement", ["operating expenses"], False),
                ("depreciation expense", "income statement", ["depreciation expense"], False),
                ("income tax expense", "income statement", ["income tax"], False),
            ]
            for fs_lbl, fs_ctx, kw_list, is_credit in fs_tb_rules:
                ff = find_item(src, fs_lbl, ctx_sub=fs_ctx, period_sub="2025", exact_label=True)
                if not ff:
                    continue
                matched_tb = [
                    tb
                    for tb in tgt
                    if any(kw in tb.label.lower() for kw in kw_list)
                    and not (
                        fs_lbl == "property and equipment, net" and "expense" in tb.label.lower()
                    )
                    and not (
                        fs_lbl == "accounts receivable, net" and "provision" in tb.label.lower()
                    )
                ]
                if matched_tb:
                    signs = {tb.id: -1 for tb in matched_tb} if is_credit else {}
                    proposals.append(
                        {
                            "from_ids": [ff.id],
                            "to_ids": [tb.id for tb in matched_tb],
                            "relation": MappingRelation.FS_TO_TB.value,
                            "confidence": 0.96,
                            "rationale": "Financial statement line maps to trial balance accounts.",
                            "signs": signs,
                        }
                    )

        elif task is MappingTaskType.PY_COMPARATIVE:
            for s_item in src:
                if "balance sheet" not in s_item.context.lower():
                    continue
                t_item = find_item(tgt, s_item.label, ctx_sub="balance sheet", exact_label=True)
                if t_item:
                    proposals.append(
                        {
                            "from_ids": [s_item.id],
                            "to_ids": [t_item.id],
                            "relation": MappingRelation.PY_COMPARATIVE.value,
                            "confidence": 0.99,
                            "rationale": "PY comparative agrees to prior year statement.",
                            "signs": {},
                        }
                    )

        elif task is MappingTaskType.SAME_CONCEPT:
            # Balance sheet equation (CY)
            tot_a = find_item(
                src, "total assets", ctx_sub="balance sheet", period_sub="2025", exact_label=True
            )
            tot_le = find_item(
                src,
                "total liabilities and equity",
                ctx_sub="balance sheet",
                period_sub="2025",
                exact_label=True,
            )
            if tot_a and tot_le:
                proposals.append(
                    {
                        "from_ids": [tot_a.id],
                        "to_ids": [tot_le.id],
                        "relation": MappingRelation.BALANCE_SHEET_EQUATION.value,
                        "confidence": 1.0,
                        "rationale": "Total assets equals total liabilities and equity.",
                        "signs": {},
                    }
                )

            # Net income agreement (IS -> Equity & CF)
            is_ni = find_item(
                src, "net income", ctx_sub="income statement", period_sub="2025", exact_label=True
            )
            eq_ni = find_item(
                src,
                "net income",
                ctx_sub="stockholders",
                period_sub="retained earnings",
                exact_label=True,
            )
            cf_ni = find_item(
                src, "net income", ctx_sub="cash flow", period_sub="2025", exact_label=True
            )
            if is_ni and eq_ni and cf_ni:
                proposals.append(
                    {
                        "from_ids": [is_ni.id],
                        "to_ids": [eq_ni.id, cf_ni.id],
                        "relation": MappingRelation.NET_INCOME_AGREEMENT.value,
                        "confidence": 0.99,
                        "rationale": "Net income agrees across income, equity, and cash flows.",
                        "signs": {},
                    }
                )

            # Ending & Beginning cash agreement (CF -> BS)
            cf_end = find_item(src, "ending cash", ctx_sub="cash flow", exact_label=True)
            bs_cash = find_item(
                src, "cash", ctx_sub="balance sheet", period_sub="2025", exact_label=True
            )
            if cf_end and bs_cash:
                proposals.append(
                    {
                        "from_ids": [cf_end.id],
                        "to_ids": [bs_cash.id],
                        "relation": MappingRelation.CASH_AGREEMENT.value,
                        "confidence": 0.99,
                        "rationale": "Ending cash on cash flow agrees to cash on balance sheet.",
                        "signs": {},
                        "subtype": "ending_cash",
                    }
                )

            cf_beg = find_item(src, "beginning cash", ctx_sub="cash flow", exact_label=True)
            bs_cash_py = find_item(
                src, "cash", ctx_sub="balance sheet", period_sub="2024", exact_label=True
            )
            if cf_beg and bs_cash_py:
                proposals.append(
                    {
                        "from_ids": [cf_beg.id],
                        "to_ids": [bs_cash_py.id],
                        "relation": MappingRelation.CASH_AGREEMENT.value,
                        "confidence": 0.99,
                        "rationale": "Beginning cash agrees to prior year balance sheet cash.",
                        "signs": {},
                        "subtype": "beginning_cash",
                    }
                )

            # Retained earnings roll-forward (Check 12)
            eq_open_re = find_item(
                src,
                "beginning balance",
                ctx_sub="stockholders",
                period_sub="retained earnings",
                exact_label=True,
            )
            eq_div_re = find_item(
                src,
                "dividends",
                ctx_sub="stockholders",
                period_sub="retained earnings",
                exact_label=True,
            )
            eq_end_re = find_item(
                src,
                "ending balance",
                ctx_sub="stockholders",
                period_sub="retained earnings",
                exact_label=True,
            )
            if eq_open_re and eq_ni and eq_div_re and eq_end_re:
                proposals.append(
                    {
                        "from_ids": [eq_open_re.id, eq_ni.id, eq_div_re.id],
                        "to_ids": [eq_end_re.id],
                        "relation": MappingRelation.RETAINED_EARNINGS.value,
                        "confidence": 0.98,
                        "rationale": "Retained earnings opening plus income less dividends.",
                        "signs": {},
                    }
                )

            # Depreciation agreement (Note 2 PPE -> CF & IS)
            n2_dep = find_item(src, "equipment (net)", ctx_sub="note 2", period_sub="depreciation")
            cf_dep = find_item(src, "depreciation", ctx_sub="cash flow", exact_label=True)
            is_dep = find_item(
                src,
                "depreciation expense",
                ctx_sub="income statement",
                period_sub="2025",
                exact_label=True,
            )
            if n2_dep and cf_dep and is_dep:
                proposals.append(
                    {
                        "from_ids": [n2_dep.id],
                        "to_ids": [cf_dep.id, is_dep.id],
                        "relation": MappingRelation.DEPRECIATION_AGREEMENT.value,
                        "confidence": 0.98,
                        "rationale": "Depreciation agrees across PPE note, cash flow, and IS.",
                        "signs": {n2_dep.id: -1},
                    }
                )

        # Pass through strict No-Numbers JSON validator just like a real LLM!
        raw_json = json.dumps({"mappings": proposals})
        return validate_mapping_response(raw_json, context)


@pytest.mark.parametrize(("company", "unit", "tolerance"), _COMPANIES)
@pytest.mark.parametrize("fmt", ["pdf", "docx", "xlsx"])
def test_e2e_synthetic_clean_and_planted_across_all_formats(
    company: str,
    unit: PresentationUnit,
    tolerance: Decimal,
    fmt: str,
    tmp_path: Path,
) -> None:
    provider = _StrictIDOnlySyntheticMapper()

    # 1. Clean variant MUST produce ZERO exceptions in PDF, DOCX, and XLSX
    clean_dir = _SYNTH / company / "clean"
    clean_out = tmp_path / f"{company}_{fmt}_clean"
    clean_run, clean_summary = execute_run(
        draft_fs=clean_dir / f"draft_fs.{fmt}",
        py_fs=clean_dir / f"py_fs.{fmt}",
        tb=clean_dir / "trial_balance.xlsx",
        aje=clean_dir / "ajes.xlsx",
        settings=RunSettings(
            reporting_date="2025-12-31",
            py_date="2024-12-31",
            unit=unit,
            tolerance=tolerance,
        ),
        out_dir=clean_out,
        provider=provider,
    )

    assert clean_summary.exceptions == 0, [
        (c.check_type.value, c.description, c.difference)
        for c in clean_run.checks
        if c.status is CheckStatus.EXCEPTION
    ]
    assert clean_summary.passed >= 20
    assert clean_summary.excel_path is not None
    assert clean_summary.marked_pdf_path is not None

    # Verify Excel workbook structure (9 exact sheets)
    wb = openpyxl.load_workbook(clean_summary.excel_path, data_only=False)
    assert tuple(wb.sheetnames) == SHEET_NAMES

    # Verify marked-up PDF has legend page + PY and LS- tickmarks
    pdf_doc = pymupdf.open(str(clean_summary.marked_pdf_path))
    try:
        assert pdf_doc.page_count >= 2
        legend_txt = pdf_doc[0].get_text("text")
        assert "not an audit" in legend_txt.lower()
        body_txt = "\n".join(pdf_doc[i].get_text("text") for i in range(1, pdf_doc.page_count))
        assert "PY" in body_txt
        assert re.search(r"LS-[A-Z]", body_txt) is not None
    finally:
        pdf_doc.close()

    # 2. Planted-errors variant MUST catch ALL 8 planted error types + rounding as PASS_ROUNDING
    planted_dir = _SYNTH / company / "planted_errors"
    planted_out = tmp_path / f"{company}_{fmt}_planted"
    planted_run, planted_summary = execute_run(
        draft_fs=planted_dir / f"draft_fs.{fmt}",
        py_fs=planted_dir / f"py_fs.{fmt}",
        tb=planted_dir / "trial_balance.csv",
        aje=planted_dir / "ajes.csv",
        settings=RunSettings(
            reporting_date="2025-12-31",
            py_date="2024-12-31",
            unit=unit,
            tolerance=tolerance,
        ),
        out_dir=planted_out,
        provider=provider,
    )

    exc_checks = [c for c in planted_run.checks if c.status is CheckStatus.EXCEPTION]
    exc_types = {c.check_type for c in exc_checks}
    rounding_checks = [c for c in planted_run.checks if c.status is CheckStatus.PASS_ROUNDING]

    # Exact exception count & types must match expected_exceptions.json (zero FP, zero FN)
    answer_key = json.loads((planted_dir / "expected_exceptions.json").read_text(encoding="utf-8"))
    expected_exc_list = answer_key["expected_exceptions"]
    required_caught = {CheckType(e["check_type"]) for e in expected_exc_list}
    assert exc_types == required_caught, (
        f"Mismatch: missed={required_caught - exc_types}, extra={exc_types - required_caught}"
    )
    assert len(exc_checks) == len(expected_exc_list), [
        (c.check_type.value, c.description, c.difference) for c in exc_checks
    ]
    actual_type_counts: dict[str, int] = {}
    for c in exc_checks:
        actual_type_counts[c.check_type.value] = actual_type_counts.get(c.check_type.value, 0) + 1
    expected_type_counts: dict[str, int] = {}
    for e in expected_exc_list:
        expected_type_counts[e["check_type"]] = expected_type_counts.get(e["check_type"], 0) + 1
    assert actual_type_counts == expected_type_counts

    # Rounding-only Note 5 revenue difference MUST be classified as PASS_ROUNDING, NOT exception
    assert len(rounding_checks) == 1
    assert rounding_checks[0].check_type is CheckType.NOTE_TO_FACE
    assert planted_summary.marked_pdf_path is not None
    assert planted_summary.excel_path is not None

    # Verify Excel scales values properly to presentation unit (no 1000x overstatement!)
    pwb = openpyxl.load_workbook(planted_summary.excel_path, data_only=True)
    assert pwb["Rounding Differences"]["H2"].value == -1

    # Verify exception annotations exist AND do NOT overlap any source figure bbox
    pdoc = pymupdf.open(str(planted_summary.marked_pdf_path))
    try:
        annot_count = sum(len(list(pdoc[i].annots() or [])) for i in range(1, pdoc.page_count))
        assert annot_count >= 1
        # Verify zero overlap between badge drawings/annotations and source figure bboxes
        for fig in planted_run.figures:
            if fig.source_location.document_id != "doc_draft":
                continue
            pg = fig.source_location.pdf_page
            bb = fig.source_location.pdf_bbox
            if pg is None or bb is None or pg >= pdoc.page_count:
                continue
            fig_rect = pymupdf.Rect(bb.x0, bb.y0, bb.x1, bb.y1)
            page = pdoc[pg]
            for annot in page.annots() or []:
                assert not fig_rect.intersects(annot.rect)
    finally:
        pdoc.close()
