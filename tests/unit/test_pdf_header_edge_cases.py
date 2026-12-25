"""Dedicated unit tests for FY/date header parsing and in-note caption edge cases."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import openpyxl
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas

from tieout.ingest import ingest_pdf_fs, ingest_xlsx_fs
from tieout.ingest.common import classify_title
from tieout.ingest.numbers import classify_column_period, extract_years
from tieout.model import ColumnPeriod, StatementType


def _draw_standalone_table(
    pdf_path: Path,
    *,
    title: str,
    header: str,
    label: str,
    cy: str,
    py: str,
) -> None:
    """Draw a borderless two-year table for header variant matching `header`."""
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 10)
    c.drawString(50, 740, title)
    c.setFont("Helvetica-Bold", 10)
    if header == "For the 12 months ended":
        c.drawString(50, 720, header)
        c.drawRightString(380, 720, "2025")
        c.drawRightString(470, 720, "2024")
    else:
        parts = header.split(" | ")
        c.drawRightString(380, 720, parts[0])
        c.drawRightString(470, 720, parts[1])
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, label)
    c.drawRightString(380, 700, cy)
    c.drawRightString(470, 700, py)
    c.save()


def test_fy_date_year_headers_classified_as_cy_and_py() -> None:
    assert extract_years(["FY2025", "FY2024"]) == [2025, 2024]
    assert extract_years(["CY2025", "PY2024"]) == [2025, 2024]
    assert extract_years(["12/31/2025", "12/31/2024"]) == [2025, 2024]
    for hdr, expected in (
        ("FY2025", ColumnPeriod.CY),
        ("FY2024", ColumnPeriod.PY),
        ("CY2025", ColumnPeriod.CY),
        ("PY2024", ColumnPeriod.PY),
        ("12/31/2025", ColumnPeriod.CY),
        ("12/31/2024", ColumnPeriod.PY),
        ("2025", ColumnPeriod.CY),
    ):
        all_hdrs = ["FY2025", "FY2024"]
        if "12/" in hdr:
            all_hdrs = ["12/31/2025", "12/31/2024"]
        elif hdr in ("CY2025", "PY2024"):
            all_hdrs = ["CY2025", "PY2024"]
        assert classify_column_period(hdr, all_hdrs) is expected, hdr

    # Random alphanumeric-prefixed tokens must NOT be treated as years.
    assert extract_years(["acct2025"]) == []


def test_single_year_table_followed_by_multi_year_headers(tmp_path: Path) -> None:
    for idx, header in enumerate(
        (
            "FY2025 | FY2024",
            "12/31/2025 | 12/31/2024",
            "For the 12 months ended",
        )
    ):
        pdf_path = tmp_path / f"single_then_multi_{idx}.pdf"
        c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(50, 740, "Income Statement")
        c.setFont("Helvetica-Bold", 10)
        c.drawRightString(450, 720, "2025")
        c.setFont("Helvetica", 10)
        c.drawString(50, 700, "Revenue")
        c.drawRightString(450, 700, "5,000")
        c.setFont("Helvetica-Bold", 10)
        if header == "For the 12 months ended":
            c.drawString(50, 660, "For the 12 months ended")
            c.drawRightString(380, 660, "2025")
            c.drawRightString(470, 660, "2024")
        else:
            first, second = header.split(" | ")
            c.drawRightString(380, 660, first)
            c.drawRightString(470, 660, second)
        c.setFont("Helvetica", 10)
        c.drawString(50, 640, "Interest paid")
        c.drawRightString(380, 640, "400")
        c.drawRightString(470, 640, "300")
        c.save()

        bundle = ingest_pdf_fs(pdf_path, reporting_year=2025)
        rev = [(f.value, f.column) for f in bundle.figures if f.label == "Revenue"]
        assert rev == [(Decimal("5000"), ColumnPeriod.CY)], header

        interest = [(f.value, f.column) for f in bundle.figures if f.label == "Interest paid"]
        assert interest == [
            (Decimal("400"), ColumnPeriod.CY),
            (Decimal("300"), ColumnPeriod.PY),
        ], header

        # No year token may ever be emitted as a monetary figure.
        assert all(f.value not in (Decimal("2024"), Decimal("2025")) for f in bundle.figures), (
            header
        )


def test_standalone_multi_year_headers_in_borderless_pdf_and_xlsx(tmp_path: Path) -> None:
    for idx, header in enumerate(
        (
            "FY2025 | FY2024",
            "12/31/2025 | 12/31/2024",
            "For the 12 months ended",
        )
    ):
        pdf_path = tmp_path / f"standalone_pdf_{idx}.pdf"
        _draw_standalone_table(
            pdf_path,
            title="Income Statement",
            header=header,
            label="Interest paid",
            cy="400",
            py="300",
        )
        bundle = ingest_pdf_fs(pdf_path, reporting_year=2025)
        figs = [(f.value, f.column) for f in bundle.figures]
        assert figs == [
            (Decimal("400"), ColumnPeriod.CY),
            (Decimal("300"), ColumnPeriod.PY),
        ], header

    # XLSX: FY2025 / FY2024 columns must classify as CY / PY.
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Income Statement"
    ws.append(["Line Item", "FY2025", "FY2024"])
    ws.append(["Interest paid", 400, 300])
    xlsx_path = tmp_path / "fy_headers.xlsx"
    wb.save(xlsx_path)

    xbundle, _pdf = ingest_xlsx_fs(xlsx_path)
    xfigs = [(f.value, f.column) for f in xbundle.figures]
    assert xfigs == [
        (Decimal("400"), ColumnPeriod.CY),
        (Decimal("300"), ColumnPeriod.PY),
    ]


def test_in_note_captions_stay_in_note_and_genuine_face_titles_stay_face(
    tmp_path: Path,
) -> None:
    captions = (
        "Amounts recognized in the consolidated balance sheets",
        "Supplemental balance sheet information related to leases",
        "Supplemental consolidated balance sheet information",
        "Assets and liabilities recognized in the consolidated balance sheets",
        "The impact of adoption on the consolidated balance sheets",
        "Supplemental cash flow information related to leases",
    )
    for cap in captions:
        assert classify_title(cap)[1] is StatementType.OTHER, cap

    genuine_face_titles = (
        ("Impact Holdings, Inc. Balance Sheets", StatementType.BALANCE_SHEET),
        (
            "Impact Holdings, Inc. Consolidated Statements of Operations",
            StatementType.INCOME_STATEMENT,
        ),
        ("Apex Co Statements of Cash Flows and Supplemental Disclosures", StatementType.CASH_FLOW),
        (
            "Unaudited Condensed Combined Statements of Cash Flows and Supplemental Disclosure",
            StatementType.CASH_FLOW,
        ),
    )
    for title, expected in genuine_face_titles:
        assert classify_title(title)[1] is expected, title

    pdf_path = tmp_path / "note5_leases_captions.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    # Page 1: face Balance Sheet (1 table).
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Consolidated Balance Sheets")
    c.setFont("Helvetica-Bold", 10)
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Total assets")
    c.drawRightString(380, 700, "500")
    c.drawRightString(470, 700, "450")
    c.showPage()

    # One page per in-note caption under Note 5: Leases.
    for idx, cap in enumerate(captions):
        c.setFont("Helvetica-Bold", 11)
        c.drawString(50, 740, "Note 5: Leases")
        c.setFont("Helvetica-Bold", 10)
        c.drawString(50, 720, cap)
        c.drawRightString(380, 700, "2025")
        c.drawRightString(470, 700, "2024")
        c.setFont("Helvetica", 10)
        c.drawString(50, 680, f"Lease ROU asset {idx}")
        c.drawRightString(380, 680, str(250 + idx))
        c.drawRightString(470, 680, str(200 + idx))
        c.showPage()
    c.save()

    bundle = ingest_pdf_fs(pdf_path, reporting_year=2025)
    bs_stmts = [s for s in bundle.statements if s.statement_type is StatementType.BALANCE_SHEET]
    assert len(bs_stmts) == 1
    assert len(bs_stmts[0].table_ids) == 1
    assert not any(s.statement_type is StatementType.CASH_FLOW for s in bundle.statements)

    assert len(bundle.notes) == 1
    note5 = bundle.notes[0]
    assert note5.number == "5"
    assert len(note5.table_ids) == len(captions)
    note_figs = [f for f in bundle.figures if f.statement_or_note_id == note5.id]
    assert len(note_figs) == 2 * len(captions)


def test_date_valued_data_rows_inside_open_table_never_split_table(tmp_path: Path) -> None:
    pdf_path = tmp_path / "note7_debt_date_row.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Note 7: Long-term debt")
    c.setFont("Helvetica-Bold", 10)
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "Term loan")
    c.drawRightString(380, 700, "5,000")
    c.drawRightString(470, 700, "6,000")
    c.drawString(50, 680, "Maturity date")
    c.drawRightString(380, 680, "6/30/2028")
    c.drawString(50, 660, "Revolver")
    c.drawRightString(380, 660, "1,000")
    c.drawRightString(470, 660, "2,000")
    c.drawString(50, 640, "Total debt")
    c.drawRightString(380, 640, "6,000")
    c.drawRightString(470, 640, "8,000")
    c.save()

    bundle = ingest_pdf_fs(pdf_path, reporting_year=2025)
    assert len(bundle.tables) == 1
    assert len(bundle.notes) == 1
    note7 = bundle.notes[0]
    assert note7.number == "7"
    assert len(note7.table_ids) == 1

    figs = sorted(
        (f.label, f.value, f.column) for f in bundle.figures if f.statement_or_note_id == note7.id
    )
    assert figs == sorted(
        [
            ("Term loan", Decimal("5000"), ColumnPeriod.CY),
            ("Term loan", Decimal("6000"), ColumnPeriod.PY),
            ("Revolver", Decimal("1000"), ColumnPeriod.CY),
            ("Revolver", Decimal("2000"), ColumnPeriod.PY),
            ("Total debt", Decimal("6000"), ColumnPeriod.CY),
            ("Total debt", Decimal("8000"), ColumnPeriod.PY),
        ]
    )


def test_lease_date_valued_rows_preserve_all_two_date_and_single_date_rows(
    tmp_path: Path,
) -> None:
    pdf_path = tmp_path / "note5_lease_date_rows.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=LETTER)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(50, 740, "Note 5: Leases")
    c.setFont("Helvetica-Bold", 10)
    c.drawRightString(380, 720, "2025")
    c.drawRightString(470, 720, "2024")
    c.setFont("Helvetica", 10)
    c.drawString(50, 700, "ROU assets")
    c.drawRightString(380, 700, "1,000")
    c.drawRightString(470, 700, "900")
    c.drawString(50, 680, "Lease expiration date")
    c.drawRightString(380, 680, "12/31/2030")
    c.drawString(50, 660, "Lease liability")
    c.drawRightString(380, 660, "500")
    c.drawRightString(470, 660, "400")
    c.drawString(50, 640, "Maturity date")
    c.drawRightString(340, 640, "6/30/2028")
    c.drawRightString(470, 640, "6/30/2029")
    c.drawString(50, 620, "Total lease liabilities")
    c.drawRightString(380, 620, "800")
    c.drawRightString(470, 620, "700")
    c.save()

    bundle = ingest_pdf_fs(pdf_path, reporting_year=2025)
    assert len(bundle.tables) == 1
    assert len(bundle.notes) == 1
    note5 = bundle.notes[0]
    assert note5.number == "5"
    assert len(note5.table_ids) == 1

    figs = sorted(
        (f.label, f.value, f.column) for f in bundle.figures if f.statement_or_note_id == note5.id
    )
    assert figs == sorted(
        [
            ("ROU assets", Decimal("1000"), ColumnPeriod.CY),
            ("ROU assets", Decimal("900"), ColumnPeriod.PY),
            ("Lease liability", Decimal("500"), ColumnPeriod.CY),
            ("Lease liability", Decimal("400"), ColumnPeriod.PY),
            ("Total lease liabilities", Decimal("800"), ColumnPeriod.CY),
            ("Total lease liabilities", Decimal("700"), ColumnPeriod.PY),
        ]
    )
    assert all(
        f.value not in (Decimal("2028"), Decimal("2029"), Decimal("2030")) for f in bundle.figures
    )


def test_compact_fiscal_and_date_header_variants_classified_cy_py(tmp_path: Path) -> None:
    assert extract_years(["FY25", "FY24"]) == [2025, 2024]
    assert extract_years(["12/31/25", "12/31/24"]) == [2025, 2024]
    assert extract_years(["2025-12-31", "2024-12-31"]) == [2025, 2024]
    assert extract_years(["12.31.2025", "12.31.2024"]) == [2025, 2024]

    header_pairs = (
        ("FY25", "FY24"),
        ("12/31/25", "12/31/24"),
        ("2025-12-31", "2024-12-31"),
        ("12.31.2025", "12.31.2024"),
    )
    for cy_hdr, py_hdr in header_pairs:
        all_hdrs = [cy_hdr, py_hdr]
        assert classify_column_period(cy_hdr, all_hdrs) is ColumnPeriod.CY, cy_hdr
        assert classify_column_period(py_hdr, all_hdrs) is ColumnPeriod.PY, py_hdr

    for idx, header in enumerate(
        (
            "FY25 | FY24",
            "12/31/25 | 12/31/24",
            "2025-12-31 | 2024-12-31",
            "12.31.2025 | 12.31.2024",
        )
    ):
        pdf_path = tmp_path / f"compact_headers_{idx}.pdf"
        _draw_standalone_table(
            pdf_path,
            title="Income Statement",
            header=header,
            label="Interest paid",
            cy="400",
            py="300",
        )
        bundle = ingest_pdf_fs(pdf_path, reporting_year=2025)
        figs = [(f.value, f.column) for f in bundle.figures]
        assert figs == [
            (Decimal("400"), ColumnPeriod.CY),
            (Decimal("300"), ColumnPeriod.PY),
        ], header
