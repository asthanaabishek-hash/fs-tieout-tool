"""Shared ingestion helpers: hashing, title classification, and DOCX/XLSX -> PDF conversion."""

from __future__ import annotations

import hashlib
import html
import re
import shutil
import subprocess
from pathlib import Path

import openpyxl
from docx import Document as DocxDocument
from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from tieout.model import FileFormat, StatementType


class ScannedPDFError(ValueError):
    """Raised when an input PDF contains no extractable text layer (scanned image PDF)."""


_NOTE_RE = re.compile(r"^note\s+(\d{1,2}[A-Za-z]?)\b[:.\-\u2013\u2014\s]*(.*)$", re.I)

_TOTAL_RE = re.compile(
    r"^(?:total\b|net\s+income\b|net\s+loss\b|ending\s+balance\b|ending\s+cash\b|"
    r"net\s+change\s+in\s+cash\b)",
    re.I,
)
_SUBTOTAL_RE = re.compile(
    r"^(?:gross\s+profit\b|operating\s+income\b|income\s+before\b|"
    r"operating\s+cash\s+flow\b|net\s+cash\s+(?:provided|used)\b|subtotal\b)",
    re.I,
)


def sha256_file(path: Path) -> str:
    """Compute hex SHA-256 hash of a file."""
    hasher = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def detect_file_format(path: Path) -> FileFormat:
    """Map file suffix to canonical FileFormat."""
    ext = path.suffix.lower().lstrip(".")
    mapping = {
        "pdf": FileFormat.PDF,
        "docx": FileFormat.DOCX,
        "xlsx": FileFormat.XLSX,
        "xlsm": FileFormat.XLSX,
        "csv": FileFormat.CSV,
    }
    if ext not in mapping:
        raise ValueError(f"Unsupported file format: {path.suffix!r} ({path.name})")
    return mapping[ext]


_IN_NOTE_CAPTION_RE = re.compile(
    r"^\s*(?:"
    r"(?:the\s+|a\s+|an\s+)?"
    r"(?:reconciliation\s+(?:of|to|with)\b"
    r"|(?:impact|effect|effects|location|classification|presentation|summary|"
    r"detail|details)\s+(?:of|on|in|to|with)\b)"
    r"|(?:the\s+)?(?:amounts?|assets?(?:\s+and\s+liabilities)?|liabilities|balances?)"
    r"\s+(?:recognized|recorded|reported|included|presented|reflected)\s+(?:in|on)\b"
    r"|supplemental\s+(?:(?:consolidated|condensed)\s+)?"
    r"(?:balance\s+sheet|income\s+statement|cash\s+flow)?\s*"
    r"(?:information|disclosures?|data)\b"
    r")"
    r"|\b(?:balance\s+sheet|income\s+statement|cash\s+flow)\s+"
    r"(?:classification|presentation|impact|reconciliation|disaggregation|"
    r"breakdown|detail|details|caption|captions|location|effect|effects)\b",
    re.I,
)


def classify_title(title: str) -> tuple[str, StatementType | None, str, str]:
    """Classify a heading/sheet title as a Note or a Statement."""
    clean = " ".join(title.strip().split())
    m_note = _NOTE_RE.match(clean)
    if m_note:
        return "note", None, m_note.group(1), m_note.group(2).strip() or clean

    low = clean.lower()
    # In-note captions ('Balance sheet classification', 'Income statement presentation', etc.)
    # are NOT face statement headings, whereas company names ('Impact Holdings, Inc. Balance
    # Sheets') and 'Statements of Cash Flows and Supplemental Disclosures' ARE face statements.
    if _IN_NOTE_CAPTION_RE.search(low):
        return "statement", StatementType.OTHER, "", clean
    if "balance sheet" in low or "financial position" in low:
        return "statement", StatementType.BALANCE_SHEET, "", clean
    if "comprehensive income" in low or "comprehensive loss" in low:
        return "statement", StatementType.COMPREHENSIVE_INCOME, "", clean
    if any(
        phrase in low
        for phrase in (
            "income statement",
            "statement of income",
            "statements of income",
            "statement of operations",
            "statements of operations",
            "statement of earnings",
            "statements of earnings",
            "profit and loss",
        )
    ):
        return "statement", StatementType.INCOME_STATEMENT, "", clean
    if "equity" in low or "stockholders" in low or "shareholders" in low or "members" in low:
        return "statement", StatementType.EQUITY, "", clean
    if "cash flow" in low:
        return "statement", StatementType.CASH_FLOW, "", clean
    return "statement", StatementType.OTHER, "", clean


def is_total_label(label: str) -> tuple[bool, bool]:
    """Return (is_total, is_subtotal) from row label heuristics."""
    clean = label.strip()
    if _TOTAL_RE.match(clean):
        return True, False
    if _SUBTOTAL_RE.match(clean):
        return False, True
    return False, False


def find_libreoffice() -> Path | None:
    """Locate headless LibreOffice (`soffice`) executable if installed."""
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return Path(found)
    candidates = [
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        Path("/usr/bin/soffice"),
        Path("/usr/local/bin/soffice"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ]
    for cand in candidates:
        if cand.exists():
            return cand
    return None


def convert_to_pdf(source_path: Path, output_pdf_path: Path) -> Path:
    """Convert DOCX or XLSX to PDF using headless LibreOffice, with pure-Python fallback."""
    output_pdf_path.parent.mkdir(parents=True, exist_ok=True)
    fmt = detect_file_format(source_path)
    if fmt is FileFormat.PDF:
        if source_path.resolve() != output_pdf_path.resolve():
            shutil.copy2(source_path, output_pdf_path)
        return output_pdf_path

    soffice = find_libreoffice()
    if soffice is not None:
        proc = subprocess.run(
            [
                str(soffice),
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_pdf_path.parent),
                str(source_path),
            ],
            capture_output=True,
            text=True,
            check=False,
            timeout=120,
        )
        converted = output_pdf_path.parent / f"{source_path.stem}.pdf"
        if proc.returncode == 0 and converted.exists():
            if converted.resolve() != output_pdf_path.resolve():
                shutil.move(str(converted), str(output_pdf_path))
            return output_pdf_path

    # Pure-Python deterministic fallback using ReportLab so conversion works everywhere
    if fmt is FileFormat.DOCX:
        return _fallback_docx_to_pdf(source_path, output_pdf_path)
    if fmt is FileFormat.XLSX:
        return _fallback_xlsx_to_pdf(source_path, output_pdf_path)
    raise ValueError(f"Cannot convert {fmt.value} to PDF.")


def _fallback_docx_to_pdf(source_path: Path, output_pdf_path: Path) -> Path:
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph

    doc = DocxDocument(str(source_path))
    styles = getSampleStyleSheet()
    story: list[object] = []

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            para = DocxParagraph(child, doc)
            text = para.text.strip()
            if not text:
                continue
            escaped = html.escape(text)
            style_name = (para.style.name if para.style else "") or ""
            if "Title" in style_name or "Heading 0" in style_name:
                story.append(Paragraph(escaped, styles["Title"]))
            elif "Heading 1" in style_name:
                story.append(Paragraph(escaped, styles["Heading1"]))
            elif "Heading 2" in style_name:
                story.append(Paragraph(escaped, styles["Heading2"]))
            else:
                story.append(Paragraph(escaped, styles["Normal"]))
        elif isinstance(child, CT_Tbl):
            tbl = DocxTable(child, doc)
            data = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
            if data:
                rl_table = Table(data, repeatRows=1, hAlign="LEFT")
                rl_table.setStyle(
                    TableStyle(
                        [
                            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                            ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                        ]
                    )
                )
                story.append(rl_table)
                story.append(Spacer(1, 10))

    if not story:
        story.append(Paragraph(source_path.name, styles["Normal"]))
    SimpleDocTemplate(str(output_pdf_path), pagesize=LETTER).build(story)
    return output_pdf_path


def _fallback_xlsx_to_pdf(source_path: Path, output_pdf_path: Path) -> Path:
    wb = openpyxl.load_workbook(source_path, data_only=True)
    styles = getSampleStyleSheet()
    story: list[object] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        story.append(Paragraph(html.escape(sheet_name), styles["Heading2"]))
        rows: list[list[str]] = []
        for raw_row in ws.iter_rows(values_only=True):
            if any(cell is not None and str(cell).strip() != "" for cell in raw_row):
                rows.append(["" if cell is None else str(cell) for cell in raw_row])
        if rows:
            # Emit leading single-cell banner rows as paragraphs above the table
            tbl_start = 0
            for idx, r in enumerate(rows):
                non_empty = [c for c in r if c.strip()]
                if len(non_empty) >= 2:
                    tbl_start = idx
                    break
                story.append(Paragraph(html.escape(" ".join(non_empty)), styles["Normal"]))
            table_rows = rows[tbl_start:]
            if table_rows:
                max_cols = max(len(r) for r in table_rows)
                norm_rows = [r + [""] * (max_cols - len(r)) for r in table_rows]
                rl_table = Table(norm_rows, repeatRows=1, hAlign="LEFT")
                rl_table.setStyle(
                    TableStyle(
                        [
                            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                            ("FONTSIZE", (0, 0), (-1, -1), 8),
                        ]
                    )
                )
                story.append(rl_table)
                story.append(Spacer(1, 12))

    if not story:
        story.append(Paragraph(source_path.name, styles["Normal"]))
    SimpleDocTemplate(str(output_pdf_path), pagesize=landscape(LETTER)).build(story)
    return output_pdf_path
