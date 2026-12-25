"""Deterministic monetary number parser, unit detector, and column period classifier.

Never uses float for monetary values; always produces exact decimal.Decimal.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation

from tieout.model import ColumnPeriod, PresentationUnit

_DASH_CHARS = {"-", "\u2013", "\u2014", "\u2212", "--", "---"}

# Trailing footnote markers stuck to numbers, e.g. "1,234 (1)", "1,234[2]", "1,234*", "1,234a"
_TRAILING_NOTE_PARENS_RE = re.compile(r"\s*\((Note\s*\d+[A-Za-z]?|\d{1,2}|[a-z])\)\s*$", re.I)
_TRAILING_BRACKETS_RE = re.compile(r"\s*\[([A-Za-z0-9*†‡§]+)\]\s*$")
_TRAILING_SYMBOLS_RE = re.compile(r"([*†‡§¹²³⁴⁵⁶⁷⁸⁹⁰]+)\s*$")
_TRAILING_LETTER_RE = re.compile(r"(?<=\d)\s*([a-z])\s*$")

_SUPERSCRIPT_MAP = str.maketrans("¹²³⁴⁵⁶⁷⁸⁹⁰", "1234567890")

_NUMBER_BODY_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?$")
_DATE_LIKE_RE = re.compile(r"^\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4}$|^\d{4}-\d{2}-\d{2}$")
_YEAR_RE = re.compile(
    r"(?:(?<![A-Za-z0-9])(?=(?:19|20)\d{2}\b)"
    r"|\b(?:fye|fy|cy|py|ye)\s*"
    r"|\d{1,2}[/.\-]\d{1,2}[/.\-])"
    r"((?:19|20)\d{2}|\d{2})\b",
    re.I,
)


def _coerce_year(raw: str) -> int:
    """Convert a matched 2- or 4-digit year token into a full calendar year."""
    value = int(raw)
    if len(raw) == 2:
        return 2000 + value
    return value


def _years_in_header(header: str) -> list[int]:
    """Return years extracted from a single header in occurrence order."""
    return [_coerce_year(raw) for raw in _YEAR_RE.findall(header)]


_THOUSANDS_RE = re.compile(
    r"\bin\s+(?:\$\s*)?thousands\b|\bin\s+['\u2019]?000'?s?\b|\b000['\u2019]?s?\s+omitted\b"
    r"|\$\s*000s?\b|\(\s*(?:US\$|\$)?\s*['\u2019]?000['\u2019]?s?\s*\)"
    r"|\(\s*(?:US\$|\$)?\s*thousands\s*\)|\$\s*thousands\b|thousands\s+of\s+dollars",
    re.I,
)
_MILLIONS_RE = re.compile(
    r"\bin\s+(?:US\$|\$)?\s*millions\b|\(\s*(?:US\$|\$)\s*M\b\s*\)"
    r"|\(\s*(?:US\$|\$)?\s*millions\s*\)|millions\s+of\s+dollars|\$\s+in\s+millions\b"
    r"|\bmillions\s+omitted\b",
    re.I,
)


@dataclass(frozen=True)
class ParsedNumber:
    """Deterministic result of parsing a numeric table cell."""

    value: Decimal
    raw_text: str
    is_dash: bool = False
    is_percent: bool = False
    footnote_refs: list[str] = field(default_factory=list)


def parse_number(
    raw: str | int | Decimal | None,
    *,
    dash_as_zero: bool = True,
    allow_percent: bool = False,
) -> ParsedNumber | None:
    """Deterministically parse a monetary string/number into ParsedNumber(Decimal).

    Handles:
    - commas ("1,234,567.89")
    - accounting parentheses as negative ("(1,234)", "$(1,234)", "($1,234)")
    - leading or trailing minus ("-1,234", "1,234-")
    - dashes ("-", em-dash, en-dash, "$-") as zero (when dash_as_zero=True) or None
    - currency symbols ("$", "US$", "USD")
    - percentages ("12.5%") — skipped unless allow_percent=True
    - footnote markers stuck to numbers ("1,234*", "1,234[1]", "1,234 (2)", "1,234¹", "1,234a")
    """
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, float):
        raise TypeError(
            "Float values are prohibited for monetary parsing; use Decimal, int, or str."
        )
    if isinstance(raw, Decimal):
        if raw.is_nan() or raw.is_infinite():
            return None
        return ParsedNumber(value=raw, raw_text=str(raw))
    if isinstance(raw, int):
        return ParsedNumber(value=Decimal(raw), raw_text=str(raw))

    raw_text = str(raw).strip()
    if not raw_text:
        return None

    # Reject obvious dates
    if _DATE_LIKE_RE.match(raw_text):
        return None

    text = raw_text.replace("\u00a0", " ").strip()
    # Normalize unicode minus to ASCII hyphen except when checking standalone dashes
    footnote_refs: list[str] = []

    # Check percentage first
    is_percent = "%" in text
    if is_percent and not allow_percent:
        return None

    # Strip currency prefix/suffix early to inspect dashes cleanly
    no_curr = re.sub(r"\bUSD\b|US\$|\$", "", text, flags=re.I).strip()
    if no_curr in _DASH_CHARS:
        if dash_as_zero:
            return ParsedNumber(value=Decimal("0"), raw_text=raw_text, is_dash=True)
        return None

    # Extract trailing footnote references BEFORE checking parentheses for negative
    work = text
    while True:
        changed = False
        m_br = _TRAILING_BRACKETS_RE.search(work)
        if m_br:
            footnote_refs.append(m_br.group(1))
            work = work[: m_br.start()].strip()
            changed = True
            continue
        m_sym = _TRAILING_SYMBOLS_RE.search(work)
        if m_sym:
            ref = m_sym.group(1).translate(_SUPERSCRIPT_MAP)
            footnote_refs.append(ref)
            work = work[: m_sym.start()].strip()
            changed = True
            continue
        m_np = _TRAILING_NOTE_PARENS_RE.search(work)
        # Only strip trailing "(1)" if there is already a leading digit before it
        if m_np and re.search(r"\d", work[: m_np.start()]):
            footnote_refs.append(m_np.group(1))
            work = work[: m_np.start()].strip()
            changed = True
            continue
        m_let = _TRAILING_LETTER_RE.search(work)
        if m_let and not is_percent:
            footnote_refs.append(m_let.group(1))
            work = work[: m_let.start()].strip()
            changed = True
            continue
        if not changed:
            break

    footnote_refs.reverse()

    # Strip currency symbols & percent
    work = re.sub(r"\bUSD\b|US\$|\$", "", work, flags=re.I).strip()
    if is_percent:
        work = work.replace("%", "").strip()

    if work in _DASH_CHARS:
        if dash_as_zero:
            return ParsedNumber(
                value=Decimal("0"),
                raw_text=raw_text,
                is_dash=True,
                is_percent=is_percent,
                footnote_refs=footnote_refs,
            )
        return None

    # Detect negative via accounting parentheses or leading/trailing minus
    is_negative = False
    if work.startswith("(") and work.endswith(")"):
        is_negative = True
        work = work[1:-1].strip()
        work = re.sub(r"\bUSD\b|US\$|\$", "", work, flags=re.I).strip()
    elif work.endswith("-") and not work.startswith("-"):
        is_negative = True
        work = work[:-1].strip()

    work = work.replace("\u2212", "-").replace(" ", "")
    if not _NUMBER_BODY_RE.match(work):
        return None

    cleaned = work.replace(",", "")
    try:
        dec = Decimal(cleaned)
    except InvalidOperation:
        return None

    if is_negative and dec > Decimal("0"):
        dec = -dec
    elif is_negative and dec == Decimal("0"):
        dec = Decimal("0")

    return ParsedNumber(
        value=dec,
        raw_text=raw_text,
        is_dash=False,
        is_percent=is_percent,
        footnote_refs=footnote_refs,
    )


def detect_unit(
    text: str, default: PresentationUnit = PresentationUnit.DOLLARS
) -> PresentationUnit:
    """Detect presentation unit ('in thousands', 'in millions') from header/banner text."""
    if _MILLIONS_RE.search(text):
        return PresentationUnit.MILLIONS
    if _THOUSANDS_RE.search(text):
        return PresentationUnit.THOUSANDS
    return default


def extract_years(headers: list[str]) -> list[int]:
    """Return sorted descending distinct years found across table column headers."""
    years: set[int] = set()
    for header in headers:
        for year in _years_in_header(header):
            years.add(year)
    return sorted(years, reverse=True)


def classify_column_period(
    header: str,
    all_headers: list[str],
    *,
    reporting_year: int | None = None,
    py_year: int | None = None,
) -> ColumnPeriod:
    """Deterministically classify a column header as CY, PY, OPENING, MOVEMENT, CLOSING, TOTAL."""
    low = header.strip().lower()
    if not low:
        return ColumnPeriod.OTHER

    # Explicit opening cues ("January 1, 2025", "Beginning Balance") always mean OPENING.
    # Use word boundary on "1" so "January 10, 2025" does not match "January 1".
    if any(k in low for k in ("beginning", "opening")) or re.search(
        r"\bjan(?:uary)?\.?\s+1\b", low
    ):
        return ColumnPeriod.OPENING

    # Check explicit comparative years BEFORE "ending"/"closing" so headers like
    # "Year Ending December 31, 2024" classify accurately as PY/CY rather than CLOSING.
    header_years = _years_in_header(header)
    if header_years:
        year = max(header_years)
        if reporting_year is not None:
            if year == reporting_year:
                return ColumnPeriod.CY
            if py_year is not None and year == py_year:
                return ColumnPeriod.PY
            if year == reporting_year - 1:
                return ColumnPeriod.PY
            return ColumnPeriod.OTHER
        if py_year is not None and year == py_year:
            return ColumnPeriod.PY
        all_years = extract_years(all_headers)
        if all_years:
            if year == all_years[0]:
                return ColumnPeriod.CY
            if len(all_years) > 1 and year == all_years[1]:
                return ColumnPeriod.PY

    if any(k in low for k in ("ending", "closing")):
        return ColumnPeriod.CLOSING
    if any(
        k in low
        for k in (
            "addition",
            "disposal",
            "depreciation",
            "amortization",
            "movement",
            "draw",
            "repayment",
            "provision",
            "write-off",
            "change",
        )
    ):
        return ColumnPeriod.MOVEMENT
    if "total" in low:
        return ColumnPeriod.TOTAL
    if "prior" in low or low == "py":
        return ColumnPeriod.PY
    if "current" in low or low == "cy" or low == "amount":
        return ColumnPeriod.CY

    return ColumnPeriod.OTHER
