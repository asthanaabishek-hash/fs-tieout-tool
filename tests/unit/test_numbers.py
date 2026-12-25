"""Exhaustive unit tests for deterministic number parsing, unit detection, and columns (M3)."""

from __future__ import annotations

from decimal import Decimal

import pytest

from tieout.ingest.numbers import (
    classify_column_period,
    detect_unit,
    extract_years,
    parse_number,
)
from tieout.model import ColumnPeriod, PresentationUnit


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("1,234", Decimal("1234")),
        ("1,234,567.89", Decimal("1234567.89")),
        ("$1,234", Decimal("1234")),
        ("US$ 50,000.25", Decimal("50000.25")),
        ("USD 999", Decimal("999")),
        ("(1,234)", Decimal("-1234")),
        ("$(1,234)", Decimal("-1234")),
        ("($1,234.50)", Decimal("-1234.50")),
        ("(0)", Decimal("0")),
        ("-1,234", Decimal("-1234")),
        ("1,234-", Decimal("-1234")),
        ("\u2212500", Decimal("-500")),
        ("0", Decimal("0")),
        (42000, Decimal("42000")),
        (Decimal("123.45"), Decimal("123.45")),
    ],
)
def test_parse_number_standard_and_negative_formats(
    raw: str | int | Decimal, expected: Decimal
) -> None:
    parsed = parse_number(raw)
    assert parsed is not None
    assert parsed.value == expected
    assert isinstance(parsed.value, Decimal)


@pytest.mark.parametrize("raw", ["-", "\u2014", "\u2013", "$-", "$ \u2014", "--"])
def test_parse_number_dashes(raw: str) -> None:
    as_zero = parse_number(raw, dash_as_zero=True)
    assert as_zero is not None
    assert as_zero.value == Decimal("0")
    assert as_zero.is_dash is True

    as_blank = parse_number(raw, dash_as_zero=False)
    assert as_blank is None


@pytest.mark.parametrize(
    ("raw", "expected_val", "expected_refs"),
    [
        ("1,234*", Decimal("1234"), ["*"]),
        ("1,234†", Decimal("1234"), ["†"]),
        ("1,234[2]", Decimal("1234"), ["2"]),
        ("1,234 (1)", Decimal("1234"), ["1"]),
        ("1,234 (Note 4)", Decimal("1234"), ["Note 4"]),
        ("(2,500)*", Decimal("-2500"), ["*"]),
        ("9,800¹", Decimal("9800"), ["1"]),
        ("3,400a", Decimal("3400"), ["a"]),
    ],
)
def test_parse_number_footnote_markers(
    raw: str, expected_val: Decimal, expected_refs: list[str]
) -> None:
    parsed = parse_number(raw)
    assert parsed is not None
    assert parsed.value == expected_val
    assert parsed.footnote_refs == expected_refs


def test_parse_number_percentages_and_non_numbers() -> None:
    assert parse_number("12.5%") is None
    pct = parse_number("12.5%", allow_percent=True)
    assert pct is not None
    assert pct.value == Decimal("12.5")
    assert pct.is_percent is True

    for non_num in ("", "   ", None, "Cash", "12/31/2025", "2025-12-31", "Note 4", True):
        assert parse_number(non_num) is None  # type: ignore[arg-type]


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("Balance Sheet (in thousands)", PresentationUnit.THOUSANDS),
        ("Draft Financial Statements (In thousands ($000s))", PresentationUnit.THOUSANDS),
        ("Amounts in thousands of dollars", PresentationUnit.THOUSANDS),
        ("Consolidated Statements of Income (in millions)", PresentationUnit.MILLIONS),
        ("($M)", PresentationUnit.MILLIONS),
        ("Balance Sheet (Whole dollars)", PresentationUnit.DOLLARS),
    ],
)
def test_detect_unit(text: str, expected: PresentationUnit) -> None:
    assert detect_unit(text) is expected


def test_classify_column_period() -> None:
    headers = ["2025", "2024"]
    assert extract_years(headers) == [2025, 2024]
    assert classify_column_period("2025", headers) is ColumnPeriod.CY
    assert classify_column_period("2024", headers) is ColumnPeriod.PY
    assert (
        classify_column_period("December 31, 2025", ["December 31, 2025", "December 31, 2024"])
        is ColumnPeriod.CY
    )
    assert (
        classify_column_period("Opening", ["Opening", "Additions", "Closing"])
        is ColumnPeriod.OPENING
    )
    assert (
        classify_column_period("Additions", ["Opening", "Additions", "Closing"])
        is ColumnPeriod.MOVEMENT
    )
    assert (
        classify_column_period("Depreciation", ["Opening", "Depreciation", "Closing"])
        is ColumnPeriod.MOVEMENT
    )
    assert (
        classify_column_period("Closing", ["Opening", "Additions", "Closing"])
        is ColumnPeriod.CLOSING
    )
    assert (
        classify_column_period("Total Equity", ["Common Stock", "Total Equity"])
        is ColumnPeriod.TOTAL
    )
