"""Dedicated unit tests for Trial Balance column-selection edge cases."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest

from tieout.ingest import ingest_trial_balance
from tieout.model import RunSettings

_CASH_AP = "1010,Cash,{a},{b},{c},{d}\n2010,AP,{e},{f},{g},{h}\n"


def _write_tb(tmp_path: Path, name: str, header: str, rows: str) -> Path:
    p = tmp_path / name
    p.write_text(f"Account,Name,{header}\n{rows}", encoding="utf-8")
    return p


def _balances(path: Path, *, reporting_year: int | None = None) -> dict[str, Decimal]:
    _doc, accts = ingest_trial_balance(path, reporting_year=reporting_year)
    return {a.number: a.balance for a in accts}


@pytest.mark.parametrize("reporting_year", [2025, None])
def test_dated_opening_balance_columns_keep_cy_drcr(
    tmp_path: Path, reporting_year: int | None
) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    for i, header in enumerate(
        (
            "Balance 12/31/2024,Current Year Debit,Current Year Credit,Balance 12/31/2025",
            "12/31/2024 Balance,YTD Debit,YTD Credit,12/31/2025 Balance",
        )
    ):
        p = _write_tb(tmp_path, f"dated_open_{reporting_year}_{i}.csv", header, rows)
        assert _balances(p, reporting_year=reporting_year) == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, header


def test_year_only_dated_opening_with_reporting_year(tmp_path: Path) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    p = _write_tb(
        tmp_path,
        "year_dated_open.csv",
        "2024 Balance,Current Debit,Current Credit,Balance",
        rows,
    )
    assert _balances(p, reporting_year=2025) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }
    # Without a reporting year, dated + undated balance columns stay ambiguous.
    with pytest.raises(ValueError):
        ingest_trial_balance(p)


def test_no_opening_col_preserves_current_year_drcr_invariant(tmp_path: Path) -> None:
    rows = "1010,Cash,100,0,77\n2010,AP,0,100,-77\n"
    p = _write_tb(
        tmp_path,
        "cy_drcr_invariant.csv",
        "Current Year Debit,Current Year Credit,2024 Balance",
        rows,
    )
    for reporting_year in (None, 2025):
        assert _balances(p, reporting_year=reporting_year) == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }, reporting_year


@pytest.mark.parametrize("reporting_year", [2025, None])
def test_jan1_opening_vs_explicit_ending_balance(
    tmp_path: Path, reporting_year: int | None
) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    p = _write_tb(
        tmp_path,
        f"jan1_ending_{reporting_year}.csv",
        "Balance 1/1/2025,Debit,Credit,Ending Balance",
        rows,
    )
    if reporting_year is None:
        # Dated Jan 1 vs undated Ending Balance is ambiguous without a reporting year.
        with pytest.raises(ValueError):
            ingest_trial_balance(p)
    else:
        assert _balances(p, reporting_year=reporting_year) == {
            "1010": Decimal("100"),
            "2010": Decimal("-100"),
        }


@pytest.mark.parametrize(
    "header",
    [
        "Balance 1/1/2025,Current Year Debit,Current Year Credit,Balance",
        "Balance 1/1/2025,Debit,Credit,Balance",
    ],
)
def test_jan1_opening_vs_undated_balance_uses_right_balance(tmp_path: Path, header: str) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    p = _write_tb(
        tmp_path,
        f"jan1_right_bal_{abs(hash(header))}.csv",
        header,
        rows,
    )
    assert _balances(p, reporting_year=2025) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }, header


@pytest.mark.parametrize("reporting_year", [2025, None])
def test_jan1_opening_vs_dated_ending_balance(tmp_path: Path, reporting_year: int | None) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    p = _write_tb(
        tmp_path,
        f"jan1_dated_end_{reporting_year}.csv",
        "Balance 1/1/2025,Debit,Credit,Balance 12/31/2025",
        rows,
    )
    assert _balances(p, reporting_year=reporting_year) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }


@pytest.mark.parametrize("reporting_year", [2025, None])
@pytest.mark.parametrize("header", ["Balance,Balance Adj", "Balance,Bal Adj"])
def test_balance_adj_suffix_excluded(
    tmp_path: Path, header: str, reporting_year: int | None
) -> None:
    rows = "1010,Cash,100,5\n2010,AP,-100,-5\n"
    p = _write_tb(
        tmp_path,
        f"bal_adj_{abs(hash((header, reporting_year)))}.csv",
        header,
        rows,
    )
    assert _balances(p, reporting_year=reporting_year) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }, header


@pytest.mark.parametrize("reporting_year", [2025, None])
def test_adj_balance_prefix_still_selected(tmp_path: Path, reporting_year: int | None) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    p = _write_tb(
        tmp_path,
        f"adj_bal_{reporting_year}.csv",
        "Unadj Bal,AJE Dr,AJE Cr,Adj Bal",
        rows,
    )
    assert _balances(p, reporting_year=reporting_year) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }


# ---------------------------------------------------------------------------
# Explicit user-specified TB column overrides
# ---------------------------------------------------------------------------


def test_explicit_balance_col_prefers_new_final_over_final(tmp_path: Path) -> None:
    p = _write_tb(
        tmp_path,
        "explicit_new_final.csv",
        "Final,New FINAL",
        "1010,Cash,100,250\n2010,AP,-100,-250\n",
    )
    _doc, accts = ingest_trial_balance(p, balance_col="New FINAL")
    assert {a.number: a.balance for a in accts} == {
        "1010": Decimal("250"),
        "2010": Decimal("-250"),
    }


@pytest.mark.parametrize("spec", ["col:D", "D", "column:d", " d "])
def test_explicit_balance_col_by_excel_letter(tmp_path: Path, spec: str) -> None:
    p = _write_tb(
        tmp_path,
        f"explicit_letter_{abs(hash(spec))}.csv",
        "Final,New FINAL",
        "1010,Cash,100,250\n2010,AP,-100,-250\n",
    )
    _doc, accts = ingest_trial_balance(p, balance_col=spec)
    assert {a.number: a.balance for a in accts} == {
        "1010": Decimal("250"),
        "2010": Decimal("-250"),
    }


def test_explicit_debit_and_credit_cols(tmp_path: Path) -> None:
    p = _write_tb(
        tmp_path,
        "explicit_drcr.csv",
        "My Dr,My Cr",
        "1010,Cash,250,0\n2010,AP,0,250\n",
    )
    _doc, accts = ingest_trial_balance(p, debit_col="My Dr", credit_col="My Cr")
    assert {a.number: a.balance for a in accts} == {
        "1010": Decimal("250"),
        "2010": Decimal("-250"),
    }


def test_explicit_col_errors_and_run_settings_validation(tmp_path: Path) -> None:
    p = _write_tb(
        tmp_path,
        "explicit_err.csv",
        "Final,New FINAL",
        "1010,Cash,100,250\n2010,AP,-100,-250\n",
    )
    with pytest.raises(ValueError, match="not found") as excinfo:
        ingest_trial_balance(p, balance_col="Nope")
    msg = str(excinfo.value)
    assert "A='Account'" in msg and "B='Name'" in msg
    assert "C='Final'" in msg and "D='New FINAL'" in msg

    with pytest.raises(ValueError, match="not both"):
        ingest_trial_balance(p, balance_col="New FINAL", debit_col="Final", credit_col="New FINAL")
    with pytest.raises(ValueError, match="provided together"):
        ingest_trial_balance(p, debit_col="Final")
    with pytest.raises(ValueError, match="provided together"):
        ingest_trial_balance(p, credit_col="New FINAL")
    with pytest.raises(ValueError, match="same column"):
        ingest_trial_balance(p, debit_col="Final", credit_col="Final")

    assert RunSettings(tb_balance_col="  New FINAL  ").tb_balance_col == "New FINAL"
    assert RunSettings(tb_debit_col=" My Dr ", tb_credit_col=" My Cr ").tb_debit_col == "My Dr"
    with pytest.raises(ValueError, match="not both"):
        RunSettings(tb_balance_col="New FINAL", tb_debit_col="My Dr", tb_credit_col="My Cr")
    with pytest.raises(ValueError, match="provided together"):
        RunSettings(tb_debit_col="My Dr")
    with pytest.raises(ValueError, match="provided together"):
        RunSettings(tb_credit_col="My Cr")


# ---------------------------------------------------------------------------
# 9bf88d0 TB regression fixes + secondary TB gaps
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("reporting_year", [2025, None])
@pytest.mark.parametrize(
    "header,rows",
    [
        (
            "Unadj Trial Balance,AJE Dr,AJE Cr,Adj Trial Balance",
            _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100),
        ),
        (
            "Balance,AJE Dr,AJE Cr,Adj Ending Balance",
            _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100),
        ),
        (
            "Unadj Balance,AJE Dr,AJE Cr,Balance (Adj)",
            _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100),
        ),
        ("Adj. TB Balance", "1010,Cash,100\n2010,AP,-100\n"),
        ("Adj 2025 Balance", "1010,Cash,100\n2010,AP,-100\n"),
        ("Adj 12/31/2025 Balance", "1010,Cash,100\n2010,AP,-100\n"),
        ("Balance (Adj)", "1010,Cash,100\n2010,AP,-100\n"),
        ("Adj Trial Balance", "1010,Cash,100\n2010,AP,-100\n"),
        ("Balance,Balance Adj", "1010,Cash,100,5\n2010,AP,-100,-5\n"),
        ("Balance,Bal Adj", "1010,Cash,100,5\n2010,AP,-100,-5\n"),
    ],
)
def test_tb_adj_balance_regressions(
    tmp_path: Path, header: str, rows: str, reporting_year: int | None
) -> None:
    p = _write_tb(
        tmp_path,
        f"tb_reg_{abs(hash((header, reporting_year)))}.csv",
        header,
        rows,
    )
    assert _balances(p, reporting_year=reporting_year) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }, header


@pytest.mark.parametrize("reporting_year", [2025, None])
def test_tb_dated_opening_without_balance_word(tmp_path: Path, reporting_year: int | None) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    p = _write_tb(
        tmp_path,
        f"tb_gap_a_{reporting_year}.csv",
        "12/31/2024,Current Year Debit,Current Year Credit,Balance",
        rows,
    )
    assert _balances(p, reporting_year=reporting_year) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }


@pytest.mark.parametrize("reporting_year", [2025, None])
def test_tb_jan1_opening_vs_yearless_dec31_balance(
    tmp_path: Path, reporting_year: int | None
) -> None:
    rows = _CASH_AP.format(a=50, b=60, c=10, d=100, e=-50, f=10, g=60, h=-100)
    p = _write_tb(
        tmp_path,
        f"tb_gap_b_{reporting_year}.csv",
        "Balance 1/1/2025,Current Year Debit,Current Year Credit,Balance 12/31",
        rows,
    )
    assert _balances(p, reporting_year=reporting_year) == {
        "1010": Decimal("100"),
        "2010": Decimal("-100"),
    }
