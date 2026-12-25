"""Shared deterministic math and helper utilities for the tie-out engine.

All monetary calculations use decimal.Decimal exclusively.
"""

from __future__ import annotations

from decimal import Decimal

from tieout.model import (
    AJE,
    AJEStatus,
    CheckResult,
    CheckStatus,
    CheckType,
    Figure,
    Mapping,
    PresentationUnit,
    SourceLocation,
    TBAccount,
    TieOutRun,
)


def evaluate_difference(
    expected: Decimal,
    actual: Decimal,
    tolerance: Decimal,
) -> tuple[Decimal, CheckStatus]:
    """Compare actual against expected using absolute rounding tolerance.

    Returns (difference, status) where difference = actual - expected.
    Strictly enforces Decimal inputs at runtime.
    """
    for name, val in (("expected", expected), ("actual", actual), ("tolerance", tolerance)):
        if not isinstance(val, Decimal):
            raise TypeError(
                f"Monetary parameter {name!r} must be Decimal, got {type(val).__name__}"
            )
    diff = actual - expected
    abs_diff = abs(diff)
    if abs_diff == Decimal("0"):
        return diff, CheckStatus.PASS
    if abs_diff <= tolerance:
        return diff, CheckStatus.PASS_ROUNDING
    return diff, CheckStatus.EXCEPTION


def resolve_tickmark(base_code: str, status: CheckStatus) -> str:
    """Resolve the displayed tickmark code from the check type's base code and outcome."""
    if status is CheckStatus.PASS:
        return base_code
    if status is CheckStatus.PASS_ROUNDING:
        return "R"
    if status is CheckStatus.EXCEPTION:
        return "!"
    return "?"


def compute_adjusted_tb(
    tb_accounts: list[TBAccount],
    ajes: list[AJE],
) -> dict[str, Decimal]:
    """Compute adjusted TB balances by applying ONLY posted AJEs on top of TB.

    Proposed-but-unposted AJEs are intentionally excluded from adjusted balances.
    Returns mapping of account_number -> adjusted signed Decimal balance
    (debit positive, credit negative).
    """
    balances: dict[str, Decimal] = {}
    for acct in tb_accounts:
        balances[acct.number] = balances.get(acct.number, Decimal("0")) + acct.balance

    for aje in ajes:
        if aje.status is not AJEStatus.POSTED:
            continue
        for line in aje.lines:
            balances[line.account_number] = (
                balances.get(line.account_number, Decimal("0")) + line.net_amount
            )

    return balances


def format_tb_reference(accounts: list[TBAccount]) -> tuple[str, list[str]]:
    """Build tickmark code and list of references (lead sheet or TB account range)."""
    lead_sheets = sorted(
        {
            acct.lead_sheet_ref.strip()
            for acct in accounts
            if acct.lead_sheet_ref and acct.lead_sheet_ref.strip()
        }
    )
    if lead_sheets and all(
        acct.lead_sheet_ref and acct.lead_sheet_ref.strip() for acct in accounts
    ):
        normalized = sorted(
            {ls if ls.upper().startswith("LS-") else f"LS-{ls}" for ls in lead_sheets}
        )
        code = ", ".join(normalized)
        return code, normalized

    numbers = sorted({acct.number for acct in accounts})
    if not numbers:
        return "TB", []
    if len(numbers) == 1:
        code = f"TB {numbers[0]}"
        return code, [code]
    if len(numbers) == 2:
        code = f"TB {numbers[0]}, {numbers[1]}"
        return code, [f"TB {n}" for n in numbers]
    # Compact range when 3+ accounts are mapped
    code = f"TB {numbers[0]}\u2013{numbers[-1]}"
    return code, [f"TB {n}" for n in numbers]


def signed_figure_dollars(fig: Figure, signs: dict[str, int]) -> Decimal:
    """Return a figure's whole-dollar Decimal value multiplied by its mapping sign (+1 or -1)."""
    sign = signs.get(fig.id, 1)
    return fig.value_in_dollars * Decimal(sign)


def collect_locations(figures: list[Figure]) -> list[SourceLocation]:
    """Collect non-null source locations for all figures involved in a check."""
    return [fig.source_location for fig in figures]


def resolve_figures(run: TieOutRun, ids: list[str]) -> list[Figure] | None:
    """Resolve figure IDs in order, returning None if any ID is missing."""
    resolved: list[Figure] = []
    for fid in ids:
        fig = run.figure_by_id(fid)
        if fig is None:
            return None
        resolved.append(fig)
    return resolved


def format_unit_amount(value: Decimal, unit: PresentationUnit) -> str:
    """Format a whole-dollar Decimal amount in the run's presentation unit."""
    scaled = value / unit.multiplier
    q = scaled.normalize()
    s = format(q, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def format_status_reason(
    status: CheckStatus,
    diff: Decimal,
    tolerance: Decimal,
    label: str,
    unit: PresentationUnit = PresentationUnit.DOLLARS,
) -> str:
    """Build the standardized human-readable reason for a check status."""
    if status is CheckStatus.PASS:
        return ""
    diff_s = format_unit_amount(diff, unit)
    tol_s = format_unit_amount(tolerance, unit)
    unit_s = f" ({unit.display_label})" if unit is not PresentationUnit.DOLLARS else ""
    if status is CheckStatus.PASS_ROUNDING:
        return f"Rounding difference of {diff_s} within tolerance of {tol_s}{unit_s}"
    return f"{label} exception: difference of {diff_s} exceeds tolerance of {tol_s}{unit_s}"


def make_not_performed(
    *,
    check_id: str,
    check_type: CheckType,
    description: str,
    reason: str,
    inputs: list[str] | None = None,
    figures: list[Figure] | None = None,
    mapping: Mapping | None = None,
) -> CheckResult:
    """Construct a standardized Not Performed CheckResult."""
    figs = figures or []
    return CheckResult(
        id=check_id,
        check_type=check_type,
        description=description,
        inputs=inputs or [],
        expected=None,
        actual=None,
        difference=None,
        status=CheckStatus.NOT_PERFORMED,
        reason=reason,
        figure_ids=[f.id for f in figs],
        locations=collect_locations(figs),
        mapping_id=mapping.id if mapping is not None else None,
        tickmark_code="?",
    )
