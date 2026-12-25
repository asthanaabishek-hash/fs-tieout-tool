"""Canonical constants shared across all tieout modules and outputs."""

from __future__ import annotations

SCHEMA_VERSION = "1.0.0"
TOOL_VERSION = "0.1.0"
DEFAULT_CONFIDENCE_THRESHOLD = 0.85

DISCLAIMER = "This tool is not an audit and does not replace professional judgment."

TICKMARK_LEGEND: tuple[tuple[str, str], ...] = (
    ("F", "Footed — column sums vertically to subtotal or total"),
    ("X", "Cross-cast — row sums horizontally across columns"),
    (
        "TB / LS-<ref>",
        "Agreed to Trial Balance account(s) or Lead Sheet reference (including posted AJEs)",
    ),
    ("PY", "Agreed to Prior Year financial statements"),
    ("N<n>", "Agreed to Note <n> (or face statement line agreed from Note <n>)"),
    (
        "=",
        "Agreed to identical figure elsewhere in the financial statements (internal consistency)",
    ),
    ("R", "Passed within rounding tolerance (rounding difference)"),
    ("!", "Exception — difference exceeds rounding tolerance (see annotation / Exceptions sheet)"),
    ("?", "Not performed — required input missing or mapping rejected"),
)
