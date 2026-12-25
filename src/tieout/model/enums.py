"""Canonical enumerations for the tieout data model (FROZEN v1.0.0)."""

from __future__ import annotations

from decimal import Decimal
from enum import StrEnum


class DocumentKind(StrEnum):
    DRAFT_FS = "draft_fs"
    PY_FS = "py_fs"
    TRIAL_BALANCE = "trial_balance"
    AJE = "aje"
    ACCOUNTING_POLICIES = "accounting_policies"


class FileFormat(StrEnum):
    PDF = "pdf"
    DOCX = "docx"
    XLSX = "xlsx"
    CSV = "csv"


class PresentationUnit(StrEnum):
    DOLLARS = "dollars"
    THOUSANDS = "thousands"
    MILLIONS = "millions"

    @property
    def multiplier(self) -> Decimal:
        if self is PresentationUnit.DOLLARS:
            return Decimal("1")
        if self is PresentationUnit.THOUSANDS:
            return Decimal("1000")
        return Decimal("1000000")

    @property
    def display_label(self) -> str:
        if self is PresentationUnit.DOLLARS:
            return "Whole dollars ($)"
        if self is PresentationUnit.THOUSANDS:
            return "In thousands ($000s)"
        return "In millions ($M)"


class StatementType(StrEnum):
    BALANCE_SHEET = "balance_sheet"
    INCOME_STATEMENT = "income_statement"
    COMPREHENSIVE_INCOME = "comprehensive_income"
    EQUITY = "equity"
    CASH_FLOW = "cash_flow"
    OTHER = "other"


class ColumnPeriod(StrEnum):
    CY = "cy"
    PY = "py"
    OPENING = "opening"
    MOVEMENT = "movement"
    CLOSING = "closing"
    TOTAL = "total"
    OTHER = "other"


class AJEStatus(StrEnum):
    POSTED = "posted"
    PROPOSED = "proposed"


class MappingRelation(StrEnum):
    FS_TO_TB = "fs_to_tb"
    NOTE_TO_FACE = "note_to_face"
    PY_COMPARATIVE = "py_comparative"
    SAME_AS = "same_as"
    FOOTING = "footing"
    CROSS_CAST = "cross_cast"
    BALANCE_SHEET_EQUATION = "balance_sheet_equation"
    ROLLFORWARD = "rollforward"
    RETAINED_EARNINGS = "retained_earnings"
    CASH_AGREEMENT = "cash_agreement"
    NET_INCOME_AGREEMENT = "net_income_agreement"
    DEPRECIATION_AGREEMENT = "depreciation_agreement"


class DecisionSource(StrEnum):
    AI = "ai"
    HUMAN = "human"


class MappingStatus(StrEnum):
    ACCEPTED = "accepted"
    PENDING_REVIEW = "pending_review"
    REJECTED = "rejected"


class CheckType(StrEnum):
    FOOTING = "footing"
    CROSS_CAST = "cross_cast"
    NOTE_TO_FACE = "note_to_face"
    FS_TO_TB = "fs_to_tb"
    TB_INTEGRITY = "tb_integrity"
    PY_COMPARATIVE = "py_comparative"
    BALANCE_SHEET_BALANCE = "balance_sheet_balance"
    NET_INCOME_AGREEMENT = "net_income_agreement"
    CASH_AGREEMENT = "cash_agreement"
    ROLLFORWARD = "rollforward"
    DEPRECIATION_AGREEMENT = "depreciation_agreement"
    RETAINED_EARNINGS = "retained_earnings"
    SAME_AS = "same_as"


class CheckStatus(StrEnum):
    PASS = "pass"
    PASS_ROUNDING = "pass_rounding"
    EXCEPTION = "exception"
    NOT_PERFORMED = "not_performed"

    @property
    def display_label(self) -> str:
        labels = {
            CheckStatus.PASS: "Pass",
            CheckStatus.PASS_ROUNDING: "Pass (rounding difference)",
            CheckStatus.EXCEPTION: "Exception",
            CheckStatus.NOT_PERFORMED: "Not performed",
        }
        return labels[self]


class MappingTaskType(StrEnum):
    FS_TO_TB = "fs_to_tb"
    NOTE_TO_FACE = "note_to_face"
    PY_COMPARATIVE = "py_comparative"
    SAME_CONCEPT = "same_concept"
    TABLE_STRUCTURE = "table_structure"
