"""Frozen canonical data model for tieout (v1.0.0).

All monetary values use decimal.Decimal and reject float inputs.
All modules (ingest, mapping, engine, outputs, web, synthetic tests) build against
these schemas without modification.
"""

from __future__ import annotations

import json
import os
import tempfile
from datetime import UTC, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Annotated, Any

from pydantic import (
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    field_validator,
    model_validator,
)

from tieout.model.constants import (
    DEFAULT_CONFIDENCE_THRESHOLD,
    SCHEMA_VERSION,
    TOOL_VERSION,
)
from tieout.model.enums import (
    AJEStatus,
    CheckStatus,
    CheckType,
    ColumnPeriod,
    DecisionSource,
    DocumentKind,
    FileFormat,
    MappingRelation,
    MappingStatus,
    MappingTaskType,
    PresentationUnit,
    StatementType,
)


def _validate_money_decimal(value: Any) -> Decimal:
    """Strictly convert monetary inputs to Decimal, rejecting floats and bools."""
    if isinstance(value, bool):
        raise ValueError("Boolean values are not valid monetary amounts.")
    if isinstance(value, float):
        raise ValueError(
            "Float values are prohibited for monetary amounts; use Decimal, int, or str."
        )
    if isinstance(value, Decimal):
        if value.is_nan() or value.is_infinite():
            raise ValueError("Monetary Decimal cannot be NaN or Infinite.")
        return value
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, str):
        stripped = value.strip()
        try:
            dec = Decimal(stripped)
        except InvalidOperation as exc:
            raise ValueError(f"Invalid Decimal monetary value: {value!r}") from exc
        if dec.is_nan() or dec.is_infinite():
            raise ValueError("Monetary Decimal cannot be NaN or Infinite.")
        return dec
    raise ValueError(f"Unsupported monetary value type: {type(value).__name__}")


MoneyDecimal = Annotated[Decimal, BeforeValidator(_validate_money_decimal)]


class BoundingBox(BaseModel):
    """PDF page bounding box in PDF points (origin top-left or standard pdfplumber coords)."""

    model_config = ConfigDict(extra="forbid")

    x0: float
    y0: float
    x1: float
    y1: float


class SourceLocation(BaseModel):
    """Exact source coordinates for a figure, account, or AJE line."""

    model_config = ConfigDict(extra="forbid")

    document_id: str
    file_name: str
    page: int | None = None
    bbox: BoundingBox | None = None
    sheet: str | None = None
    cell: str | None = None
    docx_paragraph_index: int | None = None
    docx_table_index: int | None = None
    docx_row_index: int | None = None
    docx_col_index: int | None = None
    rendered_pdf_page: int | None = None
    rendered_pdf_bbox: BoundingBox | None = None

    @property
    def pdf_page(self) -> int | None:
        return self.page if self.page is not None else self.rendered_pdf_page

    @property
    def pdf_bbox(self) -> BoundingBox | None:
        return self.bbox if self.bbox is not None else self.rendered_pdf_bbox

    def short_ref(self) -> str:
        """Human-readable compact location label."""
        if self.sheet and self.cell:
            return f"{self.file_name}:{self.sheet}!{self.cell}"
        if self.page is not None:
            return f"{self.file_name}:p.{self.page}"
        if self.docx_table_index is not None:
            return (
                f"{self.file_name}:tbl{self.docx_table_index}"
                f"[r{self.docx_row_index},c{self.docx_col_index}]"
            )
        return self.file_name


class Document(BaseModel):
    """Metadata and integrity hash for an ingested input file."""

    model_config = ConfigDict(extra="forbid")

    id: str
    kind: DocumentKind
    file_name: str
    file_path: str
    file_format: FileFormat
    sha256: str
    ingested_at: datetime = Field(default_factory=lambda: datetime.now(UTC))
    page_count: int | None = None
    metadata: dict[str, Any] = Field(default_factory=dict)


class Column(BaseModel):
    """A column within a financial statement or note table."""

    model_config = ConfigDict(extra="forbid")

    id: str
    index: int
    header: str
    period: ColumnPeriod = ColumnPeriod.OTHER
    unit: PresentationUnit | None = None


class Row(BaseModel):
    """A row within a financial statement or note table."""

    model_config = ConfigDict(extra="forbid")

    id: str
    index: int
    label: str
    indent_level: int = 0
    section: str = ""
    is_total: bool = False
    is_subtotal: bool = False
    is_header: bool = False
    figure_ids: list[str] = Field(default_factory=list)


class Table(BaseModel):
    """A structured table inside a Statement or Note."""

    model_config = ConfigDict(extra="forbid")

    id: str
    title: str = ""
    document_id: str
    statement_or_note_id: str = ""
    unit: PresentationUnit = PresentationUnit.DOLLARS
    columns: list[Column] = Field(default_factory=list)
    rows: list[Row] = Field(default_factory=list)
    page: int | None = None
    sheet: str | None = None


class Statement(BaseModel):
    """A primary face financial statement."""

    model_config = ConfigDict(extra="forbid")

    id: str
    document_id: str
    statement_type: StatementType
    title: str
    unit: PresentationUnit = PresentationUnit.DOLLARS
    table_ids: list[str] = Field(default_factory=list)
    pages: list[int] = Field(default_factory=list)


class Note(BaseModel):
    """A footnote / disclosure note to the financial statements."""

    model_config = ConfigDict(extra="forbid")

    id: str
    document_id: str
    number: str
    title: str
    text: str = ""
    table_ids: list[str] = Field(default_factory=list)
    pages: list[int] = Field(default_factory=list)


class Figure(BaseModel):
    """The atomic monetary figure extracted from a source document."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)

    id: str
    value: MoneyDecimal
    raw_text: str = ""
    column: ColumnPeriod = ColumnPeriod.CY
    column_header: str = ""
    label: str
    section: str = ""
    statement_or_note_id: str = ""
    table_id: str = ""
    row_id: str = ""
    col_id: str = ""
    source_location: SourceLocation
    unit: PresentationUnit = PresentationUnit.DOLLARS
    is_total: bool = False
    is_subtotal: bool = False
    footnote_refs: list[str] = Field(default_factory=list)
    note_ref: str | None = None

    @property
    def value_in_dollars(self) -> Decimal:
        """Return value scaled to whole dollars."""
        return self.value * self.unit.multiplier


class TBAccount(BaseModel):
    """A single account row from the current-year Trial Balance."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)

    id: str
    number: str
    name: str
    balance: MoneyDecimal
    debit: MoneyDecimal = Decimal("0")
    credit: MoneyDecimal = Decimal("0")
    lead_sheet_ref: str | None = None
    source_location: SourceLocation | None = None


class AJELine(BaseModel):
    """One debit or credit line within an Adjusting Journal Entry."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)

    account_number: str
    account_name: str = ""
    debit: MoneyDecimal = Decimal("0")
    credit: MoneyDecimal = Decimal("0")
    description: str = ""
    source_location: SourceLocation | None = None

    @property
    def net_amount(self) -> Decimal:
        """Signed effect (debit positive, credit negative)."""
        return self.debit - self.credit


class AJE(BaseModel):
    """An Adjusting Journal Entry booked after the TB was pulled."""

    model_config = ConfigDict(extra="forbid")

    id: str
    entry_number: str
    description: str = ""
    status: AJEStatus = AJEStatus.POSTED
    lines: list[AJELine] = Field(default_factory=list)


class Mapping(BaseModel):
    """An ID-to-ID relationship decided by AI or confirmed/edited by a human."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)

    id: str
    from_ids: list[str]
    to_ids: list[str]
    relation: MappingRelation
    confidence: float = Field(ge=0.0, le=1.0)
    decided_by: DecisionSource = DecisionSource.AI
    status: MappingStatus = MappingStatus.ACCEPTED
    rationale: str = ""
    decided_at: datetime = Field(default_factory=lambda: datetime.now(UTC))
    signs: dict[str, int] = Field(default_factory=dict)
    metadata: dict[str, Any] = Field(default_factory=dict)

    @field_validator("signs")
    @classmethod
    def _validate_signs(cls, value: dict[str, int]) -> dict[str, int]:
        for key, sign in value.items():
            if sign not in (-1, 1):
                raise ValueError(f"Sign for {key!r} must be 1 or -1, got {sign!r}")
        return value


class CheckResult(BaseModel):
    """Deterministic output of a single tie-out check."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)

    id: str
    check_type: CheckType
    description: str
    inputs: list[str] = Field(default_factory=list)
    expected: MoneyDecimal | None = None
    actual: MoneyDecimal | None = None
    difference: MoneyDecimal | None = None
    status: CheckStatus
    reason: str = ""
    figure_ids: list[str] = Field(default_factory=list)
    locations: list[SourceLocation] = Field(default_factory=list)
    mapping_id: str | None = None
    tickmark_code: str = ""
    tb_refs: list[str] = Field(default_factory=list)
    metadata: dict[str, Any] = Field(default_factory=dict)


class RunSettings(BaseModel):
    """User configuration for a tie-out run."""

    model_config = ConfigDict(extra="forbid", validate_assignment=True)

    reporting_date: str = ""
    py_date: str = ""
    unit: PresentationUnit = PresentationUnit.DOLLARS
    tolerance: MoneyDecimal = Decimal("1")
    confidence_threshold: float = Field(default=DEFAULT_CONFIDENCE_THRESHOLD, ge=0.0, le=1.0)
    provider: str = "ollama"
    model: str = ""
    tb_balance_col: str = ""
    tb_debit_col: str = ""
    tb_credit_col: str = ""
    ocr_backend: str = ""
    ocr_command: str = ""

    @field_validator("tolerance")
    @classmethod
    def _validate_tolerance(cls, value: Decimal) -> Decimal:
        if value < Decimal("0"):
            raise ValueError("Rounding tolerance must be non-negative.")
        return value

    @model_validator(mode="after")
    def _validate_tb_column_overrides(self) -> RunSettings:
        balance = self.tb_balance_col.strip()
        debit = self.tb_debit_col.strip()
        credit = self.tb_credit_col.strip()
        self.__dict__["tb_balance_col"] = balance
        self.__dict__["tb_debit_col"] = debit
        self.__dict__["tb_credit_col"] = credit
        if balance and (debit or credit):
            raise ValueError(
                "Specify either tb_balance_col OR tb_debit_col + tb_credit_col, not both."
            )
        if bool(debit) != bool(credit):
            raise ValueError("Both tb_debit_col and tb_credit_col must be provided together.")
        return self

    @model_validator(mode="after")
    def _validate_ocr_settings(self) -> RunSettings:
        backend = self.ocr_backend.strip().lower()
        command = self.ocr_command.strip()
        if command and backend not in ("", "command"):
            raise ValueError(
                "ocr_command can only be provided when ocr_backend is 'command' "
                "(or left empty to auto-select the command backend)."
            )
        if backend == "command" and not command:
            raise ValueError("ocr_backend='command' requires a non-empty ocr_command.")
        if command and not backend:
            backend = "command"
        self.__dict__["ocr_backend"] = backend
        self.__dict__["ocr_command"] = command
        return self


class TieOutRun(BaseModel):
    """Top-level canonical bundle representing a complete tie-out run."""

    model_config = ConfigDict(extra="forbid")

    schema_version: str = SCHEMA_VERSION
    tool_version: str = TOOL_VERSION
    run_id: str
    created_at: datetime = Field(default_factory=lambda: datetime.now(UTC))
    settings: RunSettings = Field(default_factory=RunSettings)
    documents: list[Document] = Field(default_factory=list)
    statements: list[Statement] = Field(default_factory=list)
    notes: list[Note] = Field(default_factory=list)
    tables: list[Table] = Field(default_factory=list)
    figures: list[Figure] = Field(default_factory=list)
    tb_accounts: list[TBAccount] = Field(default_factory=list)
    ajes: list[AJE] = Field(default_factory=list)
    mappings: list[Mapping] = Field(default_factory=list)
    checks: list[CheckResult] = Field(default_factory=list)

    def figure_by_id(self, figure_id: str) -> Figure | None:
        return next((f for f in self.figures if f.id == figure_id), None)

    def tb_by_id(self, tb_id: str) -> TBAccount | None:
        return next((a for a in self.tb_accounts if a.id == tb_id), None)

    def tb_by_number(self, number: str) -> TBAccount | None:
        return next((a for a in self.tb_accounts if a.number == number), None)

    def table_by_id(self, table_id: str) -> Table | None:
        return next((t for t in self.tables if t.id == table_id), None)

    def statement_by_id(self, statement_id: str) -> Statement | None:
        return next((s for s in self.statements if s.id == statement_id), None)

    def note_by_id(self, note_id: str) -> Note | None:
        return next((n for n in self.notes if n.id == note_id), None)

    def document_by_kind(self, kind: DocumentKind) -> Document | None:
        return next((d for d in self.documents if d.kind == kind), None)

    def has_document(self, kind: DocumentKind) -> bool:
        return self.document_by_kind(kind) is not None

    def save(self, path: Path) -> Path:
        path.parent.mkdir(parents=True, exist_ok=True)
        payload = self.model_dump_json(indent=2)
        tmp_path: Path | None = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="w",
                encoding="utf-8",
                dir=path.parent,
                prefix=f".{path.name}.",
                suffix=".tmp",
                delete=False,
            ) as tmp:
                tmp_path = Path(tmp.name)
                tmp.write(payload)
                tmp.flush()
                os.fsync(tmp.fileno())
            os.replace(tmp_path, path)
        except BaseException:
            if tmp_path is not None:
                tmp_path.unlink(missing_ok=True)
            raise
        return path

    @classmethod
    def load(cls, path: Path) -> TieOutRun:
        return cls.model_validate_json(path.read_text(encoding="utf-8"))

    @classmethod
    def export_json_schema(cls, path: Path | None = None) -> dict[str, Any]:
        schema = cls.model_json_schema()
        if path is not None:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps(schema, indent=2), encoding="utf-8")
        return schema


# ---------------------------------------------------------------------------
# LLM Boundary Schemas (IDs and structural labels ONLY — zero monetary values)
# ---------------------------------------------------------------------------


class MappingItemSummary(BaseModel):
    """Number-free structural summary of a Figure, TB account, or Table row sent to the LLM."""

    model_config = ConfigDict(extra="forbid")

    id: str
    label: str
    context: str = ""
    section: str = ""
    period: str = ""
    group_ref: str = ""
    is_total: bool = False
    is_subtotal: bool = False


class MappingContext(BaseModel):
    """Structured, number-free context supplied to an LLMProvider for a mapping task."""

    model_config = ConfigDict(extra="forbid")

    task: MappingTaskType
    source_items: list[MappingItemSummary] = Field(default_factory=list)
    target_items: list[MappingItemSummary] = Field(default_factory=list)
    instructions: str = ""
    allowed_ids: list[str] = Field(default_factory=list)


class MappingProposal(BaseModel):
    """Single ID-to-ID mapping proposed by an LLM."""

    model_config = ConfigDict(extra="forbid")

    from_ids: list[str] = Field(min_length=1)
    to_ids: list[str] = Field(min_length=1)
    relation: MappingRelation
    confidence: float = Field(ge=0.0, le=1.0)
    rationale: str = ""
    signs: dict[str, int] = Field(default_factory=dict)
    py_closing_id: str | None = None
    subtype: str | None = None

    @field_validator("signs")
    @classmethod
    def _validate_signs(cls, value: dict[str, int]) -> dict[str, int]:
        for key, sign in value.items():
            if sign not in (-1, 1):
                raise ValueError(f"Sign for {key!r} must be 1 or -1, got {sign!r}")
        return value


class MappingResponse(BaseModel):
    """Strict JSON schema expected back from every LLMProvider."""

    model_config = ConfigDict(extra="forbid")

    mappings: list[MappingProposal]
