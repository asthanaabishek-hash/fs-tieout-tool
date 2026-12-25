"""Frozen module interfaces for workers and providers (v1.0.0)."""

from __future__ import annotations

from pathlib import Path
from typing import Protocol, runtime_checkable

from tieout.model.enums import MappingTaskType
from tieout.model.schema import MappingContext, MappingResponse, TieOutRun


@runtime_checkable
class LLMProvider(Protocol):
    """Uniform interface implemented by Ollama, Gemini, Anthropic, and OpenAI providers."""

    @property
    def provider_name(self) -> str: ...

    @property
    def model_name(self) -> str: ...

    @property
    def is_local(self) -> bool: ...

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse: ...


@runtime_checkable
class ExcelWriter(Protocol):
    """Interface for writing the tieout_results.xlsx workbook."""

    def write_workbook(self, run: TieOutRun, output_path: Path) -> Path: ...


@runtime_checkable
class PDFMarkupRenderer(Protocol):
    """Interface for producing the annotated marked-up draft FS PDF."""

    def render_marked_pdf(
        self,
        run: TieOutRun,
        source_pdf_path: Path,
        output_path: Path,
    ) -> Path: ...
