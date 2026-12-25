"""End-to-end tie-out run orchestration shared by CLI and web UI.

Keeps all pipeline logic in one place so CLI and web UI remain thin wrappers.
Ensures temporary conversion files are cleaned up after every run (Section 6).
"""

from __future__ import annotations

import importlib
import shutil
import tempfile
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

from tieout.engine import run_tie_engine
from tieout.ingest import convert_to_pdf, ingest_inputs
from tieout.mapping import create_provider, load_provider_config, run_ai_mapping
from tieout.model import (
    CheckStatus,
    DocumentKind,
    ExcelWriter,
    LLMProvider,
    MappingStatus,
    PDFMarkupRenderer,
    RunSettings,
    TieOutRun,
)

RUN_STATE_FILENAME = "run.json"
EXCEL_FILENAME = "tieout_results.xlsx"
MARKED_PDF_FILENAME = "draft_fs_marked.pdf"
BASE_PDF_FILENAME = "_base_draft.pdf"


@dataclass(frozen=True)
class RunSummary:
    """Compact summary counts returned by execute_run and rerun_existing."""

    run_id: str
    out_dir: Path
    run_json_path: Path
    excel_path: Path | None
    marked_pdf_path: Path | None
    total_checks: int
    passed: int
    rounding: int
    exceptions: int
    not_performed: int
    pending_review: int


def summarize_run(
    run: TieOutRun,
    out_dir: Path,
    *,
    excel_path: Path | None = None,
    marked_pdf_path: Path | None = None,
) -> RunSummary:
    """Compute status counts for a completed TieOutRun."""
    passed = sum(1 for c in run.checks if c.status is CheckStatus.PASS)
    rounding = sum(1 for c in run.checks if c.status is CheckStatus.PASS_ROUNDING)
    exceptions = sum(1 for c in run.checks if c.status is CheckStatus.EXCEPTION)
    not_perf = sum(1 for c in run.checks if c.status is CheckStatus.NOT_PERFORMED)
    pending = sum(1 for m in run.mappings if m.status is MappingStatus.PENDING_REVIEW)
    return RunSummary(
        run_id=run.run_id,
        out_dir=out_dir,
        run_json_path=out_dir / RUN_STATE_FILENAME,
        excel_path=excel_path if (excel_path and excel_path.exists()) else None,
        marked_pdf_path=marked_pdf_path if (marked_pdf_path and marked_pdf_path.exists()) else None,
        total_checks=len(run.checks),
        passed=passed,
        rounding=rounding,
        exceptions=exceptions,
        not_performed=not_perf,
        pending_review=pending,
    )


def _get_default_excel_writer() -> ExcelWriter | None:
    try:
        mod = importlib.import_module("tieout.outputs.excel_writer")
    except ImportError:
        return None
    cls = getattr(mod, "DefaultExcelWriter", None)
    if cls is None:
        return None
    inst = cls()
    return inst if isinstance(inst, ExcelWriter) else None


def _get_default_pdf_renderer() -> PDFMarkupRenderer | None:
    try:
        mod = importlib.import_module("tieout.outputs.pdf_markup")
    except ImportError:
        return None
    cls = getattr(mod, "DefaultPDFMarkupRenderer", None)
    if cls is None:
        return None
    inst = cls()
    return inst if isinstance(inst, PDFMarkupRenderer) else None


def execute_run(
    *,
    draft_fs: Path,
    out_dir: Path,
    py_fs: Path | None = None,
    tb: Path | None = None,
    aje: Path | None = None,
    policies: Path | None = None,
    settings: RunSettings | None = None,
    provider: LLMProvider | None = None,
    excel_writer: ExcelWriter | None = None,
    pdf_renderer: PDFMarkupRenderer | None = None,
    warning_callback: Callable[[str], None] | None = None,
    run_id: str | None = None,
) -> tuple[TieOutRun, RunSummary]:
    """Run full pipeline: ingest -> AI mapping -> tie engine -> save state & outputs.

    All intermediate files are created in a temporary folder that is deleted on exit;
    only final artifacts are written to `out_dir`.
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    run_settings = settings or RunSettings()

    # Guard against overwriting ANY client input file (Section 11: never edit client's draft)
    input_paths = [p.resolve() for p in (draft_fs, py_fs, tb, aje, policies) if p is not None]
    planned_outputs: list[Path] = [
        (out_dir / RUN_STATE_FILENAME).resolve(),
        (out_dir / EXCEL_FILENAME).resolve(),
        (out_dir / MARKED_PDF_FILENAME).resolve(),
        (out_dir / BASE_PDF_FILENAME).resolve(),
    ]
    if policies is not None:
        planned_outputs.append((out_dir / "stored_inputs" / policies.name).resolve())
    for out_p in planned_outputs:
        if out_p in input_paths:
            raise ValueError(
                f"Output path {out_p} collides with a client input file; "
                "choose a separate --out directory so client files are never modified."
            )

    with tempfile.TemporaryDirectory(prefix="tieout_") as tmp_str:
        tmp_dir = Path(tmp_str)
        run, draft_pdf_path = ingest_inputs(
            draft_fs=draft_fs,
            py_fs=py_fs,
            tb=tb,
            aje=aje,
            policies=policies,
            settings=run_settings,
            pdf_work_dir=tmp_dir,
            run_id=run_id,
        )

        # Warn clearly if draft FS detected unit differs from configured --unit, or if 0 figures
        draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
        if draft_doc is not None and warning_callback is not None:
            det_unit = str(draft_doc.metadata.get("detected_unit", ""))
            if det_unit and det_unit != run_settings.unit.value:
                warning_callback(
                    f"Detected unit in draft FS ({det_unit}) differs from configured unit "
                    f"({run_settings.unit.value}); verify --unit and --tolerance."
                )
            draft_fig_count = sum(
                1 for f in run.figures if f.source_location.document_id == draft_doc.id
            )
            if draft_fig_count == 0:
                warning_callback(
                    f"No monetary figures were extracted from {draft_doc.file_name}. "
                    "Verify the document layout and format."
                )

        if warning_callback is not None:
            for doc in run.documents:
                if doc.metadata.get("ocr_used"):
                    backend_name = str(
                        doc.metadata.get("ocr_backend")
                        or doc.metadata.get("extraction_method")
                        or "unknown"
                    )
                    if backend_name.startswith("ocr:"):
                        backend_name = backend_name[4:]
                    warning_callback(
                        f"OCR extraction notice: {doc.file_name} was extracted using local "
                        f"OCR backend '{backend_name}'. Because OCR can misread digits or "
                        "signs, verify material figures against the source document."
                    )
            if (
                draft_doc is not None
                and draft_doc.metadata.get("pdf_layout_mode") == "borderless_heuristic"
            ):
                warning_callback(
                    f"Layout notice: borderless tables in {draft_doc.file_name} were parsed "
                    "heuristically. If results look incomplete, upload a .docx version or "
                    "configure a local layout backend (e.g. --ocr-backend docling)."
                )

        active_provider = provider
        if active_provider is None:
            cfg = load_provider_config(
                provider=run_settings.provider,
                model=run_settings.model or None,
            )
            active_provider = create_provider(cfg)

        run_ai_mapping(run, active_provider, warning_callback=warning_callback)
        run_tie_engine(run)

        # Persist policies and base PDF only after mapping succeeds so failed runs do not
        # clobber existing artifacts in out_dir.
        if policies is not None:
            pol_doc = run.document_by_kind(DocumentKind.ACCOUNTING_POLICIES)
            if pol_doc is not None:
                stored_pol_dir = out_dir / "stored_inputs"
                stored_pol_dir.mkdir(parents=True, exist_ok=True)
                stored_pol = stored_pol_dir / policies.name
                shutil.copy2(policies, stored_pol)
                pol_doc.file_path = str(stored_pol)

        stored_base_pdf = out_dir / BASE_PDF_FILENAME
        shutil.copy2(draft_pdf_path, stored_base_pdf)

        run_json_path = out_dir / RUN_STATE_FILENAME
        run.save(run_json_path)

        excel_path, marked_pdf_path = _write_outputs(
            run=run,
            base_pdf=stored_base_pdf,
            out_dir=out_dir,
            excel_writer=excel_writer,
            pdf_renderer=pdf_renderer,
        )

    summary = summarize_run(
        run,
        out_dir,
        excel_path=excel_path,
        marked_pdf_path=marked_pdf_path,
    )
    return run, summary


def rerun_existing(
    out_dir: Path,
    *,
    excel_writer: ExcelWriter | None = None,
    pdf_renderer: PDFMarkupRenderer | None = None,
) -> tuple[TieOutRun, RunSummary]:
    """Reload run.json and re-execute the tie engine + outputs WITHOUT re-calling the LLM."""
    run_json_path = out_dir / RUN_STATE_FILENAME
    if not run_json_path.exists():
        raise FileNotFoundError(f"No existing tieout run found at {run_json_path}")

    run = TieOutRun.load(run_json_path)
    run_tie_engine(run)
    run.save(run_json_path)

    base_pdf = out_dir / BASE_PDF_FILENAME
    if not base_pdf.exists():
        draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
        if draft_doc is not None and Path(draft_doc.file_path).exists():
            convert_to_pdf(Path(draft_doc.file_path), base_pdf)

    excel_path, marked_pdf_path = _write_outputs(
        run=run,
        base_pdf=base_pdf if base_pdf.exists() else None,
        out_dir=out_dir,
        excel_writer=excel_writer,
        pdf_renderer=pdf_renderer,
    )

    summary = summarize_run(
        run,
        out_dir,
        excel_path=excel_path,
        marked_pdf_path=marked_pdf_path,
    )
    return run, summary


def _write_outputs(
    *,
    run: TieOutRun,
    base_pdf: Path | None,
    out_dir: Path,
    excel_writer: ExcelWriter | None,
    pdf_renderer: PDFMarkupRenderer | None,
) -> tuple[Path | None, Path | None]:
    writer = excel_writer or _get_default_excel_writer()
    renderer = pdf_renderer or _get_default_pdf_renderer()

    excel_path: Path | None = None
    if writer is not None:
        excel_path = writer.write_workbook(run, out_dir / EXCEL_FILENAME)

    marked_pdf_path: Path | None = None
    if renderer is not None and base_pdf is not None and base_pdf.exists():
        marked_target = out_dir / MARKED_PDF_FILENAME
        draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
        if draft_doc is not None and Path(draft_doc.file_path).resolve() == marked_target.resolve():
            raise ValueError(
                f"Marked PDF output path {marked_target} collides with client draft FS."
            )
        marked_pdf_path = renderer.render_marked_pdf(run, base_pdf, marked_target)

    return excel_path, marked_pdf_path
