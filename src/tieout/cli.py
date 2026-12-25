"""CLI entrypoint for tieout (`run`, `review`, `rerun`, `version`)."""

from __future__ import annotations

import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

import typer
from pydantic import ValidationError
from rich.console import Console
from rich.table import Table as RichTable

from tieout import DISCLAIMER, __version__
from tieout.ingest.ocr import (
    INSTALLABLE_OCR_BACKENDS,
    inspect_pdf,
    install_ocr_backend,
    list_ocr_backends,
)
from tieout.mapping import (
    ProviderConnectionError,
    apply_review_decision,
    describe_item_id,
    export_review_queue,
    get_pending_mappings,
    import_review_decisions,
)
from tieout.model import PresentationUnit, RunSettings, TieOutRun
from tieout.pipeline import RUN_STATE_FILENAME, RunSummary, execute_run, rerun_existing

app = typer.Typer(
    name="tieout",
    help="Open source US GAAP private company financial statement tie-out tool.",
    no_args_is_help=True,
)
console = Console()

ocr_app = typer.Typer(help="Detect, inspect, and install optional local OCR/layout backends.")
app.add_typer(ocr_app, name="ocr")


def _print_summary(summary: RunSummary) -> None:
    tbl = RichTable(title=f"tieout Run Summary ({summary.run_id})")
    tbl.add_column("Metric", style="bold")
    tbl.add_column("Count / Path")
    tbl.add_row("Total checks", str(summary.total_checks))
    tbl.add_row("Pass", str(summary.passed))
    tbl.add_row("Pass (rounding difference)", str(summary.rounding))
    tbl.add_row("Exceptions", str(summary.exceptions))
    tbl.add_row("Not performed", str(summary.not_performed))
    tbl.add_row("Mappings pending review", str(summary.pending_review))
    tbl.add_row("Run state", str(summary.run_json_path))
    if summary.excel_path:
        tbl.add_row("Excel workbook", str(summary.excel_path))
    if summary.marked_pdf_path:
        tbl.add_row("Marked-up PDF", str(summary.marked_pdf_path))
    console.print(tbl)
    console.print(f"[dim]{DISCLAIMER}[/dim]")


@app.command("run")
def run_cmd(
    draft: Path = typer.Option(..., "--draft", exists=True, help="Draft FS (PDF, DOCX, XLSX)"),
    out: Path = typer.Option(Path("./results"), "--out", help="Output directory"),
    py_fs: Path | None = typer.Option(None, "--py-fs", exists=True, help="Prior year FS"),
    tb: Path | None = typer.Option(None, "--tb", exists=True, help="Trial balance (XLSX, CSV)"),
    aje: Path | None = typer.Option(None, "--aje", exists=True, help="AJEs (XLSX, CSV)"),
    policies: Path | None = typer.Option(
        None, "--policies", exists=True, help="Accounting policies (PDF, DOCX; stored only in v1)"
    ),
    tolerance: str | None = typer.Option(
        None,
        "--tolerance",
        help="Absolute rounding tolerance in whole dollars (defaults to 1 presentation unit)",
    ),
    unit: PresentationUnit = typer.Option(
        PresentationUnit.DOLLARS, "--unit", help="Presentation unit (dollars, thousands, millions)"
    ),
    reporting_date: str = typer.Option("", "--reporting-date", help="Reporting date (YYYY-MM-DD)"),
    py_date: str = typer.Option("", "--py-date", help="Prior year date (YYYY-MM-DD)"),
    provider: str = typer.Option(
        "ollama", "--provider", help="AI provider (ollama, gemini, anthropic, openai)"
    ),
    model: str = typer.Option("", "--model", help="Optional model name override"),
    confidence: float = typer.Option(
        0.85, "--confidence", min=0.0, max=1.0, help="Auto-accept confidence threshold"
    ),
    tb_balance_col: str = typer.Option(
        "",
        "--tb-balance-col",
        help=(
            "Optional TB signed balance column header or Excel letter (e.g. 'New FINAL' or 'col:G')"
        ),
    ),
    tb_debit_col: str = typer.Option(
        "",
        "--tb-debit-col",
        help="Optional TB Debit column header or Excel letter (requires --tb-credit-col)",
    ),
    tb_credit_col: str = typer.Option(
        "",
        "--tb-credit-col",
        help="Optional TB Credit column header or Excel letter (requires --tb-debit-col)",
    ),
    ocr_backend: str = typer.Option(
        "",
        "--ocr-backend",
        help=(
            "Optional local PDF/OCR backend (none, auto, rapidocr, docling, tesseract, "
            "command, or registered plugin name)"
        ),
    ),
    ocr_command: str = typer.Option(
        "",
        "--ocr-command",
        help=(
            "Custom local OCR CLI command template with {input} placeholder "
            "(used with --ocr-backend command)"
        ),
    ),
) -> None:
    """Ingest inputs, map structure via AI, run deterministic tie-out checks, and write outputs."""
    effective_ocr_backend = ocr_backend
    if (
        draft.suffix.lower() == ".pdf"
        and not ocr_backend.strip()
        and not ocr_command.strip()
        and sys.stdin.isatty()
    ):
        try:
            inspection = inspect_pdf(draft)
        except Exception:
            inspection = None
        if inspection is not None:
            if inspection.is_scanned:
                console.print(
                    "[bold yellow]Scanned PDF detected (no embedded text layer). "
                    "tieout will not silently guess.[/bold yellow]"
                )
                if inspection.installed_backends:
                    backend_info = inspection.installed_backends[0]
                    if typer.confirm(
                        f"Local OCR backend '{backend_info.display_name}' is installed. "
                        f"Run it on {draft.name}?",
                        default=True,
                    ):
                        effective_ocr_backend = backend_info.name
                    else:
                        console.print(
                            "[yellow]Hint: upload the original .docx draft or pass "
                            "--ocr-backend explicitly to choose a local OCR backend.[/yellow]"
                        )
                        raise typer.Exit(code=1)
                else:
                    if typer.confirm(
                        "No local OCR backend is installed. Download & install RapidOCR "
                        "(~25 MB local ONNX) now?",
                        default=False,
                    ):
                        ok, msg = install_ocr_backend("rapidocr", consent=True)
                        if ok:
                            console.print(f"[green]{msg}[/green]")
                            effective_ocr_backend = "rapidocr"
                        else:
                            console.print(f"[bold red]Error:[/bold red] {msg}")
                            raise typer.Exit(code=1)
                    else:
                        console.print(
                            "[yellow]Hint: upload the original .docx draft or run "
                            "`tieout ocr install rapidocr`.[/yellow]"
                        )
                        raise typer.Exit(code=1)
            elif inspection.layout_mode == "borderless_digital":
                console.print(
                    "[bold yellow]Note: Draft PDF has no encoded table gridlines "
                    "(borderless tables). Built-in heuristic parser can proceed, though a "
                    ".docx draft or a local layout backend (e.g., Docling) may yield better "
                    "results.[/bold yellow]"
                )
                table_backends = [b for b in inspection.installed_backends if b.supports_tables]
                selected_table_backend = table_backends[0] if table_backends else None
                if selected_table_backend and typer.confirm(
                    f"Local layout backend '{selected_table_backend.display_name}' is installed. "
                    "Use it instead of the built-in heuristic parser?",
                    default=False,
                ):
                    effective_ocr_backend = selected_table_backend.name
    try:
        resolved_tol = Decimal(tolerance) if tolerance is not None else unit.multiplier
        settings = RunSettings(
            reporting_date=reporting_date,
            py_date=py_date,
            unit=unit,
            tolerance=resolved_tol,
            confidence_threshold=confidence,
            provider=provider,
            model=model,
            tb_balance_col=tb_balance_col,
            tb_debit_col=tb_debit_col,
            tb_credit_col=tb_credit_col,
            ocr_backend=effective_ocr_backend,
            ocr_command=ocr_command,
        )
    except (InvalidOperation, ValidationError, ValueError) as exc:
        console.print(f"[bold red]Invalid settings:[/bold red] {exc}")
        raise typer.Exit(code=1) from None
    try:
        _run, summary = execute_run(
            draft_fs=draft,
            py_fs=py_fs,
            tb=tb,
            aje=aje,
            policies=policies,
            settings=settings,
            out_dir=out,
            warning_callback=lambda msg: console.print(f"[bold yellow]{msg}[/bold yellow]"),
        )
    except (ProviderConnectionError, ValueError, OSError) as exc:
        console.print(f"[bold red]Error:[/bold red] {exc}")
        raise typer.Exit(code=1) from None
    except Exception as exc:
        # Catch corrupt PDF/XLSX/DOCX reader errors cleanly without dumping raw tracebacks
        console.print(f"[bold red]Error ({type(exc).__name__}):[/bold red] {exc}")
        raise typer.Exit(code=1) from None
    _print_summary(summary)
    if summary.pending_review > 0:
        console.print(
            f"[yellow]{summary.pending_review} mapping(s) require review. "
            f"Run `tieout review {out}` then `tieout rerun {out}`.[/yellow]"
        )


@app.command("review")
def review_cmd(
    results_dir: Path = typer.Argument(..., exists=True, help="Directory containing run.json"),
    export_file: Path | None = typer.Option(
        None, "--export", help="Export uncertain mappings to JSON file"
    ),
    import_file: Path | None = typer.Option(
        None, "--import-file", exists=True, help="Import human decisions from JSON file"
    ),
    accept_all: bool = typer.Option(
        False, "--accept-all", help="Accept all pending mappings without interactive prompts"
    ),
) -> None:
    """Inspect and resolve uncertain mappings (accept, edit, reject, or export/import)."""
    run_path = results_dir / RUN_STATE_FILENAME
    if not run_path.exists():
        console.print(f"[red]Run state not found: {run_path}[/red]")
        raise typer.Exit(code=1)

    try:
        run = TieOutRun.load(run_path)
    except (ValueError, ValidationError, OSError) as exc:
        console.print(f"[bold red]Error loading run state:[/bold red] {exc}")
        raise typer.Exit(code=1) from None

    if export_file is not None:
        out_path = export_review_queue(run, export_file)
        console.print(f"Exported review queue to {out_path}")
        return

    if import_file is not None:
        try:
            count = import_review_decisions(run, import_file)
        except (ValueError, KeyError, FileNotFoundError, OSError) as exc:
            console.print(f"[bold red]Error:[/bold red] {exc}")
            raise typer.Exit(code=1) from None
        run.save(run_path)
        console.print(f"Imported {count} human decision(s). Run `tieout rerun {results_dir}`.")
        return

    pending = get_pending_mappings(run)
    if not pending:
        console.print("No mappings pending review.")
        return

    if accept_all:
        try:
            for m in pending:
                apply_review_decision(run, m.id, "accept")
        except ValueError as exc:
            console.print(f"[bold red]Error:[/bold red] {exc}")
            raise typer.Exit(code=1) from None
        run.save(run_path)
        console.print(
            f"Accepted {len(pending)} pending mapping(s). Run `tieout rerun {results_dir}`."
        )
        return

    for m in pending:
        console.print(
            f"\n[bold]{m.id}[/bold] | relation={m.relation.value} | confidence={m.confidence:.2f}"
        )
        console.print("  From: " + ", ".join(describe_item_id(run, fid) for fid in m.from_ids))
        console.print("  To:   " + ", ".join(describe_item_id(run, tid) for tid in m.to_ids))
        if m.signs:
            console.print(f"  Signs: {m.signs}")
        console.print(f"  AI rationale: {m.rationale}")
        while True:
            choice = typer.prompt("Action ([a]ccept / [r]eject / [e]dit / [s]kip)", default="s")
            low = choice.strip().lower()
            if low.startswith("s") or not low:
                break
            if low.startswith("a"):
                try:
                    apply_review_decision(run, m.id, "accept")
                    run.save(run_path)
                    break
                except ValueError as exc:
                    console.print(f"[red]Cannot accept: {exc}. Reject or edit instead.[/red]")
            if low.startswith("r"):
                apply_review_decision(run, m.id, "reject")
                run.save(run_path)
                break
            if low.startswith("e"):
                new_from = typer.prompt(
                    "New from_ids (comma-separated)", default=",".join(m.from_ids)
                )
                new_to = typer.prompt("New to_ids (comma-separated)", default=",".join(m.to_ids))
                default_neg = ",".join(k for k, v in m.signs.items() if v == -1)
                neg_raw = typer.prompt(
                    "Negated / credit-normal IDs (comma-separated, blank for none)",
                    default=default_neg,
                )
                signs_dict = {s.strip(): -1 for s in neg_raw.split(",") if s.strip()}
                try:
                    apply_review_decision(
                        run,
                        m.id,
                        "edit",
                        from_ids=[s.strip() for s in new_from.split(",") if s.strip()],
                        to_ids=[s.strip() for s in new_to.split(",") if s.strip()],
                        signs=signs_dict,
                    )
                    run.save(run_path)
                    break
                except ValueError as exc:
                    console.print(f"[red]Invalid edit: {exc}. Please try again.[/red]")

    console.print(f"Saved decisions to {run_path}. Run `tieout rerun {results_dir}`.")


@app.command("rerun")
def rerun_cmd(
    results_dir: Path = typer.Argument(..., exists=True, help="Directory containing run.json"),
) -> None:
    """Rerun deterministic tie-out checks and outputs after review WITHOUT re-calling the LLM."""
    try:
        _run, summary = rerun_existing(results_dir)
    except (FileNotFoundError, ValueError, OSError) as exc:
        console.print(f"[bold red]Error:[/bold red] {exc}")
        raise typer.Exit(code=1) from None
    except Exception as exc:
        console.print(
            f"[bold red]Error ({type(exc).__name__}):[/bold red] {exc} "
            "(If an output PDF or Excel file is open in another program, close it and retry.)"
        )
        raise typer.Exit(code=1) from None
    _print_summary(summary)


@app.command("ui")
def ui_cmd(
    host: str = typer.Option("127.0.0.1", "--host", help="Localhost interface to bind"),
    port: int = typer.Option(8765, "--port", help="Localhost port"),
) -> None:
    """Launch the thin local web UI on localhost."""
    from tieout.web import serve

    console.print(f"Starting tieout web UI at http://{host}:{port}")
    console.print(f"[dim]{DISCLAIMER}[/dim]")
    try:
        serve(host=host, port=port)
    except ValueError as exc:
        console.print(f"[bold red]Error:[/bold red] {exc}")
        raise typer.Exit(code=1) from None


@ocr_app.command("list")
def ocr_list_cmd() -> None:
    """List known local OCR/layout backends and their installation status."""
    tbl = RichTable(title="Local OCR / PDF Layout Backends")
    tbl.add_column("Backend", style="bold")
    tbl.add_column("Display Name")
    tbl.add_column("Status")
    tbl.add_column("Table Layout")
    tbl.add_column("Approx Size")
    tbl.add_column("Install / Usage Hint")
    for info in list_ocr_backends():
        status = "Installed" if info.available else "Not installed"
        table_layout = "Yes" if info.supports_tables else "No"
        size = f"~{info.approx_size_mb} MB" if info.approx_size_mb > 0 else "n/a"
        tbl.add_row(
            info.name,
            info.display_name,
            status,
            table_layout,
            size,
            info.install_hint,
        )
    console.print(tbl)


@ocr_app.command("inspect")
def ocr_inspect_cmd(
    pdf_path: Path = typer.Argument(..., exists=True, help="PDF file to inspect"),
) -> None:
    """Inspect a PDF for scanned pages, table layout, and recommended backend."""
    try:
        inspection = inspect_pdf(pdf_path)
    except Exception as exc:
        console.print(f"[bold red]Error ({type(exc).__name__}):[/bold red] {exc}")
        raise typer.Exit(code=1) from None
    tbl = RichTable(title=f"PDF Inspection: {inspection.file_name}")
    tbl.add_column("Property", style="bold")
    tbl.add_column("Value")
    tbl.add_row("Layout mode", inspection.layout_mode)
    tbl.add_row("Page count", str(inspection.page_count))
    tbl.add_row("Scanned pages", str(inspection.scanned_pages))
    installed = (
        ", ".join(b.name for b in inspection.installed_backends)
        if inspection.installed_backends
        else "None"
    )
    tbl.add_row("Installed backends", installed)
    tbl.add_row("Recommended backend", inspection.recommended_backend or "None (built-in parser)")
    console.print(tbl)
    console.print(inspection.message)


@ocr_app.command("install")
def ocr_install_cmd(
    backend: str = typer.Argument(
        ..., help="Backend to install (e.g. rapidocr, docling, tesseract)"
    ),
    yes: bool = typer.Option(False, "--yes", "-y", help="Install without confirmation prompt"),
) -> None:
    """Download and install an allowlisted local OCR/layout backend into this environment."""
    key = backend.strip().lower()
    info = next((b for b in list_ocr_backends() if b.name == key), None)
    if info is None or not info.installable or key not in INSTALLABLE_OCR_BACKENDS:
        console.print(
            f"[bold red]Error:[/bold red] Unknown or non-installable OCR backend: {backend!r}. "
            f"Installable backends: {', '.join(sorted(INSTALLABLE_OCR_BACKENDS))}"
        )
        raise typer.Exit(code=1)
    packages = ", ".join(info.pip_packages)
    console.print(
        f"[bold]{info.display_name}[/bold] requires pip package(s): {packages} "
        f"(~{info.approx_size_mb} MB)."
    )
    if not yes and not typer.confirm(
        f"Download and install {info.display_name} ({packages}, "
        f"~{info.approx_size_mb} MB) into this Python environment?",
        default=False,
    ):
        console.print("Installation cancelled.")
        return
    ok, msg = install_ocr_backend(key, consent=True)
    if ok:
        console.print(f"[green]{msg}[/green]")
        return
    console.print(f"[bold red]Error:[/bold red] {msg}")
    raise typer.Exit(code=1)


@app.command("version")
def version_cmd() -> None:
    """Show tieout version and disclaimer."""
    typer.echo(f"tieout {__version__}")
    typer.echo(DISCLAIMER)
