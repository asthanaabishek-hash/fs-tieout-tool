# `tieout`

> **Early version, in active development. The AI mapping step has not been tested live yet.**

**Open source US GAAP financial statement tie-out tool for private companies.**

`tieout` checks that every figure across a draft set of financial statements and disclosure notes agrees to its source (trial balance + posted adjusting journal entries, prior-year financial statements) and to every other place it appears. It produces:

1. A **marked-up PDF copy of the draft financial statements (`draft_fs_marked.pdf`)** with tickmarks, PY tags, lead-sheet / TB references, a cover legend page (including an OCR verification notice whenever OCR was used), and exception annotations.
2. A **9-sheet Excel workbook (`tieout_results.xlsx`)** covering Summary, Checks Performed, Exceptions (sorted by size), Rounding Differences, Not Performed, Mappings (`AI` vs `Human`), TB & AJEs (adjusted TB + posted vs proposed AJEs), Legend, and SHA-256 Inputs Log.

> **Disclaimer:** **This tool is not an audit and does not replace professional judgment.**

---

## Core Design Rule

> **The AI never does maths and never types a number.**
>
> The LLM only reads redacted document structure and returns ID-to-ID mappings (with confidence and rationale). Every response is validated against a strict JSON schema and rejected if it contains any number outside valid IDs. All numbers are extracted deterministically, and every calculation, sum, roll-forward, and comparison runs in pure Python using `decimal.Decimal` (never `float`).

---

## Install

Requires **Python 3.11+**.

```bash
python -m venv .venv
# Windows (PowerShell):
.\.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

pip install -e ".[dev]"
```

Optional runtime extras (not bundled):
- **Local AI mapping (default):** [Ollama](https://ollama.com/) running locally on `http://localhost:11434` (e.g. `ollama serve`), or a bring-your-own API key for Gemini, Anthropic, or OpenAI.
- **Native Office-to-PDF rendering:** LibreOffice (`soffice`) on `PATH` (when absent, a built-in pure-Python ReportLab fallback is used automatically).
- **Local OCR / PDF layout backends:** opt-in only via `tieout ocr install` (zero ML/OCR libraries are pre-packaged).

---

## How to Run

### CLI

```bash
# Run a full tie-out (uses local Ollama by default)
tieout run \
  --draft draft.pdf \
  --py-fs py.pdf \
  --tb trial_balance.xlsx \
  --aje ajes.xlsx \
  --policies policies.docx \
  --reporting-date 2025-12-31 \
  --py-date 2024-12-31 \
  --tolerance 1 \
  --unit dollars \
  --provider ollama \
  --out ./results

# Pin exact Trial Balance column header or Excel column letter when multiple columns exist
tieout run --draft draft.pdf --tb trial_balance.xlsx \
  --tb-balance-col "New FINAL" --out ./results
# Or pin separate Debit and Credit columns (both required together):
tieout run --draft draft.pdf --tb trial_balance.xlsx \
  --tb-debit-col "CY Debit" --tb-credit-col "CY Credit" --out ./results

# Review low-confidence mappings (< 0.85 confidence)
tieout review ./results
# Or export/import decisions as JSON:
tieout review ./results --export queue.json
tieout review ./results --import-file queue.json

# Rerun deterministic checks and regenerate Excel + PDF WITHOUT re-calling the LLM
tieout rerun ./results
```

### Local Web UI

```bash
tieout ui --host 127.0.0.1 --port 8765
```

Open `http://127.0.0.1:8765` for drag-and-drop uploads, settings (including Trial Balance column pinning and optional local OCR selection), interactive mapping review, and Excel/PDF downloads. The server binds strictly to localhost, rejects cross-origin `POST` requests (`Origin` / `Sec-Fetch-Site` / `Host`), disables custom CLI OCR commands over HTTP, and loads zero external CDN assets.

---

## Example (Made-Up Sample Data)

Three fictional companies live under `testdata/synthetic/` (`apex_distribution`, `beacon_advisory`, `crestline_manufacturing`), each with `clean` and `planted_errors` sets in PDF, DOCX, XLSX, and CSV formats.

### 1. Zero-LLM deterministic demo (works immediately, no Ollama or API key needed)

```bash
# Inspect the sample PDF layout
tieout ocr inspect testdata/synthetic/apex_distribution/clean/draft_fs.pdf

# Run the deterministic tie-out engine on pre-mapped sample data and generate Excel + marked PDF
mkdir sample_out
cp testdata/synthetic/apex_distribution/planted_errors/canonical_run.json sample_out/run.json
cp testdata/synthetic/apex_distribution/planted_errors/draft_fs.pdf sample_out/_base_draft.pdf
tieout rerun sample_out
# Observed output on apex_distribution/planted_errors:
#   Total checks: 55 | Pass: 44 | Rounding: 1 | Exceptions: 10 | Not performed: 0
#   Writes: sample_out/tieout_results.xlsx and sample_out/draft_fs_marked.pdf

# Run the recall/precision benchmark across all 3 synthetic companies (clean + planted errors)
python tools/harness.py --root testdata/synthetic
# Observed output: recall=1.000 precision=1.000 tp=30 fp=0 fn=0 rounding=3/3 passed=True
```

### 2. Full end-to-end run with local Ollama

```bash
# Requires `ollama serve` running locally with your configured model pulled
tieout run \
  --draft testdata/synthetic/apex_distribution/clean/draft_fs.pdf \
  --py-fs testdata/synthetic/apex_distribution/clean/py_fs.pdf \
  --tb testdata/synthetic/apex_distribution/clean/trial_balance.xlsx \
  --aje testdata/synthetic/apex_distribution/clean/ajes.xlsx \
  --reporting-date 2025-12-31 \
  --py-date 2024-12-31 \
  --out ./results
```

---

## What Works Today

Verified in a clean virtual environment (`341 passed, 1 skipped` in `pytest`, `recall=1.000` / `precision=1.000` on `tools/harness.py`):

- **Ingestion:** Draft FS and Prior Year FS in **PDF** (bordered and borderless text-layer PDFs), **DOCX**, and **XLSX**; Trial Balances and AJEs in **XLSX** and **CSV** with exact `Decimal` XML number reading, uncached-formula rejection, smart current-year TB column selection, and explicit `--tb-balance-col` / `--tb-debit-col` + `--tb-credit-col` overrides.
- **All 13 deterministic tie-out checks** (pure `Decimal` math, rounding tolerance isolation, explicit `Not performed` reporting for missing optional inputs):
  1. Footing (`F`)
  2. Cross-casting (`X`)
  3. Note to face (`N<n>`)
  4. FS to TB + posted AJEs (`LS-<ref>` / `TB ...`)
  5. TB integrity (`TB` — pre-AJE, each posted AJE, post-AJE)
  6. PY comparatives (`PY`)
  7. Balance sheet balance (`=`)
  8. Net income agreement (`=`)
  9. Cash agreement (`=`)
  10. Roll-forwards (`X` / `PY`)
  11. Depreciation & amortization agreement (`=`)
  12. Retained earnings reconciliation (`=`)
  13. General internal consistency (`same_as`, `=`)
- **AI mapping boundary & review workflow:** Number-free redacted prompts (preserving short lead-sheet codes like `LS-100`), strict JSON + no-numbers validation with one retry, confidence thresholding, human accept/edit/reject queue (CLI + Web UI + JSON export/import), and zero-LLM `rerun`.
- **Outputs:** 9-sheet `tieout_results.xlsx` (values only, no formulas) and `draft_fs_marked.pdf` (non-overlapping tickmark badges, cover legend, exception annotations, OCR warning banners when OCR is used).
- **Plug-and-play local OCR architecture (opt-in, zero pre-packaged models):** `tieout ocr list`, `tieout ocr inspect <pdf>`, consent-gated `tieout ocr install <rapidocr|docling|tesseract>`, CLI `--ocr-backend` / `--ocr-command` (BYO JSON model hook), and Python plugin registration (`register_ocr_backend` / `tieout.ocr_backends` entry points).
- **Hardened local Web UI:** Localhost-only binding, CSRF protection (`Origin` / `Sec-Fetch-Site` / `Host`), per-run locking, atomic `run.json` saves, offline HTML with zero external URLs.

---

## Known Limitations

- **Live AI mapping requires an external model runtime:** `tieout run` needs either a running local Ollama server (`http://localhost:11434`) or an API key for `gemini`, `anthropic`, or `openai`. Without one, `tieout run` exits cleanly with a connection/configuration error.
- **Not verified live against external binaries/services in this release:** Real local OCR packages (`rapidocr-onnxruntime`, `docling`, system `tesseract`), a live Ollama server (`tests/integration/test_ollama_live.py`, skipped when Ollama is not running), live cloud LLM APIs, and headless LibreOffice (`soffice`) were verified via offline mocks/stubs and the ReportLab fallback rather than live binaries.
- **Accounting Policies are stored only in v1:** `--policies` accepts, hashes, and archives PDF/DOCX policy files with the run, but automated policy compliance and GAAP disclosure checklist checks are parked for Phase 2 (no FASB ASC text is included).
- **Prefer `.docx` or digital PDFs over OCR:** Borderless PDFs rely on geometric heuristics, and OCR can misread digits or signs. Always review OCR-extracted runs against the source document.

---

## Privacy & Configuration

`tieout` has **no telemetry and no analytics**. Intermediate conversion files live in a temporary directory deleted after each run.

| Mode | Provider | What Leaves Your Machine |
|---|---|---|
| **Local (default)** | `ollama` | **Nothing.** Only `http://localhost:11434` is permitted (`trust_env=False` prevents proxy leaks). |
| **Bring-Your-Own API Key** | `gemini`, `anthropic`, `openai` | **Redacted structure and labels only** (IDs, headings, and line labels with monetary amounts redacted) sent over HTTPS using your API key, with a warning before sending. |

Configure models and optional API keys via environment variables or a gitignored local `tieout.toml` (keys are never logged or written to outputs):

```bash
export TIEOUT_OLLAMA_MODEL="llama3.1:8b"
export GEMINI_API_KEY="..."        # optional
export ANTHROPIC_API_KEY="..."     # optional
export OPENAI_API_KEY="..."        # optional
```

---

## Development & Tests

```bash
ruff check src tests tools
mypy src/tieout
pytest -v
python tools/harness.py --root testdata/synthetic
```

---

## License

`tieout` is licensed under the **Apache License 2.0** — see [LICENSE](LICENSE). See [CONTRIBUTING.md](CONTRIBUTING.md) for contributor guidelines.

> **Dependency license notice:** `tieout` uses [PyMuPDF (`pymupdf`)](https://pymupdf.readthedocs.io/) for PDF rendering and markup, which is dual-licensed under **AGPL-3.0** or a commercial Artifex license. Downstream redistributors should review PyMuPDF's license terms accordingly.
