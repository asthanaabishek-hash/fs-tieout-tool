# Contributing to `tieout`

Thank you for your interest in contributing to `tieout`!

## Core Principles

1. **The AI never does maths and never types a number.**
   - LLMs read document structure and return ID-to-ID mappings only.
   - All numeric extraction, parsing, sums, differences, and comparisons are deterministic Python using `decimal.Decimal` (never `float`).
2. **Clean-room open source.**
   - Do not contribute proprietary templates, client data, employer code, or copyrighted FASB Accounting Standards Codification text.
3. **Privacy by default.**
   - Local mode makes zero outbound network calls except to localhost Ollama. No telemetry or analytics.

## Development Setup

```bash
uv venv
uv pip install -e ".[dev]"
```

## Running Checks

```bash
ruff check src tests tools
mypy src/tieout
pytest
```

## Canonical Data Model

The canonical data model in `src/tieout/model/` is frozen for v1. Do not modify schema fields without first proposing and getting approval for the change, because all ingestion, engine, mapping, UI, and output modules build against it.

## License

By contributing, you agree that your contributions will be licensed under the Apache License 2.0 (see `LICENSE`). Note that runtime dependency `pymupdf` is dual-licensed under AGPL-3.0 / commercial license.
