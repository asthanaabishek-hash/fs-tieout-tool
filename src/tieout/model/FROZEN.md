# Canonical Data Model — FROZEN (v1.0.0)

This directory defines the frozen canonical JSON data model (`TieOutRun`) and module interfaces for `tieout` v1.

## Rules for Contributors & Workers

1. **Do not modify files in `src/tieout/model/`** without lead approval.
2. **Never use `float` for money.** Every monetary field uses `MoneyDecimal` (`decimal.Decimal`) and rejects `float` inputs at validation time.
3. **Never pass monetary numbers through the LLM boundary.** `MappingContext` and `MappingResponse` carry IDs and text labels only.
4. **All outputs and UI layers are consumers of `TieOutRun`.** Never duplicate tie-out math or status rules outside `src/tieout/engine/`.

## Core Objects

- `Document`: source file metadata and SHA-256 hash.
- `Statement` / `Note` / `Table` / `Row` / `Column`: structural hierarchy of financial statements and notes.
- `Figure`: atomic monetary value (`Decimal`), column period (`CY`/`PY`/etc.), unit, and `SourceLocation` (PDF bbox, XLSX cell, or DOCX indices + rendered PDF coords).
- `TBAccount`: trial balance account with signed `balance`, `debit`, `credit`, and optional `lead_sheet_ref`.
- `AJE` / `AJELine`: adjusting journal entry with `status` (`posted` | `proposed`). Only `posted` AJEs are applied to TB balances.
- `Mapping`: ID-to-ID relationship with `relation`, `confidence`, `decided_by` (`ai` | `human`), `status` (`accepted` | `pending_review` | `rejected`), `rationale`, optional `signs`, and `metadata`.
- `CheckResult`: deterministic check outcome (`pass` | `pass_rounding` | `exception` | `not_performed`), involved `figure_ids`, `locations`, `tickmark_code`, and `tb_refs`.
- `TieOutRun`: complete serializable run state (`run.json`) shared by CLI, review queue, rerun, Excel writer, PDF markup renderer, and web UI.
