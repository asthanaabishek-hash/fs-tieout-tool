"""M2 harness test: synthetic companies render, tie out clean, and planted
errors are recalled at 100% with rounding classified as PASS_ROUNDING."""

from __future__ import annotations

import csv
import importlib.util
import json
import sys
from pathlib import Path
from types import ModuleType

import openpyxl
import pymupdf
from docx import Document as DocxDocument

from tieout.engine import run_tie_engine
from tieout.model import CheckStatus, TieOutRun

_REPO = Path(__file__).resolve().parents[2]
_TOOLS = _REPO / "tools"

REQUIRED_FILES = (
    "draft_fs.xlsx",
    "draft_fs.docx",
    "draft_fs.pdf",
    "py_fs.xlsx",
    "py_fs.docx",
    "py_fs.pdf",
    "trial_balance.xlsx",
    "trial_balance.csv",
    "ajes.xlsx",
    "ajes.csv",
    "expected_exceptions.json",
    "canonical_run.json",
)


def _load_tool(name: str) -> ModuleType:
    if name in sys.modules:
        return sys.modules[name]
    spec = importlib.util.spec_from_file_location(name, _TOOLS / f"{name}.py")
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


def _generated(tmp_path: Path) -> tuple[ModuleType, ModuleType, Path]:
    _load_tool("synthetic_renderers")
    generator = _load_tool("generate_synthetic")
    harness = _load_tool("harness")
    root = tmp_path / "synthetic"
    generator.generate_all(root)
    return generator, harness, root


def test_synthetic_files_exist_and_are_valid(tmp_path: Path) -> None:
    _generator, _harness, root = _generated(tmp_path)
    variant_dirs = sorted(p for p in root.glob("*/*") if p.is_dir())
    assert len(variant_dirs) == 6  # 3 companies x clean + planted_errors

    for variant_dir in variant_dirs:
        for fname in REQUIRED_FILES:
            path = variant_dir / fname
            assert path.exists() and path.stat().st_size > 0, f"missing {path}"

        # XLSX files open; CSV headers match the required columns.
        for fname in ("draft_fs.xlsx", "py_fs.xlsx", "trial_balance.xlsx", "ajes.xlsx"):
            wb = openpyxl.load_workbook(variant_dir / fname, data_only=True)
            assert wb.sheetnames
        with (variant_dir / "trial_balance.csv").open(newline="", encoding="utf-8") as fh:
            assert next(csv.reader(fh)) == ["Account", "Name", "Lead Sheet", "Debit", "Credit"]
        with (variant_dir / "ajes.csv").open(newline="", encoding="utf-8") as fh:
            assert next(csv.reader(fh)) == [
                "Entry",
                "Status",
                "Account",
                "Debit",
                "Credit",
                "Description",
            ]

        # DOCX/PDF open with at least one page/section.
        for fname in ("draft_fs.docx", "py_fs.docx"):
            doc = DocxDocument(variant_dir / fname)
            assert len(doc.tables) >= 1
        for fname in ("draft_fs.pdf", "py_fs.pdf"):
            pdf = pymupdf.open(variant_dir / fname)
            assert pdf.page_count >= 1
            pdf.close()

        # Canonical run loads as a valid TieOutRun with TB + AJEs + mappings.
        run = TieOutRun.load(variant_dir / "canonical_run.json")
        assert run.tb_accounts and run.ajes and run.mappings and run.figures
        statuses = {a.status.value for a in run.ajes}
        assert statuses == {"posted", "proposed"}
        payload = json.loads((variant_dir / "expected_exceptions.json").read_text(encoding="utf-8"))
        assert payload["company"] == variant_dir.parent.name
        assert payload["variant"] == variant_dir.name
        assert payload["unit"] in {"dollars", "thousands"}


def test_synthetic_harness_perfect_recall_precision(tmp_path: Path) -> None:
    _generator, harness, root = _generated(tmp_path)
    overall = harness.evaluate_root(root)

    assert overall.passed
    assert overall.recall == 1.0
    assert overall.precision == 1.0
    assert overall.false_positives == 0
    assert overall.false_negatives == 0
    assert overall.rounding_matched == overall.rounding_expected > 0

    for result in overall.variants:
        assert result.passed, result
        assert result.recall == 1.0 and result.precision == 1.0
        if result.variant == "clean":
            assert result.exceptions_actual == 0
            assert result.true_positives == 0
        else:
            assert result.exceptions_actual >= 8
            assert result.rounding_matched == result.rounding_expected == 1


def test_planted_rounding_is_pass_rounding_not_exception(tmp_path: Path) -> None:
    _generator, _harness, root = _generated(tmp_path)
    for company_dir in sorted(p for p in root.iterdir() if p.is_dir()):
        run = TieOutRun.load(company_dir / "planted_errors" / "canonical_run.json")
        checks = run_tie_engine(run)
        rounding = [c for c in checks if c.status is CheckStatus.PASS_ROUNDING]
        assert len(rounding) == 1, company_dir
        assert rounding[0].mapping_id == "m_n5_face"
        assert not any(
            c.mapping_id == "m_n5_face" and c.status is CheckStatus.EXCEPTION for c in checks
        )
        # The 8 planted exception scenarios (+ balance-sheet cascade) all fire.
        exc_keys = {
            (c.check_type.value, c.mapping_id) for c in checks if c.status is CheckStatus.EXCEPTION
        }
        assert ("note_to_face", "m_n1_face") in exc_keys
        assert ("footing", "m_foot_assets") in exc_keys
        assert ("fs_to_tb", "m_tb_ar") in exc_keys
        assert ("rollforward", "m_rf_ppe") in exc_keys
        assert ("cross_cast", "m_cc_end") in exc_keys
