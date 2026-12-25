"""Recall/precision harness for synthetic tie-out variants.

Loads each variant's canonical TieOutRun (or a custom run via loader callback),
executes tieout.engine.run_tie_engine, and validates:
- Exact multiset matching on (check_type, mapping_id, subtype) without collapsing duplicates.
- Exact expected_difference Decimal verification for every expected exception.
- Exact PASS_ROUNDING verification for every expected rounding item.
"""

from __future__ import annotations

import argparse
import json
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

from tieout.engine import run_tie_engine
from tieout.model import CheckResult, CheckStatus, TieOutRun

RunLoader = Callable[[Path], TieOutRun]
Key = tuple[str, str | None, str]


def load_canonical_run(variant_dir: Path) -> TieOutRun:
    """Default loader: canonical_run.json written by generate_synthetic."""
    return TieOutRun.load(variant_dir / "canonical_run.json")


@dataclass(frozen=True)
class VariantResult:
    company: str
    variant: str
    recall: float
    precision: float
    true_positives: int
    false_positives: int
    false_negatives: int
    amount_mismatches: int
    rounding_matched: int
    rounding_expected: int
    exceptions_actual: int
    passed: bool


@dataclass(frozen=True)
class OverallResult:
    variants: list[VariantResult]
    recall: float
    precision: float
    true_positives: int
    false_positives: int
    false_negatives: int
    amount_mismatches: int
    rounding_matched: int
    rounding_expected: int
    passed: bool


def _rate(numerator: int, denominator: int) -> float:
    return 1.0 if denominator == 0 else numerator / denominator


def _check_key(check: CheckResult) -> Key:
    subtype = (
        str(check.metadata.get("subtype", "")) if check.check_type.value == "rollforward" else ""
    )
    return (check.check_type.value, check.mapping_id, subtype)


def _expected_entries(payload: dict[str, Any], field_name: str) -> list[tuple[Key, Decimal | None]]:
    entries: list[tuple[Key, Decimal | None]] = []
    for item in payload.get(field_name, []):
        subtype = str(item.get("subtype", ""))
        key: Key = (str(item["check_type"]), str(item["mapping_id"]), subtype)
        diff_raw = item.get("expected_difference")
        diff_dec = Decimal(str(diff_raw)) if diff_raw is not None else None
        entries.append((key, diff_dec))
    return entries


def evaluate_variant(variant_dir: Path, run_loader: RunLoader | None = None) -> VariantResult:
    """Run the engine on one variant folder and score it against its answer key."""
    payload = json.loads((variant_dir / "expected_exceptions.json").read_text("utf-8"))
    company = str(payload.get("company", variant_dir.parent.name))
    variant = str(payload.get("variant", variant_dir.name))
    loader = run_loader or load_canonical_run
    run = loader(variant_dir)
    checks = run_tie_engine(run)

    actual_exc_checks = [c for c in checks if c.status is CheckStatus.EXCEPTION]
    actual_exc_counter: Counter[Key] = Counter(_check_key(c) for c in actual_exc_checks)
    actual_diff_by_key: dict[Key, list[Decimal | None]] = {}
    for c in actual_exc_checks:
        actual_diff_by_key.setdefault(_check_key(c), []).append(c.difference)

    expected_exc_entries = _expected_entries(payload, "expected_exceptions")
    expected_exc_counter: Counter[Key] = Counter(k for k, _d in expected_exc_entries)

    tp = sum((actual_exc_counter & expected_exc_counter).values())
    fp = sum((actual_exc_counter - expected_exc_counter).values())
    fn = sum((expected_exc_counter - actual_exc_counter).values())

    # Verify exact expected_difference amounts 1-to-1 (consuming each actual match once)
    remaining_diffs_by_key: dict[Key, list[Decimal | None]] = {
        k: list(v) for k, v in actual_diff_by_key.items()
    }
    amount_mismatches = 0
    for key, exp_diff in expected_exc_entries:
        if exp_diff is None:
            continue
        bucket = remaining_diffs_by_key.get(key, [])
        match_idx = next((i for i, d in enumerate(bucket) if d is not None and d == exp_diff), None)
        if match_idx is None:
            amount_mismatches += 1
        else:
            bucket.pop(match_idx)

    actual_rnd_counter: Counter[Key] = Counter(
        _check_key(c) for c in checks if c.status is CheckStatus.PASS_ROUNDING
    )
    expected_rnd_entries = _expected_entries(payload, "expected_rounding")
    expected_rnd_counter: Counter[Key] = Counter(k for k, _d in expected_rnd_entries)

    matched = sum((actual_rnd_counter & expected_rnd_counter).values())
    extra_rounding = sum((actual_rnd_counter - expected_rnd_counter).values())
    raw_exceptions = len(actual_exc_checks)
    clean_ok = variant != "clean" or raw_exceptions == 0
    rounding_ok = matched == len(expected_rnd_entries) and extra_rounding == 0
    passed = fp == 0 and fn == 0 and amount_mismatches == 0 and clean_ok and rounding_ok
    return VariantResult(
        company=company,
        variant=variant,
        recall=_rate(tp, tp + fn),
        precision=_rate(tp, tp + fp),
        true_positives=tp,
        false_positives=fp,
        false_negatives=fn,
        amount_mismatches=amount_mismatches,
        rounding_matched=matched,
        rounding_expected=len(expected_rnd_entries),
        exceptions_actual=raw_exceptions,
        passed=passed,
    )


def discover_variants(root: Path) -> list[Path]:
    """All company/variant folders under root that carry an answer key."""
    dirs: list[Path] = []
    for company_dir in sorted(p for p in root.iterdir() if p.is_dir()):
        for variant_dir in sorted(p for p in company_dir.iterdir() if p.is_dir()):
            if (variant_dir / "expected_exceptions.json").exists():
                dirs.append(variant_dir)
    return dirs


def evaluate_root(root: Path, run_loader: RunLoader | None = None) -> OverallResult:
    """Evaluate every variant under root and aggregate recall/precision."""
    results = [evaluate_variant(d, run_loader=run_loader) for d in discover_variants(root)]
    tp = sum(r.true_positives for r in results)
    fp = sum(r.false_positives for r in results)
    fn = sum(r.false_negatives for r in results)
    amt_mm = sum(r.amount_mismatches for r in results)
    matched = sum(r.rounding_matched for r in results)
    expected_rnd = sum(r.rounding_expected for r in results)
    recall = _rate(tp, tp + fn)
    precision = _rate(tp, tp + fp)
    passed = (
        bool(results)
        and recall == 1.0
        and precision == 1.0
        and fp == 0
        and fn == 0
        and amt_mm == 0
        and matched == expected_rnd
        and all(r.passed for r in results)
    )
    return OverallResult(
        variants=results,
        recall=recall,
        precision=precision,
        true_positives=tp,
        false_positives=fp,
        false_negatives=fn,
        amount_mismatches=amt_mm,
        rounding_matched=matched,
        rounding_expected=expected_rnd,
        passed=passed,
    )


def _print_report(overall: OverallResult) -> None:
    for r in overall.variants:
        print(
            f"{r.company}/{r.variant}: recall={r.recall:.3f} precision={r.precision:.3f} "
            f"tp={r.true_positives} fp={r.false_positives} fn={r.false_negatives} "
            f"amt_mm={r.amount_mismatches} rounding={r.rounding_matched}/{r.rounding_expected} "
            f"exceptions={r.exceptions_actual} passed={r.passed}"
        )
    print(
        f"overall: recall={overall.recall:.3f} precision={overall.precision:.3f} "
        f"tp={overall.true_positives} fp={overall.false_positives} "
        f"fn={overall.false_negatives} amt_mm={overall.amount_mismatches} "
        f"rounding={overall.rounding_matched}/{overall.rounding_expected} passed={overall.passed}"
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Score synthetic tie-out harness")
    parser.add_argument("--root", type=Path, default=Path("testdata/synthetic"))
    args = parser.parse_args(argv)
    if not args.root.exists():
        print(f"root not found: {args.root}")
        return 1
    overall = evaluate_root(args.root)
    _print_report(overall)
    return 0 if overall.passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
