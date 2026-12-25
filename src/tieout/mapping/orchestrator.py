"""Mapping orchestrator: builds number-free contexts, calls LLMProvider, and applies thresholds."""

from __future__ import annotations

import logging
import re
from collections.abc import Callable
from datetime import UTC, datetime

from tieout.mapping.config import ProviderConfig
from tieout.mapping.ollama_provider import OllamaProvider
from tieout.mapping.validation import MappingValidationError
from tieout.model import (
    AJEStatus,
    ColumnPeriod,
    DecisionSource,
    DocumentKind,
    Figure,
    LLMProvider,
    Mapping,
    MappingContext,
    MappingItemSummary,
    MappingProposal,
    MappingStatus,
    MappingTaskType,
    TieOutRun,
)

logger = logging.getLogger(__name__)

_ISO_CURR_CODES = (
    r"USD|EUR|GBP|CAD|AUD|CHF|JPY|INR|CNY|RMB|HKD|SGD|NZD|"
    r"MXN|BRL|KRW|ZAR|SEK|NOK|DKK|PLN|THB|TWD|TRY|AED|SAR|"
    r"CZK|HUF|ILS|MYR|PHP|IDR|VND|CLP|COP|PEN|ARS|RUB|UAH|RON|BGN|ISK|"
    r"LKR|PKR|BDT|NGN|KES|EGP|MAD|QAR|KWD|BHD|OMR|JOD|NPR|MMK"
)
_NOTE_REF_TOKEN_RE = re.compile(
    r"\b(?i:Note)\s+\d{1,2}(?:[A-Fa-f])?(?![\dA-Za-z]|[,.]\d|%)"
    rf"(?!\s*\(?(?i:payable|receivable|loan|credit|facility|tranche|"
    r"million|millions|thousand|thousands|billion|billions|mio|"
    r"shares|units|bps|basis\s+points|percent|pct|"
    r"us\s+dollars|dollars|cents|euros|pounds|"
    rf"k|m|mm|mn|b|bn|{_ISO_CURR_CODES})\b)"
    r"(?!\s*(?:\$|€|£|¥|₹|%))",
)
_YEAR_TOKEN_RE = re.compile(r"\b(?:19|20)\d{2}\b")
_CURR_PAT = rf"(?:US\$|{_ISO_CURR_CODES}|kr\.?|Rs\.?|\$|€|£|¥|₹)"
_SCALE_PAT = (
    r"(?:thousand(?:s)?|million(?:s)?|billion(?:s)?|trillion(?:s)?|"
    r"mio|mm|mn|bn|tn|k|m|b|shares|units|bps|basis\s+points|percent|pct)"
)
_CURR_OR_SCALED_NUMBER_RE = re.compile(
    rf"{_CURR_PAT}\s*\(?\s*[+-]?\d+(?:,\d+)*(?:\.\d+)?(?:\s*(?:{_SCALE_PAT})\b|\s*%)?\s*\)?"
    rf"|\b\d+(?:,\d+)*(?:\.\d+)?\s*(?:(?:{_SCALE_PAT})\b|%|\(?{_CURR_PAT}\)?|us\s+dollars|dollars|cents|euros|pounds)",
    re.I,
)
_NUM_WITH_SUFFIX_PAT = (
    rf"[+-]?\d+(?:,\d+)*(?:\.\d+)?"
    rf"(?:\s*(?:(?:{_SCALE_PAT})\b(?:\s+(?:of\s+)?(?:dollars|euros|pounds|{_CURR_PAT}))?|%|(?:{_CURR_PAT})))?"
)
_ANY_NUMBER_EXPR_RE = re.compile(
    rf"(?:{_CURR_PAT}\s*)?"
    rf"(?:\(\s*{_NUM_WITH_SUFFIX_PAT}\s*\)|{_NUM_WITH_SUFFIX_PAT})",
    re.I,
)


def _alpha_placeholder(idx: int) -> str:
    """Build a strictly digit-free placeholder token so numeric redaction cannot touch it."""
    chars: list[str] = []
    n = idx
    while True:
        chars.append(chr(ord("A") + (n % 26)))
        n = n // 26 - 1
        if n < 0:
            break
    return f"__TIEOUT_STRUCT_{''.join(reversed(chars))}__"


def sanitize_label_for_llm(text: str, *, keep_years: bool = False) -> str:
    """Redact ALL monetary/numeric expressions from document text before sending to an LLM.

    Preserves only explicit structural markers ('Note <1-2 digits>', and non-currency 4-digit
    years ONLY when `keep_years=True` on period column headers).
    """
    saved: list[tuple[str, str]] = []

    def _stash(match: re.Match[str]) -> str:
        token = _alpha_placeholder(len(saved))
        saved.append((token, match.group(0)))
        return token

    # Redact currency-prefixed or scaled amounts BEFORE stashing years so "$2025", "EUR 1999",
    # and "1950 million" never leak even when keep_years=True.
    work = _CURR_OR_SCALED_NUMBER_RE.sub("[AMOUNT]", text)
    work = _NOTE_REF_TOKEN_RE.sub(_stash, work)
    if keep_years:
        work = _YEAR_TOKEN_RE.sub(_stash, work)

    work = _ANY_NUMBER_EXPR_RE.sub("[AMOUNT]", work)

    for token, original in saved:
        work = work.replace(token, original)
    return " ".join(work.split())


# Strict lead-sheet code: 1-4 ASCII letters, optional single '-', '_' or whitespace separator,
# then either 1-4 letters (e.g. LS-A, LS-PPE) or 1-4 digits with an optional trailing letter.
# No currency signs, commas, decimal points, percent, parentheses, plus, or 5+ digit runs.
_LEAD_SHEET_CODE_RE = re.compile(
    r"(?:[A-Za-z]{1,4}(?:[-_\s][A-Za-z]{1,4})?"
    r"|[A-Za-z]{1,4}[-_\s]?\d{1,4}[A-Za-z]?)"
)
_LEAD_SHEET_CURRENCY_PREFIXES = frozenset(
    {
        *(_ISO_CURR_CODES.split("|")),
        "US",
        "RS",
        "KR",
        "RM",
        "NT",
        "HK",
        "ZL",
        "LE",
    }
)
_LEAD_SHEET_SCALE_SUFFIXES = frozenset({"k", "m", "b"})


def sanitize_lead_sheet_ref(ref: str) -> str:
    """Preserve short alphanumeric lead-sheet codes while redacting anything amount-like.

    The strict lead-sheet pattern only accepts a fullmatch, rejects ISO/alias currency prefixes
    (e.g. USD100, EUR 500, Rs100, kr50), rejects scale suffixes (e.g. LS-100k), and rejects any
    commas, decimals, currency signs, percent, parentheses, plus, or 5+ digit numbers. Anything
    else falls back to `sanitize_label_for_llm` so monetary leaks are still fully redacted.
    """
    stripped = ref.strip()
    match = _LEAD_SHEET_CODE_RE.fullmatch(stripped)
    if match is not None:
        prefix_match = re.match(r"[A-Za-z]+", stripped)
        prefix = (prefix_match.group(0) if prefix_match is not None else "").upper()
        has_digits = any(ch.isdigit() for ch in stripped)
        suffix_match = re.search(r"[A-Za-z]$", stripped) if has_digits else None
        suffix = suffix_match.group(0).lower() if suffix_match is not None else ""
        if prefix not in _LEAD_SHEET_CURRENCY_PREFIXES and not (
            has_digits and suffix in _LEAD_SHEET_SCALE_SUFFIXES
        ):
            return " ".join(stripped.split())
    return sanitize_label_for_llm(ref)


# Registry allowing extra API-key providers (Gemini, Anthropic, OpenAI) to register
_PROVIDER_FACTORIES: dict[str, Callable[[ProviderConfig], LLMProvider]] = {
    "ollama": lambda cfg: OllamaProvider(cfg),
}


def register_provider(name: str, factory: Callable[[ProviderConfig], LLMProvider]) -> None:
    """Register a named LLMProvider factory (used by extra providers in M6)."""
    _PROVIDER_FACTORIES[name.strip().lower()] = factory


def create_provider(config: ProviderConfig) -> LLMProvider:
    """Instantiate the configured LLMProvider (defaults to local Ollama)."""
    key = config.provider.strip().lower()
    if key not in _PROVIDER_FACTORIES and key in ("gemini", "anthropic", "openai"):
        from tieout.mapping.api_providers import register_api_providers

        register_api_providers()
    if key not in _PROVIDER_FACTORIES:
        available = ", ".join(sorted(_PROVIDER_FACTORIES))
        raise ValueError(
            f"Unknown or unconfigured AI provider {config.provider!r}. Available: {available}"
        )
    return _PROVIDER_FACTORIES[key](config)


def build_mapping_contexts(run: TieOutRun) -> list[MappingContext]:
    """Build strictly number-free MappingContext objects for every applicable mapping task."""
    draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
    py_doc = run.document_by_kind(DocumentKind.PY_FS)
    if draft_doc is None:
        return []

    draft_figs = [f for f in run.figures if f.source_location.document_id == draft_doc.id]
    stmt_ids = {s.id for s in run.statements if s.document_id == draft_doc.id}
    note_ids = {n.id for n in run.notes if n.document_id == draft_doc.id}

    face_figs = [f for f in draft_figs if f.statement_or_note_id in stmt_ids]
    note_figs = [f for f in draft_figs if f.statement_or_note_id in note_ids]

    contexts: list[MappingContext] = []

    # 1. Table structure (footing, cross-cast, roll-forward)
    if draft_figs:
        items = [_fig_summary(f) for f in draft_figs]
        if py_doc is not None:
            items.extend(
                _fig_summary(f) for f in run.figures if f.source_location.document_id == py_doc.id
            )
        contexts.append(
            MappingContext(
                task=MappingTaskType.TABLE_STRUCTURE,
                source_items=items,
                target_items=items,
                allowed_ids=[i.id for i in items],
            )
        )

    # 2. Note totals -> Face statement lines
    if note_figs and face_figs:
        src = [_fig_summary(f) for f in note_figs]
        tgt = [_fig_summary(f) for f in face_figs]
        contexts.append(
            MappingContext(
                task=MappingTaskType.NOTE_TO_FACE,
                source_items=src,
                target_items=tgt,
                allowed_ids=[i.id for i in (*src, *tgt)],
            )
        )

    # 3. FS lines -> Trial Balance accounts (including accounts introduced by posted AJEs)
    if (run.tb_accounts or run.ajes) and face_figs:
        cy_face = [
            f
            for f in face_figs
            if f.column
            in (ColumnPeriod.CY, ColumnPeriod.CLOSING, ColumnPeriod.TOTAL, ColumnPeriod.OTHER)
            and not f.is_total
            and not f.is_subtotal
        ]
        if cy_face:
            src = [_fig_summary(f) for f in cy_face]
            tgt = [
                MappingItemSummary(
                    id=a.id,
                    label=f"{a.number} {sanitize_label_for_llm(a.name)}".strip(),
                    context="Trial Balance",
                    group_ref=sanitize_lead_sheet_ref(a.lead_sheet_ref or ""),
                )
                for a in run.tb_accounts
            ]
            seen_acct_nums = {a.number for a in run.tb_accounts}
            for aje in run.ajes:
                if aje.status is not AJEStatus.POSTED:
                    continue
                for line in aje.lines:
                    if line.account_number not in seen_acct_nums:
                        seen_acct_nums.add(line.account_number)
                        tgt.append(
                            MappingItemSummary(
                                id=f"tb_{line.account_number}",
                                label=(
                                    f"{line.account_number} "
                                    f"{sanitize_label_for_llm(line.account_name)}"
                                ).strip(),
                                context="Posted AJE Account",
                            )
                        )
            contexts.append(
                MappingContext(
                    task=MappingTaskType.FS_TO_TB,
                    source_items=src,
                    target_items=tgt,
                    allowed_ids=[i.id for i in (*src, *tgt)],
                )
            )

    # 4. PY comparatives (only when PY FS is provided)
    if py_doc is not None:
        draft_py_figs = [f for f in draft_figs if f.column is ColumnPeriod.PY]
        py_fs_figs = [f for f in run.figures if f.source_location.document_id == py_doc.id]
        if draft_py_figs and py_fs_figs:
            src = [_fig_summary(f) for f in draft_py_figs]
            tgt = [_fig_summary(f) for f in py_fs_figs]
            contexts.append(
                MappingContext(
                    task=MappingTaskType.PY_COMPARATIVE,
                    source_items=src,
                    target_items=tgt,
                    allowed_ids=[i.id for i in (*src, *tgt)],
                )
            )

    # 5. Same concept / internal consistency (NI, Cash, Depreciation, BS balance, RE, same_as)
    if draft_figs:
        all_items = [_fig_summary(f) for f in draft_figs]
        if py_doc is not None:
            all_items.extend(
                _fig_summary(f) for f in run.figures if f.source_location.document_id == py_doc.id
            )
        contexts.append(
            MappingContext(
                task=MappingTaskType.SAME_CONCEPT,
                source_items=all_items,
                target_items=all_items,
                allowed_ids=[i.id for i in all_items],
            )
        )

    return contexts


def run_ai_mapping(
    run: TieOutRun,
    provider: LLMProvider,
    *,
    warning_callback: Callable[[str], None] | None = None,
) -> list[Mapping]:
    """Run all mapping tasks via `provider`, threshold confidence, and populate `run.mappings`.

    - Displays a clear privacy warning before calling any non-local API provider.
    - High-confidence mappings (>= settings.confidence_threshold) are ACCEPTED.
    - Low-confidence mappings (< threshold) go to PENDING_REVIEW.
    - Tasks whose LLM response fails validation after retry are recorded as failed mapping
      tasks (never fabricating bogus self-mappings!).
    """
    if not provider.is_local:
        warn_msg = (
            f"WARNING: API provider '{provider.provider_name}' ({provider.model_name}) "
            "is external. Redacted document structure and labels will be sent to the provider."
        )
        if warning_callback is not None:
            warning_callback(warn_msg)
        else:
            logger.warning(warn_msg)

    run.settings.provider = provider.provider_name
    run.settings.model = provider.model_name

    contexts = build_mapping_contexts(run)
    threshold = run.settings.confidence_threshold
    mappings: list[Mapping] = []
    failed_tasks: list[dict[str, str]] = []
    seen_keys: set[tuple[str, tuple[str, ...], tuple[str, ...]]] = set()
    counter = 0

    for ctx in contexts:
        try:
            response = provider.map(ctx.task, ctx)
        except MappingValidationError:
            # Never fabricate self-mappings or persist rejected LLM text; record a static reason
            failed_tasks.append(
                {"task": ctx.task.value, "reason": "Strict schema or no-numbers validation failed."}
            )
            if warning_callback is not None:
                warning_callback(
                    f"Mapping task '{ctx.task.value}' failed validation after retry "
                    "and requires manual mapping."
                )
            continue

        for proposal in response.mappings:
            dedup_key = (
                proposal.relation.value,
                tuple(proposal.from_ids),
                tuple(proposal.to_ids),
            )
            if dedup_key in seen_keys:
                continue
            seen_keys.add(dedup_key)

            counter += 1
            mappings.append(_proposal_to_mapping(counter, proposal, threshold, ctx.task))

    draft_doc = run.document_by_kind(DocumentKind.DRAFT_FS)
    if draft_doc is not None and failed_tasks:
        draft_doc.metadata["failed_mapping_tasks"] = failed_tasks

    run.mappings = mappings
    return mappings


def _proposal_to_mapping(
    index: int,
    proposal: MappingProposal,
    threshold: float,
    task: MappingTaskType,
) -> Mapping:
    status = (
        MappingStatus.ACCEPTED if proposal.confidence >= threshold else MappingStatus.PENDING_REVIEW
    )
    meta: dict[str, object] = {"task": task.value}
    if proposal.py_closing_id:
        meta["py_closing_id"] = proposal.py_closing_id
    if proposal.subtype:
        meta["subtype"] = proposal.subtype

    return Mapping(
        id=f"map_{index:03d}",
        from_ids=list(proposal.from_ids),
        to_ids=list(proposal.to_ids),
        relation=proposal.relation,
        confidence=proposal.confidence,
        decided_by=DecisionSource.AI,
        status=status,
        rationale=proposal.rationale,
        decided_at=datetime.now(UTC),
        signs=dict(proposal.signs),
        metadata=meta,
    )


def _fig_summary(fig: Figure) -> MappingItemSummary:
    """Create a strictly number-free summary of a Figure (never includes monetary amounts!)."""
    return MappingItemSummary(
        id=fig.id,
        label=sanitize_label_for_llm(fig.label, keep_years=False),
        context=sanitize_label_for_llm(fig.section or fig.statement_or_note_id, keep_years=False),
        section=fig.statement_or_note_id,
        period=sanitize_label_for_llm(fig.column_header or fig.column.value, keep_years=True),
        is_total=fig.is_total,
        is_subtotal=fig.is_subtotal,
    )
