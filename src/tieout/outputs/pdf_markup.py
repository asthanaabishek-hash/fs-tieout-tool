from __future__ import annotations

from collections import defaultdict
from decimal import Decimal
from pathlib import Path

import pymupdf

from tieout.engine.common import format_unit_amount
from tieout.model import CheckResult, CheckStatus, DocumentKind, PresentationUnit, TieOutRun
from tieout.model.constants import DISCLAIMER, TICKMARK_LEGEND

# Colors (RGB 0..1)
_COLOR_PASS = (0.0, 0.45, 0.35)  # teal/green
_COLOR_ROUNDING = (0.85, 0.45, 0.0)  # amber/orange
_COLOR_EXCEPTION = (0.80, 0.0, 0.0)  # red
_COLOR_NOT_PERFORMED = (0.45, 0.45, 0.45)  # grey
_COLOR_BADGE_BG = (1.0, 1.0, 0.94)  # light yellow background for visibility
_COLOR_BLACK = (0.0, 0.0, 0.0)
_COLOR_LEADER = (0.78, 0.78, 0.78)
_COLOR_OCR_BG = (1.0, 0.95, 0.80)  # light amber warning background
_COLOR_OCR_BORDER = (0.85, 0.50, 0.0)  # amber border
_COLOR_OCR_TEXT = (0.40, 0.22, 0.0)  # dark amber text

_FONT_SIZE = 6.5
_BADGE_PAD_X = 1.5
_BADGE_PAD_Y = 1.0
_RIGHT_MARGIN = 6.0
_LEFT_MARGIN = 6.0
_MARGIN_EXTENSION = 210.0
_ANNOT_ICON_SIZE = 17.0


def _fmt_money(
    value: Decimal | None,
    unit: PresentationUnit = PresentationUnit.DOLLARS,
) -> str:
    return "N/A" if value is None else format_unit_amount(value, unit)


def _status_color(status: CheckStatus) -> tuple[float, float, float]:
    if status is CheckStatus.PASS:
        return _COLOR_PASS
    if status is CheckStatus.PASS_ROUNDING:
        return _COLOR_ROUNDING
    if status is CheckStatus.EXCEPTION:
        return _COLOR_EXCEPTION
    return _COLOR_NOT_PERFORMED


def _status_rank(status: CheckStatus) -> int:
    # Higher rank = more severe/important to show prominently.
    order = {
        CheckStatus.PASS: 1,
        CheckStatus.PASS_ROUNDING: 2,
        CheckStatus.NOT_PERFORMED: 3,
        CheckStatus.EXCEPTION: 4,
    }
    return order.get(status, 0)


def _badge_label(check: CheckResult) -> str:
    code = (check.tickmark_code or "").strip()
    base = str(check.metadata.get("base_tickmark") or "").strip()
    if check.status is CheckStatus.EXCEPTION:
        ref = base if base and base != "!" else (code if code and code != "!" else "")
        return f"! {ref}".strip() if ref else "!"
    if check.status is CheckStatus.NOT_PERFORMED:
        return "?" if (not code or code == "?") else f"? {code}".strip()
    if check.status is CheckStatus.PASS_ROUNDING:
        return code if code else "R"
    return code or "OK"


def _annotation_comment(check: CheckResult, unit: PresentationUnit) -> str:
    expected = _fmt_money(check.expected, unit)
    actual = _fmt_money(check.actual, unit)
    diff = _fmt_money(check.difference, unit)
    unit_suffix = f" ({unit.display_label})"
    desc = check.description or "Check exception"
    reason = f" Reason: {check.reason}" if check.reason else ""
    return (
        f"EXCEPTION: {desc}. "
        f"Expected: {expected}. Actual: {actual}. Difference: {diff}{unit_suffix}.{reason}"
    )


def _collect_figure_checks(run: TieOutRun) -> dict[str, list[CheckResult]]:
    """Map figure_id -> list of checks referencing it (deduped by check id)."""
    by_fig: dict[str, list[CheckResult]] = defaultdict(list)
    seen: set[tuple[str, str]] = set()
    for check in run.checks:
        for fid in check.figure_ids:
            key = (fid, check.id)
            if key in seen:
                continue
            seen.add(key)
            by_fig[fid].append(check)
    return by_fig


def _is_draft_fs_figure(run: TieOutRun, figure_doc_id: str) -> bool:
    draft = run.document_by_kind(DocumentKind.DRAFT_FS)
    return draft is not None and figure_doc_id == draft.id


def _wrap_text(text: str, max_chars: int) -> list[str]:
    words = text.split()
    if not words:
        return [""]
    lines: list[str] = []
    cur = words[0]
    for word in words[1:]:
        if len(cur) + 1 + len(word) <= max_chars:
            cur += " " + word
        else:
            lines.append(cur)
            cur = word
    lines.append(cur)
    return lines


def _pdf_safe(text: str) -> str:
    """Normalize dashes unsupported by built-in PDF Helvetica to ASCII hyphens."""
    return text.replace("\u2014", "-").replace("\u2013", "-")


def _build_legend_page_doc(run: TieOutRun) -> pymupdf.Document:
    """Create a single-page legend/summary PDF as a pymupdf Document."""
    doc = pymupdf.open()
    page = doc.new_page(width=612, height=792)  # US Letter

    left = 36.0
    right = 576.0
    y = 42.0

    title = _pdf_safe("Financial Statement Tie-Out — Marked-Up Draft FS")
    page.insert_text((left, y), title, fontsize=16, fontname="helv", color=_COLOR_BLACK)
    y += 22.0

    counts = {
        CheckStatus.PASS: 0,
        CheckStatus.PASS_ROUNDING: 0,
        CheckStatus.EXCEPTION: 0,
        CheckStatus.NOT_PERFORMED: 0,
    }
    for c in run.checks:
        counts[c.status] = counts.get(c.status, 0) + 1

    meta_lines = [
        f"Run ID: {run.run_id}",
        (
            f"Reporting Date: {run.settings.reporting_date or 'N/A'}    "
            f"PY Date: {run.settings.py_date or 'N/A'}"
        ),
        f"Presentation Unit: {run.settings.unit.value} ({run.settings.unit.display_label})",
        f"Rounding Tolerance: {_fmt_money(run.settings.tolerance, run.settings.unit)} "
        f"({run.settings.unit.display_label})",
        f"AI Provider / Model: {run.settings.provider or 'N/A'} / {run.settings.model or 'N/A'}",
        (
            "Status Counts: "
            f"Pass={counts[CheckStatus.PASS]}, "
            f"Rounding={counts[CheckStatus.PASS_ROUNDING]}, "
            f"Exceptions={counts[CheckStatus.EXCEPTION]}, "
            f"Not Performed={counts[CheckStatus.NOT_PERFORMED]}"
        ),
    ]
    for line in meta_lines:
        page.insert_text((left, y), line, fontsize=9.5, fontname="helv", color=_COLOR_BLACK)
        y += 14.0

    y += 6.0

    ocr_backends: list[str] = []
    for src_doc in run.documents:
        if src_doc.metadata.get("ocr_used"):
            raw_backend = str(
                src_doc.metadata.get("ocr_backend")
                or src_doc.metadata.get("extraction_method")
                or "ocr"
            )
            if raw_backend.startswith("ocr:"):
                raw_backend = raw_backend[4:]
            if raw_backend not in ocr_backends:
                ocr_backends.append(raw_backend)

    if ocr_backends:
        notice = (
            "OCR Verification Notice: One or more source documents were extracted using "
            f"local OCR ({', '.join(ocr_backends)}). OCR can misread digits or signs; "
            "verify material figures against the source document."
        )
        notice_lines = [_pdf_safe(line) for line in _wrap_text(notice, 90)]
        line_h = 13.0
        pad_x = 10.0
        pad_y = 8.0
        box_top = y - 2.0
        box_bottom = box_top + len(notice_lines) * line_h + pad_y * 2.0
        page.draw_rect(
            pymupdf.Rect(left, box_top, right, box_bottom),
            color=_COLOR_OCR_BORDER,
            fill=_COLOR_OCR_BG,
            width=1.0,
        )
        text_y = box_top + pad_y + 10.0
        for line in notice_lines:
            page.insert_text(
                (left + pad_x, text_y),
                line,
                fontsize=9.0,
                fontname="hebo",
                color=_COLOR_OCR_TEXT,
            )
            text_y += line_h
        y = box_bottom + 18.0

    page.insert_text((left, y), "Tickmark Legend", fontsize=12, fontname="helv", color=_COLOR_BLACK)
    y += 14.0

    col_symbol_x = left
    col_meaning_x = left + 90.0
    row_h = 16.0
    table_top = y

    page.draw_rect(
        pymupdf.Rect(left, y - 11, right, y + 5),
        color=(0.2, 0.2, 0.2),
        fill=(0.93, 0.93, 0.93),
        width=0.5,
    )
    page.insert_text(
        (col_symbol_x + 4, y), "Tickmark", fontsize=9, fontname="hebo", color=_COLOR_BLACK
    )
    page.insert_text(
        (col_meaning_x + 4, y), "Meaning", fontsize=9, fontname="hebo", color=_COLOR_BLACK
    )
    y += row_h

    for symbol, meaning in TICKMARK_LEGEND:
        meaning_lines = _wrap_text(_pdf_safe(meaning), 78)
        block_h = max(row_h, 12.0 * len(meaning_lines) + 4.0)
        page.draw_rect(
            pymupdf.Rect(left, y - 11, right, y - 11 + block_h),
            color=(0.75, 0.75, 0.75),
            width=0.4,
        )
        page.insert_text(
            (col_symbol_x + 4, y),
            _pdf_safe(symbol),
            fontsize=9,
            fontname="helv",
            color=_COLOR_BLACK,
        )
        for i, mline in enumerate(meaning_lines):
            page.insert_text(
                (col_meaning_x + 4, y + i * 12.0),
                mline,
                fontsize=8.8,
                fontname="helv",
                color=_COLOR_BLACK,
            )
        y += block_h

    page.draw_line(
        (col_meaning_x, table_top - 11),
        (col_meaning_x, y - 11),
        color=(0.75, 0.75, 0.75),
        width=0.4,
    )
    page.draw_rect(
        pymupdf.Rect(left, table_top - 11, right, y - 11),
        color=(0.2, 0.2, 0.2),
        width=0.6,
    )

    y += 18.0
    page.insert_text((left, y), "Disclaimer", fontsize=12, fontname="helv", color=(0.6, 0.0, 0.0))
    y += 14.0
    for line in _wrap_text(DISCLAIMER, 95):
        page.insert_text((left, y), line, fontsize=9.5, fontname="helv", color=(0.2, 0.2, 0.2))
        y += 13.0

    y += 10.0
    note = (
        "Tickmarks are placed on draft financial statement pages at the source figure locations. "
        "Exception (!) badges include a PDF annotation with expected, actual, and difference "
        "amounts."
    )
    for line in _wrap_text(note, 95):
        page.insert_text((left, y), line, fontsize=8.5, fontname="helv", color=(0.25, 0.25, 0.25))
        y += 12.0

    return doc


def _select_display_checks(checks: list[CheckResult]) -> list[CheckResult]:
    """Pick the checks to display for a single figure.

    Rules:
    - Show all EXCEPTION checks (each gets ! and annotation).
    - Show NOT_PERFORMED checks if present.
    - For PASS/PASS_ROUNDING, dedupe by badge label and keep one.
    - If an exception exists, still keep non-conflicting pass context badges.
    """
    unique: list[CheckResult] = []
    seen: set[tuple[object, ...]] = set()
    for c in checks:
        key = (
            c.status.value,
            _badge_label(c),
            c.description,
            str(c.expected),
            str(c.actual),
            str(c.difference),
            c.id,
        )
        if key in seen:
            continue
        seen.add(key)
        unique.append(c)

    exceptions = [c for c in unique if c.status is CheckStatus.EXCEPTION]
    not_perf = [c for c in unique if c.status is CheckStatus.NOT_PERFORMED]
    rounding = [c for c in unique if c.status is CheckStatus.PASS_ROUNDING]
    passes = [c for c in unique if c.status is CheckStatus.PASS]

    def dedupe_by_label(items: list[CheckResult]) -> list[CheckResult]:
        out: list[CheckResult] = []
        seen_labels: set[str] = set()
        for it in items:
            lbl = _badge_label(it)
            if lbl in seen_labels:
                continue
            seen_labels.add(lbl)
            out.append(it)
        return out

    rounding = dedupe_by_label(rounding)
    passes = dedupe_by_label(passes)
    not_perf = dedupe_by_label(not_perf)

    selected: list[CheckResult] = []
    selected.extend(exceptions)
    selected.extend(rounding)
    selected.extend(not_perf)

    if exceptions:
        for p in passes:
            lbl = _badge_label(p)
            if lbl and lbl not in {_badge_label(s) for s in selected}:
                selected.append(p)
            if len(selected) >= 4:
                break
    else:
        selected.extend(passes)

    return selected or unique


def _compose_badge_entries(
    checks: list[CheckResult],
) -> list[tuple[str, CheckStatus, CheckResult | None]]:
    """Return list of (label, status_for_color, source_check_for_annotation_or_None).

    Multiple PASS tickmarks are joined cleanly (e.g. "LS-A, F" / "PY").
    EXCEPTION renders as red "!" and also adds an annotation.
    """
    selected = _select_display_checks(checks)

    exceptions = [c for c in selected if c.status is CheckStatus.EXCEPTION]
    rounding = [c for c in selected if c.status is CheckStatus.PASS_ROUNDING]
    not_perf = [c for c in selected if c.status is CheckStatus.NOT_PERFORMED]
    passes = [c for c in selected if c.status is CheckStatus.PASS]

    entries: list[tuple[str, CheckStatus, CheckResult | None]] = []

    # Exception badges first (preserve failed reference codes like '! LS-B', '! PY').
    if exceptions:
        exc_refs: list[str] = []
        for c in exceptions:
            lbl = _badge_label(c)
            if lbl and lbl not in exc_refs:
                exc_refs.append(lbl)
        combined_exc = ", ".join(exc_refs) if exc_refs else "!"
        first = True
        for c in exceptions:
            entries.append((combined_exc if first else "", CheckStatus.EXCEPTION, c))
            first = False

    # Rounding badge(s) - usually "R"
    rounding_labels: list[str] = []
    for c in rounding:
        lbl = _badge_label(c).strip()
        if lbl and lbl not in rounding_labels:
            rounding_labels.append(lbl)
    if rounding_labels:
        entries.append((", ".join(rounding_labels), CheckStatus.PASS_ROUNDING, None))

    # Not performed
    np_labels: list[str] = []
    for c in not_perf:
        lbl = _badge_label(c).strip()
        if lbl and lbl not in np_labels:
            np_labels.append(lbl)
    if np_labels:
        entries.append((", ".join(np_labels), CheckStatus.NOT_PERFORMED, None))

    # PASS codes joined cleanly, e.g. "LS-A, F" or "PY"
    pass_labels: list[str] = []
    for c in passes:
        lbl = _badge_label(c).strip()
        # Avoid duplicating a bare "!" / "?" / "R" if they somehow appear as pass labels.
        if not lbl or lbl in {"!", "?", "R"}:
            continue
        if lbl not in pass_labels:
            pass_labels.append(lbl)
    if pass_labels:
        entries.append((", ".join(pass_labels), CheckStatus.PASS, None))

    if not entries and checks:
        c = sorted(checks, key=lambda x: (-_status_rank(x.status), x.id))[0]
        entries.append(
            (_badge_label(c) or "?", c.status, c if c.status is CheckStatus.EXCEPTION else None)
        )
    return entries


def _rect_collides(candidate: pymupdf.Rect, obstacles: list[pymupdf.Rect]) -> bool:
    padded = pymupdf.Rect(
        candidate.x0 - 1.0, candidate.y0 - 0.5, candidate.x1 + 1.0, candidate.y1 + 0.5
    )
    return any(padded.intersects(obs) for obs in obstacles)


def _draw_badge(
    page: pymupdf.Page,
    x: float,
    y_baseline: float,
    label: str,
    status: CheckStatus,
) -> pymupdf.Rect:
    """Draw a single badge and return its bounding Rect."""
    color = _status_color(status)
    text_len = float(pymupdf.get_text_length(label, fontname="helv", fontsize=_FONT_SIZE))
    width = text_len + _BADGE_PAD_X * 2
    rect = pymupdf.Rect(
        x,
        y_baseline - _FONT_SIZE - _BADGE_PAD_Y + 1,
        x + width,
        y_baseline + _BADGE_PAD_Y + 1,
    )
    page_h = page.rect.height
    if rect.y1 > page_h - 1:
        dy = rect.y1 - (page_h - 1)
        rect.y0 -= dy
        rect.y1 -= dy
    if rect.y0 < 1:
        dy = 1 - rect.y0
        rect.y0 += dy
        rect.y1 += dy

    page.draw_rect(rect, color=color, fill=_COLOR_BADGE_BG, width=0.6)
    text_point = pymupdf.Point(rect.x0 + _BADGE_PAD_X, rect.y1 - _BADGE_PAD_Y - 1.2)
    page.insert_text(text_point, label, fontsize=_FONT_SIZE, fontname="helv", color=color)
    return rect


def _find_non_colliding_rect(
    start_x: float,
    start_y: float,
    width: float,
    height: float,
    *,
    min_x: float,
    max_x: float,
    page_h: float,
    occupied_rects: list[pymupdf.Rect],
    step_y: float = 10.5,
) -> pymupdf.Rect:
    """Search down, then up, then across margin sub-columns to guarantee 0 overlaps."""
    w = max(width, 6.0)
    h = max(height, 6.0)
    col_step = max(w + 6.0, 24.0)
    x = min(max(start_x, min_x), max(min_x, max_x - w))
    while x + w <= max_x + 1.0:
        # Search downward first
        y = min(max(start_y, 4.0), page_h - h - 4.0)
        while y + h <= page_h - 2.0:
            cand = pymupdf.Rect(x, y, x + w, y + h)
            if not _rect_collides(cand, occupied_rects):
                return cand
            y += step_y
        # Search upward when bottom of page is crowded
        y = min(max(start_y - step_y, 4.0), page_h - h - 4.0)
        while y >= 4.0:
            cand = pymupdf.Rect(x, y, x + w, y + h)
            if not _rect_collides(cand, occupied_rects):
                return cand
            y -= step_y
        x += col_step
    # Final guaranteed-safe fallback inside right margin
    return pymupdf.Rect(min_x, 4.0, min(min_x + w, max_x), 4.0 + h)


def _add_exception_annotation(
    page: pymupdf.Page,
    anchor_point: pymupdf.Point,
    check: CheckResult,
    unit: PresentationUnit,
    occupied_rects: list[pymupdf.Rect],
    min_margin_x: float,
) -> None:
    comment = _annotation_comment(check, unit)
    icon_rect = _find_non_colliding_rect(
        anchor_point.x,
        anchor_point.y,
        _ANNOT_ICON_SIZE,
        _ANNOT_ICON_SIZE,
        min_x=min_margin_x,
        max_x=page.rect.width - 2.0,
        page_h=page.rect.height,
        occupied_rects=occupied_rects,
        step_y=_ANNOT_ICON_SIZE + 2.0,
    )
    annot_point = pymupdf.Point(icon_rect.x0, icon_rect.y0)
    try:
        annot = page.add_text_annot(annot_point, comment, icon="Comment")
        info = annot.info
        info["content"] = comment
        info["subject"] = "Tie-out exception"
        info["title"] = "TieOut"
        annot.set_info(info)
        annot.update()
        occupied_rects.append(annot.rect)
    except Exception:
        try:
            annot = page.add_text_annot(annot_point, comment)
            annot.update()
            occupied_rects.append(annot.rect)
        except Exception:
            occupied_rects.append(icon_rect)
            return


def _place_badges_for_figure(
    page: pymupdf.Page,
    bbox: pymupdf.Rect,
    checks: list[CheckResult],
    *,
    orig_page_width: float,
    unit: PresentationUnit,
    occupied_rects: list[pymupdf.Rect],
) -> None:
    entries = _compose_badge_entries(checks)
    annotated_check_ids: set[str] = set()

    labels = [label for label, _status, _chk in entries if label]
    has_exception = any(chk is not None for _lbl, _st, chk in entries)
    badge_h = _FONT_SIZE + _BADGE_PAD_Y * 2 + 1.0
    total_w = 0.0
    for i, label in enumerate(labels):
        w = (
            float(pymupdf.get_text_length(label, fontname="helv", fontsize=_FONT_SIZE))
            + _BADGE_PAD_X * 2
        )
        total_w += w + (2.0 if i < len(labels) - 1 else 0.0)
    reserved_w = total_w + (_ANNOT_ICON_SIZE + 4.0 if has_exception else 0.0)

    # Prefer inline right of figure ONLY when it has 0% collision with all figures & badges
    inline_x = bbox.x1 + 3.0
    inline_y = bbox.y1
    inline_strip = pymupdf.Rect(
        inline_x,
        inline_y - badge_h + 1.0,
        inline_x + max(reserved_w, 8.0),
        inline_y + 1.0,
    )
    use_margin = inline_strip.x1 > orig_page_width - 2.0 or _rect_collides(
        inline_strip, occupied_rects
    )

    if use_margin:
        margin_rect = _find_non_colliding_rect(
            orig_page_width + 8.0,
            bbox.y1 - badge_h + 1.0,
            min(max(reserved_w, 12.0), _MARGIN_EXTENSION - 12.0),
            badge_h,
            min_x=orig_page_width + 6.0,
            max_x=page.rect.width - 2.0,
            page_h=page.rect.height,
            occupied_rects=occupied_rects,
        )
        cursor_x = margin_rect.x0
        baseline_y = margin_rect.y1 - 1.0
        mid_y = (margin_rect.y0 + margin_rect.y1) / 2.0
        page.draw_line(
            pymupdf.Point(orig_page_width + 1.0, mid_y),
            pymupdf.Point(cursor_x - 2.0, mid_y),
            color=_COLOR_LEADER,
            width=0.5,
        )
    else:
        cursor_x = inline_x
        baseline_y = inline_y

    exception_checks: list[CheckResult] = []
    for label, status, annot_check in entries:
        if annot_check is not None and annot_check.id not in annotated_check_ids:
            exception_checks.append(annot_check)
            annotated_check_ids.add(annot_check.id)
        if not label:
            continue
        drawn_rect = _draw_badge(page, cursor_x, baseline_y, label, status)
        occupied_rects.append(drawn_rect)
        cursor_x = drawn_rect.x1 + 2.0

    for exc_check in exception_checks:
        icon_anchor = pymupdf.Point(cursor_x + 2.0, baseline_y - _FONT_SIZE - 2.0)
        _add_exception_annotation(
            page,
            icon_anchor,
            exc_check,
            unit,
            occupied_rects,
            min_margin_x=orig_page_width + 4.0 if use_margin else _LEFT_MARGIN,
        )
        cursor_x += _ANNOT_ICON_SIZE + 2.0


def render_marked_pdf(run: TieOutRun, source_pdf_path: Path, output_path: Path) -> Path:
    """Render a marked-up draft FS PDF with legend page and non-overlapping tickmark badges."""
    source_pdf_path = Path(source_pdf_path)
    output_path = Path(output_path)
    if not source_pdf_path.exists():
        raise FileNotFoundError(f"Source PDF not found: {source_pdf_path}")
    resolved_out = output_path.resolve()
    protected_paths = [source_pdf_path.resolve()]
    for doc in run.documents:
        if doc.file_path:
            protected_paths.append(Path(doc.file_path).resolve())
    if resolved_out in protected_paths:
        raise ValueError(
            "Output PDF path collides with a client source file; "
            "tieout never modifies client source files."
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    figure_checks = _collect_figure_checks(run)
    legend_doc = _build_legend_page_doc(run)
    src_doc = pymupdf.open(str(source_pdf_path))
    out_doc = pymupdf.open()
    try:
        # Page 1: Legend & summary
        out_doc.insert_pdf(legend_doc)

        # Copy each source page onto a canvas with a dedicated right-hand tickmark margin
        orig_widths: list[float] = []
        for page_idx in range(src_doc.page_count):
            src_page = src_doc[page_idx]
            orig_w = float(src_page.rect.width)
            orig_h = float(src_page.rect.height)
            orig_widths.append(orig_w)
            new_page = out_doc.new_page(width=orig_w + _MARGIN_EXTENSION, height=orig_h)
            new_page.show_pdf_page(pymupdf.Rect(0, 0, orig_w, orig_h), src_doc, page_idx)
            new_page.draw_line(
                pymupdf.Point(orig_w + 1.0, 18.0),
                pymupdf.Point(orig_w + 1.0, orig_h - 18.0),
                color=(0.88, 0.88, 0.88),
                width=0.5,
            )

        # Pre-collect ALL figure bounding boxes per target page as collision obstacles
        obstacles_by_page: dict[int, list[pymupdf.Rect]] = defaultdict(list)
        figures_to_mark: list[tuple[int, pymupdf.Rect, list[CheckResult]]] = []

        for figure in run.figures:
            if not _is_draft_fs_figure(run, figure.source_location.document_id):
                continue
            loc = figure.source_location
            page_no = loc.pdf_page
            bbox = loc.pdf_bbox
            if page_no is None or bbox is None:
                continue
            target_index = page_no
            if target_index < 1 or target_index >= out_doc.page_count:
                target_index = page_no + 1
                if target_index < 1 or target_index >= out_doc.page_count:
                    continue
            rect = pymupdf.Rect(float(bbox.x0), float(bbox.y0), float(bbox.x1), float(bbox.y1))
            obstacles_by_page[target_index].append(rect)
            checks = figure_checks.get(figure.id, [])
            if checks:
                figures_to_mark.append((target_index, rect, checks))

        # Place badges top-to-bottom, right-to-left so rightmost column claims inline space first
        figures_to_mark.sort(key=lambda item: (item[0], item[1].y0, -item[1].x0))
        for target_index, rect, checks in figures_to_mark:
            page = out_doc[target_index]
            orig_w = orig_widths[target_index - 1]
            _place_badges_for_figure(
                page,
                rect,
                checks,
                orig_page_width=orig_w,
                unit=run.settings.unit,
                occupied_rects=obstacles_by_page[target_index],
            )

        out_doc.save(str(output_path))
    finally:
        out_doc.close()
        src_doc.close()
        legend_doc.close()

    return output_path


class DefaultPDFMarkupRenderer:
    """Default PDF markup renderer implementing the PDFMarkupRenderer protocol."""

    def render_marked_pdf(self, run: TieOutRun, source_pdf_path: Path, output_path: Path) -> Path:
        return render_marked_pdf(run=run, source_pdf_path=source_pdf_path, output_path=output_path)
