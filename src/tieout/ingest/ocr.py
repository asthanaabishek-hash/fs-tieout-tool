"""Plug-and-play, opt-in OCR and PDF layout backend architecture.

No OCR/ML libraries are imported at module import time and none are declared as
core dependencies. Built-in adapters lazily import optional packages only when
``extract_pdf`` is actually invoked, and ``is_available`` uses metadata/path
checks only. On-demand installation requires explicit user consent and is
strictly allowlisted to curated backend keys (never arbitrary pip strings).
"""

from __future__ import annotations

import importlib
import importlib.metadata
import importlib.util
import json
import os
import shlex
import shutil
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal, Protocol, cast, runtime_checkable

# ---------------------------------------------------------------------------
# Normalized OCR / layout data structures (matches pdfplumber point coords)
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class OCRWord:
    """A single recognized word in PDF points (top-left origin).

    ``y0`` corresponds to pdfplumber ``top`` and ``y1`` to ``bottom``.
    """

    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    confidence: float | None = None


@dataclass(frozen=True)
class OCRTable:
    """A recognized table with rows and optional per-cell bounding boxes."""

    bbox: tuple[float, float, float, float]
    rows: list[list[str]]
    cell_bboxes: list[list[tuple[float, float, float, float] | None]] | None = None


@dataclass(frozen=True)
class OCRPageResult:
    """Normalized OCR output for one PDF page."""

    page_number: int
    width: float
    height: float
    words: list[OCRWord]
    tables: list[OCRTable] = field(default_factory=list)


@dataclass(frozen=True)
class OCRBackendInfo:
    """User-facing metadata and availability for an OCR backend."""

    name: str
    display_name: str
    description: str
    supports_tables: bool
    available: bool
    installable: bool
    pip_packages: tuple[str, ...]
    approx_size_mb: int
    install_hint: str


@dataclass(frozen=True)
class PDFInspectionResult:
    """Pre-flight inspection summary for a PDF file."""

    file_name: str
    page_count: int
    is_scanned: bool
    scanned_pages: int
    has_bordered_tables: bool
    layout_mode: Literal["scanned", "borderless_digital", "bordered_digital"]
    installed_backends: list[OCRBackendInfo]
    installable_backends: list[OCRBackendInfo]
    recommended_backend: str | None
    message: str


# ---------------------------------------------------------------------------
# Backend protocol
# ---------------------------------------------------------------------------


@runtime_checkable
class OCRBackend(Protocol):
    """Uniform interface implemented by every local OCR/layout backend."""

    name: str
    display_name: str
    description: str
    supports_tables: bool
    pip_packages: tuple[str, ...]
    approx_size_mb: int
    install_hint: str

    def is_available(self) -> bool: ...

    def extract_pdf(self, pdf_path: Path) -> list[OCRPageResult]: ...


# ---------------------------------------------------------------------------
# Lazy-import and geometry helpers
# ---------------------------------------------------------------------------


def _import_optional(module_name: str) -> Any:
    """Import an optional dependency only at call time."""
    return importlib.import_module(module_name)


def _as_float(value: Any, default: float = 0.0) -> float:
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _split_text_span(
    text: str,
    x0: float,
    y0: float,
    x1: float,
    y1: float,
    confidence: float | None,
) -> list[OCRWord]:
    """Split a multi-word OCR text span proportionally across its horizontal box."""
    tokens = text.split()
    if not tokens:
        return []
    if len(tokens) == 1:
        return [OCRWord(tokens[0], x0, y0, x1, y1, confidence)]

    weights = [len(tok) + 1 for tok in tokens]
    total_weight = sum(weights)
    span = max(x1 - x0, 0.0)
    words: list[OCRWord] = []
    cursor = x0
    for idx, (tok, weight) in enumerate(zip(tokens, weights, strict=True)):
        next_x = x1 if idx == len(tokens) - 1 else min(x1, cursor + span * (weight / total_weight))
        words.append(OCRWord(tok, cursor, y0, max(next_x, cursor), y1, confidence))
        cursor = next_x
    return words


def _box_points(box: Any) -> list[tuple[float, float]]:
    """Normalize a RapidOCR box (list of points or flat coords) into points."""
    if not isinstance(box, (list, tuple)) or not box:
        return []
    if all(isinstance(p, (list, tuple)) and len(p) >= 2 for p in box):
        return [(_as_float(p[0]), _as_float(p[1])) for p in box]
    if len(box) >= 8:
        return [(_as_float(box[i]), _as_float(box[i + 1])) for i in range(0, 8, 2)]
    if len(box) >= 4:
        x0 = _as_float(box[0])
        y0 = _as_float(box[1])
        x1 = _as_float(box[2])
        y1 = _as_float(box[3])
        return [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
    return []


# ---------------------------------------------------------------------------
# Built-in adapters
# ---------------------------------------------------------------------------


class RapidOCRBackend:
    """RapidOCR local ONNX adapter (lightweight word-level OCR)."""

    name = "rapidocr"
    display_name = "RapidOCR (Local ONNX)"
    description = (
        "Lightweight local OCR using RapidOCR ONNX models. Extracts words and coordinates; "
        "no internet calls."
    )
    supports_tables = False
    pip_packages: tuple[str, ...] = ("rapidocr-onnxruntime",)
    approx_size_mb = 25
    install_hint = "pip install rapidocr-onnxruntime"

    def is_available(self) -> bool:
        return importlib.util.find_spec("rapidocr_onnxruntime") is not None

    def extract_pdf(self, pdf_path: Path) -> list[OCRPageResult]:
        rapid_mod = _import_optional("rapidocr_onnxruntime")
        pymupdf_mod = _import_optional("pymupdf")
        engine = rapid_mod.RapidOCR()

        dpi = 200
        scale = 72.0 / dpi
        results: list[OCRPageResult] = []
        doc = pymupdf_mod.open(str(pdf_path))
        try:
            for idx in range(int(doc.page_count)):
                page = doc[idx]
                pix = page.get_pixmap(dpi=dpi)
                png_bytes: bytes = pix.tobytes("png")
                raw_output: Any = engine(png_bytes)
                words: list[OCRWord] = []
                for box, text, score in _rapidocr_items(raw_output):
                    if not text.strip():
                        continue
                    pts = _box_points(box)
                    if not pts:
                        continue
                    px0 = min(p[0] for p in pts) * scale
                    py0 = min(p[1] for p in pts) * scale
                    px1 = max(p[0] for p in pts) * scale
                    py1 = max(p[1] for p in pts) * scale
                    words.extend(_split_text_span(text, px0, py0, px1, py1, score))
                results.append(
                    OCRPageResult(
                        page_number=idx + 1,
                        width=float(page.rect.width),
                        height=float(page.rect.height),
                        words=words,
                    )
                )
        finally:
            doc.close()
        return results


def _rapidocr_items(raw_output: Any) -> list[tuple[Any, str, float | None]]:
    """Normalize RapidOCR's (result, elapse) or list return shape."""
    data: Any = raw_output
    if isinstance(raw_output, tuple) and raw_output:
        data = raw_output[0]
    if not isinstance(data, (list, tuple)):
        return []
    items: list[tuple[Any, str, float | None]] = []
    for entry in data:
        if not isinstance(entry, (list, tuple)) or len(entry) < 3:
            continue
        box = entry[0]
        text = str(entry[1] if entry[1] is not None else "")
        score_val = entry[2]
        confidence: float | None
        try:
            confidence = float(score_val)
        except (TypeError, ValueError):
            confidence = None
        items.append((box, text, confidence))
    return items


class DoclingBackend:
    """Docling local layout + OCR adapter with table structure support."""

    name = "docling"
    display_name = "Docling (Local Layout + OCR)"
    description = (
        "Local document layout analysis with table structure recovery and optional OCR. "
        "Heavier download (~650 MB) but best for complex layouts and tables."
    )
    supports_tables = True
    pip_packages: tuple[str, ...] = ("docling",)
    approx_size_mb = 650
    install_hint = "pip install docling"

    def is_available(self) -> bool:
        return importlib.util.find_spec("docling") is not None

    def extract_pdf(self, pdf_path: Path) -> list[OCRPageResult]:
        converter_mod = _import_optional("docling.document_converter")
        converter = converter_mod.DocumentConverter()
        conv_result = converter.convert(str(pdf_path))
        doc = getattr(conv_result, "document", conv_result)

        pymupdf_mod = _import_optional("pymupdf")
        page_dims: dict[int, tuple[float, float]] = {}
        pdf_doc = pymupdf_mod.open(str(pdf_path))
        try:
            for idx in range(int(pdf_doc.page_count)):
                pg = pdf_doc[idx]
                page_dims[idx + 1] = (float(pg.rect.width), float(pg.rect.height))
        finally:
            pdf_doc.close()

        page_words: dict[int, list[OCRWord]] = {}
        page_tables: dict[int, list[OCRTable]] = {}

        for item in getattr(doc, "texts", None) or []:
            text = str(getattr(item, "text", "") or "").strip()
            if not text:
                continue
            provs = getattr(item, "prov", None) or []
            if not provs:
                continue
            prov = provs[0]
            page_no = int(getattr(prov, "page_no", 1) or 1)
            width, height = page_dims.get(page_no, (612.0, 792.0))
            raw_bbox = getattr(prov, "bbox", None)
            if raw_bbox is None:
                continue
            x0, y0, x1, y1 = _docling_box_to_points(raw_bbox, height)
            page_words.setdefault(page_no, []).extend(_split_text_span(text, x0, y0, x1, y1, None))

        for tbl in getattr(doc, "tables", None) or []:
            provs = getattr(tbl, "prov", None) or []
            if not provs:
                continue
            prov = provs[0]
            page_no = int(getattr(prov, "page_no", 1) or 1)
            width, height = page_dims.get(page_no, (612.0, 792.0))
            raw_bbox = getattr(prov, "bbox", None)
            if raw_bbox is not None:
                bbox = _docling_box_to_points(raw_bbox, height)
            else:
                bbox = (0.0, 0.0, width, height)
            rows, cell_bboxes = _docling_table_rows(tbl, height, doc)
            if not rows:
                continue
            page_tables.setdefault(page_no, []).append(
                OCRTable(bbox=bbox, rows=rows, cell_bboxes=cell_bboxes)
            )

        all_pages = sorted({*page_dims.keys(), *page_words.keys(), *page_tables.keys()})
        results: list[OCRPageResult] = []
        for page_no in all_pages:
            width, height = page_dims.get(page_no, (612.0, 792.0))
            results.append(
                OCRPageResult(
                    page_number=page_no,
                    width=width,
                    height=height,
                    words=page_words.get(page_no, []),
                    tables=page_tables.get(page_no, []),
                )
            )
        return results


def _docling_box_to_points(bbox: Any, page_height: float) -> tuple[float, float, float, float]:
    """Convert a Docling bbox to top-left-origin PDF points."""
    left = _as_float(getattr(bbox, "l", None))
    top = _as_float(getattr(bbox, "t", None))
    right = _as_float(getattr(bbox, "r", None))
    bottom = _as_float(getattr(bbox, "b", None))
    origin = str(getattr(bbox, "coord_origin", "") or "").upper()
    if "TOP" in origin:
        x0, y0, x1, y1 = left, top, right, bottom
    else:
        x0, x1 = left, right
        y0 = page_height - top
        y1 = page_height - bottom
    return (min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))


def _docling_table_rows(
    tbl: Any, page_height: float, doc: Any
) -> tuple[list[list[str]], list[list[tuple[float, float, float, float] | None]] | None]:
    """Extract table rows (and optional cell bboxes) from a Docling TableItem."""
    data = getattr(tbl, "data", None)
    grid = getattr(data, "grid", None) if data is not None else None
    if isinstance(grid, (list, tuple)) and grid:
        rows: list[list[str]] = []
        cell_bboxes: list[list[tuple[float, float, float, float] | None]] = []
        for grid_row in grid:
            if not isinstance(grid_row, (list, tuple)):
                continue
            row_texts: list[str] = []
            row_boxes: list[tuple[float, float, float, float] | None] = []
            for cell in grid_row:
                row_texts.append(str(getattr(cell, "text", "") or "").strip())
                cell_box = getattr(cell, "bbox", None)
                if cell_box is not None:
                    row_boxes.append(_docling_box_to_points(cell_box, page_height))
                else:
                    row_boxes.append(None)
            if row_texts:
                rows.append(row_texts)
                cell_bboxes.append(row_boxes)
        if rows:
            return rows, cell_bboxes

    try:
        dataframe = tbl.export_to_dataframe(doc=doc)
    except TypeError:
        try:
            dataframe = tbl.export_to_dataframe()
        except Exception:
            return [], None
    except Exception:
        return [], None
    if dataframe is None:
        return [], None

    rows = []
    columns = [str(c) for c in getattr(dataframe, "columns", [])]
    if columns:
        rows.append(columns)
    values = getattr(dataframe, "values", None)
    if values is not None:
        for raw_row in values.tolist():
            rows.append(["" if value is None else str(value) for value in raw_row])
    return rows, None


class TesseractBackend:
    """Tesseract OCR adapter using local pytesseract + system binary."""

    name = "tesseract"
    display_name = "Tesseract OCR (Local Binary)"
    description = (
        "Local Tesseract OCR via pytesseract and Pillow. Requires the Tesseract executable on PATH."
    )
    supports_tables = False
    pip_packages: tuple[str, ...] = ("pytesseract", "pillow")
    approx_size_mb = 15
    install_hint = "pip install pytesseract pillow (and install Tesseract binary on PATH)"

    def is_available(self) -> bool:
        return (
            importlib.util.find_spec("pytesseract") is not None
            and importlib.util.find_spec("PIL") is not None
            and shutil.which("tesseract") is not None
        )

    def extract_pdf(self, pdf_path: Path) -> list[OCRPageResult]:
        pytesseract_mod = _import_optional("pytesseract")
        pil_image_mod = _import_optional("PIL.Image")
        io_mod = _import_optional("io")
        pymupdf_mod = _import_optional("pymupdf")

        dpi = 200
        scale = 72.0 / dpi
        results: list[OCRPageResult] = []
        doc = pymupdf_mod.open(str(pdf_path))
        try:
            for idx in range(int(doc.page_count)):
                page = doc[idx]
                pix = page.get_pixmap(dpi=dpi)
                png_bytes: bytes = pix.tobytes("png")
                image = pil_image_mod.open(io_mod.BytesIO(png_bytes))
                data: Any = pytesseract_mod.image_to_data(
                    image, output_type=pytesseract_mod.Output.DICT
                )
                texts = data.get("text", []) if isinstance(data, dict) else []
                confs = data.get("conf", []) if isinstance(data, dict) else []
                lefts = data.get("left", []) if isinstance(data, dict) else []
                tops = data.get("top", []) if isinstance(data, dict) else []
                widths = data.get("width", []) if isinstance(data, dict) else []
                heights = data.get("height", []) if isinstance(data, dict) else []
                words: list[OCRWord] = []
                for i, raw_text in enumerate(texts):
                    token = str(raw_text if raw_text is not None else "").strip()
                    if not token:
                        continue
                    left = _as_float(lefts[i] if i < len(lefts) else 0.0)
                    top = _as_float(tops[i] if i < len(tops) else 0.0)
                    width_px = _as_float(widths[i] if i < len(widths) else 0.0)
                    height_px = _as_float(heights[i] if i < len(heights) else 0.0)
                    conf_raw = _as_float(confs[i] if i < len(confs) else -1.0, -1.0)
                    confidence = None if conf_raw < 0 else conf_raw / 100.0
                    words.append(
                        OCRWord(
                            text=token,
                            x0=left * scale,
                            y0=top * scale,
                            x1=(left + width_px) * scale,
                            y1=(top + height_px) * scale,
                            confidence=confidence,
                        )
                    )
                results.append(
                    OCRPageResult(
                        page_number=idx + 1,
                        width=float(page.rect.width),
                        height=float(page.rect.height),
                        words=words,
                    )
                )
        finally:
            doc.close()
        return results


class CommandOCRBackend:
    """Bring-your-own local OCR command adapter (JSON stdout contract)."""

    name = "command"
    display_name = "Custom Local OCR Command (BYO Model)"
    description = (
        "Run any local OCR model/CLI that outputs the documented JSON schema. "
        "Executed without a shell (argv list only)."
    )
    supports_tables = True
    pip_packages: tuple[str, ...] = ()
    approx_size_mb = 0
    install_hint = "Provide --ocr-command with {input} placeholder outputting JSON"

    def __init__(self, command_template: str = "") -> None:
        self.command_template = command_template

    def is_available(self) -> bool:
        return bool(self.command_template.strip())

    def extract_pdf(self, pdf_path: Path) -> list[OCRPageResult]:
        if not self.command_template.strip():
            raise RuntimeError(
                "No custom OCR command configured. Provide a command template with an "
                "{input} placeholder that outputs the documented JSON schema."
            )
        argv = _build_command_argv(self.command_template, pdf_path)
        try:
            proc = subprocess.run(
                argv,
                capture_output=True,
                text=True,
                check=False,
                shell=False,
                timeout=300,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError("OCR command timed out after 300 seconds.") from exc
        except OSError as exc:
            raise RuntimeError(f"Failed to execute OCR command: {exc}") from exc

        if proc.returncode != 0:
            stderr_text = (proc.stderr or "").strip()
            snippet = stderr_text[-800:] if stderr_text else "(no stderr output)"
            raise RuntimeError(f"OCR command failed with exit code {proc.returncode}: {snippet}")

        stdout_text = (proc.stdout or "").strip()
        try:
            payload: Any = json.loads(stdout_text)
        except json.JSONDecodeError as exc:
            snippet = stdout_text[:400] if stdout_text else "(empty stdout)"
            raise RuntimeError(
                f"OCR command returned invalid JSON: {exc}. Output: {snippet}"
            ) from exc
        return _parse_command_payload(payload)


def _build_command_argv(template: str, pdf_path: Path) -> list[str]:
    """Parse a command template into a shell-free argv list."""
    try:
        tokens = shlex.split(template, posix=(os.name != "nt"))
    except ValueError as exc:
        raise RuntimeError(f"Invalid OCR command template: {exc}") from exc
    if os.name == "nt":
        cleaned: list[str] = []
        for tok in tokens:
            if len(tok) >= 2 and tok[0] == tok[-1] and tok[0] in ("'", '"'):
                tok = tok[1:-1]
            cleaned.append(tok)
        tokens = cleaned
    if not tokens:
        raise RuntimeError("OCR command template is empty.")

    input_str = str(pdf_path)
    argv: list[str] = []
    substituted = False
    for tok in tokens:
        if "{input}" in tok:
            argv.append(tok.replace("{input}", input_str))
            substituted = True
        else:
            argv.append(tok)
    if not substituted:
        argv.append(input_str)
    return argv


def _parse_command_payload(payload: Any) -> list[OCRPageResult]:
    """Validate and convert the command backend JSON contract."""
    if not isinstance(payload, dict):
        raise RuntimeError("Invalid OCR command JSON: top-level value must be an object.")
    raw_pages = payload.get("pages")
    if not isinstance(raw_pages, list):
        raise RuntimeError("Invalid OCR command JSON: 'pages' must be a list.")

    results: list[OCRPageResult] = []
    for page_idx, raw_page in enumerate(raw_pages):
        if not isinstance(raw_page, dict):
            raise RuntimeError(f"Invalid OCR command JSON: pages[{page_idx}] must be an object.")
        page_no = int(
            _require_number(
                raw_page.get("page_number", page_idx + 1),
                f"pages[{page_idx}].page_number",
            )
        )
        width = _require_number(raw_page.get("width"), f"pages[{page_idx}].width")
        height = _require_number(raw_page.get("height"), f"pages[{page_idx}].height")

        raw_words = raw_page.get("words", [])
        if raw_words is None:
            raw_words = []
        if not isinstance(raw_words, list):
            raise RuntimeError(f"Invalid OCR command JSON: pages[{page_idx}].words must be a list.")
        words: list[OCRWord] = []
        for word_idx, raw_word in enumerate(raw_words):
            if not isinstance(raw_word, dict):
                raise RuntimeError(
                    f"Invalid OCR command JSON: pages[{page_idx}].words[{word_idx}] "
                    "must be an object."
                )
            prefix = f"pages[{page_idx}].words[{word_idx}]"
            text = str(raw_word.get("text", "") or "")
            if not text.strip():
                continue
            x0 = _require_number(raw_word.get("x0"), f"{prefix}.x0")
            y0 = _require_number(raw_word.get("y0"), f"{prefix}.y0")
            x1 = _require_number(raw_word.get("x1"), f"{prefix}.x1")
            y1 = _require_number(raw_word.get("y1"), f"{prefix}.y1")
            raw_conf = raw_word.get("confidence")
            confidence = (
                None if raw_conf is None else _require_number(raw_conf, f"{prefix}.confidence")
            )
            words.append(
                OCRWord(
                    text=text.strip(),
                    x0=x0,
                    y0=y0,
                    x1=x1,
                    y1=y1,
                    confidence=confidence,
                )
            )

        raw_tables = raw_page.get("tables", [])
        if raw_tables is None:
            raw_tables = []
        if not isinstance(raw_tables, list):
            raise RuntimeError(
                f"Invalid OCR command JSON: pages[{page_idx}].tables must be a list."
            )
        tables: list[OCRTable] = []
        for table_idx, raw_table in enumerate(raw_tables):
            if not isinstance(raw_table, dict):
                raise RuntimeError(
                    f"Invalid OCR command JSON: pages[{page_idx}].tables[{table_idx}] "
                    "must be an object."
                )
            tprefix = f"pages[{page_idx}].tables[{table_idx}]"
            raw_bbox = raw_table.get("bbox")
            if raw_bbox is None:
                bbox = (0.0, 0.0, width, height)
            else:
                bbox = _parse_bbox(raw_bbox, f"{tprefix}.bbox")
            raw_rows = raw_table.get("rows")
            if not isinstance(raw_rows, list):
                raise RuntimeError(f"Invalid OCR command JSON: {tprefix}.rows must be a list.")
            rows: list[list[str]] = []
            for row_idx, raw_row in enumerate(raw_rows):
                if not isinstance(raw_row, list):
                    raise RuntimeError(
                        f"Invalid OCR command JSON: {tprefix}.rows[{row_idx}] must be a list."
                    )
                rows.append(["" if cell is None else str(cell) for cell in raw_row])
            raw_cell_bboxes = raw_table.get("cell_bboxes")
            cell_bboxes: list[list[tuple[float, float, float, float] | None]] | None = None
            if raw_cell_bboxes is not None:
                if not isinstance(raw_cell_bboxes, list):
                    raise RuntimeError(
                        f"Invalid OCR command JSON: {tprefix}.cell_bboxes must be a list."
                    )
                cell_bboxes = []
                for r_idx, raw_row_boxes in enumerate(raw_cell_bboxes):
                    if not isinstance(raw_row_boxes, list):
                        raise RuntimeError(
                            f"Invalid OCR command JSON: {tprefix}.cell_bboxes[{r_idx}] "
                            "must be a list."
                        )
                    row_boxes: list[tuple[float, float, float, float] | None] = []
                    for c_idx, raw_cell_box in enumerate(raw_row_boxes):
                        if raw_cell_box is None:
                            row_boxes.append(None)
                        else:
                            row_boxes.append(
                                _parse_bbox(
                                    raw_cell_box,
                                    f"{tprefix}.cell_bboxes[{r_idx}][{c_idx}]",
                                )
                            )
                    cell_bboxes.append(row_boxes)
            tables.append(OCRTable(bbox=bbox, rows=rows, cell_bboxes=cell_bboxes))

        results.append(
            OCRPageResult(
                page_number=page_no,
                width=width,
                height=height,
                words=words,
                tables=tables,
            )
        )
    return results


def _require_number(value: Any, what: str) -> float:
    if isinstance(value, bool) or value is None:
        raise RuntimeError(f"Invalid OCR command JSON: {what} must be a number.")
    try:
        return float(value)
    except (TypeError, ValueError) as exc:
        raise RuntimeError(f"Invalid OCR command JSON: {what} must be a number.") from exc


def _parse_bbox(value: Any, what: str) -> tuple[float, float, float, float]:
    if not isinstance(value, (list, tuple)) or len(value) != 4:
        raise RuntimeError(f"Invalid OCR command JSON: {what} must be a 4-number list.")
    x0 = _require_number(value[0], f"{what}[0]")
    y0 = _require_number(value[1], f"{what}[1]")
    x1 = _require_number(value[2], f"{what}[2]")
    y1 = _require_number(value[3], f"{what}[3]")
    return (x0, y0, x1, y1)


# ---------------------------------------------------------------------------
# Plugin registry + entry-point discovery
# ---------------------------------------------------------------------------

_INSTALL_PACKAGES: dict[str, tuple[str, ...]] = {
    "rapidocr": ("rapidocr-onnxruntime",),
    "docling": ("docling",),
    "tesseract": ("pytesseract", "pillow"),
}
INSTALLABLE_OCR_BACKENDS: frozenset[str] = frozenset(_INSTALL_PACKAGES.keys())

_BUILTIN_NAMES: frozenset[str] = frozenset({"docling", "rapidocr", "tesseract", "command"})
_CUSTOM_BACKENDS: dict[str, OCRBackend] = {}


def register_ocr_backend(backend: OCRBackend) -> None:
    """Register a custom Python OCR backend plugin by lowercased name."""
    name = str(getattr(backend, "name", "")).strip().lower()
    if not name:
        raise ValueError("OCR backend must define a non-empty 'name'.")
    _CUSTOM_BACKENDS[name] = backend


def unregister_ocr_backend(name: str) -> None:
    """Remove a previously registered custom OCR backend, if present."""
    _CUSTOM_BACKENDS.pop(name.strip().lower(), None)


def _looks_like_backend(obj: object) -> bool:
    required = (
        "name",
        "display_name",
        "description",
        "supports_tables",
        "pip_packages",
        "approx_size_mb",
        "install_hint",
    )
    if not all(hasattr(obj, attr) for attr in required):
        return False
    return callable(getattr(obj, "is_available", None)) and callable(
        getattr(obj, "extract_pdf", None)
    )


def _discover_entry_point_backends() -> dict[str, OCRBackend]:
    """Discover third-party backend plugins from entry point group tieout.ocr_backends."""
    discovered: dict[str, OCRBackend] = {}
    try:
        entry_points = importlib.metadata.entry_points(group="tieout.ocr_backends")
    except Exception:
        return discovered
    for entry_point in entry_points:
        try:
            loaded = entry_point.load()
        except Exception:
            continue
        if not _looks_like_backend(loaded):
            continue
        name = str(getattr(loaded, "name", "")).strip().lower()
        if not name or name in _BUILTIN_NAMES or name in discovered:
            continue
        discovered[name] = cast(OCRBackend, loaded)
    return discovered


def _priority_backends(*, command: str = "", include_command: bool = True) -> list[OCRBackend]:
    """Return backends in preference order: docling, rapidocr, tesseract, custom, command."""
    backends: list[OCRBackend] = [
        DoclingBackend(),
        RapidOCRBackend(),
        TesseractBackend(),
    ]
    seen: set[str] = {"docling", "rapidocr", "tesseract"}
    for key in sorted(_CUSTOM_BACKENDS):
        if key in _BUILTIN_NAMES or key in seen:
            continue
        seen.add(key)
        backends.append(_CUSTOM_BACKENDS[key])
    for key, plugin in sorted(_discover_entry_point_backends().items()):
        if key in seen:
            continue
        seen.add(key)
        backends.append(plugin)
    if include_command:
        backends.append(CommandOCRBackend(command))
    return backends


def _backend_info(backend: OCRBackend) -> OCRBackendInfo:
    name = str(getattr(backend, "name", "")).strip().lower()
    try:
        available = bool(backend.is_available())
    except Exception:
        available = False
    raw_packages = getattr(backend, "pip_packages", ())
    try:
        packages = tuple(str(pkg) for pkg in raw_packages)
    except TypeError:
        packages = ()
    return OCRBackendInfo(
        name=name,
        display_name=str(getattr(backend, "display_name", name)),
        description=str(getattr(backend, "description", "")),
        supports_tables=bool(getattr(backend, "supports_tables", False)),
        available=available,
        installable=name in INSTALLABLE_OCR_BACKENDS,
        pip_packages=packages,
        approx_size_mb=int(_as_float(getattr(backend, "approx_size_mb", 0))),
        install_hint=str(getattr(backend, "install_hint", "")),
    )


def list_ocr_backends(*, command: str = "") -> list[OCRBackendInfo]:
    """Return metadata for all known OCR backends in preference order.

    Works even when no optional OCR/ML libraries are installed.
    """
    infos: list[OCRBackendInfo] = []
    for backend in _priority_backends(command=command):
        info = _backend_info(backend)
        if info.name and all(existing.name != info.name for existing in infos):
            infos.append(info)
    return infos


def get_ocr_backend(name: str, *, command: str = "") -> OCRBackend:
    """Return a backend instance by name or raise ValueError for unknown names."""
    key = name.strip().lower()
    if key == "docling":
        return DoclingBackend()
    if key == "rapidocr":
        return RapidOCRBackend()
    if key == "tesseract":
        return TesseractBackend()
    if key == "command":
        return CommandOCRBackend(command)
    if key in _CUSTOM_BACKENDS:
        return _CUSTOM_BACKENDS[key]
    discovered = _discover_entry_point_backends()
    if key in discovered:
        return discovered[key]
    available = sorted({*_BUILTIN_NAMES, *_CUSTOM_BACKENDS.keys(), *discovered.keys()})
    raise ValueError(f"Unknown OCR backend: {name!r}. Available backends: {', '.join(available)}")


def resolve_ocr_backend(
    requested: str | OCRBackend | None,
    *,
    command: str = "",
    for_scanned: bool = False,
) -> OCRBackend | None:
    """Resolve an OCR backend request into an available backend instance (or None).

    - ``None`` / ``""`` / ``"none"`` -> None.
    - ``"auto"`` -> None for born-digital PDFs; first available backend for scanned PDFs.
    - Backend object -> returned as-is.
    - Named backend -> verified available (raises RuntimeError with install hint otherwise).
    """
    if requested is not None and not isinstance(requested, str):
        return requested

    key = (requested or "").strip().lower()
    if key in ("", "none"):
        return None
    if key == "auto":
        if not for_scanned:
            return None
        for backend in _priority_backends(command=command, include_command=False):
            try:
                if backend.is_available():
                    return backend
            except Exception:
                continue
        if command.strip():
            cmd_backend = CommandOCRBackend(command)
            if cmd_backend.is_available():
                return cmd_backend
        return None

    backend = get_ocr_backend(key, command=command)
    if not backend.is_available():
        hint = str(getattr(backend, "install_hint", "") or "").strip()
        install_hint = f"tieout ocr install {key}"
        if hint:
            install_hint = f"{install_hint} (or: {hint})"
        raise RuntimeError(
            f"OCR backend '{key}' is not available. Install it with: {install_hint}."
        )
    return backend


# ---------------------------------------------------------------------------
# Consent-gated on-demand installer (allowlisted keys ONLY)
# ---------------------------------------------------------------------------


def install_ocr_backend(
    name: str, *, consent: bool = False, timeout: int = 600
) -> tuple[bool, str]:
    """Install a curated OCR backend after explicit consent.

    Raises PermissionError without ``consent=True`` and ValueError for any
    backend key outside the curated install allowlist.
    """
    if not consent:
        raise PermissionError(
            "Explicit user consent (consent=True) is required before installing an OCR backend."
        )
    key = name.strip().lower()
    if key not in INSTALLABLE_OCR_BACKENDS:
        raise ValueError(
            f"Unsupported installable OCR backend: {name!r}. "
            f"Allowed: {sorted(INSTALLABLE_OCR_BACKENDS)}"
        )
    packages = _INSTALL_PACKAGES[key]
    try:
        proc = subprocess.run(
            [sys.executable, "-m", "pip", "install", *packages],
            capture_output=True,
            text=True,
            check=False,
            shell=False,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        return False, f"Timed out installing OCR backend '{key}' after {timeout} seconds."
    except OSError as exc:
        return False, f"Failed to start pip for OCR backend '{key}': {exc}"

    if proc.returncode == 0:
        message = f"Installed OCR backend '{key}' ({', '.join(packages)})."
        if key == "tesseract" and shutil.which("tesseract") is None:
            message += (
                " Note: the system 'tesseract' binary is still missing from PATH; "
                "install it separately before using this backend."
            )
        return True, message

    detail = (proc.stderr or proc.stdout or "").strip()
    snippet = detail[-600:] if detail else f"pip exited with code {proc.returncode}"
    return False, f"Failed to install OCR backend '{key}': {snippet}"


# ---------------------------------------------------------------------------
# PDF pre-flight inspector
# ---------------------------------------------------------------------------


def count_scanned_pages(pdf_path: Path) -> tuple[int, int, bool]:
    """Count pages and image-only pages, and decide whether a PDF is scanned."""
    pymupdf_mod = _import_optional("pymupdf")
    page_count = 0
    scanned_pages = 0
    total_chars = 0
    has_images = False
    doc = pymupdf_mod.open(str(pdf_path))
    try:
        page_count = int(doc.page_count)
        if page_count > 0:
            for idx in range(page_count):
                page = doc[idx]
                txt = str(page.get_text("text")).strip()
                total_chars += len(txt)
                page_has_img = bool(page.get_images())
                if page_has_img:
                    has_images = True
                if len(txt) < 20 and page_has_img:
                    scanned_pages += 1
    finally:
        doc.close()

    if page_count == 0:
        is_scanned = False
    else:
        is_scanned = scanned_pages > 0 or (total_chars < 20 and (has_images or page_count > 0))
    return page_count, scanned_pages, is_scanned


def inspect_pdf(pdf_path: Path, *, command: str = "") -> PDFInspectionResult:
    """Inspect a PDF before ingestion to detect scanned pages and table layout."""
    page_count, scanned_pages, is_scanned = count_scanned_pages(pdf_path)

    has_bordered_tables = False
    if not is_scanned and page_count > 0:
        try:
            pdfplumber_mod = _import_optional("pdfplumber")
            with pdfplumber_mod.open(str(pdf_path)) as pdf:
                for page in pdf.pages:
                    if page.find_tables():
                        has_bordered_tables = True
                        break
        except Exception:
            has_bordered_tables = False

    layout_mode: Literal["scanned", "borderless_digital", "bordered_digital"]
    if is_scanned:
        layout_mode = "scanned"
    elif has_bordered_tables:
        layout_mode = "bordered_digital"
    else:
        layout_mode = "borderless_digital"

    infos = list_ocr_backends(command=command)
    installed_backends = [
        info
        for info in infos
        if info.available and (info.name != "command" or bool(command.strip()))
    ]
    installable_backends = [info for info in infos if info.installable and not info.available]
    installed_names = [info.name for info in installed_backends]

    recommended_backend: str | None
    if installed_names:
        recommended_backend = installed_names[0]
    elif layout_mode == "scanned":
        recommended_backend = "rapidocr"
    elif layout_mode == "borderless_digital":
        recommended_backend = "docling"
    else:
        recommended_backend = None

    if layout_mode == "scanned":
        if installed_names:
            message = (
                f"{pdf_path.name}: {scanned_pages}/{page_count} page(s) appear scanned "
                f"(no extractable text layer). Installed local OCR backend(s): "
                f"{', '.join(installed_names)}. Re-run with --ocr-backend "
                f"{installed_names[0]} to extract, or prefer the original .docx / "
                "text-based PDF when available."
            )
        else:
            message = (
                f"{pdf_path.name}: {scanned_pages}/{page_count} page(s) appear scanned "
                "(no extractable text layer). No local OCR backend is installed. "
                "Install one with `tieout ocr install rapidocr` (recommended, ~25 MB) "
                "or `tieout ocr install docling`, then re-run with --ocr-backend "
                "rapidocr. Uploading the original .docx or a text-based PDF is more "
                "accurate than OCR when available."
            )
    elif layout_mode == "borderless_digital":
        message = (
            f"{pdf_path.name}: born-digital PDF with no bordered tables detected "
            f"({page_count} page(s)). Tables will be parsed heuristically by the "
            "built-in extractor. For best accuracy, prefer the original .docx; if "
            "results look incomplete, try a local layout backend such as docling "
            "(--ocr-backend docling)."
        )
    else:
        message = (
            f"{pdf_path.name}: born-digital PDF with bordered tables detected "
            f"({page_count} page(s)). Built-in extraction is available; uploading "
            "the original .docx is still preferred for best table fidelity."
        )

    return PDFInspectionResult(
        file_name=pdf_path.name,
        page_count=page_count,
        is_scanned=is_scanned,
        scanned_pages=scanned_pages,
        has_bordered_tables=has_bordered_tables,
        layout_mode=layout_mode,
        installed_backends=installed_backends,
        installable_backends=installable_backends,
        recommended_backend=recommended_backend,
        message=message,
    )
