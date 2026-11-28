"""Multi-strategy table extraction for PDF pages.

Extraction pipeline:
1. Primary: PyMuPDF ``fitz_page.find_tables()`` with merged-cell detection,
   rich ``RawSpan`` text mapping, and ``get_drawings()`` inspection for cell
   background fills and borders.
2. Secondary: ``pdfplumber_page.find_tables()`` when PyMuPDF is unavailable
   or finds no tables.
3. Fallback: Conservative heuristic columnar grid detector for borderless
   tables (or synthetic ``RawPageData`` without backend page handles).
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from statistics import median
from typing import Any, Optional, Sequence

from ..models import (
    Alignment,
    BBox,
    Color,
    ConversionOptions,
    FontStyle,
    ParagraphBlock,
    RawPageData,
    RawSpan,
    TableBlock,
    TableCell,
    TextSpan,
)
from ..utils import is_cjk_char

# Pattern matching common bullet or numbered list markers (used to avoid
# misclassifying indented lists as 2-column borderless tables).
_LIST_MARKER_RE = re.compile(
    r"^(?:"
    r"[•●○▪▫■□‣⁃\-–—*·]"
    r"|\d+[.)、]"
    r"|\(\d+\)"
    r"|（\d+）"
    r"|[a-zA-Z][.)]"
    r"|\([a-zA-Z]\)"
    r"|[ivxlcdmIVXLCDM]+[.)]"
    r"|[一二三四五六七八九十百]+[、.]"
    r"|（[一二三四五六七八九十]+）"
    r")$"
)

# Dot-leader pattern commonly found in tables of contents.
_DOT_LEADER_RE = re.compile(r"[.·…•]{4,}")


@dataclass
class _FillRect:
    bbox: BBox
    color: Color


@dataclass
class _HSegment:
    y: float
    x0: float
    x1: float


@dataclass
class _VSegment:
    x: float
    y0: float
    y1: float


@dataclass
class _PageDrawings:
    fills: list[_FillRect] = field(default_factory=list)
    h_segments: list[_HSegment] = field(default_factory=list)
    v_segments: list[_VSegment] = field(default_factory=list)

    @property
    def has_lines(self) -> bool:
        return bool(self.h_segments or self.v_segments)


@dataclass
class _DetectedTable:
    block: TableBlock
    priority: int  # 3 = PyMuPDF, 2 = pdfplumber, 1 = heuristic
    non_empty_cells: int
    text_length: int


@dataclass
class _TextSegment:
    x0: float
    y0: float
    x1: float
    y1: float
    spans: list[RawSpan]

    @property
    def width(self) -> float:
        return max(0.0, self.x1 - self.x0)

    @property
    def height(self) -> float:
        return max(0.0, self.y1 - self.y0)

    @property
    def center_x(self) -> float:
        return (self.x0 + self.x1) / 2.0

    @property
    def bbox(self) -> BBox:
        return BBox(self.x0, self.y0, self.x1, self.y1)

    @property
    def text(self) -> str:
        return _join_line_spans_text(self.spans)


@dataclass
class _VisualRow:
    y0: float
    y1: float
    segments: list[_TextSegment]
    median_font_size: float

    @property
    def height(self) -> float:
        return max(1.0, self.y1 - self.y0)

    @property
    def center_y(self) -> float:
        return (self.y0 + self.y1) / 2.0


def _to_bbox(obj: Any) -> Optional[BBox]:
    """Safely convert a 4-tuple, list, BBox, or fitz.Rect into a valid BBox."""
    if obj is None:
        return None
    if isinstance(obj, BBox):
        x0, y0, x1, y1 = obj.x0, obj.y0, obj.x1, obj.y1
    elif hasattr(obj, "x0") and hasattr(obj, "y0") and hasattr(obj, "x1") and hasattr(obj, "y1"):
        x0, y0, x1, y1 = float(obj.x0), float(obj.y0), float(obj.x1), float(obj.y1)
    elif isinstance(obj, (tuple, list)) and len(obj) == 4:
        try:
            x0, y0, x1, y1 = (float(obj[0]), float(obj[1]), float(obj[2]), float(obj[3]))
        except (TypeError, ValueError):
            return None
    else:
        return None

    if not all(math.isfinite(v) for v in (x0, y0, x1, y1)):
        return None
    if x1 < x0:
        x0, x1 = x1, x0
    if y1 < y0:
        y0, y1 = y1, y0
    return BBox(x0=x0, y0=y0, x1=x1, y1=y1)


def _point_xy(pt: Any) -> Optional[tuple[float, float]]:
    """Extract (x, y) from a fitz.Point or 2-tuple."""
    if pt is None:
        return None
    if hasattr(pt, "x") and hasattr(pt, "y"):
        return float(pt.x), float(pt.y)
    if isinstance(pt, (tuple, list)) and len(pt) >= 2:
        try:
            return float(pt[0]), float(pt[1])
        except (TypeError, ValueError):
            return None
    return None


def _parse_pdf_color(raw_color: Any) -> Optional[Color]:
    """Convert a PDF drawing color (RGB float tuple, grayscale, CMYK, or int) to Color."""
    if raw_color is None:
        return None
    if isinstance(raw_color, Color):
        return raw_color
    if isinstance(raw_color, int) and not isinstance(raw_color, bool):
        return Color.from_int(raw_color)
    if isinstance(raw_color, float):
        return Color.from_rgb_float(raw_color, raw_color, raw_color)
    if isinstance(raw_color, (tuple, list)):
        try:
            if len(raw_color) == 1:
                g = float(raw_color[0])
                return Color.from_rgb_float(g, g, g)
            if len(raw_color) == 3:
                r, g, b = float(raw_color[0]), float(raw_color[1]), float(raw_color[2])
                if max(r, g, b) > 1.0:
                    return Color(
                        r=max(0, min(255, round(r))),
                        g=max(0, min(255, round(g))),
                        b=max(0, min(255, round(b))),
                    )
                return Color.from_rgb_float(r, g, b)
            if len(raw_color) == 4:
                c, m, y, k = (
                    float(raw_color[0]),
                    float(raw_color[1]),
                    float(raw_color[2]),
                    float(raw_color[3]),
                )
                r = (1.0 - c) * (1.0 - k)
                g = (1.0 - m) * (1.0 - k)
                b = (1.0 - y) * (1.0 - k)
                return Color.from_rgb_float(r, g, b)
        except (TypeError, ValueError):
            return None
    return None


def _is_near_white(color: Color) -> bool:
    """Return True if color is effectively pure white (page background)."""
    return color.r >= 252 and color.g >= 252 and color.b >= 252


def _cluster_coords(values: Sequence[float], tolerance: float = 3.0) -> list[float]:
    """Cluster nearby 1D coordinates within ``tolerance`` and return sorted means."""
    if not values:
        return []
    sorted_vals = sorted(values)
    clusters: list[list[float]] = [[sorted_vals[0]]]
    for val in sorted_vals[1:]:
        if val - clusters[-1][-1] <= tolerance:
            clusters[-1].append(val)
        else:
            clusters.append([val])
    return [sum(c) / len(c) for c in clusters]


def _nearest_index(edges: Sequence[float], value: float) -> int:
    """Return index in sorted ``edges`` closest to ``value``."""
    best_idx = 0
    best_dist = abs(edges[0] - value)
    for i in range(1, len(edges)):
        dist = abs(edges[i] - value)
        if dist < best_dist:
            best_dist = dist
            best_idx = i
    return best_idx


def _needs_space_between(left_text: str, right_text: str) -> bool:
    """Decide whether joining two text fragments requires an inserted space."""
    if not left_text or not right_text:
        return False
    if left_text[-1].isspace() or right_text[0].isspace():
        return False
    last_ch = left_text[-1]
    first_ch = right_text[0]
    if is_cjk_char(last_ch) or is_cjk_char(first_ch):
        return False
    if last_ch in "([{/'\"-" or first_ch in ".,;:!?)]}/'\"":
        return False
    return True


def _join_line_spans_text(spans: Sequence[RawSpan]) -> str:
    """Join horizontally ordered RawSpans into clean plain text."""
    if not spans:
        return ""
    ordered = sorted(spans, key=lambda s: s.bbox.x0)
    parts: list[str] = [ordered[0].text]
    prev = ordered[0]
    for sp in ordered[1:]:
        gap = sp.bbox.x0 - prev.bbox.x1
        font_size = max(prev.style.size, sp.style.size, 6.0)
        if gap > max(1.2, 0.16 * font_size) and _needs_space_between(parts[-1], sp.text):
            parts.append(" ")
        parts.append(sp.text)
        prev = sp
    return "".join(parts).strip()


def _bbox_union(bboxes: Sequence[BBox]) -> Optional[BBox]:
    """Return the minimal bounding box enclosing all given bboxes."""
    if not bboxes:
        return None
    return BBox(
        x0=min(b.x0 for b in bboxes),
        y0=min(b.y0 for b in bboxes),
        x1=max(b.x1 for b in bboxes),
        y1=max(b.y1 for b in bboxes),
    )


def _cell_text(cell: TableCell) -> str:
    """Return combined text across all paragraphs in a TableCell."""
    return "\n".join(p.text for p in cell.paragraphs if p.text.strip()).strip()


class TableExtractor:
    """Extracts structured ``TableBlock``s from a ``RawPageData`` page."""

    def __init__(self, options: ConversionOptions) -> None:
        self.options = options

    def extract_tables(self, raw_page: RawPageData) -> list[TableBlock]:
        """Run the multi-strategy table extraction pipeline on ``raw_page``.

        Returns a list of valid, deduplicated ``TableBlock``s sorted top-to-bottom.
        """
        if not self.options.extract_tables:
            return []

        raw_spans = self._collect_raw_spans(raw_page)
        drawings: Optional[_PageDrawings] = None
        candidates: list[_DetectedTable] = []

        # Strategy 1: Primary — PyMuPDF fitz_page.find_tables()
        if raw_page.fitz_page is not None and hasattr(raw_page.fitz_page, "find_tables"):
            drawings = self._extract_page_drawings(raw_page.fitz_page)
            fitz_tables = [
                c
                for c in self._extract_with_pymupdf(raw_page, raw_spans, drawings)
                if self._is_valid_table(c.block)
            ]
            candidates.extend(fitz_tables)

        # Strategy 2: Secondary — pdfplumber_page.find_tables()
        if not candidates and raw_page.pdfplumber_page is not None:
            if drawings is None and raw_page.fitz_page is not None:
                drawings = self._extract_page_drawings(raw_page.fitz_page)
            if drawings is None:
                drawings = self._extract_pdfplumber_drawings(raw_page.pdfplumber_page)
            plumber_tables = [
                c
                for c in self._extract_with_pdfplumber(raw_page, raw_spans, drawings)
                if self._is_valid_table(c.block)
            ]
            candidates.extend(plumber_tables)

        # Strategy 3: Heuristic fallback — borderless columnar grid detection
        if not candidates and raw_spans:
            heuristic_tables = [
                c
                for c in self._extract_with_heuristics(raw_page, raw_spans)
                if self._is_valid_table(c.block)
            ]
            candidates.extend(heuristic_tables)

        # Deduplicate overlapping detections and sort top-to-bottom
        deduped = self._deduplicate_tables(candidates)
        deduped.sort(
            key=lambda t: (
                t.bbox.y0 if t.bbox is not None else 0.0,
                t.bbox.x0 if t.bbox is not None else 0.0,
            )
        )
        return deduped

    # ------------------------------------------------------------------
    # Span & Drawing Collection
    # ------------------------------------------------------------------

    def _collect_raw_spans(self, raw_page: RawPageData) -> list[RawSpan]:
        """Flatten all non-empty RawSpans with valid bounding boxes from ``raw_page``."""
        spans: list[RawSpan] = []
        for block in raw_page.text_blocks:
            for line in block.lines:
                for span in line.spans:
                    if span.bbox is None:
                        continue
                    if not span.text or not span.text.strip():
                        continue
                    spans.append(span)
        return spans

    def _extract_page_drawings(self, fitz_page: Any) -> _PageDrawings:
        """Inspect ``fitz_page.get_drawings()`` for cell fills and border segments."""
        result = _PageDrawings()
        if fitz_page is None or not hasattr(fitz_page, "get_drawings"):
            return result

        try:
            drawings = fitz_page.get_drawings()
        except Exception:
            return result

        if not drawings:
            return result

        for d in drawings:
            if not isinstance(d, dict):
                continue

            fill_opacity = d.get("fill_opacity")
            fill_visible = fill_opacity is None or float(fill_opacity) >= 0.05
            stroke_opacity = d.get("stroke_opacity")
            stroke_visible = stroke_opacity is None or float(stroke_opacity) >= 0.05

            fill_color = _parse_pdf_color(d.get("fill")) if fill_visible else None
            stroke_color = _parse_pdf_color(d.get("color")) if stroke_visible else None
            stroke_width = d.get("width")
            has_stroke = stroke_color is not None and (
                stroke_width is None or float(stroke_width) > 0.0
            )

            items = d.get("items") or []
            saw_item = False

            for item in items:
                if not isinstance(item, (tuple, list)) or not item:
                    continue
                op = item[0]
                if op == "l" and len(item) >= 3:
                    saw_item = True
                    if has_stroke:
                        p1 = _point_xy(item[1])
                        p2 = _point_xy(item[2])
                        if p1 is not None and p2 is not None:
                            self._record_line_segment(result, p1[0], p1[1], p2[0], p2[1])
                elif op == "re" and len(item) >= 2:
                    saw_item = True
                    rect_bbox = _to_bbox(item[1])
                    if rect_bbox is not None:
                        self._record_rect_drawing(
                            result, rect_bbox, fill_color, has_stroke
                        )

            if not saw_item:
                rect_bbox = _to_bbox(d.get("rect"))
                if rect_bbox is not None:
                    self._record_rect_drawing(result, rect_bbox, fill_color, has_stroke)

        return result

    def _extract_pdfplumber_drawings(self, plumber_page: Any) -> _PageDrawings:
        """Extract fills and border lines from a pdfplumber page when available."""
        result = _PageDrawings()
        if plumber_page is None:
            return result

        try:
            rects = getattr(plumber_page, "rects", None) or []
            for r in rects:
                if not isinstance(r, dict):
                    continue
                bbox = _to_bbox((r.get("x0"), r.get("top"), r.get("x1"), r.get("bottom")))
                if bbox is None:
                    continue
                fill_color = (
                    _parse_pdf_color(r.get("non_stroking_color"))
                    if r.get("fill", True)
                    else None
                )
                has_stroke = bool(r.get("stroke", False)) and r.get("stroking_color") is not None
                self._record_rect_drawing(result, bbox, fill_color, has_stroke)

            lines = getattr(plumber_page, "lines", None) or []
            for ln in lines:
                if not isinstance(ln, dict):
                    continue
                x0 = ln.get("x0")
                x1 = ln.get("x1")
                y0 = ln.get("top")
                y1 = ln.get("bottom")
                if None not in (x0, x1, y0, y1):
                    self._record_line_segment(
                        result, float(x0), float(y0), float(x1), float(y1)
                    )
        except Exception:
            return result

        return result

    @staticmethod
    def _record_line_segment(
        drawings: _PageDrawings, x0: float, y0: float, x1: float, y1: float
    ) -> None:
        if abs(y1 - y0) <= 1.5 and abs(x1 - x0) >= 2.0:
            drawings.h_segments.append(
                _HSegment(y=(y0 + y1) / 2.0, x0=min(x0, x1), x1=max(x0, x1))
            )
        elif abs(x1 - x0) <= 1.5 and abs(y1 - y0) >= 2.0:
            drawings.v_segments.append(
                _VSegment(x=(x0 + x1) / 2.0, y0=min(y0, y1), y1=max(y0, y1))
            )

    @staticmethod
    def _record_rect_drawing(
        drawings: _PageDrawings,
        bbox: BBox,
        fill_color: Optional[Color],
        has_stroke: bool,
    ) -> None:
        # Thin filled rectangles are often drawn by PDF generators as gridlines.
        if fill_color is not None and not _is_near_white(fill_color):
            if bbox.height <= 3.0 and bbox.width >= 4.0:
                drawings.h_segments.append(
                    _HSegment(y=bbox.center_y, x0=bbox.x0, x1=bbox.x1)
                )
            elif bbox.width <= 3.0 and bbox.height >= 4.0:
                drawings.v_segments.append(
                    _VSegment(x=bbox.center_x, y0=bbox.y0, y1=bbox.y1)
                )
            elif bbox.width > 3.0 and bbox.height > 3.0:
                drawings.fills.append(_FillRect(bbox=bbox, color=fill_color))

        if has_stroke:
            if bbox.width >= 2.0:
                drawings.h_segments.append(_HSegment(y=bbox.y0, x0=bbox.x0, x1=bbox.x1))
                drawings.h_segments.append(_HSegment(y=bbox.y1, x0=bbox.x0, x1=bbox.x1))
            if bbox.height >= 2.0:
                drawings.v_segments.append(_VSegment(x=bbox.x0, y0=bbox.y0, y1=bbox.y1))
                drawings.v_segments.append(_VSegment(x=bbox.x1, y0=bbox.y0, y1=bbox.y1))

    # ------------------------------------------------------------------
    # Strategy 1: PyMuPDF find_tables()
    # ------------------------------------------------------------------

    def _extract_with_pymupdf(
        self,
        raw_page: RawPageData,
        raw_spans: list[RawSpan],
        drawings: _PageDrawings,
    ) -> list[_DetectedTable]:
        detected: list[_DetectedTable] = []
        try:
            finder = raw_page.fitz_page.find_tables()
        except Exception:
            return detected

        tables = getattr(finder, "tables", None)
        if tables is None:
            if isinstance(finder, (list, tuple)):
                tables = finder
            else:
                return detected

        for ft in tables:
            built = self._build_table_from_backend_object(
                table_obj=ft,
                raw_spans=raw_spans,
                drawings=drawings,
                priority=3,
            )
            if built is not None:
                detected.append(built)

        return detected

    # ------------------------------------------------------------------
    # Strategy 2: pdfplumber find_tables()
    # ------------------------------------------------------------------

    def _extract_with_pdfplumber(
        self,
        raw_page: RawPageData,
        raw_spans: list[RawSpan],
        drawings: _PageDrawings,
    ) -> list[_DetectedTable]:
        detected: list[_DetectedTable] = []
        plumber_page = raw_page.pdfplumber_page
        if plumber_page is None or not hasattr(plumber_page, "find_tables"):
            return detected

        try:
            tables = plumber_page.find_tables()
        except Exception:
            return detected

        if not tables:
            return detected

        for pt in tables:
            built = self._build_table_from_backend_object(
                table_obj=pt,
                raw_spans=raw_spans,
                drawings=drawings,
                priority=2,
            )
            if built is not None:
                detected.append(built)

        return detected

    # ------------------------------------------------------------------
    # Shared Backend Table Reconstruction (PyMuPDF & pdfplumber)
    # ------------------------------------------------------------------

    def _build_table_from_backend_object(
        self,
        table_obj: Any,
        raw_spans: list[RawSpan],
        drawings: Optional[_PageDrawings],
        priority: int,
    ) -> Optional[_DetectedTable]:
        table_bbox = _to_bbox(getattr(table_obj, "bbox", None))

        extracted_matrix: list[list[Optional[str]]] = []
        if hasattr(table_obj, "extract"):
            try:
                raw_mat = table_obj.extract()
                if isinstance(raw_mat, (list, tuple)):
                    extracted_matrix = [
                        list(row) if isinstance(row, (list, tuple)) else []
                        for row in raw_mat
                    ]
            except Exception:
                extracted_matrix = []

        # Collect unique cell bboxes from table_obj.cells and/or table_obj.rows
        cell_bboxes = self._collect_backend_cell_bboxes(table_obj)

        if table_bbox is None and cell_bboxes:
            table_bbox = _bbox_union(cell_bboxes)
        if table_bbox is None or table_bbox.width <= 1.0 or table_bbox.height <= 1.0:
            return None

        # Derive grid X-edges and Y-edges from cell geometry (or uniform grid fallback)
        if cell_bboxes:
            x_coords = [table_bbox.x0, table_bbox.x1]
            y_coords = [table_bbox.y0, table_bbox.y1]
            for cb in cell_bboxes:
                x_coords.extend((cb.x0, cb.x1))
                y_coords.extend((cb.y0, cb.y1))

            x_edges = _cluster_coords(x_coords, tolerance=3.0)
            y_edges = _cluster_coords(y_coords, tolerance=3.0)
        elif extracted_matrix:
            n_r = len(extracted_matrix)
            n_c = max((len(r) for r in extracted_matrix), default=0)
            if n_r == 0 or n_c == 0:
                return None
            x_edges = [
                table_bbox.x0 + table_bbox.width * i / n_c for i in range(n_c + 1)
            ]
            y_edges = [
                table_bbox.y0 + table_bbox.height * i / n_r for i in range(n_r + 1)
            ]
        else:
            return None

        n_cols = len(x_edges) - 1
        n_rows = len(y_edges) - 1
        if n_rows <= 0 or n_cols <= 0:
            return None

        # Resolve cell grid placements & merged cells (rowspan / colspan)
        placements = self._resolve_grid_placements(
            cell_bboxes=cell_bboxes,
            x_edges=x_edges,
            y_edges=y_edges,
            n_rows=n_rows,
            n_cols=n_cols,
        )

        # Assign page RawSpans exclusively to their best-matching cell
        table_spans = [
            sp for sp in raw_spans if self._span_near_bbox(sp.bbox, table_bbox, tolerance=3.0)
        ]
        spans_by_cell = self._assign_spans_to_placements(table_spans, placements)

        # Pre-filter drawings to table region for fast per-cell fill & border lookup
        table_drawings = self._filter_drawings_to_region(drawings, table_bbox)
        use_drawing_borders = (
            table_drawings is not None and table_drawings.has_lines
        )

        cells: list[TableCell] = []
        non_empty_cells = 0
        total_text_len = 0

        for idx, (r0, c0, rowspan, colspan, cbbox) in enumerate(placements):
            matched_spans = spans_by_cell.get(idx, [])
            fallback_text = self._lookup_fallback_text(
                extracted_matrix, r0, c0, rowspan, colspan
            )

            paragraphs = self._build_cell_paragraphs(
                spans=matched_spans,
                cell_bbox=cbbox,
                fallback_text=fallback_text,
            )

            bg_color = (
                self._detect_cell_bg_color(cbbox, table_bbox, table_drawings)
                if table_drawings is not None
                else None
            )

            if use_drawing_borders and table_drawings is not None:
                b_top, b_bottom, b_left, b_right = self._detect_cell_borders(
                    cbbox, table_drawings
                )
            else:
                b_top = b_bottom = b_left = b_right = True

            v_align = self._detect_vertical_align(matched_spans, cbbox)

            cell = TableCell(
                paragraphs=paragraphs,
                row=r0,
                col=c0,
                rowspan=rowspan,
                colspan=colspan,
                bbox=cbbox,
                bg_color=bg_color,
                vertical_align=v_align,
                border_top=b_top,
                border_bottom=b_bottom,
                border_left=b_left,
                border_right=b_right,
            )
            cells.append(cell)

            ctext = _cell_text(cell)
            if ctext:
                non_empty_cells += 1
                total_text_len += len(ctext)

        col_widths = [max(1.0, x_edges[i + 1] - x_edges[i]) for i in range(n_cols)]
        norm_bbox = BBox(x_edges[0], y_edges[0], x_edges[-1], y_edges[-1])

        table_block = TableBlock(
            rows=n_rows,
            cols=n_cols,
            cells=cells,
            col_widths=col_widths,
            bbox=norm_bbox,
        )
        return _DetectedTable(
            block=table_block,
            priority=priority,
            non_empty_cells=non_empty_cells,
            text_length=total_text_len,
        )

    @staticmethod
    def _collect_backend_cell_bboxes(table_obj: Any) -> list[BBox]:
        """Collect deduplicated cell BBoxes from a PyMuPDF or pdfplumber Table."""
        raw_rects: list[BBox] = []

        cells_attr = getattr(table_obj, "cells", None)
        if isinstance(cells_attr, (list, tuple)):
            for item in cells_attr:
                bb = _to_bbox(item)
                if bb is not None and bb.width > 0.5 and bb.height > 0.5:
                    raw_rects.append(bb)

        if not raw_rects:
            rows_attr = getattr(table_obj, "rows", None)
            if isinstance(rows_attr, (list, tuple)):
                for row in rows_attr:
                    row_cells = getattr(row, "cells", None)
                    if isinstance(row_cells, (list, tuple)):
                        for item in row_cells:
                            bb = _to_bbox(item)
                            if bb is not None and bb.width > 0.5 and bb.height > 0.5:
                                raw_rects.append(bb)

        # Deduplicate near-identical rectangles (within 2.0 pt on all edges)
        unique: list[BBox] = []
        for bb in raw_rects:
            is_dup = False
            for existing in unique:
                if (
                    abs(bb.x0 - existing.x0) <= 2.0
                    and abs(bb.y0 - existing.y0) <= 2.0
                    and abs(bb.x1 - existing.x1) <= 2.0
                    and abs(bb.y1 - existing.y1) <= 2.0
                ):
                    is_dup = True
                    break
            if not is_dup:
                unique.append(bb)
        return unique

    @staticmethod
    def _resolve_grid_placements(
        cell_bboxes: list[BBox],
        x_edges: list[float],
        y_edges: list[float],
        n_rows: int,
        n_cols: int,
    ) -> list[tuple[int, int, int, int, BBox]]:
        """Map cell rects onto non-overlapping (row, col, rowspan, colspan, bbox) slots."""
        candidates: list[tuple[int, int, int, int, BBox]] = []
        for cb in cell_bboxes:
            c0 = _nearest_index(x_edges, cb.x0)
            c1 = _nearest_index(x_edges, cb.x1)
            r0 = _nearest_index(y_edges, cb.y0)
            r1 = _nearest_index(y_edges, cb.y1)

            c0 = max(0, min(n_cols - 1, c0))
            r0 = max(0, min(n_rows - 1, r0))
            c1 = max(c0 + 1, min(n_cols, c1))
            r1 = max(r0 + 1, min(n_rows, r1))

            rowspan = r1 - r0
            colspan = c1 - c0
            snapped = BBox(x_edges[c0], y_edges[r0], x_edges[c1], y_edges[r1])
            candidates.append((r0, c0, rowspan, colspan, snapped))

        # Place larger merged cells at the same origin first; top-left to bottom-right
        candidates.sort(key=lambda item: (item[0], item[1], -(item[2] * item[3])))

        occupied = [[False] * n_cols for _ in range(n_rows)]
        placements: list[tuple[int, int, int, int, BBox]] = []

        for r0, c0, rowspan, colspan, snapped in candidates:
            if occupied[r0][c0]:
                continue
            # Ensure the entire merged span is unoccupied; if partially occupied,
            # clamp to the largest clean rectangular sub-region starting at (r0, c0).
            valid_colspan = 0
            for dc in range(colspan):
                if occupied[r0][c0 + dc]:
                    break
                valid_colspan += 1
            if valid_colspan == 0:
                continue

            valid_rowspan = 0
            for dr in range(rowspan):
                if any(occupied[r0 + dr][c0 + dc] for dc in range(valid_colspan)):
                    break
                valid_rowspan += 1
            if valid_rowspan == 0:
                continue

            for dr in range(valid_rowspan):
                for dc in range(valid_colspan):
                    occupied[r0 + dr][c0 + dc] = True

            final_bbox = BBox(
                x_edges[c0],
                y_edges[r0],
                x_edges[c0 + valid_colspan],
                y_edges[r0 + valid_rowspan],
            )
            placements.append((r0, c0, valid_rowspan, valid_colspan, final_bbox))

        # Fill any uncovered single-cell grid holes
        for r in range(n_rows):
            for c in range(n_cols):
                if not occupied[r][c]:
                    occupied[r][c] = True
                    cell_bbox = BBox(x_edges[c], y_edges[r], x_edges[c + 1], y_edges[r + 1])
                    placements.append((r, c, 1, 1, cell_bbox))

        placements.sort(key=lambda item: (item[0], item[1]))
        return placements

    @staticmethod
    def _lookup_fallback_text(
        matrix: list[list[Optional[str]]],
        r0: int,
        c0: int,
        rowspan: int,
        colspan: int,
    ) -> str:
        """Extract plain fallback text for a cell (or merged span) from ``table.extract()``."""
        if not matrix:
            return ""
        parts: list[str] = []
        seen: set[str] = set()
        for r in range(r0, min(len(matrix), r0 + rowspan)):
            row = matrix[r]
            for c in range(c0, min(len(row), c0 + colspan)):
                val = row[c]
                if val is None:
                    continue
                cleaned = str(val).strip()
                if cleaned and cleaned not in seen:
                    seen.add(cleaned)
                    parts.append(cleaned)
        return "\n".join(parts)

    # ------------------------------------------------------------------
    # Rich Cell Text & Styling Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _span_near_bbox(span_bbox: BBox, region: BBox, tolerance: float = 2.0) -> bool:
        if region.x0 - tolerance <= span_bbox.center_x <= region.x1 + tolerance and (
            region.y0 - tolerance <= span_bbox.center_y <= region.y1 + tolerance
        ):
            return True
        return span_bbox.overlap_ratio(region) >= 0.45

    def _assign_spans_to_placements(
        self,
        spans: list[RawSpan],
        placements: list[tuple[int, int, int, int, BBox]],
    ) -> dict[int, list[RawSpan]]:
        """Assign each RawSpan to at most one cell (the best-overlapping cell)."""
        assigned: dict[int, list[RawSpan]] = {}
        for sp in spans:
            best_idx: Optional[int] = None
            best_score: tuple[float, float, float] = (-1.0, -1.0, -1.0)
            cx, cy = sp.bbox.center_x, sp.bbox.center_y

            for idx, (_, _, _, _, cbbox) in enumerate(placements):
                overlap = sp.bbox.overlap_ratio(cbbox)
                center_inside = (
                    cbbox.x0 - 1.5 <= cx <= cbbox.x1 + 1.5
                    and cbbox.y0 - 1.5 <= cy <= cbbox.y1 + 1.5
                )
                if not center_inside and overlap < 0.45:
                    continue
                strict_inside = (
                    1.0
                    if (cbbox.x0 <= cx <= cbbox.x1 and cbbox.y0 <= cy <= cbbox.y1)
                    else 0.0
                )
                dist = math.hypot(cx - cbbox.center_x, cy - cbbox.center_y)
                score = (overlap, strict_inside, -dist)
                if score > best_score:
                    best_score = score
                    best_idx = idx

            if best_idx is not None:
                assigned.setdefault(best_idx, []).append(sp)

        return assigned

    def _build_cell_paragraphs(
        self,
        spans: list[RawSpan],
        cell_bbox: BBox,
        fallback_text: str = "",
    ) -> list[ParagraphBlock]:
        """Convert cell RawSpans into styled ParagraphBlocks (with plain-text fallback)."""
        if not spans:
            if not fallback_text or not fallback_text.strip():
                return []
            paragraphs: list[ParagraphBlock] = []
            for raw_line in fallback_text.splitlines():
                line_text = raw_line.strip()
                if not line_text:
                    continue
                paragraphs.append(
                    ParagraphBlock(
                        spans=[TextSpan(text=line_text, style=FontStyle())],
                        bbox=cell_bbox,
                        alignment=Alignment.LEFT,
                        space_before=0.0,
                        space_after=2.0,
                    )
                )
            return paragraphs

        # Group spans into visual lines top-to-bottom
        visual_lines = self._group_spans_into_lines(spans)
        if not visual_lines:
            return []

        # Merge wrapped lines or keep distinct lines as ParagraphBlocks
        grouped_lines: list[list[list[RawSpan]]] = [[visual_lines[0]]]
        for line in visual_lines[1:]:
            prev_line = grouped_lines[-1][-1]
            if self._should_merge_cell_lines(prev_line, line, cell_bbox):
                grouped_lines[-1].append(line)
            else:
                grouped_lines.append([line])

        paragraphs = []
        for para_lines in grouped_lines:
            para_spans: list[TextSpan] = []
            all_bboxes: list[BBox] = []

            for line_idx, line in enumerate(para_lines):
                ordered = sorted(line, key=lambda s: s.bbox.x0)
                if line_idx > 0 and para_spans:
                    prev_text = para_spans[-1].text
                    next_text = ordered[0].text
                    # De-hyphenate wrapped Latin words or add a space if needed
                    if (
                        prev_text.endswith("-")
                        and len(prev_text) >= 2
                        and prev_text[-2].isalpha()
                        and next_text
                        and next_text[0].isalpha()
                    ):
                        para_spans[-1] = TextSpan(
                            text=prev_text[:-1],
                            style=para_spans[-1].style,
                            bbox=para_spans[-1].bbox,
                            link_url=para_spans[-1].link_url,
                        )
                    elif _needs_space_between(prev_text, next_text):
                        para_spans[-1] = TextSpan(
                            text=prev_text + " ",
                            style=para_spans[-1].style,
                            bbox=para_spans[-1].bbox,
                            link_url=para_spans[-1].link_url,
                        )

                prev_raw: Optional[RawSpan] = None
                for sp in ordered:
                    text = sp.text
                    if prev_raw is not None:
                        gap = sp.bbox.x0 - prev_raw.bbox.x1
                        fsize = max(prev_raw.style.size, sp.style.size, 6.0)
                        if (
                            gap > max(1.2, 0.16 * fsize)
                            and para_spans
                            and _needs_space_between(para_spans[-1].text, text)
                        ):
                            para_spans[-1] = TextSpan(
                                text=para_spans[-1].text + " ",
                                style=para_spans[-1].style,
                                bbox=para_spans[-1].bbox,
                                link_url=para_spans[-1].link_url,
                            )
                    para_spans.append(
                        TextSpan(
                            text=text,
                            style=sp.style,
                            bbox=sp.bbox,
                            link_url=sp.link_url,
                        )
                    )
                    all_bboxes.append(sp.bbox)
                    prev_raw = sp

            # Trim leading/trailing whitespace on the paragraph's outer spans
            while para_spans and not para_spans[0].text.strip():
                para_spans.pop(0)
            while para_spans and not para_spans[-1].text.strip():
                para_spans.pop()
            if not para_spans:
                continue

            para_spans[0] = TextSpan(
                text=para_spans[0].text.lstrip(),
                style=para_spans[0].style,
                bbox=para_spans[0].bbox,
                link_url=para_spans[0].link_url,
            )
            para_spans[-1] = TextSpan(
                text=para_spans[-1].text.rstrip(),
                style=para_spans[-1].style,
                bbox=para_spans[-1].bbox,
                link_url=para_spans[-1].link_url,
            )

            para_bbox = _bbox_union(all_bboxes)
            alignment = self._detect_cell_alignment(para_lines, cell_bbox)
            paragraphs.append(
                ParagraphBlock(
                    spans=para_spans,
                    bbox=para_bbox,
                    alignment=alignment,
                    space_before=0.0,
                    space_after=2.0,
                )
            )

        return paragraphs

    @staticmethod
    def _group_spans_into_lines(spans: list[RawSpan]) -> list[list[RawSpan]]:
        """Group RawSpans into visual lines ordered top-to-bottom, left-to-right."""
        if not spans:
            return []
        ordered = sorted(spans, key=lambda s: (s.bbox.center_y, s.bbox.x0))
        lines: list[list[RawSpan]] = [[ordered[0]]]

        for sp in ordered[1:]:
            cur_line = lines[-1]
            line_y0 = min(s.bbox.y0 for s in cur_line)
            line_y1 = max(s.bbox.y1 for s in cur_line)
            line_cy = (line_y0 + line_y1) / 2.0
            line_h = max(1.0, line_y1 - line_y0)
            sp_h = max(1.0, sp.bbox.height)

            v_overlap = min(line_y1, sp.bbox.y1) - max(line_y0, sp.bbox.y0)
            same_line = (
                abs(sp.bbox.center_y - line_cy) <= max(3.0, 0.52 * min(line_h, sp_h))
                or v_overlap >= 0.48 * min(line_h, sp_h)
            )
            if same_line:
                cur_line.append(sp)
            else:
                lines.append([sp])

        for line in lines:
            line.sort(key=lambda s: s.bbox.x0)
        return lines

    @staticmethod
    def _should_merge_cell_lines(
        prev_line: list[RawSpan],
        next_line: list[RawSpan],
        cell_bbox: BBox,
    ) -> bool:
        """Heuristic deciding if ``next_line`` is a soft wrap of ``prev_line`` inside a cell."""
        prev_y0 = min(s.bbox.y0 for s in prev_line)
        prev_y1 = max(s.bbox.y1 for s in prev_line)
        prev_x1 = max(s.bbox.x1 for s in prev_line)
        next_y0 = min(s.bbox.y0 for s in next_line)
        prev_h = max(6.0, prev_y1 - prev_y0)

        v_gap = next_y0 - prev_y1
        if v_gap > max(5.5, 0.65 * prev_h):
            return False

        # Do not merge if next line starts with an explicit list marker
        first_token = next_line[0].text.strip().split(" ", 1)[0] if next_line else ""
        if _LIST_MARKER_RE.match(first_token):
            return False

        # Merge if previous line reached close to the right edge of the cell
        right_margin = cell_bbox.x1 - prev_x1
        return right_margin <= max(18.0, 0.18 * cell_bbox.width)

    @staticmethod
    def _detect_cell_alignment(
        para_lines: list[list[RawSpan]], cell_bbox: BBox
    ) -> Alignment:
        """Infer horizontal alignment of text inside a table cell."""
        if cell_bbox.width <= 12.0 or not para_lines:
            return Alignment.LEFT

        first_line = para_lines[0]
        line_x0 = min(s.bbox.x0 for s in first_line)
        line_x1 = max(s.bbox.x1 for s in first_line)
        line_w = max(0.0, line_x1 - line_x0)

        if line_w >= 0.85 * cell_bbox.width:
            return Alignment.LEFT

        left_pad = max(0.0, line_x0 - cell_bbox.x0)
        right_pad = max(0.0, cell_bbox.x1 - line_x1)

        if abs(left_pad - right_pad) <= max(4.0, 0.12 * cell_bbox.width) and left_pad > 3.0:
            return Alignment.CENTER
        if right_pad <= max(6.0, 0.15 * cell_bbox.width) and left_pad > max(10.0, 2.0 * right_pad):
            return Alignment.RIGHT
        return Alignment.LEFT

    @staticmethod
    def _detect_vertical_align(spans: list[RawSpan], cell_bbox: BBox) -> str:
        """Infer cell vertical alignment ('top', 'center', or 'bottom')."""
        if not spans or cell_bbox.height <= 12.0:
            return "center"
        content_y0 = min(s.bbox.y0 for s in spans)
        content_y1 = max(s.bbox.y1 for s in spans)
        content_h = max(0.0, content_y1 - content_y0)
        if content_h >= 0.72 * cell_bbox.height:
            return "center"

        top_gap = max(0.0, content_y0 - cell_bbox.y0)
        bottom_gap = max(0.0, cell_bbox.y1 - content_y1)
        total_gap = top_gap + bottom_gap
        if total_gap <= 4.0:
            return "center"
        if top_gap / total_gap <= 0.30 and bottom_gap > 4.0:
            return "top"
        if bottom_gap / total_gap <= 0.30 and top_gap > 4.0:
            return "bottom"
        return "center"

    # ------------------------------------------------------------------
    # Cell Fill & Border Detection from Page Drawings
    # ------------------------------------------------------------------

    @staticmethod
    def _filter_drawings_to_region(
        drawings: Optional[_PageDrawings], region: BBox, margin: float = 6.0
    ) -> Optional[_PageDrawings]:
        if drawings is None:
            return None
        expanded = BBox(
            region.x0 - margin,
            region.y0 - margin,
            region.x1 + margin,
            region.y1 + margin,
        )
        fills = [f for f in drawings.fills if f.bbox.intersects(expanded)]
        h_segs = [
            s
            for s in drawings.h_segments
            if expanded.y0 <= s.y <= expanded.y1
            and s.x1 >= expanded.x0
            and s.x0 <= expanded.x1
        ]
        v_segs = [
            s
            for s in drawings.v_segments
            if expanded.x0 <= s.x <= expanded.x1
            and s.y1 >= expanded.y0
            and s.y0 <= expanded.y1
        ]
        return _PageDrawings(fills=fills, h_segments=h_segs, v_segments=v_segs)

    @staticmethod
    def _detect_cell_bg_color(
        cell_bbox: BBox,
        table_bbox: BBox,
        drawings: _PageDrawings,
    ) -> Optional[Color]:
        """Return the topmost filled rectangle color covering the cell, if any."""
        if not drawings.fills or cell_bbox.area <= 0.0:
            return None

        max_fill_area = max(table_bbox.area * 1.15, cell_bbox.area * 2.0)
        matched_color: Optional[Color] = None

        for fill in drawings.fills:
            if fill.bbox.area > max_fill_area:
                continue
            if cell_bbox.overlap_ratio(fill.bbox) >= 0.60:
                # Keep the latest matching fill in PDF paint order
                matched_color = fill.color

        return matched_color

    @staticmethod
    def _detect_cell_borders(
        cell_bbox: BBox,
        drawings: _PageDrawings,
        pos_tol: float = 3.5,
        min_coverage: float = 0.50,
    ) -> tuple[bool, bool, bool, bool]:
        """Determine presence of (top, bottom, left, right) borders for ``cell_bbox``."""
        w = max(1.0, cell_bbox.width)
        h = max(1.0, cell_bbox.height)

        def _has_h_edge(target_y: float) -> bool:
            covered_intervals: list[tuple[float, float]] = []
            for seg in drawings.h_segments:
                if abs(seg.y - target_y) <= pos_tol:
                    lo = max(cell_bbox.x0, seg.x0)
                    hi = min(cell_bbox.x1, seg.x1)
                    if hi > lo:
                        covered_intervals.append((lo, hi))
            return _merged_interval_length(covered_intervals) / w >= min_coverage

        def _has_v_edge(target_x: float) -> bool:
            covered_intervals: list[tuple[float, float]] = []
            for seg in drawings.v_segments:
                if abs(seg.x - target_x) <= pos_tol:
                    lo = max(cell_bbox.y0, seg.y0)
                    hi = min(cell_bbox.y1, seg.y1)
                    if hi > lo:
                        covered_intervals.append((lo, hi))
            return _merged_interval_length(covered_intervals) / h >= min_coverage

        return (
            _has_h_edge(cell_bbox.y0),
            _has_h_edge(cell_bbox.y1),
            _has_v_edge(cell_bbox.x0),
            _has_v_edge(cell_bbox.x1),
        )

    # ------------------------------------------------------------------
    # Strategy 3: Heuristic Borderless / Aligned Columnar Table Detection
    # ------------------------------------------------------------------

    def _extract_with_heuristics(
        self, raw_page: RawPageData, raw_spans: list[RawSpan]
    ) -> list[_DetectedTable]:
        visual_rows = self._build_visual_rows(raw_spans)
        if len(visual_rows) < 2:
            return []

        # Partition visual rows into contiguous runs of multi-segment rows
        runs: list[list[_VisualRow]] = []
        current_run: list[_VisualRow] = []

        for row in visual_rows:
            if len(row.segments) >= 2:
                if current_run:
                    prev_row = current_run[-1]
                    ref_h = max(prev_row.height, row.height, 8.0)
                    v_gap = row.y0 - prev_row.y1
                    if v_gap > max(26.0, 2.6 * ref_h):
                        if len(current_run) >= 2:
                            runs.append(current_run)
                        current_run = [row]
                    else:
                        current_run.append(row)
                else:
                    current_run = [row]
            else:
                if len(current_run) >= 2:
                    runs.append(current_run)
                current_run = []

        if len(current_run) >= 2:
            runs.append(current_run)

        detected: list[_DetectedTable] = []
        for run in runs:
            table = self._try_build_heuristic_table(run, raw_page.width)
            if table is not None:
                detected.append(table)
                continue

            # If a long run mixed two incompatible columnar grids, try splitting
            # on sharp changes in segment count or horizontal span.
            for sub_run in self._split_incompatible_run(run):
                if len(sub_run) >= 2:
                    sub_table = self._try_build_heuristic_table(sub_run, raw_page.width)
                    if sub_table is not None:
                        detected.append(sub_table)

        return detected

    def _build_visual_rows(self, raw_spans: list[RawSpan]) -> list[_VisualRow]:
        """Group RawSpans into visual rows and split each row into column segments."""
        lines = self._group_spans_into_lines(raw_spans)
        visual_rows: list[_VisualRow] = []

        for line in lines:
            if not line:
                continue
            font_sizes = [max(4.0, s.style.size) for s in line]
            med_fs = float(median(font_sizes))
            # Gap threshold clearly above normal inter-word spacing (~0.35 * fs)
            col_gap_threshold = max(10.0, 1.15 * med_fs)

            seg_groups: list[list[RawSpan]] = [[line[0]]]
            for sp in line[1:]:
                prev_x1 = max(s.bbox.x1 for s in seg_groups[-1])
                if sp.bbox.x0 - prev_x1 > col_gap_threshold:
                    seg_groups.append([sp])
                else:
                    seg_groups[-1].append(sp)

            segments: list[_TextSegment] = []
            for grp in seg_groups:
                seg = _TextSegment(
                    x0=min(s.bbox.x0 for s in grp),
                    y0=min(s.bbox.y0 for s in grp),
                    x1=max(s.bbox.x1 for s in grp),
                    y1=max(s.bbox.y1 for s in grp),
                    spans=grp,
                )
                if seg.text:
                    segments.append(seg)

            if not segments:
                continue

            visual_rows.append(
                _VisualRow(
                    y0=min(seg.y0 for seg in segments),
                    y1=max(seg.y1 for seg in segments),
                    segments=segments,
                    median_font_size=med_fs,
                )
            )

        return visual_rows

    @staticmethod
    def _split_incompatible_run(run: list[_VisualRow]) -> list[list[_VisualRow]]:
        """Split a multi-row run when consecutive rows have incompatible X footprints."""
        if len(run) <= 2:
            return []
        sub_runs: list[list[_VisualRow]] = []
        current: list[_VisualRow] = [run[0]]
        for row in run[1:]:
            prev = current[-1]
            # Check whether at least half of row's segments horizontally overlap prev's segments
            matches = 0
            for seg in row.segments:
                if any(
                    min(seg.x1, p.x1) - max(seg.x0, p.x0) > -4.0
                    for p in prev.segments
                ):
                    matches += 1
            if matches >= max(2, min(len(row.segments), len(prev.segments)) - 1):
                current.append(row)
            else:
                if len(current) >= 2:
                    sub_runs.append(current)
                current = [row]
        if len(current) >= 2:
            sub_runs.append(current)
        # Avoid re-testing the exact same full run
        if len(sub_runs) == 1 and len(sub_runs[0]) == len(run):
            return []
        return sub_runs

    def _try_build_heuristic_table(
        self, run: list[_VisualRow], page_width: float
    ) -> Optional[_DetectedTable]:
        """Validate a candidate run of rows and convert it into a borderless TableBlock."""
        n_rows = len(run)
        if n_rows < 2:
            return None

        med_fs = float(median(r.median_font_size for r in run))
        all_segments = [seg for row in run for seg in row.segments]

        # Project all segments onto the X-axis to find disjoint column bands
        x_bands = self._find_disjoint_x_bands(all_segments, min_gutter=max(6.0, 0.7 * med_fs))
        n_cols = len(x_bands)
        if n_cols < 2:
            return None

        # Assign segments in each row to column bands
        grid_segments: list[list[list[_TextSegment]]] = [
            [[] for _ in range(n_cols)] for _ in range(n_rows)
        ]
        for r_idx, row in enumerate(run):
            for seg in row.segments:
                col_idx = self._find_best_band(seg, x_bands)
                if col_idx is not None:
                    grid_segments[r_idx][col_idx].append(seg)

        # Verify column occupancy and fill ratio
        populated_cells = 0
        col_populated_counts = [0] * n_cols
        for r_idx in range(n_rows):
            row_filled = 0
            for c_idx in range(n_cols):
                if grid_segments[r_idx][c_idx]:
                    populated_cells += 1
                    col_populated_counts[c_idx] += 1
                    row_filled += 1
            # Each row should genuinely span >= 2 columns
            if row_filled < 2:
                return None

        fill_ratio = populated_cells / float(n_rows * n_cols)
        if fill_ratio < 0.50:
            return None

        # Require at least 2 columns to be populated in >= 2 rows
        active_cols = sum(1 for cnt in col_populated_counts if cnt >= 2)
        if active_cols < 2:
            return None

        # Verify horizontal alignment consistency within each column (left, right, or center)
        align_tol = max(10.0, min(18.0, 0.025 * max(page_width, 400.0)))
        required_col_align = 1.0 if n_rows == 2 else 0.70
        aligned_cols = 0

        for c_idx in range(n_cols):
            col_boxes: list[BBox] = []
            for r_idx in range(n_rows):
                segs = grid_segments[r_idx][c_idx]
                if segs:
                    bb = _bbox_union([s.bbox for s in segs])
                    if bb is not None:
                        col_boxes.append(bb)
            if len(col_boxes) < 2:
                continue

            med_x0 = float(median(b.x0 for b in col_boxes))
            med_x1 = float(median(b.x1 for b in col_boxes))
            med_cx = float(median(b.center_x for b in col_boxes))

            left_ratio = sum(1 for b in col_boxes if abs(b.x0 - med_x0) <= align_tol) / len(col_boxes)
            right_ratio = sum(1 for b in col_boxes if abs(b.x1 - med_x1) <= align_tol) / len(col_boxes)
            center_ratio = sum(
                1 for b in col_boxes if abs(b.center_x - med_cx) <= align_tol
            ) / len(col_boxes)

            if max(left_ratio, right_ratio, center_ratio) >= required_col_align:
                aligned_cols += 1

        if aligned_cols < 2:
            return None

        # Guard against false positives on 2-column layouts (prose, bullet lists, TOCs)
        if n_cols == 2 and self._is_false_positive_two_col(
            grid_segments, n_rows, page_width
        ):
            return None

        # Construct column X-edges and row Y-edges
        x_edges: list[float] = [x_bands[0][0]]
        for i in range(n_cols - 1):
            x_edges.append((x_bands[i][1] + x_bands[i + 1][0]) / 2.0)
        x_edges.append(x_bands[-1][1])

        y_edges: list[float] = [run[0].y0]
        for r_idx in range(n_rows - 1):
            y_edges.append((run[r_idx].y1 + run[r_idx + 1].y0) / 2.0)
        y_edges.append(run[-1].y1)

        cells: list[TableCell] = []
        non_empty_cells = 0
        total_text_len = 0

        for r_idx in range(n_rows):
            for c_idx in range(n_cols):
                cbbox = BBox(
                    x_edges[c_idx],
                    y_edges[r_idx],
                    x_edges[c_idx + 1],
                    y_edges[r_idx + 1],
                )
                cell_spans: list[RawSpan] = []
                for seg in grid_segments[r_idx][c_idx]:
                    cell_spans.extend(seg.spans)

                paragraphs = self._build_cell_paragraphs(cell_spans, cbbox)
                cell = TableCell(
                    paragraphs=paragraphs,
                    row=r_idx,
                    col=c_idx,
                    rowspan=1,
                    colspan=1,
                    bbox=cbbox,
                    bg_color=None,
                    vertical_align="center",
                    border_top=False,
                    border_bottom=False,
                    border_left=False,
                    border_right=False,
                )
                cells.append(cell)

                ctext = _cell_text(cell)
                if ctext:
                    non_empty_cells += 1
                    total_text_len += len(ctext)

        col_widths = [max(1.0, x_edges[i + 1] - x_edges[i]) for i in range(n_cols)]
        table_bbox = BBox(x_edges[0], y_edges[0], x_edges[-1], y_edges[-1])

        return _DetectedTable(
            block=TableBlock(
                rows=n_rows,
                cols=n_cols,
                cells=cells,
                col_widths=col_widths,
                bbox=table_bbox,
            ),
            priority=1,
            non_empty_cells=non_empty_cells,
            text_length=total_text_len,
        )

    @staticmethod
    def _find_disjoint_x_bands(
        segments: list[_TextSegment], min_gutter: float = 6.0
    ) -> list[tuple[float, float]]:
        """Merge overlapping segment X-intervals into sorted disjoint column bands."""
        if not segments:
            return []
        intervals = sorted((seg.x0, seg.x1) for seg in segments)
        bands: list[list[float]] = [[intervals[0][0], intervals[0][1]]]
        for x0, x1 in intervals[1:]:
            if x0 <= bands[-1][1] + min_gutter:
                if x1 > bands[-1][1]:
                    bands[-1][1] = x1
            else:
                bands.append([x0, x1])
        return [(b[0], b[1]) for b in bands]

    @staticmethod
    def _find_best_band(
        seg: _TextSegment, bands: list[tuple[float, float]]
    ) -> Optional[int]:
        """Find the band index with greatest horizontal overlap with ``seg``."""
        best_idx: Optional[int] = None
        best_overlap = -1.0
        for idx, (bx0, bx1) in enumerate(bands):
            overlap = min(seg.x1, bx1) - max(seg.x0, bx0)
            if overlap > best_overlap:
                best_overlap = overlap
                best_idx = idx
        return best_idx

    @staticmethod
    def _is_false_positive_two_col(
        grid_segments: list[list[list[_TextSegment]]],
        n_rows: int,
        page_width: float,
    ) -> bool:
        """Reject 2-column body prose, bullet lists, and dot-leader TOCs."""
        col_texts: list[list[str]] = [[], []]
        col_widths: list[list[float]] = [[], []]

        for r_idx in range(n_rows):
            for c_idx in range(2):
                segs = grid_segments[r_idx][c_idx]
                if not segs:
                    continue
                text = " ".join(s.text for s in segs).strip()
                width = max(s.x1 for s in segs) - min(s.x0 for s in segs)
                col_texts[c_idx].append(text)
                col_widths[c_idx].append(width)

        if not col_texts[0] or not col_texts[1]:
            return True

        # 1. Bullet / numbered list where column 0 is just markers
        marker_hits = sum(1 for t in col_texts[0] if _LIST_MARKER_RE.match(t))
        if marker_hits / len(col_texts[0]) >= 0.60:
            return True

        # 2. Dot-leader Table of Contents (e.g. "Chapter 1 ........  12")
        toc_hits = sum(1 for t in col_texts[0] if _DOT_LEADER_RE.search(t))
        if toc_hits / len(col_texts[0]) >= 0.50:
            return True

        # 3. Two-column body prose: both columns have long multi-word lines
        #    occupying wide portions of the page (use both mean and median so a
        #    single shorter paragraph-ending line doesn't mask 2-column prose).
        avg_chars_0 = sum(len(t) for t in col_texts[0]) / len(col_texts[0])
        avg_chars_1 = sum(len(t) for t in col_texts[1]) / len(col_texts[1])
        med_chars_0 = float(median(len(t) for t in col_texts[0]))
        med_chars_1 = float(median(len(t) for t in col_texts[1]))

        avg_words_0 = sum(len(t.split()) for t in col_texts[0]) / len(col_texts[0])
        avg_words_1 = sum(len(t.split()) for t in col_texts[1]) / len(col_texts[1])
        med_words_0 = float(median(len(t.split()) for t in col_texts[0]))
        med_words_1 = float(median(len(t.split()) for t in col_texts[1]))

        avg_w_0 = sum(col_widths[0]) / len(col_widths[0])
        avg_w_1 = sum(col_widths[1]) / len(col_widths[1])
        med_w_0 = float(median(col_widths[0]))
        med_w_1 = float(median(col_widths[1]))

        wide_threshold = 0.30 * page_width if page_width > 0 else 180.0
        both_long_text = (avg_chars_0 >= 30.0 and avg_chars_1 >= 30.0) or (
            med_chars_0 >= 28.0 and med_chars_1 >= 28.0
        )
        both_prose_words = (avg_words_0 >= 4.5 and avg_words_1 >= 4.5) or (
            med_words_0 >= 4.0 and med_words_1 >= 4.0
        )
        both_wide_cols = (avg_w_0 >= wide_threshold and avg_w_1 >= wide_threshold) or (
            med_w_0 >= wide_threshold and med_w_1 >= wide_threshold
        )

        # Also catch dense CJK 2-column prose (no spaces between words, high char count)
        cjk_0 = sum(1 for t in col_texts[0] for ch in t if is_cjk_char(ch))
        cjk_1 = sum(1 for t in col_texts[1] for ch in t if is_cjk_char(ch))
        both_cjk_prose = (
            cjk_0 / len(col_texts[0]) >= 14.0
            and cjk_1 / len(col_texts[1]) >= 14.0
            and both_wide_cols
        )

        if (both_long_text and (both_prose_words or both_wide_cols)) or both_cjk_prose:
            return True

        return False

    # ------------------------------------------------------------------
    # Filtering & Deduplication
    # ------------------------------------------------------------------

    @staticmethod
    def _is_valid_table(table: TableBlock) -> bool:
        """Filter out degenerate 1x1, empty, or zero-area tables."""
        if table.rows <= 0 or table.cols <= 0:
            return False
        if table.rows == 1 and table.cols == 1:
            return False
        if not table.cells:
            return False
        if table.bbox is not None and (table.bbox.width <= 1.0 or table.bbox.height <= 1.0):
            return False

        non_empty = 0
        for cell in table.cells:
            if _cell_text(cell):
                non_empty += 1
        # A valid table must contain text in at least 2 cells
        return non_empty >= 2

    @staticmethod
    def _deduplicate_tables(candidates: list[_DetectedTable]) -> list[TableBlock]:
        """Remove overlapping duplicate table detections, keeping richer/higher-priority ones."""
        if len(candidates) <= 1:
            return [c.block for c in candidates]

        ranked = sorted(
            candidates,
            key=lambda c: (
                c.priority,
                c.non_empty_cells,
                c.text_length,
                c.block.rows * c.block.cols,
            ),
            reverse=True,
        )

        accepted: list[TableBlock] = []
        for cand in ranked:
            cand_bbox = cand.block.bbox
            if cand_bbox is None:
                accepted.append(cand.block)
                continue

            overlaps_existing = False
            for kept in accepted:
                if kept.bbox is None:
                    continue
                if (
                    cand_bbox.overlap_ratio(kept.bbox) >= 0.50
                    or kept.bbox.overlap_ratio(cand_bbox) >= 0.50
                ):
                    overlaps_existing = True
                    break

            if not overlaps_existing:
                accepted.append(cand.block)

        return accepted


def _merged_interval_length(intervals: list[tuple[float, float]]) -> float:
    """Return total length covered by the union of 1D intervals."""
    if not intervals:
        return 0.0
    ordered = sorted(intervals)
    total = 0.0
    cur_lo, cur_hi = ordered[0]
    for lo, hi in ordered[1:]:
        if lo <= cur_hi:
            if hi > cur_hi:
                cur_hi = hi
        else:
            total += cur_hi - cur_lo
            cur_lo, cur_hi = lo, hi
    total += cur_hi - cur_lo
    return total
