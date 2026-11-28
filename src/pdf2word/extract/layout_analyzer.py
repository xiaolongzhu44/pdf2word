"""Layout analysis: reading order, multi-column sorting, paragraph/heading/list reconstruction."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
import math
import re
from typing import Optional

from ..models import (
    Alignment,
    BBox,
    ConversionOptions,
    ParagraphBlock,
    RawLine,
    RawPageData,
    RawSpan,
    TextSpan,
)
from ..utils import clamp, is_cjk_char

# Punctuation helpers
_CJK_PUNCT = set("，。！？；：、（）《》【】“”‘’—…·「」『』〈〉〔〕")
_TERMINAL_PUNCT = set(".!?。！？:：;；”」》")
_NON_HEADING_END_PUNCT = set(",，;；。.")

# List marker regexes (matched against leading text)
_BULLET_UNICODE_RE = re.compile(
    r"^(\s*)([•●○▪▫■□◆◇❖➤➢➔✓✔★☆·‣⁃])\s+(?=\S)"
)
_BULLET_UNICODE_TIGHT_RE = re.compile(
    r"^(\s*)([•●○▪▫■□◆◇❖➤➢➔✓✔★☆‣⁃])(?=\S)"
)
_BULLET_ASCII_RE = re.compile(r"^(\s*)([-*–—])\s+(?=\S)")

_NUMBERED_LIST_PATTERNS: list[re.Pattern[str]] = [
    re.compile(r"^(\s*)(\d{1,3}[.)])\s+(?=\S)"),
    re.compile(r"^(\s*)([（(]\d{1,3}[）)])\s*(?=\S)"),
    re.compile(r"^(\s*)([a-zA-Z][.)])\s+(?=\S)"),
    re.compile(r"^(\s*)([（(][a-zA-Z][）)])\s*(?=\S)"),
    re.compile(r"^(\s*)([一二三四五六七八九十百]+[、.])\s*(?=\S)"),
    re.compile(r"^(\s*)([（(][一二三四五六七八九十]+[）)])\s*(?=\S)"),
    re.compile(r"^(\s*)([\u2460-\u2473])\s*(?=\S)"),  # ①..⑳
]

# Numbered heading regexes -> explicit heading level
_HEADING_PATTERNS: list[tuple[re.Pattern[str], int]] = [
    (re.compile(r"^第[一二三四五六七八九十百千\d]+[章节篇部](?:\s|$|[:：])"), 1),
    (re.compile(r"^(?:Chapter|Part|Section)\s+[\dIVXivx]+(?:\b|[:：])", re.IGNORECASE), 1),
    (re.compile(r"^\d+\.\d+\.\d+\.\d+\s+\S"), 4),
    (re.compile(r"^\d+\.\d+\.\d+(?!\.\d)\s+\S"), 3),
    (re.compile(r"^\d+\.\d+(?!\.\d)\s+\S"), 2),
    (re.compile(r"^\d+\.\s+\S"), 1),
    (re.compile(r"^[一二三四五六七八九十]+、\s*\S"), 2),
]

_HF_DIGITS_RE = re.compile(r"\d+")
_WHITESPACE_RE = re.compile(r"\s+")


@dataclass
class _PositionedLine:
    """Internal representation of a filtered line assigned to a band & column."""

    spans: list[RawSpan]
    bbox: BBox
    band_id: int = 0
    col_id: int = 0
    col_x0: float = 0.0
    col_x1: float = 0.0

    @property
    def text(self) -> str:
        return "".join(s.text for s in self.spans)


def _union_bboxes(bboxes: list[BBox]) -> Optional[BBox]:
    if not bboxes:
        return None
    return BBox(
        x0=min(b.x0 for b in bboxes),
        y0=min(b.y0 for b in bboxes),
        x1=max(b.x1 for b in bboxes),
        y1=max(b.y1 for b in bboxes),
    )


def _line_bbox(line: RawLine) -> Optional[BBox]:
    if line.bbox is not None:
        return line.bbox
    return _union_bboxes([s.bbox for s in line.spans])


def _is_cjk_or_cjk_punct(ch: str) -> bool:
    return bool(ch) and (is_cjk_char(ch) or ch in _CJK_PUNCT)


def _normalize_match_text(text: str) -> str:
    s = _HF_DIGITS_RE.sub("#", text.strip().lower())
    return _WHITESPACE_RE.sub(" ", s).strip()


def _matches_header_footer_line(line_text: str, norm_hf: str) -> bool:
    """Return True if a top/bottom band line matches a detected header/footer text.

    Allows exact normalized match (including numeric-only page numbers normalized
    to ``'#'``), and only permits substring matching when the shorter string
    contains at least 3 meaningful non-placeholder alphanumeric/CJK characters.
    """
    norm_line = _normalize_match_text(line_text)
    if not norm_line or not norm_hf:
        return False
    if norm_line == norm_hf:
        return True
    if norm_line in norm_hf or norm_hf in norm_line:
        shorter = norm_line if len(norm_line) <= len(norm_hf) else norm_hf
        meaningful_chars = sum(1 for ch in shorter if ch.isalnum())
        return meaningful_chars >= 3
    return False


def _dominant_font_size(spans: list[RawSpan]) -> float:
    weights: Counter[float] = Counter()
    for sp in spans:
        txt = sp.text.strip()
        if txt:
            bucket = round(sp.style.size * 2.0) / 2.0
            weights[bucket] += len(txt)
    if not weights:
        return spans[0].style.size if spans else 11.0
    return weights.most_common(1)[0][0]


def _bold_char_ratio(spans: list[RawSpan]) -> float:
    total = 0
    bold_chars = 0
    for sp in spans:
        n = len(sp.text.strip())
        total += n
        if sp.style.bold:
            bold_chars += n
    return (bold_chars / total) if total > 0 else 0.0


def _detect_list_marker(text: str) -> Optional[tuple[str, str, int]]:
    """Detect a leading bullet or numbered list marker.

    Returns ``(list_type, marker, prefix_char_length)`` or ``None``.
    """
    if not text or not text.strip():
        return None

    for pattern in (_BULLET_UNICODE_RE, _BULLET_ASCII_RE, _BULLET_UNICODE_TIGHT_RE):
        m = pattern.match(text)
        if m:
            marker = m.group(2)
            # Avoid matching horizontal rules like "---" or "***"
            rest = text[m.end() :].strip()
            if not rest or set(rest) <= set("-*–—_•"):
                continue
            return ("bullet", marker, m.end())

    for pattern in _NUMBERED_LIST_PATTERNS:
        m = pattern.match(text)
        if m:
            marker = m.group(2)
            rest = text[m.end() :].strip()
            if not rest:
                continue
            return ("number", marker, m.end())

    return None


def _match_heading_pattern(text: str) -> Optional[int]:
    """Return explicit heading level (1..4) if text matches a numbered heading pattern."""
    stripped = text.strip()
    if not stripped:
        return None
    for pattern, level in _HEADING_PATTERNS:
        if pattern.match(stripped):
            return level
    return None


def _strip_prefix_from_spans(spans: list[TextSpan], strip_len: int) -> list[TextSpan]:
    """Strip ``strip_len`` leading characters across spans while preserving styles."""
    if strip_len <= 0 or not spans:
        return spans

    total_len = sum(len(s.text) for s in spans)
    if strip_len >= total_len:
        return spans

    remaining = strip_len
    result: list[TextSpan] = []
    for sp in spans:
        if remaining <= 0:
            result.append(sp)
            continue
        if len(sp.text) <= remaining:
            remaining -= len(sp.text)
            continue
        new_text = sp.text[remaining:]
        remaining = 0
        if new_text:
            result.append(
                TextSpan(
                    text=new_text,
                    style=sp.style,
                    bbox=sp.bbox,
                    link_url=sp.link_url,
                )
            )

    # Also trim any stray leading spaces left on the first span
    while result and not result[0].text.strip():
        result.pop(0)
    if result:
        trimmed = result[0].text.lstrip()
        if trimmed != result[0].text:
            result[0] = TextSpan(
                text=trimmed,
                style=result[0].style,
                bbox=result[0].bbox,
                link_url=result[0].link_url,
            )

    return result if result else spans


def _consolidate_spans(spans: list[TextSpan]) -> list[TextSpan]:
    """Merge adjacent TextSpans that share identical FontStyle and link_url."""
    if len(spans) <= 1:
        return spans
    merged: list[TextSpan] = [spans[0]]
    for sp in spans[1:]:
        prev = merged[-1]
        if prev.style == sp.style and prev.link_url == sp.link_url:
            new_bbox = (
                _union_bboxes([prev.bbox, sp.bbox])
                if prev.bbox is not None and sp.bbox is not None
                else (prev.bbox or sp.bbox)
            )
            merged[-1] = TextSpan(
                text=prev.text + sp.text,
                style=prev.style,
                bbox=new_bbox,
                link_url=prev.link_url,
            )
        else:
            merged.append(sp)
    return merged


class LayoutAnalyzer:
    """Reconstructs reading order, paragraphs, headings, lists, and alignment from raw PDF pages."""

    def __init__(self, options: ConversionOptions) -> None:
        self.options = options

    @staticmethod
    def estimate_body_font_size(raw_pages: list[RawPageData]) -> float:
        """Compute character-weighted modal font size across pages (default 11.0pt)."""
        weights: Counter[float] = Counter()
        for page in raw_pages:
            for block in page.text_blocks:
                for line in block.lines:
                    for span in line.spans:
                        txt = span.text.strip()
                        if not txt:
                            continue
                        size = span.style.size if span.style.size > 0 else 11.0
                        bucket = round(size * 2.0) / 2.0
                        weights[bucket] += len(txt)
        if not weights:
            return 11.0
        return float(weights.most_common(1)[0][0])

    def analyze_page(
        self,
        raw_page: RawPageData,
        exclude_bboxes: Optional[list[BBox]] = None,
        header_text: Optional[str] = None,
        footer_text: Optional[str] = None,
        body_font_size: Optional[float] = None,
    ) -> list[ParagraphBlock]:
        """Analyze a raw PDF page and reconstruct ordered ``ParagraphBlock``s."""
        effective_body_size = (
            float(body_font_size)
            if body_font_size is not None and body_font_size > 0
            else self.estimate_body_font_size([raw_page])
        )

        # 1. Extract and filter raw lines
        filtered_lines = self._collect_and_filter_lines(
            raw_page=raw_page,
            exclude_bboxes=exclude_bboxes or [],
            header_text=header_text,
            footer_text=footer_text,
        )
        if not filtered_lines:
            return []

        # 2. Detect multi-column structure and order lines in reading order
        ordered_lines = self._sort_reading_order(filtered_lines, raw_page.width)

        # 3. Merge horizontal fragments that lie on the exact same baseline within a column
        ordered_lines = self._merge_same_baseline_lines(ordered_lines)

        # 4. Group lines into logical paragraphs
        para_groups = self._group_lines_into_paragraphs(
            ordered_lines, effective_body_size
        )

        # 5. Build ParagraphBlock instances with alignment, spacing, headings, and lists
        paragraphs: list[ParagraphBlock] = []
        prev_para_meta: Optional[tuple[int, int, BBox]] = None  # (band_id, col_id, bbox)

        for group in para_groups:
            block = self._build_paragraph_block(
                lines=group,
                body_font_size=effective_body_size,
                prev_para_meta=prev_para_meta,
            )
            if block is not None and block.text.strip():
                paragraphs.append(block)
                if block.bbox is not None:
                    prev_para_meta = (group[0].band_id, group[0].col_id, block.bbox)

        return paragraphs

    def _collect_and_filter_lines(
        self,
        raw_page: RawPageData,
        exclude_bboxes: list[BBox],
        header_text: Optional[str],
        footer_text: Optional[str],
    ) -> list[RawLine]:
        norm_header = _normalize_match_text(header_text) if header_text else ""
        norm_footer = _normalize_match_text(footer_text) if footer_text else ""
        page_h = raw_page.height if raw_page.height > 0 else 841.89
        top_band = page_h * 0.10
        bottom_band = page_h * 0.90

        result: list[RawLine] = []
        for block in raw_page.text_blocks:
            for line in block.lines:
                if not line.spans:
                    continue
                lb = _line_bbox(line)
                if lb is None:
                    continue

                # Skip lines overlapping excluded regions (e.g. tables)
                if exclude_bboxes:
                    if any(lb.overlap_ratio(ex) >= 0.5 for ex in exclude_bboxes):
                        continue
                    kept_spans = [
                        sp
                        for sp in line.spans
                        if not any(
                            sp.bbox.overlap_ratio(ex) >= 0.5 for ex in exclude_bboxes
                        )
                    ]
                else:
                    kept_spans = list(line.spans)

                if not kept_spans:
                    continue
                line_txt = "".join(s.text for s in kept_spans).strip()
                if not line_txt:
                    continue

                new_bbox = _union_bboxes([s.bbox for s in kept_spans]) or lb

                # Strip detected header/footer bands
                if norm_header and new_bbox.center_y <= top_band:
                    if _matches_header_footer_line(line_txt, norm_header):
                        continue

                if norm_footer and new_bbox.center_y >= bottom_band:
                    if _matches_header_footer_line(line_txt, norm_footer):
                        continue

                result.append(RawLine(spans=kept_spans, bbox=new_bbox))

        return result

    def _sort_reading_order(
        self, lines: list[RawLine], page_width: float
    ) -> list[_PositionedLine]:
        """Detect multi-column layouts via horizontal gap projection and return reading-ordered lines."""
        bboxes = [ln.bbox for ln in lines if ln.bbox is not None]
        if not bboxes:
            return []

        content_x0 = min(b.x0 for b in bboxes)
        content_x1 = max(b.x1 for b in bboxes)
        eff_page_w = page_width if page_width > 0 else max(content_x1 + 72.0, 595.28)
        single_x0 = (
            content_x0
            if content_x0 <= eff_page_w * 0.25
            else min(72.0, max(18.0, eff_page_w - content_x1))
        )
        single_x1 = max(content_x1, eff_page_w - single_x0)

        gutters = self._detect_column_gutters(lines, content_x0, content_x1, eff_page_w)
        if not gutters:
            sorted_lines = sorted(
                lines,
                key=lambda ln: (
                    round(ln.bbox.y0, 1) if ln.bbox else 0.0,
                    ln.bbox.x0 if ln.bbox else 0.0,
                ),
            )
            return [
                _PositionedLine(
                    spans=ln.spans,
                    bbox=ln.bbox,  # type: ignore[arg-type]
                    band_id=0,
                    col_id=0,
                    col_x0=single_x0,
                    col_x1=single_x1,
                )
                for ln in sorted_lines
                if ln.bbox is not None
            ]

        # Classify lines as full-width banners (crossing any gutter) vs column lines
        banners: list[RawLine] = []
        col_lines: list[RawLine] = []
        for ln in lines:
            assert ln.bbox is not None
            crosses_gutter = any(
                ln.bbox.x0 < g - 4.0 and ln.bbox.x1 > g + 4.0 for g in gutters
            )
            if crosses_gutter:
                banners.append(ln)
            else:
                col_lines.append(ln)

        banners.sort(key=lambda ln: (round(ln.bbox.y0, 1), ln.bbox.x0))  # type: ignore[union-attr]

        # Compute column x-bounds from column lines
        num_cols = len(gutters) + 1
        col_edges = [content_x0] + gutters + [content_x1]

        def _col_index(bbox: BBox) -> int:
            cx = bbox.center_x
            for i, g in enumerate(gutters):
                if cx < g:
                    return i
            return num_cols - 1

        # Compute refined tight x0/x1 per column
        col_x_mins = [float("inf")] * num_cols
        col_x_maxs = [float("-inf")] * num_cols
        for ln in col_lines:
            assert ln.bbox is not None
            ci = _col_index(ln.bbox)
            col_x_mins[ci] = min(col_x_mins[ci], ln.bbox.x0)
            col_x_maxs[ci] = max(col_x_maxs[ci], ln.bbox.x1)
        col_bounds: list[tuple[float, float]] = []
        for ci in range(num_cols):
            x0 = col_x_mins[ci] if col_x_mins[ci] < float("inf") else col_edges[ci]
            x1 = col_x_maxs[ci] if col_x_maxs[ci] > float("-inf") else col_edges[ci + 1]
            col_bounds.append((x0, x1))

        # Partition column lines into vertical bands separated by banners
        ordered: list[_PositionedLine] = []
        band_id = 0
        prev_banner_y1 = float("-inf")

        def _emit_band(band_lines: list[RawLine], current_band_id: int) -> None:
            if not band_lines:
                return
            buckets: list[list[RawLine]] = [[] for _ in range(num_cols)]
            for ln in band_lines:
                assert ln.bbox is not None
                buckets[_col_index(ln.bbox)].append(ln)
            for ci, bucket in enumerate(buckets):
                if not bucket:
                    continue
                bucket.sort(key=lambda ln: (round(ln.bbox.y0, 1), ln.bbox.x0))  # type: ignore[union-attr]
                cx0, cx1 = col_bounds[ci]
                for ln in bucket:
                    assert ln.bbox is not None
                    ordered.append(
                        _PositionedLine(
                            spans=ln.spans,
                            bbox=ln.bbox,
                            band_id=current_band_id,
                            col_id=ci,
                            col_x0=cx0,
                            col_x1=cx1,
                        )
                    )

        remaining_col_lines = list(col_lines)
        for banner in banners:
            assert banner.bbox is not None
            banner_mid_y = banner.bbox.center_y
            above = [
                ln
                for ln in remaining_col_lines
                if ln.bbox is not None
                and prev_banner_y1 <= ln.bbox.center_y < banner_mid_y
            ]
            if above:
                _emit_band(above, band_id)
                band_id += 1
            remaining_col_lines = [ln for ln in remaining_col_lines if ln not in above]

            # Emit the banner in its own full-width band
            ordered.append(
                _PositionedLine(
                    spans=banner.spans,
                    bbox=banner.bbox,
                    band_id=band_id,
                    col_id=0,
                    col_x0=single_x0,
                    col_x1=single_x1,
                )
            )
            band_id += 1
            prev_banner_y1 = banner_mid_y

        if remaining_col_lines:
            _emit_band(remaining_col_lines, band_id)

        return ordered

    def _detect_column_gutters(
        self,
        lines: list[RawLine],
        content_x0: float,
        content_x1: float,
        page_width: float,
    ) -> list[float]:
        """Return sorted gutter X-coordinates if a true multi-column layout is detected."""
        if not (math.isfinite(content_x0) and math.isfinite(content_x1)):
            return []
        content_width = content_x1 - content_x0
        if (
            len(lines) < 4
            or not math.isfinite(content_width)
            or content_width < 150.0
            or content_width > 5000.0
        ):
            return []

        # Consider narrow lines (< 56% of content width) so full-width banners don't hide gutters
        narrow_lines = [
            ln
            for ln in lines
            if ln.bbox is not None and ln.bbox.width < content_width * 0.56
        ]
        if len(narrow_lines) < 4:
            return []

        # Build 1D horizontal occupancy histogram at 1pt bins
        num_bins = max(1, int(round(content_width)) + 1)
        occupancy = [0] * num_bins
        for ln in narrow_lines:
            assert ln.bbox is not None
            start_bin = max(0, int(ln.bbox.x0 - content_x0))
            end_bin = min(num_bins - 1, int(ln.bbox.x1 - content_x0))
            for b in range(start_bin, end_bin + 1):
                occupancy[b] += 1

        # Allow near-zero occupancy (e.g. a single short centered title crossing the gutter)
        max_noise = 1 if len(narrow_lines) >= 12 else 0
        min_gutter_width = max(10.0, min(24.0, content_width * 0.025))
        interior_lo = int(content_width * 0.18)
        interior_hi = int(content_width * 0.82)

        candidate_gaps: list[tuple[int, int]] = []
        in_gap = False
        gap_start = 0
        for b in range(interior_lo, min(interior_hi, num_bins)):
            if occupancy[b] <= max_noise:
                if not in_gap:
                    in_gap = True
                    gap_start = b
            else:
                if in_gap:
                    if (b - gap_start) >= min_gutter_width:
                        candidate_gaps.append((gap_start, b))
                    in_gap = False
        if in_gap and (min(interior_hi, num_bins) - gap_start) >= min_gutter_width:
            candidate_gaps.append((gap_start, min(interior_hi, num_bins)))

        if not candidate_gaps:
            return []

        # Validate each candidate gutter: both sides must have >= 2 lines and vertical overlap
        valid_gutters: list[float] = []
        for g_start, g_end in candidate_gaps:
            g_center = content_x0 + (g_start + g_end) / 2.0
            left_lines = [
                ln for ln in narrow_lines if ln.bbox is not None and ln.bbox.x1 <= g_center + 2.0
            ]
            right_lines = [
                ln for ln in narrow_lines if ln.bbox is not None and ln.bbox.x0 >= g_center - 2.0
            ]
            if len(left_lines) < 2 or len(right_lines) < 2:
                continue

            left_y0 = min(ln.bbox.y0 for ln in left_lines)  # type: ignore[union-attr]
            left_y1 = max(ln.bbox.y1 for ln in left_lines)  # type: ignore[union-attr]
            right_y0 = min(ln.bbox.y0 for ln in right_lines)  # type: ignore[union-attr]
            right_y1 = max(ln.bbox.y1 for ln in right_lines)  # type: ignore[union-attr]

            overlap_y = max(0.0, min(left_y1, right_y1) - max(left_y0, right_y0))
            shorter_h = max(1.0, min(left_y1 - left_y0, right_y1 - right_y0))
            if overlap_y / shorter_h >= 0.25:
                valid_gutters.append(g_center)

        # Keep at most 3 gutters (up to 4 columns)
        valid_gutters.sort()
        return valid_gutters[:3]

    def _merge_same_baseline_lines(
        self, lines: list[_PositionedLine]
    ) -> list[_PositionedLine]:
        """Merge horizontally adjacent fragments on the same visual line within the same column."""
        if len(lines) <= 1:
            return lines

        merged: list[_PositionedLine] = [lines[0]]
        for curr in lines[1:]:
            prev = merged[-1]
            if (
                prev.band_id == curr.band_id
                and prev.col_id == curr.col_id
                and abs(prev.bbox.center_y - curr.bbox.center_y)
                <= max(3.0, min(prev.bbox.height, curr.bbox.height) * 0.45)
                and curr.bbox.x0 >= prev.bbox.x1 - 3.0
            ):
                # Merge curr into prev on the same line
                combined_spans = list(prev.spans)
                h_gap = curr.bbox.x0 - prev.bbox.x1
                dom_size = _dominant_font_size(prev.spans)
                if (
                    h_gap > max(1.5, dom_size * 0.18)
                    and combined_spans
                    and curr.spans
                    and not combined_spans[-1].text.endswith((" ", "\t"))
                    and not curr.spans[0].text.startswith((" ", "\t"))
                ):
                    last_ch = combined_spans[-1].text[-1]
                    first_ch = curr.spans[0].text[0]
                    if not (_is_cjk_or_cjk_punct(last_ch) and _is_cjk_or_cjk_punct(first_ch)):
                        combined_spans[-1] = RawSpan(
                            text=combined_spans[-1].text + " ",
                            bbox=combined_spans[-1].bbox,
                            style=combined_spans[-1].style,
                            link_url=combined_spans[-1].link_url,
                        )
                combined_spans.extend(curr.spans)
                new_bbox = _union_bboxes([prev.bbox, curr.bbox]) or prev.bbox
                merged[-1] = _PositionedLine(
                    spans=combined_spans,
                    bbox=new_bbox,
                    band_id=prev.band_id,
                    col_id=prev.col_id,
                    col_x0=prev.col_x0,
                    col_x1=prev.col_x1,
                )
            else:
                merged.append(curr)

        return merged

    def _estimate_line_alignment(self, line: _PositionedLine) -> Alignment:
        col_width = line.col_x1 - line.col_x0
        if col_width <= 20.0:
            return Alignment.LEFT
        left_gap = line.bbox.x0 - line.col_x0
        right_gap = line.col_x1 - line.bbox.x1
        if line.bbox.width < col_width * 0.88:
            if (
                left_gap >= 8.0
                and right_gap >= 8.0
                and abs(left_gap - right_gap) <= max(10.0, col_width * 0.06)
            ):
                return Alignment.CENTER
            if (
                left_gap >= max(24.0, col_width * 0.18)
                and abs(right_gap) <= max(10.0, col_width * 0.04)
            ):
                return Alignment.RIGHT
        return Alignment.LEFT

    def _looks_like_heading_line(
        self, line: _PositionedLine, body_font_size: float
    ) -> bool:
        if not self.options.detect_headings:
            return False
        text = line.text.strip()
        if not text or len(text) > 120:
            return False
        size = _dominant_font_size(line.spans)
        ratio = size / max(body_font_size, 6.0)
        bold_ratio = _bold_char_ratio(line.spans)
        if ratio >= 1.20:
            return True
        if ratio >= 1.10 and bold_ratio >= 0.80:
            return True
        if _match_heading_pattern(text) is not None and (
            bold_ratio >= 0.70 or ratio >= 1.08
        ):
            return True
        return False

    def _group_lines_into_paragraphs(
        self, lines: list[_PositionedLine], body_font_size: float
    ) -> list[list[_PositionedLine]]:
        if not lines:
            return []

        groups: list[list[_PositionedLine]] = [[lines[0]]]
        for curr in lines[1:]:
            prev_group = groups[-1]
            prev = prev_group[-1]

            if self._should_start_new_paragraph(prev_group, prev, curr, body_font_size):
                groups.append([curr])
            else:
                prev_group.append(curr)

        return groups

    def _should_start_new_paragraph(
        self,
        prev_group: list[_PositionedLine],
        prev: _PositionedLine,
        curr: _PositionedLine,
        body_font_size: float,
    ) -> bool:
        # 1. Column or band change always starts a new paragraph
        if curr.band_id != prev.band_id or curr.col_id != prev.col_id:
            return True

        prev_size = _dominant_font_size(prev.spans)
        curr_size = _dominant_font_size(curr.spans)

        # 2. Vertical gap threshold
        v_gap = curr.bbox.y0 - prev.bbox.y1
        ref_h = max(prev.bbox.height, curr.bbox.height, prev_size, 1.0)
        if v_gap > max(ref_h * 0.65, max(prev_size, curr_size) * 0.80):
            return True
        if v_gap < -ref_h * 0.5:
            return True

        # 3. Significant font size change
        if abs(curr_size - prev_size) > max(1.2, prev_size * 0.12):
            return True

        # 4. List boundary
        curr_text = curr.text
        if self.options.detect_lists and _detect_list_marker(curr_text) is not None:
            # Unless curr is actually a numbered heading of the exact same large heading style as prev
            if not (
                self._looks_like_heading_line(prev, body_font_size)
                and self._looks_like_heading_line(curr, body_font_size)
                and abs(curr_size - prev_size) <= 0.5
            ):
                return True

        # 5. Heading boundary
        prev_is_heading = self._looks_like_heading_line(prev, body_font_size)
        curr_is_heading = self._looks_like_heading_line(curr, body_font_size)
        if prev_is_heading != curr_is_heading:
            return True
        if prev_is_heading and curr_is_heading:
            # Allow multi-line headings ONLY if same font size, same bold weight, and curr doesn't start a new numbered heading
            if _match_heading_pattern(curr.text) is not None:
                return True
            if abs(_bold_char_ratio(prev.spans) - _bold_char_ratio(curr.spans)) > 0.35:
                return True

        # Bold standalone line followed by regular body text
        prev_bold = _bold_char_ratio(prev.spans)
        curr_bold = _bold_char_ratio(curr.spans)
        if (
            len(prev_group) == 1
            and prev_bold >= 0.85
            and curr_bold <= 0.20
            and len(prev.text.strip()) <= 80
        ):
            return True

        # 6. Alignment shift
        prev_align = self._estimate_line_alignment(prev)
        curr_align = self._estimate_line_alignment(curr)
        if prev_align != curr_align:
            # Allow a short last line of a centered block? No, centered lines have CENTER alignment.
            if prev_align in (Alignment.CENTER, Alignment.RIGHT) or curr_align in (
                Alignment.CENTER,
                Alignment.RIGHT,
            ):
                return True

        # 7. First-line indent of a new paragraph (e.g. 2-char CJK indent or English indent)
        # Skip when continuing a list item (wrapped list lines commonly use hanging indent)
        prev_is_list = (
            self.options.detect_lists and _detect_list_marker(prev_group[0].text) is not None
        )
        col_x0 = curr.col_x0
        col_width = max(1.0, curr.col_x1 - curr.col_x0)
        curr_indent = curr.bbox.x0 - col_x0
        prev_indent = prev.bbox.x0 - col_x0
        indent_thresh = max(10.0, curr_size * 0.9)
        if (
            not prev_is_list
            and curr_align == Alignment.LEFT
            and curr_indent >= indent_thresh
            and prev_indent <= max(6.0, prev_size * 0.4)
            and curr_indent - prev_indent >= indent_thresh * 0.75
        ):
            return True

        # 8. Previous line ended well before the right margin -> likely end of paragraph
        prev_right_gap = prev.col_x1 - prev.bbox.x1
        prev_stripped = prev.text.rstrip()
        if (
            prev_align == Alignment.LEFT
            and prev_right_gap > max(36.0, col_width * 0.22)
            and prev_stripped
            and prev_stripped[-1] in _TERMINAL_PUNCT
        ):
            return True

        # 9. Dedent after a list item back to left margin
        if self.options.detect_lists and _detect_list_marker(prev_group[0].text) is not None:
            first_x0 = prev_group[0].bbox.x0
            if curr.bbox.x0 < first_x0 - 8.0 and curr_indent <= 4.0:
                return True

        return False

    def _join_lines_into_spans(self, lines: list[_PositionedLine]) -> list[TextSpan]:
        """Join wrapped lines into styled TextSpans with de-hyphenation and smart CJK/Latin spacing."""
        result: list[TextSpan] = []

        for line_idx, line in enumerate(lines):
            line_spans = [
                TextSpan(
                    text=sp.text,
                    style=sp.style,
                    bbox=sp.bbox,
                    link_url=sp.link_url,
                )
                for sp in line.spans
                if sp.text
            ]
            if not line_spans:
                continue

            if line_idx > 0 and result:
                # Find last non-empty span in result and first non-empty span in line_spans
                prev_span = result[-1]
                next_span = line_spans[0]
                prev_txt = prev_span.text
                next_txt = next_span.text

                # De-hyphenation: Latin letter + '-' (or soft hyphen) followed by lowercase Latin letter
                if (
                    len(prev_txt) >= 2
                    and prev_txt[-1] in ("-", "\u00ad")
                    and prev_txt[-2].isascii()
                    and prev_txt[-2].isalpha()
                    and next_txt
                    and next_txt[0].isascii()
                    and next_txt[0].islower()
                ):
                    result[-1] = TextSpan(
                        text=prev_txt[:-1],
                        style=prev_span.style,
                        bbox=prev_span.bbox,
                        link_url=prev_span.link_url,
                    )
                else:
                    # Determine whether a space is needed between wrapped lines
                    prev_stripped = prev_txt.rstrip()
                    next_stripped = next_txt.lstrip()
                    already_spaced = prev_txt.endswith((" ", "\t")) or next_txt.startswith(
                        (" ", "\t")
                    )
                    if not already_spaced and prev_stripped and next_stripped:
                        last_ch = prev_stripped[-1]
                        first_ch = next_stripped[0]
                        if not (
                            _is_cjk_or_cjk_punct(last_ch)
                            or _is_cjk_or_cjk_punct(first_ch)
                        ):
                            result[-1] = TextSpan(
                                text=prev_txt + " ",
                                style=prev_span.style,
                                bbox=prev_span.bbox,
                                link_url=prev_span.link_url,
                            )

            result.extend(line_spans)

        # Strip leading/trailing whitespace on the paragraph ends
        while result and not result[0].text.strip():
            result.pop(0)
        while result and not result[-1].text.strip():
            result.pop()
        if result:
            first_trimmed = result[0].text.lstrip()
            if first_trimmed != result[0].text:
                result[0] = TextSpan(
                    text=first_trimmed,
                    style=result[0].style,
                    bbox=result[0].bbox,
                    link_url=result[0].link_url,
                )
            last_trimmed = result[-1].text.rstrip()
            if last_trimmed != result[-1].text:
                result[-1] = TextSpan(
                    text=last_trimmed,
                    style=result[-1].style,
                    bbox=result[-1].bbox,
                    link_url=result[-1].link_url,
                )

        return _consolidate_spans(result)

    def _detect_paragraph_alignment(self, lines: list[_PositionedLine]) -> Alignment:
        col_x0 = lines[0].col_x0
        col_x1 = lines[0].col_x1
        col_width = col_x1 - col_x0
        if col_width <= 20.0:
            return Alignment.LEFT

        left_gaps = [ln.bbox.x0 - col_x0 for ln in lines]
        right_gaps = [col_x1 - ln.bbox.x1 for ln in lines]
        avg_width = sum(ln.bbox.width for ln in lines) / len(lines)

        # CENTER check: all lines centered within column
        if avg_width < col_width * 0.90:
            centered_count = sum(
                1
                for lg, rg in zip(left_gaps, right_gaps)
                if lg >= 8.0
                and rg >= 8.0
                and abs(lg - rg) <= max(10.0, col_width * 0.06)
            )
            if centered_count == len(lines):
                return Alignment.CENTER

            # RIGHT check: all lines flush right with significant left gap
            right_count = sum(
                1
                for lg, rg in zip(left_gaps, right_gaps)
                if lg >= max(24.0, col_width * 0.15)
                and abs(rg) <= max(10.0, col_width * 0.04)
            )
            if right_count == len(lines):
                return Alignment.RIGHT

        # JUSTIFY check: multi-line paragraph where non-last lines reach both margins
        if len(lines) >= 2:
            non_last_ok = 0
            for idx in range(len(lines) - 1):
                lg = left_gaps[idx]
                rg = right_gaps[idx]
                max_lg = max(36.0, col_width * 0.12) if idx == 0 else max(8.0, col_width * 0.03)
                if lg <= max_lg and abs(rg) <= max(8.0, col_width * 0.03):
                    non_last_ok += 1
            if non_last_ok == len(lines) - 1:
                return Alignment.JUSTIFY

        return Alignment.LEFT

    def _detect_heading_level(
        self,
        lines: list[_PositionedLine],
        full_text: str,
        body_font_size: float,
        alignment: Alignment,
        space_before: float,
    ) -> Optional[int]:
        if not self.options.detect_headings:
            return None
        stripped = full_text.strip()
        if not stripped or len(stripped) > 160 or len(lines) > 4:
            return None

        all_raw_spans = [sp for ln in lines for sp in ln.spans]
        para_size = _dominant_font_size(all_raw_spans)
        bold_ratio = _bold_char_ratio(all_raw_spans)
        is_bold = bold_ratio >= 0.75
        ratio = para_size / max(body_font_size, 6.0)
        pattern_level = _match_heading_pattern(stripped)

        # Reject bullet lines from being headings unless much larger font
        list_info = _detect_list_marker(stripped)
        if list_info is not None and list_info[0] == "bullet" and ratio < 1.35:
            return None

        size_level: Optional[int] = None
        if ratio >= 1.75:
            size_level = 1
        elif ratio >= 1.40:
            size_level = 2
        elif ratio >= 1.20:
            size_level = 3
        elif ratio >= 1.10 and is_bold:
            size_level = 3

        # Combine explicit numbered heading pattern with font-size ratio / bold signal
        if pattern_level is not None:
            is_unambiguous_struct = (
                list_info is None
                and len(lines) == 1
                and len(stripped) <= 80
                and stripped[-1] not in _NON_HEADING_END_PUNCT
            )
            if size_level is not None or is_bold or ratio >= 1.08 or is_unambiguous_struct:
                return int(clamp(float(pattern_level), 1.0, 4.0))

        if size_level is not None:
            # Avoid marking a long sentence ending in a period as a heading unless clearly large
            if stripped[-1] in _NON_HEADING_END_PUNCT and ratio < 1.35 and len(stripped) > 60:
                return None
            return size_level

        # Bold short standalone heading at or slightly above body size
        if (
            is_bold
            and len(lines) <= 2
            and len(stripped) <= 75
            and stripped[-1] not in _NON_HEADING_END_PUNCT
            and not stripped.endswith((":", "："))
            and (ratio >= 1.05 or alignment == Alignment.CENTER or space_before >= 8.0)
        ):
            return 4

        return None

    def _build_paragraph_block(
        self,
        lines: list[_PositionedLine],
        body_font_size: float,
        prev_para_meta: Optional[tuple[int, int, BBox]],
    ) -> Optional[ParagraphBlock]:
        spans = self._join_lines_into_spans(lines)
        if not spans:
            return None

        para_bbox = _union_bboxes([ln.bbox for ln in lines])
        alignment = self._detect_paragraph_alignment(lines)

        # Compute spacing before paragraph
        space_before = 0.0
        if (
            prev_para_meta is not None
            and para_bbox is not None
            and prev_para_meta[0] == lines[0].band_id
            and prev_para_meta[1] == lines[0].col_id
        ):
            raw_gap = para_bbox.y0 - prev_para_meta[2].y1
            if raw_gap > 2.0:
                space_before = round(clamp(raw_gap, 0.0, 36.0), 2)

        # Compute line spacing for multi-line paragraphs
        all_raw_spans = [sp for ln in lines for sp in ln.spans]
        para_size = max(_dominant_font_size(all_raw_spans), 6.0)
        line_spacing: Optional[float] = None
        if len(lines) >= 2:
            steps = [
                lines[i].bbox.y0 - lines[i - 1].bbox.y0
                for i in range(1, len(lines))
                if lines[i].bbox.y0 > lines[i - 1].bbox.y0
            ]
            if steps:
                avg_step = sum(steps) / len(steps)
                line_spacing = round(clamp(avg_step / para_size, 1.0, 2.5), 2)

        full_text = "".join(s.text for s in spans)

        # Heading vs List detection (headings take precedence over numbered lists)
        heading_level = self._detect_heading_level(
            lines=lines,
            full_text=full_text,
            body_font_size=body_font_size,
            alignment=alignment,
            space_before=space_before,
        )

        list_type: Optional[str] = None
        list_level = 0
        list_marker: Optional[str] = None
        if heading_level is None and self.options.detect_lists:
            list_match = _detect_list_marker(full_text)
            if list_match is not None:
                list_type, list_marker, prefix_len = list_match
                indent_from_col = max(0.0, lines[0].bbox.x0 - lines[0].col_x0)
                list_level = min(4, int(indent_from_col // 18.0))
                spans = _strip_prefix_from_spans(spans, prefix_len)

        # Compute indents (only meaningful for left/justified paragraphs)
        col_x0 = lines[0].col_x0
        col_width = max(1.0, lines[0].col_x1 - lines[0].col_x0)
        left_indent = 0.0
        first_line_indent = 0.0
        if alignment in (Alignment.LEFT, Alignment.JUSTIFY) and heading_level is None:
            if list_type is not None:
                left_indent = round(clamp(max(0.0, lines[0].bbox.x0 - col_x0), 0.0, col_width * 0.4), 2)
            elif len(lines) >= 2:
                rest_min_x0 = min(ln.bbox.x0 for ln in lines[1:])
                raw_left = rest_min_x0 - col_x0
                if raw_left >= 4.0:
                    left_indent = round(clamp(raw_left, 0.0, col_width * 0.4), 2)
                raw_first = lines[0].bbox.x0 - rest_min_x0
                if raw_first >= 6.0:
                    first_line_indent = round(clamp(raw_first, 0.0, col_width * 0.25), 2)
            else:
                raw_indent = lines[0].bbox.x0 - col_x0
                if 10.0 <= raw_indent <= min(48.0, col_width * 0.20):
                    first_line_indent = round(raw_indent, 2)
                elif raw_indent > min(48.0, col_width * 0.20):
                    left_indent = round(clamp(raw_indent, 0.0, col_width * 0.4), 2)

        space_after = 6.0 if heading_level is not None else (2.0 if list_type else 4.0)

        return ParagraphBlock(
            spans=spans,
            bbox=para_bbox,
            alignment=alignment,
            space_before=space_before,
            space_after=space_after,
            line_spacing=line_spacing,
            first_line_indent=first_line_indent,
            left_indent=left_indent,
            heading_level=heading_level,
            list_type=list_type,
            list_level=list_level,
            list_marker=list_marker,
        )


# Module-level convenience alias
estimate_body_font_size = LayoutAnalyzer.estimate_body_font_size
