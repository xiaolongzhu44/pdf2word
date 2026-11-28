"""Watermark detection and removal for text spans, annotations, images, and scanned pages."""

from __future__ import annotations

import hashlib
import io
import logging
import math
import re
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Any, Optional

from ..models import (
    BBox,
    ConversionOptions,
    ImageBlock,
    RawLine,
    RawPageData,
    RawSpan,
    RawTextBlock,
)

logger = logging.getLogger(__name__)

__all__ = [
    "WatermarkProfile",
    "WatermarkRemover",
]

# Vertical band defining the page interior (excludes top/bottom 10% header/footer bands,
# safely outside the top/bottom 8% margin zones).
_INTERIOR_Y_MIN = 0.10
_INTERIOR_Y_MAX = 0.90

# Normalized coordinate tolerance (5% of page width/height) for cross-page repetition.
_POSITION_TOLERANCE = 0.05

# Rotation angle range (modulo 180 degrees) treated as rotated / diagonal watermark text.
_MIN_ROTATION_DEG = 10.0
_MAX_ROTATION_DEG = 170.0

# Opacity threshold below which text is treated as a semi-transparent watermark.
_MAX_WATERMARK_OPACITY = 0.65

# Faint light-gray text detection thresholds.
_FAINT_MIN_CHANNEL = 185
_FAINT_MAX_CHROMA_DELTA = 30
_FAINT_LARGE_FONT_PT = 22.0
_FAINT_CENTERED_FONT_PT = 16.0
_CENTER_X_TOLERANCE = 0.15

# Image watermark visual inspection thresholds.
_IMG_MAX_AVG_ALPHA = 140.0
_IMG_MIN_PALE_PAGE_AREA_RATIO = 0.25
_IMG_MIN_PALE_PIXEL_RATIO = 0.80
_IMG_PALE_LUMINANCE = 200.0
_IMG_PALE_MAX_SATURATION = 35
_IMG_MAX_DARK_OR_VIVID_RATIO = 0.02

# Annotation overlap threshold for localized watermark/stamp annotations.
_ANNOT_MIN_OVERLAP_RATIO = 0.30
_ANNOT_FULL_PAGE_RATIO = 0.70

# Max distinct xrefs hashed per dimension bucket during analyze_document.
_MAX_HASH_CANDIDATES_PER_BUCKET = 100

_WHITESPACE_RE = re.compile(r"\s+")

_BUILTIN_WATERMARK_KEYWORDS: tuple[str, ...] = (
    "confidential",
    "draft",
    "sample",
    "watermark",
    "internal use",
    "do not copy",
    "do not distribute",
    "for review only",
    "proprietary",
    "specimen",
    "机密",
    "绝密",
    "保密",
    "内部资料",
    "内部文件",
    "仅供参考",
    "严禁外传",
    "请勿外传",
    "禁止复制",
    "样稿",
    "样本",
    "水印",
    "草稿",
    "试读",
)


@dataclass
class WatermarkProfile:
    """Document-level watermark signatures discovered across multiple pages."""

    repeated_texts: set[str] = field(default_factory=set)
    repeated_image_hashes: set[str] = field(default_factory=set)
    repeated_image_xrefs: set[int] = field(default_factory=set)
    page_count: int = 0


def _normalize_text(text: str) -> str:
    """Collapse internal whitespace, strip ends, and lowercase text."""
    if not text:
        return ""
    return _WHITESPACE_RE.sub(" ", text.strip()).lower()


def _has_meaningful_text(norm_text: str) -> bool:
    """Return True if normalized text has >= 2 chars and at least one alphanumeric/CJK char."""
    return len(norm_text) >= 2 and any(ch.isalnum() for ch in norm_text)


def _get_span_rotation(span: RawSpan) -> float:
    """Safely read ``span.rotation`` in degrees, defaulting to ``0.0``."""
    raw = getattr(span, "rotation", 0.0)
    if raw is None:
        return 0.0
    try:
        val = float(raw)
        if math.isnan(val) or math.isinf(val):
            return 0.0
        return val
    except (TypeError, ValueError):
        return 0.0


def _is_rotated_angle(rotation_deg: float) -> bool:
    """Return True when ``abs(rotation) % 180`` falls inside ``[10.0, 170.0]`` degrees."""
    angle = abs(rotation_deg) % 180.0
    return _MIN_ROTATION_DEG <= angle <= _MAX_ROTATION_DEG


def _get_span_opacity(span: RawSpan) -> float:
    """Safely read ``span.opacity`` in ``[0.0, 1.0]``, defaulting to ``1.0``."""
    raw = getattr(span, "opacity", 1.0)
    if raw is None:
        return 1.0
    try:
        val = float(raw)
        if math.isnan(val) or math.isinf(val):
            return 1.0
        return val
    except (TypeError, ValueError):
        return 1.0


def _is_in_interior_band(bbox: Optional[BBox], page_height: float) -> bool:
    """Return True when the bbox vertical center sits within 10%-90% of page height."""
    if bbox is None or page_height <= 0.0:
        return False
    norm_cy = bbox.center_y / page_height
    return _INTERIOR_Y_MIN <= norm_cy <= _INTERIOR_Y_MAX


def _is_horizontally_centered(bbox: Optional[BBox], page_width: float) -> bool:
    """Return True when the bbox horizontal center lies near the horizontal page midpoint."""
    if bbox is None or page_width <= 0.0:
        return False
    return abs(bbox.center_x - page_width * 0.5) <= page_width * _CENTER_X_TOLERANCE


def _matches_builtin_watermark(norm_text: str) -> bool:
    """Return True if ``norm_text`` contains any built-in watermark keyword."""
    if not norm_text:
        return False
    return any(kw in norm_text for kw in _BUILTIN_WATERMARK_KEYWORDS)


def _page_dimensions(raw_page: RawPageData) -> tuple[float, float]:
    """Resolve page width and height, falling back to ``fitz_page.rect`` when needed."""
    page_w = float(raw_page.width or 0.0)
    page_h = float(raw_page.height or 0.0)
    if (page_w <= 0.0 or page_h <= 0.0) and raw_page.fitz_page is not None:
        rect = getattr(raw_page.fitz_page, "rect", None)
        if rect is not None:
            try:
                if page_w <= 0.0:
                    page_w = float(rect.width)
                if page_h <= 0.0:
                    page_h = float(rect.height)
            except (TypeError, ValueError, AttributeError):
                pass
    return page_w, page_h


def _rect_to_bbox(rect: Any) -> Optional[BBox]:
    """Convert a PyMuPDF Rect or 4-sequence into a normalized ``BBox``."""
    if rect is None:
        return None
    try:
        if hasattr(rect, "x0") and hasattr(rect, "y0"):
            x0, y0, x1, y1 = float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)
        elif len(rect) == 4:
            x0, y0, x1, y1 = float(rect[0]), float(rect[1]), float(rect[2]), float(rect[3])
        else:
            return None
    except (TypeError, ValueError, IndexError):
        return None
    if x1 < x0:
        x0, x1 = x1, x0
    if y1 < y0:
        y0, y1 = y1, y0
    if x1 <= x0 or y1 <= y0:
        return None
    return BBox(x0=x0, y0=y0, x1=x1, y1=y1)


def _union_bboxes(bboxes: list[BBox]) -> Optional[BBox]:
    """Return the minimal bounding box enclosing all given bounding boxes."""
    if not bboxes:
        return None
    return BBox(
        x0=min(b.x0 for b in bboxes),
        y0=min(b.y0 for b in bboxes),
        x1=max(b.x1 for b in bboxes),
        y1=max(b.y1 for b in bboxes),
    )


def _has_positional_cluster(
    occurrences: list[tuple[int, float, float]],
    min_pages: int,
    tolerance: float = _POSITION_TOLERANCE,
) -> bool:
    """Return True if ``occurrences`` contains >= ``min_pages`` distinct pages within ``tolerance``."""
    distinct_pages = {p for p, _, _ in occurrences}
    if len(distinct_pages) < min_pages:
        return False

    cell_size = max(tolerance, 1e-6)
    grid: dict[tuple[int, int], list[tuple[int, float, float]]] = defaultdict(list)
    for item in occurrences:
        _, nx, ny = item
        cell = (int(math.floor(nx / cell_size)), int(math.floor(ny / cell_size)))
        grid[cell].append(item)

    for (gx, gy), cell_items in grid.items():
        neighborhood: list[tuple[int, float, float]] = []
        for dx in (-1, 0, 1):
            for dy in (-1, 0, 1):
                nb = grid.get((gx + dx, gy + dy))
                if nb:
                    neighborhood.extend(nb)

        if len({p for p, _, _ in neighborhood}) < min_pages:
            continue

        # Deduplicate anchor positions within the cell to avoid redundant checks.
        seen_anchors: set[tuple[int, int]] = set()
        for _, ax, ay in cell_items:
            anchor_key = (round(ax * 200), round(ay * 200))
            if anchor_key in seen_anchors:
                continue
            seen_anchors.add(anchor_key)

            matched_pages = {
                p
                for p, nx, ny in neighborhood
                if abs(nx - ax) <= tolerance and abs(ny - ay) <= tolerance
            }
            if len(matched_pages) >= min_pages:
                return True

    return False


class WatermarkRemover:
    """High-precision detector and filter for text, annotation, image, and scanned watermarks."""

    def __init__(self, options: Optional[ConversionOptions] = None) -> None:
        self.options: ConversionOptions = options if options is not None else ConversionOptions()

    def _explicit_keywords(self) -> list[str]:
        """Return normalized non-empty user-configured watermark keywords."""
        raw_keywords = getattr(self.options, "watermark_keywords", None) or []
        keywords: list[str] = []
        for kw in raw_keywords:
            if not isinstance(kw, str):
                continue
            cleaned = _normalize_text(kw)
            if cleaned:
                keywords.append(cleaned)
        return keywords

    def analyze_document(self, raw_pages: list[RawPageData]) -> WatermarkProfile:
        """Analyze multi-page documents to discover repeated text and image watermarks."""
        page_count = len(raw_pages)
        profile = WatermarkProfile(page_count=page_count)
        if page_count < 2:
            return profile

        # Require >= 50% of pages and at least 2 distinct pages.
        min_pages = max(2, math.ceil(page_count * 0.5))

        text_occurrences: dict[str, list[tuple[int, float, float]]] = defaultdict(list)
        xref_pages: dict[int, set[int]] = defaultdict(set)
        dim_bucket_entries: dict[tuple[int, int], list[tuple[int, int, Any]]] = defaultdict(list)
        xref_docs: dict[int, Any] = {}

        for page_idx, raw_page in enumerate(raw_pages):
            page_w, page_h = _page_dimensions(raw_page)
            if page_w > 0.0 and page_h > 0.0:
                for block in raw_page.text_blocks:
                    for line in block.lines:
                        for span in line.spans:
                            norm = _normalize_text(span.text)
                            if not _has_meaningful_text(norm):
                                continue
                            if span.bbox is None:
                                continue
                            rotated = _is_rotated_angle(_get_span_rotation(span))
                            in_interior = _is_in_interior_band(span.bbox, page_h)
                            if not (in_interior or rotated):
                                continue
                            nx = span.bbox.center_x / page_w
                            ny = span.bbox.center_y / page_h
                            text_occurrences[norm].append((page_idx, nx, ny))

            fitz_page = raw_page.fitz_page
            if fitz_page is not None:
                doc = getattr(fitz_page, "parent", None)
                try:
                    image_entries = fitz_page.get_images(full=True) or []
                except Exception as exc:
                    logger.debug(
                        "Failed to list images during watermark analysis on page %s: %s",
                        raw_page.page_number,
                        exc,
                    )
                    image_entries = []

                page_seen_xrefs: set[int] = set()
                for entry in image_entries:
                    if not entry:
                        continue
                    try:
                        xref = int(entry[0])
                    except (TypeError, ValueError, IndexError):
                        continue
                    if xref <= 0 or xref in page_seen_xrefs:
                        continue
                    page_seen_xrefs.add(xref)
                    xref_pages[xref].add(page_idx)
                    if doc is not None and xref not in xref_docs:
                        xref_docs[xref] = doc

                    if doc is not None and len(entry) >= 4:
                        try:
                            img_w = int(entry[2] or 0)
                            img_h = int(entry[3] or 0)
                        except (TypeError, ValueError):
                            img_w, img_h = 0, 0
                        if img_w > 0 and img_h > 0:
                            dim_bucket_entries[(img_w, img_h)].append((page_idx, xref, doc))

        for norm_text, occs in text_occurrences.items():
            if _has_positional_cluster(occs, min_pages=min_pages):
                profile.repeated_texts.add(norm_text)

        for xref, pages_set in xref_pages.items():
            if len(pages_set) >= min_pages:
                profile.repeated_image_xrefs.add(xref)

        # Compute content hashes for repeated xrefs and multi-page same-dimension image candidates.
        hash_cache: dict[tuple[int, int], Optional[str]] = {}
        hash_pages: dict[str, set[int]] = defaultdict(set)

        def _hash_xref(doc_obj: Any, target_xref: int) -> Optional[str]:
            cache_key = (id(doc_obj), target_xref)
            if cache_key in hash_cache:
                return hash_cache[cache_key]
            digest: Optional[str] = None
            try:
                info = doc_obj.extract_image(target_xref)
                raw_img = info.get("image") if isinstance(info, dict) else None
                if raw_img:
                    digest = hashlib.md5(raw_img).hexdigest()
            except Exception:
                digest = None
            hash_cache[cache_key] = digest
            return digest

        for xref in profile.repeated_image_xrefs:
            doc_obj = xref_docs.get(xref)
            if doc_obj is None:
                continue
            digest = _hash_xref(doc_obj, xref)
            if digest is not None:
                profile.repeated_image_hashes.add(digest)

        for bucket_entries in dim_bucket_entries.values():
            bucket_pages = {p for p, _, _ in bucket_entries}
            if len(bucket_pages) < min_pages:
                continue
            unique_xrefs = {xref for _, xref, _ in bucket_entries}
            if len(unique_xrefs) > _MAX_HASH_CANDIDATES_PER_BUCKET:
                continue
            for page_idx, xref, doc_obj in bucket_entries:
                digest = _hash_xref(doc_obj, xref)
                if digest is not None:
                    hash_pages[digest].add(page_idx)

        for digest, pages_set in hash_pages.items():
            if len(pages_set) >= min_pages:
                profile.repeated_image_hashes.add(digest)

        return profile

    def is_watermark_span(
        self,
        span: RawSpan,
        page_width: float,
        page_height: float,
        profile: Optional[WatermarkProfile] = None,
    ) -> bool:
        """Return True if ``span`` matches any high-precision watermark heuristic."""
        text = getattr(span, "text", "") or ""
        if not text.strip():
            return False

        norm_text = _normalize_text(text)
        raw_lower = text.lower()

        # 1. Explicit user-configured keywords (case-insensitive substring match).
        explicit_keywords = self._explicit_keywords()
        if explicit_keywords:
            for kw in explicit_keywords:
                if kw in norm_text or kw in raw_lower:
                    return True

        # 2. Rotated / diagonal text (angle modulo 180 in [10, 170] degrees).
        rotation = _get_span_rotation(span)
        rotated = _is_rotated_angle(rotation)
        if rotated:
            return True

        # 3. Semi-transparent text (opacity < 0.65).
        opacity = _get_span_opacity(span)
        if opacity < _MAX_WATERMARK_OPACITY:
            return True

        # 4. Faint / low-contrast light-gray text combined with large/centered/keyword cues.
        style = getattr(span, "style", None)
        color = getattr(style, "color", None) if style is not None else None
        if color is not None:
            r = int(getattr(color, "r", 0))
            g = int(getattr(color, "g", 0))
            b = int(getattr(color, "b", 0))
            c_min = min(r, g, b)
            c_max = max(r, g, b)
            if c_min >= _FAINT_MIN_CHANNEL and (c_max - c_min) <= _FAINT_MAX_CHROMA_DELTA:
                font_size = float(getattr(style, "size", 11.0) or 11.0)
                if font_size >= _FAINT_LARGE_FONT_PT:
                    return True
                if (
                    font_size >= _FAINT_CENTERED_FONT_PT
                    and _is_in_interior_band(span.bbox, page_height)
                    and _is_horizontally_centered(span.bbox, page_width)
                ):
                    return True
                if _matches_builtin_watermark(norm_text):
                    return True

        # 5. Cross-page repeated interior (or rotated) text from document profile.
        if (
            profile is not None
            and profile.repeated_texts
            and norm_text in profile.repeated_texts
            and (_is_in_interior_band(span.bbox, page_height) or rotated)
        ):
            return True

        return False

    def _collect_watermark_annotations(
        self,
        fitz_page: Any,
        page_width: float,
        page_height: float,
    ) -> list[tuple[BBox, str, bool]]:
        """Inspect PyMuPDF annotations and return ``(bbox, normalized_text, is_full_page)``."""
        if fitz_page is None:
            return []

        annots_fn = getattr(fitz_page, "annots", None)
        if not callable(annots_fn):
            return []

        try:
            annots = annots_fn()
        except Exception as exc:
            logger.debug("Failed to read page annotations: %s", exc)
            return []

        if not annots:
            return []

        explicit_keywords = self._explicit_keywords()
        page_area = max(page_width * page_height, 1.0)
        results: list[tuple[BBox, str, bool]] = []

        for annot in annots:
            try:
                annot_type = getattr(annot, "type", None)
                type_name = ""
                if isinstance(annot_type, (tuple, list)) and len(annot_type) >= 2:
                    type_name = str(annot_type[1]).strip().lower()
                elif isinstance(annot_type, str):
                    type_name = annot_type.strip().lower()

                if type_name not in ("watermark", "stamp"):
                    continue

                info = getattr(annot, "info", None)
                text_parts: list[str] = []
                if isinstance(info, dict):
                    for key in ("content", "title", "subject", "name", "id"):
                        val = info.get(key)
                        if isinstance(val, str) and val.strip():
                            text_parts.append(val.strip())
                annot_text = _normalize_text(" ".join(text_parts))

                if type_name == "stamp":
                    has_explicit = any(kw in annot_text for kw in explicit_keywords)
                    has_builtin = _matches_builtin_watermark(annot_text)
                    if not (has_explicit or has_builtin):
                        continue

                bbox = _rect_to_bbox(getattr(annot, "rect", None))
                if bbox is None:
                    continue

                is_full_page = (
                    page_width > 0.0
                    and page_height > 0.0
                    and (bbox.area / page_area) >= _ANNOT_FULL_PAGE_RATIO
                )
                results.append((bbox, annot_text, is_full_page))
            except Exception:
                continue

        return results

    @staticmethod
    def _span_matches_watermark_annots(
        span: RawSpan,
        annots: list[tuple[BBox, str, bool]],
    ) -> bool:
        """Return True if ``span`` overlaps a localized watermark annotation or matches a full-page one."""
        if not annots or span.bbox is None:
            return False

        norm_span = _normalize_text(span.text)
        if not norm_span:
            return False
        for annot_bbox, annot_text, is_full_page in annots:
            if not (
                span.bbox.intersects(annot_bbox)
                or annot_bbox.contains(span.bbox, tolerance=2.0)
            ):
                continue

            overlap = span.bbox.overlap_ratio(annot_bbox)
            overlaps_enough = overlap >= _ANNOT_MIN_OVERLAP_RATIO or annot_bbox.contains(
                span.bbox, tolerance=2.0
            )
            if not overlaps_enough:
                continue

            if not is_full_page:
                return True

            # For full-page watermark annotations, require text agreement so body text is preserved.
            if annot_text and norm_span and (
                norm_span in annot_text or annot_text in norm_span
            ):
                return True

        return False

    def filter_raw_page(
        self,
        raw_page: RawPageData,
        profile: Optional[WatermarkProfile] = None,
    ) -> tuple[RawPageData, int]:
        """Remove watermark text spans from ``raw_page`` and return ``(new_page, removed_count)``."""
        if not getattr(self.options, "remove_watermarks", False):
            return raw_page, 0

        page_w, page_h = _page_dimensions(raw_page)
        watermark_annots = self._collect_watermark_annotations(
            raw_page.fitz_page, page_w, page_h
        )

        removed_count = 0
        new_blocks: list[RawTextBlock] = []

        for block in raw_page.text_blocks:
            new_lines: list[RawLine] = []
            for line in block.lines:
                new_spans: list[RawSpan] = []
                for span in line.spans:
                    is_wm = self.is_watermark_span(
                        span, page_w, page_h, profile=profile
                    ) or self._span_matches_watermark_annots(span, watermark_annots)
                    if is_wm:
                        removed_count += 1
                    else:
                        new_spans.append(span)

                if new_spans and "".join(s.text for s in new_spans).strip():
                    line_bbox = (
                        _union_bboxes([s.bbox for s in new_spans if s.bbox is not None])
                        or line.bbox
                    )
                    new_lines.append(RawLine(spans=new_spans, bbox=line_bbox))

            if new_lines:
                block_bbox = (
                    _union_bboxes([ln.bbox for ln in new_lines if ln.bbox is not None])
                    or block.bbox
                )
                new_blocks.append(RawTextBlock(lines=new_lines, bbox=block_bbox))

        filtered_page = RawPageData(
            page_number=raw_page.page_number,
            width=raw_page.width,
            height=raw_page.height,
            text_blocks=new_blocks,
            fitz_page=raw_page.fitz_page,
            pdfplumber_page=raw_page.pdfplumber_page,
            page_image_bytes=raw_page.page_image_bytes,
        )
        return filtered_page, removed_count

    def filter_images(
        self,
        images: list[ImageBlock],
        raw_page: RawPageData,
        profile: Optional[WatermarkProfile] = None,
    ) -> tuple[list[ImageBlock], int]:
        """Filter out watermark image blocks and return ``(kept_images, removed_count)``."""
        if not getattr(self.options, "remove_watermarks", False) or not getattr(
            self.options, "watermark_remove_images", True
        ):
            return images, 0

        if not images:
            return [], 0

        page_w, page_h = _page_dimensions(raw_page)
        page_area = page_w * page_h

        repeated_xrefs = profile.repeated_image_xrefs if profile is not None else set()
        repeated_hashes = set(profile.repeated_image_hashes) if profile is not None else set()

        # Lazily compute MD5 hashes once per image and link any image matched by xref
        # to its hash so duplicate placements without xref are also caught.
        computed_hashes: list[Optional[str]] = []
        for img in images:
            content_hash = getattr(img, "content_hash", None)
            if not content_hash and img.data:
                content_hash = hashlib.md5(img.data).hexdigest()
            computed_hashes.append(content_hash)

            xref = getattr(img, "xref", None)
            if xref is not None and xref in repeated_xrefs and content_hash:
                repeated_hashes.add(content_hash)

        kept: list[ImageBlock] = []
        removed_count = 0

        for img, content_hash in zip(images, computed_hashes):
            xref = getattr(img, "xref", None)
            if (xref is not None and xref in repeated_xrefs) or (
                content_hash is not None and content_hash in repeated_hashes
            ):
                removed_count += 1
                continue

            if self._is_visual_watermark_image(img, page_area):
                removed_count += 1
                continue

            kept.append(img)

        return kept, removed_count

    @staticmethod
    def _is_visual_watermark_image(img: ImageBlock, page_area: float) -> bool:
        """Inspect image pixels with Pillow to detect semi-transparent or pale watermark overlays."""
        if not img.data:
            return False

        try:
            from PIL import Image
        except ImportError:
            return False

        try:
            pil_img = Image.open(io.BytesIO(img.data))
            pil_img.load()
        except Exception:
            return False

        sample = pil_img.copy()
        sample.thumbnail((128, 128))

        has_alpha = sample.mode in ("RGBA", "LA") or (
            sample.mode == "P" and "transparency" in sample.info
        )

        # Heuristic A: Semi-transparent overlay (average alpha < 140 on non-transparent pixels).
        if has_alpha:
            try:
                rgba = sample.convert("RGBA")
                alpha_vals = list(rgba.getchannel("A").getdata())
                non_zero = [a for a in alpha_vals if a > 0]
                if not non_zero:
                    return True
                avg_alpha = sum(non_zero) / len(non_zero)
                if avg_alpha < _IMG_MAX_AVG_ALPHA:
                    return True
            except Exception:
                pass

        # Heuristic B: Very pale low-contrast image covering > 25% of page area.
        img_area = 0.0
        if img.bbox is not None and img.bbox.area > 0.0:
            img_area = img.bbox.area
        elif img.width > 0.0 and img.height > 0.0:
            img_area = float(img.width) * float(img.height)

        area_ratio = (img_area / page_area) if page_area > 0.0 else 0.0
        if area_ratio <= _IMG_MIN_PALE_PAGE_AREA_RATIO:
            return False

        try:
            if has_alpha:
                rgba = sample.convert("RGBA")
                bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                rgb = Image.alpha_composite(bg, rgba).convert("RGB")
            else:
                rgb = sample.convert("RGB")

            pixels = list(rgb.getdata())
            total_px = len(pixels)
            if total_px == 0:
                return False

            pale_count = 0
            dark_or_vivid_count = 0
            for r, g, b in pixels:
                lum = 0.299 * r + 0.587 * g + 0.114 * b
                delta = max(r, g, b) - min(r, g, b)
                if lum > _IMG_PALE_LUMINANCE and delta <= _IMG_PALE_MAX_SATURATION:
                    pale_count += 1
                elif lum < 150.0 or delta > 60:
                    dark_or_vivid_count += 1

            pale_ratio = pale_count / total_px
            dark_or_vivid_ratio = dark_or_vivid_count / total_px
            if (
                pale_ratio > _IMG_MIN_PALE_PIXEL_RATIO
                and dark_or_vivid_ratio < _IMG_MAX_DARK_OR_VIVID_RATIO
            ):
                return True
        except Exception:
            return False

        return False

    def clean_page_image_for_ocr(self, image_bytes: bytes) -> bytes:
        """Suppress faint gray / pale colored watermarks on scanned page images before OCR.

        Converts to RGB and pushes bright low-contrast / pale-tinted pixels to pure white
        ``(255, 255, 255)`` while preserving crisp dark text. Returns PNG bytes, or returns
        ``image_bytes`` unchanged if Pillow is unavailable or decoding fails.
        """
        if not image_bytes:
            return image_bytes

        try:
            from PIL import Image, ImageChops
        except ImportError:
            return image_bytes

        try:
            pil_img = Image.open(io.BytesIO(image_bytes))
            if pil_img.mode in ("RGBA", "LA") or (
                pil_img.mode == "P" and "transparency" in pil_img.info
            ):
                rgba = pil_img.convert("RGBA")
                bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                rgb = Image.alpha_composite(bg, rgba).convert("RGB")
            else:
                rgb = pil_img.convert("RGB")

            r_band, g_band, b_band = rgb.split()
            min_band = ImageChops.darker(ImageChops.darker(r_band, g_band), b_band)
            lum_band = rgb.convert("L")

            # Condition 1: r > 180 and g > 180 and b > 180  <=>  min(r, g, b) > 180
            bright_mask = min_band.point(lambda v: 255 if v > 180 else 0)

            # Condition 2: luminance > 205 and min(r, g, b) > 165
            pale_lum_mask = lum_band.point(lambda v: 255 if v > 205 else 0)
            pale_min_mask = min_band.point(lambda v: 255 if v > 165 else 0)
            pale_tint_mask = ImageChops.darker(pale_lum_mask, pale_min_mask)

            combined_mask = ImageChops.lighter(bright_mask, pale_tint_mask)
            white_bg = Image.new("RGB", rgb.size, (255, 255, 255))
            cleaned = Image.composite(white_bg, rgb, combined_mask)

            out = io.BytesIO()
            cleaned.save(out, format="PNG")
            return out.getvalue()
        except Exception as exc:
            logger.debug("Failed to clean scanned page image for OCR: %s", exc)
            return image_bytes
