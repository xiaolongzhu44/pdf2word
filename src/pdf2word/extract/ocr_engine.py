"""Optical Character Recognition (OCR) engine with multi-backend lazy probing."""

from __future__ import annotations

import importlib
import io
import logging
import re
from dataclasses import dataclass
from typing import Any, Optional

from pdf2word.exceptions import OcrUnavailableError, RenderError
from pdf2word.extract.media_extractor import render_page_as_image
from pdf2word.models import (
    Alignment,
    BBox,
    Color,
    ConversionOptions,
    FontStyle,
    OcrMode,
    ParagraphBlock,
    RawPageData,
    TextSpan,
)
from pdf2word.utils import clamp, contains_cjk, is_cjk_char

logger = logging.getLogger(__name__)

# Thresholds for OcrMode.AUTO detection.
_AUTO_OCR_MAX_TEXT_CHARS = 15
_AUTO_OCR_MIN_IMAGE_COVERAGE = 0.35

_SENTENCE_ENDINGS = (".", "!", "?", ":", "。", "！", "？", "：")

_OCR_INSTALL_HINT = (
    "No OCR backend is installed or usable. Please install one of the optional OCR backends:\n"
    "  - pip install rapidocr-onnxruntime  (Recommended / 推荐，轻量且开箱支持中英文)\n"
    "  - pip install pytesseract           (Requires Tesseract OCR binary / 需额外安装 Tesseract)\n"
    "  - pip install easyocr               (Deep-learning OCR / 深度学习多语言识别)\n"
    "未检测到可用的 OCR 引擎，请安装上述任一可选依赖后重试。"
)

_EASYOCR_LANG_MAP: dict[str, str] = {
    "chi_sim": "ch_sim",
    "ch_sim": "ch_sim",
    "zh": "ch_sim",
    "zh-cn": "ch_sim",
    "zh_cn": "ch_sim",
    "chs": "ch_sim",
    "chi_tra": "ch_tra",
    "ch_tra": "ch_tra",
    "zh-tw": "ch_tra",
    "zh_tw": "ch_tra",
    "cht": "ch_tra",
    "eng": "en",
    "en": "en",
    "jpn": "ja",
    "ja": "ja",
    "kor": "ko",
    "ko": "ko",
    "fra": "fr",
    "fre": "fr",
    "fr": "fr",
    "deu": "de",
    "ger": "de",
    "de": "de",
    "spa": "es",
    "es": "es",
    "rus": "ru",
    "ru": "ru",
    "ara": "ar",
    "ar": "ar",
}

_TESSERACT_LANG_MAP: dict[str, str] = {
    "ch_sim": "chi_sim",
    "zh": "chi_sim",
    "zh-cn": "chi_sim",
    "zh_cn": "chi_sim",
    "chs": "chi_sim",
    "ch_tra": "chi_tra",
    "zh-tw": "chi_tra",
    "zh_tw": "chi_tra",
    "cht": "chi_tra",
    "en": "eng",
    "ja": "jpn",
    "ko": "kor",
    "fr": "fra",
    "de": "deu",
    "es": "spa",
    "ru": "rus",
    "ar": "ara",
}


@dataclass
class _OcrLine:
    """Intermediate OCR detection normalized to PDF point coordinates."""

    text: str
    bbox: BBox
    confidence: float = 1.0


def _split_lang_tokens(lang_spec: str) -> list[str]:
    """Split a language specifier such as ``'chi_sim+eng'`` into normalized tokens."""
    if not lang_spec:
        return []
    return [tok.strip().lower() for tok in re.split(r"[+,;\s]+", lang_spec) if tok.strip()]


def _map_lang_for_easyocr(lang_spec: str) -> list[str]:
    """Map Tesseract-style or generic language codes to EasyOCR language codes."""
    tokens = _split_lang_tokens(lang_spec)
    mapped: list[str] = []
    for tok in tokens:
        code = _EASYOCR_LANG_MAP.get(tok, tok)
        if code not in mapped:
            mapped.append(code)
    return mapped or ["ch_sim", "en"]


def _map_lang_for_tesseract(lang_spec: str) -> str:
    """Normalize a language specifier for Tesseract (e.g. ``'chi_sim+eng'``)."""
    tokens = _split_lang_tokens(lang_spec)
    mapped: list[str] = []
    for tok in tokens:
        code = _TESSERACT_LANG_MAP.get(tok, tok)
        if code not in mapped:
            mapped.append(code)
    return "+".join(mapped) if mapped else "chi_sim+eng"


def _smart_join_fragments(parts: list[str]) -> str:
    """Join inline text fragments without adding stray spaces between CJK characters."""
    cleaned = [p.strip() for p in parts if p and p.strip()]
    if not cleaned:
        return ""
    out = cleaned[0]
    for nxt in cleaned[1:]:
        prev_ch = out[-1]
        next_ch = nxt[0]
        if is_cjk_char(prev_ch) and is_cjk_char(next_ch):
            out += nxt
        elif prev_ch in "（([{\u201c\u2018" or next_ch in "）)]}.,;:!?，。；：！？、":
            out += nxt
        else:
            out += " " + nxt
    return out


def _smart_join_lines(lines: list[str]) -> str:
    """Join wrapped paragraph lines with Latin de-hyphenation and CJK-aware spacing."""
    cleaned = [ln.strip() for ln in lines if ln and ln.strip()]
    if not cleaned:
        return ""
    out = cleaned[0]
    for nxt in cleaned[1:]:
        if (
            len(out) >= 2
            and out.endswith("-")
            and out[-2].isascii()
            and out[-2].isalpha()
            and nxt[0].isascii()
            and nxt[0].isalpha()
        ):
            out = out[:-1] + nxt
        elif is_cjk_char(out[-1]) and is_cjk_char(nxt[0]):
            out += nxt
        elif nxt[0] in "，。；：！？、）)]}":
            out += nxt
        else:
            out += " " + nxt
    return out


def _compute_rects_union_area(rects: list[tuple[float, float, float, float]]) -> float:
    """Compute exact union area of axis-aligned rectangles via vertical sweep line."""
    if not rects:
        return 0.0

    xs = sorted({x for r in rects for x in (r[0], r[2])})
    total_area = 0.0

    for i in range(len(xs) - 1):
        x_left, x_right = xs[i], xs[i + 1]
        dx = x_right - x_left
        if dx <= 0:
            continue

        # Gather active Y-intervals covering [x_left, x_right].
        intervals = [
            (r[1], r[3]) for r in rects if r[0] <= x_left and r[2] >= x_right and r[3] > r[1]
        ]
        if not intervals:
            continue

        intervals.sort()
        merged_y = 0.0
        cur_start, cur_end = intervals[0]
        for start, end in intervals[1:]:
            if start <= cur_end:
                if end > cur_end:
                    cur_end = end
            else:
                merged_y += cur_end - cur_start
                cur_start, cur_end = start, end
        merged_y += cur_end - cur_start
        total_area += dx * merged_y

    return total_area


class OcrEngine:
    """OCR runner that detects scanned pages and converts OCR output to ``ParagraphBlock``s."""

    def __init__(self, options: Optional[ConversionOptions] = None) -> None:
        self.options = options or ConversionOptions()
        self._backend: Optional[str] = None
        self._backend_probed: bool = False
        self._rapidocr_engine: Any = None
        self._easyocr_readers: dict[tuple[str, ...], Any] = {}

    def available_backend(self) -> Optional[str]:
        """Lazily probe optional OCR backends in priority order and return the first usable one.

        Probe order: ``"rapidocr"`` -> ``"pytesseract"`` -> ``"easyocr"`` -> ``None``.
        """
        if self._backend_probed:
            return self._backend

        self._backend_probed = True

        # 1. rapidocr_onnxruntime
        if self._probe_rapidocr():
            self._backend = "rapidocr"
            return self._backend

        # 2. pytesseract + Pillow + usable tesseract binary
        if self._probe_pytesseract():
            self._backend = "pytesseract"
            return self._backend

        # 3. easyocr
        if self._probe_easyocr():
            self._backend = "easyocr"
            return self._backend

        self._backend = None
        return None

    def is_available(self) -> bool:
        """Return ``True`` if any supported OCR backend is installed and usable."""
        return self.available_backend() is not None

    def needs_ocr(self, raw_page: RawPageData) -> bool:
        """Decide whether ``raw_page`` should be processed with OCR."""
        mode = self.options.ocr_mode
        if mode == OcrMode.NEVER or str(mode).lower() == OcrMode.NEVER.value:
            return False
        if mode == OcrMode.ALWAYS or str(mode).lower() == OcrMode.ALWAYS.value:
            return True

        # OcrMode.AUTO
        non_ws_chars = sum(
            sum(1 for ch in block.text if not ch.isspace())
            for block in raw_page.text_blocks
        )
        if non_ws_chars >= _AUTO_OCR_MAX_TEXT_CHARS:
            return False

        # Trigger 1: Caller supplied a pre-rendered page image with no extracted text blocks.
        if raw_page.page_image_bytes and not raw_page.text_blocks:
            return True

        # Trigger 2: Embedded images cover > 35% of the page area.
        if raw_page.fitz_page is not None:
            coverage = self._compute_image_coverage(raw_page)
            if coverage > _AUTO_OCR_MIN_IMAGE_COVERAGE:
                return True

        return False

    def ocr_page(self, raw_page: RawPageData) -> list[ParagraphBlock]:
        """Run OCR on ``raw_page`` and return top-to-bottom sorted ``ParagraphBlock``s.

        Raises
        ------
        OcrUnavailableError
            When no optional OCR backend is available.
        RenderError
            When neither ``fitz_page`` nor ``page_image_bytes`` is available to render.
        """
        backend = self.available_backend()
        if backend is None:
            raise OcrUnavailableError(_OCR_INSTALL_HINT)

        dpi = max(72, int(self.options.ocr_dpi or 200))
        if raw_page.page_image_bytes:
            image_bytes = raw_page.page_image_bytes
        elif raw_page.fitz_page is not None:
            image_bytes = render_page_as_image(raw_page.fitz_page, dpi=dpi)
        else:
            raise RenderError(
                "Cannot perform OCR: raw_page has neither fitz_page nor page_image_bytes."
            )

        if self.options.remove_watermarks and self.options.watermark_clean_scanned:
            from pdf2word.extract.watermark_remover import WatermarkRemover

            image_bytes = WatermarkRemover(self.options).clean_page_image_for_ocr(image_bytes)

        scale = 72.0 / float(dpi)

        if backend == "rapidocr":
            raw_lines = self._run_rapidocr(image_bytes, scale)
        elif backend == "pytesseract":
            raw_lines = self._run_pytesseract(image_bytes, scale)
        elif backend == "easyocr":
            raw_lines = self._run_easyocr(image_bytes, scale)
        else:
            raise OcrUnavailableError(_OCR_INSTALL_HINT)

        if not raw_lines:
            return []

        page_w = raw_page.width
        if page_w <= 0 and raw_page.fitz_page is not None and hasattr(raw_page.fitz_page, "rect"):
            page_w = float(raw_page.fitz_page.rect.width)
        if page_w <= 0:
            page_w = max((ln.bbox.x1 for ln in raw_lines), default=595.28)

        merged_lines = self._merge_same_row_lines(raw_lines)
        paragraphs = self._group_lines_into_paragraphs(merged_lines, page_width=page_w)
        paragraphs.sort(
            key=lambda p: (
                p.bbox.y0 if p.bbox else 0.0,
                p.bbox.x0 if p.bbox else 0.0,
            )
        )
        return paragraphs

    # ------------------------------------------------------------------
    # Backend probing
    # ------------------------------------------------------------------

    @staticmethod
    def _probe_rapidocr() -> bool:
        try:
            mod = importlib.import_module("rapidocr_onnxruntime")
            return hasattr(mod, "RapidOCR")
        except Exception:
            return False

    @staticmethod
    def _probe_pytesseract() -> bool:
        try:
            pytesseract = importlib.import_module("pytesseract")
            importlib.import_module("PIL.Image")
            if hasattr(pytesseract, "get_tesseract_version"):
                pytesseract.get_tesseract_version()
            return True
        except Exception:
            return False

    @staticmethod
    def _probe_easyocr() -> bool:
        try:
            mod = importlib.import_module("easyocr")
            return hasattr(mod, "Reader")
        except Exception:
            return False

    # ------------------------------------------------------------------
    # Page image coverage helper for AUTO mode
    # ------------------------------------------------------------------

    @staticmethod
    def _compute_image_coverage(raw_page: RawPageData) -> float:
        """Compute fraction of page area covered by embedded images."""
        fitz_page = raw_page.fitz_page
        if fitz_page is None:
            return 0.0

        page_w = raw_page.width
        page_h = raw_page.height
        if (page_w <= 0 or page_h <= 0) and hasattr(fitz_page, "rect"):
            page_w = float(fitz_page.rect.width)
            page_h = float(fitz_page.rect.height)
        page_area = page_w * page_h
        if page_area <= 0:
            return 0.0

        try:
            entries = fitz_page.get_images(full=True)
        except Exception:
            return 0.0

        if not entries:
            return 0.0

        clamped_rects: list[tuple[float, float, float, float]] = []
        seen_xrefs: set[int] = set()

        for entry in entries:
            if not entry:
                continue
            xref = int(entry[0])
            if xref <= 0 or xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)
            try:
                rects = fitz_page.get_image_rects(xref)
            except Exception:
                continue
            for r in rects or []:
                try:
                    x0 = clamp(float(r.x0), 0.0, page_w)
                    y0 = clamp(float(r.y0), 0.0, page_h)
                    x1 = clamp(float(r.x1), 0.0, page_w)
                    y1 = clamp(float(r.y1), 0.0, page_h)
                    if x1 > x0 and y1 > y0:
                        clamped_rects.append((x0, y0, x1, y1))
                except Exception:
                    continue

        if not clamped_rects:
            return 0.0

        covered_area = _compute_rects_union_area(clamped_rects)
        return covered_area / page_area

    # ------------------------------------------------------------------
    # Backend execution
    # ------------------------------------------------------------------

    def _run_rapidocr(self, image_bytes: bytes, scale: float) -> list[_OcrLine]:
        """Run RapidOCR and convert quadrilateral boxes to PDF point ``_OcrLine``s."""
        mod = importlib.import_module("rapidocr_onnxruntime")
        if self._rapidocr_engine is None:
            self._rapidocr_engine = mod.RapidOCR()

        # RapidOCR handles raw PNG bytes directly; fall back to PIL/ndarray if needed.
        try:
            output = self._rapidocr_engine(image_bytes)
        except TypeError:
            from PIL import Image

            pil_img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
            output = self._rapidocr_engine(pil_img)

        result = output[0] if isinstance(output, tuple) else output
        if not result:
            return []

        lines: list[_OcrLine] = []
        for item in result:
            if not item or len(item) < 2:
                continue
            box = item[0]
            text = str(item[1]).strip()
            score = float(item[2]) if len(item) > 2 and item[2] is not None else 1.0
            if not text:
                continue
            bbox = self._quad_to_bbox(box, scale)
            if bbox is not None:
                lines.append(_OcrLine(text=text, bbox=bbox, confidence=score))
        return lines

    def _run_pytesseract(self, image_bytes: bytes, scale: float) -> list[_OcrLine]:
        """Run Tesseract via pytesseract and aggregate word boxes into line ``_OcrLine``s."""
        from PIL import Image

        pytesseract = importlib.import_module("pytesseract")
        pil_img = Image.open(io.BytesIO(image_bytes))
        if pil_img.mode not in ("RGB", "L"):
            pil_img = pil_img.convert("RGB")

        tess_lang = _map_lang_for_tesseract(self.options.ocr_lang)
        output_type = getattr(getattr(pytesseract, "Output", None), "DICT", "dict")
        data = pytesseract.image_to_data(
            pil_img,
            lang=tess_lang,
            output_type=output_type,
        )
        if not isinstance(data, dict) or not data.get("text"):
            return []

        grouped: dict[tuple[int, int, int], list[tuple[str, float, float, float, float, float]]] = {}
        texts = data.get("text", [])
        lefts = data.get("left", [])
        tops = data.get("top", [])
        widths = data.get("width", [])
        heights = data.get("height", [])
        confs = data.get("conf", [])
        block_nums = data.get("block_num", [0] * len(texts))
        par_nums = data.get("par_num", [0] * len(texts))
        line_nums = data.get("line_num", [0] * len(texts))

        for i, raw_text in enumerate(texts):
            word = str(raw_text).strip()
            if not word:
                continue
            try:
                conf_val = float(confs[i]) if i < len(confs) else 100.0
            except (TypeError, ValueError):
                conf_val = 0.0
            if conf_val < 0:
                continue

            x0 = float(lefts[i]) * scale
            y0 = float(tops[i]) * scale
            x1 = (float(lefts[i]) + float(widths[i])) * scale
            y1 = (float(tops[i]) + float(heights[i])) * scale
            if x1 <= x0 or y1 <= y0:
                continue

            key = (
                int(block_nums[i]) if i < len(block_nums) else 0,
                int(par_nums[i]) if i < len(par_nums) else 0,
                int(line_nums[i]) if i < len(line_nums) else 0,
            )
            grouped.setdefault(key, []).append((word, x0, y0, x1, y1, conf_val / 100.0))

        lines: list[_OcrLine] = []
        for words in grouped.values():
            words.sort(key=lambda w: w[1])
            line_text = _smart_join_fragments([w[0] for w in words])
            if not line_text:
                continue
            bbox = BBox(
                x0=min(w[1] for w in words),
                y0=min(w[2] for w in words),
                x1=max(w[3] for w in words),
                y1=max(w[4] for w in words),
            )
            avg_conf = sum(w[5] for w in words) / len(words)
            lines.append(_OcrLine(text=line_text, bbox=bbox, confidence=avg_conf))

        return lines

    def _run_easyocr(self, image_bytes: bytes, scale: float) -> list[_OcrLine]:
        """Run EasyOCR and convert polygon boxes to PDF point ``_OcrLine``s."""
        easyocr = importlib.import_module("easyocr")
        langs = _map_lang_for_easyocr(self.options.ocr_lang)
        lang_key = tuple(langs)
        reader = self._easyocr_readers.get(lang_key)
        if reader is None:
            reader = easyocr.Reader(langs, gpu=False)
            self._easyocr_readers[lang_key] = reader

        result = reader.readtext(image_bytes)
        if not result:
            return []

        lines: list[_OcrLine] = []
        for item in result:
            if not item or len(item) < 2:
                continue
            box = item[0]
            text = str(item[1]).strip()
            score = float(item[2]) if len(item) > 2 and item[2] is not None else 1.0
            if not text:
                continue
            bbox = self._quad_to_bbox(box, scale)
            if bbox is not None:
                lines.append(_OcrLine(text=text, bbox=bbox, confidence=score))
        return lines

    @staticmethod
    def _quad_to_bbox(box: Any, scale: float) -> Optional[BBox]:
        """Convert a 4-point polygon ``[[x, y], ...]`` or 4-tuple into a scaled ``BBox``."""
        try:
            if len(box) == 4 and not isinstance(box[0], (int, float)):
                xs = [float(pt[0]) * scale for pt in box]
                ys = [float(pt[1]) * scale for pt in box]
                x0, x1 = min(xs), max(xs)
                y0, y1 = min(ys), max(ys)
            else:
                x0 = float(box[0]) * scale
                y0 = float(box[1]) * scale
                x1 = float(box[2]) * scale
                y1 = float(box[3]) * scale
        except Exception:
            return None

        if x1 <= x0 or y1 <= y0:
            return None
        return BBox(x0=x0, y0=y0, x1=x1, y1=y1)

    # ------------------------------------------------------------------
    # Line merging & paragraph reconstruction
    # ------------------------------------------------------------------

    @staticmethod
    def _merge_same_row_lines(lines: list[_OcrLine]) -> list[_OcrLine]:
        """Merge OCR boxes sitting on the same visual horizontal line."""
        if not lines:
            return []

        sorted_lines = sorted(lines, key=lambda ln: (ln.bbox.y0, ln.bbox.x0))
        rows: list[list[_OcrLine]] = []

        for ln in sorted_lines:
            placed = False
            for row in rows:
                ref = row[-1]
                min_h = max(min(ref.bbox.height, ln.bbox.height), 1.0)
                v_overlap = min(ref.bbox.y1, ln.bbox.y1) - max(ref.bbox.y0, ln.bbox.y0)
                same_band = (v_overlap / min_h) >= 0.45 or abs(
                    ref.bbox.center_y - ln.bbox.center_y
                ) <= 0.4 * min_h
                h_gap = max(ln.bbox.x0 - ref.bbox.x1, ref.bbox.x0 - ln.bbox.x1)
                if same_band and h_gap <= max(min_h * 4.0, 60.0):
                    row.append(ln)
                    placed = True
                    break
            if not placed:
                rows.append([ln])

        merged: list[_OcrLine] = []
        for row in rows:
            row.sort(key=lambda ln: ln.bbox.x0)
            text = _smart_join_fragments([ln.text for ln in row])
            if not text:
                continue
            bbox = BBox(
                x0=min(ln.bbox.x0 for ln in row),
                y0=min(ln.bbox.y0 for ln in row),
                x1=max(ln.bbox.x1 for ln in row),
                y1=max(ln.bbox.y1 for ln in row),
            )
            avg_conf = sum(ln.confidence for ln in row) / len(row)
            merged.append(_OcrLine(text=text, bbox=bbox, confidence=avg_conf))

        merged.sort(key=lambda ln: (ln.bbox.y0, ln.bbox.x0))
        return merged

    def _group_lines_into_paragraphs(
        self,
        lines: list[_OcrLine],
        page_width: float,
    ) -> list[ParagraphBlock]:
        """Group sorted visual OCR lines into ``ParagraphBlock`` objects."""
        if not lines:
            return []

        groups: list[list[_OcrLine]] = [[lines[0]]]

        for curr in lines[1:]:
            prev_group = groups[-1]
            prev = prev_group[-1]

            prev_h = max(prev.bbox.height, 6.0)
            curr_h = max(curr.bbox.height, 6.0)
            avg_h = 0.5 * (prev_h + curr_h)
            v_gap = curr.bbox.y0 - prev.bbox.y1

            height_ratio = curr_h / prev_h
            group_left = min(ln.bbox.x0 for ln in prev_group)
            group_right = max(ln.bbox.x1 for ln in prev_group)
            group_width = max(group_right - group_left, 1.0)

            starts_new_para = False

            # 1. Significant vertical whitespace between lines.
            if v_gap > avg_h * 0.75 or v_gap < -avg_h * 0.5:
                starts_new_para = True

            # 2. Noticeable font-size jump (e.g. heading vs body text).
            if height_ratio > 1.35 or height_ratio < 0.74:
                starts_new_para = True

            # 3. Clear first-line indent or large horizontal jump.
            if (curr.bbox.x0 - group_left) > avg_h * 1.6:
                starts_new_para = True
            if abs(curr.bbox.x0 - prev.bbox.x0) > page_width * 0.25:
                starts_new_para = True

            # 4. Previous line ended short with terminal punctuation.
            ref_width = max(group_width, curr.bbox.width)
            if (
                prev.text.rstrip().endswith(_SENTENCE_ENDINGS)
                and prev.bbox.width < ref_width * 0.78
            ):
                starts_new_para = True

            if starts_new_para:
                groups.append([curr])
            else:
                prev_group.append(curr)

        paragraphs: list[ParagraphBlock] = []
        for group in groups:
            para = self._build_paragraph_block(group, page_width=page_width)
            if para is not None:
                paragraphs.append(para)
        return paragraphs

    def _build_paragraph_block(
        self,
        group: list[_OcrLine],
        page_width: float,
    ) -> Optional[ParagraphBlock]:
        """Convert a grouped list of ``_OcrLine``s into a styled ``ParagraphBlock``."""
        joined_text = _smart_join_lines([ln.text for ln in group])
        if not joined_text:
            return None

        para_bbox = BBox(
            x0=min(ln.bbox.x0 for ln in group),
            y0=min(ln.bbox.y0 for ln in group),
            x1=max(ln.bbox.x1 for ln in group),
            y1=max(ln.bbox.y1 for ln in group),
        )

        # Estimate font size from character-weighted median/mean line height in PDF points.
        total_chars = sum(max(len(ln.text), 1) for ln in group)
        weighted_h = (
            sum(ln.bbox.height * max(len(ln.text), 1) for ln in group) / max(total_chars, 1)
        )
        has_cjk = contains_cjk(joined_text)
        height_factor = 0.85 if has_cjk else 0.78
        est_font_size = round(clamp(weighted_h * height_factor, 6.0, 72.0), 1)

        font_name = (
            self.options.default_cjk_font if has_cjk else self.options.default_latin_font
        )
        alignment = self._estimate_alignment(para_bbox, page_width)

        style = FontStyle(
            name=font_name,
            size=est_font_size,
            color=Color(0, 0, 0),
        )
        span = TextSpan(text=joined_text, style=style, bbox=para_bbox)
        return ParagraphBlock(
            spans=[span],
            bbox=para_bbox,
            alignment=alignment,
            space_before=0.0,
            space_after=4.0,
        )

    @staticmethod
    def _estimate_alignment(bbox: BBox, page_width: float) -> Alignment:
        """Estimate horizontal alignment from paragraph bounding box relative to page width."""
        if page_width <= 0:
            return Alignment.LEFT

        width_ratio = bbox.width / page_width
        page_center = page_width * 0.5
        left_margin = bbox.x0
        right_margin = max(0.0, page_width - bbox.x1)

        if width_ratio < 0.75:
            if abs(bbox.center_x - page_center) <= page_width * 0.06 and left_margin > page_width * 0.12:
                return Alignment.CENTER
            if right_margin < page_width * 0.15 and left_margin > page_width * 0.35:
                return Alignment.RIGHT

        return Alignment.LEFT
