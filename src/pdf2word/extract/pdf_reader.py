"""PDF document reader supporting PyMuPDF (primary) with pdfplumber/pypdf fallbacks."""

from __future__ import annotations

from collections import Counter
import math
from pathlib import Path
import re
from typing import Any, Optional

from ..exceptions import EncryptedPdfError, InvalidPdfError, Pdf2WordError
from ..models import (
    BBox,
    Color,
    DocumentMetadata,
    FontStyle,
    RawLine,
    RawPageData,
    RawSpan,
    RawTextBlock,
)
from ..utils import clamp

# PyMuPDF span flag bitmasks
_FITZ_FLAG_SUPERSCRIPT = 1 << 0
_FITZ_FLAG_ITALIC = 1 << 1
_FITZ_FLAG_BOLD = 1 << 4

_SUBSET_PREFIX_RE = re.compile(r"^[A-Z]{6}\+")
_BOLD_FONT_RE = re.compile(
    r"(?:bold|heavy|black|demi|semibold|extrabold|ultrabold|medium"
    r"|(?<![a-z])bd(?![a-z])|(?:^|[-_])cmbx\d*)",
    re.IGNORECASE,
)
_ITALIC_FONT_RE = re.compile(
    r"(?:italic|oblique|slant|(?<![a-z])(?:it|ital)(?![a-z])|(?:^|[-_])cm(?:ti|sl)\d*)",
    re.IGNORECASE,
)

# Header/footer normalization patterns
_HF_PAGE_OF_RE = re.compile(
    r"\b(?:page|p\.?)\s*\d+(?:\s*(?:of|/)\s*\d+)?\b", re.IGNORECASE
)
_HF_CJK_PAGE_RE = re.compile(r"第\s*\d+\s*页(?:\s*[/／共]\s*\d+\s*页?)?")
_HF_FRACTION_RE = re.compile(r"\b\d+\s*/\s*\d+\b")
_HF_DIGITS_RE = re.compile(r"\d+")
_HF_ROMAN_ONLY_RE = re.compile(r"^[-–—\s]*[ivxlcdm]+[-–—\s]*$", re.IGNORECASE)
_WHITESPACE_RE = re.compile(r"\s+")


def _clean_font_name(raw_name: Optional[str]) -> str:
    """Strip PDF subset prefix (e.g. ``ABCDEE+``) and clean control chars."""
    if not raw_name:
        return "Calibri"
    cleaned = _SUBSET_PREFIX_RE.sub("", str(raw_name).strip())
    cleaned = cleaned.replace("\x00", "").strip()
    return cleaned or "Calibri"


def _detect_bold_italic(font_name: str, flags: int = 0) -> tuple[bool, bool]:
    """Infer bold and italic weights from PyMuPDF flags and cleaned font name."""
    is_bold = bool(flags & _FITZ_FLAG_BOLD) or bool(_BOLD_FONT_RE.search(font_name))
    is_italic = bool(flags & _FITZ_FLAG_ITALIC) or bool(_ITALIC_FONT_RE.search(font_name))
    return is_bold, is_italic


def _union_bboxes(bboxes: list[BBox]) -> Optional[BBox]:
    """Return the minimal bounding box enclosing all given bboxes."""
    if not bboxes:
        return None
    return BBox(
        x0=min(b.x0 for b in bboxes),
        y0=min(b.y0 for b in bboxes),
        x1=max(b.x1 for b in bboxes),
        y1=max(b.y1 for b in bboxes),
    )


def _rect_to_bbox(rect: Any) -> Optional[BBox]:
    """Convert a PyMuPDF Rect or 4-sequence into a normalized finite BBox."""
    if rect is None:
        return None
    try:
        if hasattr(rect, "x0") and hasattr(rect, "y0"):
            x0, y0, x1, y1 = (
                float(rect.x0),
                float(rect.y0),
                float(rect.x1),
                float(rect.y1),
            )
        elif len(rect) == 4:
            x0, y0, x1, y1 = (
                float(rect[0]),
                float(rect[1]),
                float(rect[2]),
                float(rect[3]),
            )
        else:
            return None
    except (TypeError, ValueError, IndexError):
        return None
    if not (
        math.isfinite(x0)
        and math.isfinite(y0)
        and math.isfinite(x1)
        and math.isfinite(y1)
    ):
        return None
    if x1 < x0:
        x0, x1 = x1, x0
    if y1 < y0:
        y0, y1 = y1, y0
    return BBox(x0, y0, x1, y1)


def _color_from_pdfplumber(raw_color: Any) -> Color:
    """Convert a pdfplumber ``non_stroking_color`` value into a ``Color``."""
    if raw_color is None:
        return Color(0, 0, 0)
    if isinstance(raw_color, (int, float)):
        gray = float(raw_color)
        return Color.from_rgb_float(gray, gray, gray)
    if isinstance(raw_color, (tuple, list)):
        if len(raw_color) == 1:
            g = float(raw_color[0])
            return Color.from_rgb_float(g, g, g)
        if len(raw_color) == 3:
            return Color.from_rgb_float(
                float(raw_color[0]), float(raw_color[1]), float(raw_color[2])
            )
        if len(raw_color) == 4:
            c, m, y, k = (float(v) for v in raw_color)
            r = (1.0 - c) * (1.0 - k)
            g = (1.0 - m) * (1.0 - k)
            b = (1.0 - y) * (1.0 - k)
            return Color.from_rgb_float(r, g, b)
    return Color(0, 0, 0)


def _decode_meta_value(value: Any) -> str:
    """Safely normalize a metadata value to a stripped string."""
    if value is None:
        return ""
    if isinstance(value, bytes):
        for enc in ("utf-8", "utf-16", "latin-1"):
            try:
                return value.decode(enc).strip()
            except UnicodeDecodeError:
                continue
        return value.decode("utf-8", errors="replace").strip()
    return str(value).strip()


def _normalize_hf_text(text: str) -> str:
    """Normalize a header/footer candidate string by masking page numbers and digits."""
    s = text.strip().lower()
    if not s:
        return ""
    s = _HF_CJK_PAGE_RE.sub("#", s)
    s = _HF_PAGE_OF_RE.sub("#", s)
    s = _HF_FRACTION_RE.sub("#", s)
    s = _HF_DIGITS_RE.sub("#", s)
    if _HF_ROMAN_ONLY_RE.match(s):
        s = "#"
    s = _WHITESPACE_RE.sub(" ", s).strip()
    return s


def _extract_rotation_degrees(
    span_dict: dict[str, Any], line_dict: dict[str, Any]
) -> float:
    """Compute text rotation angle in degrees in ``[-180.0, 180.0]`` from a PyMuPDF ``dir`` vector."""
    direction = span_dict.get("dir")
    if direction is None:
        direction = line_dict.get("dir")
    if direction is None:
        return 0.0
    try:
        dx, dy = float(direction[0]), float(direction[1])
    except (TypeError, ValueError, IndexError):
        return 0.0
    if not (math.isfinite(dx) and math.isfinite(dy)) or (dx == 0.0 and dy == 0.0):
        return 0.0
    angle = math.degrees(math.atan2(dy, dx))
    while angle > 180.0:
        angle -= 360.0
    while angle < -180.0:
        angle += 360.0
    angle = round(angle, 2)
    return 0.0 if angle == 0.0 else angle


def _extract_span_opacity(
    span_dict: dict[str, Any], line_dict: dict[str, Any]
) -> float:
    """Extract normalized span opacity in ``[0.0, 1.0]`` (defaulting to ``1.0``)."""
    for container in (span_dict, line_dict):
        for key in ("opacity", "fill_opacity", "alpha"):
            raw = container.get(key)
            if raw is None or isinstance(raw, bool):
                continue
            try:
                val = float(raw)
            except (TypeError, ValueError):
                continue
            if not math.isfinite(val):
                continue
            if val > 1.0:
                val = val / 255.0
            return round(clamp(val, 0.0, 1.0), 4)
    return 1.0


def _match_link_url(span_bbox: BBox, links: list[tuple[BBox, str]]) -> Optional[str]:
    """Match a text span bbox to the best overlapping URI hyperlink on the page."""
    if not links:
        return None
    best_url: Optional[str] = None
    best_score = 0.0
    cx = span_bbox.center_x
    cy = span_bbox.center_y
    for link_bbox, uri in links:
        if not span_bbox.intersects(link_bbox) and not link_bbox.contains(
            span_bbox, tolerance=2.0
        ):
            continue
        ratio = span_bbox.overlap_ratio(link_bbox)
        center_inside = (
            link_bbox.x0 - 2.0 <= cx <= link_bbox.x1 + 2.0
            and link_bbox.y0 - 2.0 <= cy <= link_bbox.y1 + 2.0
        )
        if ratio >= 0.30 or link_bbox.contains(span_bbox, tolerance=2.0) or center_inside:
            score = max(ratio, 0.5 if center_inside else 0.0)
            if score > best_score:
                best_score = score
                best_url = uri
    return best_url


class PdfDocumentReader:
    """Reads PDF structure, metadata, and raw positioned text spans.

    Uses PyMuPDF (``fitz``) as the primary backend with graceful fallback to
    ``pdfplumber`` or ``pypdf`` when ``fitz`` is unavailable.
    """

    def __init__(self, path: str | Path, password: Optional[str] = None) -> None:
        self._path = Path(path)
        self._password = password
        self._backend: str = ""
        self._fitz_doc: Any = None
        self._plumber_doc: Any = None
        self._pypdf_reader: Any = None
        self._lazy_plumber_doc: Any = None
        self._closed: bool = False

        self._validate_file()
        self._open_document()

    def _validate_file(self) -> None:
        if not self._path.exists():
            raise InvalidPdfError(f"PDF file does not exist: {self._path}")
        if not self._path.is_file():
            raise InvalidPdfError(f"Path is not a regular file: {self._path}")
        try:
            stat = self._path.stat()
        except OSError as exc:
            raise InvalidPdfError(f"Cannot access PDF file {self._path}: {exc}") from exc
        if stat.st_size == 0:
            raise InvalidPdfError(f"PDF file is empty: {self._path}")
        try:
            with self._path.open("rb") as fh:
                head = fh.read(1024)
        except OSError as exc:
            raise InvalidPdfError(f"PDF file is not readable {self._path}: {exc}") from exc
        if b"%PDF-" not in head:
            raise InvalidPdfError(
                f"File does not appear to be a valid PDF (missing %PDF- header): {self._path}"
            )

    def _open_document(self) -> None:
        # 1. Try PyMuPDF (fitz) as primary backend
        try:
            import fitz  # type: ignore[import-untyped]
        except ImportError:
            fitz = None

        if fitz is not None:
            self._open_with_fitz(fitz)
            return

        # 2. Fallback to pdfplumber
        try:
            import pdfplumber  # type: ignore[import-untyped]
        except ImportError:
            pdfplumber = None

        if pdfplumber is not None:
            self._open_with_pdfplumber(pdfplumber)
            return

        # 3. Fallback to pypdf / PyPDF2
        pypdf_mod = None
        try:
            import pypdf  # type: ignore[import-untyped]

            pypdf_mod = pypdf
        except ImportError:
            try:
                import PyPDF2  # type: ignore[import-untyped]

                pypdf_mod = PyPDF2
            except ImportError:
                pypdf_mod = None

        if pypdf_mod is not None:
            self._open_with_pypdf(pypdf_mod)
            return

        raise Pdf2WordError(
            "No PDF reader backend is installed. Install PyMuPDF (`pip install PyMuPDF`), "
            "pdfplumber, or pypdf."
        )

    def _open_with_fitz(self, fitz: Any) -> None:
        try:
            doc = fitz.open(str(self._path), filetype="pdf")
        except Exception as exc:
            raise InvalidPdfError(
                f"Failed to open PDF with PyMuPDF ({self._path}): {exc}"
            ) from exc

        try:
            if not getattr(doc, "is_pdf", True):
                doc.close()
                raise InvalidPdfError(f"File is not a valid PDF document: {self._path}")

            if getattr(doc, "needs_pass", False):
                if self._password is None:
                    doc.close()
                    raise EncryptedPdfError(
                        f"PDF is encrypted and requires a password: {self._path}"
                    )
                auth_result = doc.authenticate(self._password)
                if not auth_result:
                    doc.close()
                    raise EncryptedPdfError(
                        f"Incorrect password for encrypted PDF: {self._path}"
                    )
            elif getattr(doc, "is_encrypted", False) and self._password:
                doc.authenticate(self._password)
        except (InvalidPdfError, EncryptedPdfError):
            raise
        except Exception as exc:
            try:
                doc.close()
            except Exception:
                pass
            raise InvalidPdfError(f"Corrupted or unreadable PDF ({self._path}): {exc}") from exc

        self._fitz_doc = doc
        self._backend = "fitz"

    def _open_with_pdfplumber(self, pdfplumber: Any) -> None:
        try:
            doc = pdfplumber.open(str(self._path), password=self._password or "")
        except Exception as exc:
            exc_name = type(exc).__name__.lower()
            exc_msg = str(exc).lower()
            if "password" in exc_name or "encrypt" in exc_name or "password" in exc_msg:
                raise EncryptedPdfError(
                    f"PDF is encrypted and password is missing or incorrect: {self._path}"
                ) from exc
            raise InvalidPdfError(
                f"Failed to open PDF with pdfplumber ({self._path}): {exc}"
            ) from exc

        self._plumber_doc = doc
        self._backend = "pdfplumber"

    def _open_with_pypdf(self, pypdf_mod: Any) -> None:
        try:
            reader = pypdf_mod.PdfReader(str(self._path))
        except Exception as exc:
            raise InvalidPdfError(
                f"Failed to open PDF with pypdf ({self._path}): {exc}"
            ) from exc

        if getattr(reader, "is_encrypted", False):
            try:
                decrypted = reader.decrypt(self._password or "")
            except Exception as exc:
                raise EncryptedPdfError(
                    f"Failed to decrypt encrypted PDF ({self._path}): {exc}"
                ) from exc
            if not decrypted:
                raise EncryptedPdfError(
                    f"PDF is encrypted and password is missing or incorrect: {self._path}"
                )

        self._pypdf_reader = reader
        self._backend = "pypdf"

    def _ensure_open(self) -> None:
        if self._closed:
            raise Pdf2WordError("PdfDocumentReader has already been closed.")

    def __enter__(self) -> PdfDocumentReader:
        self._ensure_open()
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()

    def close(self) -> None:
        """Close underlying PDF file handles cleanly."""
        if self._closed:
            return
        self._closed = True
        for doc in (self._fitz_doc, self._plumber_doc, self._lazy_plumber_doc):
            if doc is not None:
                try:
                    doc.close()
                except Exception:
                    pass
        if self._pypdf_reader is not None:
            try:
                close_fn = getattr(self._pypdf_reader, "close", None)
                if callable(close_fn):
                    close_fn()
                else:
                    stream = getattr(self._pypdf_reader, "stream", None)
                    if stream is not None and callable(getattr(stream, "close", None)):
                        stream.close()
            except Exception:
                pass
        self._fitz_doc = None
        self._plumber_doc = None
        self._lazy_plumber_doc = None
        self._pypdf_reader = None

    @property
    def backend(self) -> str:
        """Active PDF parsing backend name (``'fitz'``, ``'pdfplumber'``, or ``'pypdf'``)."""
        return self._backend

    @property
    def page_count(self) -> int:
        """Total number of pages in the PDF document."""
        self._ensure_open()
        if self._backend == "fitz":
            return len(self._fitz_doc)
        if self._backend == "pdfplumber":
            return len(self._plumber_doc.pages)
        if self._backend == "pypdf":
            return len(self._pypdf_reader.pages)
        return 0

    @property
    def metadata(self) -> DocumentMetadata:
        """Document metadata extracted from the PDF info dictionary."""
        self._ensure_open()
        count = self.page_count
        if self._backend == "fitz":
            meta = self._fitz_doc.metadata or {}
            return DocumentMetadata(
                title=_decode_meta_value(meta.get("title")),
                author=_decode_meta_value(meta.get("author")),
                subject=_decode_meta_value(meta.get("subject")),
                creator=_decode_meta_value(meta.get("creator")),
                page_count=count,
            )
        if self._backend == "pdfplumber":
            meta = self._plumber_doc.metadata or {}
            return DocumentMetadata(
                title=_decode_meta_value(meta.get("Title") or meta.get("title")),
                author=_decode_meta_value(meta.get("Author") or meta.get("author")),
                subject=_decode_meta_value(meta.get("Subject") or meta.get("subject")),
                creator=_decode_meta_value(meta.get("Creator") or meta.get("creator")),
                page_count=count,
            )
        if self._backend == "pypdf":
            meta = getattr(self._pypdf_reader, "metadata", None) or {}
            return DocumentMetadata(
                title=_decode_meta_value(meta.get("/Title")),
                author=_decode_meta_value(meta.get("/Author")),
                subject=_decode_meta_value(meta.get("/Subject")),
                creator=_decode_meta_value(meta.get("/Creator")),
                page_count=count,
            )
        return DocumentMetadata(page_count=count)

    def get_pdfplumber_page(self, index: int) -> Any:
        """Lazily open pdfplumber if installed and return the page at ``index``."""
        self._ensure_open()
        if self._plumber_doc is not None:
            return self._plumber_doc.pages[index]
        if self._lazy_plumber_doc is None:
            try:
                import pdfplumber  # type: ignore[import-untyped]

                self._lazy_plumber_doc = pdfplumber.open(
                    str(self._path), password=self._password or ""
                )
            except Exception:
                return None
        if 0 <= index < len(self._lazy_plumber_doc.pages):
            return self._lazy_plumber_doc.pages[index]
        return None

    def extract_page_raw(self, index: int) -> RawPageData:
        """Extract raw positioned text blocks, lines, spans, styles, and links for page ``index`` (0-based)."""
        self._ensure_open()
        total = self.page_count
        if index < 0 or index >= total:
            raise IndexError(f"Page index {index} out of range (0..{max(0, total - 1)})")

        if self._backend == "fitz":
            return self._extract_page_fitz(index)
        if self._backend == "pdfplumber":
            return self._extract_page_pdfplumber(index)
        return self._extract_page_pypdf(index)

    def _extract_page_fitz(self, index: int) -> RawPageData:
        page = self._fitz_doc[index]
        rect = page.rect
        raw_w = float(rect.width) if rect is not None else 0.0
        raw_h = float(rect.height) if rect is not None else 0.0
        width = raw_w if math.isfinite(raw_w) and raw_w > 0.0 else 595.28
        height = raw_h if math.isfinite(raw_h) and raw_h > 0.0 else 841.89

        # Collect URI links
        links: list[tuple[BBox, str]] = []
        try:
            raw_links = page.get_links() or []
        except Exception:
            raw_links = []
        for link in raw_links:
            if not isinstance(link, dict):
                continue
            uri = link.get("uri")
            if not uri or not isinstance(uri, str) or not uri.strip():
                continue
            link_bbox = _rect_to_bbox(link.get("from"))
            if link_bbox is not None and link_bbox.width > 0 and link_bbox.height > 0:
                links.append((link_bbox, uri.strip()))

        # Extract text dictionary (preserve whitespace, expand ligatures, skip embedded images)
        try:
            import fitz  # type: ignore[import-untyped]

            flags = getattr(fitz, "TEXT_PRESERVE_WHITESPACE", 1)
        except ImportError:
            flags = 1

        try:
            text_dict = page.get_text("dict", flags=flags)
        except TypeError:
            text_dict = page.get_text("dict")

        text_blocks: list[RawTextBlock] = []
        for raw_block in text_dict.get("blocks", []):
            if raw_block.get("type", 0) != 0:
                continue

            raw_lines: list[RawLine] = []
            for raw_line in raw_block.get("lines", []):
                parsed_line = self._parse_fitz_line(raw_line, links)
                if parsed_line is not None:
                    raw_lines.append(parsed_line)

            if not raw_lines:
                continue

            block_bbox = _union_bboxes(
                [ln.bbox for ln in raw_lines if ln.bbox is not None]
            ) or _rect_to_bbox(raw_block.get("bbox"))
            text_blocks.append(RawTextBlock(lines=raw_lines, bbox=block_bbox))

        return RawPageData(
            page_number=index + 1,
            width=width,
            height=height,
            text_blocks=text_blocks,
            fitz_page=page,
            pdfplumber_page=None,
        )

    def _parse_fitz_line(
        self, raw_line: dict[str, Any], links: list[tuple[BBox, str]]
    ) -> Optional[RawLine]:
        raw_spans_data = raw_line.get("spans", [])
        if not raw_spans_data:
            return None

        # Pre-pass: compute line dominant font size & main vertical bounds for super/subscript
        size_weights: Counter[float] = Counter()
        parsed_entries: list[tuple[dict[str, Any], str, BBox, float, int]] = []
        for sp in raw_spans_data:
            text = sp.get("text", "")
            if not text:
                continue
            bbox = _rect_to_bbox(sp.get("bbox"))
            if bbox is None:
                continue
            try:
                size = float(sp.get("size", 11.0))
            except (TypeError, ValueError):
                size = 11.0
            if not math.isfinite(size) or size <= 0.0:
                size = 11.0
            try:
                flags = int(sp.get("flags", 0))
            except (TypeError, ValueError):
                flags = 0
            parsed_entries.append((sp, text, bbox, size, flags))
            stripped = text.strip()
            if stripped:
                bucket = round(size * 2.0) / 2.0
                size_weights[bucket] += len(stripped)

        if not parsed_entries or not size_weights:
            return None

        line_dom_size = size_weights.most_common(1)[0][0]
        main_bboxes = [
            bbox
            for _, text, bbox, size, _ in parsed_entries
            if text.strip() and size >= line_dom_size * 0.85
        ]
        ref_bbox = _union_bboxes(main_bboxes)
        ref_center_y = ref_bbox.center_y if ref_bbox is not None else 0.0
        ref_height = (
            max(ref_bbox.height, line_dom_size, 1.0)
            if ref_bbox is not None
            else max(line_dom_size, 1.0)
        )
        non_empty_count = sum(1 for _, text, _, _, _ in parsed_entries if text.strip())

        spans: list[RawSpan] = []
        for sp, text, bbox, size, flags in parsed_entries:
            font_name = _clean_font_name(sp.get("font"))
            is_bold, is_italic = _detect_bold_italic(font_name, flags)
            color_val = sp.get("color", 0)
            color = (
                Color.from_int(int(color_val))
                if isinstance(color_val, (int, float))
                and not isinstance(color_val, bool)
                and math.isfinite(color_val)
                else Color(0, 0, 0)
            )

            flag_super = bool(flags & _FITZ_FLAG_SUPERSCRIPT)
            is_super = False
            is_sub = False
            stripped = text.strip()

            if (
                stripped
                and non_empty_count >= 2
                and ref_bbox is not None
                and size <= line_dom_size * 0.82
            ):
                if (
                    bbox.center_y < ref_center_y - 0.14 * ref_height
                    or bbox.y1 < ref_bbox.y1 - 0.22 * ref_height
                ):
                    is_super = True
                elif (
                    bbox.center_y > ref_center_y + 0.14 * ref_height
                    or bbox.y0 > ref_bbox.y0 + 0.22 * ref_height
                ):
                    is_sub = True
                elif flag_super:
                    is_super = True
            elif stripped and flag_super and len(stripped) <= 6:
                is_super = True

            style = FontStyle(
                name=font_name,
                size=round(size, 2),
                bold=is_bold,
                italic=is_italic,
                underline=False,
                strikethrough=False,
                color=color,
                superscript=is_super,
                subscript=is_sub,
            )
            link_url = _match_link_url(bbox, links) if stripped else None
            rotation = _extract_rotation_degrees(sp, raw_line)
            opacity = _extract_span_opacity(sp, raw_line)
            spans.append(
                RawSpan(
                    text=text,
                    bbox=bbox,
                    style=style,
                    link_url=link_url,
                    rotation=rotation,
                    opacity=opacity,
                )
            )

        if not spans or not "".join(s.text for s in spans).strip():
            return None

        line_bbox = _union_bboxes([s.bbox for s in spans]) or _rect_to_bbox(
            raw_line.get("bbox")
        )
        return RawLine(spans=spans, bbox=line_bbox)

    def _extract_page_pdfplumber(self, index: int) -> RawPageData:
        page = self._plumber_doc.pages[index]
        width = float(page.width)
        height = float(page.height)

        links: list[tuple[BBox, str]] = []
        for hl in getattr(page, "hyperlinks", None) or []:
            uri = hl.get("uri") if isinstance(hl, dict) else None
            if uri and isinstance(uri, str):
                try:
                    lb = BBox(
                        float(hl["x0"]),
                        float(hl["top"]),
                        float(hl["x1"]),
                        float(hl["bottom"]),
                    )
                    links.append((lb, uri.strip()))
                except (KeyError, TypeError, ValueError):
                    pass

        chars = getattr(page, "chars", None) or []
        raw_lines: list[RawLine] = []
        if chars:
            sorted_chars = sorted(
                chars, key=lambda c: (round(float(c.get("top", 0.0)), 1), float(c.get("x0", 0.0)))
            )
            line_groups: list[list[dict[str, Any]]] = []
            for ch in sorted_chars:
                top = float(ch.get("top", 0.0))
                size = float(ch.get("size", 11.0)) or 11.0
                if not line_groups:
                    line_groups.append([ch])
                    continue
                prev_top = float(line_groups[-1][0].get("top", 0.0))
                if abs(top - prev_top) <= max(3.0, size * 0.4):
                    line_groups[-1].append(ch)
                else:
                    line_groups.append([ch])

            for group in line_groups:
                group.sort(key=lambda c: float(c.get("x0", 0.0)))
                spans: list[RawSpan] = []
                cur_chars: list[str] = []
                cur_style: Optional[FontStyle] = None
                cur_bbox: Optional[BBox] = None
                prev_x1: Optional[float] = None

                def _flush() -> None:
                    nonlocal cur_chars, cur_style, cur_bbox
                    if cur_chars and cur_style is not None and cur_bbox is not None:
                        txt = "".join(cur_chars)
                        url = _match_link_url(cur_bbox, links) if txt.strip() else None
                        spans.append(
                            RawSpan(text=txt, bbox=cur_bbox, style=cur_style, link_url=url)
                        )
                    cur_chars = []
                    cur_style = None
                    cur_bbox = None

                for ch in group:
                    txt = str(ch.get("text", ""))
                    if not txt:
                        continue
                    x0 = float(ch.get("x0", 0.0))
                    y0 = float(ch.get("top", 0.0))
                    x1 = float(ch.get("x1", x0))
                    y1 = float(ch.get("bottom", y0))
                    font_name = _clean_font_name(ch.get("fontname"))
                    size = round(float(ch.get("size", 11.0)) or 11.0, 2)
                    is_bold, is_italic = _detect_bold_italic(font_name, 0)
                    color = _color_from_pdfplumber(ch.get("non_stroking_color"))
                    style = FontStyle(
                        name=font_name,
                        size=size,
                        bold=is_bold,
                        italic=is_italic,
                        color=color,
                    )
                    cb = BBox(x0, y0, x1, y1)

                    # Insert space if significant gap between characters
                    if (
                        prev_x1 is not None
                        and x0 - prev_x1 > max(1.5, size * 0.22)
                        and cur_chars
                        and not cur_chars[-1].isspace()
                        and not txt.isspace()
                    ):
                        cur_chars.append(" ")

                    if cur_style == style and cur_bbox is not None:
                        cur_chars.append(txt)
                        cur_bbox = BBox(
                            min(cur_bbox.x0, cb.x0),
                            min(cur_bbox.y0, cb.y0),
                            max(cur_bbox.x1, cb.x1),
                            max(cur_bbox.y1, cb.y1),
                        )
                    else:
                        _flush()
                        cur_chars = [txt]
                        cur_style = style
                        cur_bbox = cb
                    prev_x1 = x1

                _flush()
                if spans and "".join(s.text for s in spans).strip():
                    raw_lines.append(
                        RawLine(spans=spans, bbox=_union_bboxes([s.bbox for s in spans]))
                    )

        blocks = (
            [
                RawTextBlock(
                    lines=raw_lines,
                    bbox=_union_bboxes([ln.bbox for ln in raw_lines if ln.bbox is not None]),
                )
            ]
            if raw_lines
            else []
        )
        return RawPageData(
            page_number=index + 1,
            width=width,
            height=height,
            text_blocks=blocks,
            fitz_page=None,
            pdfplumber_page=page,
        )

    def _extract_page_pypdf(self, index: int) -> RawPageData:
        page = self._pypdf_reader.pages[index]
        mb = page.mediabox
        width = float(mb.width) if mb is not None else 595.28
        height = float(mb.height) if mb is not None else 841.89

        raw_text = page.extract_text() or ""
        text_lines = [ln for ln in raw_text.splitlines() if ln.strip()]
        raw_lines: list[RawLine] = []
        margin_x = min(72.0, width * 0.12)
        y_cursor = min(72.0, height * 0.10)
        line_h = 14.0
        for ln in text_lines:
            bbox = BBox(margin_x, y_cursor, max(margin_x + 10.0, width - margin_x), y_cursor + line_h)
            span = RawSpan(text=ln, bbox=bbox, style=FontStyle(name="Calibri", size=11.0))
            raw_lines.append(RawLine(spans=[span], bbox=bbox))
            y_cursor += line_h + 4.0

        blocks = (
            [
                RawTextBlock(
                    lines=raw_lines,
                    bbox=_union_bboxes([ln.bbox for ln in raw_lines if ln.bbox is not None]),
                )
            ]
            if raw_lines
            else []
        )
        return RawPageData(
            page_number=index + 1,
            width=width,
            height=height,
            text_blocks=blocks,
            fitz_page=None,
            pdfplumber_page=None,
        )

    def detect_headers_footers(
        self, raw_pages: list[RawPageData]
    ) -> tuple[dict[int, str], dict[int, str]]:
        """Detect recurring header and footer lines across multi-page documents.

        Examines text lines in the top 8% and bottom 8% of each page when at least
        3 pages are provided, masking digits/page numbers and matching patterns
        that repeat across >= 40% of pages.

        Returns:
            A pair ``(headers_by_page_num, footers_by_page_num)`` keyed by
            ``raw_page.page_number``.
        """
        num_pages = len(raw_pages)
        if num_pages < 3:
            return {}, {}

        # Per-page candidate header/footer text (page_number -> (normalized, raw_text))
        header_candidates: dict[int, tuple[str, str]] = {}
        footer_candidates: dict[int, tuple[str, str]] = {}
        header_counts: Counter[str] = Counter()
        footer_counts: Counter[str] = Counter()

        for page in raw_pages:
            if page.height <= 0:
                continue
            top_limit = page.height * 0.08
            bottom_limit = page.height * 0.92

            top_lines: list[tuple[float, float, str]] = []
            bottom_lines: list[tuple[float, float, str]] = []

            for block in page.text_blocks:
                for line in block.lines:
                    txt = line.text.strip()
                    if not txt:
                        continue
                    bbox = line.bbox or _union_bboxes([s.bbox for s in line.spans])
                    if bbox is None:
                        continue
                    if bbox.center_y <= top_limit:
                        top_lines.append((bbox.y0, bbox.x0, txt))
                    elif bbox.center_y >= bottom_limit:
                        bottom_lines.append((bbox.y0, bbox.x0, txt))

            if top_lines:
                top_lines.sort(key=lambda item: (round(item[0], 1), item[1]))
                raw_header = " ".join(item[2] for item in top_lines).strip()
                norm_header = _normalize_hf_text(raw_header)
                if norm_header:
                    header_candidates[page.page_number] = (norm_header, raw_header)
                    header_counts[norm_header] += 1

            if bottom_lines:
                bottom_lines.sort(key=lambda item: (round(item[0], 1), item[1]))
                raw_footer = " ".join(item[2] for item in bottom_lines).strip()
                norm_footer = _normalize_hf_text(raw_footer)
                if norm_footer:
                    footer_candidates[page.page_number] = (norm_footer, raw_footer)
                    footer_counts[norm_footer] += 1

        recurring_headers = {
            norm
            for norm, count in header_counts.items()
            if count >= 2 and (count / num_pages) >= 0.40
        }
        recurring_footers = {
            norm
            for norm, count in footer_counts.items()
            if count >= 2 and (count / num_pages) >= 0.40
        }

        headers_by_page: dict[int, str] = {}
        for page_num, (norm, raw_text) in header_candidates.items():
            if norm in recurring_headers:
                headers_by_page[page_num] = raw_text

        footers_by_page: dict[int, str] = {}
        for page_num, (norm, raw_text) in footer_candidates.items():
            if norm in recurring_footers:
                footers_by_page[page_num] = raw_text

        return headers_by_page, footers_by_page

    def estimate_margins(
        self, raw_page: RawPageData
    ) -> tuple[float, float, float, float]:
        """Estimate page margins ``(top, bottom, left, right)`` in points, sensibly clamped."""
        width = raw_page.width if raw_page.width > 0 else 595.28
        height = raw_page.height if raw_page.height > 0 else 841.89

        min_margin = 18.0
        max_h_margin = max(min_margin, min(144.0, width * 0.28))
        max_v_margin = max(min_margin, min(144.0, height * 0.25))

        bboxes: list[BBox] = []
        for block in raw_page.text_blocks:
            for line in block.lines:
                if not line.text.strip():
                    continue
                bbox = line.bbox or _union_bboxes([s.bbox for s in line.spans])
                if bbox is not None and bbox.width > 0 and bbox.height > 0:
                    bboxes.append(bbox)

        if not bboxes:
            default_v = round(clamp(72.0, min_margin, max_v_margin), 2)
            default_h = round(clamp(72.0, min_margin, max_h_margin), 2)
            return (default_v, default_v, default_h, default_h)

        min_x0 = min(b.x0 for b in bboxes)
        max_x1 = max(b.x1 for b in bboxes)
        min_y0 = min(b.y0 for b in bboxes)
        max_y1 = max(b.y1 for b in bboxes)

        top = clamp(min_y0, min_margin, max_v_margin)
        bottom = clamp(height - max_y1, min_margin, max_v_margin)
        left = clamp(min_x0, min_margin, max_h_margin)
        right = clamp(width - max_x1, min_margin, max_h_margin)

        return (round(top, 2), round(bottom, 2), round(left, 2), round(right, 2))
