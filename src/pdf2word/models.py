"""Data models and intermediate representation (IR) for pdf2word."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Any, Optional, Union


class Alignment(str, Enum):
    """Paragraph horizontal alignment."""

    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    JUSTIFY = "justify"


class OcrMode(str, Enum):
    """OCR activation mode."""

    AUTO = "auto"
    ALWAYS = "always"
    NEVER = "never"


@dataclass
class BBox:
    """Axis-aligned bounding box in PDF points (top-left origin)."""

    x0: float
    y0: float
    x1: float
    y1: float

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
    def center_y(self) -> float:
        return (self.y0 + self.y1) / 2.0

    @property
    def area(self) -> float:
        return self.width * self.height

    def intersects(self, other: BBox) -> bool:
        """Return True if this bounding box strictly overlaps ``other``."""
        return (
            self.x0 < other.x1
            and self.x1 > other.x0
            and self.y0 < other.y1
            and self.y1 > other.y0
        )

    def overlap_ratio(self, other: BBox) -> float:
        """Return intersection area divided by ``self.area`` (0.0 if empty/disjoint)."""
        self_area = self.area
        if self_area <= 0.0:
            return 0.0
        ix0 = max(self.x0, other.x0)
        iy0 = max(self.y0, other.y0)
        ix1 = min(self.x1, other.x1)
        iy1 = min(self.y1, other.y1)
        if ix1 <= ix0 or iy1 <= iy0:
            return 0.0
        return ((ix1 - ix0) * (iy1 - iy0)) / self_area

    def contains(self, other: BBox, tolerance: float = 2.0) -> bool:
        """Return True if ``other`` lies inside this box within ``tolerance`` points."""
        return (
            self.x0 - tolerance <= other.x0
            and self.y0 - tolerance <= other.y0
            and self.x1 + tolerance >= other.x1
            and self.y1 + tolerance >= other.y1
        )


@dataclass
class Color:
    """24-bit sRGB color."""

    r: int = 0
    g: int = 0
    b: int = 0

    @classmethod
    def from_int(cls, rgb_int: int) -> Color:
        """Construct a Color from a packed 0xRRGGBB integer."""
        return cls(
            r=(rgb_int >> 16) & 0xFF,
            g=(rgb_int >> 8) & 0xFF,
            b=rgb_int & 0xFF,
        )

    @classmethod
    def from_rgb_float(cls, r: float, g: float, b: float) -> Color:
        """Construct a Color from normalized RGB floats in [0.0, 1.0]."""
        def _to_byte(val: float) -> int:
            clamped = max(0.0, min(1.0, float(val)))
            return max(0, min(255, round(clamped * 255)))

        return cls(r=_to_byte(r), g=_to_byte(g), b=_to_byte(b))

    def to_hex(self) -> str:
        """Return 6-character uppercase hex RGB string without leading '#'."""
        r = max(0, min(255, int(self.r)))
        g = max(0, min(255, int(self.g)))
        b = max(0, min(255, int(self.b)))
        return f"{r:02X}{g:02X}{b:02X}"


@dataclass
class FontStyle:
    """Text run font styling."""

    name: str = "Calibri"
    size: float = 11.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strikethrough: bool = False
    color: Color = field(default_factory=Color)
    superscript: bool = False
    subscript: bool = False


@dataclass
class TextSpan:
    """A styled text fragment within a paragraph."""

    text: str
    style: FontStyle = field(default_factory=FontStyle)
    bbox: Optional[BBox] = None
    link_url: Optional[str] = None


@dataclass
class ParagraphBlock:
    """A logical paragraph block containing styled text spans."""

    spans: list[TextSpan] = field(default_factory=list)
    bbox: Optional[BBox] = None
    alignment: Alignment = Alignment.LEFT
    space_before: float = 0.0
    space_after: float = 4.0
    line_spacing: Optional[float] = None
    first_line_indent: float = 0.0
    left_indent: float = 0.0
    heading_level: Optional[int] = None
    list_type: Optional[str] = None
    list_level: int = 0
    list_marker: Optional[str] = None

    @property
    def text(self) -> str:
        return "".join(span.text for span in self.spans)


@dataclass
class TableCell:
    """A single cell (possibly merged) within a TableBlock."""

    paragraphs: list[ParagraphBlock] = field(default_factory=list)
    row: int = 0
    col: int = 0
    rowspan: int = 1
    colspan: int = 1
    bbox: Optional[BBox] = None
    bg_color: Optional[Color] = None
    vertical_align: str = "center"
    border_top: bool = True
    border_bottom: bool = True
    border_left: bool = True
    border_right: bool = True


@dataclass
class TableBlock:
    """A structured table block."""

    rows: int
    cols: int
    cells: list[TableCell] = field(default_factory=list)
    col_widths: list[float] = field(default_factory=list)
    bbox: Optional[BBox] = None


@dataclass
class ImageBlock:
    """An embedded raster image block."""

    data: bytes
    ext: str = "png"
    width: float = 0.0
    height: float = 0.0
    bbox: Optional[BBox] = None
    alt_text: str = ""
    xref: Optional[int] = None
    content_hash: Optional[str] = None


PageBlock = Union[ParagraphBlock, TableBlock, ImageBlock]


@dataclass
class RawSpan:
    """Raw extracted span before layout reconstruction."""

    text: str
    bbox: BBox
    style: FontStyle = field(default_factory=FontStyle)
    link_url: Optional[str] = None
    rotation: float = 0.0
    opacity: float = 1.0


@dataclass
class RawLine:
    """Raw extracted text line."""

    spans: list[RawSpan] = field(default_factory=list)
    bbox: Optional[BBox] = None

    @property
    def text(self) -> str:
        return "".join(span.text for span in self.spans)


@dataclass
class RawTextBlock:
    """Raw extracted text block consisting of lines."""

    lines: list[RawLine] = field(default_factory=list)
    bbox: Optional[BBox] = None

    @property
    def text(self) -> str:
        return "\n".join(line.text for line in self.lines)


@dataclass
class RawPageData:
    """Low-level page extraction output passed to layout, table, image, and OCR engines."""

    page_number: int
    width: float
    height: float
    text_blocks: list[RawTextBlock] = field(default_factory=list)
    fitz_page: Any = None
    pdfplumber_page: Any = None
    page_image_bytes: Optional[bytes] = None


@dataclass
class PageContent:
    """Structured IR for a single converted page."""

    page_number: int
    width: float = 595.28
    height: float = 841.89
    margin_top: float = 72.0
    margin_bottom: float = 72.0
    margin_left: float = 72.0
    margin_right: float = 72.0
    blocks: list[PageBlock] = field(default_factory=list)
    header_text: Optional[str] = None
    footer_text: Optional[str] = None
    used_ocr: bool = False


@dataclass
class DocumentMetadata:
    """PDF/DOCX document metadata."""

    title: str = ""
    author: str = ""
    subject: str = ""
    creator: str = ""
    page_count: int = 0


@dataclass
class DocumentIR:
    """Complete intermediate representation of a parsed PDF document."""

    metadata: DocumentMetadata = field(default_factory=DocumentMetadata)
    pages: list[PageContent] = field(default_factory=list)
    source_path: Optional[str] = None


@dataclass
class ConversionOptions:
    """Configuration options controlling PDF-to-DOCX conversion."""

    pages: Optional[str] = None
    password: Optional[str] = None
    ocr_mode: OcrMode = OcrMode.AUTO
    ocr_lang: str = "chi_sim+eng"
    ocr_dpi: int = 200
    extract_tables: bool = True
    extract_images: bool = True
    detect_headings: bool = True
    detect_lists: bool = True
    preserve_headers_footers: bool = True
    keep_page_breaks: bool = True
    default_cjk_font: str = "Microsoft YaHei"
    default_latin_font: str = "Calibri"
    remove_watermarks: bool = False
    watermark_keywords: list[str] = field(default_factory=list)
    watermark_remove_images: bool = True
    watermark_clean_scanned: bool = False


@dataclass
class ConversionProgress:
    """Progress snapshot emitted during conversion."""

    current_page: int
    total_pages: int
    stage: str
    message: str = ""

    @property
    def percent(self) -> float:
        if self.total_pages <= 0:
            return 0.0
        return max(0.0, min(100.0, (self.current_page / self.total_pages) * 100.0))


@dataclass
class ConversionResult:
    """Summary of a completed (or failed) conversion."""

    input_path: str
    output_path: str
    success: bool
    pages_converted: int = 0
    tables_extracted: int = 0
    images_extracted: int = 0
    ocr_pages: int = 0
    elapsed_seconds: float = 0.0
    warnings: list[str] = field(default_factory=list)
    error: Optional[str] = None
    watermarks_removed: int = 0
