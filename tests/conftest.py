"""Shared pytest fixtures for pdf2word tests.

Pure-Python unit tests run with zero external dependencies, while fixtures that
generate real PDFs via PyMuPDF cleanly skip via ``pytest.importorskip("fitz")``.
"""

from __future__ import annotations

import struct
import sys
import zlib
from pathlib import Path

import pytest

# Ensure src/ is importable even if the package is not installed in editable mode.
_PROJECT_ROOT = Path(__file__).resolve().parent.parent
_SRC_DIR = _PROJECT_ROOT / "src"
if _SRC_DIR.is_dir() and str(_SRC_DIR) not in sys.path:
    sys.path.insert(0, str(_SRC_DIR))


def make_png_bytes(width: int = 64, height: int = 48, rgb: tuple[int, int, int] = (30, 144, 255)) -> bytes:
    """Create a minimal valid RGB PNG image using only Python stdlib."""
    r, g, b = rgb
    raw_rows = bytearray()
    row_pixels = bytes([r, g, b]) * width
    for _ in range(height):
        raw_rows.append(0)  # filter type 0 (None)
        raw_rows.extend(row_pixels)

    def _chunk(chunk_type: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(chunk_type + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + chunk_type + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    idat = zlib.compress(bytes(raw_rows), level=6)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", idat)
        + _chunk(b"IEND", b"")
    )


@pytest.fixture(scope="session")
def tiny_png_bytes() -> bytes:
    """Valid 64x48 RGB PNG bytes generated purely in Python."""
    return make_png_bytes(64, 48, (30, 144, 255))


@pytest.fixture
def sample_rich_pdf(tmp_path: Path, tiny_png_bytes: bytes) -> Path:
    """Generate a multi-page PDF with headings, styled text, lists, a 3x3 table,
    an embedded PNG image, a hyperlink, and recurring headers/footers."""
    fitz = pytest.importorskip("fitz")

    pdf_path = tmp_path / "sample_rich.pdf"
    doc = fitz.open()
    doc.set_metadata(
        {
            "title": "Rich Sample Report",
            "author": "PDF2Word Test Suite",
            "subject": "Automated Conversion Verification",
            "creator": "PyMuPDF Test Fixture",
        }
    )

    page_w, page_h = 595.28, 841.89

    def _add_header_footer(page, page_num: int, total_pages: int = 3) -> None:
        # Within top 8% (~67pt) and bottom 8% (>774pt)
        page.insert_text((72, 34), "Acme Technical Report", fontsize=9, fontname="helv", color=(0.4, 0.4, 0.4))
        page.insert_text(
            (72, page_h - 30),
            f"Confidential Footer - Page {page_num} of {total_pages}",
            fontsize=9,
            fontname="helv",
            color=(0.4, 0.4, 0.4),
        )

    # ---- Page 1: Heading, bold/italic/colored text, bullet & numbered lists, hyperlink ----
    p1 = doc.new_page(width=page_w, height=page_h)
    _add_header_footer(p1, 1)

    p1.insert_text((72, 105), "1. Executive Overview", fontsize=20, fontname="hebo")
    p1.insert_text(
        (72, 140),
        "This document verifies layout analysis, rich text formatting, tables, and media extraction.",
        fontsize=11,
        fontname="helv",
    )
    p1.insert_text(
        (72, 156),
        "Body paragraphs should retain their reading order and sensible paragraph spacing across lines.",
        fontsize=11,
        fontname="helv",
    )

    # Bold, italic, and colored text line
    p1.insert_text((72, 190), "Bold statement", fontsize=11, fontname="hebo")
    p1.insert_text((170, 190), "Italic emphasis", fontsize=11, fontname="heit")
    p1.insert_text((270, 190), "Crimson alert", fontsize=11, fontname="helv", color=(0.8, 0.1, 0.1))

    # Bullet list
    p1.insert_text((72, 230), "Key Capabilities", fontsize=15, fontname="hebo")
    p1.insert_text((84, 255), "- First bullet item with details", fontsize=11, fontname="helv")
    p1.insert_text((84, 273), "- Second bullet item with metrics", fontsize=11, fontname="helv")
    p1.insert_text((84, 291), "- Third bullet item with summary", fontsize=11, fontname="helv")

    # Numbered list
    p1.insert_text((72, 330), "Deployment Steps", fontsize=15, fontname="hebo")
    p1.insert_text((84, 355), "1. Prepare the environment and install dependencies.", fontsize=11, fontname="helv")
    p1.insert_text((84, 373), "2. Run the conversion pipeline on input PDFs.", fontsize=11, fontname="helv")
    p1.insert_text((84, 391), "3. Inspect the generated Word document.", fontsize=11, fontname="helv")

    # Hyperlink
    link_rect = fitz.Rect(72, 420, 260, 438)
    p1.insert_text((72, 433), "Visit Example Documentation", fontsize=11, fontname="helv", color=(0.0, 0.2, 0.8))
    p1.insert_link({"kind": fitz.LINK_URI, "from": link_rect, "uri": "https://example.com/docs"})

    # ---- Page 2: Bordered 3x3 Table ----
    p2 = doc.new_page(width=page_w, height=page_h)
    _add_header_footer(p2, 2)

    p2.insert_text((72, 105), "2. Quarterly Metrics", fontsize=18, fontname="hebo")
    p2.insert_text(
        (72, 132),
        "The following bordered table summarizes regional performance across two quarters.",
        fontsize=11,
        fontname="helv",
    )

    col_xs = [72.0, 212.0, 352.0, 492.0]
    row_ys = [160.0, 195.0, 230.0, 265.0]
    table_data = [
        ["Region", "Q1 Revenue", "Q2 Revenue"],
        ["North", "$120,000", "$145,000"],
        ["South", "$95,000", "$110,000"],
    ]

    shape = p2.new_shape()
    # Header row light gray fill
    shape.draw_rect(fitz.Rect(col_xs[0], row_ys[0], col_xs[-1], row_ys[1]))
    shape.finish(fill=(0.9, 0.92, 0.96), color=(0.2, 0.2, 0.2), width=0.8)
    # Draw individual cell borders so table finders detect crisp gridlines
    for r in range(3):
        for c in range(3):
            cell_rect = fitz.Rect(col_xs[c], row_ys[r], col_xs[c + 1], row_ys[r + 1])
            shape.draw_rect(cell_rect)
            shape.finish(color=(0.2, 0.2, 0.2), width=0.8)
    shape.commit()

    for r in range(3):
        font = "hebo" if r == 0 else "helv"
        for c in range(3):
            p2.insert_text(
                (col_xs[c] + 8, row_ys[r] + 22),
                table_data[r][c],
                fontsize=11,
                fontname=font,
            )

    p2.insert_text(
        (72, 310),
        "All figures are reported in USD and audited at quarter close.",
        fontsize=11,
        fontname="helv",
    )

    # ---- Page 3: Embedded PNG Image ----
    p3 = doc.new_page(width=page_w, height=page_h)
    _add_header_footer(p3, 3)

    p3.insert_text((72, 105), "3. Visual Appendix", fontsize=18, fontname="hebo")
    p3.insert_text(
        (72, 132),
        "Below is an embedded raster graphic included to verify image extraction.",
        fontsize=11,
        fontname="helv",
    )
    img_rect = fitz.Rect(72, 160, 272, 310)
    p3.insert_image(img_rect, stream=tiny_png_bytes)
    p3.insert_text(
        (72, 340),
        "Figure 1: Sample blue diagnostic image embedded in the PDF.",
        fontsize=11,
        fontname="helv",
    )

    doc.save(str(pdf_path))
    doc.close()
    return pdf_path


@pytest.fixture
def sample_encrypted_pdf(tmp_path: Path) -> Path:
    """Generate a password-protected PDF encrypted with password ``secret123``."""
    fitz = pytest.importorskip("fitz")

    pdf_path = tmp_path / "sample_encrypted.pdf"
    doc = fitz.open()
    page = doc.new_page(width=595.28, height=841.89)
    page.insert_text((72, 100), "Top Secret Financial Summary", fontsize=16, fontname="hebo")
    page.insert_text((72, 130), "Authorized personnel only.", fontsize=11, fontname="helv")
    doc.save(
        str(pdf_path),
        encryption=fitz.PDF_ENCRYPT_AES_256,
        user_pw="secret123",
        owner_pw="owner_secret_456",
    )
    doc.close()
    return pdf_path


@pytest.fixture
def sample_scanned_pdf(tmp_path: Path) -> Path:
    """Generate an image-only PDF page with no embedded text layer."""
    fitz = pytest.importorskip("fitz")

    pdf_path = tmp_path / "sample_scanned.pdf"
    scan_png = make_png_bytes(400, 560, (240, 240, 235))
    doc = fitz.open()
    page = doc.new_page(width=595.28, height=841.89)
    # Full-page scan image covering >85% of page area
    page.insert_image(fitz.Rect(20, 20, 575, 820), stream=scan_png)
    doc.save(str(pdf_path))
    doc.close()
    return pdf_path


@pytest.fixture
def sample_raw_page():
    """Pure-Python ``RawPageData`` fixture (no PyMuPDF required).

    Includes:
    - A full-width heading at top
    - Two-column body text (with intentionally interleaved block order to test column sorting)
    - A hyphenated wrapped English line and a wrapped CJK line
    - Bullet list and numbered list blocks
    - A 3-row x 3-column borderless aligned tabular grid
    """
    from pdf2word.models import (
        BBox,
        FontStyle,
        RawLine,
        RawPageData,
        RawSpan,
        RawTextBlock,
    )

    body_style = FontStyle(name="Calibri", size=11.0, bold=False)
    heading_style = FontStyle(name="Calibri", size=20.0, bold=True)

    def _line(text: str, x0: float, y0: float, x1: float, y1: float, style: FontStyle = body_style) -> RawLine:
        bbox = BBox(x0, y0, x1, y1)
        return RawLine(spans=[RawSpan(text=text, bbox=bbox, style=style)], bbox=bbox)

    def _block(lines: list[RawLine]) -> RawTextBlock:
        bbox = BBox(
            min(ln.bbox.x0 for ln in lines),
            min(ln.bbox.y0 for ln in lines),
            max(ln.bbox.x1 for ln in lines),
            max(ln.bbox.y1 for ln in lines),
        )
        return RawTextBlock(lines=lines, bbox=bbox)

    # 1. Full-width heading banner
    heading_block = _block([_line("Annual Engineering Summary", 72, 70, 520, 94, style=heading_style)])

    # 2. Two-column body text (left column x=60..270, right column x=325..535)
    # Right column block is placed BEFORE left column block in raw input to test sorting.
    right_col_block = _block(
        [
            _line("RIGHT_COL_LINE_1 explains architecture", 325, 120, 530, 134),
            _line("RIGHT_COL_LINE_2 covers performance.", 325, 137, 530, 151),
            _line("这是一个中文测试", 325, 168, 460, 182),
            _line("段落用于验证拼接", 325, 185, 460, 199),
        ]
    )
    left_col_block = _block(
        [
            _line("LEFT_COL_LINE_1 discusses implemen-", 60, 120, 265, 134),
            _line("tation details of the engine.", 60, 137, 265, 151),
            _line("LEFT_COL_LINE_2 finishes column one.", 60, 168, 265, 182),
        ]
    )

    # 3. Bullet and numbered lists (full-width area below columns)
    list_block = _block(
        [
            _line("• Alpha bullet item", 72, 260, 280, 274),
            _line("• Beta bullet item", 72, 280, 280, 294),
            _line("1. First numbered step", 72, 320, 290, 334),
            _line("2. Second numbered step", 72, 340, 290, 354),
        ]
    )

    # 4. Borderless 3x3 tabular grid (clearly aligned columns with wide horizontal gaps)
    table_lines: list[RawLine] = []
    grid_rows = [
        ("Item", "Count", "Status"),
        ("WidgetA", "42", "Active"),
        ("WidgetB", "18", "Pending"),
    ]
    col_bounds = [(72.0, 150.0), (240.0, 310.0), (400.0, 480.0)]
    for row_idx, row_vals in enumerate(grid_rows):
        y0 = 420.0 + row_idx * 22.0
        y1 = y0 + 14.0
        spans = [
            RawSpan(text=val, bbox=BBox(x0, y0, x1, y1), style=body_style)
            for val, (x0, x1) in zip(row_vals, col_bounds)
        ]
        table_lines.append(RawLine(spans=spans, bbox=BBox(72.0, y0, 480.0, y1)))
    borderless_table_block = _block(table_lines)

    return RawPageData(
        page_number=1,
        width=595.28,
        height=841.89,
        text_blocks=[
            heading_block,
            right_col_block,
            left_col_block,
            list_block,
            borderless_table_block,
        ],
    )
