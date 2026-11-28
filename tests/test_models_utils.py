"""Pure-Python unit tests for pdf2word.models, pdf2word.exceptions, and pdf2word.utils."""

from __future__ import annotations

from pathlib import Path

import pytest

from pdf2word.exceptions import (
    ConversionCancelledError,
    EncryptedPdfError,
    InvalidPdfError,
    OcrUnavailableError,
    PageRangeError,
    Pdf2WordError,
    RenderError,
)
from pdf2word.models import (
    Alignment,
    BBox,
    Color,
    ConversionOptions,
    ConversionProgress,
    ConversionResult,
    DocumentIR,
    DocumentMetadata,
    FontStyle,
    ImageBlock,
    OcrMode,
    PageContent,
    ParagraphBlock,
    RawLine,
    RawSpan,
    RawTextBlock,
    TableBlock,
    TableCell,
    TextSpan,
)
from pdf2word.utils import (
    contains_cjk,
    discover_pdfs,
    is_cjk_char,
    parse_page_range,
    pt_to_emu,
    pt_to_inches,
    resolve_output_path,
)


class TestBBox:
    def test_properties(self):
        box = BBox(10.0, 20.0, 110.0, 70.0)
        assert box.width == pytest.approx(100.0)
        assert box.height == pytest.approx(50.0)
        assert box.center_x == pytest.approx(60.0)
        assert box.center_y == pytest.approx(45.0)
        assert box.area == pytest.approx(5000.0)

    def test_intersects(self):
        a = BBox(0, 0, 100, 100)
        b = BBox(50, 50, 150, 150)
        c = BBox(120, 120, 200, 200)
        touching = BBox(100, 0, 200, 100)

        assert a.intersects(b) is True
        assert b.intersects(a) is True
        assert a.intersects(c) is False
        assert a.intersects(touching) is False

    def test_overlap_ratio(self):
        outer = BBox(0, 0, 100, 100)
        quarter = BBox(50, 50, 150, 150)
        disjoint = BBox(200, 200, 250, 250)
        zero_area = BBox(10, 10, 10, 10)

        assert outer.overlap_ratio(quarter) == pytest.approx(0.25)
        assert outer.overlap_ratio(outer) == pytest.approx(1.0)
        assert outer.overlap_ratio(disjoint) == pytest.approx(0.0)
        assert zero_area.overlap_ratio(outer) == pytest.approx(0.0)

    def test_contains_with_tolerance(self):
        outer = BBox(10, 10, 100, 100)
        inner = BBox(20, 20, 90, 90)
        slightly_outside = BBox(8.5, 10, 101.5, 100)
        far_outside = BBox(0, 0, 120, 120)

        assert outer.contains(inner) is True
        assert outer.contains(slightly_outside, tolerance=2.0) is True
        assert outer.contains(slightly_outside, tolerance=0.5) is False
        assert outer.contains(far_outside, tolerance=2.0) is False


class TestColorAndModels:
    def test_color_from_int_and_to_hex(self):
        c = Color.from_int(0x1A2B3C)
        assert (c.r, c.g, c.b) == (0x1A, 0x2B, 0x3C)
        assert c.to_hex() == "1A2B3C"

        black = Color.from_int(0)
        assert (black.r, black.g, black.b) == (0, 0, 0)
        assert black.to_hex() == "000000"

        white = Color.from_int(0xFFFFFF)
        assert white.to_hex() == "FFFFFF"

    def test_color_from_rgb_float(self):
        c = Color.from_rgb_float(1.0, 0.5, 0.0)
        assert c.r == 255
        assert 127 <= c.g <= 128
        assert c.b == 0
        assert len(c.to_hex()) == 6

    def test_text_properties_and_progress(self):
        para = ParagraphBlock(
            spans=[
                TextSpan(text="Hello "),
                TextSpan(text="World", style=FontStyle(bold=True)),
            ],
            alignment=Alignment.CENTER,
        )
        assert para.text == "Hello World"

        line = RawLine(
            spans=[
                RawSpan(text="Foo ", bbox=BBox(0, 0, 20, 10)),
                RawSpan(text="Bar", bbox=BBox(20, 0, 40, 10)),
            ]
        )
        assert line.text == "Foo Bar"

        tb = RawTextBlock(lines=[line])
        assert "Foo Bar" in tb.text

        progress = ConversionProgress(current_page=2, total_pages=4, stage="extract", message="page 2")
        assert progress.percent == pytest.approx(50.0)

        zero_progress = ConversionProgress(current_page=0, total_pages=0, stage="init")
        assert 0.0 <= zero_progress.percent <= 100.0

    def test_exception_hierarchy(self):
        for exc_cls in (
            InvalidPdfError,
            EncryptedPdfError,
            PageRangeError,
            OcrUnavailableError,
            RenderError,
            ConversionCancelledError,
        ):
            assert issubclass(exc_cls, Pdf2WordError)

    def test_conversion_options_defaults(self):
        opts = ConversionOptions()
        assert opts.ocr_mode == OcrMode.AUTO
        assert opts.extract_tables is True
        assert opts.extract_images is True
        assert opts.detect_headings is True
        assert opts.detect_lists is True
        assert opts.keep_page_breaks is True

    def test_ir_dataclasses_constructible(self):
        doc = DocumentIR(
            metadata=DocumentMetadata(title="Doc", page_count=1),
            pages=[
                PageContent(
                    page_number=1,
                    blocks=[
                        ParagraphBlock(spans=[TextSpan(text="Hi")]),
                        TableBlock(rows=1, cols=1, cells=[TableCell(row=0, col=0)]),
                        ImageBlock(data=b"abc", ext="png", width=10, height=10),
                    ],
                )
            ],
        )
        res = ConversionResult(input_path="a.pdf", output_path="a.docx", success=True, pages_converted=1)
        assert len(doc.pages) == 1
        assert res.success is True


class TestParsePageRange:
    def test_none_or_empty_returns_all_pages(self):
        assert parse_page_range(None, 5) == [0, 1, 2, 3, 4]
        assert parse_page_range("", 3) == [0, 1, 2]
        assert parse_page_range("   ", 4) == [0, 1, 2, 3]

    def test_single_and_ranges_and_deduplication(self):
        assert parse_page_range("1-3,5,2-4", 6) == [0, 1, 2, 3, 4]
        assert parse_page_range("3, 1, 3", 5) == [0, 2]

    def test_open_ended_ranges(self):
        assert parse_page_range("3-", 5) == [2, 3, 4]
        assert parse_page_range("-2", 5) == [0, 1]
        assert parse_page_range("-2, 4-", 5) == [0, 1, 3, 4]

    @pytest.mark.parametrize(
        "spec,total",
        [
            ("0", 5),
            ("6", 5),
            ("1-6", 5),
            ("4-2", 5),
            ("abc", 5),
            ("1-a", 5),
            ("1--3", 5),
            ("-", 5),
            (",", 5),
        ],
    )
    def test_invalid_specs_raise_page_range_error(self, spec: str, total: int):
        with pytest.raises(PageRangeError):
            parse_page_range(spec, total)


class TestUnitsAndCjk:
    def test_pt_to_emu_and_inches(self):
        assert pt_to_emu(1.0) == 12700
        assert pt_to_emu(72.0) == 914400
        assert pt_to_emu(0.0) == 0
        assert pt_to_inches(72.0) == pytest.approx(1.0)
        assert pt_to_inches(36.0) == pytest.approx(0.5)

    def test_cjk_detection(self):
        assert is_cjk_char("中") is True
        assert is_cjk_char("文") is True
        assert is_cjk_char("A") is False
        assert is_cjk_char("5") is False

        assert contains_cjk("Hello 世界") is True
        assert contains_cjk("Pure ASCII text 123") is False
        assert contains_cjk("") is False


class TestFileDiscoveryAndOutputResolution:
    def test_discover_pdfs_single_and_directory(self, tmp_path: Path):
        p1 = tmp_path / "b.pdf"
        p2 = tmp_path / "a.PDF"
        txt = tmp_path / "notes.txt"
        sub = tmp_path / "nested"
        sub.mkdir()
        p3 = sub / "c.pdf"

        for f in (p1, p2, txt, p3):
            f.write_bytes(b"%PDF-1.4\n")

        # Single file
        assert discover_pdfs(p1) == [p1]

        # Non-recursive directory
        non_rec = discover_pdfs(tmp_path, recursive=False)
        assert set(non_rec) == {p1, p2}

        # Recursive directory
        rec = discover_pdfs(tmp_path, recursive=True)
        assert set(rec) == {p1, p2, p3}

    def test_resolve_output_path(self, tmp_path: Path):
        in_dir = tmp_path / "in"
        sub_dir = in_dir / "2026"
        sub_dir.mkdir(parents=True)
        pdf = sub_dir / "report.pdf"
        pdf.write_bytes(b"%PDF-1.4\n")

        # Default: same directory with .docx suffix
        assert resolve_output_path(pdf) == sub_dir / "report.docx"

        # Explicit .docx file path
        explicit = tmp_path / "custom.docx"
        assert resolve_output_path(pdf, explicit) == explicit

        # Output directory (existing directory) without base_input_dir
        out_dir = tmp_path / "out"
        out_dir.mkdir()
        assert resolve_output_path(pdf, out_dir) == out_dir / "report.docx"

        # Output directory preserving relative subdirectory structure
        assert resolve_output_path(pdf, out_dir, base_input_dir=in_dir) == out_dir / "2026" / "report.docx"
