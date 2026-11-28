"""Tests for extraction modules: LayoutAnalyzer, TableExtractor, PdfDocumentReader, MediaExtractor, OcrEngine."""

from __future__ import annotations

from pathlib import Path

import pytest

from pdf2word.exceptions import EncryptedPdfError, InvalidPdfError
from pdf2word.extract.layout_analyzer import LayoutAnalyzer
from pdf2word.extract.ocr_engine import OcrEngine
from pdf2word.extract.pdf_reader import PdfDocumentReader
from pdf2word.extract.table_extractor import TableExtractor
from pdf2word.models import (
    BBox,
    ConversionOptions,
    FontStyle,
    OcrMode,
    RawLine,
    RawPageData,
    RawSpan,
    RawTextBlock,
)


class TestLayoutAnalyzer:
    """Pure-Python tests for LayoutAnalyzer using synthetic RawPageData."""

    def test_heading_detection(self, sample_raw_page: RawPageData):
        analyzer = LayoutAnalyzer(ConversionOptions(detect_headings=True))
        blocks = analyzer.analyze_page(sample_raw_page, body_font_size=11.0)

        headings = [b for b in blocks if b.heading_level is not None]
        assert any("Annual Engineering Summary" in h.text for h in headings)
        summary_heading = next(h for h in headings if "Annual Engineering Summary" in h.text)
        assert 1 <= summary_heading.heading_level <= 4

    def test_heading_detection_disabled(self, sample_raw_page: RawPageData):
        analyzer = LayoutAnalyzer(ConversionOptions(detect_headings=False))
        blocks = analyzer.analyze_page(sample_raw_page, body_font_size=11.0)

        assert all(b.heading_level is None for b in blocks)

    def test_list_detection_bullet_and_numbered(self, sample_raw_page: RawPageData):
        analyzer = LayoutAnalyzer(ConversionOptions(detect_lists=True))
        blocks = analyzer.analyze_page(sample_raw_page, body_font_size=11.0)

        bullet_blocks = [b for b in blocks if b.list_type == "bullet"]
        numbered_blocks = [
            b for b in blocks if b.list_type in ("number", "numbered", "ordered")
        ]

        assert len(bullet_blocks) >= 2
        assert any("Alpha bullet item" in b.text for b in bullet_blocks)
        assert any("Beta bullet item" in b.text for b in bullet_blocks)

        assert len(numbered_blocks) >= 2
        assert any("First numbered step" in b.text for b in numbered_blocks)
        assert any("Second numbered step" in b.text for b in numbered_blocks)

    def test_multi_column_reading_order(self, sample_raw_page: RawPageData):
        analyzer = LayoutAnalyzer(ConversionOptions())
        blocks = analyzer.analyze_page(sample_raw_page, body_font_size=11.0)
        texts = [b.text for b in blocks]
        full_text = "\n".join(texts)

        left1_pos = full_text.find("LEFT_COL_LINE_1")
        left2_pos = full_text.find("LEFT_COL_LINE_2")
        right1_pos = full_text.find("RIGHT_COL_LINE_1")
        right2_pos = full_text.find("RIGHT_COL_LINE_2")

        assert left1_pos != -1 and left2_pos != -1
        assert right1_pos != -1 and right2_pos != -1
        # Entire left column must precede right column
        assert left1_pos < left2_pos < right1_pos < right2_pos

    def test_dehyphenation_and_cjk_joining(self, sample_raw_page: RawPageData):
        analyzer = LayoutAnalyzer(ConversionOptions())
        blocks = analyzer.analyze_page(sample_raw_page, body_font_size=11.0)
        combined = "\n".join(b.text for b in blocks)

        # Latin hyphenated wrap: "implemen-" + "tation" -> "implementation"
        assert "implementation details" in combined
        assert "implemen- tation" not in combined

        # CJK wrap: no spurious space inserted between Chinese characters
        assert "这是一个中文测试段落用于验证拼接" in combined

    def test_exclude_bboxes_filters_overlapping_regions(self, sample_raw_page: RawPageData):
        analyzer = LayoutAnalyzer(ConversionOptions())
        # Exclude the borderless table region (y=415..490)
        table_exclude = [BBox(65.0, 415.0, 490.0, 490.0)]
        blocks = analyzer.analyze_page(
            sample_raw_page,
            exclude_bboxes=table_exclude,
            body_font_size=11.0,
        )
        combined = "\n".join(b.text for b in blocks)

        assert "WidgetA" not in combined
        assert "WidgetB" not in combined
        # Non-excluded content remains intact
        assert "Annual Engineering Summary" in combined

    def test_estimate_body_font_size(self, sample_raw_page: RawPageData):
        analyzer = LayoutAnalyzer(ConversionOptions())
        size = analyzer.estimate_body_font_size([sample_raw_page])
        assert size == pytest.approx(11.0, abs=0.5)


class TestTableExtractor:
    def test_disabled_returns_empty(self, sample_raw_page: RawPageData):
        extractor = TableExtractor(ConversionOptions(extract_tables=False))
        assert extractor.extract_tables(sample_raw_page) == []

    def test_heuristic_borderless_table_detection(self):
        """Synthetic borderless 4x3 tabular grid detected without fitz or pdfplumber."""
        style = FontStyle(name="Calibri", size=10.5)
        col_xs = [(60.0, 140.0), (220.0, 300.0), (380.0, 470.0)]
        rows_data = [
            ("Product", "Units", "Revenue"),
            ("Alpha", "120", "$12,000"),
            ("Beta", "85", "$8,500"),
            ("Gamma", "210", "$21,000"),
        ]
        lines: list[RawLine] = []
        for idx, values in enumerate(rows_data):
            y0 = 150.0 + idx * 20.0
            y1 = y0 + 13.0
            spans = [
                RawSpan(text=val, bbox=BBox(x0, y0, x1, y1), style=style)
                for val, (x0, x1) in zip(values, col_xs)
            ]
            lines.append(RawLine(spans=spans, bbox=BBox(60.0, y0, 470.0, y1)))

        raw_page = RawPageData(
            page_number=1,
            width=595.28,
            height=841.89,
            text_blocks=[RawTextBlock(lines=lines, bbox=BBox(60.0, 150.0, 470.0, 230.0))],
        )

        extractor = TableExtractor(ConversionOptions(extract_tables=True))
        tables = extractor.extract_tables(raw_page)

        assert len(tables) >= 1
        tbl = tables[0]
        assert tbl.rows == 4
        assert tbl.cols == 3
        cell_texts = {"".join(p.text for p in c.paragraphs).strip() for c in tbl.cells}
        assert "Product" in cell_texts
        assert "Alpha" in cell_texts
        assert "$21,000" in cell_texts
        assert len(tbl.col_widths) == 3

    def test_bordered_table_detection_on_rich_pdf(self, sample_rich_pdf: Path):
        with PdfDocumentReader(sample_rich_pdf) as reader:
            raw_page2 = reader.extract_page_raw(1)  # 0-based index 1 = page 2
            extractor = TableExtractor(ConversionOptions(extract_tables=True))
            tables = extractor.extract_tables(raw_page2)

            assert len(tables) >= 1
            tbl = tables[0]
            assert tbl.rows == 3
            assert tbl.cols == 3
            all_text = " ".join(p.text for c in tbl.cells for p in c.paragraphs)
            assert "Region" in all_text
            assert "North" in all_text
            assert "$120,000" in all_text
            assert len(tbl.col_widths) == 3


class TestPdfDocumentReader:
    def test_metadata_page_count_and_raw_extraction(self, sample_rich_pdf: Path):
        with PdfDocumentReader(sample_rich_pdf) as reader:
            assert reader.page_count == 3
            meta = reader.metadata
            assert meta.title == "Rich Sample Report"
            assert meta.author == "PDF2Word Test Suite"
            assert meta.page_count == 3

            raw_p1 = reader.extract_page_raw(0)
            assert raw_p1.page_number == 1
            assert raw_p1.width == pytest.approx(595.28, abs=1.0)
            assert raw_p1.height == pytest.approx(841.89, abs=1.0)
            assert len(raw_p1.text_blocks) > 0

            # Verify hyperlink extraction on page 1
            all_spans = [
                sp
                for blk in raw_p1.text_blocks
                for ln in blk.lines
                for sp in ln.spans
            ]
            assert any(sp.link_url == "https://example.com/docs" for sp in all_spans)

            # Verify margin estimation returns 4 sensible positive floats
            margins = reader.estimate_margins(raw_p1)
            assert len(margins) == 4
            assert all(m > 0 for m in margins)

    def test_header_footer_detection(self, sample_rich_pdf: Path):
        with PdfDocumentReader(sample_rich_pdf) as reader:
            raw_pages = [reader.extract_page_raw(i) for i in range(reader.page_count)]
            headers, footers = reader.detect_headers_footers(raw_pages)

            assert len(headers) >= 2
            assert any("Acme Technical Report" in h for h in headers.values())
            assert len(footers) >= 2
            assert any("Confidential Footer" in f for f in footers.values())

    def test_encrypted_pdf_handling(self, sample_encrypted_pdf: Path):
        # Missing password -> EncryptedPdfError
        with pytest.raises(EncryptedPdfError):
            PdfDocumentReader(sample_encrypted_pdf)

        # Wrong password -> EncryptedPdfError
        with pytest.raises(EncryptedPdfError):
            PdfDocumentReader(sample_encrypted_pdf, password="wrong_password")

        # Correct password -> succeeds and reads text
        with PdfDocumentReader(sample_encrypted_pdf, password="secret123") as reader:
            assert reader.page_count == 1
            raw = reader.extract_page_raw(0)
            text = "\n".join(b.text for b in raw.text_blocks)
            assert "Top Secret Financial Summary" in text

    def test_invalid_pdf_raises_error(self, tmp_path: Path):
        bad_file = tmp_path / "corrupted.pdf"
        bad_file.write_text("This is definitely not a valid PDF binary!", encoding="utf-8")

        with pytest.raises(InvalidPdfError):
            PdfDocumentReader(bad_file)

        missing_file = tmp_path / "does_not_exist.pdf"
        with pytest.raises((InvalidPdfError, FileNotFoundError)):
            PdfDocumentReader(missing_file)


class TestOcrEngineNeedsOcr:
    def test_never_mode(self, tiny_png_bytes: bytes):
        engine = OcrEngine(ConversionOptions(ocr_mode=OcrMode.NEVER))
        scanned_raw = RawPageData(
            page_number=1,
            width=595.28,
            height=841.89,
            text_blocks=[],
            page_image_bytes=tiny_png_bytes,
        )
        assert engine.needs_ocr(scanned_raw) is False

    def test_always_mode(self, sample_raw_page: RawPageData):
        engine = OcrEngine(ConversionOptions(ocr_mode=OcrMode.ALWAYS))
        assert engine.needs_ocr(sample_raw_page) is True

    def test_auto_mode_text_vs_scanned_synthetic(self, sample_raw_page: RawPageData, tiny_png_bytes: bytes):
        engine = OcrEngine(ConversionOptions(ocr_mode=OcrMode.AUTO))

        # Text-rich page should not need OCR
        assert engine.needs_ocr(sample_raw_page) is False

        # Empty text_blocks with page_image_bytes should trigger OCR
        scanned_raw = RawPageData(
            page_number=1,
            width=595.28,
            height=841.89,
            text_blocks=[],
            page_image_bytes=tiny_png_bytes,
        )
        assert engine.needs_ocr(scanned_raw) is True

    def test_auto_mode_on_real_scanned_pdf(self, sample_scanned_pdf: Path):
        engine = OcrEngine(ConversionOptions(ocr_mode=OcrMode.AUTO))
        with PdfDocumentReader(sample_scanned_pdf) as reader:
            raw_page = reader.extract_page_raw(0)
            assert engine.needs_ocr(raw_page) is True
