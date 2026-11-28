"""Tests for DocxBuilder (synthetic DocumentIR) and end-to-end PdfToWordConverter pipeline."""

from __future__ import annotations

import threading
from pathlib import Path

import pytest

from pdf2word.converter import PdfToWordConverter, convert_pdf_to_docx
from pdf2word.models import (
    Alignment,
    BBox,
    Color,
    ConversionOptions,
    ConversionProgress,
    DocumentIR,
    DocumentMetadata,
    FontStyle,
    ImageBlock,
    OcrMode,
    PageContent,
    ParagraphBlock,
    TableBlock,
    TableCell,
    TextSpan,
)
from pdf2word.writer.docx_builder import DocxBuilder


class TestDocxBuilder:
    def test_build_synthetic_document_ir(self, tmp_path: Path, tiny_png_bytes: bytes):
        docx = pytest.importorskip("docx")

        heading = ParagraphBlock(
            spans=[TextSpan(text="Synthetic Report Title", style=FontStyle(size=20.0, bold=True))],
            heading_level=1,
            alignment=Alignment.LEFT,
        )

        styled_para = ParagraphBlock(
            spans=[
                TextSpan(text="BoldText ", style=FontStyle(bold=True)),
                TextSpan(text="ItalicText ", style=FontStyle(italic=True)),
                TextSpan(
                    text="RedText ",
                    style=FontStyle(color=Color(200, 20, 20)),
                ),
                TextSpan(text="Clean\x00\x07\x0bControl\x1fEnd"),
            ],
            alignment=Alignment.LEFT,
        )

        link_para = ParagraphBlock(
            spans=[
                TextSpan(
                    text="Official Docs",
                    style=FontStyle(color=Color(0, 80, 200), underline=True),
                    link_url="https://example.org/pdf2word",
                )
            ]
        )

        bullet_para = ParagraphBlock(
            spans=[TextSpan(text="First synthetic bullet")],
            list_type="bullet",
            list_level=0,
            list_marker="•",
        )

        # 3x3 table with horizontal merge (row 0, col 0..1) and vertical merge (row 1..2, col 0)
        table = TableBlock(
            rows=3,
            cols=3,
            col_widths=[140.0, 140.0, 140.0],
            cells=[
                TableCell(
                    paragraphs=[ParagraphBlock(spans=[TextSpan(text="Merged Header", style=FontStyle(bold=True))])],
                    row=0,
                    col=0,
                    rowspan=1,
                    colspan=2,
                    bg_color=Color(230, 235, 245),
                ),
                TableCell(
                    paragraphs=[ParagraphBlock(spans=[TextSpan(text="Notes")])],
                    row=0,
                    col=2,
                    bg_color=Color(230, 235, 245),
                ),
                TableCell(
                    paragraphs=[ParagraphBlock(spans=[TextSpan(text="Group A")])],
                    row=1,
                    col=0,
                    rowspan=2,
                    colspan=1,
                ),
                TableCell(paragraphs=[ParagraphBlock(spans=[TextSpan(text="Val 1")])], row=1, col=1),
                TableCell(paragraphs=[ParagraphBlock(spans=[TextSpan(text="OK")])], row=1, col=2),
                TableCell(paragraphs=[ParagraphBlock(spans=[TextSpan(text="Val 2")])], row=2, col=1),
                TableCell(paragraphs=[ParagraphBlock(spans=[TextSpan(text="Done")])], row=2, col=2),
            ],
        )

        image = ImageBlock(
            data=tiny_png_bytes,
            ext="png",
            width=120.0,
            height=90.0,
            bbox=BBox(72, 400, 192, 490),
            alt_text="Sample chart",
        )

        page1 = PageContent(
            page_number=1,
            header_text="Synthetic Header",
            footer_text="Synthetic Footer",
            blocks=[heading, styled_para, link_para, bullet_para, table, image],
        )
        page2 = PageContent(
            page_number=2,
            header_text="Synthetic Header",
            footer_text="Synthetic Footer",
            blocks=[ParagraphBlock(spans=[TextSpan(text="Second Page Content 中文测试")])],
        )

        doc_ir = DocumentIR(
            metadata=DocumentMetadata(
                title="Synthetic IR Doc",
                author="Unit Tester",
                subject="DocxBuilder Verification",
                page_count=2,
            ),
            pages=[page1, page2],
        )

        out_path = tmp_path / "synthetic_out.docx"
        builder = DocxBuilder(ConversionOptions())
        saved = builder.build(doc_ir, out_path)

        assert saved == out_path
        assert out_path.is_file()
        assert out_path.stat().st_size > 0

        # Verify generated .docx structure with python-docx
        doc = docx.Document(str(out_path))
        assert doc.core_properties.title == "Synthetic IR Doc"
        assert doc.core_properties.author == "Unit Tester"
        assert doc.core_properties.subject == "DocxBuilder Verification"

        # Heading verification
        heading_paras = [p for p in doc.paragraphs if "Synthetic Report Title" in p.text]
        assert len(heading_paras) == 1
        assert heading_paras[0].style.name.startswith("Heading")

        # Bold, italic, color runs & XML control-character sanitization
        styled_matches = [p for p in doc.paragraphs if "BoldText" in p.text]
        assert len(styled_matches) == 1
        sp = styled_matches[0]
        assert any(r.bold and "BoldText" in r.text for r in sp.runs)
        assert any(r.italic and "ItalicText" in r.text for r in sp.runs)
        assert any(
            r.font.color is not None
            and r.font.color.rgb is not None
            and str(r.font.color.rgb).upper() == "C81414"
            and "RedText" in r.text
            for r in sp.runs
        )
        assert "Clean" in sp.text and "Control" in sp.text and "End" in sp.text
        for ctrl in ("\x00", "\x07", "\x0b", "\x1f"):
            assert ctrl not in sp.text

        # Hyperlink XML present
        xml_str = doc.element.xml
        assert "hyperlink" in xml_str

        # Table and merged cells verification
        assert len(doc.tables) == 1
        t = doc.tables[0]
        assert len(t.rows) == 3
        assert len(t.columns) == 3
        assert "Merged Header" in t.cell(0, 0).text
        assert t.cell(0, 0)._tc is t.cell(0, 1)._tc  # horizontal colspan=2
        assert t.cell(1, 0)._tc is t.cell(2, 0)._tc  # vertical rowspan=2
        assert "Val 1" in t.cell(1, 1).text
        assert "Done" in t.cell(2, 2).text

        # Embedded image verification
        assert len(doc.inline_shapes) >= 1

        # Header/footer & page 2 verification
        header_txt = " ".join(p.text for p in doc.sections[0].header.paragraphs)
        footer_txt = " ".join(p.text for p in doc.sections[0].footer.paragraphs)
        assert "Synthetic Header" in header_txt
        assert "Synthetic Footer" in footer_txt
        assert any("Second Page Content" in p.text for p in doc.paragraphs)

    def test_long_academic_metadata_truncated_to_255_chars(self, tmp_path: Path):
        """Regression test for academic PDFs storing >255-char abstracts in core_properties."""
        docx = pytest.importorskip("docx")

        long_title = (
            "Comprehensive\xa0Meta-Analysis\x00 of Environmental\x0b Exposure "
            + "and Ecosystem Resilience Across Global Watersheds " * 15
        )
        long_author = (
            "Alice\xa0Smith; Bob\x07Jones; "
            + "Collaborating International Research Consortium Member " * 12
        )
        long_subject = (
            "Doi: 10.1093/inteam/vjaf130\xa0Integrated Environmental Assessment and Management, "
            "22, 2, 2026\xa0Publication Date: 18/09/2025\xa0Abstract\x00\x0b\x1f "
            + "Quantitative ecological risk modeling across multi-decadal datasets. " * 25
        )
        assert len(long_title) > 500
        assert len(long_author) > 500
        assert len(long_subject) > 1400

        doc_ir = DocumentIR(
            metadata=DocumentMetadata(
                title=long_title,
                author=long_author,
                subject=long_subject,
                page_count=1,
            ),
            pages=[
                PageContent(
                    page_number=1,
                    blocks=[
                        ParagraphBlock(
                            spans=[TextSpan(text="Academic body paragraph survives metadata truncation.")]
                        )
                    ],
                )
            ],
        )

        out_path = tmp_path / "academic_long_meta.docx"
        saved = DocxBuilder(ConversionOptions()).build(doc_ir, out_path)
        assert saved == out_path
        assert out_path.is_file()

        doc = docx.Document(str(out_path))
        for prop_val in (
            doc.core_properties.title,
            doc.core_properties.author,
            doc.core_properties.subject,
        ):
            assert prop_val
            assert len(prop_val) <= 255
            for ctrl in ("\x00", "\x07", "\x0b", "\x1f"):
                assert ctrl not in prop_val

        assert "10.1093/inteam/vjaf130" in doc.core_properties.subject
        assert any("Academic body paragraph" in p.text for p in doc.paragraphs)

    def test_out_of_range_geometry_font_sizes_and_malformed_hyperlinks(self, tmp_path: Path):
        """Regression test ensuring extreme geometry, font sizes, and dirty URLs never crash DocxBuilder."""
        docx = pytest.importorskip("docx")

        messy_blocks = [
            ParagraphBlock(
                spans=[
                    TextSpan(text="NegativeSize ", style=FontStyle(size=-5.0)),
                    TextSpan(text="ZeroSize ", style=FontStyle(size=0.0)),
                    TextSpan(text="HugeSize ", style=FontStyle(size=9999.0)),
                    TextSpan(text="Dirty\x00\x08\x0cText\x1fOk"),
                ],
                space_before=-25.0,
                space_after=5000.0,
                left_indent=-100.0,
                first_line_indent=5000.0,
                line_spacing=-2.0,
            ),
            ParagraphBlock(
                spans=[
                    TextSpan(text="WhitespaceLink ", link_url="   "),
                    TextSpan(text="ControlUrl ", link_url="https://example.org/a\x00\x0b?x=1"),
                    TextSpan(text="AnchorLink ", link_url="#section-2"),
                    TextSpan(text="ValidDoi", link_url="https://doi.org/10.1093/inteam/vjaf130"),
                ],
                line_spacing=999.0,
            ),
            # Degenerate zero-dimension table and invalid column widths
            TableBlock(rows=0, cols=0, cells=[]),
            TableBlock(
                rows=2,
                cols=2,
                col_widths=[0.0, -10.0],
                cells=[
                    TableCell(
                        paragraphs=[ParagraphBlock(spans=[TextSpan(text="Cell\x00A")])],
                        row=0,
                        col=0,
                    ),
                    TableCell(
                        paragraphs=[ParagraphBlock(spans=[TextSpan(text="CellB")])],
                        row=1,
                        col=1,
                    ),
                ],
            ),
        ]

        page1 = PageContent(
            page_number=1,
            width=5000.0,
            height=3000.0,
            margin_top=-50.0,
            margin_bottom=9999.0,
            margin_left=4000.0,
            margin_right=-10.0,
            header_text="Hdr\x00\x0bClean",
            footer_text="Ftr\x1fClean",
            blocks=messy_blocks,
        )
        page2 = PageContent(
            page_number=2,
            width=0.0,
            height=-10.0,
            margin_top=500.0,
            margin_bottom=500.0,
            margin_left=500.0,
            margin_right=500.0,
            blocks=[ParagraphBlock(spans=[TextSpan(text="Recovered second page.")])],
        )

        doc_ir = DocumentIR(
            metadata=DocumentMetadata(title="Edge\x00Case", page_count=2),
            pages=[page1, page2],
        )

        out_path = tmp_path / "messy_edge_cases.docx"
        saved = DocxBuilder(ConversionOptions()).build(doc_ir, out_path)
        assert saved == out_path
        assert out_path.is_file()

        doc = docx.Document(str(out_path))
        full_text = "\n".join(p.text for p in doc.paragraphs)
        assert "NegativeSize" in full_text
        assert "HugeSize" in full_text
        assert "Dirty" in full_text and "Text" in full_text
        assert "Recovered second page." in full_text
        for ctrl in ("\x00", "\x08", "\x0c", "\x1f"):
            assert ctrl not in full_text
        assert len(doc.tables) == 1


class TestConverterPipeline:
    def test_end_to_end_single_conversion(self, sample_rich_pdf: Path, tmp_path: Path):
        docx = pytest.importorskip("docx")

        out_docx = tmp_path / "rich_converted.docx"
        converter = PdfToWordConverter(ConversionOptions(ocr_mode=OcrMode.NEVER))
        result = converter.convert(sample_rich_pdf, out_docx)

        assert result.success is True
        assert result.error is None
        assert result.pages_converted == 3
        assert result.tables_extracted >= 1
        assert result.images_extracted >= 1
        assert out_docx.is_file()

        doc = docx.Document(str(out_docx))
        full_text = "\n".join(p.text for p in doc.paragraphs)
        assert "Executive Overview" in full_text
        assert "Visual Appendix" in full_text
        assert len(doc.tables) >= 1
        assert len(doc.inline_shapes) >= 1

    def test_page_range_subset_conversion(self, sample_rich_pdf: Path, tmp_path: Path):
        docx = pytest.importorskip("docx")

        out_docx = tmp_path / "subset.docx"
        result = convert_pdf_to_docx(
            sample_rich_pdf,
            out_docx,
            pages="1,3",
            ocr_mode=OcrMode.NEVER,
        )

        assert result.success is True
        assert result.pages_converted == 2
        assert out_docx.is_file()

        doc = docx.Document(str(out_docx))
        full_text = "\n".join(p.text for p in doc.paragraphs)
        assert "Executive Overview" in full_text
        assert "Visual Appendix" in full_text
        assert "Quarterly Metrics" not in full_text

    def test_progress_callback_invoked(self, sample_rich_pdf: Path, tmp_path: Path):
        pytest.importorskip("docx")

        events: list[ConversionProgress] = []
        out_docx = tmp_path / "progress.docx"
        converter = PdfToWordConverter(ConversionOptions(ocr_mode=OcrMode.NEVER))
        result = converter.convert(
            sample_rich_pdf,
            out_docx,
            progress_callback=events.append,
        )

        assert result.success is True
        assert len(events) >= 3
        stages = {e.stage for e in events}
        assert "extract" in stages
        assert any(s in stages for s in ("write", "done"))
        assert all(0.0 <= e.percent <= 100.0 for e in events)

    def test_cancellation_via_event(self, sample_rich_pdf: Path, tmp_path: Path):
        cancel_event = threading.Event()
        cancel_event.set()  # Pre-cancelled before conversion begins

        out_docx = tmp_path / "cancelled.docx"
        converter = PdfToWordConverter(ConversionOptions(ocr_mode=OcrMode.NEVER))
        result = converter.convert(
            sample_rich_pdf,
            out_docx,
            cancel_event=cancel_event,
        )

        assert result.success is False
        assert result.error is not None
        assert not out_docx.exists()

    def test_batch_conversion(self, sample_rich_pdf: Path, tmp_path: Path):
        pytest.importorskip("docx")

        in_dir = tmp_path / "batch_in"
        out_dir = tmp_path / "batch_out"
        in_dir.mkdir()

        pdf_a = in_dir / "doc_a.pdf"
        pdf_b = in_dir / "doc_b.pdf"
        raw_bytes = sample_rich_pdf.read_bytes()
        pdf_a.write_bytes(raw_bytes)
        pdf_b.write_bytes(raw_bytes)

        batch_events: list[tuple[int, int, bool]] = []
        converter = PdfToWordConverter(ConversionOptions(ocr_mode=OcrMode.NEVER))
        results = converter.convert_batch(
            [pdf_a, pdf_b],
            output_dir=out_dir,
            max_workers=2,
            base_input_dir=in_dir,
            progress_callback=lambda done, total, res: batch_events.append((done, total, res.success)),
        )

        assert len(results) == 2
        assert all(r.success for r in results)
        assert Path(results[0].input_path) == pdf_a
        assert Path(results[1].input_path) == pdf_b
        assert (out_dir / "doc_a.docx").is_file()
        assert (out_dir / "doc_b.docx").is_file()
        assert len(batch_events) == 2
