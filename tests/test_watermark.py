"""Tests for Watermark Removal (WatermarkRemover, end-to-end converter, CLI flags, app_entry)."""

from __future__ import annotations

import io
import sys
from pathlib import Path

import pytest

try:
    from tests.conftest import make_png_bytes
except ImportError:  # pragma: no cover - fallback when tests/ is on sys.path directly
    from conftest import make_png_bytes

from pdf2word import cli
from pdf2word.converter import PdfToWordConverter
from pdf2word.extract.watermark_remover import WatermarkProfile, WatermarkRemover
from pdf2word.models import (
    BBox,
    Color,
    ConversionOptions,
    FontStyle,
    ImageBlock,
    OcrMode,
    RawLine,
    RawPageData,
    RawSpan,
    RawTextBlock,
)


def _make_raw_page(
    page_number: int,
    spans: list[RawSpan],
    width: float = 595.28,
    height: float = 841.89,
) -> RawPageData:
    """Build a synthetic RawPageData where each RawSpan lives in its own RawLine/RawTextBlock."""
    blocks = [
        RawTextBlock(lines=[RawLine(spans=[sp], bbox=sp.bbox)], bbox=sp.bbox)
        for sp in spans
    ]
    return RawPageData(
        page_number=page_number,
        width=width,
        height=height,
        text_blocks=blocks,
    )


def _extract_all_text(raw_page: RawPageData) -> str:
    return "\n".join(blk.text for blk in raw_page.text_blocks)


class TestWatermarkRemoverUnit:
    """Zero-external-dependency unit tests for WatermarkRemover."""

    def test_rotated_diagonal_span_removed_body_kept(self):
        wm_span = RawSpan(
            text="Diagonal Watermark",
            bbox=BBox(140.0, 350.0, 460.0, 430.0),
            style=FontStyle(name="Helvetica", size=28.0, color=Color(60, 60, 60)),
            rotation=45.0,
        )
        body_span = RawSpan(
            text="Regular horizontal body paragraph.",
            bbox=BBox(72.0, 120.0, 420.0, 134.0),
            style=FontStyle(name="Calibri", size=11.0, color=Color(0, 0, 0)),
            rotation=0.0,
        )
        page = _make_raw_page(1, [wm_span, body_span])

        remover = WatermarkRemover(ConversionOptions(remove_watermarks=True))
        filtered, removed = remover.filter_raw_page(page)

        assert removed == 1
        text = _extract_all_text(filtered)
        assert "Regular horizontal body paragraph." in text
        assert "Diagonal Watermark" not in text

    def test_faint_light_gray_large_text_removed_dark_body_kept(self):
        faint_span = RawSpan(
            text="PROPRIETARY COPY",
            bbox=BBox(120.0, 380.0, 480.0, 425.0),
            style=FontStyle(name="Arial", size=36.0, color=Color(210, 210, 210)),
            rotation=0.0,
        )
        dark_span = RawSpan(
            text="Standard dark body text remains intact.",
            bbox=BBox(72.0, 140.0, 440.0, 154.0),
            style=FontStyle(name="Calibri", size=11.0, color=Color(20, 20, 20)),
            rotation=0.0,
        )
        page = _make_raw_page(1, [faint_span, dark_span])

        remover = WatermarkRemover(ConversionOptions(remove_watermarks=True))
        filtered, removed = remover.filter_raw_page(page)

        assert removed == 1
        text = _extract_all_text(filtered)
        assert "Standard dark body text remains intact." in text
        assert "PROPRIETARY COPY" not in text

    def test_custom_keywords_chinese_and_english_case_insensitive(self):
        spans = [
            RawSpan(
                text="本公司机密档案",
                bbox=BBox(100.0, 200.0, 300.0, 216.0),
                style=FontStyle(size=12.0, color=Color(0, 0, 0)),
            ),
            RawSpan(
                text="Strictly draft review only",
                bbox=BBox(100.0, 240.0, 320.0, 256.0),
                style=FontStyle(size=12.0, color=Color(0, 0, 0)),
            ),
            RawSpan(
                text="Publicly approved final content.",
                bbox=BBox(72.0, 120.0, 380.0, 134.0),
                style=FontStyle(size=11.0, color=Color(0, 0, 0)),
            ),
        ]
        page = _make_raw_page(1, spans)

        opts = ConversionOptions(
            remove_watermarks=True,
            watermark_keywords=["机密", "DRAFT"],
        )
        remover = WatermarkRemover(opts)
        filtered, removed = remover.filter_raw_page(page)

        assert removed == 2
        text = _extract_all_text(filtered)
        assert "Publicly approved final content." in text
        assert "机密" not in text
        assert "draft" not in text.lower()

    def test_cross_page_repeating_interior_watermark_preserves_headers_footers_and_body(self):
        pages: list[RawPageData] = []
        for idx in range(1, 4):
            spans = [
                # Top margin header (< 8% of 841.89 ~= 67pt)
                RawSpan(
                    text="Acme Annual Report 2026",
                    bbox=BBox(72.0, 24.0, 260.0, 36.0),
                    style=FontStyle(size=9.0, color=Color(80, 80, 80)),
                ),
                # Unique interior body text
                RawSpan(
                    text=f"Unique body content for section {idx}.",
                    bbox=BBox(72.0, 180.0 + idx * 15.0, 420.0, 194.0 + idx * 15.0),
                    style=FontStyle(size=11.0, color=Color(0, 0, 0)),
                ),
                # Repeating interior text watermark at identical position across all 3 pages
                RawSpan(
                    text="DO NOT DISTRIBUTE - ACME",
                    bbox=BBox(160.0, 410.0, 440.0, 426.0),
                    style=FontStyle(size=14.0, color=Color(90, 90, 90)),
                ),
                # Bottom margin footer (> 92% of 841.89 ~= 774pt)
                RawSpan(
                    text="Acme Corporate Footer",
                    bbox=BBox(72.0, 804.0, 240.0, 816.0),
                    style=FontStyle(size=9.0, color=Color(80, 80, 80)),
                ),
            ]
            pages.append(_make_raw_page(idx, spans))

        remover = WatermarkRemover(ConversionOptions(remove_watermarks=True))
        profile = remover.analyze_document(pages)

        assert profile.page_count == 3
        assert len(profile.repeated_texts) >= 1

        total_removed = 0
        for idx, page in enumerate(pages, start=1):
            filtered, removed = remover.filter_raw_page(page, profile)
            total_removed += removed
            text = _extract_all_text(filtered)
            assert "DO NOT DISTRIBUTE - ACME" not in text
            assert f"Unique body content for section {idx}." in text
            assert "Acme Annual Report 2026" in text
            assert "Acme Corporate Footer" in text

        assert total_removed == 3

    def test_repeated_image_block_filtered_or_kept_by_option(self):
        # Use vivid dark colors so only cross-page repetition triggers filtering.
        wm_png = make_png_bytes(48, 48, (30, 80, 160))
        content_png = make_png_bytes(64, 48, (20, 40, 70))

        wm_img = ImageBlock(
            data=wm_png,
            ext="png",
            width=120.0,
            height=120.0,
            bbox=BBox(200.0, 350.0, 320.0, 470.0),
            xref=42,
            content_hash="aaaa1111bbbb2222",
        )
        content_img = ImageBlock(
            data=content_png,
            ext="png",
            width=200.0,
            height=150.0,
            bbox=BBox(72.0, 140.0, 272.0, 290.0),
            xref=99,
            content_hash="cccc3333dddd4444",
        )
        raw_page = _make_raw_page(1, [])
        profile = WatermarkProfile(
            repeated_image_xrefs={42},
            repeated_image_hashes={"aaaa1111bbbb2222"},
            page_count=3,
        )

        # Enabled: repeated watermark image removed, normal image kept
        remover_on = WatermarkRemover(
            ConversionOptions(remove_watermarks=True, watermark_remove_images=True)
        )
        kept, removed = remover_on.filter_images([wm_img, content_img], raw_page, profile)
        assert removed == 1
        assert len(kept) == 1
        assert kept[0].xref == 99

        # Disabled: both images kept
        remover_off = WatermarkRemover(
            ConversionOptions(remove_watermarks=True, watermark_remove_images=False)
        )
        kept_all, removed_none = remover_off.filter_images(
            [wm_img, content_img], raw_page, profile
        )
        assert removed_none == 0
        assert len(kept_all) == 2

    def test_clean_page_image_for_ocr_suppresses_light_gray_keeps_dark_text(self):
        PILImage = pytest.importorskip("PIL.Image")

        # Synthesize a 100x60 RGB scan with dark text block and light-gray watermark block
        img = PILImage.new("RGB", (100, 60), (255, 255, 255))
        px = img.load()
        for x in range(10, 35):
            for y in range(10, 45):
                px[x, y] = (20, 20, 20)  # Dark text stroke
        for x in range(60, 88):
            for y in range(10, 45):
                px[x, y] = (210, 210, 210)  # Faint light-gray watermark

        buf = io.BytesIO()
        img.save(buf, format="PNG")
        raw_bytes = buf.getvalue()

        remover = WatermarkRemover(
            ConversionOptions(remove_watermarks=True, watermark_clean_scanned=True)
        )
        cleaned_bytes = remover.clean_page_image_for_ocr(raw_bytes)
        assert cleaned_bytes

        cleaned_img = PILImage.open(io.BytesIO(cleaned_bytes)).convert("RGB")
        dark_rgb = cleaned_img.getpixel((20, 25))
        wm_rgb = cleaned_img.getpixel((74, 25))

        assert max(dark_rgb) < 80, f"Dark text pixel should stay dark, got {dark_rgb}"
        assert wm_rgb == (255, 255, 255), f"Light-gray watermark should become white, got {wm_rgb}"

    def test_remove_watermarks_false_is_strict_noop(self):
        wm_span = RawSpan(
            text="CONFIDENTIAL DRAFT",
            bbox=BBox(140.0, 360.0, 450.0, 420.0),
            style=FontStyle(size=36.0, color=Color(215, 215, 215)),
            rotation=45.0,
            opacity=0.3,
        )
        body_span = RawSpan(
            text="Normal text.",
            bbox=BBox(72.0, 120.0, 200.0, 134.0),
        )
        page = _make_raw_page(1, [wm_span, body_span])
        img = ImageBlock(
            data=make_png_bytes(32, 32, (210, 210, 210)),
            ext="png",
            width=100.0,
            height=100.0,
            xref=7,
            content_hash="hash7",
        )
        profile = WatermarkProfile(
            repeated_texts={"confidential draft"},
            repeated_image_xrefs={7},
            repeated_image_hashes={"hash7"},
            page_count=3,
        )

        remover = WatermarkRemover(
            ConversionOptions(
                remove_watermarks=False,
                watermark_keywords=["CONFIDENTIAL"],
                watermark_remove_images=True,
            )
        )
        out_page, text_removed = remover.filter_raw_page(page, profile)
        out_imgs, img_removed = remover.filter_images([img], page, profile)

        assert text_removed == 0
        assert out_page is page
        assert "CONFIDENTIAL DRAFT" in _extract_all_text(out_page)
        assert img_removed == 0
        assert out_imgs == [img]


class TestWatermarkEndToEnd:
    def test_converter_removes_diagonal_and_keyword_watermarks(self, tmp_path: Path):
        fitz = pytest.importorskip("fitz")
        docx = pytest.importorskip("docx")

        pdf_path = tmp_path / "watermarked.pdf"
        doc = fitz.open()
        for page_idx in range(1, 3):
            page = doc.new_page(width=595.28, height=841.89)
            page.insert_text(
                (72, 100),
                f"Chapter {page_idx}: Production Design",
                fontsize=18,
                fontname="hebo",
            )
            page.insert_text(
                (72, 140),
                f"Page {page_idx} clean engineering content that must survive conversion.",
                fontsize=11,
                fontname="helv",
            )
            # Diagonal light-gray watermark (45 degrees)
            page.insert_text(
                (160, 440),
                "DIAGONAL WATERMARK",
                fontsize=36,
                fontname="hebo",
                color=(0.82, 0.82, 0.82),
                morph=(fitz.Point(160, 440), fitz.Matrix(45)),
            )
            # Horizontal custom-keyword watermark
            page.insert_text(
                (180, 520),
                "INTERNAL-WM-SECRET",
                fontsize=16,
                fontname="helv",
                color=(0.5, 0.5, 0.5),
            )
        doc.save(str(pdf_path))
        doc.close()

        out_docx = tmp_path / "cleaned.docx"
        opts = ConversionOptions(
            ocr_mode=OcrMode.NEVER,
            remove_watermarks=True,
            watermark_keywords=["INTERNAL-WM-SECRET"],
        )
        result = PdfToWordConverter(opts).convert(pdf_path, out_docx)

        assert result.success is True
        assert result.error is None
        assert result.pages_converted == 2
        assert result.watermarks_removed > 0
        assert out_docx.is_file()

        word_doc = docx.Document(str(out_docx))
        full_text = "\n".join(p.text for p in word_doc.paragraphs)
        assert "Production Design" in full_text
        assert "clean engineering content" in full_text
        assert "DIAGONAL WATERMARK" not in full_text
        assert "INTERNAL-WM-SECRET" not in full_text


class TestWatermarkCliAndPackagingEntrypoint:
    def test_cli_watermark_flags_parsing(self):
        parser = cli.build_convert_parser()
        ns = parser.parse_args(
            [
                "sample.pdf",
                "--remove-watermarks",
                "--watermark-keywords",
                "机密,DRAFT",
                "--watermark-clean-scanned",
            ]
        )
        opts = cli._options_from_args(ns)

        assert opts.remove_watermarks is True
        assert opts.watermark_keywords == ["机密", "DRAFT"]
        assert opts.watermark_clean_scanned is True
        assert opts.watermark_remove_images is True

        # Also test short flag -W and --keep-watermark-images
        ns2 = parser.parse_args(["sample.pdf", "-W", "--keep-watermark-images"])
        opts2 = cli._options_from_args(ns2)
        assert opts2.remove_watermarks is True
        assert opts2.watermark_remove_images is False

    def test_app_entry_resource_path_and_routing(self, tmp_path: Path, monkeypatch):
        from pdf2word import app_entry

        # 1. Normal (non-frozen) resource path resolution
        monkeypatch.delattr(sys, "_MEIPASS", raising=False)
        res_path = app_entry.get_resource_path("web/static")
        assert isinstance(res_path, Path)

        # 2. Frozen PyInstaller (_MEIPASS) resource path resolution
        fake_meipass = tmp_path / "meipass_bundle"
        fake_static = fake_meipass / "pdf2word" / "web" / "static"
        fake_static.mkdir(parents=True)
        monkeypatch.setattr(sys, "_MEIPASS", str(fake_meipass), raising=False)
        frozen_path = app_entry.get_resource_path("web/static")
        assert str(fake_meipass) in str(frozen_path)

        # 3. With CLI arguments -> delegates to pdf2word.cli.main
        cli_calls: list[list[str]] = []

        def _fake_cli_main(argv=None) -> int:
            cli_calls.append(list(argv or []))
            return 0

        monkeypatch.setattr("pdf2word.cli.main", _fake_cli_main)
        monkeypatch.setattr(sys, "argv", ["PDF2Word.exe", "--version"])
        try:
            rc = app_entry.main()
        except SystemExit as exc:
            rc = exc.code if isinstance(exc.code, int) else 0
        assert rc in (0, None)
        assert cli_calls == [["--version"]]

        # 4. With NO arguments -> launches Desktop GUI
        gui_called: list[bool] = []
        monkeypatch.setattr("pdf2word.gui.launch_gui", lambda: gui_called.append(True))
        monkeypatch.setattr(sys, "argv", ["PDF2Word.exe"])
        try:
            rc_gui = app_entry.main()
        except SystemExit as exc:
            rc_gui = exc.code if isinstance(exc.code, int) else 0
        assert rc_gui in (0, None)
        assert gui_called == [True]
