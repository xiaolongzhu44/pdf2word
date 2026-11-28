"""Word (.docx) document builder converting DocumentIR into styled OOXML."""

from __future__ import annotations

import io
import logging
import math
from pathlib import Path
from typing import Optional

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from pdf2word.exceptions import RenderError
from pdf2word.models import (
    Alignment,
    ConversionOptions,
    DocumentIR,
    FontStyle,
    ImageBlock,
    PageContent,
    ParagraphBlock,
    TableBlock,
)
from pdf2word.utils import clamp, pt_to_inches
from pdf2word.writer.styles import (
    CORE_PROPERTY_MAX_LENGTH,
    add_hyperlink,
    configure_document_styles,
    configure_fixed_table_layout,
    resolve_fonts,
    sanitize_core_property,
    sanitize_xml_text,
    set_cell_borders,
    set_cell_margins,
    set_cell_shading,
    set_cell_vertical_align,
    set_cell_width_dxa,
    set_run_fonts,
)

try:
    from PIL import Image as PILImage
except ImportError:  # pragma: no cover - Pillow is a core dependency, guard anyway
    PILImage = None  # type: ignore[assignment]

logger = logging.getLogger(__name__)

_ALIGNMENT_MAP: dict[Alignment, WD_ALIGN_PARAGRAPH] = {
    Alignment.LEFT: WD_ALIGN_PARAGRAPH.LEFT,
    Alignment.CENTER: WD_ALIGN_PARAGRAPH.CENTER,
    Alignment.RIGHT: WD_ALIGN_PARAGRAPH.RIGHT,
    Alignment.JUSTIFY: WD_ALIGN_PARAGRAPH.JUSTIFY,
}

# Image formats natively accepted by python-docx without re-encoding.
_DOCX_NATIVE_IMAGE_FORMATS: set[str] = {"PNG", "JPEG", "BMP", "GIF", "TIFF"}

# Threshold in points above which page dimension changes warrant a new section.
_SECTION_SIZE_TOLERANCE_PT: float = 18.0

# Word OOXML section limits: 0.1..22 inches (7.2..1584 pt). Use 72..1584 pt for safety.
_MIN_PAGE_DIM_PT: float = 72.0
_MAX_PAGE_DIM_PT: float = 1584.0
_MIN_CONTENT_DIM_PT: float = 36.0

# Word hard-limits tables to 63 columns.
_MAX_WORD_TABLE_COLS: int = 63


def _safe_float(value: object, default: float) -> float:
    """Return *value* as a finite float, or *default* on None/bool/NaN/Inf."""
    if value is None or isinstance(value, bool):
        return default
    try:
        num = float(value)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return default
    return num if math.isfinite(num) else default


class DocxBuilder:
    """Renders a :class:`DocumentIR` intermediate representation into a ``.docx`` file."""

    def __init__(self, options: Optional[ConversionOptions] = None) -> None:
        self.options: ConversionOptions = options or ConversionOptions()

    def build(self, doc_ir: DocumentIR, output_path: str | Path) -> Path:
        """Build and write a ``.docx`` document from *doc_ir* to *output_path*.

        Returns:
            Resolved :class:`Path` pointing to the saved ``.docx`` file.

        Raises:
            RenderError: If document creation or saving fails.
        """
        out_path = Path(output_path)
        try:
            doc = Document()
            configure_document_styles(doc, self.options)
            self._apply_metadata(doc, doc_ir)

            prev_size: Optional[tuple[float, float]] = None
            prev_header: Optional[str] = None
            prev_footer: Optional[str] = None
            current_section = doc.sections[0]

            for page_idx, page in enumerate(doc_ir.pages):
                page_w, page_h, m_top, m_bottom, m_left, m_right = (
                    self._normalized_page_geometry(page)
                )

                if page_idx == 0:
                    self._configure_section(
                        current_section, page_w, page_h, m_top, m_bottom, m_left, m_right
                    )
                    if self.options.preserve_headers_footers:
                        self._apply_header_footer(
                            current_section, page.header_text, page.footer_text
                        )
                        prev_header = page.header_text
                        prev_footer = page.footer_text
                else:
                    assert prev_size is not None
                    if self._section_geometry_changed(prev_size, (page_w, page_h)):
                        current_section = doc.add_section(WD_SECTION.NEW_PAGE)
                        self._configure_section(
                            current_section,
                            page_w,
                            page_h,
                            m_top,
                            m_bottom,
                            m_left,
                            m_right,
                        )
                        if self.options.preserve_headers_footers:
                            self._apply_header_footer(
                                current_section, page.header_text, page.footer_text
                            )
                            prev_header = page.header_text
                            prev_footer = page.footer_text
                    else:
                        if self.options.keep_page_breaks:
                            doc.add_page_break()
                        # If cover page lacked a header/footer that later pages carry, populate it.
                        if self.options.preserve_headers_footers:
                            if not prev_header and page.header_text:
                                self._apply_header_footer(
                                    current_section, page.header_text, None
                                )
                                prev_header = page.header_text
                            if not prev_footer and page.footer_text:
                                self._apply_header_footer(
                                    current_section, None, page.footer_text
                                )
                                prev_footer = page.footer_text

                prev_size = (page_w, page_h)
                content_w = max(_MIN_CONTENT_DIM_PT, page_w - m_left - m_right)
                content_h = max(_MIN_CONTENT_DIM_PT, page_h - m_top - m_bottom)

                self._render_page_blocks(doc, page, content_w, content_h)

            out_path.parent.mkdir(parents=True, exist_ok=True)
            doc.save(str(out_path))
            return out_path
        except RenderError:
            raise
        except Exception as exc:
            raise RenderError(
                f"Failed to build Word document '{out_path}': {exc}"
            ) from exc

    # ------------------------------------------------------------------
    # Document metadata & page/section geometry
    # ------------------------------------------------------------------

    @staticmethod
    def _apply_metadata(doc: Document, doc_ir: DocumentIR) -> None:
        meta = getattr(doc_ir, "metadata", None)
        if meta is None:
            return
        props = doc.core_properties
        for prop_name in ("title", "author", "subject"):
            raw_value = getattr(meta, prop_name, None)
            clean_value = sanitize_core_property(
                raw_value, max_length=CORE_PROPERTY_MAX_LENGTH
            )
            if not clean_value:
                continue
            try:
                setattr(props, prop_name, clean_value)
            except Exception as exc:
                logger.warning(
                    "Skipping invalid document core property '%s': %s",
                    prop_name,
                    exc,
                )

    @staticmethod
    def _normalized_page_geometry(
        page: PageContent,
    ) -> tuple[float, float, float, float, float, float]:
        """Return safe ``(width, height, top, bottom, left, right)`` in points.

        Enforces Microsoft Word's 22-inch (1584 pt) page dimension ceiling and
        guarantees strictly positive printable content width and height.
        """
        raw_w = _safe_float(page.width, 595.28)
        raw_h = _safe_float(page.height, 841.89)
        width = raw_w if raw_w >= _MIN_PAGE_DIM_PT else 595.28
        height = raw_h if raw_h >= _MIN_PAGE_DIM_PT else 841.89

        # Scale oversized pages proportionally so they fit within Word's 22-inch limit.
        max_dim = max(width, height)
        if max_dim > _MAX_PAGE_DIM_PT:
            scale = _MAX_PAGE_DIM_PT / max_dim
            width = max(_MIN_PAGE_DIM_PT, width * scale)
            height = max(_MIN_PAGE_DIM_PT, height * scale)
        width = clamp(width, _MIN_PAGE_DIM_PT, _MAX_PAGE_DIM_PT)
        height = clamp(height, _MIN_PAGE_DIM_PT, _MAX_PAGE_DIM_PT)

        max_h_margin = max(
            6.0, min(width * 0.4, (width - _MIN_CONTENT_DIM_PT) / 2.0)
        )
        max_v_margin = max(
            6.0, min(height * 0.4, (height - _MIN_CONTENT_DIM_PT) / 2.0)
        )
        min_h_margin = min(12.0, max_h_margin)
        min_v_margin = min(12.0, max_v_margin)

        m_top = clamp(_safe_float(page.margin_top, 72.0), min_v_margin, max_v_margin)
        m_bottom = clamp(
            _safe_float(page.margin_bottom, 72.0), min_v_margin, max_v_margin
        )
        m_left = clamp(_safe_float(page.margin_left, 72.0), min_h_margin, max_h_margin)
        m_right = clamp(
            _safe_float(page.margin_right, 72.0), min_h_margin, max_h_margin
        )
        return width, height, m_top, m_bottom, m_left, m_right

    @staticmethod
    def _section_geometry_changed(
        prev_size: tuple[float, float],
        new_size: tuple[float, float],
    ) -> bool:
        pw, ph = prev_size
        nw, nh = new_size
        if (pw > ph) != (nw > nh):
            return True
        return (
            abs(pw - nw) > _SECTION_SIZE_TOLERANCE_PT
            or abs(ph - nh) > _SECTION_SIZE_TOLERANCE_PT
        )

    @staticmethod
    def _configure_section(
        section,
        width_pt: float,
        height_pt: float,
        margin_top_pt: float,
        margin_bottom_pt: float,
        margin_left_pt: float,
        margin_right_pt: float,
    ) -> None:
        section.orientation = (
            WD_ORIENT.LANDSCAPE if width_pt > height_pt else WD_ORIENT.PORTRAIT
        )
        section.page_width = Inches(pt_to_inches(width_pt))
        section.page_height = Inches(pt_to_inches(height_pt))
        section.top_margin = Inches(pt_to_inches(margin_top_pt))
        section.bottom_margin = Inches(pt_to_inches(margin_bottom_pt))
        section.left_margin = Inches(pt_to_inches(margin_left_pt))
        section.right_margin = Inches(pt_to_inches(margin_right_pt))
        section.header_distance = Inches(
            pt_to_inches(clamp(margin_top_pt * 0.5, 6.0, 36.0))
        )
        section.footer_distance = Inches(
            pt_to_inches(clamp(margin_bottom_pt * 0.5, 6.0, 36.0))
        )

    def _apply_header_footer(
        self,
        section,
        header_text: Optional[str],
        footer_text: Optional[str],
    ) -> None:
        latin_font = self.options.default_latin_font or "Calibri"
        cjk_font = self.options.default_cjk_font or "Microsoft YaHei"

        if header_text:
            clean_hdr = sanitize_xml_text(header_text).strip()
            if clean_hdr:
                header = section.header
                header.is_linked_to_previous = False
                p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
                p.text = ""
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(clean_hdr)
                set_run_fonts(run, latin_font, cjk_font)
                run.font.size = Pt(9.0)
                run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

        if footer_text:
            clean_ftr = sanitize_xml_text(footer_text).strip()
            if clean_ftr:
                footer = section.footer
                footer.is_linked_to_previous = False
                p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
                p.text = ""
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(clean_ftr)
                set_run_fonts(run, latin_font, cjk_font)
                run.font.size = Pt(9.0)
                run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    # ------------------------------------------------------------------
    # Page block rendering
    # ------------------------------------------------------------------

    def _render_page_blocks(
        self,
        doc: Document,
        page: PageContent,
        content_width_pt: float,
        content_height_pt: float,
    ) -> None:
        blocks = page.blocks
        for idx, block in enumerate(blocks):
            if isinstance(block, ParagraphBlock):
                self._render_paragraph(doc, block, content_width_pt)
            elif isinstance(block, TableBlock):
                self._render_table(doc, block, content_width_pt)
                # Prevent Word from coalescing two immediately adjacent tables.
                if idx + 1 < len(blocks) and isinstance(blocks[idx + 1], TableBlock):
                    spacer = doc.add_paragraph()
                    spacer.paragraph_format.space_before = Pt(0)
                    spacer.paragraph_format.space_after = Pt(4)
            elif isinstance(block, ImageBlock):
                self._render_image(doc, block, content_width_pt, content_height_pt)

    # ------------------------------------------------------------------
    # Paragraph rendering
    # ------------------------------------------------------------------

    @staticmethod
    def _has_style(doc: Document, style_name: str) -> bool:
        try:
            _ = doc.styles[style_name]
            return True
        except KeyError:
            return False

    def _render_paragraph(
        self,
        doc: Document,
        block: ParagraphBlock,
        max_width_pt: float,
    ) -> None:
        p = doc.add_paragraph()
        self._populate_paragraph(doc, p, block, max_width_pt, in_table=False)

    def _populate_paragraph(
        self,
        doc: Document,
        paragraph,
        block: ParagraphBlock,
        max_width_pt: float,
        in_table: bool = False,
    ) -> None:
        fallback_list_prefix: Optional[str] = None
        is_heading = False

        # 1. Style selection: Heading > List > Normal.
        if block.heading_level is not None and not in_table:
            raw_level = _safe_float(block.heading_level, 0.0)
            if raw_level >= 1.0:
                level = int(clamp(raw_level, 1.0, 6.0))
                style_name = f"Heading {level}"
                if self._has_style(doc, style_name):
                    paragraph.style = doc.styles[style_name]
                    is_heading = True
        elif block.list_type:
            lt = str(block.list_type).strip().lower()
            if lt in ("bullet", "unordered", "ul", "disc"):
                target_style = "List Bullet"
                default_marker = "•"
            else:
                target_style = "List Number"
                default_marker = "1."

            if self._has_style(doc, target_style):
                paragraph.style = doc.styles[target_style]
            else:
                marker = sanitize_xml_text(block.list_marker or default_marker).strip()
                if marker:
                    fallback_list_prefix = f"{marker} "

        # 2. Paragraph formatting: alignment, spacing, indents.
        pf = paragraph.paragraph_format
        pf.alignment = _ALIGNMENT_MAP.get(block.alignment, WD_ALIGN_PARAGRAPH.LEFT)

        space_before = _safe_float(block.space_before, -1.0)
        if space_before >= 0.0:
            if not is_heading or space_before > 0.0:
                pf.space_before = Pt(clamp(space_before, 0.0, 144.0))
        elif block.space_before is not None and not is_heading:
            pf.space_before = Pt(0.0)

        space_after = _safe_float(block.space_after, -1.0)
        if not is_heading:
            if space_after >= 0.0:
                max_after = 24.0 if in_table else 144.0
                pf.space_after = Pt(clamp(space_after, 0.0, max_after))
            elif block.space_after is not None:
                pf.space_after = Pt(0.0)
        elif space_after > 0.0:
            pf.space_after = Pt(clamp(space_after, 0.0, 72.0))

        line_spacing = _safe_float(block.line_spacing, 0.0)
        if line_spacing > 0.0:
            if line_spacing <= 4.0:
                pf.line_spacing = float(clamp(line_spacing, 0.5, 4.0))
            else:
                pf.line_spacing = Pt(clamp(line_spacing, 6.0, 144.0))

        # Left indent (plus nested list indentation when list_level > 0).
        effective_left_indent = max(0.0, _safe_float(block.left_indent, 0.0))
        safe_list_level = int(clamp(_safe_float(block.list_level, 0.0), 0.0, 10.0))
        if block.list_type and safe_list_level > 0:
            effective_left_indent = max(
                effective_left_indent, 18.0 * float(safe_list_level)
            )
        if effective_left_indent > 0.0:
            pf.left_indent = Pt(
                clamp(effective_left_indent, 0.0, max(18.0, max_width_pt * 0.6))
            )

        first_line_indent = _safe_float(block.first_line_indent, 0.0)
        if first_line_indent != 0.0 and not block.list_type:
            limit = max(18.0, max_width_pt * 0.5)
            pf.first_line_indent = Pt(clamp(first_line_indent, -limit, limit))

        # 3. Render spans (with optional fallback list marker).
        if fallback_list_prefix:
            marker_run = paragraph.add_run(fallback_list_prefix)
            set_run_fonts(
                marker_run,
                self.options.default_latin_font or "Calibri",
                self.options.default_cjk_font or "Microsoft YaHei",
            )

        for span in block.spans:
            clean_text = sanitize_xml_text(span.text)
            if not clean_text:
                continue

            style = span.style or FontStyle()
            if span.link_url:
                add_hyperlink(paragraph, clean_text, span.link_url, style, self.options)
                continue

            run = paragraph.add_run(clean_text)
            latin_font, cjk_font = resolve_fonts(style.name, clean_text, self.options)
            set_run_fonts(run, latin_font, cjk_font)

            if style.bold:
                run.bold = True
            elif not is_heading:
                run.bold = False

            if style.italic:
                run.italic = True
            elif not is_heading:
                run.italic = False

            if style.underline:
                run.underline = True
            if style.strikethrough:
                run.font.strike = True

            if style.superscript:
                run.font.superscript = True
            elif style.subscript:
                run.font.subscript = True

            font_size_pt = _safe_float(style.size, 0.0)
            if font_size_pt > 0.0:
                run.font.size = Pt(clamp(font_size_pt, 1.0, 144.0))

            if style.color is not None:
                r = int(clamp(_safe_float(style.color.r, 0.0), 0.0, 255.0))
                g = int(clamp(_safe_float(style.color.g, 0.0), 0.0, 255.0))
                b = int(clamp(_safe_float(style.color.b, 0.0), 0.0, 255.0))
                run.font.color.rgb = RGBColor(r, g, b)

    # ------------------------------------------------------------------
    # Table rendering
    # ------------------------------------------------------------------

    @staticmethod
    def _compute_column_widths(
        table_block: TableBlock,
        content_width_pt: float,
        cols: int,
    ) -> list[float]:
        safe_content_w = max(_MIN_CONTENT_DIM_PT, _safe_float(content_width_pt, 450.0))
        raw = table_block.col_widths or []
        valid_raw = [
            _safe_float(w, 0.0) for w in raw[:cols]
        ]
        if len(valid_raw) == cols and all(w > 0.0 for w in valid_raw):
            widths = valid_raw
            total = sum(widths)
            if total > safe_content_w:
                scale = safe_content_w / total
                widths = [w * scale for w in widths]
        else:
            widths = [safe_content_w / cols] * cols

        # Enforce sensible minimum width per column while staying within content width.
        min_col_pt = min(18.0, safe_content_w / max(1, cols))
        widths = [max(min_col_pt, w) for w in widths]
        total = sum(widths)
        if total > safe_content_w and total > 0.0:
            scale = safe_content_w / total
            widths = [w * scale for w in widths]
        return widths

    def _render_table(
        self,
        doc: Document,
        table_block: TableBlock,
        content_width_pt: float,
    ) -> None:
        rows = int(table_block.rows or 0)
        cols = min(int(table_block.cols or 0), _MAX_WORD_TABLE_COLS)
        if rows <= 0 or cols <= 0:
            return

        docx_table = doc.add_table(rows=rows, cols=cols)
        docx_table.alignment = WD_TABLE_ALIGNMENT.LEFT
        docx_table.autofit = False

        col_widths_pt = self._compute_column_widths(table_block, content_width_pt, cols)
        configure_fixed_table_layout(docx_table, col_widths_pt)

        for col_idx, width_pt in enumerate(col_widths_pt):
            docx_table.columns[col_idx].width = Pt(width_pt)

        occupied: set[tuple[int, int]] = set()
        sorted_cells = sorted(
            table_block.cells or [], key=lambda c: (int(c.row), int(c.col))
        )

        for cell_ir in sorted_cells:
            r0, c0 = int(cell_ir.row), int(cell_ir.col)
            if not (0 <= r0 < rows and 0 <= c0 < cols):
                continue
            if (r0, c0) in occupied:
                continue

            rowspan = max(1, int(cell_ir.rowspan or 1))
            colspan = max(1, int(cell_ir.colspan or 1))
            desired_r1 = min(rows - 1, r0 + rowspan - 1)
            desired_c1 = min(cols - 1, c0 + colspan - 1)

            # Shrink merge rectangle if any slot inside is already occupied.
            r1, c1 = self._safe_merge_bounds(r0, c0, desired_r1, desired_c1, occupied)

            start_cell = docx_table.cell(r0, c0)
            if r1 > r0 or c1 > c0:
                try:
                    target_cell = start_cell.merge(docx_table.cell(r1, c1))
                except Exception as exc:
                    logger.warning(
                        "Skipping invalid cell merge (%d,%d)->(%d,%d): %s",
                        r0,
                        c0,
                        r1,
                        c1,
                        exc,
                    )
                    target_cell = start_cell
                    r1, c1 = r0, c0
            else:
                target_cell = start_cell

            for rr in range(r0, r1 + 1):
                for cc in range(c0, c1 + 1):
                    occupied.add((rr, cc))

            span_width_pt = sum(col_widths_pt[c0 : c1 + 1])
            set_cell_width_dxa(target_cell, int(round(span_width_pt * 20.0)))
            set_cell_borders(
                target_cell,
                top=bool(cell_ir.border_top),
                bottom=bool(cell_ir.border_bottom),
                left=bool(cell_ir.border_left),
                right=bool(cell_ir.border_right),
            )
            if cell_ir.bg_color is not None:
                set_cell_shading(target_cell, cell_ir.bg_color)
            set_cell_margins(target_cell)
            set_cell_vertical_align(target_cell, cell_ir.vertical_align)

            cell_max_w = max(20.0, span_width_pt - 10.0)
            if cell_ir.paragraphs:
                for p_idx, p_block in enumerate(cell_ir.paragraphs):
                    p = (
                        target_cell.paragraphs[0]
                        if p_idx == 0 and target_cell.paragraphs
                        else target_cell.add_paragraph()
                    )
                    if p_idx == 0:
                        p.text = ""
                    self._populate_paragraph(
                        doc, p, p_block, max_width_pt=cell_max_w, in_table=True
                    )

        # Ensure any cells not explicitly listed in table_block.cells still have clean geometry/borders.
        for r in range(rows):
            for c in range(cols):
                if (r, c) in occupied:
                    continue
                cell = docx_table.cell(r, c)
                set_cell_width_dxa(cell, int(round(col_widths_pt[c] * 20.0)))
                set_cell_borders(cell, top=True, bottom=True, left=True, right=True)
                set_cell_margins(cell)
                set_cell_vertical_align(cell, "center")

    @staticmethod
    def _safe_merge_bounds(
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        occupied: set[tuple[int, int]],
    ) -> tuple[int, int]:
        """Shrink ``(r1, c1)`` if needed so the rectangle does not overlap *occupied*."""
        # First shrink columns along the starting row.
        safe_c1 = c0
        for cc in range(c0, c1 + 1):
            if (r0, cc) in occupied:
                break
            safe_c1 = cc

        # Then expand rows downward as long as the full row segment is free.
        safe_r1 = r0
        for rr in range(r0 + 1, r1 + 1):
            if any((rr, cc) in occupied for cc in range(c0, safe_c1 + 1)):
                break
            safe_r1 = rr

        return safe_r1, safe_c1

    # ------------------------------------------------------------------
    # Image rendering
    # ------------------------------------------------------------------

    @staticmethod
    def _prepare_image_bytes(
        img_block: ImageBlock,
    ) -> Optional[tuple[bytes, Optional[int], Optional[int]]]:
        """Validate image bytes and re-encode unsupported formats to PNG."""
        if not img_block.data:
            return None

        if PILImage is None:
            return img_block.data, None, None

        try:
            with PILImage.open(io.BytesIO(img_block.data)) as pil_img:
                pil_img.load()
                px_w, px_h = pil_img.size
                if px_w <= 0 or px_h <= 0:
                    return None
                fmt = (pil_img.format or "").upper()
                mode = pil_img.mode
                if fmt in _DOCX_NATIVE_IMAGE_FORMATS and mode not in ("CMYK", "YCbCr", "LAB"):
                    return img_block.data, px_w, px_h

                # Convert unsupported formats (e.g., WEBP, JP2, CMYK) to PNG.
                converted = pil_img.convert("RGBA" if "A" in mode else "RGB")
                buf = io.BytesIO()
                converted.save(buf, format="PNG")
                return buf.getvalue(), px_w, px_h
        except Exception as exc:
            logger.warning("Skipping corrupt or unreadable image block: %s", exc)
            return None

    def _render_image(
        self,
        doc: Document,
        img_block: ImageBlock,
        content_width_pt: float,
        content_height_pt: float,
    ) -> None:
        prepared = self._prepare_image_bytes(img_block)
        if prepared is None:
            return

        image_bytes, px_w, px_h = prepared

        w_pt = max(0.0, _safe_float(img_block.width, 0.0))
        h_pt = max(0.0, _safe_float(img_block.height, 0.0))

        if w_pt <= 0 or h_pt <= 0:
            if px_w and px_h:
                # Default screen density 96 DPI -> 72 pt/in.
                w_pt = px_w * 0.75
                h_pt = px_h * 0.75
            else:
                w_pt = min(content_width_pt, 360.0)
                h_pt = 0.0

        max_w = max(36.0, content_width_pt)
        max_h = max(36.0, content_height_pt * 0.92)

        scale = 1.0
        if w_pt > max_w:
            scale = min(scale, max_w / w_pt)
        if h_pt > 0 and h_pt > max_h:
            scale = min(scale, max_h / h_pt)

        w_pt = max(1.0, w_pt * scale)
        h_pt = max(1.0, h_pt * scale) if h_pt > 0 else 0.0

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(6)

        try:
            run = p.add_run()
            stream = io.BytesIO(image_bytes)
            if h_pt > 0:
                inline_shape = run.add_picture(
                    stream,
                    width=Inches(pt_to_inches(w_pt)),
                    height=Inches(pt_to_inches(h_pt)),
                )
            else:
                inline_shape = run.add_picture(
                    stream, width=Inches(pt_to_inches(w_pt))
                )

            if img_block.alt_text:
                clean_alt = sanitize_xml_text(img_block.alt_text).strip()
                if clean_alt:
                    doc_pr = inline_shape._inline.find(qn("wp:docPr"))
                    if doc_pr is not None:
                        doc_pr.set("descr", clean_alt)
        except Exception as exc:
            logger.warning("Failed to embed image into Word document: %s", exc)
            # Remove the empty placeholder paragraph so corrupt images leave no artifacts.
            p_el = p._element
            if p_el.getparent() is not None:
                p_el.getparent().remove(p_el)
