"""High-level PDF-to-Word conversion pipeline and batch orchestration."""

from __future__ import annotations

import concurrent.futures
import os
import threading
import time
from pathlib import Path
from typing import Any, Callable, Optional, Sequence

from pdf2word.exceptions import (
    ConversionCancelledError,
    OcrUnavailableError,
    Pdf2WordError,
)
from pdf2word.extract.layout_analyzer import LayoutAnalyzer
from pdf2word.extract.media_extractor import MediaExtractor
from pdf2word.extract.ocr_engine import OcrEngine
from pdf2word.extract.pdf_reader import PdfDocumentReader
from pdf2word.extract.table_extractor import TableExtractor
from pdf2word.extract.watermark_remover import WatermarkProfile, WatermarkRemover
from pdf2word.models import (
    BBox,
    ConversionOptions,
    ConversionProgress,
    ConversionResult,
    DocumentIR,
    DocumentMetadata,
    ImageBlock,
    OcrMode,
    PageBlock,
    PageContent,
    ParagraphBlock,
    RawPageData,
    TableBlock,
)
from pdf2word.utils import parse_page_range, resolve_output_path
from pdf2word.writer.docx_builder import DocxBuilder

ProgressCallback = Callable[[ConversionProgress], None]
BatchProgressCallback = Callable[[int, int, ConversionResult], None]

__all__ = [
    "ProgressCallback",
    "BatchProgressCallback",
    "PdfToWordConverter",
    "convert_pdf_to_docx",
]


def _check_cancelled(cancel_event: Optional[threading.Event]) -> None:
    """Raise ``ConversionCancelledError`` if cancellation has been requested."""
    if cancel_event is not None and cancel_event.is_set():
        raise ConversionCancelledError("Conversion was cancelled.")


def _emit_progress(
    callback: Optional[ProgressCallback],
    current_page: int,
    total_pages: int,
    stage: str,
    message: str = "",
) -> None:
    """Emit a ``ConversionProgress`` update if a callback is registered."""
    if callback is not None:
        callback(
            ConversionProgress(
                current_page=current_page,
                total_pages=total_pages,
                stage=stage,
                message=message,
            )
        )


def _block_bbox(block: PageBlock) -> Optional[BBox]:
    """Return the bounding box of a ``PageBlock``, if present."""
    return block.bbox


def _has_multicolumn_structure(
    paragraphs: Sequence[ParagraphBlock],
    positioned: Sequence[PageBlock],
    page_width: float,
) -> bool:
    """Detect whether page blocks exhibit a multi-column layout."""
    # 1. If LayoutAnalyzer already ordered paragraphs into columns, a backward
    #    jump in y0 signals a column transition.
    prev_y0: Optional[float] = None
    for para in paragraphs:
        if para.bbox is None:
            continue
        if prev_y0 is not None and para.bbox.y0 < prev_y0 - 15.0:
            return True
        prev_y0 = para.bbox.y0

    # 2. Check for horizontally disjoint narrow blocks that overlap vertically.
    if len(positioned) < 2:
        return False
    min_x = min(b.bbox.x0 for b in positioned if b.bbox is not None)
    max_x = max(b.bbox.x1 for b in positioned if b.bbox is not None)
    span_w = max(max_x - min_x, page_width * 0.6, 1.0)
    narrow = [
        b.bbox
        for b in positioned
        if b.bbox is not None and b.bbox.width < span_w * 0.55
    ]
    for i in range(len(narrow)):
        a = narrow[i]
        for j in range(i + 1, len(narrow)):
            b = narrow[j]
            v_overlap = min(a.y1, b.y1) - max(a.y0, b.y0)
            if v_overlap <= 10.0:
                continue
            if a.x1 <= b.x0 - 8.0 or b.x1 <= a.x0 - 8.0:
                return True
    return False


def _sort_band_columns(blocks: list[PageBlock]) -> list[PageBlock]:
    """Sort blocks within a horizontal band, respecting side-by-side columns."""
    if len(blocks) <= 1:
        return list(blocks)

    # Project [x0, x1] intervals and merge overlapping ones (tolerance 4pt).
    intervals = sorted((b.bbox.x0, b.bbox.x1) for b in blocks if b.bbox is not None)
    clusters: list[tuple[float, float]] = []
    for x0, x1 in intervals:
        if not clusters or x0 > clusters[-1][1] + 4.0:
            clusters.append((x0, x1))
        else:
            prev_x0, prev_x1 = clusters[-1]
            clusters[-1] = (prev_x0, max(prev_x1, x1))

    if len(clusters) < 2:
        return sorted(
            blocks,
            key=lambda b: (round(b.bbox.y0, 1), round(b.bbox.x0, 1)) if b.bbox else (0.0, 0.0),
        )

    # Group blocks by cluster index.
    groups: list[list[PageBlock]] = [[] for _ in clusters]
    for blk in blocks:
        bbox = blk.bbox
        assert bbox is not None
        assigned = 0
        for idx, (cx0, cx1) in enumerate(clusters):
            if bbox.x0 >= cx0 - 4.0 and bbox.x1 <= cx1 + 4.0:
                assigned = idx
                break
            if bbox.center_x >= cx0 and bbox.center_x <= cx1:
                assigned = idx
                break
        groups[assigned].append(blk)

    non_empty = [g for g in groups if g]
    if len(non_empty) < 2:
        return sorted(
            blocks,
            key=lambda b: (round(b.bbox.y0, 1), round(b.bbox.x0, 1)) if b.bbox else (0.0, 0.0),
        )

    # Verify that at least two column groups actually overlap vertically;
    # otherwise treat as single-column top-to-bottom flow (e.g., top-left title
    # plus bottom-right signature).
    col_y_ranges = [
        (
            min(b.bbox.y0 for b in g if b.bbox is not None),
            max(b.bbox.y1 for b in g if b.bbox is not None),
        )
        for g in non_empty
    ]
    has_v_overlap = False
    for i in range(len(col_y_ranges)):
        y0_a, y1_a = col_y_ranges[i]
        for j in range(i + 1, len(col_y_ranges)):
            y0_b, y1_b = col_y_ranges[j]
            if min(y1_a, y1_b) - max(y0_a, y0_b) > 8.0:
                has_v_overlap = True
                break
        if has_v_overlap:
            break

    if not has_v_overlap:
        return sorted(
            blocks,
            key=lambda b: (round(b.bbox.y0, 1), round(b.bbox.x0, 1)) if b.bbox else (0.0, 0.0),
        )

    ordered: list[PageBlock] = []
    for grp in non_empty:
        grp.sort(
            key=lambda b: (round(b.bbox.y0, 1), round(b.bbox.x0, 1)) if b.bbox else (0.0, 0.0)
        )
        ordered.extend(grp)
    return ordered


def _merge_blocks_reading_order(
    paragraphs: Sequence[ParagraphBlock],
    tables: Sequence[TableBlock],
    images: Sequence[ImageBlock],
    page_width: float,
) -> list[PageBlock]:
    """Merge paragraphs, tables, and images into natural reading order.

    Preserves multi-column ordering when present (full-width banners divide
    horizontal bands, and narrow blocks within each band are ordered column by
    column left-to-right, top-to-bottom).
    """
    if not tables and not images:
        return list(paragraphs)

    all_blocks: list[PageBlock] = [*paragraphs, *tables, *images]
    positioned: list[PageBlock] = []
    unpositioned: list[PageBlock] = []
    for blk in all_blocks:
        if _block_bbox(blk) is not None:
            positioned.append(blk)
        else:
            unpositioned.append(blk)

    if not positioned:
        return unpositioned

    if not _has_multicolumn_structure(paragraphs, positioned, page_width):
        positioned.sort(
            key=lambda b: (round(b.bbox.y0, 1), round(b.bbox.x0, 1)) if b.bbox else (0.0, 0.0)
        )
        return positioned + unpositioned

    min_x = min(b.bbox.x0 for b in positioned if b.bbox is not None)
    max_x = max(b.bbox.x1 for b in positioned if b.bbox is not None)
    span_w = max(max_x - min_x, page_width * 0.6, 1.0)
    full_width_threshold = span_w * 0.62

    full_width: list[PageBlock] = []
    narrow: list[PageBlock] = []
    for blk in positioned:
        assert blk.bbox is not None
        if blk.bbox.width >= full_width_threshold:
            full_width.append(blk)
        else:
            narrow.append(blk)

    full_width.sort(
        key=lambda b: (round(b.bbox.y0, 1), round(b.bbox.x0, 1)) if b.bbox else (0.0, 0.0)
    )

    bands: list[list[PageBlock]] = [[] for _ in range(len(full_width) + 1)]
    for blk in narrow:
        assert blk.bbox is not None
        placed = False
        for idx, fw in enumerate(full_width):
            assert fw.bbox is not None
            if blk.bbox.center_y < fw.bbox.y0:
                bands[idx].append(blk)
                placed = True
                break
        if not placed:
            bands[-1].append(blk)

    merged: list[PageBlock] = []
    for idx, band in enumerate(bands):
        if band:
            merged.extend(_sort_band_columns(band))
        if idx < len(full_width):
            merged.append(full_width[idx])

    merged.extend(unpositioned)
    return merged


def _deduplicate_target_path(target: Path, used: set[str]) -> Path:
    """Avoid output filename collisions across batch items."""
    normalized = os.path.normcase(str(target.resolve()))
    if normalized not in used:
        used.add(normalized)
        return target

    stem = target.stem
    suffix = target.suffix
    parent = target.parent
    counter = 1
    while True:
        candidate = parent / f"{stem}_{counter}{suffix}"
        cand_norm = os.path.normcase(str(candidate.resolve()))
        if cand_norm not in used:
            used.add(cand_norm)
            return candidate
        counter += 1


class PdfToWordConverter:
    """Orchestrates end-to-end PDF-to-DOCX conversion for single and batch jobs."""

    def __init__(self, options: Optional[ConversionOptions] = None) -> None:
        self.options: ConversionOptions = (
            options if options is not None else ConversionOptions()
        )

    def inspect(
        self,
        input_path: str | Path,
        password: Optional[str] = None,
    ) -> DocumentMetadata:
        """Inspect PDF metadata and page count without converting."""
        effective_password = (
            password if password is not None else self.options.password
        )
        with PdfDocumentReader(input_path, password=effective_password) as reader:
            return reader.metadata

    def convert(
        self,
        input_path: str | Path,
        output_path: Optional[str | Path] = None,
        options: Optional[ConversionOptions] = None,
        progress_callback: Optional[ProgressCallback] = None,
        cancel_event: Optional[threading.Event] = None,
        raise_on_error: bool = False,
    ) -> ConversionResult:
        """Convert a single PDF file to a ``.docx`` document.

        Parameters
        ----------
        input_path:
            Source ``.pdf`` file path.
        output_path:
            Optional destination ``.docx`` file path or output directory.
        options:
            Optional per-call ``ConversionOptions`` overriding instance defaults.
        progress_callback:
            Optional callback receiving ``ConversionProgress`` updates.
        cancel_event:
            Optional ``threading.Event`` checked cooperatively to cancel work.
        raise_on_error:
            If ``True``, propagate exceptions instead of returning a failed
            ``ConversionResult``.
        """
        start_time = time.perf_counter()
        in_path = Path(input_path)
        opts = options if options is not None else self.options
        fallback_out_str = (
            str(output_path)
            if output_path
            else str(in_path.with_suffix(".docx"))
        )
        out_path: Optional[Path] = None

        warnings: list[str] = []
        tables_extracted = 0
        images_extracted = 0
        ocr_pages_count = 0
        total_watermarks_removed = 0
        pages: list[PageContent] = []
        total_pages = 0

        try:
            _check_cancelled(cancel_event)

            out_path = resolve_output_path(
                in_path,
                Path(output_path) if output_path else None,
            )

            with PdfDocumentReader(in_path, password=opts.password) as reader:
                metadata = reader.metadata
                page_indices = parse_page_range(opts.pages, reader.page_count)
                total_pages = len(page_indices)

                _emit_progress(
                    progress_callback,
                    0,
                    total_pages,
                    "read",
                    f"Reading {total_pages} page(s) from {in_path.name}",
                )

                raw_pages: list[RawPageData] = []
                for idx in page_indices:
                    _check_cancelled(cancel_event)
                    raw_pages.append(reader.extract_page_raw(idx))

                layout_analyzer = LayoutAnalyzer(opts)
                table_extractor = TableExtractor(opts)
                media_extractor = MediaExtractor(opts)
                ocr_engine = OcrEngine(opts)
                watermark_remover = WatermarkRemover(opts)

                wm_profile: Optional[WatermarkProfile] = None
                if opts.remove_watermarks and raw_pages:
                    wm_profile = watermark_remover.analyze_document(raw_pages)
                    filtered_raw_pages: list[RawPageData] = []
                    for raw_page in raw_pages:
                        _check_cancelled(cancel_event)
                        cleaned_page, removed_text_wm = (
                            watermark_remover.filter_raw_page(raw_page, wm_profile)
                        )
                        filtered_raw_pages.append(cleaned_page)
                        total_watermarks_removed += removed_text_wm
                    raw_pages = filtered_raw_pages

                headers_by_page: dict[int, str] = {}
                footers_by_page: dict[int, str] = {}
                if opts.preserve_headers_footers and raw_pages:
                    headers_by_page, footers_by_page = reader.detect_headers_footers(
                        raw_pages
                    )

                body_font_size: Optional[float] = None
                if raw_pages:
                    body_font_size = layout_analyzer.estimate_body_font_size(raw_pages)
                else:
                    warnings.append("PDF contains no pages to convert.")

                ocr_unavailable_warned = False

                for pos, raw_page in enumerate(raw_pages, start=1):
                    _check_cancelled(cancel_event)
                    _emit_progress(
                        progress_callback,
                        pos,
                        total_pages,
                        "extract",
                        f"Extracting page {pos}/{total_pages}",
                    )

                    header_text = (
                        headers_by_page.get(raw_page.page_number)
                        if opts.preserve_headers_footers
                        else None
                    )
                    footer_text = (
                        footers_by_page.get(raw_page.page_number)
                        if opts.preserve_headers_footers
                        else None
                    )

                    used_ocr = False
                    page_paragraphs: list[ParagraphBlock] = []
                    page_tables: list[TableBlock] = []
                    page_images: list[ImageBlock] = []

                    if ocr_engine.needs_ocr(raw_page):
                        _emit_progress(
                            progress_callback,
                            pos,
                            total_pages,
                            "ocr",
                            f"Running OCR on page {pos}/{total_pages}",
                        )
                        try:
                            page_paragraphs = ocr_engine.ocr_page(raw_page)
                            used_ocr = True
                            ocr_pages_count += 1
                        except OcrUnavailableError as exc:
                            if (
                                opts.ocr_mode == OcrMode.ALWAYS
                                or str(opts.ocr_mode).lower() == OcrMode.ALWAYS.value
                            ):
                                raise
                            if not ocr_unavailable_warned:
                                warnings.append(
                                    f"Page {raw_page.page_number}: OCR unavailable ({exc}). "
                                    "Falling back to standard extraction."
                                )
                                ocr_unavailable_warned = True
                            else:
                                warnings.append(
                                    f"Page {raw_page.page_number}: OCR skipped "
                                    "(no OCR backend available); used standard extraction."
                                )

                    if not used_ocr:
                        page_tables = table_extractor.extract_tables(raw_page)
                        page_images = media_extractor.extract_images(raw_page)
                        if opts.remove_watermarks and page_images:
                            page_images, removed_img_wm = (
                                watermark_remover.filter_images(
                                    page_images, raw_page, wm_profile
                                )
                            )
                            total_watermarks_removed += removed_img_wm
                        exclude_bboxes = [
                            tbl.bbox for tbl in page_tables if tbl.bbox is not None
                        ]
                        page_paragraphs = layout_analyzer.analyze_page(
                            raw_page,
                            exclude_bboxes=exclude_bboxes,
                            header_text=header_text,
                            footer_text=footer_text,
                            body_font_size=body_font_size,
                        )
                        tables_extracted += len(page_tables)
                        images_extracted += len(page_images)

                    merged_blocks = _merge_blocks_reading_order(
                        page_paragraphs,
                        page_tables,
                        page_images,
                        page_width=raw_page.width,
                    )
                    margin_top, margin_bottom, margin_left, margin_right = (
                        reader.estimate_margins(raw_page)
                    )

                    pages.append(
                        PageContent(
                            page_number=raw_page.page_number,
                            width=raw_page.width,
                            height=raw_page.height,
                            margin_top=margin_top,
                            margin_bottom=margin_bottom,
                            margin_left=margin_left,
                            margin_right=margin_right,
                            blocks=merged_blocks,
                            header_text=header_text,
                            footer_text=footer_text,
                            used_ocr=used_ocr,
                        )
                    )

            _check_cancelled(cancel_event)
            _emit_progress(
                progress_callback,
                total_pages,
                total_pages,
                "write",
                f"Writing {out_path.name}",
            )

            doc_ir = DocumentIR(
                metadata=metadata,
                pages=pages,
                source_path=str(in_path),
            )
            written_path = DocxBuilder(opts).build(doc_ir, out_path)

            elapsed = time.perf_counter() - start_time
            _emit_progress(
                progress_callback,
                total_pages,
                total_pages,
                "done",
                f"Converted {len(pages)} page(s) in {elapsed:.2f}s",
            )

            return ConversionResult(
                input_path=str(in_path),
                output_path=str(written_path),
                success=True,
                pages_converted=len(pages),
                tables_extracted=tables_extracted,
                images_extracted=images_extracted,
                ocr_pages=ocr_pages_count,
                elapsed_seconds=elapsed,
                warnings=warnings,
                error=None,
                watermarks_removed=total_watermarks_removed,
            )

        except ConversionCancelledError as exc:
            elapsed = time.perf_counter() - start_time
            _emit_progress(
                progress_callback,
                len(pages),
                total_pages,
                "cancelled",
                str(exc),
            )
            if raise_on_error:
                raise
            return ConversionResult(
                input_path=str(in_path),
                output_path=str(out_path) if out_path is not None else fallback_out_str,
                success=False,
                pages_converted=len(pages),
                tables_extracted=tables_extracted,
                images_extracted=images_extracted,
                ocr_pages=ocr_pages_count,
                elapsed_seconds=elapsed,
                warnings=warnings,
                error=str(exc),
                watermarks_removed=total_watermarks_removed,
            )

        except (Pdf2WordError, OSError) as exc:
            elapsed = time.perf_counter() - start_time
            _emit_progress(
                progress_callback,
                len(pages),
                total_pages,
                "error",
                str(exc),
            )
            if raise_on_error:
                raise
            return ConversionResult(
                input_path=str(in_path),
                output_path=str(out_path) if out_path is not None else fallback_out_str,
                success=False,
                pages_converted=len(pages),
                tables_extracted=tables_extracted,
                images_extracted=images_extracted,
                ocr_pages=ocr_pages_count,
                elapsed_seconds=elapsed,
                warnings=warnings,
                error=str(exc),
                watermarks_removed=total_watermarks_removed,
            )

        except Exception as exc:
            elapsed = time.perf_counter() - start_time
            _emit_progress(
                progress_callback,
                len(pages),
                total_pages,
                "error",
                str(exc),
            )
            if raise_on_error:
                raise
            return ConversionResult(
                input_path=str(in_path),
                output_path=str(out_path) if out_path is not None else fallback_out_str,
                success=False,
                pages_converted=len(pages),
                tables_extracted=tables_extracted,
                images_extracted=images_extracted,
                ocr_pages=ocr_pages_count,
                elapsed_seconds=elapsed,
                warnings=warnings,
                error=str(exc),
                watermarks_removed=total_watermarks_removed,
            )

    def convert_batch(
        self,
        input_paths: Sequence[str | Path],
        output_dir: str | Path,
        options: Optional[ConversionOptions] = None,
        max_workers: int = 4,
        base_input_dir: Optional[str | Path] = None,
        progress_callback: Optional[BatchProgressCallback] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> list[ConversionResult]:
        """Convert multiple PDF files into ``output_dir``.

        Preserves output result order matching ``input_paths``, supports
        multi-threaded execution via ``ThreadPoolExecutor``, and respects
        cooperative cancellation through ``cancel_event``.
        """
        paths = [Path(p) for p in input_paths]
        total = len(paths)
        if total == 0:
            return []

        out_dir = Path(output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        base_dir = Path(base_input_dir) if base_input_dir else None
        opts = options if options is not None else self.options

        # Pre-resolve target paths deterministically and guard against duplicates.
        used_targets: set[str] = set()
        targets: list[Path] = []
        for in_path in paths:
            resolved = resolve_output_path(
                in_path,
                out_dir,
                base_input_dir=base_dir,
            )
            resolved = _deduplicate_target_path(resolved, used_targets)
            targets.append(resolved)

        def _convert_one(in_path: Path, target_out: Path) -> ConversionResult:
            if cancel_event is not None and cancel_event.is_set():
                return ConversionResult(
                    input_path=str(in_path),
                    output_path=str(target_out),
                    success=False,
                    error="Conversion was cancelled.",
                )
            target_out.parent.mkdir(parents=True, exist_ok=True)
            return self.convert(
                in_path,
                output_path=target_out,
                options=opts,
                cancel_event=cancel_event,
                raise_on_error=False,
            )

        effective_workers = max(1, max_workers)
        if effective_workers <= 1 or total == 1:
            results: list[ConversionResult] = []
            for idx, (in_path, target_out) in enumerate(zip(paths, targets), start=1):
                res = _convert_one(in_path, target_out)
                results.append(res)
                if progress_callback is not None:
                    progress_callback(idx, total, res)
            return results

        ordered_results: list[Optional[ConversionResult]] = [None] * total
        completed = 0

        with concurrent.futures.ThreadPoolExecutor(
            max_workers=min(effective_workers, total)
        ) as executor:
            future_to_idx: dict[concurrent.futures.Future[ConversionResult], int] = {
                executor.submit(_convert_one, in_path, target_out): idx
                for idx, (in_path, target_out) in enumerate(zip(paths, targets))
            }
            for future in concurrent.futures.as_completed(future_to_idx):
                idx = future_to_idx[future]
                try:
                    res = future.result()
                except Exception as exc:  # pragma: no cover - defensive fallback
                    res = ConversionResult(
                        input_path=str(paths[idx]),
                        output_path=str(targets[idx]),
                        success=False,
                        error=str(exc),
                    )
                ordered_results[idx] = res
                completed += 1
                if progress_callback is not None:
                    progress_callback(completed, total, res)

        return [res for res in ordered_results if res is not None]


def convert_pdf_to_docx(
    input_path: str | Path,
    output_path: Optional[str | Path] = None,
    *,
    progress_callback: Optional[ProgressCallback] = None,
    cancel_event: Optional[threading.Event] = None,
    raise_on_error: bool = False,
    **option_kwargs: Any,
) -> ConversionResult:
    """Convenience wrapper to convert a single PDF file to ``.docx``.

    Any extra keyword arguments are forwarded to ``ConversionOptions``.
    """
    if "ocr_mode" in option_kwargs and isinstance(option_kwargs["ocr_mode"], str):
        option_kwargs["ocr_mode"] = OcrMode(option_kwargs["ocr_mode"].lower())

    if "watermark_keywords" in option_kwargs:
        raw_kw = option_kwargs["watermark_keywords"]
        if isinstance(raw_kw, str):
            option_kwargs["watermark_keywords"] = [
                kw.strip() for kw in raw_kw.split(",") if kw.strip()
            ]
        elif raw_kw is None:
            option_kwargs["watermark_keywords"] = []
        else:
            option_kwargs["watermark_keywords"] = [
                str(kw).strip() for kw in raw_kw if str(kw).strip()
            ]

    options = ConversionOptions(**option_kwargs)
    converter = PdfToWordConverter(options)
    return converter.convert(
        input_path=input_path,
        output_path=output_path,
        options=options,
        progress_callback=progress_callback,
        cancel_event=cancel_event,
        raise_on_error=raise_on_error,
    )
