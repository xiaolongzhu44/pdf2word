"""Command-line interface for pdf2word.

Supports direct single-file or batch directory conversion as well as dedicated
subcommands (``gui``, ``web``/``serve``, ``info``).
"""

from __future__ import annotations

import argparse
import concurrent.futures
import json
import logging
import sys
import threading
from pathlib import Path
from typing import Any, Optional, Sequence

def _get_version() -> str:
    """Return the package version dynamically from ``pdf2word.__version__``."""
    try:
        import pdf2word

        return str(pdf2word.__version__)
    except Exception:  # pragma: no cover - fallback when package metadata is unavailable
        try:
            from importlib.metadata import version

            return version("pdf2word")
        except Exception:
            return "unknown"

from pdf2word.converter import PdfToWordConverter
from pdf2word.exceptions import Pdf2WordError
from pdf2word.models import (
    ConversionOptions,
    ConversionProgress,
    ConversionResult,
    DocumentMetadata,
    OcrMode,
)
from pdf2word.utils import discover_pdfs

try:
    from rich.console import Console
    from rich.panel import Panel
    from rich.progress import (
        BarColumn,
        Progress,
        SpinnerColumn,
        TaskProgressColumn,
        TextColumn,
        TimeElapsedColumn,
    )
    from rich.table import Table

    _HAS_RICH = True
except ImportError:  # pragma: no cover - optional dependency
    _HAS_RICH = False

logger = logging.getLogger("pdf2word.cli")

_SUBCOMMANDS = frozenset({"gui", "web", "serve", "info", "convert"})

_HELP_EPILOG = """\
subcommands:
  gui                     Launch the desktop Tkinter GUI
  web [options]           Launch the local Web UI (alias: serve)
  info <pdf> [options]    Inspect PDF metadata and page count

examples:
  pdf2word report.pdf
  pdf2word report.pdf -o output.docx --pages "1-3,5" --ocr auto
  pdf2word report.pdf -W --watermark-keywords "机密,内部资料,DRAFT"
  pdf2word ./pdfs/ -o ./docx_out/ --recursive --workers 4
  pdf2word info report.pdf --password SECRET
  pdf2word gui
  pdf2word web --port 8765
"""


def _parse_watermark_keywords(raw: Optional[str]) -> list[str]:
    """Parse a comma-separated watermark keyword string into a clean list."""
    if not raw:
        return []
    normalized = raw.replace("，", ",")
    return [item.strip() for item in normalized.split(",") if item.strip()]


def build_convert_parser() -> argparse.ArgumentParser:
    """Build the argument parser for direct PDF-to-Word conversion."""
    parser = argparse.ArgumentParser(
        prog="pdf2word",
        description="Convert PDF files to editable Microsoft Word (.docx) documents.",
        epilog=_HELP_EPILOG,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        metavar="INPUT",
        help="Input PDF file(s) or directory containing PDF files.",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="Output .docx file path (single file) or output directory (batch).",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="Recursively scan subdirectories when an input is a directory.",
    )
    parser.add_argument(
        "-w",
        "--workers",
        type=int,
        default=4,
        help="Number of parallel worker threads for batch conversion (default: 4).",
    )
    parser.add_argument(
        "--pages",
        default=None,
        help='1-based page range to convert, e.g. "1-3,5,8-".',
    )
    parser.add_argument(
        "--password",
        default=None,
        help="Password for encrypted PDF files.",
    )
    parser.add_argument(
        "--ocr",
        choices=[mode.value for mode in OcrMode],
        default=OcrMode.AUTO.value,
        help="OCR mode for scanned pages: auto, always, or never (default: auto).",
    )
    parser.add_argument(
        "--ocr-lang",
        default="chi_sim+eng",
        help='OCR language code(s) (default: "chi_sim+eng").',
    )
    parser.add_argument(
        "--ocr-dpi",
        type=int,
        default=200,
        help="DPI used when rasterizing pages for OCR (default: 200).",
    )
    parser.add_argument(
        "--no-tables",
        action="store_true",
        help="Disable structured table extraction.",
    )
    parser.add_argument(
        "--no-images",
        action="store_true",
        help="Disable embedded image extraction.",
    )
    parser.add_argument(
        "--no-headings",
        action="store_true",
        help="Disable automatic heading detection.",
    )
    parser.add_argument(
        "--no-lists",
        action="store_true",
        help="Disable automatic bullet/numbered list detection.",
    )
    parser.add_argument(
        "--no-headers-footers",
        action="store_true",
        help="Disable recurring header/footer preservation.",
    )
    parser.add_argument(
        "--no-page-breaks",
        action="store_true",
        help="Do not insert page breaks between PDF pages.",
    )
    parser.add_argument(
        "--cjk-font",
        default="Microsoft YaHei",
        help='Default font for CJK text (default: "Microsoft YaHei").',
    )
    parser.add_argument(
        "--latin-font",
        default="Calibri",
        help='Default font for Latin text (default: "Calibri").',
    )
    parser.add_argument(
        "-W",
        "--remove-watermarks",
        action="store_true",
        help="Detect and remove text, annotation, and image watermarks.",
    )
    parser.add_argument(
        "--watermark-keywords",
        default=None,
        help='Comma-separated custom watermark keywords, e.g. "机密,内部资料,DRAFT".',
    )
    parser.add_argument(
        "--keep-watermark-images",
        action="store_true",
        help="Keep repeated/translucent image overlays when watermark removal is enabled.",
    )
    parser.add_argument(
        "--watermark-clean-scanned",
        action="store_true",
        help="Suppress faint watermarks on scanned page images before OCR.",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable verbose diagnostic logging.",
    )
    parser.add_argument(
        "--json",
        dest="json_output",
        action="store_true",
        help="Print machine-readable JSON summary to stdout.",
    )
    parser.add_argument(
        "-V",
        "--version",
        action="version",
        version=f"pdf2word {_get_version()}",
    )
    return parser


def build_gui_parser() -> argparse.ArgumentParser:
    """Build the argument parser for the ``gui`` subcommand."""
    return argparse.ArgumentParser(
        prog="pdf2word gui",
        description="Launch the pdf2word desktop GUI (Tkinter).",
    )


def build_web_parser() -> argparse.ArgumentParser:
    """Build the argument parser for the ``web`` / ``serve`` subcommand."""
    parser = argparse.ArgumentParser(
        prog="pdf2word web",
        description="Launch the pdf2word local Web application.",
    )
    parser.add_argument(
        "--host",
        default="127.0.0.1",
        help='Bind host address (default: "127.0.0.1").',
    )
    parser.add_argument(
        "--port",
        type=int,
        default=8765,
        help="Bind TCP port (default: 8765).",
    )
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="Do not automatically open the browser on startup.",
    )
    return parser


def build_info_parser() -> argparse.ArgumentParser:
    """Build the argument parser for the ``info`` subcommand."""
    parser = argparse.ArgumentParser(
        prog="pdf2word info",
        description="Inspect metadata and page count of a PDF file.",
    )
    parser.add_argument(
        "input",
        metavar="INPUT",
        help="Path to the PDF file to inspect.",
    )
    parser.add_argument(
        "--password",
        default=None,
        help="Password for an encrypted PDF file.",
    )
    parser.add_argument(
        "--json",
        dest="json_output",
        action="store_true",
        help="Print metadata as JSON to stdout.",
    )
    return parser


def _configure_logging(verbose: bool) -> None:
    """Configure root logging for CLI runs."""
    level = logging.DEBUG if verbose else logging.WARNING
    logging.basicConfig(
        level=level,
        format="%(levelname)s [%(name)s] %(message)s",
    )


def _options_from_args(ns: argparse.Namespace) -> ConversionOptions:
    """Build a ConversionOptions instance from parsed CLI arguments."""
    return ConversionOptions(
        pages=ns.pages,
        password=ns.password,
        ocr_mode=OcrMode(ns.ocr),
        ocr_lang=ns.ocr_lang,
        ocr_dpi=ns.ocr_dpi,
        extract_tables=not ns.no_tables,
        extract_images=not ns.no_images,
        detect_headings=not ns.no_headings,
        detect_lists=not ns.no_lists,
        preserve_headers_footers=not ns.no_headers_footers,
        keep_page_breaks=not ns.no_page_breaks,
        default_cjk_font=ns.cjk_font,
        default_latin_font=ns.latin_font,
        remove_watermarks=bool(ns.remove_watermarks),
        watermark_keywords=_parse_watermark_keywords(ns.watermark_keywords),
        watermark_remove_images=not ns.keep_watermark_images,
        watermark_clean_scanned=bool(ns.watermark_clean_scanned),
    )


def _result_to_dict(result: ConversionResult) -> dict[str, Any]:
    """Serialize a ConversionResult to a JSON-friendly dictionary."""
    return {
        "input_path": str(result.input_path),
        "output_path": str(result.output_path),
        "success": bool(result.success),
        "pages_converted": result.pages_converted,
        "tables_extracted": result.tables_extracted,
        "images_extracted": result.images_extracted,
        "ocr_pages": result.ocr_pages,
        "watermarks_removed": getattr(result, "watermarks_removed", 0),
        "elapsed_seconds": round(result.elapsed_seconds, 4),
        "warnings": list(result.warnings),
        "error": result.error,
    }


def _metadata_to_dict(pdf_path: Path, metadata: DocumentMetadata) -> dict[str, Any]:
    """Serialize DocumentMetadata to a JSON-friendly dictionary."""
    return {
        "path": str(pdf_path),
        "title": metadata.title,
        "author": metadata.author,
        "subject": metadata.subject,
        "creator": metadata.creator,
        "page_count": metadata.page_count,
    }


def _print_error(message: str, *, json_output: bool = False) -> None:
    """Emit an error message either as JSON or to stderr."""
    if json_output:
        print(json.dumps({"success": False, "error": message}, ensure_ascii=False, indent=2))
    elif _HAS_RICH:
        Console(stderr=True).print(f"[bold red]Error:[/bold red] {message}")
    else:
        print(f"Error: {message}", file=sys.stderr)


def _format_plain_bar(percent: float, width: int = 24) -> str:
    """Render an ASCII progress bar safe for all terminal encodings."""
    clamped = max(0.0, min(100.0, percent))
    filled = int(round(width * clamped / 100.0))
    return "[" + "#" * filled + "-" * (width - filled) + f"] {clamped:5.1f}%"


class _PlainProgressReporter:
    """Simple stderr progress reporter used when ``rich`` is not installed."""

    def __init__(self, label: str, enabled: bool = True) -> None:
        self.label = label
        self.enabled = enabled
        self._is_tty = bool(getattr(sys.stderr, "isatty", lambda: False)())
        self._last_len = 0

    def update(self, percent: float, detail: str = "") -> None:
        if not self.enabled:
            return
        bar = _format_plain_bar(percent)
        line = f"{self.label} {bar}"
        if detail:
            line = f"{line} {detail}"
        if self._is_tty:
            pad = max(0, self._last_len - len(line))
            sys.stderr.write(f"\r{line}{' ' * pad}")
            sys.stderr.flush()
            self._last_len = len(line)
        else:
            sys.stderr.write(f"{line}\n")
            sys.stderr.flush()

    def finish(self) -> None:
        if self.enabled and self._is_tty and self._last_len > 0:
            sys.stderr.write("\n")
            sys.stderr.flush()
            self._last_len = 0


def _print_summary(results: list[ConversionResult], *, json_output: bool) -> None:
    """Print conversion results as JSON, rich table, or plain text."""
    succeeded = sum(1 for r in results if r.success)
    failed = len(results) - succeeded

    if json_output:
        payload = {
            "success": failed == 0 and len(results) > 0,
            "total": len(results),
            "succeeded": succeeded,
            "failed": failed,
            "results": [_result_to_dict(r) for r in results],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return

    if _HAS_RICH:
        console = Console()
        table = Table(title="Conversion Summary", show_lines=False)
        table.add_column("File", style="cyan", no_wrap=False)
        table.add_column("Status", justify="center")
        table.add_column("Pages", justify="right")
        table.add_column("Tables", justify="right")
        table.add_column("Images", justify="right")
        table.add_column("OCR", justify="right")
        table.add_column("Watermarks", justify="right")
        table.add_column("Time", justify="right")
        table.add_column("Output / Error", style="dim", no_wrap=False)

        for r in results:
            status_str = "[bold green]OK[/bold green]" if r.success else "[bold red]FAIL[/bold red]"
            detail = str(r.output_path) if r.success else (r.error or "Unknown error")
            wm_removed = getattr(r, "watermarks_removed", 0)
            table.add_row(
                Path(r.input_path).name,
                status_str,
                str(r.pages_converted),
                str(r.tables_extracted),
                str(r.images_extracted),
                str(r.ocr_pages),
                str(wm_removed),
                f"{r.elapsed_seconds:.2f}s",
                detail,
            )

        console.print(table)
        for r in results:
            for warn in r.warnings:
                console.print(f"[yellow]Warning ({Path(r.input_path).name}):[/yellow] {warn}")
        total_wm = sum(getattr(r, "watermarks_removed", 0) for r in results)
        wm_note = f", {total_wm} watermarks removed" if total_wm > 0 else ""
        console.print(
            f"Completed: [green]{succeeded}[/green] succeeded, "
            f"[red]{failed}[/red] failed (total {len(results)}{wm_note})."
        )
        return

    # Plain fallback output
    for r in results:
        name = Path(r.input_path).name
        wm_removed = getattr(r, "watermarks_removed", 0)
        if r.success:
            wm_part = f", {wm_removed} watermarks removed" if wm_removed > 0 else ""
            print(
                f"[OK]   {name} -> {r.output_path} "
                f"({r.pages_converted} pages, {r.tables_extracted} tables, "
                f"{r.images_extracted} images, {r.ocr_pages} OCR{wm_part}, "
                f"{r.elapsed_seconds:.2f}s)"
            )
        else:
            print(f"[FAIL] {name}: {r.error or 'Unknown error'} ({r.elapsed_seconds:.2f}s)")
        for warn in r.warnings:
            print(f"  Warning: {warn}", file=sys.stderr)

    total_wm = sum(getattr(r, "watermarks_removed", 0) for r in results)
    wm_summary = f", {total_wm} watermarks removed" if total_wm > 0 else ""
    print(f"Summary: {succeeded} succeeded, {failed} failed (total {len(results)}{wm_summary}).")


def _handle_gui(argv: Sequence[str]) -> int:
    """Handle the ``gui`` subcommand."""
    parser = build_gui_parser()
    parser.parse_args(list(argv))
    from pdf2word.gui import launch_gui

    launch_gui()
    return 0


def _handle_web(argv: Sequence[str]) -> int:
    """Handle the ``web`` / ``serve`` subcommand."""
    parser = build_web_parser()
    ns = parser.parse_args(list(argv))
    if ns.port < 0 or ns.port > 65535:
        _print_error(f"Invalid port number: {ns.port}. Must be between 0 and 65535.")
        return 2

    from pdf2word.web.server import run_server

    run_server(host=ns.host, port=ns.port, open_browser=not ns.no_browser)
    return 0


def _handle_info(argv: Sequence[str]) -> int:
    """Handle the ``info`` subcommand."""
    parser = build_info_parser()
    ns = parser.parse_args(list(argv))
    pdf_path = Path(ns.input)

    if not pdf_path.exists() or not pdf_path.is_file():
        _print_error(f"PDF file not found: {pdf_path}", json_output=ns.json_output)
        return 2

    converter = PdfToWordConverter()
    try:
        metadata = converter.inspect(pdf_path, password=ns.password)
    except (Pdf2WordError, OSError) as exc:
        _print_error(str(exc), json_output=ns.json_output)
        return 1

    if ns.json_output:
        print(json.dumps(_metadata_to_dict(pdf_path, metadata), ensure_ascii=False, indent=2))
        return 0

    if _HAS_RICH:
        console = Console()
        table = Table(show_header=False, box=None, padding=(0, 2))
        table.add_column("Field", style="bold cyan")
        table.add_column("Value")
        table.add_row("File", str(pdf_path))
        table.add_row("Pages", str(metadata.page_count))
        table.add_row("Title", metadata.title or "-")
        table.add_row("Author", metadata.author or "-")
        table.add_row("Subject", metadata.subject or "-")
        table.add_row("Creator", metadata.creator or "-")
        console.print(Panel(table, title="PDF Info", expand=False))
    else:
        print(f"File:    {pdf_path}")
        print(f"Pages:   {metadata.page_count}")
        print(f"Title:   {metadata.title or '-'}")
        print(f"Author:  {metadata.author or '-'}")
        print(f"Subject: {metadata.subject or '-'}")
        print(f"Creator: {metadata.creator or '-'}")
    return 0


def _convert_single(
    converter: PdfToWordConverter,
    pdf_path: Path,
    output_path: Optional[Path],
    options: ConversionOptions,
    *,
    show_progress: bool,
    cancel_event: threading.Event,
) -> ConversionResult:
    """Convert a single PDF with terminal progress reporting."""
    if not show_progress:
        return converter.convert(
            pdf_path,
            output_path=output_path,
            options=options,
            cancel_event=cancel_event,
        )

    if _HAS_RICH:
        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TaskProgressColumn(),
            TimeElapsedColumn(),
            transient=True,
            console=Console(stderr=True),
        ) as progress:
            task_id = progress.add_task(f"Converting {pdf_path.name}", total=100.0)

            def _on_progress(prog: ConversionProgress) -> None:
                desc = f"{pdf_path.name} ({prog.stage}: {prog.current_page}/{prog.total_pages})"
                progress.update(task_id, completed=prog.percent, description=desc)

            return converter.convert(
                pdf_path,
                output_path=output_path,
                options=options,
                progress_callback=_on_progress,
                cancel_event=cancel_event,
            )

    reporter = _PlainProgressReporter(label=pdf_path.name, enabled=True)

    def _on_plain_progress(prog: ConversionProgress) -> None:
        detail = f"{prog.stage} {prog.current_page}/{prog.total_pages}"
        reporter.update(prog.percent, detail)

    try:
        return converter.convert(
            pdf_path,
            output_path=output_path,
            options=options,
            progress_callback=_on_plain_progress,
            cancel_event=cancel_event,
        )
    finally:
        reporter.finish()


def _convert_multi_in_place(
    converter: PdfToWordConverter,
    pdf_files: list[Path],
    options: ConversionOptions,
    workers: int,
    *,
    show_progress: bool,
    cancel_event: threading.Event,
) -> list[ConversionResult]:
    """Convert multiple standalone PDFs next to their source directories."""
    total = len(pdf_files)
    results: list[Optional[ConversionResult]] = [None] * total
    lock = threading.Lock()
    completed_count = 0

    def _run_one(idx: int, path: Path) -> ConversionResult:
        if cancel_event.is_set():
            return ConversionResult(
                input_path=str(path),
                output_path="",
                success=False,
                error="Conversion cancelled",
            )
        return converter.convert(
            path,
            output_path=None,
            options=options,
            cancel_event=cancel_event,
        )

    if _HAS_RICH and show_progress:
        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TaskProgressColumn(),
            TimeElapsedColumn(),
            transient=True,
            console=Console(stderr=True),
        ) as progress:
            task_id = progress.add_task(f"Converting {total} PDFs", total=total)
            with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
                future_map = {
                    pool.submit(_run_one, idx, path): (idx, path)
                    for idx, path in enumerate(pdf_files)
                }
                for fut in concurrent.futures.as_completed(future_map):
                    idx, path = future_map[fut]
                    results[idx] = fut.result()
                    with lock:
                        completed_count += 1
                        progress.update(
                            task_id,
                            completed=completed_count,
                            description=f"Converted {path.name} ({completed_count}/{total})",
                        )
    else:
        reporter = _PlainProgressReporter(label="Batch", enabled=show_progress)
        try:
            with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
                future_map = {
                    pool.submit(_run_one, idx, path): (idx, path)
                    for idx, path in enumerate(pdf_files)
                }
                for fut in concurrent.futures.as_completed(future_map):
                    idx, path = future_map[fut]
                    results[idx] = fut.result()
                    with lock:
                        completed_count += 1
                        pct = (completed_count / total) * 100.0 if total else 100.0
                        reporter.update(pct, f"{completed_count}/{total} {path.name}")
        finally:
            reporter.finish()

    return [r for r in results if r is not None]


def _convert_batch_with_progress(
    converter: PdfToWordConverter,
    pdf_files: list[Path],
    output_dir: Path,
    options: ConversionOptions,
    workers: int,
    base_input_dir: Optional[Path],
    *,
    show_progress: bool,
    cancel_event: threading.Event,
) -> list[ConversionResult]:
    """Run ``converter.convert_batch`` with terminal progress reporting."""
    total = len(pdf_files)
    if not show_progress:
        return converter.convert_batch(
            pdf_files,
            output_dir=output_dir,
            options=options,
            max_workers=workers,
            base_input_dir=base_input_dir,
            cancel_event=cancel_event,
        )

    if _HAS_RICH:
        with Progress(
            SpinnerColumn(),
            TextColumn("[progress.description]{task.description}"),
            BarColumn(),
            TaskProgressColumn(),
            TimeElapsedColumn(),
            transient=True,
            console=Console(stderr=True),
        ) as progress:
            task_id = progress.add_task(f"Converting {total} PDFs", total=total)

            def _on_batch_progress(done: int, count: int, res: ConversionResult) -> None:
                progress.update(
                    task_id,
                    completed=done,
                    total=count,
                    description=f"Converted {Path(res.input_path).name} ({done}/{count})",
                )

            return converter.convert_batch(
                pdf_files,
                output_dir=output_dir,
                options=options,
                max_workers=workers,
                base_input_dir=base_input_dir,
                progress_callback=_on_batch_progress,
                cancel_event=cancel_event,
            )

    reporter = _PlainProgressReporter(label="Batch", enabled=True)

    def _on_plain_batch(done: int, count: int, res: ConversionResult) -> None:
        pct = (done / count) * 100.0 if count else 100.0
        reporter.update(pct, f"{done}/{count} {Path(res.input_path).name}")

    try:
        return converter.convert_batch(
            pdf_files,
            output_dir=output_dir,
            options=options,
            max_workers=workers,
            base_input_dir=base_input_dir,
            progress_callback=_on_plain_batch,
            cancel_event=cancel_event,
        )
    finally:
        reporter.finish()


def _handle_convert(argv: Sequence[str]) -> int:
    """Handle direct conversion (single file, multiple files, or directory)."""
    parser = build_convert_parser()
    ns = parser.parse_args(list(argv))
    _configure_logging(ns.verbose)

    if ns.workers < 1:
        _print_error("--workers must be at least 1.", json_output=ns.json_output)
        return 2
    if ns.ocr_dpi < 50 or ns.ocr_dpi > 1200:
        _print_error("--ocr-dpi must be between 50 and 1200.", json_output=ns.json_output)
        return 2

    input_paths = [Path(p) for p in ns.inputs]
    for path in input_paths:
        if not path.exists():
            _print_error(f"Input path does not exist: {path}", json_output=ns.json_output)
            return 2

    options = _options_from_args(ns)
    converter = PdfToWordConverter(options=options)
    cancel_event = threading.Event()
    show_progress = not ns.json_output

    # Single file mode
    if len(input_paths) == 1 and input_paths[0].is_file():
        out_path = Path(ns.output) if ns.output else None
        try:
            result = _convert_single(
                converter,
                input_paths[0],
                out_path,
                options,
                show_progress=show_progress,
                cancel_event=cancel_event,
            )
        except KeyboardInterrupt:
            cancel_event.set()
            _print_error("Conversion interrupted by user.", json_output=ns.json_output)
            return 130
        _print_summary([result], json_output=ns.json_output)
        return 0 if result.success else 1

    # Single directory mode
    if len(input_paths) == 1 and input_paths[0].is_dir():
        input_dir = input_paths[0]
        pdf_files = discover_pdfs(input_dir, recursive=ns.recursive)
        if not pdf_files:
            _print_error(f"No PDF files found in directory: {input_dir}", json_output=ns.json_output)
            return 2
        output_dir = Path(ns.output) if ns.output else input_dir
        try:
            results = _convert_batch_with_progress(
                converter,
                pdf_files,
                output_dir=output_dir,
                options=options,
                workers=ns.workers,
                base_input_dir=input_dir,
                show_progress=show_progress,
                cancel_event=cancel_event,
            )
        except KeyboardInterrupt:
            cancel_event.set()
            _print_error("Batch conversion interrupted by user.", json_output=ns.json_output)
            return 130
        _print_summary(results, json_output=ns.json_output)
        return 0 if results and all(r.success for r in results) else 1

    # Multiple inputs (files and/or directories)
    pdf_files_multi: list[Path] = []
    seen: set[Path] = set()
    for path in input_paths:
        discovered = discover_pdfs(path, recursive=ns.recursive)
        for pdf in discovered:
            resolved = pdf.resolve()
            if resolved not in seen:
                seen.add(resolved)
                pdf_files_multi.append(pdf)

    if not pdf_files_multi:
        _print_error("No PDF files found in the specified inputs.", json_output=ns.json_output)
        return 2

    try:
        if ns.output:
            results = _convert_batch_with_progress(
                converter,
                pdf_files_multi,
                output_dir=Path(ns.output),
                options=options,
                workers=ns.workers,
                base_input_dir=None,
                show_progress=show_progress,
                cancel_event=cancel_event,
            )
        else:
            results = _convert_multi_in_place(
                converter,
                pdf_files_multi,
                options=options,
                workers=ns.workers,
                show_progress=show_progress,
                cancel_event=cancel_event,
            )
    except KeyboardInterrupt:
        cancel_event.set()
        _print_error("Batch conversion interrupted by user.", json_output=ns.json_output)
        return 130

    _print_summary(results, json_output=ns.json_output)
    return 0 if results and all(r.success for r in results) else 1


def main(argv: Optional[Sequence[str]] = None) -> int:
    """CLI entrypoint returning a POSIX exit code (0=ok, 1=error, 2=bad args)."""
    args_list = list(sys.argv[1:] if argv is None else argv)

    if not args_list:
        build_convert_parser().print_help(sys.stderr)
        return 2

    first = args_list[0]
    try:
        if first == "gui":
            return _handle_gui(args_list[1:])
        if first in ("web", "serve"):
            return _handle_web(args_list[1:])
        if first == "info":
            return _handle_info(args_list[1:])
        if first == "convert" and not Path(first).exists():
            return _handle_convert(args_list[1:])
        return _handle_convert(args_list)
    except SystemExit as exc:
        if exc.code is None:
            return 0
        if isinstance(exc.code, int):
            return exc.code
        return 1
    except KeyboardInterrupt:
        _print_error("Interrupted by user.")
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
