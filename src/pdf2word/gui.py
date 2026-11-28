"""Desktop GUI for pdf2word built purely with Python stdlib Tkinter/ttk.

Provides a bilingual (Chinese/English) responsive interface with batch file &
folder queue management, collapsible conversion options, background worker
threads, live progress reporting, cancellation support, and cross-platform
output folder opening.
"""

from __future__ import annotations

import concurrent.futures
import datetime
import os
import queue
import re
import subprocess
import sys
import threading
import webbrowser
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext, ttk
except ImportError:  # pragma: no cover - headless Python builds without Tk
    tk = None  # type: ignore[assignment]
    filedialog = None  # type: ignore[assignment]
    messagebox = None  # type: ignore[assignment]
    scrolledtext = None  # type: ignore[assignment]
    ttk = None  # type: ignore[assignment]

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
from pdf2word.models import ConversionOptions, ConversionProgress, ConversionResult, OcrMode
from pdf2word.utils import discover_pdfs, resolve_output_path

_POLL_INTERVAL_MS = 80
_MAX_EVENTS_PER_TICK = 64


@dataclass(frozen=True)
class _QueueItem:
    """Immutable file task snapshot passed from UI thread to worker thread."""

    item_id: str
    pdf_path: Path
    base_dir: Optional[Path] = None


def _detect_ocr_backend() -> Optional[str]:
    """Safely probe the available OCR backend without failing on missing deps."""
    try:
        from pdf2word.extract.ocr_engine import OcrEngine

        return OcrEngine(ConversionOptions()).available_backend()
    except Exception:
        return None


def _parse_watermark_keywords(raw: str) -> list[str]:
    """Parse comma-separated Chinese/English watermark keywords."""
    if not raw or not raw.strip():
        return []
    normalized = raw.replace("，", ",")
    return [item.strip() for item in normalized.split(",") if item.strip()]


def _format_error_message(error: Optional[str], max_chars: int = 360) -> str:
    """Collapse multi-line exception messages into one readable, bounded line."""
    raw = (error or "Unknown error").strip()
    if not raw:
        return "Unknown error"
    collapsed = re.sub(r"\s*\r?\n+\s*", " | ", raw)
    collapsed = re.sub(r"[ \t\u00a0]{2,}", " ", collapsed)
    if max_chars > 3 and len(collapsed) > max_chars:
        return collapsed[: max_chars - 3].rstrip() + "..."
    return collapsed


def _open_folder(folder: Path) -> None:
    """Open ``folder`` in the OS native file manager."""
    target = folder.resolve()
    if sys.platform.startswith("win"):
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def _deduplicate_path(target: Path, used: set[str]) -> Path:
    """Avoid output filename collisions when converting files into one folder."""
    norm = os.path.normcase(str(target.resolve()))
    if norm not in used:
        used.add(norm)
        return target
    counter = 1
    while True:
        candidate = target.parent / f"{target.stem}_{counter}{target.suffix}"
        cand_norm = os.path.normcase(str(candidate.resolve()))
        if cand_norm not in used:
            used.add(cand_norm)
            return candidate
        counter += 1


def _run_conversion_worker(
    items: list[_QueueItem],
    options: ConversionOptions,
    custom_output_dir: Optional[Path],
    workers: int,
    event_queue: "queue.Queue[tuple[Any, ...]]",
    cancel_event: threading.Event,
) -> None:
    """Execute PDF conversions on a background thread.

    Strictly thread-safe: never touches Tkinter widgets or tk.Variables. All UI
    updates are pushed as plain tuples into ``event_queue``.
    """
    converter = PdfToWordConverter(options=options)
    total = len(items)
    succeeded = 0
    failed = 0
    cancelled = 0
    last_output_dir: Optional[Path] = custom_output_dir

    try:
        if custom_output_dir is not None:
            try:
                custom_output_dir.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                event_queue.put(
                    ("log", "ERROR", f"无法创建输出目录 / Cannot create output dir: {exc}")
                )
                failed = total
                return

        # Pre-compute deduplicated output paths for custom output directory
        target_map: dict[str, Optional[Path]] = {}
        if custom_output_dir is not None:
            used_targets: set[str] = set()
            for item in items:
                raw_target = resolve_output_path(
                    item.pdf_path,
                    output=custom_output_dir,
                    base_input_dir=item.base_dir,
                )
                target_map[item.item_id] = _deduplicate_path(raw_target, used_targets)
        else:
            for item in items:
                target_map[item.item_id] = None

        def _convert_one(item: _QueueItem) -> ConversionResult:
            out_path = target_map.get(item.item_id)
            if cancel_event.is_set():
                return ConversionResult(
                    input_path=str(item.pdf_path),
                    output_path=str(out_path) if out_path else "",
                    success=False,
                    error="Conversion was cancelled.",
                )

            event_queue.put(("file_start", item.item_id, item.pdf_path.name))
            if out_path is not None:
                out_path.parent.mkdir(parents=True, exist_ok=True)

            def _on_progress(prog: ConversionProgress) -> None:
                event_queue.put(
                    (
                        "file_progress",
                        item.item_id,
                        prog.current_page,
                        prog.total_pages,
                        prog.percent,
                        prog.stage,
                        prog.message,
                    )
                )

            try:
                return converter.convert(
                    item.pdf_path,
                    output_path=out_path,
                    options=options,
                    progress_callback=_on_progress,
                    cancel_event=cancel_event,
                )
            except Exception as exc:  # pragma: no cover - defensive guard
                return ConversionResult(
                    input_path=str(item.pdf_path),
                    output_path=str(out_path) if out_path else "",
                    success=False,
                    error=str(exc),
                )

        def _record_result(item: _QueueItem, res: ConversionResult) -> None:
            nonlocal succeeded, failed, cancelled, last_output_dir
            if (
                cancel_event.is_set()
                and not res.success
                and "cancel" in (res.error or "").lower()
            ):
                cancelled += 1
                event_queue.put(("file_cancelled", item.item_id))
                return
            if res.success:
                succeeded += 1
                if res.output_path:
                    last_output_dir = Path(res.output_path).parent
            else:
                failed += 1
            event_queue.put(("file_done", item.item_id, res))

        effective_workers = max(1, min(workers, total))
        if effective_workers == 1:
            for item in items:
                if cancel_event.is_set():
                    cancelled += 1
                    event_queue.put(("file_cancelled", item.item_id))
                    continue
                _record_result(item, _convert_one(item))
        else:
            with concurrent.futures.ThreadPoolExecutor(max_workers=effective_workers) as pool:
                future_to_item: dict[concurrent.futures.Future[ConversionResult], _QueueItem] = {}
                for item in items:
                    if cancel_event.is_set():
                        cancelled += 1
                        event_queue.put(("file_cancelled", item.item_id))
                        continue
                    fut = pool.submit(_convert_one, item)
                    future_to_item[fut] = item

                for fut in concurrent.futures.as_completed(future_to_item):
                    item = future_to_item[fut]
                    _record_result(item, fut.result())
    except Exception as exc:  # pragma: no cover - defensive guard
        event_queue.put(("log", "ERROR", f"后台任务异常 / Worker error: {exc}"))
    finally:
        event_queue.put(("batch_done", succeeded, failed, cancelled, last_output_dir))


class Pdf2WordApp:
    """Tkinter desktop application for PDF to Word conversion."""

    def __init__(self, root: "tk.Tk") -> None:
        self.root = root
        self._version = _get_version()
        self.root.title(
            f"PDF 转 Word 转换器 v{self._version} / PDF to Word Converter"
        )
        self.root.geometry("1000x800")
        self.root.minsize(840, 660)

        self._items: dict[str, _QueueItem] = {}
        self._path_index: set[Path] = set()
        self._item_progress: dict[str, float] = {}
        self._running = False
        self._options_expanded = True
        self._cancel_event: Optional[threading.Event] = None
        self._worker_thread: Optional[threading.Thread] = None
        self._event_queue: "queue.Queue[tuple[Any, ...]]" = queue.Queue()
        self._last_output_dir: Optional[Path] = None
        self._batch_watermarks_removed: int = 0
        self._web_server: Any = None
        self._web_thread: Optional[threading.Thread] = None
        self._web_url: Optional[str] = None

        # Tk variables (accessed ONLY on the main UI thread)
        self.recursive_var = tk.BooleanVar(value=False)
        self.use_custom_out_var = tk.BooleanVar(value=False)
        self.output_dir_var = tk.StringVar(value="")

        self.pages_var = tk.StringVar(value="")
        self.password_var = tk.StringVar(value="")
        self.show_password_var = tk.BooleanVar(value=False)
        self.ocr_mode_var = tk.StringVar(value=OcrMode.AUTO.value)
        self.ocr_lang_var = tk.StringVar(value="chi_sim+eng")
        self.ocr_dpi_var = tk.IntVar(value=200)
        self.workers_var = tk.IntVar(value=4)

        self.extract_tables_var = tk.BooleanVar(value=True)
        self.extract_images_var = tk.BooleanVar(value=True)
        self.detect_headings_var = tk.BooleanVar(value=True)
        self.detect_lists_var = tk.BooleanVar(value=True)
        self.preserve_hf_var = tk.BooleanVar(value=True)
        self.keep_breaks_var = tk.BooleanVar(value=True)
        self.cjk_font_var = tk.StringVar(value="Microsoft YaHei")
        self.latin_font_var = tk.StringVar(value="Calibri")

        # Watermark removal options (default enabled in GUI for convenience)
        self.remove_watermarks_var = tk.BooleanVar(value=True)
        self.watermark_keywords_var = tk.StringVar(value="")
        self.watermark_remove_images_var = tk.BooleanVar(value=True)
        self.watermark_clean_scanned_var = tk.BooleanVar(value=False)

        self.progress_var = tk.DoubleVar(value=0.0)
        self.status_var = tk.StringVar(value="就绪 / Ready — 请添加 PDF 文件开始转换")

        self._configure_style()
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        available = style.theme_names()
        for preferred in ("vista", "aqua", "clam"):
            if preferred in available:
                style.theme_use(preferred)
                break

        base_font = ("Microsoft YaHei UI", 9) if sys.platform.startswith("win") else ("Helvetica", 10)
        title_font = ("Microsoft YaHei UI", 13, "bold") if sys.platform.startswith("win") else ("Helvetica", 14, "bold")
        style.configure(".", font=base_font)
        style.configure("Header.TLabel", font=title_font)
        style.configure("Muted.TLabel", foreground="#555555")
        style.configure("Badge.TLabel", foreground="#1b5e20")
        style.configure("Accent.TButton", font=(base_font[0], base_font[1], "bold"))
        style.configure("Treeview", rowheight=26)

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill=tk.BOTH, expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(2, weight=3)
        container.rowconfigure(6, weight=2)

        # --- Row 0: Header ---
        header = ttk.Frame(container)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        header.columnconfigure(0, weight=1)

        title_lbl = ttk.Label(
            header,
            text=f"PDF 转 Word 转换器 v{self._version}  |  PDF to Word Converter",
            style="Header.TLabel",
        )
        title_lbl.grid(row=0, column=0, sticky="w")

        ocr_backend = _detect_ocr_backend()
        ocr_text = (
            f"v{self._version}  |  OCR: {ocr_backend}"
            if ocr_backend
            else f"v{self._version}  |  OCR: 未安装 / Unavailable"
        )
        badge = ttk.Label(
            header,
            text=ocr_text,
            style="Badge.TLabel" if ocr_backend else "Muted.TLabel",
        )
        badge.grid(row=0, column=1, sticky="e")

        # --- Row 1: File Queue Toolbar ---
        toolbar = ttk.Frame(container)
        toolbar.grid(row=1, column=0, sticky="ew", pady=(0, 6))

        self.btn_add_files = ttk.Button(
            toolbar, text="添加 PDF / Add Files", command=self._on_add_files
        )
        self.btn_add_files.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_add_folder = ttk.Button(
            toolbar, text="添加文件夹 / Add Folder", command=self._on_add_folder
        )
        self.btn_add_folder.pack(side=tk.LEFT, padx=(0, 6))

        self.chk_recursive = ttk.Checkbutton(
            toolbar,
            text="包含子目录 / Recursive",
            variable=self.recursive_var,
        )
        self.chk_recursive.pack(side=tk.LEFT, padx=(0, 14))

        self.btn_remove = ttk.Button(
            toolbar, text="移除选中 / Remove", command=self._on_remove_selected
        )
        self.btn_remove.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_clear = ttk.Button(
            toolbar, text="清空列表 / Clear", command=self._on_clear_list
        )
        self.btn_clear.pack(side=tk.LEFT, padx=(0, 12))

        self.btn_web_ui = ttk.Button(
            toolbar, text="启动网页版 / Web UI", command=self._on_launch_web_ui
        )
        self.btn_web_ui.pack(side=tk.LEFT)

        self.count_label = ttk.Label(toolbar, text="0 个文件 / 0 files", style="Muted.TLabel")
        self.count_label.pack(side=tk.RIGHT)

        # --- Row 2: File List Treeview ---
        tree_frame = ttk.Frame(container)
        tree_frame.grid(row=2, column=0, sticky="nsew", pady=(0, 8))
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)

        columns = ("filename", "status", "pages", "tables", "images", "elapsed")
        self.tree = ttk.Treeview(
            tree_frame,
            columns=columns,
            show="headings",
            selectmode="extended",
        )
        self.tree.heading("filename", text="文件名 / File")
        self.tree.heading("status", text="状态 / Status")
        self.tree.heading("pages", text="页数 / Pages")
        self.tree.heading("tables", text="表格 / Tables")
        self.tree.heading("images", text="图片 / Images")
        self.tree.heading("elapsed", text="耗时 / Time")

        self.tree.column("filename", width=330, minwidth=180, anchor="w")
        self.tree.column("status", width=180, minwidth=110, anchor="w")
        self.tree.column("pages", width=85, minwidth=65, anchor="center")
        self.tree.column("tables", width=85, minwidth=65, anchor="center")
        self.tree.column("images", width=85, minwidth=65, anchor="center")
        self.tree.column("elapsed", width=90, minwidth=70, anchor="e")

        self.tree.tag_configure("done", foreground="#1b5e20")
        self.tree.tag_configure("failed", foreground="#b71c1c")
        self.tree.tag_configure("running", foreground="#0d47a1")
        self.tree.tag_configure("cancelled", foreground="#e65100")

        y_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        # --- Row 3: Output Directory Selector ---
        out_frame = ttk.LabelFrame(container, text="输出位置 / Output Location", padding=8)
        out_frame.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        out_frame.columnconfigure(2, weight=1)

        self.rb_same_dir = ttk.Radiobutton(
            out_frame,
            text="与源文件同目录 / Same as source",
            variable=self.use_custom_out_var,
            value=False,
            command=self._sync_output_controls,
        )
        self.rb_same_dir.grid(row=0, column=0, sticky="w", padx=(0, 12))

        self.rb_custom_dir = ttk.Radiobutton(
            out_frame,
            text="自定义目录 / Custom folder:",
            variable=self.use_custom_out_var,
            value=True,
            command=self._sync_output_controls,
        )
        self.rb_custom_dir.grid(row=0, column=1, sticky="w", padx=(0, 6))

        self.ent_output_dir = ttk.Entry(out_frame, textvariable=self.output_dir_var)
        self.ent_output_dir.grid(row=0, column=2, sticky="ew", padx=(0, 6))

        self.btn_browse_out = ttk.Button(
            out_frame, text="浏览 / Browse", command=self._on_browse_output
        )
        self.btn_browse_out.grid(row=0, column=3, sticky="e")

        self._sync_output_controls()

        # --- Row 4: Collapsible Options Panel ---
        opts_outer = ttk.Frame(container)
        opts_outer.grid(row=4, column=0, sticky="ew", pady=(0, 8))
        opts_outer.columnconfigure(0, weight=1)

        self.btn_toggle_opts = ttk.Button(
            opts_outer,
            text="▼ 转换选项 / Conversion Options",
            command=self._toggle_options,
        )
        self.btn_toggle_opts.grid(row=0, column=0, sticky="w")

        self.opts_panel = ttk.LabelFrame(opts_outer, padding=10)
        self.opts_panel.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        for col in (1, 3, 5):
            self.opts_panel.columnconfigure(col, weight=1)

        # Options Row 0: Pages, Password, Workers
        ttk.Label(self.opts_panel, text="页码范围 / Pages:").grid(
            row=0, column=0, sticky="w", padx=(0, 6), pady=3
        )
        self.ent_pages = ttk.Entry(self.opts_panel, textvariable=self.pages_var, width=18)
        self.ent_pages.grid(row=0, column=1, sticky="ew", padx=(0, 14), pady=3)

        ttk.Label(self.opts_panel, text="PDF 密码 / Password:").grid(
            row=0, column=2, sticky="w", padx=(0, 6), pady=3
        )
        pw_frame = ttk.Frame(self.opts_panel)
        pw_frame.grid(row=0, column=3, sticky="ew", padx=(0, 14), pady=3)
        pw_frame.columnconfigure(0, weight=1)
        self.ent_password = ttk.Entry(pw_frame, textvariable=self.password_var, show="*", width=16)
        self.ent_password.grid(row=0, column=0, sticky="ew")
        ttk.Checkbutton(
            pw_frame,
            text="显示",
            variable=self.show_password_var,
            command=self._toggle_password_visibility,
        ).grid(row=0, column=1, padx=(4, 0))

        ttk.Label(self.opts_panel, text="并发数 / Workers:").grid(
            row=0, column=4, sticky="w", padx=(0, 6), pady=3
        )
        self.spn_workers = ttk.Spinbox(
            self.opts_panel, from_=1, to=16, textvariable=self.workers_var, width=6
        )
        self.spn_workers.grid(row=0, column=5, sticky="w", pady=3)

        # Options Row 1: OCR Mode, OCR Lang, OCR DPI
        ttk.Label(self.opts_panel, text="OCR 模式 / Mode:").grid(
            row=1, column=0, sticky="w", padx=(0, 6), pady=3
        )
        self.cmb_ocr = ttk.Combobox(
            self.opts_panel,
            textvariable=self.ocr_mode_var,
            values=[m.value for m in OcrMode],
            state="readonly",
            width=15,
        )
        self.cmb_ocr.grid(row=1, column=1, sticky="ew", padx=(0, 14), pady=3)

        ttk.Label(self.opts_panel, text="OCR 语言 / Lang:").grid(
            row=1, column=2, sticky="w", padx=(0, 6), pady=3
        )
        self.ent_ocr_lang = ttk.Entry(self.opts_panel, textvariable=self.ocr_lang_var, width=18)
        self.ent_ocr_lang.grid(row=1, column=3, sticky="ew", padx=(0, 14), pady=3)

        ttk.Label(self.opts_panel, text="OCR DPI:").grid(
            row=1, column=4, sticky="w", padx=(0, 6), pady=3
        )
        self.spn_ocr_dpi = ttk.Spinbox(
            self.opts_panel, from_=72, to=600, increment=20, textvariable=self.ocr_dpi_var, width=6
        )
        self.spn_ocr_dpi.grid(row=1, column=5, sticky="w", pady=3)

        # Options Row 2: CJK / Latin Fonts + Hint
        ttk.Label(self.opts_panel, text="中文字体 / CJK Font:").grid(
            row=2, column=0, sticky="w", padx=(0, 6), pady=3
        )
        self.ent_cjk_font = ttk.Entry(self.opts_panel, textvariable=self.cjk_font_var, width=18)
        self.ent_cjk_font.grid(row=2, column=1, sticky="ew", padx=(0, 14), pady=3)

        ttk.Label(self.opts_panel, text="英文字体 / Latin Font:").grid(
            row=2, column=2, sticky="w", padx=(0, 6), pady=3
        )
        self.ent_latin_font = ttk.Entry(self.opts_panel, textvariable=self.latin_font_var, width=18)
        self.ent_latin_font.grid(row=2, column=3, sticky="ew", padx=(0, 14), pady=3)

        ttk.Label(
            self.opts_panel,
            text="页码示例: 1-5,8 (留空=全部)",
            style="Muted.TLabel",
        ).grid(row=2, column=4, columnspan=2, sticky="w", pady=3)

        # Options Row 3: Feature Checkboxes
        chk_row = ttk.Frame(self.opts_panel)
        chk_row.grid(row=3, column=0, columnspan=6, sticky="ew", pady=(6, 0))

        self.option_checks = [
            ttk.Checkbutton(chk_row, text="提取表格 / Tables", variable=self.extract_tables_var),
            ttk.Checkbutton(chk_row, text="提取图片 / Images", variable=self.extract_images_var),
            ttk.Checkbutton(chk_row, text="识别标题 / Headings", variable=self.detect_headings_var),
            ttk.Checkbutton(chk_row, text="识别列表 / Lists", variable=self.detect_lists_var),
            ttk.Checkbutton(chk_row, text="页眉页脚 / Headers", variable=self.preserve_hf_var),
            ttk.Checkbutton(chk_row, text="保留分页 / Page Breaks", variable=self.keep_breaks_var),
        ]
        for chk in self.option_checks:
            chk.pack(side=tk.LEFT, padx=(0, 12))

        # Options Row 4: Watermark Removal Group
        wm_frame = ttk.LabelFrame(
            self.opts_panel, text="去水印 / Watermark Removal", padding=(8, 4)
        )
        wm_frame.grid(row=4, column=0, columnspan=6, sticky="ew", pady=(8, 0))
        wm_frame.columnconfigure(2, weight=1)

        self.chk_remove_wm = ttk.Checkbutton(
            wm_frame,
            text="启用去水印 / Remove Watermarks",
            variable=self.remove_watermarks_var,
            command=self._sync_watermark_controls,
        )
        self.chk_remove_wm.grid(row=0, column=0, sticky="w", padx=(0, 14), pady=2)

        ttk.Label(wm_frame, text="自定义水印关键词 (逗号分隔):").grid(
            row=0, column=1, sticky="w", padx=(0, 6), pady=2
        )
        self.ent_wm_keywords = ttk.Entry(
            wm_frame, textvariable=self.watermark_keywords_var, width=28
        )
        self.ent_wm_keywords.grid(row=0, column=2, sticky="ew", padx=(0, 10), pady=2)

        ttk.Label(
            wm_frame,
            text="例: 机密,内部资料,草稿,DRAFT",
            style="Muted.TLabel",
        ).grid(row=0, column=3, sticky="w", pady=2)

        wm_sub_row = ttk.Frame(wm_frame)
        wm_sub_row.grid(row=1, column=0, columnspan=4, sticky="w", pady=(2, 0))

        self.chk_wm_images = ttk.Checkbutton(
            wm_sub_row,
            text="去除图片水印 / Remove Image Watermarks",
            variable=self.watermark_remove_images_var,
        )
        self.chk_wm_images.pack(side=tk.LEFT, padx=(0, 16))

        self.chk_wm_scanned = ttk.Checkbutton(
            wm_sub_row,
            text="扫描件去水印 (OCR) / Clean Scanned (OCR)",
            variable=self.watermark_clean_scanned_var,
        )
        self.chk_wm_scanned.pack(side=tk.LEFT)

        self._sync_watermark_controls()

        # --- Row 5: Action Buttons & Progress Bar ---
        action_frame = ttk.Frame(container)
        action_frame.grid(row=5, column=0, sticky="ew", pady=(0, 8))
        action_frame.columnconfigure(0, weight=1)

        btn_bar = ttk.Frame(action_frame)
        btn_bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        self.btn_start = ttk.Button(
            btn_bar,
            text="▶ 开始转换 / Start Conversion",
            style="Accent.TButton",
            command=self._on_start,
        )
        self.btn_start.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_cancel = ttk.Button(
            btn_bar,
            text="■ 取消 / Cancel",
            command=self._on_cancel,
            state=tk.DISABLED,
        )
        self.btn_cancel.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_open_out = ttk.Button(
            btn_bar,
            text="打开输出目录 / Open Output Folder",
            command=self._on_open_output_folder,
        )
        self.btn_open_out.pack(side=tk.RIGHT)

        self.progress_bar = ttk.Progressbar(
            action_frame,
            orient=tk.HORIZONTAL,
            mode="determinate",
            maximum=100.0,
            variable=self.progress_var,
        )
        self.progress_bar.grid(row=1, column=0, sticky="ew")

        self.lbl_status = ttk.Label(action_frame, textvariable=self.status_var, style="Muted.TLabel")
        self.lbl_status.grid(row=2, column=0, sticky="w", pady=(4, 0))

        # --- Row 6: Live Log Pane ---
        log_frame = ttk.LabelFrame(container, text="转换日志 / Conversion Log", padding=6)
        log_frame.grid(row=6, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=8,
            wrap=tk.WORD,
            state=tk.DISABLED,
            font=("Consolas", 9) if sys.platform.startswith("win") else ("Courier", 9),
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")

        log_btns = ttk.Frame(log_frame)
        log_btns.grid(row=1, column=0, sticky="e", pady=(4, 0))
        ttk.Button(log_btns, text="清空日志 / Clear Log", command=self._on_clear_log).pack(
            side=tk.RIGHT
        )

    # ------------------------------------------------------------------
    # UI helpers (main thread only)
    # ------------------------------------------------------------------

    def _log(self, level: str, message: str) -> None:
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        raw_lines = [ln.strip() for ln in str(message).splitlines() if ln.strip()]
        if not raw_lines:
            raw_lines = [""]
        prefix = f"[{timestamp}] [{level}] "
        formatted_lines = [f"{prefix}{raw_lines[0]}"]
        for cont in raw_lines[1:]:
            formatted_lines.append(f"{prefix}  | {cont}")
        text = "\n".join(formatted_lines) + "\n"
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, text)
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _on_clear_log(self) -> None:
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _toggle_options(self) -> None:
        self._options_expanded = not self._options_expanded
        if self._options_expanded:
            self.opts_panel.grid()
            self.btn_toggle_opts.configure(text="▼ 转换选项 / Conversion Options")
        else:
            self.opts_panel.grid_remove()
            self.btn_toggle_opts.configure(text="▶ 转换选项 / Conversion Options")

    def _toggle_password_visibility(self) -> None:
        self.ent_password.configure(show="" if self.show_password_var.get() else "*")

    def _sync_output_controls(self) -> None:
        enabled = self.use_custom_out_var.get() and not self._running
        state = tk.NORMAL if enabled else tk.DISABLED
        self.ent_output_dir.configure(state=state)
        self.btn_browse_out.configure(state=state)

    def _sync_watermark_controls(self) -> None:
        enabled = self.remove_watermarks_var.get() and not self._running
        state = tk.NORMAL if enabled else tk.DISABLED
        self.ent_wm_keywords.configure(state=state)
        self.chk_wm_images.configure(state=state)
        self.chk_wm_scanned.configure(state=state)

    def _update_file_count(self) -> None:
        n = len(self._items)
        self.count_label.configure(text=f"{n} 个文件 / {n} files")

    def _set_controls_running(self, running: bool) -> None:
        self._running = running
        idle_state = tk.DISABLED if running else tk.NORMAL
        self.btn_start.configure(state=idle_state)
        self.btn_cancel.configure(state=tk.NORMAL if running else tk.DISABLED)
        self.btn_add_files.configure(state=idle_state)
        self.btn_add_folder.configure(state=idle_state)
        self.btn_remove.configure(state=idle_state)
        self.btn_clear.configure(state=idle_state)
        self.chk_recursive.configure(state=idle_state)
        self.rb_same_dir.configure(state=idle_state)
        self.rb_custom_dir.configure(state=idle_state)
        self.chk_remove_wm.configure(state=idle_state)
        self._sync_output_controls()
        self._sync_watermark_controls()

        for widget in (
            self.ent_pages,
            self.ent_password,
            self.spn_workers,
            self.ent_ocr_lang,
            self.spn_ocr_dpi,
            self.ent_cjk_font,
            self.ent_latin_font,
            *self.option_checks,
        ):
            widget.configure(state=idle_state)
        self.cmb_ocr.configure(state=tk.DISABLED if running else "readonly")

    def _add_pdf_paths(self, paths: list[Path], base_dir: Optional[Path] = None) -> int:
        added = 0
        for path in paths:
            resolved = path.resolve()
            if resolved in self._path_index:
                continue
            self._path_index.add(resolved)
            item_id = self.tree.insert(
                "",
                tk.END,
                values=(path.name, "待转换 / Pending", "-", "-", "-", "-"),
            )
            self._items[item_id] = _QueueItem(
                item_id=item_id,
                pdf_path=path,
                base_dir=base_dir,
            )
            self._item_progress[item_id] = 0.0
            added += 1
        self._update_file_count()
        return added

    def _on_add_files(self) -> None:
        selected = filedialog.askopenfilenames(
            title="选择 PDF 文件 / Select PDF Files",
            filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")],
        )
        if not selected:
            return
        added = self._add_pdf_paths([Path(p) for p in selected])
        self._log("INFO", f"已添加 {added} 个 PDF 文件 / Added {added} PDF file(s).")

    def _on_add_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含 PDF 的文件夹 / Select Folder")
        if not folder:
            return
        folder_path = Path(folder)
        pdfs = discover_pdfs(folder_path, recursive=self.recursive_var.get())
        if not pdfs:
            messagebox.showinfo(
                "未找到 PDF / No PDFs Found",
                f"目录中未找到 PDF 文件：\n{folder_path}",
            )
            return
        added = self._add_pdf_paths(pdfs, base_dir=folder_path)
        self._log(
            "INFO",
            f"从文件夹 {folder_path} 添加了 {added} 个 PDF / Added {added} PDF(s) from folder.",
        )

    def _on_remove_selected(self) -> None:
        selection = self.tree.selection()
        if not selection:
            return
        for item_id in selection:
            item = self._items.pop(item_id, None)
            if item is not None:
                self._path_index.discard(item.pdf_path.resolve())
            self._item_progress.pop(item_id, None)
            self.tree.delete(item_id)
        self._update_file_count()

    def _on_clear_list(self) -> None:
        for item_id in list(self._items.keys()):
            self.tree.delete(item_id)
        self._items.clear()
        self._path_index.clear()
        self._item_progress.clear()
        self.progress_var.set(0.0)
        self.status_var.set("就绪 / Ready")
        self._update_file_count()

    def _on_browse_output(self) -> None:
        folder = filedialog.askdirectory(title="选择输出目录 / Select Output Directory")
        if folder:
            self.output_dir_var.set(folder)

    def _on_open_output_folder(self) -> None:
        target: Optional[Path] = None
        if self.use_custom_out_var.get() and self.output_dir_var.get().strip():
            target = Path(self.output_dir_var.get().strip())
        elif self._last_output_dir is not None and self._last_output_dir.exists():
            target = self._last_output_dir
        elif self._items:
            first_item = next(iter(self._items.values()))
            target = first_item.pdf_path.parent

        if target is None or not target.exists():
            messagebox.showinfo(
                "提示 / Info",
                "尚未生成输出目录，请先添加文件或指定输出文件夹。\n"
                "No output directory available yet.",
            )
            return

        try:
            _open_folder(target)
        except OSError as exc:
            messagebox.showerror("打开失败 / Open Failed", str(exc))

    def _build_options_snapshot(self) -> tuple[ConversionOptions, int, Optional[Path]]:
        """Read and validate Tk variables on the main thread before spawning worker."""
        try:
            workers = int(self.workers_var.get())
        except (tk.TclError, ValueError):
            raise ValueError("并发线程数必须为正整数 / Workers must be a positive integer.")
        if workers < 1 or workers > 32:
            raise ValueError("并发线程数范围应为 1-32 / Workers must be between 1 and 32.")

        try:
            ocr_dpi = int(self.ocr_dpi_var.get())
        except (tk.TclError, ValueError):
            raise ValueError("OCR DPI 必须为整数 / OCR DPI must be an integer.")
        if ocr_dpi < 50 or ocr_dpi > 1200:
            raise ValueError("OCR DPI 范围应为 50-1200 / OCR DPI must be between 50 and 1200.")

        custom_out: Optional[Path] = None
        if self.use_custom_out_var.get():
            raw_out = self.output_dir_var.get().strip()
            if not raw_out:
                raise ValueError("请先选择自定义输出目录 / Please specify a custom output folder.")
            custom_out = Path(raw_out)

        pages_str = self.pages_var.get().strip() or None
        password_str = self.password_var.get() or None
        ocr_lang = self.ocr_lang_var.get().strip() or "chi_sim+eng"
        cjk_font = self.cjk_font_var.get().strip() or "Microsoft YaHei"
        latin_font = self.latin_font_var.get().strip() or "Calibri"

        options = ConversionOptions(
            pages=pages_str,
            password=password_str,
            ocr_mode=OcrMode(self.ocr_mode_var.get()),
            ocr_lang=ocr_lang,
            ocr_dpi=ocr_dpi,
            extract_tables=bool(self.extract_tables_var.get()),
            extract_images=bool(self.extract_images_var.get()),
            detect_headings=bool(self.detect_headings_var.get()),
            detect_lists=bool(self.detect_lists_var.get()),
            preserve_headers_footers=bool(self.preserve_hf_var.get()),
            keep_page_breaks=bool(self.keep_breaks_var.get()),
            default_cjk_font=cjk_font,
            default_latin_font=latin_font,
            remove_watermarks=bool(self.remove_watermarks_var.get()),
            watermark_keywords=_parse_watermark_keywords(self.watermark_keywords_var.get()),
            watermark_remove_images=bool(self.watermark_remove_images_var.get()),
            watermark_clean_scanned=bool(self.watermark_clean_scanned_var.get()),
        )
        return options, workers, custom_out

    def _on_launch_web_ui(self) -> None:
        """Start the local pdf2word Web UI in a background daemon thread and open browser."""
        if (
            self._web_server is not None
            and self._web_thread is not None
            and self._web_thread.is_alive()
            and self._web_url
        ):
            self._log("INFO", f"正在浏览器中打开网页版 / Opening Web UI: {self._web_url}")
            try:
                webbrowser.open(self._web_url)
            except Exception as exc:
                messagebox.showerror("打开浏览器失败 / Browser Error", str(exc))
            return

        try:
            from pdf2word.web.server import create_server

            try:
                server = create_server(host="127.0.0.1", port=8765)
            except OSError:
                server = create_server(host="127.0.0.1", port=0)

            actual_port = server.server_address[1]
            url = f"http://127.0.0.1:{actual_port}"
            thread = threading.Thread(
                target=server.serve_forever,
                daemon=True,
                name="pdf2word-gui-web-server",
            )
            thread.start()
        except Exception as exc:
            self._log("ERROR", f"启动网页版失败 / Failed to start Web UI: {exc}")
            messagebox.showerror(
                "启动网页版失败 / Web UI Error",
                f"无法启动本地 Web 服务：\n{exc}",
            )
            return

        self._web_server = server
        self._web_thread = thread
        self._web_url = url
        self.btn_web_ui.configure(text=f"打开网页版 / Web UI (:{actual_port})")
        self._log("INFO", f"网页版已启动 / Web UI running at {url}")
        self.status_var.set(f"网页版已启动 / Web UI: {url}")
        try:
            webbrowser.open(url)
        except Exception as exc:
            self._log("WARN", f"未能自动打开浏览器，请手动访问 {url}: {exc}")

    def _on_start(self) -> None:
        if self._running:
            return
        if not self._items:
            messagebox.showwarning(
                "未选择文件 / No Files",
                "请先添加至少一个 PDF 文件。\nPlease add at least one PDF file first.",
            )
            return

        try:
            options, workers, custom_out = self._build_options_snapshot()
        except ValueError as exc:
            messagebox.showerror("选项错误 / Invalid Option", str(exc))
            return

        # Snapshot items in Treeview display order
        ordered_items: list[_QueueItem] = []
        for item_id in self.tree.get_children():
            item = self._items.get(item_id)
            if item is not None:
                ordered_items.append(item)
                self._item_progress[item_id] = 0.0
                self.tree.item(
                    item_id,
                    values=(item.pdf_path.name, "等待中 / Queued", "-", "-", "-", "-"),
                    tags=(),
                )

        self._event_queue = queue.Queue()
        self._cancel_event = threading.Event()
        self._batch_watermarks_removed = 0
        self.progress_var.set(0.0)
        self.status_var.set(f"开始转换 {len(ordered_items)} 个文件... / Starting...")
        self._set_controls_running(True)
        self._log(
            "INFO",
            f"开始批量转换 ({len(ordered_items)} 个文件, workers={workers}, "
            f"ocr={options.ocr_mode.value}, remove_watermarks={options.remove_watermarks})",
        )

        self._worker_thread = threading.Thread(
            target=_run_conversion_worker,
            args=(
                ordered_items,
                options,
                custom_out,
                workers,
                self._event_queue,
                self._cancel_event,
            ),
            daemon=True,
            name="pdf2word-gui-worker",
        )
        self._worker_thread.start()
        self.root.after(_POLL_INTERVAL_MS, self._poll_queue)

    def _on_cancel(self) -> None:
        if self._running and self._cancel_event is not None and not self._cancel_event.is_set():
            self._cancel_event.set()
            self.btn_cancel.configure(state=tk.DISABLED)
            self.status_var.set("正在取消... / Cancelling...")
            self._log("WARN", "已请求取消转换 / Cancellation requested by user.")

    def _refresh_overall_progress(self) -> None:
        if not self._item_progress:
            self.progress_var.set(0.0)
            return
        avg = sum(self._item_progress.values()) / len(self._item_progress)
        self.progress_var.set(max(0.0, min(100.0, avg)))

    def _poll_queue(self) -> None:
        """Drain worker events on the main Tk thread and update widgets."""
        finished = False
        processed = 0

        while processed < _MAX_EVENTS_PER_TICK:
            try:
                event = self._event_queue.get_nowait()
            except queue.Empty:
                break
            processed += 1

            kind = event[0]
            if kind == "file_start":
                _, item_id, filename = event
                if self.tree.exists(item_id):
                    self.tree.item(
                        item_id,
                        values=(filename, "转换中 / Converting...", "-", "-", "-", "-"),
                        tags=("running",),
                    )
                self.status_var.set(f"正在转换 / Converting: {filename}")
                self._log("INFO", f"开始转换 / Converting: {filename}")

            elif kind == "file_progress":
                _, item_id, cur_page, total_pages, percent, stage, _msg = event
                self._item_progress[item_id] = float(percent)
                if self.tree.exists(item_id):
                    item = self._items.get(item_id)
                    fname = item.pdf_path.name if item else ""
                    status_text = f"{stage} {percent:.0f}% ({cur_page}/{total_pages})"
                    self.tree.item(
                        item_id,
                        values=(fname, status_text, f"{cur_page}/{total_pages}", "-", "-", "-"),
                        tags=("running",),
                    )
                self._refresh_overall_progress()

            elif kind == "file_cancelled":
                _, item_id = event
                self._item_progress[item_id] = 100.0
                if self.tree.exists(item_id):
                    item = self._items.get(item_id)
                    fname = item.pdf_path.name if item else ""
                    self.tree.item(
                        item_id,
                        values=(fname, "已取消 / Cancelled", "-", "-", "-", "-"),
                        tags=("cancelled",),
                    )
                self._refresh_overall_progress()

            elif kind == "file_done":
                _, item_id, res = event
                result: ConversionResult = res
                self._item_progress[item_id] = 100.0
                fname = Path(result.input_path).name
                wm_removed = getattr(result, "watermarks_removed", 0)
                if wm_removed > 0:
                    self._batch_watermarks_removed += wm_removed
                if self.tree.exists(item_id):
                    if result.success:
                        done_status = (
                            f"完成 (去水印 {wm_removed}) / Done"
                            if wm_removed > 0
                            else "完成 / Done"
                        )
                        self.tree.item(
                            item_id,
                            values=(
                                fname,
                                done_status,
                                str(result.pages_converted),
                                str(result.tables_extracted),
                                str(result.images_extracted),
                                f"{result.elapsed_seconds:.2f}s",
                            ),
                            tags=("done",),
                        )
                    else:
                        short_err = _format_error_message(result.error, max_chars=48)
                        self.tree.item(
                            item_id,
                            values=(
                                fname,
                                f"失败 / Failed: {short_err}",
                                str(result.pages_converted),
                                str(result.tables_extracted),
                                str(result.images_extracted),
                                f"{result.elapsed_seconds:.2f}s",
                            ),
                            tags=("failed",),
                        )
                if result.success:
                    wm_log = f", 已去水印 {wm_removed} 处" if wm_removed > 0 else ""
                    self._log(
                        "OK",
                        f"{fname} -> {result.output_path} "
                        f"({result.pages_converted} 页, {result.tables_extracted} 表, "
                        f"{result.images_extracted} 图{wm_log}, {result.elapsed_seconds:.2f}s)",
                    )
                else:
                    formatted_err = _format_error_message(result.error, max_chars=360)
                    self._log("ERROR", f"{fname} 失败 / Failed: {formatted_err}")
                for warn in result.warnings:
                    self._log("WARN", f"{fname}: {warn}")
                self._refresh_overall_progress()

            elif kind == "log":
                _, level, msg = event
                self._log(level, msg)

            elif kind == "batch_done":
                _, succeeded, failed, cancelled, last_out_dir = event
                if last_out_dir is not None:
                    self._last_output_dir = last_out_dir
                self.progress_var.set(100.0 if (succeeded + failed + cancelled) > 0 else 0.0)
                wm_summary = (
                    f", 已去水印 {self._batch_watermarks_removed} 处"
                    if self._batch_watermarks_removed > 0
                    else ""
                )
                summary = (
                    f"完成 / Finished — 成功 {succeeded}, 失败 {failed}, 取消 {cancelled}{wm_summary}"
                )
                self.status_var.set(summary)
                self._log("INFO", summary)
                self._set_controls_running(False)
                finished = True
                break

        if not finished and self._running:
            self.root.after(_POLL_INTERVAL_MS, self._poll_queue)

    def _stop_web_server(self) -> None:
        server = self._web_server
        self._web_server = None
        if server is None:
            return

        def _shutdown() -> None:
            try:
                server.shutdown()
            except Exception:
                pass
            try:
                server.server_close()
            except Exception:
                pass

        threading.Thread(target=_shutdown, daemon=True, name="pdf2word-web-shutdown").start()

    def _on_close(self) -> None:
        if self._running:
            confirm = messagebox.askyesno(
                "确认退出 / Confirm Exit",
                "转换正在进行中，确定要取消并退出吗？\n"
                "Conversion is in progress. Cancel and exit?",
            )
            if not confirm:
                return
            if self._cancel_event is not None:
                self._cancel_event.set()
        self._stop_web_server()
        self.root.destroy()


def launch_gui() -> None:
    """Launch the pdf2word desktop Tkinter GUI."""
    if tk is None:
        raise RuntimeError(
            "Tkinter is not available in this Python installation. "
            "Please install python3-tk or use the CLI / Web UI (`pdf2word web`)."
        )
    root = tk.Tk()
    Pdf2WordApp(root)
    root.mainloop()


if __name__ == "__main__":
    launch_gui()
