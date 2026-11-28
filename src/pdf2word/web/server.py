"""Zero-dependency local HTTP server for the pdf2word Web UI.

Built strictly on Python's standard library (`http.server.ThreadingHTTPServer`,
`email.parser`, `zipfile`, `threading`) so it runs cleanly on Python 3.10–3.13+
without `cgi` or any external web framework.
"""

from __future__ import annotations

import concurrent.futures
import email.message
import email.parser
import email.policy
import io
import json
import mimetypes
import posixpath
import re
import shutil
import sys
import tempfile
import threading
import time
import urllib.parse
import uuid
import webbrowser
import zipfile
from dataclasses import dataclass, field
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Optional

from pdf2word.models import (
    ConversionOptions,
    ConversionProgress,
    ConversionResult,
    OcrMode,
)

def _resolve_static_dir() -> Path:
    """Resolve static assets directory, supporting PyInstaller frozen bundles."""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        frozen_static = Path(meipass) / "pdf2word" / "web" / "static"
        if frozen_static.is_dir():
            return frozen_static
    return Path(__file__).resolve().parent / "static"


STATIC_DIR = _resolve_static_dir()
MAX_FILE_SIZE_BYTES = 100 * 1024 * 1024  # 100 MB per PDF file
MAX_REQUEST_BODY_BYTES = 512 * 1024 * 1024  # 512 MB max total batch upload
DEFAULT_JOB_TTL_SECONDS = 3600  # 1 hour
CLEANUP_INTERVAL_SECONDS = 60
STREAM_CHUNK_SIZE = 64 * 1024

_EXTRA_MIME_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".ico": "image/x-icon",
    ".woff2": "font/woff2",
}


def _get_version() -> str:
    try:
        from pdf2word import __version__

        return str(__version__)
    except Exception:
        try:
            from importlib.metadata import version

            return version("pdf2word")
        except Exception:
            return "unknown"


def _detect_ocr_backend() -> Optional[str]:
    try:
        from pdf2word.extract.ocr_engine import OcrEngine

        engine = OcrEngine(ConversionOptions())
        return engine.available_backend()
    except Exception:
        return None


def _sanitize_display_filename(raw_name: str, fallback: str = "document.pdf") -> str:
    """Extract a clean basename safe for UI display and Content-Disposition."""
    if not raw_name:
        return fallback
    # Strip any Windows or POSIX directory components
    name = raw_name.replace("\\", "/").split("/")[-1]
    # Remove control characters and null bytes
    name = re.sub(r"[\x00-\x1f\x7f]", "", name).strip()
    if not name or name in {".", ".."}:
        return fallback
    return name


def _docx_filename_for(pdf_filename: str) -> str:
    """Derive a `.docx` filename from an uploaded `.pdf` display filename."""
    stem = Path(pdf_filename).stem
    if not stem:
        stem = "document"
    return f"{stem}.docx"


def _build_content_disposition(filename: str) -> str:
    """Build an RFC 5987 UTF-8 safe Content-Disposition attachment header."""
    clean = re.sub(r'[\r\n"\\]', "_", filename)
    ascii_fallback = "".join(ch if 32 <= ord(ch) < 127 else "_" for ch in clean).strip()
    if not ascii_fallback or ascii_fallback.startswith("."):
        ext = Path(clean).suffix or ".docx"
        ascii_fallback = f"download{ext}"
    encoded = urllib.parse.quote(clean, safe="")
    return f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded}'


def _parse_bool(value: Any, default: bool) -> bool:
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    text = str(value).strip().lower()
    if text in {"1", "true", "yes", "on"}:
        return True
    if text in {"0", "false", "no", "off"}:
        return False
    return default


def _parse_int(value: Any, default: int, lo: int, hi: int) -> int:
    if value is None or str(value).strip() == "":
        return default
    try:
        parsed = int(str(value).strip())
    except ValueError:
        return default
    return max(lo, min(hi, parsed))


def _parse_keywords(value: Any) -> list[str]:
    """Parse comma-separated watermark keywords (or a JSON list) into clean strings."""
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        return [str(item).strip() for item in value if str(item).strip()]
    text = str(value).strip()
    if not text:
        return []
    return [part.strip() for part in re.split(r"[,，、;；]+", text) if part.strip()]


@dataclass
class UploadedFile:
    field_name: str
    filename: str
    content_type: str
    data: bytes


@dataclass
class MultipartFormData:
    fields: dict[str, list[str]] = field(default_factory=dict)
    files: list[UploadedFile] = field(default_factory=list)

    def get_field(self, name: str, default: Optional[str] = None) -> Optional[str]:
        vals = self.fields.get(name)
        if not vals:
            return default
        return vals[-1]


class MultipartParseError(ValueError):
    """Raised when a multipart/form-data payload is malformed."""


def _extract_boundary(content_type: str) -> bytes:
    """Parse Content-Type header and return the multipart boundary bytes."""
    if not content_type:
        raise MultipartParseError("Missing Content-Type header.")
    msg = email.parser.Parser(policy=email.policy.default).parsestr(
        f"Content-Type: {content_type}\r\n\r\n"
    )
    if msg.get_content_type().lower() != "multipart/form-data":
        raise MultipartParseError("Content-Type must be multipart/form-data.")
    boundary = msg.get_param("boundary")
    if not boundary or not isinstance(boundary, str):
        raise MultipartParseError("Missing multipart boundary parameter.")
    return boundary.encode("latin-1", errors="strict")


def _extract_part_disposition(
    parsed_headers: email.message.Message,
) -> tuple[Optional[str], Optional[str]]:
    """Extract `name` and `filename` directly from parsed part headers."""
    cd = parsed_headers.get("Content-Disposition")
    if not cd:
        return None, None
    name = parsed_headers.get_param("name", header="content-disposition")
    filename = parsed_headers.get_filename()
    if isinstance(name, tuple):
        name = name[2]
    if filename is None:
        raw_fn = parsed_headers.get_param("filename", header="content-disposition")
        if isinstance(raw_fn, tuple):
            filename = raw_fn[2]
        elif isinstance(raw_fn, str):
            filename = raw_fn
    return (
        str(name) if name is not None else None,
        str(filename) if filename is not None else None,
    )


def parse_multipart_form_data(content_type: str, body: bytes) -> MultipartFormData:
    """Parse a `multipart/form-data` request body without using `cgi`.

    Preserves raw binary payloads byte-for-byte while properly decoding UTF-8
    field values and RFC 5987 / UTF-8 filenames.
    """
    boundary = _extract_boundary(content_type)
    delimiter = b"--" + boundary
    if delimiter not in body:
        raise MultipartParseError("Multipart boundary not found in request body.")

    result = MultipartFormData()
    raw_parts = body.split(delimiter)

    # raw_parts[0] is the preamble before the first boundary
    for part in raw_parts[1:]:
        if not part:
            continue
        if part.startswith(b"--"):
            # Epilogue after closing delimiter `--boundary--`
            break

        # Strip leading CRLF or LF after the boundary marker
        if part.startswith(b"\r\n"):
            part = part[2:]
        elif part.startswith(b"\n"):
            part = part[1:]

        # Strip a single trailing CRLF or LF that precedes the next boundary
        if part.endswith(b"\r\n"):
            part = part[:-2]
        elif part.endswith(b"\n"):
            part = part[:-1]

        # Separate part headers and binary payload
        sep_idx = part.find(b"\r\n\r\n")
        sep_len = 4
        if sep_idx == -1:
            sep_idx = part.find(b"\n\n")
            sep_len = 2
        if sep_idx == -1:
            continue

        header_bytes = part[:sep_idx]
        payload = part[sep_idx + sep_len :]

        # Decode headers using UTF-8 with latin-1 fallback so raw UTF-8 filenames survive
        try:
            header_text = header_bytes.decode("utf-8")
        except UnicodeDecodeError:
            header_text = header_bytes.decode("latin-1")

        parsed_headers = email.parser.Parser(policy=email.policy.default).parsestr(
            header_text + "\r\n\r\n"
        )
        field_name, filename = _extract_part_disposition(parsed_headers)
        if not field_name:
            continue

        if filename is not None:
            part_ct = parsed_headers.get_content_type() or "application/octet-stream"
            result.files.append(
                UploadedFile(
                    field_name=field_name,
                    filename=filename,
                    content_type=part_ct,
                    data=payload,
                )
            )
        else:
            value = payload.decode("utf-8", errors="replace")
            result.fields.setdefault(field_name, []).append(value)

    return result


@dataclass
class FileJobState:
    index: int
    filename: str
    output_filename: str
    input_path: Path
    output_path: Path
    size_bytes: int
    status: str = "queued"  # queued | running | completed | failed | cancelled
    stage: str = "queued"
    message: str = ""
    current_page: int = 0
    total_pages: int = 0
    percent: float = 0.0
    pages_converted: int = 0
    tables_extracted: int = 0
    images_extracted: int = 0
    ocr_pages: int = 0
    watermarks_removed: int = 0
    elapsed_seconds: float = 0.0
    warnings: list[str] = field(default_factory=list)
    error: Optional[str] = None

    def to_dict(self, job_id: str) -> dict[str, Any]:
        download_url = (
            f"/api/jobs/{job_id}/download/{self.index}"
            if self.status == "completed" and self.output_path.is_file()
            else None
        )
        return {
            "index": self.index,
            "filename": self.filename,
            "output_filename": self.output_filename,
            "size_bytes": self.size_bytes,
            "status": self.status,
            "stage": self.stage,
            "message": self.message,
            "current_page": self.current_page,
            "total_pages": self.total_pages,
            "percent": round(self.percent, 2),
            "pages_converted": self.pages_converted,
            "tables_extracted": self.tables_extracted,
            "images_extracted": self.images_extracted,
            "ocr_pages": self.ocr_pages,
            "watermarks_removed": self.watermarks_removed,
            "elapsed_seconds": round(self.elapsed_seconds, 3),
            "warnings": list(self.warnings),
            "error": self.error,
            "download_url": download_url,
        }


@dataclass
class ConversionJob:
    job_id: str
    work_dir: Path
    options: ConversionOptions
    files: list[FileJobState]
    created_at: float = field(default_factory=time.time)
    updated_at: float = field(default_factory=time.time)
    cancel_event: threading.Event = field(default_factory=threading.Event)
    lock: threading.Lock = field(default_factory=threading.Lock)

    def compute_status(self) -> str:
        statuses = [f.status for f in self.files]
        if not statuses:
            return "failed"
        if any(s == "running" for s in statuses):
            return "running"
        if all(s == "queued" for s in statuses):
            return "cancelled" if self.cancel_event.is_set() else "queued"
        if any(s == "queued" for s in statuses):
            return "running"
        if all(s == "completed" for s in statuses):
            return "completed"
        if all(s == "cancelled" for s in statuses):
            return "cancelled"
        if any(s == "completed" for s in statuses):
            return "partial"
        if any(s == "cancelled" for s in statuses):
            return "cancelled"
        return "failed"

    def to_dict(self) -> dict[str, Any]:
        with self.lock:
            status = self.compute_status()
            file_dicts = [f.to_dict(self.job_id) for f in self.files]
            completed_count = sum(1 for f in self.files if f.status == "completed")
            failed_count = sum(1 for f in self.files if f.status == "failed")
            cancelled_count = sum(1 for f in self.files if f.status == "cancelled")
            total_count = len(self.files)
            overall_percent = (
                sum(
                    100.0
                    if f.status in {"completed", "failed", "cancelled"}
                    else f.percent
                    for f in self.files
                )
                / total_count
                if total_count > 0
                else 0.0
            )
            download_all_url = (
                f"/api/jobs/{self.job_id}/download-all"
                if completed_count > 0
                else None
            )
            return {
                "job_id": self.job_id,
                "status": status,
                "created_at": self.created_at,
                "updated_at": self.updated_at,
                "total_count": total_count,
                "completed_count": completed_count,
                "failed_count": failed_count,
                "cancelled_count": cancelled_count,
                "overall_percent": round(overall_percent, 2),
                "download_all_url": download_all_url,
                "files": file_dicts,
            }


class JobManager:
    """Manages uploaded PDF jobs, background conversions, and temp workspace TTL."""

    def __init__(
        self,
        ttl_seconds: int = DEFAULT_JOB_TTL_SECONDS,
        max_workers: int = 3,
    ) -> None:
        self.ttl_seconds = max(10, int(ttl_seconds))
        self.workspace_dir = Path(tempfile.mkdtemp(prefix="pdf2word_web_"))
        self._jobs: dict[str, ConversionJob] = {}
        self._lock = threading.Lock()
        self._shutdown_event = threading.Event()
        self._executor = concurrent.futures.ThreadPoolExecutor(
            max_workers=max(1, max_workers),
            thread_name_prefix="pdf2word-web-worker",
        )
        self._cleanup_thread = threading.Thread(
            target=self._cleanup_loop,
            name="pdf2word-web-cleanup",
            daemon=True,
        )
        self._cleanup_thread.start()

    def create_job(
        self,
        uploaded_files: list[UploadedFile],
        options: ConversionOptions,
    ) -> ConversionJob:
        job_id = uuid.uuid4().hex[:16]
        job_dir = self.workspace_dir / job_id
        input_dir = job_dir / "input"
        output_dir = job_dir / "output"
        input_dir.mkdir(parents=True, exist_ok=True)
        output_dir.mkdir(parents=True, exist_ok=True)

        file_states: list[FileJobState] = []
        for idx, up in enumerate(uploaded_files):
            display_name = _sanitize_display_filename(up.filename, f"file_{idx + 1}.pdf")
            output_name = _docx_filename_for(display_name)
            input_path = input_dir / f"{idx:04d}.pdf"
            output_path = output_dir / f"{idx:04d}.docx"
            input_path.write_bytes(up.data)
            file_states.append(
                FileJobState(
                    index=idx,
                    filename=display_name,
                    output_filename=output_name,
                    input_path=input_path,
                    output_path=output_path,
                    size_bytes=len(up.data),
                )
            )

        job = ConversionJob(
            job_id=job_id,
            work_dir=job_dir,
            options=options,
            files=file_states,
        )

        with self._lock:
            self._jobs[job_id] = job

        for file_state in job.files:
            self._executor.submit(self._run_single_file, job, file_state)

        return job

    def get_job(self, job_id: str) -> Optional[ConversionJob]:
        with self._lock:
            return self._jobs.get(job_id)

    def cancel_job(self, job_id: str) -> Optional[ConversionJob]:
        job = self.get_job(job_id)
        if job is None:
            return None
        job.cancel_event.set()
        with job.lock:
            for f in job.files:
                if f.status == "queued":
                    f.status = "cancelled"
                    f.stage = "cancelled"
                    f.message = "Cancelled by user"
            job.updated_at = time.time()
        return job

    def _run_single_file(self, job: ConversionJob, fstate: FileJobState) -> None:
        if job.cancel_event.is_set() or self._shutdown_event.is_set():
            with job.lock:
                fstate.status = "cancelled"
                fstate.stage = "cancelled"
                fstate.message = "Cancelled by user"
                job.updated_at = time.time()
            return

        with job.lock:
            fstate.status = "running"
            fstate.stage = "init"
            fstate.message = "Starting conversion"
            job.updated_at = time.time()

        def on_progress(progress: ConversionProgress) -> None:
            with job.lock:
                fstate.current_page = progress.current_page
                fstate.total_pages = progress.total_pages
                fstate.stage = progress.stage
                fstate.message = progress.message
                fstate.percent = float(progress.percent)
                job.updated_at = time.time()

        start_time = time.perf_counter()
        try:
            from pdf2word.converter import PdfToWordConverter

            converter = PdfToWordConverter(job.options)
            result: ConversionResult = converter.convert(
                input_path=fstate.input_path,
                output_path=fstate.output_path,
                options=job.options,
                progress_callback=on_progress,
                cancel_event=job.cancel_event,
            )
            elapsed = result.elapsed_seconds or (time.perf_counter() - start_time)

            with job.lock:
                fstate.pages_converted = result.pages_converted
                fstate.tables_extracted = result.tables_extracted
                fstate.images_extracted = result.images_extracted
                fstate.ocr_pages = result.ocr_pages
                fstate.watermarks_removed = int(
                    getattr(result, "watermarks_removed", 0) or 0
                )
                fstate.elapsed_seconds = elapsed
                fstate.warnings = list(result.warnings)

                if job.cancel_event.is_set() and not result.success:
                    fstate.status = "cancelled"
                    fstate.stage = "cancelled"
                    fstate.message = "Cancelled by user"
                    fstate.error = None
                elif result.success and fstate.output_path.is_file():
                    fstate.status = "completed"
                    fstate.stage = "done"
                    fstate.percent = 100.0
                    fstate.message = "Completed"
                    fstate.error = None
                else:
                    fstate.status = "failed"
                    fstate.stage = "error"
                    fstate.error = result.error or "Conversion failed."
                    fstate.message = fstate.error
                job.updated_at = time.time()

        except Exception as exc:
            elapsed = time.perf_counter() - start_time
            is_cancelled = job.cancel_event.is_set() or (
                exc.__class__.__name__ == "ConversionCancelledError"
            )
            with job.lock:
                fstate.elapsed_seconds = elapsed
                if is_cancelled:
                    fstate.status = "cancelled"
                    fstate.stage = "cancelled"
                    fstate.message = "Cancelled by user"
                    fstate.error = None
                else:
                    fstate.status = "failed"
                    fstate.stage = "error"
                    fstate.error = str(exc) or exc.__class__.__name__
                    fstate.message = fstate.error
                job.updated_at = time.time()

    def cleanup_expired_jobs(self) -> int:
        """Delete jobs older than `ttl_seconds` that are no longer running."""
        now = time.time()
        expired: list[ConversionJob] = []
        with self._lock:
            for job_id, job in list(self._jobs.items()):
                status = job.compute_status()
                if status in {"running", "queued"}:
                    continue
                if now - job.updated_at >= self.ttl_seconds:
                    expired.append(self._jobs.pop(job_id))

        for job in expired:
            shutil.rmtree(job.work_dir, ignore_errors=True)
        return len(expired)

    def _cleanup_loop(self) -> None:
        while not self._shutdown_event.wait(CLEANUP_INTERVAL_SECONDS):
            try:
                self.cleanup_expired_jobs()
            except Exception:
                pass

    def shutdown(self) -> None:
        self._shutdown_event.set()
        with self._lock:
            jobs = list(self._jobs.values())
            self._jobs.clear()
        for job in jobs:
            job.cancel_event.set()
        self._executor.shutdown(wait=False, cancel_futures=True)
        shutil.rmtree(self.workspace_dir, ignore_errors=True)


def _options_from_form(form: MultipartFormData) -> ConversionOptions:
    """Construct `ConversionOptions` from multipart form fields and/or JSON `options`."""
    merged: dict[str, Any] = {}

    raw_options_json = form.get_field("options")
    if raw_options_json:
        try:
            parsed = json.loads(raw_options_json)
            if isinstance(parsed, dict):
                merged.update(parsed)
        except json.JSONDecodeError as exc:
            raise ValueError(f"Invalid JSON in 'options' field: {exc}") from exc

    # Individual form fields override JSON blob when present
    for key in (
        "pages",
        "password",
        "ocr_mode",
        "ocr_lang",
        "ocr_dpi",
        "extract_tables",
        "extract_images",
        "detect_headings",
        "detect_lists",
        "preserve_headers_footers",
        "keep_page_breaks",
        "default_cjk_font",
        "default_latin_font",
        "remove_watermarks",
        "watermark_keywords",
        "watermark_remove_images",
        "watermark_clean_scanned",
    ):
        val = form.get_field(key)
        if val is not None:
            merged[key] = val

    pages_val = merged.get("pages")
    pages = str(pages_val).strip() if pages_val is not None else None
    if pages == "":
        pages = None

    password_val = merged.get("password")
    password = str(password_val) if password_val is not None else None
    if password == "":
        password = None

    raw_ocr_mode = str(merged.get("ocr_mode", OcrMode.AUTO.value)).strip().lower()
    try:
        ocr_mode = OcrMode(raw_ocr_mode)
    except ValueError as exc:
        raise ValueError(
            f"Invalid ocr_mode '{raw_ocr_mode}'. Expected one of: auto, always, never."
        ) from exc

    ocr_lang = str(merged.get("ocr_lang") or "chi_sim+eng").strip() or "chi_sim+eng"
    ocr_dpi = _parse_int(merged.get("ocr_dpi"), default=200, lo=72, hi=600)

    cjk_font = (
        str(merged.get("default_cjk_font") or "Microsoft YaHei").strip()
        or "Microsoft YaHei"
    )
    latin_font = (
        str(merged.get("default_latin_font") or "Calibri").strip() or "Calibri"
    )

    return ConversionOptions(
        pages=pages,
        password=password,
        ocr_mode=ocr_mode,
        ocr_lang=ocr_lang,
        ocr_dpi=ocr_dpi,
        extract_tables=_parse_bool(merged.get("extract_tables"), True),
        extract_images=_parse_bool(merged.get("extract_images"), True),
        detect_headings=_parse_bool(merged.get("detect_headings"), True),
        detect_lists=_parse_bool(merged.get("detect_lists"), True),
        preserve_headers_footers=_parse_bool(
            merged.get("preserve_headers_footers"), True
        ),
        keep_page_breaks=_parse_bool(merged.get("keep_page_breaks"), True),
        default_cjk_font=cjk_font,
        default_latin_font=latin_font,
        remove_watermarks=_parse_bool(merged.get("remove_watermarks"), False),
        watermark_keywords=_parse_keywords(merged.get("watermark_keywords")),
        watermark_remove_images=_parse_bool(
            merged.get("watermark_remove_images"), True
        ),
        watermark_clean_scanned=_parse_bool(
            merged.get("watermark_clean_scanned"), False
        ),
    )


class Pdf2WordWebServer(ThreadingHTTPServer):
    """Threaded HTTP server carrying a managed `JobManager` lifecycle."""

    allow_reuse_address = True
    daemon_threads = True

    def __init__(
        self,
        server_address: tuple[str, int],
        handler_class: type[BaseHTTPRequestHandler],
        *,
        ttl_seconds: int = DEFAULT_JOB_TTL_SECONDS,
        max_workers: int = 3,
    ) -> None:
        self.job_manager = JobManager(ttl_seconds=ttl_seconds, max_workers=max_workers)
        self._ocr_backend_checked = False
        self._ocr_backend_cache: Optional[str] = None
        self._ocr_lock = threading.Lock()
        super().__init__(server_address, handler_class)

    def get_ocr_backend(self) -> Optional[str]:
        with self._ocr_lock:
            if not self._ocr_backend_checked:
                self._ocr_backend_cache = _detect_ocr_backend()
                self._ocr_backend_checked = True
            return self._ocr_backend_cache

    def server_close(self) -> None:
        try:
            super().server_close()
        finally:
            self.job_manager.shutdown()


class Pdf2WordRequestHandler(BaseHTTPRequestHandler):
    """HTTP handler implementing the pdf2word static UI and REST API."""

    server: Pdf2WordWebServer
    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
        # Keep console output clean during normal/test runs
        return

    # ------------------------------------------------------------------
    # Response helpers
    # ------------------------------------------------------------------
    def _send_json(self, status: int, payload: dict[str, Any]) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.close_connection = True
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Connection", "close")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def _send_error_json(self, status: int, message: str) -> None:
        self._send_json(status, {"error": message, "status": status})

    def _send_file(
        self,
        file_path: Path,
        content_type: str,
        *,
        download_filename: Optional[str] = None,
        cache_control: str = "no-cache",
    ) -> None:
        try:
            file_size = file_path.stat().st_size
            with file_path.open("rb") as fh:
                self.close_connection = True
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", content_type)
                self.send_header("Content-Length", str(file_size))
                self.send_header("Cache-Control", cache_control)
                self.send_header("Connection", "close")
                self.send_header("X-Content-Type-Options", "nosniff")
                if download_filename is not None:
                    self.send_header(
                        "Content-Disposition",
                        _build_content_disposition(download_filename),
                    )
                self.end_headers()
                while True:
                    chunk = fh.read(STREAM_CHUNK_SIZE)
                    if not chunk:
                        break
                    self.wfile.write(chunk)
        except BrokenPipeError:
            pass
        except ConnectionResetError:
            pass

    def _resolve_static_file(self, rel_path: str) -> Optional[Path]:
        """Safely resolve a static asset inside `STATIC_DIR`, blocking traversal."""
        if not rel_path or "\x00" in rel_path or "\\" in rel_path:
            return None
        unquoted = urllib.parse.unquote(rel_path)
        if "\x00" in unquoted or "\\" in unquoted:
            return None
        parts = [p for p in unquoted.split("/") if p]
        if not parts or any(part in {".", ".."} for part in parts):
            return None
        normalized = posixpath.join(*parts)
        static_root = STATIC_DIR.resolve()
        candidate = (static_root / normalized).resolve()
        try:
            candidate.relative_to(static_root)
        except ValueError:
            return None
        if not candidate.is_file():
            return None
        return candidate

    def _guess_mime_type(self, file_path: Path) -> str:
        ext = file_path.suffix.lower()
        if ext in _EXTRA_MIME_TYPES:
            return _EXTRA_MIME_TYPES[ext]
        mime, _ = mimetypes.guess_type(str(file_path))
        return mime or "application/octet-stream"

    # ------------------------------------------------------------------
    # HTTP verbs
    # ------------------------------------------------------------------
    def do_GET(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlsplit(self.path)
        path = parsed.path

        if path in {"/", "/index.html"}:
            index_file = STATIC_DIR / "index.html"
            if not index_file.is_file():
                self._send_error_json(HTTPStatus.NOT_FOUND, "Web UI index.html not found.")
                return
            self._send_file(index_file, "text/html; charset=utf-8")
            return

        if path.startswith("/static/"):
            rel_path = path[len("/static/") :]
            target = self._resolve_static_file(rel_path)
            if target is None:
                self._send_error_json(HTTPStatus.NOT_FOUND, "Static asset not found.")
                return
            self._send_file(target, self._guess_mime_type(target))
            return

        if path == "/api/health":
            self._send_json(
                HTTPStatus.OK,
                {
                    "status": "ok",
                    "version": _get_version(),
                    "ocr_backend": self.server.get_ocr_backend(),
                },
            )
            return

        # GET /api/jobs/<job_id>
        m_job = re.fullmatch(r"/api/jobs/([A-Za-z0-9_-]+)", path)
        if m_job:
            self._handle_get_job(m_job.group(1))
            return

        # GET /api/jobs/<job_id>/download/<file_index>
        m_dl = re.fullmatch(r"/api/jobs/([A-Za-z0-9_-]+)/download/(\d+)", path)
        if m_dl:
            self._handle_download_file(m_dl.group(1), int(m_dl.group(2)))
            return

        # GET /api/jobs/<job_id>/download-all
        m_zip = re.fullmatch(r"/api/jobs/([A-Za-z0-9_-]+)/download-all", path)
        if m_zip:
            self._handle_download_all(m_zip.group(1))
            return

        self._send_error_json(HTTPStatus.NOT_FOUND, f"Not found: {path}")

    def do_POST(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlsplit(self.path)
        path = parsed.path

        if path == "/api/jobs":
            self._handle_create_job()
            return

        m_cancel = re.fullmatch(r"/api/jobs/([A-Za-z0-9_-]+)/cancel", path)
        if m_cancel:
            self._handle_cancel_job(m_cancel.group(1))
            return

        self._send_error_json(HTTPStatus.NOT_FOUND, f"Not found: {path}")

    # ------------------------------------------------------------------
    # API handlers
    # ------------------------------------------------------------------
    def _handle_create_job(self) -> None:
        content_type = self.headers.get("Content-Type", "")
        content_length_raw = self.headers.get("Content-Length")
        if content_length_raw is None:
            self._send_error_json(
                HTTPStatus.LENGTH_REQUIRED, "Content-Length header is required."
            )
            return

        try:
            content_length = int(content_length_raw)
        except ValueError:
            self._send_error_json(
                HTTPStatus.BAD_REQUEST, "Invalid Content-Length header."
            )
            return

        if content_length <= 0:
            self._send_error_json(HTTPStatus.BAD_REQUEST, "Request body is empty.")
            return

        if content_length > MAX_REQUEST_BODY_BYTES:
            self._send_error_json(
                HTTPStatus.REQUEST_ENTITY_TOO_LARGE,
                f"Upload exceeds maximum total size of {MAX_REQUEST_BODY_BYTES // (1024 * 1024)} MB.",
            )
            return

        body = self.rfile.read(content_length)
        if len(body) != content_length:
            self._send_error_json(
                HTTPStatus.BAD_REQUEST, "Incomplete request body received."
            )
            return

        try:
            form = parse_multipart_form_data(content_type, body)
        except MultipartParseError as exc:
            self._send_error_json(HTTPStatus.BAD_REQUEST, str(exc))
            return

        uploaded_files = [
            f for f in form.files if f.field_name in {"files", "file", "files[]"}
        ]
        if not uploaded_files:
            uploaded_files = list(form.files)

        if not uploaded_files:
            self._send_error_json(
                HTTPStatus.BAD_REQUEST,
                "Please upload at least one PDF file in the 'files' field.",
            )
            return

        for up in uploaded_files:
            clean_name = _sanitize_display_filename(up.filename, "")
            if not clean_name.lower().endswith(".pdf"):
                self._send_error_json(
                    HTTPStatus.BAD_REQUEST,
                    f"Unsupported file type '{up.filename}'. Only .pdf files are allowed.",
                )
                return
            if len(up.data) == 0:
                self._send_error_json(
                    HTTPStatus.BAD_REQUEST,
                    f"Uploaded file '{clean_name}' is empty.",
                )
                return
            if len(up.data) > MAX_FILE_SIZE_BYTES:
                self._send_error_json(
                    HTTPStatus.REQUEST_ENTITY_TOO_LARGE,
                    f"File '{clean_name}' exceeds the {MAX_FILE_SIZE_BYTES // (1024 * 1024)} MB limit.",
                )
                return

        try:
            options = _options_from_form(form)
        except ValueError as exc:
            self._send_error_json(HTTPStatus.BAD_REQUEST, str(exc))
            return

        job = self.server.job_manager.create_job(uploaded_files, options)
        self._send_json(HTTPStatus.OK, job.to_dict())

    def _handle_get_job(self, job_id: str) -> None:
        job = self.server.job_manager.get_job(job_id)
        if job is None:
            self._send_error_json(HTTPStatus.NOT_FOUND, f"Job '{job_id}' not found.")
            return
        self._send_json(HTTPStatus.OK, job.to_dict())

    def _handle_cancel_job(self, job_id: str) -> None:
        job = self.server.job_manager.cancel_job(job_id)
        if job is None:
            self._send_error_json(HTTPStatus.NOT_FOUND, f"Job '{job_id}' not found.")
            return
        payload = job.to_dict()
        payload["cancelled"] = True
        self._send_json(HTTPStatus.OK, payload)

    def _handle_download_file(self, job_id: str, file_index: int) -> None:
        job = self.server.job_manager.get_job(job_id)
        if job is None:
            self._send_error_json(HTTPStatus.NOT_FOUND, f"Job '{job_id}' not found.")
            return

        with job.lock:
            if file_index < 0 or file_index >= len(job.files):
                self._send_error_json(
                    HTTPStatus.NOT_FOUND,
                    f"File index {file_index} out of range for job '{job_id}'.",
                )
                return
            fstate = job.files[file_index]
            status = fstate.status
            output_path = fstate.output_path
            output_filename = fstate.output_filename

        if status != "completed" or not output_path.is_file():
            self._send_error_json(
                HTTPStatus.CONFLICT,
                f"File '{output_filename}' is not ready for download (status: {status}).",
            )
            return

        self._send_file(
            output_path,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            download_filename=output_filename,
            cache_control="no-store",
        )

    def _handle_download_all(self, job_id: str) -> None:
        job = self.server.job_manager.get_job(job_id)
        if job is None:
            self._send_error_json(HTTPStatus.NOT_FOUND, f"Job '{job_id}' not found.")
            return

        with job.lock:
            ready_files: list[tuple[Path, str]] = [
                (f.output_path, f.output_filename)
                for f in job.files
                if f.status == "completed" and f.output_path.is_file()
            ]

        if not ready_files:
            self._send_error_json(
                HTTPStatus.CONFLICT,
                "No completed .docx files are ready to download for this job.",
            )
            return

        # Build zip into a SpooledTemporaryFile to avoid holding huge batches in RAM
        spooled = tempfile.SpooledTemporaryFile(max_size=16 * 1024 * 1024)
        try:
            used_names: dict[str, int] = {}
            with zipfile.ZipFile(spooled, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
                for path, desired_name in ready_files:
                    arcname = self._dedupe_archive_name(desired_name, used_names)
                    zf.write(path, arcname=arcname)

            spooled.seek(0, io.SEEK_END)
            zip_size = spooled.tell()
            spooled.seek(0)

            zip_filename = f"pdf2word_{job_id[:8]}.zip"
            self.close_connection = True
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/zip")
            self.send_header("Content-Length", str(zip_size))
            self.send_header("Cache-Control", "no-store")
            self.send_header("Connection", "close")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header(
                "Content-Disposition", _build_content_disposition(zip_filename)
            )
            self.end_headers()
            try:
                while True:
                    chunk = spooled.read(STREAM_CHUNK_SIZE)
                    if not chunk:
                        break
                    self.wfile.write(chunk)
            except (BrokenPipeError, ConnectionResetError):
                pass
        finally:
            spooled.close()

    @staticmethod
    def _dedupe_archive_name(name: str, used: dict[str, int]) -> str:
        key = name.lower()
        count = used.get(key, 0)
        used[key] = count + 1
        if count == 0:
            return name
        p = Path(name)
        return f"{p.stem} ({count + 1}){p.suffix}"


def create_server(
    host: str = "127.0.0.1",
    port: int = 8765,
    *,
    ttl_seconds: int = DEFAULT_JOB_TTL_SECONDS,
    max_workers: int = 3,
) -> Pdf2WordWebServer:
    """Create and return a configured `ThreadingHTTPServer` for pdf2word."""
    return Pdf2WordWebServer(
        (host, port),
        Pdf2WordRequestHandler,
        ttl_seconds=ttl_seconds,
        max_workers=max_workers,
    )


def run_server(
    host: str = "127.0.0.1",
    port: int = 8765,
    open_browser: bool = True,
) -> None:
    """Start the local pdf2word web application and block until interrupted."""
    server = create_server(host=host, port=port)
    actual_host, actual_port = server.server_address[:2]
    display_host = "127.0.0.1" if actual_host in {"0.0.0.0", ""} else actual_host
    url = f"http://{display_host}:{actual_port}"

    print(f"pdf2word Web UI running at {url}")
    print("Press Ctrl+C to stop the server.")

    if open_browser:
        timer = threading.Timer(0.4, webbrowser.open, args=(url,))
        timer.daemon = True
        timer.start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down pdf2word Web UI...")
    finally:
        server.server_close()
