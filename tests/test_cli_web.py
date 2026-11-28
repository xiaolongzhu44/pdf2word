"""Tests for CLI (pdf2word.cli) and local Web UI server (pdf2word.web.server)."""

from __future__ import annotations

import json
import threading
import time
import urllib.error
import urllib.request
import uuid
from pathlib import Path

import pytest

import pdf2word
from pdf2word import cli
from pdf2word.web.server import create_server


def _build_multipart_body(
    fields: dict[str, str],
    files: list[tuple[str, str, bytes, str]],
) -> tuple[bytes, str]:
    """Encode multipart/form-data payload using pure stdlib."""
    boundary = f"----Pdf2WordBoundary{uuid.uuid4().hex}"
    chunks: list[bytes] = []

    for name, value in fields.items():
        chunks.append(f"--{boundary}\r\n".encode("utf-8"))
        chunks.append(
            f'Content-Disposition: form-data; name="{name}"\r\n\r\n'.encode("utf-8")
        )
        chunks.append(value.encode("utf-8"))
        chunks.append(b"\r\n")

    for field_name, filename, data, content_type in files:
        chunks.append(f"--{boundary}\r\n".encode("utf-8"))
        chunks.append(
            f'Content-Disposition: form-data; name="{field_name}"; filename="{filename}"\r\n'.encode("utf-8")
        )
        chunks.append(f"Content-Type: {content_type}\r\n\r\n".encode("utf-8"))
        chunks.append(data)
        chunks.append(b"\r\n")

    chunks.append(f"--{boundary}--\r\n".encode("utf-8"))
    return b"".join(chunks), f"multipart/form-data; boundary={boundary}"


class TestCli:
    def test_version_flag(self, capsys):
        try:
            rc = cli.main(["--version"])
        except SystemExit as exc:
            rc = exc.code if isinstance(exc.code, int) else 0

        assert rc == 0
        captured = capsys.readouterr()
        combined = captured.out + captured.err
        assert pdf2word.__version__ in combined

    def test_invalid_path_returns_nonzero(self, tmp_path: Path):
        missing = tmp_path / "nonexistent.pdf"
        rc = cli.main([str(missing)])
        assert rc != 0

    def test_info_subcommand(self, sample_rich_pdf: Path, capsys):
        rc = cli.main(["info", str(sample_rich_pdf)])
        assert rc == 0
        out = capsys.readouterr().out
        assert "Rich Sample Report" in out
        assert "3" in out

    def test_single_file_conversion_cli(self, sample_rich_pdf: Path, tmp_path: Path):
        pytest.importorskip("docx")

        out_docx = tmp_path / "cli_single.docx"
        rc = cli.main([str(sample_rich_pdf), "-o", str(out_docx), "--ocr", "never"])
        assert rc == 0
        assert out_docx.is_file()
        assert out_docx.stat().st_size > 0

    def test_batch_directory_conversion_cli(self, sample_rich_pdf: Path, tmp_path: Path):
        pytest.importorskip("docx")

        in_dir = tmp_path / "cli_in"
        out_dir = tmp_path / "cli_out"
        in_dir.mkdir()
        raw = sample_rich_pdf.read_bytes()
        (in_dir / "one.pdf").write_bytes(raw)
        (in_dir / "two.pdf").write_bytes(raw)

        rc = cli.main([str(in_dir), "-o", str(out_dir), "--workers", "2", "--ocr", "never"])
        assert rc == 0
        assert (out_dir / "one.docx").is_file()
        assert (out_dir / "two.docx").is_file()


class TestWebServer:
    @pytest.fixture
    def live_server_url(self):
        server = create_server("127.0.0.1", 0)
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            yield f"http://127.0.0.1:{port}"
        finally:
            server.shutdown()
            server.server_close()
            thread.join(timeout=5.0)

    def test_index_and_health_endpoints(self, live_server_url: str):
        with urllib.request.urlopen(f"{live_server_url}/") as resp:
            assert resp.status == 200
            html = resp.read().decode("utf-8", errors="replace")
            assert "<html" in html.lower() or "<!doctype html" in html.lower()

        with urllib.request.urlopen(f"{live_server_url}/api/health") as resp:
            assert resp.status == 200
            payload = json.loads(resp.read().decode("utf-8"))
            assert payload.get("status") == "ok"
            assert payload.get("version") == pdf2word.__version__

    def test_static_path_traversal_blocked(self, live_server_url: str):
        req = urllib.request.Request(f"{live_server_url}/static/../../pyproject.toml")
        with pytest.raises(urllib.error.HTTPError) as exc_info:
            urllib.request.urlopen(req)
        assert exc_info.value.code in (400, 403, 404)

    def test_upload_poll_and_download_docx(self, live_server_url: str, sample_rich_pdf: Path):
        docx = pytest.importorskip("docx")

        pdf_bytes = sample_rich_pdf.read_bytes()
        body, content_type = _build_multipart_body(
            fields={
                "ocr_mode": "never",
                "extract_tables": "true",
                "extract_images": "true",
                "remove_watermarks": "true",
                "watermark_keywords": "机密,DRAFT",
                "watermark_remove_images": "true",
                "watermark_clean_scanned": "false",
            },
            files=[("files", "sample_rich.pdf", pdf_bytes, "application/pdf")],
        )
        req = urllib.request.Request(
            f"{live_server_url}/api/jobs",
            data=body,
            headers={"Content-Type": content_type},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=15) as resp:
            assert resp.status in (200, 201, 202)
            created = json.loads(resp.read().decode("utf-8"))

        job_id = created["job_id"]
        assert job_id

        # Poll GET /api/jobs/<id> until finished
        deadline = time.monotonic() + 30.0
        job_data: dict = {}
        while time.monotonic() < deadline:
            with urllib.request.urlopen(f"{live_server_url}/api/jobs/{job_id}", timeout=10) as resp:
                assert resp.status == 200
                job_data = json.loads(resp.read().decode("utf-8"))

            status = str(job_data.get("status", "")).lower()
            files_list = job_data.get("files", [])
            file_done = bool(files_list) and all(
                str(f.get("status", "")).lower() in ("done", "completed", "success", "failed", "error", "cancelled")
                for f in files_list
            )
            if status in ("done", "completed", "finished", "failed", "error") or file_done:
                break
            time.sleep(0.15)

        assert job_data.get("files"), f"Unexpected job payload: {job_data}"
        first_file = job_data["files"][0]
        assert str(first_file.get("status", "")).lower() in ("done", "completed", "success"), (
            f"Conversion did not succeed: {job_data}"
        )
        assert "watermarks_removed" in first_file
        assert isinstance(first_file["watermarks_removed"], int)

        # Download the converted .docx
        download_url = first_file.get("download_url") or f"/api/jobs/{job_id}/download/0"
        if download_url.startswith("/"):
            download_url = f"{live_server_url}{download_url}"

        with urllib.request.urlopen(download_url, timeout=15) as resp:
            assert resp.status == 200
            docx_bytes = resp.read()

        # Verify valid OOXML ZIP archive and readable by python-docx
        assert docx_bytes[:4] == b"PK\x03\x04"
        import io

        doc = docx.Document(io.BytesIO(docx_bytes))
        full_text = "\n".join(p.text for p in doc.paragraphs)
        assert "Executive Overview" in full_text
