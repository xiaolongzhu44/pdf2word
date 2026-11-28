"""Local web application server and static UI for pdf2word."""

from __future__ import annotations

from .server import create_server, run_server

__all__ = ["create_server", "run_server"]
