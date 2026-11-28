"""Unified application entrypoint for PDF2Word.

Serves both:
- The standalone Windows PyInstaller executable (``PDF2Word.exe``)
- The installed ``pdf2word-gui`` script entry point

Dispatch rules:
- When invoked with CLI arguments (``len(argv) > 0``), delegates directly to
  :func:`pdf2word.cli.main`.
- When double-clicked or launched with no arguments, starts the Tkinter desktop
  GUI (:func:`pdf2word.gui.launch_gui`) and surfaces any unexpected startup
  exception in a user-friendly dialog (critical in windowed ``--noconsole``
  builds where stdout/stderr are not visible).
"""

from __future__ import annotations

import io
import multiprocessing
import os
import sys
import traceback
from pathlib import Path
from typing import Optional, Sequence


def get_resource_path(relative_path: str) -> Path:
    """Resolve a bundled resource path for both PyInstaller frozen and source runs.

    When running inside a PyInstaller bundle (``sys._MEIPASS`` is defined),
    resolves against ``sys._MEIPASS`` (and also checks
    ``sys._MEIPASS / "pdf2word" / relative_path`` for package-relative paths
    such as ``"web/static"``).

    When running from a normal Python source tree or installed wheel, resolves
    against the ``pdf2word`` package root (and supports paths prefixed with
    ``"pdf2word/"``).
    """
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        base = Path(meipass)
        direct = base / relative_path
        if direct.exists():
            return direct
        pkg_candidate = base / "pdf2word" / relative_path
        if pkg_candidate.exists():
            return pkg_candidate
        return direct

    pkg_root = Path(__file__).resolve().parent
    direct = pkg_root / relative_path
    if direct.exists():
        return direct
    rel_parts = Path(relative_path).parts
    if rel_parts and rel_parts[0] == "pdf2word":
        src_candidate = pkg_root.parent / relative_path
        if src_candidate.exists():
            return src_candidate
    return direct


def _ensure_std_streams() -> None:
    """Guard against ``None`` stdout/stderr in PyInstaller ``--noconsole`` builds."""
    if sys.stdout is None:
        try:
            sys.stdout = open(os.devnull, "w", encoding="utf-8")
        except OSError:
            sys.stdout = io.StringIO()
    if sys.stderr is None:
        try:
            sys.stderr = open(os.devnull, "w", encoding="utf-8")
        except OSError:
            sys.stderr = io.StringIO()


def _enable_windows_dpi_awareness() -> None:
    """Enable crisp High-DPI rendering for Tkinter on Windows displays."""
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes

        try:
            # Windows 8.1+ per-monitor/system DPI awareness
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
        except Exception:
            # Windows Vista/7 fallback
            ctypes.windll.user32.SetProcessDPIAware()  # type: ignore[attr-defined]
    except Exception:
        pass


def _show_startup_error(title: str, message: str) -> None:
    """Display a clean error dialog when the GUI fails to start.

    Falls back to the Win32 native ``MessageBoxW`` dialog or ``sys.stderr`` if
    Tkinter itself cannot be initialized.
    """
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        try:
            messagebox.showerror(title, message, parent=root)
        finally:
            root.destroy()
        return
    except Exception:
        pass

    if sys.platform.startswith("win"):
        try:
            import ctypes

            mb_iconerror = 0x10
            ctypes.windll.user32.MessageBoxW(0, message, title, mb_iconerror)  # type: ignore[attr-defined]
            return
        except Exception:
            pass

    if sys.stderr is not None:
        try:
            sys.stderr.write(f"{title}\n{message}\n")
            sys.stderr.flush()
        except Exception:
            pass


def main(argv: Optional[Sequence[str]] = None) -> int:
    """Unified entrypoint for ``PDF2Word.exe`` and ``pdf2word-gui``.

    Parameters
    ----------
    argv:
        Optional argument sequence (excluding program name). Defaults to
        ``sys.argv[1:]``.

    Returns
    -------
    int
        Process exit code (``0`` on success, non-zero on error).
    """
    multiprocessing.freeze_support()
    _ensure_std_streams()

    args = list(sys.argv[1:] if argv is None else argv)

    # CLI mode when invoked with any command-line arguments
    if len(args) > 0:
        from pdf2word.cli import main as cli_main

        return int(cli_main(args))

    # Desktop GUI mode when double-clicked or launched with no arguments
    _enable_windows_dpi_awareness()
    try:
        from pdf2word.gui import launch_gui

        launch_gui()
        return 0
    except Exception as exc:
        tb_text = traceback.format_exc()
        detail = (
            "PDF2Word 启动失败 / Failed to start PDF2Word GUI.\n\n"
            f"错误信息 / Error:\n{exc}\n\n"
            f"详细信息 / Details:\n{tb_text[-1200:]}"
        )
        _show_startup_error("PDF2Word 启动错误 / Startup Error", detail)
        return 1


if __name__ == "__main__":
    multiprocessing.freeze_support()
    raise SystemExit(main())
