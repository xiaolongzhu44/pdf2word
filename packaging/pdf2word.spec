# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller specification for building standalone Windows PDF2Word.exe.

Default build mode:
- Single standalone executable (``dist/PDF2Word.exe``, ``onefile`` mode)
- Windowed mode (``console=False``) for a clean double-click desktop GUI
  experience without a flashing black terminal window.

Environment variable overrides (used by ``packaging/build_exe.py``):
- ``PDF2WORD_CONSOLE=1`` : Enable console window for CLI output / debugging.
- ``PDF2WORD_ONEDIR=1``  : Build folder distribution (``dist/PDF2Word/``)
                           instead of a single-file executable.
"""

import os
from pathlib import Path

from PyInstaller.utils.hooks import (
    collect_all,
    collect_data_files,
    collect_submodules,
)

# Resolve paths cleanly relative to SPECPATH (packaging/)
SPEC_DIR = Path(SPECPATH).resolve()
PROJECT_ROOT = SPEC_DIR.parent
SRC_DIR = PROJECT_ROOT / "src"
ENTRY_SCRIPT = SRC_DIR / "pdf2word" / "app_entry.py"
WEB_STATIC_DIR = SRC_DIR / "pdf2word" / "web" / "static"
ICON_PATH = SPEC_DIR / "pdf2word.ico"

CONSOLE_MODE = os.environ.get("PDF2WORD_CONSOLE", "0").strip().lower() in {
    "1",
    "true",
    "yes",
    "on",
}
ONEDIR_MODE = os.environ.get("PDF2WORD_ONEDIR", "0").strip().lower() in {
    "1",
    "true",
    "yes",
    "on",
}

datas: list[tuple[str, str]] = []
binaries: list[tuple[str, str]] = []
hiddenimports: list[str] = [
    # Core PDF & Word dependencies
    "fitz",
    "docx",
    "docx.oxml",
    "docx.oxml.ns",
    "lxml",
    "lxml.etree",
    "lxml._elementpath",
    "PIL",
    "PIL.Image",
    "PIL.ImageDraw",
    "PIL.ImageFilter",
    # Desktop GUI (Tkinter)
    "tkinter",
    "tkinter.ttk",
    "tkinter.filedialog",
    "tkinter.messagebox",
    "tkinter.scrolledtext",
    # Stdlib multipart parsing for built-in Web UI
    "email.parser",
    "email.policy",
    "email.message",
    # pdf2word package modules (including lazy/dynamic imports)
    "pdf2word",
    "pdf2word.app_entry",
    "pdf2word.cli",
    "pdf2word.gui",
    "pdf2word.converter",
    "pdf2word.models",
    "pdf2word.exceptions",
    "pdf2word.utils",
    "pdf2word.web",
    "pdf2word.web.server",
    "pdf2word.extract",
    "pdf2word.extract.pdf_reader",
    "pdf2word.extract.layout_analyzer",
    "pdf2word.extract.table_extractor",
    "pdf2word.extract.media_extractor",
    "pdf2word.extract.ocr_engine",
    "pdf2word.extract.watermark_remover",
    "pdf2word.writer",
    "pdf2word.writer.docx_builder",
    "pdf2word.writer.styles",
]

# Bundle Web UI static assets (index.html, style.css, app.js) into pdf2word/web/static
if WEB_STATIC_DIR.is_dir():
    datas.append((str(WEB_STATIC_DIR), "pdf2word/web/static"))

# CRITICAL: python-docx requires its bundled docx/templates/default.docx at runtime
try:
    datas += collect_data_files("docx")
except Exception:
    pass

# Safely collect PyMuPDF (fitz / pymupdf) binaries, data files, and submodules
for _fitz_pkg in ("fitz", "pymupdf"):
    try:
        _pkg_datas, _pkg_binaries, _pkg_hidden = collect_all(_fitz_pkg)
        datas += _pkg_datas
        binaries += _pkg_binaries
        hiddenimports += _pkg_hidden
    except Exception:
        try:
            hiddenimports += collect_submodules(_fitz_pkg)
        except Exception:
            pass

# Deduplicate collected entries while preserving order
datas = list(dict.fromkeys(datas))
binaries = list(dict.fromkeys(binaries))
hiddenimports = list(dict.fromkeys(hiddenimports))

a = Analysis(
    [str(ENTRY_SCRIPT)],
    pathex=[str(SRC_DIR)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["pytest", "_pytest"],
    noarchive=False,
)

pyz = PYZ(a.pure)

# PyInstaller 6.x removed Analysis.zipfiles; guard for 5.x/6.x compatibility
_zipfiles = [a.zipfiles] if hasattr(a, "zipfiles") else []
_icon_arg = str(ICON_PATH) if ICON_PATH.is_file() else None

if ONEDIR_MODE:
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="PDF2Word",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        console=CONSOLE_MODE,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
        icon=_icon_arg,
    )
    coll = COLLECT(
        exe,
        a.binaries,
        *_zipfiles,
        a.datas,
        strip=False,
        upx=True,
        upx_exclude=[],
        name="PDF2Word",
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        *_zipfiles,
        a.datas,
        [],
        name="PDF2Word",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=CONSOLE_MODE,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
        icon=_icon_arg,
    )
