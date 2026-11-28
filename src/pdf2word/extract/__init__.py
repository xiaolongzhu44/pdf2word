"""Extraction subpackage for reading PDFs and analyzing layout, tables, media, and OCR."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from .layout_analyzer import LayoutAnalyzer
from .pdf_reader import PdfDocumentReader

if TYPE_CHECKING:
    from .media_extractor import MediaExtractor
    from .ocr_engine import OcrEngine
    from .table_extractor import TableExtractor
    from .watermark_remover import WatermarkProfile, WatermarkRemover

__all__ = [
    "PdfDocumentReader",
    "LayoutAnalyzer",
    "TableExtractor",
    "MediaExtractor",
    "OcrEngine",
    "WatermarkRemover",
    "WatermarkProfile",
]

_LAZY_EXPORTS: dict[str, tuple[str, str]] = {
    "TableExtractor": (".table_extractor", "TableExtractor"),
    "MediaExtractor": (".media_extractor", "MediaExtractor"),
    "OcrEngine": (".ocr_engine", "OcrEngine"),
    "WatermarkRemover": (".watermark_remover", "WatermarkRemover"),
    "WatermarkProfile": (".watermark_remover", "WatermarkProfile"),
}


def __getattr__(name: str) -> Any:
    if name in _LAZY_EXPORTS:
        module_name, attr_name = _LAZY_EXPORTS[name]
        from importlib import import_module

        module = import_module(module_name, __name__)
        value = getattr(module, attr_name)
        globals()[name] = value
        return value
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
