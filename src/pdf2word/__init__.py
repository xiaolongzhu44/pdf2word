"""pdf2word — Convert PDF documents to editable Word (.docx) files."""

from __future__ import annotations

from typing import Any

from .exceptions import (
    ConversionCancelledError,
    EncryptedPdfError,
    InvalidPdfError,
    OcrUnavailableError,
    PageRangeError,
    Pdf2WordError,
    RenderError,
)
from .models import (
    ConversionOptions,
    ConversionProgress,
    ConversionResult,
    DocumentIR,
    OcrMode,
)

__version__ = "1.0.0"

__all__ = [
    "__version__",
    "PdfToWordConverter",
    "convert_pdf_to_docx",
    "ConversionOptions",
    "ConversionProgress",
    "ConversionResult",
    "OcrMode",
    "DocumentIR",
    "Pdf2WordError",
    "InvalidPdfError",
    "EncryptedPdfError",
    "PageRangeError",
    "OcrUnavailableError",
    "RenderError",
    "ConversionCancelledError",
]


def __getattr__(name: str) -> Any:
    if name in ("PdfToWordConverter", "convert_pdf_to_docx"):
        from . import converter

        return getattr(converter, name)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
