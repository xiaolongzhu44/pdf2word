"""Custom exception hierarchy for pdf2word."""

from __future__ import annotations


class Pdf2WordError(Exception):
    """Base exception for all pdf2word errors."""


class InvalidPdfError(Pdf2WordError):
    """Raised when the input file is missing, unreadable, or not a valid PDF."""


class EncryptedPdfError(Pdf2WordError):
    """Raised when a PDF is password-protected and cannot be decrypted."""


class PageRangeError(Pdf2WordError):
    """Raised when a requested page range specification is invalid or out of bounds."""


class OcrUnavailableError(Pdf2WordError):
    """Raised when OCR is required but no OCR engine is installed or usable."""


class RenderError(Pdf2WordError):
    """Raised when rendering the intermediate representation to DOCX fails."""


class ConversionCancelledError(Pdf2WordError):
    """Raised when an in-progress conversion is cancelled."""
