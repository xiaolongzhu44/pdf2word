"""Utility helpers for page ranges, unit conversions, CJK detection, and paths."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from .exceptions import PageRangeError


def parse_page_range(spec: Optional[str], total_pages: int) -> list[int]:
    """Parse a 1-based page range string into sorted, unique 0-based indices.

    Examples:
        ``"1-3,5,8-"`` with ``total_pages=10`` -> ``[0, 1, 2, 4, 7, 8, 9]``
        ``"-2"`` with ``total_pages=5`` -> ``[0, 1]``
        ``None`` or ``""`` -> ``list(range(total_pages))``

    Raises:
        PageRangeError: If ``spec`` is malformed or references out-of-range pages.
    """
    if total_pages < 0:
        raise PageRangeError(f"total_pages must be non-negative, got {total_pages}")

    if spec is None or not spec.strip():
        return list(range(total_pages))

    if total_pages == 0:
        raise PageRangeError(
            f"Document has 0 pages; cannot select page range '{spec}'"
        )

    indices: set[int] = set()
    for raw_part in spec.split(","):
        part = raw_part.strip()
        if not part:
            raise PageRangeError(f"Empty segment in page range specification: '{spec}'")

        if "-" in part:
            pieces = part.split("-")
            if len(pieces) != 2:
                raise PageRangeError(f"Invalid page range segment: '{part}'")

            start_str, end_str = pieces[0].strip(), pieces[1].strip()
            if not start_str and not end_str:
                raise PageRangeError(f"Invalid page range segment: '{part}'")

            if start_str == "":
                start = 1
            elif start_str.isdigit():
                start = int(start_str)
            else:
                raise PageRangeError(f"Invalid start page in segment: '{part}'")

            if end_str == "":
                end = total_pages
            elif end_str.isdigit():
                end = int(end_str)
            else:
                raise PageRangeError(f"Invalid end page in segment: '{part}'")

            if start < 1 or end < 1:
                raise PageRangeError(
                    f"Page numbers must be >= 1 in segment: '{part}'"
                )
            if start > end:
                raise PageRangeError(
                    f"Start page ({start}) cannot exceed end page ({end}) in segment: '{part}'"
                )
            if start > total_pages or end > total_pages:
                raise PageRangeError(
                    f"Page range '{part}' exceeds document page count ({total_pages})"
                )

            for page_num in range(start, end + 1):
                indices.add(page_num - 1)
        else:
            if not part.isdigit():
                raise PageRangeError(f"Invalid page number: '{part}'")
            page_num = int(part)
            if page_num < 1 or page_num > total_pages:
                raise PageRangeError(
                    f"Page {page_num} is out of range (1..{total_pages})"
                )
            indices.add(page_num - 1)

    return sorted(indices)


def pt_to_emu(pt: float) -> int:
    """Convert typographic points to English Metric Units (EMU)."""
    return round(pt * 12700)


def pt_to_inches(pt: float) -> float:
    """Convert typographic points to inches."""
    return pt / 72.0


def clamp(val: float, lo: float, hi: float) -> float:
    """Clamp ``val`` to the closed interval ``[lo, hi]``."""
    return max(lo, min(hi, val))


def is_cjk_char(ch: str) -> bool:
    """Return True if ``ch`` is a single CJK (Chinese, Japanese, Korean) character."""
    if not ch or len(ch) != 1:
        return False
    cp = ord(ch)
    return (
        0x4E00 <= cp <= 0x9FFF  # CJK Unified Ideographs
        or 0x3400 <= cp <= 0x4DBF  # CJK Unified Ideographs Extension A
        or 0x20000 <= cp <= 0x2A6DF  # CJK Unified Ideographs Extension B
        or 0x2A700 <= cp <= 0x2B73F  # CJK Unified Ideographs Extension C
        or 0x2B740 <= cp <= 0x2B81F  # CJK Unified Ideographs Extension D
        or 0x2B820 <= cp <= 0x2CEAF  # CJK Unified Ideographs Extension E
        or 0x2CEB0 <= cp <= 0x2EBEF  # CJK Unified Ideographs Extension F
        or 0x30000 <= cp <= 0x3134F  # CJK Unified Ideographs Extension G
        or 0xF900 <= cp <= 0xFAFF  # CJK Compatibility Ideographs
        or 0x2F800 <= cp <= 0x2FA1F  # CJK Compatibility Ideographs Supplement
        or 0x3000 <= cp <= 0x303F  # CJK Symbols and Punctuation
        or 0x3040 <= cp <= 0x309F  # Hiragana
        or 0x30A0 <= cp <= 0x30FF  # Katakana
        or 0x31F0 <= cp <= 0x31FF  # Katakana Phonetic Extensions
        or 0xAC00 <= cp <= 0xD7AF  # Hangul Syllables
        or 0x1100 <= cp <= 0x11FF  # Hangul Jamo
        or 0xFF00 <= cp <= 0xFFEF  # Halfwidth and Fullwidth Forms
    )


def contains_cjk(text: str) -> bool:
    """Return True if ``text`` contains at least one CJK character."""
    return any(is_cjk_char(ch) for ch in text)


def discover_pdfs(path: str | Path, recursive: bool = False) -> list[Path]:
    """Discover PDF files from a file or directory path.

    Args:
        path: Path to a single PDF file or a directory containing PDFs.
        recursive: When ``path`` is a directory, search subdirectories recursively.

    Returns:
        Sorted list of discovered ``Path`` objects with ``.pdf`` suffix (case-insensitive).

    Raises:
        FileNotFoundError: If ``path`` does not exist.
    """
    target = Path(path)
    if not target.exists():
        raise FileNotFoundError(f"Path does not exist: {target}")

    if target.is_file():
        return [target] if target.suffix.lower() == ".pdf" else []

    if target.is_dir():
        entries = target.rglob("*") if recursive else target.iterdir()
        return sorted(
            p for p in entries if p.is_file() and p.suffix.lower() == ".pdf"
        )

    return []


def resolve_output_path(
    input_pdf: Path,
    output: Optional[Path] = None,
    base_input_dir: Optional[Path] = None,
) -> Path:
    """Resolve the destination ``.docx`` path for a given input PDF.

    - If ``output`` is ``None``: place next to ``input_pdf`` with a ``.docx`` suffix.
    - If ``base_input_dir`` is provided: mirror the relative path of ``input_pdf``
      under ``output`` with a ``.docx`` suffix.
    - If ``output`` is an existing directory or has no file extension: write
      ``<input_pdf.stem>.docx`` inside ``output``.
    - Otherwise treat ``output`` as the explicit output file path.
    """
    pdf_path = Path(input_pdf)
    if output is None:
        return pdf_path.with_suffix(".docx")

    out_path = Path(output)
    if base_input_dir is not None:
        base_dir = Path(base_input_dir)
        try:
            rel = pdf_path.resolve().relative_to(base_dir.resolve())
        except ValueError:
            try:
                rel = pdf_path.relative_to(base_dir)
            except ValueError:
                rel = Path(pdf_path.name)
        return (out_path / rel).with_suffix(".docx")

    if (out_path.exists() and out_path.is_dir()) or out_path.suffix == "":
        return out_path / f"{pdf_path.stem}.docx"

    return out_path
