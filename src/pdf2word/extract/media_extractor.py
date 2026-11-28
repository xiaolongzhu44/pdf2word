"""Embedded image extraction and page rendering helpers for pdf2word."""

from __future__ import annotations

import hashlib
import io
import logging
from typing import TYPE_CHECKING, Any, Optional

from pdf2word.exceptions import RenderError
from pdf2word.models import BBox, ConversionOptions, ImageBlock, RawPageData
from pdf2word.utils import clamp

if TYPE_CHECKING:
    from PIL import Image as PILImage

logger = logging.getLogger(__name__)

# Minimum rendered size in PDF points and raw pixel dimensions to keep an image.
_MIN_PT_SIZE = 8.0
_MIN_PX_SIZE = 8

# Overlap threshold for deduplicating identical/overlapping image placements.
_DEDUP_OVERLAP_THRESHOLD = 0.85

# Area fraction above which an image is checked as a potential invisible full-page watermark.
_FULL_PAGE_AREA_RATIO = 0.85


def render_page_as_image(fitz_page: Any, dpi: int = 200) -> bytes:
    """Render a PyMuPDF page to PNG bytes at the given DPI.

    Parameters
    ----------
    fitz_page:
        A ``fitz.Page`` instance.
    dpi:
        Target rendering resolution in dots per inch (must be > 0).

    Returns
    -------
    bytes
        PNG-encoded page image bytes.

    Raises
    ------
    RenderError
        If ``fitz_page`` is ``None``, ``dpi`` is invalid, or rendering fails.
    """
    if fitz_page is None:
        raise RenderError("Cannot render page: fitz_page is None.")
    if dpi <= 0:
        raise RenderError(f"Invalid DPI value for page rendering: {dpi}")

    try:
        try:
            pixmap = fitz_page.get_pixmap(dpi=dpi, alpha=False)
        except TypeError:
            # Compatibility fallback for older PyMuPDF versions without the `dpi` parameter.
            import fitz  # type: ignore[import-untyped]

            zoom = dpi / 72.0
            pixmap = fitz_page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)

        png_bytes: bytes = pixmap.tobytes("png")
        if not png_bytes:
            raise RenderError("PyMuPDF returned empty PNG bytes when rendering page.")
        return png_bytes
    except RenderError:
        raise
    except Exception as exc:
        raise RenderError(f"Failed to render PDF page at {dpi} DPI: {exc}") from exc


def _is_obviously_invisible(pil_img: PILImage.Image, is_full_page: bool) -> bool:
    """Return True only when an image is clearly invisible (transparent or blank white background).

    Designed to be conservative so scanned pages, diagrams, and real photos are never dropped.
    """
    try:
        sample = pil_img.copy()
        sample.thumbnail((64, 64))

        # Check alpha channel if present.
        if sample.mode in ("RGBA", "LA"):
            alpha = sample.getchannel("A")
            _, max_alpha = alpha.getextrema()
            if max_alpha == 0:
                return True
            if is_full_page and max_alpha <= 10:
                return True

        # Only treat solid near-white fills as invisible when they cover the full page.
        if is_full_page:
            rgb = sample.convert("RGB")
            extrema = rgb.getextrema()
            # Each band's (min, max): if every pixel in every channel is >= 252, it's blank white.
            if all(lo >= 252 for lo, _ in extrema):
                return True
    except Exception:
        return False

    return False


def _normalize_pil_image(
    pil_img: PILImage.Image,
    original_bytes: Optional[bytes],
    original_ext: str,
) -> tuple[bytes, str, int, int]:
    """Convert any PIL image into a python-docx-safe PNG or JPEG byte payload.

    Returns ``(data, ext, pixel_width, pixel_height)`` where ``ext`` is ``"png"`` or ``"jpeg"``.
    """
    px_w, px_h = pil_img.size
    ext_lower = original_ext.lower()

    # Fast path: keep already-safe JPEG bytes intact to avoid quality loss and re-encoding cost.
    if original_bytes and ext_lower in ("jpg", "jpeg") and pil_img.mode in ("RGB", "L"):
        return original_bytes, "jpeg", px_w, px_h

    # Fast path: keep already-safe PNG bytes intact.
    if original_bytes and ext_lower == "png" and pil_img.mode in ("RGB", "RGBA", "L", "LA"):
        return original_bytes, "png", px_w, px_h

    has_alpha = pil_img.mode in ("RGBA", "LA") or (
        pil_img.mode == "P" and "transparency" in pil_img.info
    )

    out = io.BytesIO()
    if has_alpha:
        converted = pil_img.convert("RGBA")
        converted.save(out, format="PNG")
        return out.getvalue(), "png", px_w, px_h

    converted = pil_img.convert("RGB")
    if ext_lower in ("jpg", "jpeg"):
        converted.save(out, format="JPEG", quality=92)
        return out.getvalue(), "jpeg", px_w, px_h

    converted.save(out, format="PNG")
    return out.getvalue(), "png", px_w, px_h


class MediaExtractor:
    """Extracts embedded raster images from PDF pages into ``ImageBlock`` objects."""

    render_page_as_image = staticmethod(render_page_as_image)

    def __init__(self, options: Optional[ConversionOptions] = None) -> None:
        self.options = options or ConversionOptions()

    def extract_images(self, raw_page: RawPageData) -> list[ImageBlock]:
        """Extract and normalize embedded images from ``raw_page``.

        Returns an empty list when ``options.extract_images`` is False or
        ``raw_page.fitz_page`` is ``None``.
        """
        if not self.options.extract_images or raw_page.fitz_page is None:
            return []

        fitz_page = raw_page.fitz_page
        doc = getattr(fitz_page, "parent", None)

        page_w = raw_page.width
        page_h = raw_page.height
        if (page_w <= 0 or page_h <= 0) and hasattr(fitz_page, "rect"):
            page_w = float(fitz_page.rect.width)
            page_h = float(fitz_page.rect.height)
        page_area = max(page_w * page_h, 1.0)

        try:
            image_entries = fitz_page.get_images(full=True)
        except Exception as exc:
            logger.warning(
                "Failed to list images on page %s: %s", raw_page.page_number, exc
            )
            return []

        if not image_entries:
            return []

        seen_xrefs: set[int] = set()
        # Store tuples of (ImageBlock, pixel_area) for overlap deduplication.
        accepted: list[tuple[ImageBlock, int]] = []

        for entry in image_entries:
            if not entry or len(entry) < 2:
                continue
            xref = int(entry[0])
            smask = int(entry[1]) if entry[1] is not None else 0
            meta_w = int(entry[2]) if len(entry) > 2 and entry[2] else 0
            meta_h = int(entry[3]) if len(entry) > 3 and entry[3] else 0

            if xref <= 0 or xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)

            # Early filter on tiny pixel dimensions when metadata reports them.
            if (0 < meta_w < _MIN_PX_SIZE) or (0 < meta_h < _MIN_PX_SIZE):
                continue

            rects = self._get_image_rects(fitz_page, xref)
            if not rects:
                continue

            valid_bboxes: list[BBox] = []
            for rect in rects:
                bbox = self._clamp_rect(rect, page_w, page_h)
                if bbox is None:
                    continue
                if bbox.width < _MIN_PT_SIZE or bbox.height < _MIN_PT_SIZE:
                    continue
                valid_bboxes.append(bbox)

            if not valid_bboxes:
                continue

            extracted = self._extract_normalized_image(doc, xref, smask)
            if extracted is None:
                continue

            img_bytes, ext, px_w, px_h, pil_img = extracted
            if px_w < _MIN_PX_SIZE or px_h < _MIN_PX_SIZE:
                continue

            pixel_area = px_w * px_h
            content_hash = hashlib.md5(img_bytes).hexdigest()

            for bbox in valid_bboxes:
                is_full_page = (bbox.area / page_area) > _FULL_PAGE_AREA_RATIO
                if _is_obviously_invisible(pil_img, is_full_page=is_full_page):
                    continue

                clamped_w = clamp(bbox.width, 0.0, page_w)
                clamped_h = clamp(bbox.height, 0.0, page_h)
                candidate = ImageBlock(
                    data=img_bytes,
                    ext=ext,
                    width=clamped_w,
                    height=clamped_h,
                    bbox=bbox,
                    alt_text="",
                    xref=xref,
                    content_hash=content_hash,
                )
                self._merge_or_append(accepted, candidate, pixel_area)

        # Sort in natural top-to-bottom, left-to-right order.
        accepted.sort(
            key=lambda item: (
                item[0].bbox.y0 if item[0].bbox else 0.0,
                item[0].bbox.x0 if item[0].bbox else 0.0,
            )
        )

        result: list[ImageBlock] = []
        for idx, (block, _) in enumerate(accepted, start=1):
            block.alt_text = f"Page {raw_page.page_number} Image {idx}"
            result.append(block)

        return result

    @staticmethod
    def _get_image_rects(fitz_page: Any, xref: int) -> list[Any]:
        """Safely retrieve placement rectangles for an image xref on a page."""
        try:
            rects = fitz_page.get_image_rects(xref)
            return list(rects) if rects else []
        except Exception as exc:
            logger.debug("get_image_rects failed for xref %d: %s", xref, exc)
            return []

    @staticmethod
    def _clamp_rect(rect: Any, page_w: float, page_h: float) -> Optional[BBox]:
        """Convert a PyMuPDF Rect (or 4-tuple) into a page-clamped ``BBox``."""
        try:
            if hasattr(rect, "x0"):
                rx0, ry0, rx1, ry1 = (
                    float(rect.x0),
                    float(rect.y0),
                    float(rect.x1),
                    float(rect.y1),
                )
            else:
                rx0, ry0, rx1, ry1 = (
                    float(rect[0]),
                    float(rect[1]),
                    float(rect[2]),
                    float(rect[3]),
                )
        except Exception:
            return None

        # Normalize inverted coordinates if present.
        if rx1 < rx0:
            rx0, rx1 = rx1, rx0
        if ry1 < ry0:
            ry0, ry1 = ry1, ry0

        x0 = clamp(rx0, 0.0, page_w) if page_w > 0 else max(0.0, rx0)
        y0 = clamp(ry0, 0.0, page_h) if page_h > 0 else max(0.0, ry0)
        x1 = clamp(rx1, 0.0, page_w) if page_w > 0 else max(0.0, rx1)
        y1 = clamp(ry1, 0.0, page_h) if page_h > 0 else max(0.0, ry1)

        if x1 <= x0 or y1 <= y0:
            return None

        return BBox(x0=x0, y0=y0, x1=x1, y1=y1)

    def _extract_normalized_image(
        self,
        doc: Any,
        xref: int,
        smask: int,
    ) -> Optional[tuple[bytes, str, int, int, PILImage.Image]]:
        """Extract raw image data for ``xref``, compositing ``smask`` and converting colorspace."""
        if doc is None:
            return None

        from PIL import Image

        if smask > 0:
            composed = self._extract_with_smask(doc, xref, smask)
            if composed is not None:
                return composed

        # Standard extraction path via doc.extract_image(xref)
        raw_bytes: Optional[bytes] = None
        raw_ext = "png"
        try:
            info = doc.extract_image(xref)
            if info and info.get("image"):
                raw_bytes = info["image"]
                raw_ext = str(info.get("ext") or "png").lower()
        except Exception as exc:
            logger.debug("doc.extract_image failed for xref %d: %s", xref, exc)

        pil_img: Optional[PILImage.Image] = None
        if raw_bytes:
            try:
                pil_img = Image.open(io.BytesIO(raw_bytes))
                pil_img.load()
            except Exception:
                pil_img = None

        # For undecodable streams or CMYK/unusual modes, prefer MuPDF Pixmap RGB conversion
        # so PDF ICC profiles and /Decode arrays (e.g. Adobe CMYK) render with accurate colors.
        if pil_img is None or pil_img.mode not in ("RGB", "RGBA", "L", "LA", "P", "1"):
            pixmap_bytes = self._pixmap_to_png_bytes(doc, xref)
            if pixmap_bytes:
                try:
                    pix_img = Image.open(io.BytesIO(pixmap_bytes))
                    pix_img.load()
                    pil_img = pix_img
                    raw_bytes = pixmap_bytes
                    raw_ext = "png"
                except Exception as exc:
                    logger.debug("Failed to decode Pixmap PNG for xref %d: %s", xref, exc)

        if pil_img is None:
            return None

        try:
            data, ext, px_w, px_h = _normalize_pil_image(pil_img, raw_bytes, raw_ext)
            return data, ext, px_w, px_h, pil_img
        except Exception as exc:
            logger.debug("Failed to normalize image xref %d: %s", xref, exc)
            return None

    def _extract_with_smask(
        self,
        doc: Any,
        xref: int,
        smask: int,
    ) -> Optional[tuple[bytes, str, int, int, PILImage.Image]]:
        """Composite an image ``xref`` with its soft-mask ``smask`` into an RGBA PNG."""
        from PIL import Image

        bilinear = getattr(getattr(Image, "Resampling", Image), "BILINEAR")

        try:
            import fitz  # type: ignore[import-untyped]

            base_pix = fitz.Pixmap(doc, xref)
            mask_pix = fitz.Pixmap(doc, smask)

            # Convert CMYK, grayscale, or ICC colorspaces to RGB before compositing so output is RGBA.
            if base_pix.colorspace is not None and base_pix.colorspace != fitz.csRGB:
                base_pix = fitz.Pixmap(fitz.csRGB, base_pix)
            elif base_pix.n - base_pix.alpha >= 4:
                base_pix = fitz.Pixmap(fitz.csRGB, base_pix)

            # Ensure base_pix has no pre-existing alpha channel when attaching a new smask.
            if base_pix.alpha:
                base_pix = fitz.Pixmap(base_pix, 0)

            # Fast path when PyMuPDF Pixmap dimensions and mask channel count match.
            if (
                base_pix.width == mask_pix.width
                and base_pix.height == mask_pix.height
                and mask_pix.n == 1
                and not mask_pix.alpha
            ):
                rgba_pix = fitz.Pixmap(base_pix, mask_pix)
                png_bytes = rgba_pix.tobytes("png")
                pil_img = Image.open(io.BytesIO(png_bytes))
                pil_img.load()
                return png_bytes, "png", pil_img.width, pil_img.height, pil_img

            # Fallback using PIL when smask dimensions differ from base image dimensions.
            base_png = base_pix.tobytes("png")
            mask_png = mask_pix.tobytes("png")
            base_img = Image.open(io.BytesIO(base_png)).convert("RGB")
            mask_img = Image.open(io.BytesIO(mask_png)).convert("L")
            if mask_img.size != base_img.size:
                mask_img = mask_img.resize(base_img.size, bilinear)
            base_img.putalpha(mask_img)

            out = io.BytesIO()
            base_img.save(out, format="PNG")
            return out.getvalue(), "png", base_img.width, base_img.height, base_img
        except Exception as exc:
            logger.debug(
                "Smask compositing via Pixmap failed for xref=%d smask=%d: %s",
                xref,
                smask,
                exc,
            )

        # Secondary PIL-only fallback (useful when fitz.Pixmap cannot be constructed, e.g. mocks).
        try:
            base_info = doc.extract_image(xref)
            mask_info = doc.extract_image(smask)
            if not base_info or not mask_info:
                return None
            base_img = Image.open(io.BytesIO(base_info["image"])).convert("RGB")
            mask_img = Image.open(io.BytesIO(mask_info["image"])).convert("L")
            if mask_img.size != base_img.size:
                mask_img = mask_img.resize(base_img.size, bilinear)
            base_img.putalpha(mask_img)

            out = io.BytesIO()
            base_img.save(out, format="PNG")
            return out.getvalue(), "png", base_img.width, base_img.height, base_img
        except Exception as exc:
            logger.debug(
                "PIL smask compositing fallback failed for xref=%d smask=%d: %s",
                xref,
                smask,
                exc,
            )
            return None

    @staticmethod
    def _pixmap_to_png_bytes(doc: Any, xref: int) -> Optional[bytes]:
        """Render a PDF image xref to RGB/RGBA PNG bytes via ``fitz.Pixmap``."""
        try:
            import fitz  # type: ignore[import-untyped]

            pix = fitz.Pixmap(doc, xref)
            if pix.n - pix.alpha >= 4 or (
                pix.colorspace is not None and pix.colorspace.n not in (1, 3)
            ):
                pix = fitz.Pixmap(fitz.csRGB, pix)
            return pix.tobytes("png")
        except Exception as exc:
            logger.debug("Pixmap fallback failed for xref %d: %s", xref, exc)
            return None

    @staticmethod
    def _merge_or_append(
        accepted: list[tuple[ImageBlock, int]],
        candidate: ImageBlock,
        candidate_px_area: int,
    ) -> None:
        """Deduplicate candidate against already-accepted images at the same position."""
        if candidate.bbox is None:
            accepted.append((candidate, candidate_px_area))
            return

        for idx, (existing, existing_px_area) in enumerate(accepted):
            if existing.bbox is None:
                continue
            ov_cand = candidate.bbox.overlap_ratio(existing.bbox)
            ov_exist = existing.bbox.overlap_ratio(candidate.bbox)
            if ov_cand >= _DEDUP_OVERLAP_THRESHOLD and ov_exist >= _DEDUP_OVERLAP_THRESHOLD:
                # Keep the higher-resolution (or larger) image at the overlapping position.
                if candidate_px_area > existing_px_area or (
                    candidate_px_area == existing_px_area
                    and len(candidate.data) > len(existing.data)
                ):
                    accepted[idx] = (candidate, candidate_px_area)
                return

        accepted.append((candidate, candidate_px_area))
