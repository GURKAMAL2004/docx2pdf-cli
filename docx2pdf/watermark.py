"""Diagonal text watermarks.

Two entry points, because the two engines need different things:

* :func:`draw_watermark` stamps a live ``reportlab`` canvas and is called by the
  Python engine while it renders.
* :func:`apply_watermark_to_pdf` overlays an already-finished PDF and is used
  after LibreOffice has produced its output.
"""

from __future__ import annotations

import io
import logging
import math
from pathlib import Path

from reportlab.lib.colors import Color, HexColor
from reportlab.pdfgen import canvas as pdf_canvas

from .utils import ConversionError

__all__ = ["draw_watermark", "make_watermark_page", "apply_watermark_to_pdf"]

logger = logging.getLogger("docx2pdf.watermark")

#: Default watermark appearance.
DEFAULT_COLOR = "#808080"
DEFAULT_OPACITY = 0.15
DEFAULT_ANGLE = 45.0
#: Fraction of the page diagonal the text should span.
_DIAGONAL_FILL = 0.72
_MIN_FONT_SIZE = 8.0
_MAX_FONT_SIZE = 180.0


def _watermark_font(bold: bool = True) -> str:
    """Pick a font for the watermark that can render the given text."""
    from .styles import resolve_font

    return resolve_font("Helvetica", bold=bold, italic=False)


def _fit_font_size(
    text: str, page_width: float, page_height: float, font_name: str
) -> float:
    """Choose the largest font size whose text still fits across the diagonal."""
    from reportlab.pdfbase import pdfmetrics

    if not text:
        return _MIN_FONT_SIZE
    diagonal = math.hypot(page_width, page_height)
    target = diagonal * _DIAGONAL_FILL
    try:
        width_at_1pt = pdfmetrics.stringWidth(text, font_name, 1.0)
    except Exception:  # noqa: BLE001 - unknown font metrics
        width_at_1pt = 0.5 * len(text)
    if width_at_1pt <= 0:
        return _MIN_FONT_SIZE
    return max(_MIN_FONT_SIZE, min(_MAX_FONT_SIZE, target / width_at_1pt))


def draw_watermark(
    canvas: "pdf_canvas.Canvas",
    text: str,
    page_width: float,
    page_height: float,
    color: str = DEFAULT_COLOR,
    opacity: float = DEFAULT_OPACITY,
    angle: float = DEFAULT_ANGLE,
    font_name: str | None = None,
) -> None:
    """Stamp ``text`` diagonally across the centre of the current page.

    The canvas state is saved and restored, so this is safe to call from a
    page callback without disturbing the document content.

    :param opacity: 0.0 (invisible) to 1.0 (opaque).
    :param angle: rotation in degrees, counter-clockwise from horizontal.
    """
    if not text:
        return

    font = font_name or _watermark_font()
    size = _fit_font_size(text, page_width, page_height, font)

    try:
        base = HexColor(color) if str(color).startswith("#") else HexColor("#" + str(color))
        fill = Color(base.red, base.green, base.blue, alpha=max(0.0, min(1.0, opacity)))
    except Exception:  # noqa: BLE001 - fall back to a safe grey
        logger.debug("Invalid watermark colour %r; using grey", color)
        fill = Color(0.5, 0.5, 0.5, alpha=max(0.0, min(1.0, opacity)))

    canvas.saveState()
    try:
        canvas.translate(page_width / 2.0, page_height / 2.0)
        canvas.rotate(angle)
        canvas.setFont(font, size)
        canvas.setFillColor(fill)
        # Nudge down by ~1/3 of the cap height so the text looks vertically centred.
        canvas.drawCentredString(0, -size / 3.0, text)
    finally:
        canvas.restoreState()


def make_watermark_page(
    text: str,
    page_width: float,
    page_height: float,
    color: str = DEFAULT_COLOR,
    opacity: float = DEFAULT_OPACITY,
    angle: float = DEFAULT_ANGLE,
) -> bytes:
    """Build a single-page PDF containing only the watermark.

    Used as an overlay for PDFs produced outside of ``reportlab``.
    """
    buffer = io.BytesIO()
    canvas = pdf_canvas.Canvas(buffer, pagesize=(page_width, page_height))
    draw_watermark(canvas, text, page_width, page_height, color, opacity, angle)
    canvas.showPage()
    canvas.save()
    return buffer.getvalue()


def apply_watermark_to_pdf(
    pdf_path: Path,
    text: str,
    color: str = DEFAULT_COLOR,
    opacity: float = DEFAULT_OPACITY,
    angle: float = DEFAULT_ANGLE,
) -> None:
    """Overlay a watermark onto every page of an existing PDF, in place.

    A fresh overlay is generated per distinct page size, so mixed-orientation
    documents stay correct.

    :raises ConversionError: if the PDF cannot be read or written.
    """
    if not text:
        return
    try:
        from pypdf import PdfReader, PdfWriter
    except ImportError as exc:  # pragma: no cover - pypdf is a hard dependency
        raise ConversionError(
            "pypdf is required for --watermark support with the LibreOffice engine; "
            "install it with 'pip install pypdf'"
        ) from exc

    try:
        # Clone into the writer first: merging onto writer-owned pages is the
        # supported path, and it preserves the outline and other structure.
        writer = PdfWriter(clone_from=str(pdf_path))
        overlays: dict[tuple[int, int], object] = {}

        for page in writer.pages:
            box = page.mediabox
            width = float(box.width)
            height = float(box.height)
            key = (round(width), round(height))
            if key not in overlays:
                overlay_bytes = make_watermark_page(text, width, height, color, opacity, angle)
                overlays[key] = PdfReader(io.BytesIO(overlay_bytes)).pages[0]
            try:
                page.merge_page(overlays[key])
            except Exception as exc:  # noqa: BLE001 - malformed page content
                logger.warning("Could not watermark a page: %s", exc)

        temp_path = pdf_path.with_suffix(".pdf.wm")
        with open(temp_path, "wb") as handle:
            writer.write(handle)
        temp_path.replace(pdf_path)
    except ConversionError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(
            "failed to apply watermark to {0}: {1}".format(pdf_path.name, exc)
        ) from exc
