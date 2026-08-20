"""Pure-Python fallback engine: ``python-docx`` in, ``reportlab`` out.

This engine always works -- it needs no external programs -- and is the one
used when LibreOffice is not installed.  It reproduces the common Word
features (styles, run formatting, lists, tables, images, headers and footers)
but it is a re-implementation, not Word's layout engine, so complex documents
will differ.  Anything it cannot represent is reported through
:attr:`EngineResult.warnings` rather than failing the conversion.
"""

from __future__ import annotations

import importlib.util
import logging
from pathlib import Path
from typing import TYPE_CHECKING

from . import ConversionEngine, EngineResult
from ..parser import DocxParser
from ..renderer import PdfRenderer, RenderOptions
from ..utils import ConversionError

if TYPE_CHECKING:  # pragma: no cover
    from ..converter import ConversionOptions

__all__ = ["PythonEngine"]

logger = logging.getLogger("docx2pdf.engines.python")


class PythonEngine(ConversionEngine):
    """Parse a document into the intermediate model and render it with reportlab."""

    name = "python"

    def is_available(self) -> bool:
        """True when ``python-docx`` and ``reportlab`` are both installed."""
        for module in ("docx", "reportlab"):
            try:
                if importlib.util.find_spec(module) is None:
                    logger.debug("Python engine unavailable: %s is not installed", module)
                    return False
            except (ImportError, ValueError):  # pragma: no cover - broken install
                logger.debug("Python engine unavailable: cannot locate %s", module)
                return False
        return True

    def describe(self) -> str:
        """Return the engine name with the reportlab version in use."""
        try:
            import reportlab

            return "python (reportlab {0})".format(reportlab.Version)
        except Exception:  # noqa: BLE001 - pragma: no cover
            return "python"

    def convert(
        self, source: Path, target: Path, options: "ConversionOptions"
    ) -> EngineResult:
        """Convert one document, returning parse and render warnings."""
        if not self.is_available():  # pragma: no cover - hard dependencies
            raise ConversionError(
                "the Python engine needs python-docx and reportlab; install them with "
                "'pip install python-docx reportlab' (or 'pip install -r requirements.txt')"
            )

        logger.debug("Parsing %s", source)
        model = DocxParser(source).parse()
        logger.debug(
            "Parsed %d top-level element(s); page %.0fx%.0f pt",
            len(model.elements),
            model.page_setup.width,
            model.page_setup.height,
        )

        render_options = RenderOptions(
            page_size=options.page_size,
            orientation=options.orientation,
            margin=options.margin,
            watermark=options.watermark,
            metadata=options.metadata,
            quality=options.quality,
            bookmarks=True,
        )

        renderer = PdfRenderer(model, render_options)
        renderer.render(target)

        return EngineResult(
            engine=self.name,
            warnings=list(model.warnings),
            # The renderer writes metadata and the watermark itself, so the
            # converter must not rewrite the file (which would drop bookmarks).
            metadata_applied=True,
            watermark_applied=bool(options.watermark),
        )
