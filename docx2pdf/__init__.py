"""docx2pdf-cli - convert Microsoft Word ``.docx`` documents to PDF locally.

The package exposes two conversion engines:

* :mod:`docx2pdf.engines.libreoffice_engine` - shells out to a local
  LibreOffice (``soffice``) installation for high fidelity output.
* :mod:`docx2pdf.engines.python_engine` - a pure Python fallback built on
  ``python-docx`` + ``reportlab``.

Nothing in this package talks to the network.
"""

from __future__ import annotations

__version__ = "1.0.0"

__all__ = [
    "__version__",
    "ConversionOptions",
    "ConversionResult",
    "ConversionSummary",
    "Converter",
    "convert",
]

_LAZY = {"ConversionOptions", "ConversionResult", "ConversionSummary", "Converter", "convert"}


def __getattr__(name: str):
    """Lazily re-export the converter API.

    Importing :mod:`docx2pdf` should stay cheap -- the CLI's ``--version``
    path does it -- so the heavier ``reportlab``/``python-docx`` imports are
    deferred until something is actually requested.
    """
    if name in _LAZY:
        from . import converter as _converter

        return getattr(_converter, name)
    raise AttributeError("module {0!r} has no attribute {1!r}".format(__name__, name))
