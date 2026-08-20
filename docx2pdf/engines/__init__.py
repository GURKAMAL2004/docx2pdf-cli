"""Conversion engines.

An engine takes one ``.docx`` file and writes one PDF.  Two are provided:

``libreoffice``
    Shells out to a local LibreOffice install.  Highest fidelity, but requires
    the external program.

``python``
    Parses the document with ``python-docx`` and renders it with ``reportlab``.
    Always available, lower fidelity for complex layouts.

:func:`select_engine` implements the ``auto`` policy: LibreOffice when it is
installed, the Python engine otherwise.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:  # pragma: no cover - import cycle only matters for type checkers
    from ..converter import ConversionOptions

__all__ = [
    "EngineResult",
    "ConversionEngine",
    "LibreOfficeEngine",
    "PythonEngine",
    "select_engine",
    "available_engines",
    "ENGINE_NAMES",
]

logger = logging.getLogger("docx2pdf.engines")

#: Valid values for the ``--engine`` option.
ENGINE_NAMES = ("auto", "libreoffice", "python")


@dataclass
class EngineResult:
    """What an engine did, so the caller knows what still needs applying."""

    #: Name of the engine that ran.
    engine: str = ""
    #: Non-fatal notes about the conversion.
    warnings: list[str] = field(default_factory=list)
    #: True when the engine already wrote the requested PDF metadata.
    metadata_applied: bool = False
    #: True when the engine already drew the watermark.
    watermark_applied: bool = False


class ConversionEngine:
    """Interface implemented by both engines."""

    #: Stable identifier used by ``--engine`` and in log output.
    name: str = "base"

    def is_available(self) -> bool:
        """True when this engine can run on the current machine."""
        raise NotImplementedError

    def describe(self) -> str:
        """Human-readable description, used by ``--verbose`` logging."""
        return self.name

    def convert(
        self, source: Path, target: Path, options: "ConversionOptions"
    ) -> EngineResult:
        """Convert ``source`` to ``target``.

        :raises docx2pdf.utils.ConversionError: on any failure.
        """
        raise NotImplementedError


def _engine_classes() -> dict[str, type[ConversionEngine]]:
    """Import the engine classes lazily to keep module import cheap."""
    from .libreoffice_engine import LibreOfficeEngine as _LibreOffice
    from .python_engine import PythonEngine as _Python

    return {"libreoffice": _LibreOffice, "python": _Python}


def select_engine(
    preference: str = "auto",
    soffice_path: str | Path | None = None,
    timeout: int = 120,
) -> ConversionEngine:
    """Choose an engine according to ``preference``.

    :param preference: ``auto``, ``libreoffice`` or ``python``.
    :param soffice_path: explicit LibreOffice executable, if the user gave one.
    :param timeout: per-document LibreOffice timeout in seconds.
    :raises docx2pdf.utils.InputError: for an unknown preference.
    :raises docx2pdf.utils.ConversionError: if LibreOffice was demanded but is
        not installed.
    """
    from ..utils import ConversionError, InputError

    choice = (preference or "auto").strip().lower()
    if choice not in ENGINE_NAMES:
        raise InputError(
            "unknown engine {0!r}; choose one of {1}".format(preference, ", ".join(ENGINE_NAMES))
        )

    classes = _engine_classes()

    if choice in ("auto", "libreoffice"):
        engine = classes["libreoffice"](executable=soffice_path, timeout=timeout)
        if engine.is_available():
            return engine
        if choice == "libreoffice":
            raise ConversionError(
                "--engine libreoffice was requested but LibreOffice was not found.\n"
                "Install it from https://www.libreoffice.org/download/ , or point at it "
                "with --soffice /path/to/soffice, or use --engine python."
            )
        logger.info("LibreOffice not found; using the pure-Python engine")

    return classes["python"]()


def available_engines(soffice_path: str | Path | None = None) -> list[str]:
    """List the engines usable on this machine, best first."""
    classes = _engine_classes()
    names: list[str] = []
    if classes["libreoffice"](executable=soffice_path).is_available():
        names.append("libreoffice")
    names.append("python")
    return names


def __getattr__(name: str) -> Any:
    """Expose the engine classes without importing them at module load."""
    if name == "LibreOfficeEngine":
        from .libreoffice_engine import LibreOfficeEngine

        return LibreOfficeEngine
    if name == "PythonEngine":
        from .python_engine import PythonEngine

        return PythonEngine
    raise AttributeError("module {0!r} has no attribute {1!r}".format(__name__, name))
