"""High-fidelity conversion by driving a local LibreOffice in headless mode.

LibreOffice renders the document with its own Writer layout engine, so the
result matches Word far more closely than anything we could reimplement.  The
cost is that we are driving a large GUI application from the command line,
which brings a few practical hazards this module handles explicitly:

* A running desktop LibreOffice holds a lock on the default user profile, so we
  always hand it a private throwaway profile.
* ``--convert-to`` names its output after the input, so we convert into a
  temporary directory and move the result to the requested path.
* Some builds exit 0 while writing nothing, so success is verified by checking
  for the output file rather than trusting the exit code.
"""

from __future__ import annotations

import logging
import shutil
import subprocess
import tempfile
from functools import lru_cache
from pathlib import Path
from typing import TYPE_CHECKING

from . import ConversionEngine, EngineResult
from ..utils import ConversionError, find_libreoffice

if TYPE_CHECKING:  # pragma: no cover
    from ..converter import ConversionOptions

__all__ = ["LibreOfficeEngine"]

logger = logging.getLogger("docx2pdf.engines.libreoffice")

#: Base command flags; keeps LibreOffice quiet and non-interactive.
_BASE_FLAGS = (
    "--headless",
    "--invisible",
    "--norestore",
    "--nodefault",
    "--nolockcheck",
    "--nologo",
    "--nofirststartwizard",
)


class LibreOfficeEngine(ConversionEngine):
    """Convert ``.docx`` to PDF by shelling out to ``soffice``."""

    name = "libreoffice"

    def __init__(
        self,
        executable: str | Path | None = None,
        timeout: int = 120,
    ) -> None:
        """
        :param executable: explicit path to ``soffice``; auto-detected if omitted.
        :param timeout: seconds to wait for a single document before giving up.
        """
        self.executable = find_libreoffice(executable)
        self.timeout = max(5, int(timeout))

    def is_available(self) -> bool:
        """True when a LibreOffice executable was found."""
        return self.executable is not None

    def describe(self) -> str:
        """Return the engine name plus the detected version and path."""
        if not self.is_available():
            return "libreoffice (not installed)"
        version = _libreoffice_version(str(self.executable), self.timeout)
        suffix = " {0}".format(version) if version else ""
        return "libreoffice{0} ({1})".format(suffix, self.executable)

    # -- conversion --------------------------------------------------------
    def convert(
        self, source: Path, target: Path, options: "ConversionOptions"
    ) -> EngineResult:
        """Convert one document, returning what post-processing is still needed."""
        if not self.is_available():  # pragma: no cover - guarded by select_engine
            raise ConversionError("LibreOffice is not available")

        result = EngineResult(engine=self.name)
        self._warn_about_ignored_options(options, result)

        target.parent.mkdir(parents=True, exist_ok=True)

        with tempfile.TemporaryDirectory(prefix="docx2pdf-") as workspace:
            work_dir = Path(workspace)
            out_dir = work_dir / "out"
            out_dir.mkdir()
            profile_dir = work_dir / "profile"
            profile_dir.mkdir()

            command = [
                str(self.executable),
                *_BASE_FLAGS,
                "-env:UserInstallation={0}".format(profile_dir.as_uri()),
                "--convert-to",
                self._filter_string(options),
                "--outdir",
                str(out_dir),
                str(source),
            ]
            logger.debug("Running: %s", " ".join(command))

            try:
                completed = subprocess.run(  # noqa: S603 - command is fully constructed here
                    command,
                    capture_output=True,
                    text=True,
                    errors="replace",
                    timeout=self.timeout,
                    check=False,
                )
            except subprocess.TimeoutExpired as exc:
                raise ConversionError(
                    "LibreOffice timed out after {0}s converting {1}. Increase the limit "
                    "with --timeout, or use --engine python.".format(self.timeout, source.name)
                ) from exc
            except OSError as exc:
                raise ConversionError(
                    "could not run LibreOffice at {0}: {1}".format(self.executable, exc)
                ) from exc

            stdout = (completed.stdout or "").strip()
            stderr = (completed.stderr or "").strip()
            if stdout:
                logger.debug("soffice stdout: %s", stdout)
            if stderr:
                logger.debug("soffice stderr: %s", stderr)

            produced = self._find_output(out_dir, source)
            if produced is None:
                detail = stderr or stdout or "no output file was produced"
                raise ConversionError(
                    "LibreOffice failed to convert {0} (exit code {1}): {2}".format(
                        source.name, completed.returncode, detail
                    )
                )

            if completed.returncode != 0:
                logger.warning(
                    "LibreOffice exited with code %d but produced output; continuing",
                    completed.returncode,
                )

            shutil.move(str(produced), str(target))

        logger.debug("LibreOffice wrote %s", target)
        return result

    @staticmethod
    def _filter_string(options: "ConversionOptions") -> str:
        """Build the ``--convert-to`` filter, including export options.

        LibreOffice accepts a JSON-ish filter argument; only the widely
        supported image-compression knobs are used so that older builds do not
        reject the command outright.
        """
        quality = (getattr(options, "quality", "high") or "high").lower()
        if quality == "high":
            return "pdf:writer_pdf_Export"
        # Reduce embedded image resolution for the lower quality presets.
        settings = {
            "medium": ("true", "150", "80"),
            "low": ("true", "96", "50"),
        }.get(quality)
        if settings is None:  # pragma: no cover - quality is validated by the CLI
            return "pdf:writer_pdf_Export"
        reduce_flag, dpi, jpeg_quality = settings
        filter_data = (
            '{{"ReduceImageResolution":{{"type":"boolean","value":"{0}"}},'
            '"MaxImageResolution":{{"type":"long","value":"{1}"}},'
            '"UseLosslessCompression":{{"type":"boolean","value":"false"}},'
            '"Quality":{{"type":"long","value":"{2}"}}}}'
        ).format(reduce_flag, dpi, jpeg_quality)
        return "pdf:writer_pdf_Export:" + filter_data

    @staticmethod
    def _find_output(out_dir: Path, source: Path) -> Path | None:
        """Locate the PDF LibreOffice produced, whatever it decided to call it."""
        expected = out_dir / (source.stem + ".pdf")
        if expected.is_file() and expected.stat().st_size > 0:
            return expected
        for candidate in sorted(out_dir.glob("*.pdf")):
            if candidate.is_file() and candidate.stat().st_size > 0:
                return candidate
        return None

    @staticmethod
    def _warn_about_ignored_options(
        options: "ConversionOptions", result: EngineResult
    ) -> None:
        """Note the CLI options LibreOffice cannot honour.

        Page geometry comes from the document itself; overriding it would mean
        rewriting the ``.docx`` before conversion, which we deliberately avoid.
        """
        ignored: list[str] = []
        if getattr(options, "page_size_name", None):
            ignored.append("--page-size")
        if getattr(options, "margin_raw", None):
            ignored.append("--margin")
        if getattr(options, "orientation", None):
            ignored.append("--orientation")
        if ignored:
            result.warnings.append(
                "{0} {1} ignored by the LibreOffice engine, which uses the page setup "
                "stored in the document; pass --engine python to apply {2}".format(
                    ", ".join(ignored),
                    "is" if len(ignored) == 1 else "are",
                    "it" if len(ignored) == 1 else "them",
                )
            )


@lru_cache(maxsize=4)
def _libreoffice_version(executable: str, timeout: int) -> str:
    """Return the ``soffice --version`` string, or ``""`` if it cannot be read."""
    try:
        completed = subprocess.run(  # noqa: S603
            [executable, "--version"],
            capture_output=True,
            text=True,
            errors="replace",
            timeout=min(30, timeout),
            check=False,
        )
    except (OSError, subprocess.SubprocessError):  # pragma: no cover
        return ""
    output = (completed.stdout or completed.stderr or "").strip().splitlines()
    return output[0].strip() if output else ""
