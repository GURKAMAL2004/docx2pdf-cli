"""Orchestration: turn CLI arguments into converted files.

:class:`Converter` owns the whole pipeline -- resolve inputs, pick an engine,
convert each document, apply post-processing, and collect a summary -- so that
both the CLI and library callers get identical behaviour.

Batch runs never abort on the first failure: every document is attempted, and
the caller decides what to do with the summary.
"""

from __future__ import annotations

import logging
import os
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Sequence

from .engines import EngineResult, select_engine
from .models import DocumentMetadata
from .utils import (
    ConversionError,
    InputError,
    apply_orientation,
    build_jobs,
    describe_size,
    get_page_size,
    parse_length,
    parse_metadata,
    postprocess_pdf,
)
from .watermark import apply_watermark_to_pdf

__all__ = [
    "ConversionOptions",
    "ConversionResult",
    "ConversionSummary",
    "Converter",
    "convert",
]

logger = logging.getLogger("docx2pdf.converter")

#: Accepted ``--quality`` presets.
QUALITY_LEVELS = ("low", "medium", "high")


@dataclass
class ConversionOptions:
    """Fully validated conversion settings.

    Build one with :meth:`create`, which parses the raw CLI strings and raises
    :class:`~docx2pdf.utils.InputError` for anything malformed.
    """

    #: Resolved page size in points, or ``None`` to use the document's own.
    page_size: tuple[float, float] | None = None
    #: The raw ``--page-size`` value, kept for engine warnings.
    page_size_name: str | None = None
    #: Uniform margin in points, or ``None`` to use the document's own.
    margin: float | None = None
    #: The raw ``--margin`` value, kept for engine warnings.
    margin_raw: str | None = None
    orientation: str | None = None
    metadata: DocumentMetadata | None = None
    encrypt: bool = False
    password: str | None = None
    watermark: str | None = None
    quality: str = "high"
    recursive: bool = False
    engine: str = "auto"
    soffice: str | None = None
    timeout: int = 120

    @classmethod
    def create(
        cls,
        page_size: str | None = None,
        margin: str | None = None,
        orientation: str | None = None,
        metadata: str | None = None,
        encrypt: bool = False,
        password: str | None = None,
        watermark: str | None = None,
        quality: str = "high",
        recursive: bool = False,
        engine: str = "auto",
        soffice: str | None = None,
        timeout: int = 120,
    ) -> "ConversionOptions":
        """Parse and validate raw option strings.

        :raises InputError: for malformed lengths, unknown page sizes, an
            unknown quality preset, or an inconsistent encryption request.
        """
        quality_key = (quality or "high").strip().lower()
        if quality_key not in QUALITY_LEVELS:
            raise InputError(
                "--quality must be one of {0}, got {1!r}".format(
                    ", ".join(QUALITY_LEVELS), quality
                )
            )

        if encrypt and not password:
            raise InputError("--encrypt requires --password")
        if password and not encrypt:
            raise InputError("--password was given without --encrypt")

        resolved_orientation: str | None = None
        if orientation:
            resolved_orientation = orientation.strip().lower()
            if resolved_orientation not in ("portrait", "landscape"):
                raise InputError(
                    "--orientation must be 'portrait' or 'landscape', got {0!r}".format(orientation)
                )

        resolved_size: tuple[float, float] | None = None
        if page_size:
            resolved_size = get_page_size(page_size)
            if resolved_orientation:
                resolved_size = apply_orientation(resolved_size, resolved_orientation)

        resolved_margin: float | None = None
        if margin is not None:
            resolved_margin = parse_length(margin)

        if timeout is not None and int(timeout) <= 0:
            raise InputError("--timeout must be a positive number of seconds")

        return cls(
            page_size=resolved_size,
            page_size_name=page_size,
            margin=resolved_margin,
            margin_raw=margin,
            orientation=resolved_orientation,
            metadata=parse_metadata(metadata),
            encrypt=bool(encrypt),
            password=password,
            watermark=watermark or None,
            quality=quality_key,
            recursive=bool(recursive),
            engine=(engine or "auto").strip().lower(),
            soffice=soffice,
            timeout=int(timeout or 120),
        )


@dataclass
class ConversionResult:
    """The outcome of converting a single document."""

    source: Path
    target: Path | None = None
    success: bool = False
    engine: str = ""
    error: str | None = None
    warnings: list[str] = field(default_factory=list)
    #: Wall-clock conversion time in seconds.
    duration: float = 0.0

    @property
    def size(self) -> int:
        """Size of the produced PDF in bytes, or 0 when it does not exist."""
        if self.target is None or not self.target.exists():
            return 0
        return self.target.stat().st_size


@dataclass
class ConversionSummary:
    """Aggregated results of a whole run."""

    results: list[ConversionResult] = field(default_factory=list)
    engine: str = ""

    @property
    def total(self) -> int:
        """Number of documents attempted."""
        return len(self.results)

    @property
    def succeeded(self) -> list[ConversionResult]:
        """Results that produced a PDF."""
        return [result for result in self.results if result.success]

    @property
    def failed(self) -> list[ConversionResult]:
        """Results that did not produce a PDF."""
        return [result for result in self.results if not result.success]

    @property
    def warnings(self) -> list[str]:
        """Every distinct warning raised across the run."""
        seen: list[str] = []
        for result in self.results:
            for warning in result.warnings:
                if warning not in seen:
                    seen.append(warning)
        return seen

    @property
    def exit_code(self) -> int:
        """``0`` when everything converted, ``1`` otherwise."""
        return 1 if self.failed else 0

    @property
    def duration(self) -> float:
        """Total conversion time across all documents."""
        return sum(result.duration for result in self.results)


class Converter:
    """Convert documents according to a :class:`ConversionOptions`."""

    def __init__(self, options: ConversionOptions | None = None) -> None:
        self.options = options or ConversionOptions()
        self._engine = None

    @property
    def engine(self):
        """The selected engine, resolved on first use."""
        if self._engine is None:
            self._engine = select_engine(
                self.options.engine,
                soffice_path=self.options.soffice,
                timeout=self.options.timeout,
            )
            logger.debug("Using engine: %s", self._engine.describe())
        return self._engine

    # -- single document ---------------------------------------------------
    def convert_file(self, source: Path, target: Path) -> ConversionResult:
        """Convert one ``.docx`` to one PDF.

        Never raises for per-document problems: failures are reported on the
        returned :class:`ConversionResult` so batch runs can continue.
        """
        source = Path(source)
        target = Path(target)
        result = ConversionResult(source=source, target=target, engine=self.engine.name)
        started = time.perf_counter()

        try:
            self._check_writable(target)
            engine_result = self.engine.convert(source, target, self.options)
            result.warnings.extend(engine_result.warnings)
            self._postprocess(target, engine_result)
            result.success = True
            logger.info("Converted %s -> %s (%s)", source.name, target, describe_size(result.size))
        except ConversionError as exc:
            result.error = str(exc)
            self._cleanup_partial(target)
            logger.error("Failed to convert %s: %s", source.name, exc)
        except (OSError, PermissionError) as exc:
            result.error = "{0}: {1}".format(type(exc).__name__, exc)
            self._cleanup_partial(target)
            logger.error("Failed to convert %s: %s", source.name, exc)
        except Exception as exc:  # noqa: BLE001 - a bug must not abort a batch
            result.error = "unexpected {0}: {1}".format(type(exc).__name__, exc)
            self._cleanup_partial(target)
            logger.exception("Unexpected error converting %s", source.name)
        finally:
            result.duration = time.perf_counter() - started

        for warning in result.warnings:
            logger.warning("%s: %s", source.name, warning)
        return result

    def _postprocess(self, target: Path, engine_result: EngineResult) -> None:
        """Apply whatever the engine could not do itself."""
        if self.options.watermark and not engine_result.watermark_applied:
            logger.debug("Applying watermark to %s", target.name)
            apply_watermark_to_pdf(target, self.options.watermark)

        needs_metadata = bool(self.options.metadata) and not engine_result.metadata_applied
        needs_encryption = bool(self.options.encrypt and self.options.password)
        if needs_metadata or needs_encryption:
            logger.debug(
                "Post-processing %s (metadata=%s, encrypt=%s)",
                target.name,
                needs_metadata,
                needs_encryption,
            )
            postprocess_pdf(
                target,
                metadata=self.options.metadata if needs_metadata else None,
                password=self.options.password if needs_encryption else None,
            )

    @staticmethod
    def _check_writable(target: Path) -> None:
        """Fail early with a clear message when the target cannot be written."""
        parent = target.parent
        try:
            parent.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise ConversionError(
                "cannot create output directory {0}: {1}".format(parent, exc)
            ) from exc
        if target.exists():
            if target.is_dir():
                raise ConversionError(
                    "output path {0} is an existing directory".format(target)
                )
            if not os.access(target, os.W_OK):
                raise ConversionError(
                    "cannot overwrite {0}: permission denied (is it open in a PDF viewer?)".format(
                        target
                    )
                )
        elif not os.access(parent, os.W_OK):
            raise ConversionError("cannot write to {0}: permission denied".format(parent))

    @staticmethod
    def _cleanup_partial(target: Path) -> None:
        """Remove a zero-byte or half-written PDF left behind by a failure."""
        try:
            if target.exists() and target.stat().st_size == 0:
                target.unlink()
        except OSError:  # pragma: no cover - best effort
            pass

    # -- batch -------------------------------------------------------------
    def run(
        self,
        inputs: Sequence[str | os.PathLike[str]],
        output: str | os.PathLike[str] | None = None,
    ) -> ConversionSummary:
        """Convert every ``.docx`` reachable from ``inputs``.

        :raises InputError: when the inputs cannot be resolved at all (missing
            file, or a single-file ``--output`` with several inputs).
        """
        jobs = build_jobs(inputs, output, self.options.recursive)
        summary = ConversionSummary(engine=self.engine.name)

        logger.info(
            "Converting %d document%s with the %s engine",
            len(jobs),
            "" if len(jobs) == 1 else "s",
            self.engine.describe(),
        )

        for index, (source, target) in enumerate(jobs, start=1):
            logger.debug("[%d/%d] %s -> %s", index, len(jobs), source, target)
            summary.results.append(self.convert_file(source, target))

        return summary


def convert(
    inputs: Sequence[str | os.PathLike[str]] | str | os.PathLike[str],
    output: str | os.PathLike[str] | None = None,
    **kwargs,
) -> ConversionSummary:
    """Convert documents in one call.

    >>> summary = convert("report.docx", "out/")          # doctest: +SKIP
    >>> summary.exit_code                                  # doctest: +SKIP
    0

    Keyword arguments are passed straight to :meth:`ConversionOptions.create`.
    """
    if isinstance(inputs, (str, os.PathLike)):
        inputs = [inputs]
    options = ConversionOptions.create(**kwargs)
    return Converter(options).run(inputs, output)
