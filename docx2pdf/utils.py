"""Shared helpers: path resolution, unit parsing, LibreOffice discovery,
metadata handling, image optimisation and PDF post-processing.

Everything here is deliberately free of ``reportlab``/``python-docx`` imports at
module scope so that the CLI can use it without paying for the heavy engine
imports.
"""

from __future__ import annotations

import io
import json
import logging
import os
import platform
import re
import shutil
import sys
from pathlib import Path
from typing import Iterator, Sequence

from .models import DocumentMetadata

__all__ = [
    "MM_TO_PT",
    "INCH_TO_PT",
    "EMU_PER_PT",
    "PAGE_SIZES",
    "ConversionError",
    "InputError",
    "setup_logging",
    "parse_length",
    "get_page_size",
    "apply_orientation",
    "find_libreoffice",
    "libreoffice_available",
    "iter_docx_files",
    "build_jobs",
    "parse_metadata",
    "format_number",
    "compress_image",
    "postprocess_pdf",
    "is_docx",
    "twips_to_points",
    "emu_to_points",
]

logger = logging.getLogger("docx2pdf")

MM_TO_PT = 72.0 / 25.4
INCH_TO_PT = 72.0
#: English Metric Units per point (914400 EMU per inch / 72 pt per inch).
EMU_PER_PT = 12700.0
#: Word stores most lengths in twentieths of a point.
TWIPS_PER_PT = 20.0


def _mm(width_mm: float, height_mm: float) -> tuple[float, float]:
    """Convert a millimetre page size to points."""
    return (width_mm * MM_TO_PT, height_mm * MM_TO_PT)


#: Known page sizes in points, keyed by lowercase name.
PAGE_SIZES: dict[str, tuple[float, float]] = {
    "a0": _mm(841, 1189),
    "a1": _mm(594, 841),
    "a2": _mm(420, 594),
    "a3": _mm(297, 420),
    "a4": _mm(210, 297),
    "a5": _mm(148, 210),
    "a6": _mm(105, 148),
    "b4": _mm(250, 353),
    "b5": _mm(176, 250),
    "letter": (612.0, 792.0),
    "legal": (612.0, 1008.0),
    "tabloid": (792.0, 1224.0),
    "ledger": (792.0, 1224.0),
    "executive": (522.0, 756.0),
    "statement": (396.0, 612.0),
    "folio": (612.0, 936.0),
}


class ConversionError(RuntimeError):
    """Raised when a document cannot be converted."""


class InputError(ValueError):
    """Raised for user-supplied arguments that cannot be honoured."""


# --------------------------------------------------------------------------
# Logging
# --------------------------------------------------------------------------
def setup_logging(verbose: bool = False, quiet: bool = False) -> logging.Logger:
    """Configure the ``docx2pdf`` logger to write to stderr.

    :param verbose: emit ``DEBUG`` records instead of ``INFO``.
    :param quiet: emit only ``WARNING`` and above.
    :returns: the configured package logger.
    """
    level = logging.DEBUG if verbose else (logging.WARNING if quiet else logging.INFO)
    root = logging.getLogger("docx2pdf")
    root.setLevel(level)
    # Replace our own handler on repeated calls so tests can reconfigure freely.
    for handler in list(root.handlers):
        root.removeHandler(handler)
    handler = logging.StreamHandler(stream=sys.stderr)
    handler.setLevel(level)
    fmt = "%(levelname)s: %(message)s" if not verbose else "%(levelname)s [%(name)s] %(message)s"
    handler.setFormatter(logging.Formatter(fmt))
    root.addHandler(handler)
    root.propagate = False
    return root


# --------------------------------------------------------------------------
# Units and page geometry
# --------------------------------------------------------------------------
_LENGTH_RE = re.compile(r"^\s*([+-]?\d*\.?\d+)\s*([a-z\"']*)\s*$", re.IGNORECASE)

_LENGTH_UNITS: dict[str, float] = {
    "": 1.0,  # bare numbers are points
    "pt": 1.0,
    "px": 0.75,  # CSS reference pixel at 96 dpi
    "mm": MM_TO_PT,
    "cm": MM_TO_PT * 10.0,
    "m": MM_TO_PT * 1000.0,
    "in": INCH_TO_PT,
    '"': INCH_TO_PT,
    "inch": INCH_TO_PT,
    "pc": 12.0,  # pica
}


def parse_length(value: str | float | int) -> float:
    """Parse a CSS-ish length such as ``2cm``, ``1in``, ``72pt`` or ``36``.

    Bare numbers are interpreted as points.

    :raises InputError: if the string cannot be parsed or is negative.
    """
    if isinstance(value, (int, float)):
        length = float(value)
        if length < 0:
            raise InputError("length must not be negative: {0}".format(value))
        return length

    match = _LENGTH_RE.match(str(value))
    if not match:
        raise InputError(
            "cannot parse length {0!r}; use forms like '2cm', '1in', '72pt' or '18'".format(value)
        )
    number, unit = match.groups()
    unit = unit.lower()
    if unit not in _LENGTH_UNITS:
        raise InputError(
            "unknown length unit {0!r}; supported units: {1}".format(
                unit, ", ".join(sorted(u for u in _LENGTH_UNITS if u))
            )
        )
    points = float(number) * _LENGTH_UNITS[unit]
    if points < 0:
        raise InputError("length must not be negative: {0}".format(value))
    return points


def get_page_size(name: str) -> tuple[float, float]:
    """Look up a named page size, returning ``(width, height)`` in points.

    Also accepts an explicit ``<width>x<height>`` form, e.g. ``200mm x 300mm``.

    :raises InputError: for unknown names.
    """
    key = str(name).strip().lower().replace(" ", "")
    if key in PAGE_SIZES:
        return PAGE_SIZES[key]
    if "x" in key:
        left, _, right = key.partition("x")
        try:
            return (parse_length(left), parse_length(right))
        except InputError:
            pass
    raise InputError(
        "unknown page size {0!r}; choose one of {1} or a WxH pair like '210mmx297mm'".format(
            name, ", ".join(sorted(PAGE_SIZES))
        )
    )


def apply_orientation(size: tuple[float, float], orientation: str) -> tuple[float, float]:
    """Swap width/height as needed so ``size`` matches ``orientation``."""
    width, height = size
    orientation = (orientation or "portrait").strip().lower()
    if orientation == "landscape":
        return (max(width, height), min(width, height))
    if orientation == "portrait":
        return (min(width, height), max(width, height))
    raise InputError("orientation must be 'portrait' or 'landscape', got {0!r}".format(orientation))


def twips_to_points(twips: float | int | None) -> float | None:
    """Convert Word twips to points, passing ``None`` through."""
    if twips is None:
        return None
    return float(twips) / TWIPS_PER_PT


def emu_to_points(emu: float | int | None) -> float | None:
    """Convert English Metric Units to points, passing ``None`` through."""
    if emu is None:
        return None
    return float(emu) / EMU_PER_PT


# --------------------------------------------------------------------------
# LibreOffice discovery
# --------------------------------------------------------------------------
#: Well-known install locations checked when ``soffice`` is not on PATH.
_LIBREOFFICE_FALLBACK_PATHS: dict[str, tuple[str, ...]] = {
    "Windows": (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        r"C:\Program Files\LibreOffice 5\program\soffice.exe",
    ),
    "Darwin": (
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
    ),
    "Linux": (
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
        "/opt/libreoffice/program/soffice",
        "/snap/bin/libreoffice",
        "/usr/bin/libreoffice",
    ),
}


def find_libreoffice(explicit_path: str | os.PathLike[str] | None = None) -> Path | None:
    """Locate a LibreOffice executable.

    Resolution order: an explicit path, the ``DOCX2PDF_SOFFICE`` environment
    variable, ``PATH``, then platform-specific default install locations.

    :returns: the executable path, or ``None`` when LibreOffice is unavailable.
    """
    candidates: list[str] = []
    if explicit_path:
        candidates.append(str(explicit_path))
    env_path = os.environ.get("DOCX2PDF_SOFFICE")
    if env_path:
        candidates.append(env_path)

    for candidate in candidates:
        path = Path(candidate)
        if path.is_file() and os.access(path, os.X_OK):
            logger.debug("Using LibreOffice from explicit path: %s", path)
            return path
        found = shutil.which(candidate)
        if found:
            return Path(found)
        logger.warning("Configured LibreOffice path is not usable: %s", candidate)

    for name in ("soffice", "libreoffice", "soffice.bin"):
        found = shutil.which(name)
        if found:
            logger.debug("Found LibreOffice on PATH: %s", found)
            return Path(found)

    for candidate in _LIBREOFFICE_FALLBACK_PATHS.get(platform.system(), ()):  # pragma: no branch
        path = Path(candidate)
        if path.is_file():
            logger.debug("Found LibreOffice at well-known location: %s", path)
            return path
    return None


def libreoffice_available(explicit_path: str | os.PathLike[str] | None = None) -> bool:
    """True when a LibreOffice executable can be found."""
    return find_libreoffice(explicit_path) is not None


# --------------------------------------------------------------------------
# Input discovery and output path resolution
# --------------------------------------------------------------------------
def is_docx(path: Path) -> bool:
    """True for ``.docx`` files that are not Word lock/owner files."""
    return path.suffix.lower() == ".docx" and not path.name.startswith("~$")


def iter_docx_files(directory: Path, recursive: bool = False) -> Iterator[Path]:
    """Yield ``.docx`` files inside ``directory``, sorted for stable output.

    :param recursive: descend into subdirectories when true.
    """
    pattern = "**/*.docx" if recursive else "*.docx"
    for path in sorted(directory.glob(pattern)):
        if path.is_file() and is_docx(path):
            yield path


def _looks_like_pdf_path(path: Path) -> bool:
    """True when ``path`` names a PDF file rather than a directory."""
    return path.suffix.lower() == ".pdf"


def build_jobs(
    inputs: Sequence[str | os.PathLike[str]],
    output: str | os.PathLike[str] | None = None,
    recursive: bool = False,
) -> list[tuple[Path, Path]]:
    """Expand CLI inputs into concrete ``(source_docx, target_pdf)`` pairs.

    Directory inputs contribute every ``.docx`` they contain (recursively when
    ``recursive`` is set) and their relative structure is preserved under the
    output directory.

    ``output`` is treated as a file only when it ends in ``.pdf``, is not an
    existing directory, and exactly one source file was found.  Otherwise it is
    treated as an output directory.

    :raises InputError: for missing inputs or a file target with several sources.
    """
    if not inputs:
        raise InputError("no input files given")

    # (source file, directory the relative output path is computed against)
    discovered: list[tuple[Path, Path]] = []
    saw_directory = False

    for raw in inputs:
        path = Path(raw).expanduser()
        if path.is_dir():
            saw_directory = True
            found = list(iter_docx_files(path, recursive))
            if not found:
                logger.warning(
                    "No .docx files found in %s%s", path, "" if recursive else " (try --recursive)"
                )
            discovered.extend((source, path) for source in found)
        elif path.is_file():
            if not is_docx(path):
                raise InputError("not a .docx file: {0}".format(path))
            discovered.append((path, path.parent))
        else:
            raise InputError("input not found: {0}".format(path))

    if not discovered:
        raise InputError("no .docx files found in the given input paths")

    out_path = Path(output).expanduser() if output is not None else None
    is_batch = len(discovered) > 1 or saw_directory

    if out_path is not None and _looks_like_pdf_path(out_path) and not out_path.is_dir():
        if is_batch:
            raise InputError(
                "--output points at a single PDF file ({0}) but {1} input document(s) were "
                "found; pass a directory instead".format(out_path, len(discovered))
            )
        return [(discovered[0][0], out_path)]

    jobs: list[tuple[Path, Path]] = []
    used: dict[Path, int] = {}
    for source, root in discovered:
        if out_path is None:
            target = source.with_suffix(".pdf")
        else:
            try:
                relative = source.relative_to(root)
            except ValueError:  # pragma: no cover - defensive
                relative = Path(source.name)
            target = (out_path / relative).with_suffix(".pdf")

        # Flattening several trees into one directory can collide; disambiguate.
        resolved = Path(os.path.normcase(str(target)))
        count = used.get(resolved, 0)
        used[resolved] = count + 1
        if count:
            target = target.with_name("{0}_{1}.pdf".format(target.stem, count + 1))
            logger.warning(
                "Output name collision for %s; writing to %s instead", source, target.name
            )
        jobs.append((source, target))
    return jobs


# --------------------------------------------------------------------------
# Metadata
# --------------------------------------------------------------------------
_METADATA_ALIASES = {
    "title": "title",
    "author": "author",
    "authors": "author",
    "creator": "creator",
    "producer": "creator",
    "subject": "subject",
    "description": "subject",
    "keywords": "keywords",
    "tags": "keywords",
}


def parse_metadata(value: str | os.PathLike[str] | None) -> DocumentMetadata | None:
    """Parse ``--metadata`` which may be a JSON string or a path to a JSON file.

    Keys are matched case-insensitively and a few common aliases are accepted
    (``tags`` for ``keywords``, ``description`` for ``subject``).  List values
    are joined with ``", "``.

    :returns: ``None`` when ``value`` is ``None``.
    :raises InputError: on unreadable files or malformed JSON.
    """
    if value is None:
        return None

    text = str(value)
    candidate = Path(text).expanduser()
    try:
        is_file = candidate.is_file()
    except OSError:  # e.g. a JSON string too long to be a legal path
        is_file = False
    if is_file:
        try:
            text = candidate.read_text(encoding="utf-8")
        except OSError as exc:
            raise InputError("cannot read metadata file {0}: {1}".format(candidate, exc)) from exc

    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        raise InputError(
            "--metadata must be valid JSON or a path to a JSON file ({0})".format(exc.msg)
        ) from exc

    if not isinstance(data, dict):
        raise InputError("--metadata JSON must be an object, got {0}".format(type(data).__name__))

    fields: dict[str, str] = {}
    for raw_key, raw_value in data.items():
        key = _METADATA_ALIASES.get(str(raw_key).strip().lower())
        if key is None:
            logger.warning("Ignoring unknown metadata key: %s", raw_key)
            continue
        if isinstance(raw_value, (list, tuple)):
            fields[key] = ", ".join(str(item) for item in raw_value)
        elif raw_value is None:
            continue
        else:
            fields[key] = str(raw_value)
    return DocumentMetadata(**fields)


# --------------------------------------------------------------------------
# Number formatting for ordered lists
# --------------------------------------------------------------------------
_ROMAN_TABLE = (
    (1000, "m"), (900, "cm"), (500, "d"), (400, "cd"),
    (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
    (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i"),
)


def _to_roman(value: int) -> str:
    """Render ``value`` as a lowercase Roman numeral."""
    if value <= 0:
        return str(value)
    parts: list[str] = []
    remaining = value
    for amount, numeral in _ROMAN_TABLE:
        while remaining >= amount:
            parts.append(numeral)
            remaining -= amount
    return "".join(parts)


def _to_letter(value: int) -> str:
    """Render ``value`` as a spreadsheet-style lowercase letter (a, b ... aa)."""
    if value <= 0:
        return str(value)
    letters: list[str] = []
    remaining = value
    while remaining > 0:
        remaining, offset = divmod(remaining - 1, 26)
        letters.append(chr(ord("a") + offset))
    return "".join(reversed(letters))


def format_number(value: int, number_format: str) -> str:
    """Format a list counter using a Word ``w:numFmt`` name.

    Unknown formats fall back to decimal, which keeps lists readable rather
    than failing the conversion.
    """
    fmt = (number_format or "decimal").strip().lower()
    if fmt in ("decimal", "ordinal", "none", ""):
        return str(value)
    if fmt == "decimalzero":
        return "{0:02d}".format(value)
    if fmt == "lowerletter":
        return _to_letter(value)
    if fmt == "upperletter":
        return _to_letter(value).upper()
    if fmt == "lowerroman":
        return _to_roman(value)
    if fmt == "upperroman":
        return _to_roman(value).upper()
    if fmt == "ordinaltext":
        return str(value)
    return str(value)


# --------------------------------------------------------------------------
# Image handling
# --------------------------------------------------------------------------
#: JPEG quality and maximum pixel density (px per point) per quality preset.
_QUALITY_PRESETS: dict[str, tuple[int, float]] = {
    "low": (45, 1.0),  # ~72 dpi
    "medium": (75, 2.0),  # ~144 dpi
    "high": (95, 4.2),  # ~300 dpi
}


def compress_image(
    data: bytes,
    quality: str = "high",
    target_width_pt: float | None = None,
    target_height_pt: float | None = None,
) -> bytes:
    """Re-encode an image to match a ``--quality`` preset.

    ``high`` leaves the original bytes untouched (only downsampling absurdly
    oversized images); ``medium`` and ``low`` recompress to JPEG and cap the
    pixel dimensions relative to the size the image occupies on the page.

    Any failure returns the original bytes -- a slightly large image is much
    better than a failed conversion.
    """
    level = (quality or "high").strip().lower()
    preset = _QUALITY_PRESETS.get(level)
    if preset is None or not data:
        return data
    jpeg_quality, px_per_pt = preset
    needs_resize = False

    try:
        from PIL import Image
    except ImportError:  # pragma: no cover - Pillow is a hard dependency
        logger.debug("Pillow unavailable; skipping image optimisation")
        return data

    try:
        with Image.open(io.BytesIO(data)) as image:
            image.load()
            original_format = (image.format or "").upper()
            width, height = image.size
            if not width or not height:
                return data

            max_width = int(target_width_pt * px_per_pt) if target_width_pt else width
            max_height = int(target_height_pt * px_per_pt) if target_height_pt else height
            max_width = max(1, min(width, max_width))
            max_height = max(1, min(height, max_height))

            needs_resize = width > max_width or height > max_height
            has_alpha = image.mode in ("RGBA", "LA", "PA") or "transparency" in image.info
            # Keep lossless originals when the user asked for high quality.
            if level == "high" and not needs_resize:
                return data

            work = image
            if needs_resize:
                work = image.copy()
                work.thumbnail((max_width, max_height), Image.Resampling.LANCZOS)

            buffer = io.BytesIO()
            if has_alpha or (level == "high" and original_format == "PNG"):
                # Transparency cannot survive a JPEG round-trip.
                if work.mode not in ("RGBA", "P", "L", "LA"):
                    work = work.convert("RGBA")
                work.save(buffer, format="PNG", optimize=True)
            else:
                if work.mode != "RGB":
                    work = work.convert("RGB")
                work.save(buffer, format="JPEG", quality=jpeg_quality, optimize=True)
            optimised = buffer.getvalue()
    except Exception as exc:  # noqa: BLE001 - never fail a conversion over an image
        logger.debug("Image optimisation skipped (%s)", exc)
        return data

    if optimised and len(optimised) < len(data):
        logger.debug(
            "Optimised image: %d -> %d bytes (quality=%s)", len(data), len(optimised), quality
        )
        return optimised
    return data if not needs_resize else optimised


# --------------------------------------------------------------------------
# PDF post-processing
# --------------------------------------------------------------------------
def postprocess_pdf(
    pdf_path: Path,
    metadata: DocumentMetadata | None = None,
    password: str | None = None,
    owner_password: str | None = None,
) -> None:
    """Apply metadata and/or password protection to an existing PDF in place.

    The file is rewritten only when there is something to change.

    :raises ConversionError: if ``pypdf`` is missing or the PDF cannot be read.
    """
    fields = metadata.as_dict() if metadata else {}
    if not fields and not password:
        return

    try:
        from pypdf import PdfReader, PdfWriter
    except ImportError as exc:  # pragma: no cover - pypdf is a hard dependency
        raise ConversionError(
            "pypdf is required for --metadata/--encrypt support; install it with "
            "'pip install pypdf'"
        ) from exc

    try:
        reader = PdfReader(str(pdf_path))
        try:
            # Cloning keeps the outline/bookmarks the renderer produced.
            writer = PdfWriter(clone_from=reader)
        except TypeError:  # pragma: no cover - very old pypdf
            writer = PdfWriter()
            for page in reader.pages:
                writer.add_page(page)

        existing = dict(reader.metadata or {})
        info = {key: value for key, value in existing.items() if isinstance(key, str)}
        for key, value in fields.items():
            info["/" + key.capitalize()] = value
        info.setdefault("/Producer", "docx2pdf-cli")
        writer.add_metadata(info)

        if password:
            # AES-256 is the strong choice but needs the optional `cryptography`
            # package.  Where that is missing, fall back to RC4-128, which pypdf
            # implements natively -- weaker, but better than refusing to encrypt.
            try:
                writer.encrypt(
                    user_password=password,
                    owner_password=owner_password or password,
                    algorithm="AES-256",
                )
            except Exception as exc:  # noqa: BLE001 - pypdf raises DependencyError here
                logger.warning(
                    "AES-256 encryption unavailable (%s); falling back to RC4-128. "
                    "Install 'pypdf[crypto]' for stronger encryption.",
                    exc,
                )
                writer.encrypt(
                    user_password=password,
                    owner_password=owner_password or password,
                    algorithm="RC4-128",
                )

        temp_path = pdf_path.with_suffix(".pdf.tmp")
        with open(temp_path, "wb") as handle:
            writer.write(handle)
        os.replace(temp_path, pdf_path)
    except ConversionError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(
            "failed to post-process {0}: {1}".format(pdf_path.name, exc)
        ) from exc


def describe_size(num_bytes: int) -> str:
    """Format a byte count for human-readable log output."""
    size = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return "{0:.0f} {1}".format(size, unit) if unit == "B" else "{0:.1f} {1}".format(size, unit)
        size /= 1024
    return "{0:.1f} GB".format(size)  # pragma: no cover
