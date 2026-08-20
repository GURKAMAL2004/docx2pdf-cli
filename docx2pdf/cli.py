"""The ``docx2pdf`` command line interface.

Exit codes
----------
``0``
    Every document converted.
``1``
    At least one document failed, or the arguments could not be honoured.
``2``
    Usage error (``click``'s own code for bad flags).
"""

from __future__ import annotations

import logging
import sys
from pathlib import Path

import click

from . import __version__
from .converter import QUALITY_LEVELS, ConversionOptions, ConversionSummary, Converter
from .engines import ENGINE_NAMES, available_engines
from .utils import ConversionError, InputError, describe_size, setup_logging

__all__ = ["cli", "main"]

logger = logging.getLogger("docx2pdf.cli")

_EPILOG = """\
\b
Examples:
  docx2pdf report.docx
  docx2pdf report.docx -o final.pdf
  docx2pdf a.docx b.docx -o ./pdfs/
  docx2pdf ./documents/ -r --output ./pdfs/
  docx2pdf report.docx --encrypt --password "secret123"
  docx2pdf report.docx --page-size A4 --margin 2cm --orientation landscape
  docx2pdf report.docx --watermark CONFIDENTIAL --quality medium

\b
Page setup:
  --page-size, --margin and --orientation default to whatever the document
  itself specifies. They are only honoured by the pure-Python engine; the
  LibreOffice engine always uses the document's own page setup.
"""


@click.command(
    name="docx2pdf",
    context_settings={"help_option_names": ["-h", "--help"], "max_content_width": 100},
    epilog=_EPILOG,
)
@click.argument("inputs", nargs=-1, required=True, metavar="INPUT...")
@click.option(
    "-o",
    "--output",
    type=click.Path(path_type=Path),
    default=None,
    help="Output PDF file or directory. Defaults to alongside each input. "
    "Must be a directory when converting more than one document.",
)
@click.option(
    "-r",
    "--recursive",
    is_flag=True,
    default=False,
    help="Search directories recursively for .docx files.",
)
@click.option(
    "--page-size",
    default=None,
    metavar="SIZE",
    help="Page size: A4, Letter, Legal, A3, A5, Tabloid, ... or a WxH pair "
    "like '210mmx297mm'. Default: as stored in the document.",
)
@click.option(
    "--margin",
    default=None,
    metavar="LENGTH",
    help="Margin for all four sides, e.g. 2cm, 1in, 72pt. "
    "Default: as stored in the document.",
)
@click.option(
    "--orientation",
    type=click.Choice(["portrait", "landscape"], case_sensitive=False),
    default=None,
    help="Page orientation. Default: as stored in the document.",
)
@click.option(
    "--metadata",
    default=None,
    metavar="JSON|FILE",
    help='PDF metadata as a JSON object or a path to a .json file, e.g. '
    '\'{"title": "Report", "author": "Ada"}\'.',
)
@click.option("--encrypt", is_flag=True, default=False, help="Password-protect the output PDF.")
@click.option(
    "--password",
    default=None,
    metavar="TEXT",
    help="Password for --encrypt. Prompted for interactively if omitted.",
)
@click.option(
    "--watermark",
    default=None,
    metavar="TEXT",
    help="Draw TEXT diagonally across every page.",
)
@click.option(
    "--quality",
    type=click.Choice(list(QUALITY_LEVELS), case_sensitive=False),
    default="high",
    show_default=True,
    help="Compression applied to embedded images.",
)
@click.option(
    "--engine",
    type=click.Choice(list(ENGINE_NAMES), case_sensitive=False),
    default="auto",
    show_default=True,
    help="Conversion engine. 'auto' uses LibreOffice when it is installed.",
)
@click.option(
    "--soffice",
    type=click.Path(path_type=Path),
    default=None,
    metavar="PATH",
    help="Path to the LibreOffice executable, if it is not on PATH.",
)
@click.option(
    "--timeout",
    type=int,
    default=120,
    show_default=True,
    metavar="SECONDS",
    help="How long to let LibreOffice work on a single document.",
)
@click.option("-v", "--verbose", is_flag=True, default=False, help="Print debug information.")
@click.option("-q", "--quiet", is_flag=True, default=False, help="Only print warnings and errors.")
@click.version_option(__version__, "-V", "--version", prog_name="docx2pdf")
def cli(
    inputs: tuple[str, ...],
    output: Path | None,
    recursive: bool,
    page_size: str | None,
    margin: str | None,
    orientation: str | None,
    metadata: str | None,
    encrypt: bool,
    password: str | None,
    watermark: str | None,
    quality: str,
    engine: str,
    soffice: Path | None,
    timeout: int,
    verbose: bool,
    quiet: bool,
) -> None:
    """Convert Microsoft Word documents to PDF, entirely on this machine.

    INPUT may be any number of .docx files and/or directories.
    """
    setup_logging(verbose=verbose, quiet=quiet)

    if encrypt and not password:
        password = _prompt_for_password()

    try:
        options = ConversionOptions.create(
            page_size=page_size,
            margin=margin,
            orientation=orientation,
            metadata=metadata,
            encrypt=encrypt,
            password=password,
            watermark=watermark,
            quality=quality,
            recursive=recursive,
            engine=engine,
            soffice=str(soffice) if soffice else None,
            timeout=timeout,
        )
    except InputError as exc:
        raise click.ClickException(str(exc)) from exc

    converter = Converter(options)

    if verbose:
        logger.debug("docx2pdf-cli %s", __version__)
        logger.debug("Engines available here: %s", ", ".join(available_engines(options.soffice)))

    try:
        summary = converter.run(list(inputs), output)
    except InputError as exc:
        raise click.ClickException(str(exc)) from exc
    except ConversionError as exc:
        raise click.ClickException(str(exc)) from exc

    if not quiet:
        _print_summary(summary)

    raise SystemExit(summary.exit_code)


def _prompt_for_password() -> str:
    """Ask for the encryption password, rather than take it from the shell history."""
    if not sys.stdin.isatty():
        raise click.ClickException(
            "--encrypt requires --password when stdin is not a terminal"
        )
    try:
        return click.prompt("Password", hide_input=True, confirmation_prompt=True)
    except click.Abort:  # pragma: no cover - interactive only
        raise click.ClickException("--encrypt requires a password") from None


def _print_summary(summary: ConversionSummary) -> None:
    """Print a short, human-readable report of what happened."""
    if not summary.total:  # pragma: no cover - build_jobs raises first
        click.echo("Nothing to convert.")
        return

    for result in summary.results:
        if result.success and result.target is not None:
            click.echo(
                "  ok      {0} -> {1} ({2})".format(
                    result.source.name, result.target, describe_size(result.size)
                )
            )
        else:
            click.echo(
                "  FAILED  {0}: {1}".format(result.source.name, result.error or "unknown error"),
                err=True,
            )

    succeeded = len(summary.succeeded)
    click.echo(
        "\n{0}/{1} document{2} converted in {3:.1f}s using the {4} engine.".format(
            succeeded,
            summary.total,
            "" if summary.total == 1 else "s",
            summary.duration,
            summary.engine,
        )
    )

    if summary.warnings:
        click.echo(
            "\n{0} fidelity warning{1} (the PDF was still produced):".format(
                len(summary.warnings), "" if len(summary.warnings) == 1 else "s"
            ),
            err=True,
        )
        for warning in summary.warnings:
            click.echo("  - {0}".format(warning), err=True)
        if summary.engine == "python":
            click.echo(
                "  Install LibreOffice for higher-fidelity conversion.",
                err=True,
            )


def main() -> None:
    """Console-script entry point."""
    try:
        cli.main(standalone_mode=True)
    except click.ClickException as exc:  # pragma: no cover - click handles this itself
        exc.show()
        raise SystemExit(1) from exc


if __name__ == "__main__":  # pragma: no cover
    main()
