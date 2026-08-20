"""Tests for the ``docx2pdf`` command line interface.

These drive the command in-process with ``click``'s test runner;
``test_integration.py`` covers running it as a real subprocess.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from click.testing import CliRunner

from docx2pdf import __version__
from docx2pdf.cli import cli

from .conftest import pdf_page_size, pdf_pages, pdf_text


@pytest.fixture
def runner() -> CliRunner:
    """A click test runner."""
    return CliRunner()


def output_of(result) -> str:
    """All text a command produced, on either stream."""
    parts = [result.output or ""]
    try:
        parts.append(result.stderr or "")
    except (ValueError, AttributeError):  # pragma: no cover - older click
        pass
    return "\n".join(parts)


# --------------------------------------------------------------------------
# Argument parsing
# --------------------------------------------------------------------------
class TestArgumentParsing:
    def test_version(self, runner: CliRunner):
        result = runner.invoke(cli, ["--version"])
        assert result.exit_code == 0
        assert __version__ in result.output

    def test_help_lists_the_options(self, runner: CliRunner):
        result = runner.invoke(cli, ["--help"])
        assert result.exit_code == 0
        for option in (
            "--output",
            "--recursive",
            "--page-size",
            "--margin",
            "--orientation",
            "--metadata",
            "--encrypt",
            "--password",
            "--watermark",
            "--quality",
            "--verbose",
        ):
            assert option in result.output

    def test_no_arguments_is_a_usage_error(self, runner: CliRunner):
        result = runner.invoke(cli, [])
        assert result.exit_code == 2

    def test_invalid_quality_is_a_usage_error(self, runner: CliRunner, simple_docx: Path):
        result = runner.invoke(cli, [str(simple_docx), "--quality", "ultra"])
        assert result.exit_code == 2

    def test_invalid_orientation_is_a_usage_error(self, runner: CliRunner, simple_docx: Path):
        result = runner.invoke(cli, [str(simple_docx), "--orientation", "diagonal"])
        assert result.exit_code == 2

    def test_invalid_engine_is_a_usage_error(self, runner: CliRunner, simple_docx: Path):
        result = runner.invoke(cli, [str(simple_docx), "--engine", "magic"])
        assert result.exit_code == 2

    def test_unknown_page_size_exits_one(self, runner: CliRunner, simple_docx: Path):
        result = runner.invoke(cli, [str(simple_docx), "--page-size", "A99"])
        assert result.exit_code == 1
        assert "unknown page size" in output_of(result)

    def test_unparseable_margin_exits_one(self, runner: CliRunner, simple_docx: Path):
        result = runner.invoke(cli, [str(simple_docx), "--margin", "two inches"])
        assert result.exit_code == 1
        assert "cannot parse length" in output_of(result)

    def test_password_without_encrypt_exits_one(self, runner: CliRunner, simple_docx: Path):
        result = runner.invoke(cli, [str(simple_docx), "--password", "x"])
        assert result.exit_code == 1
        assert "--encrypt" in output_of(result)

    def test_encrypt_without_password_and_no_tty_exits_one(
        self, runner: CliRunner, simple_docx: Path
    ):
        result = runner.invoke(cli, [str(simple_docx), "--encrypt"])
        assert result.exit_code == 1
        assert "--password" in output_of(result)

    def test_malformed_metadata_exits_one(self, runner: CliRunner, simple_docx: Path):
        result = runner.invoke(cli, [str(simple_docx), "--metadata", "{oops"])
        assert result.exit_code == 1
        assert "JSON" in output_of(result)

    def test_missing_input_exits_one(self, runner: CliRunner, tmp_path: Path):
        result = runner.invoke(cli, [str(tmp_path / "nope.docx")])
        assert result.exit_code == 1
        assert "not found" in output_of(result)

    def test_non_docx_input_exits_one(self, runner: CliRunner, tmp_path: Path):
        other = tmp_path / "file.txt"
        other.write_text("hello", encoding="utf-8")
        result = runner.invoke(cli, [str(other)])
        assert result.exit_code == 1

    def test_single_output_pdf_with_two_inputs_exits_one(
        self, runner: CliRunner, docx_factory, tmp_path: Path
    ):
        first = docx_factory("simple", tmp_path / "a.docx")
        second = docx_factory("simple", tmp_path / "b.docx")
        result = runner.invoke(cli, [str(first), str(second), "-o", str(tmp_path / "one.pdf")])
        assert result.exit_code == 1
        assert "directory" in output_of(result)


# --------------------------------------------------------------------------
# Conversion through the CLI
# --------------------------------------------------------------------------
class TestConversion:
    def test_default_output_sits_next_to_the_input(
        self, runner: CliRunner, simple_docx: Path, no_libreoffice
    ):
        result = runner.invoke(cli, [str(simple_docx), "--engine", "python"])
        assert result.exit_code == 0
        assert simple_docx.with_suffix(".pdf").exists()

    def test_explicit_output_file(
        self, runner: CliRunner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        target = tmp_path / "named.pdf"
        result = runner.invoke(cli, [str(simple_docx), "-o", str(target), "--engine", "python"])
        assert result.exit_code == 0
        assert target.exists()
        assert "Quarterly Report" in pdf_text(target)

    def test_output_directory_is_created(
        self, runner: CliRunner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        out = tmp_path / "new" / "nested"
        result = runner.invoke(cli, [str(simple_docx), "-o", str(out), "--engine", "python"])
        assert result.exit_code == 0
        assert (out / "simple.pdf").exists()

    def test_multiple_inputs_into_a_directory(
        self, runner: CliRunner, docx_factory, tmp_path: Path, no_libreoffice
    ):
        first = docx_factory("simple", tmp_path / "a.docx")
        second = docx_factory("lists", tmp_path / "b.docx")
        out = tmp_path / "pdfs"

        result = runner.invoke(
            cli, [str(first), str(second), "-o", str(out), "--engine", "python"]
        )
        assert result.exit_code == 0
        assert (out / "a.pdf").exists()
        assert (out / "b.pdf").exists()

    def test_recursive_directory_conversion(
        self, runner: CliRunner, tree_of_docs: Path, tmp_path: Path, no_libreoffice
    ):
        out = tmp_path / "pdfs"
        result = runner.invoke(
            cli, [str(tree_of_docs), "-r", "--output", str(out), "--engine", "python"]
        )
        assert result.exit_code == 0
        assert (out / "top.pdf").exists()
        assert (out / "nested" / "inner.pdf").exists()
        assert (out / "nested" / "deeper" / "deep.pdf").exists()

    def test_non_recursive_skips_subdirectories(
        self, runner: CliRunner, tree_of_docs: Path, tmp_path: Path, no_libreoffice
    ):
        out = tmp_path / "pdfs"
        result = runner.invoke(
            cli, [str(tree_of_docs), "--output", str(out), "--engine", "python"]
        )
        assert result.exit_code == 0
        assert (out / "top.pdf").exists()
        assert not (out / "nested").exists()

    def test_batch_with_one_bad_file_exits_one_but_converts_the_rest(
        self, runner: CliRunner, docx_factory, corrupt_docx: Path, tmp_path: Path, no_libreoffice
    ):
        good = docx_factory("simple", tmp_path / "good.docx")
        out = tmp_path / "pdfs"

        result = runner.invoke(
            cli, [str(good), str(corrupt_docx), "-o", str(out), "--engine", "python"]
        )
        assert result.exit_code == 1
        assert (out / "good.pdf").exists()
        assert "FAILED" in output_of(result)

    def test_summary_is_printed(
        self, runner: CliRunner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        result = runner.invoke(
            cli, [str(simple_docx), "-o", str(tmp_path), "--engine", "python"]
        )
        assert "1/1 document converted" in result.output
        assert "python engine" in result.output

    def test_quiet_suppresses_the_summary(
        self, runner: CliRunner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        result = runner.invoke(
            cli, [str(simple_docx), "-o", str(tmp_path), "--engine", "python", "--quiet"]
        )
        assert result.exit_code == 0
        assert "converted in" not in result.output

    def test_verbose_prints_debug_information(
        self, runner: CliRunner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        result = runner.invoke(
            cli, [str(simple_docx), "-o", str(tmp_path), "--engine", "python", "--verbose"]
        )
        assert result.exit_code == 0
        assert "DEBUG" in output_of(result)


# --------------------------------------------------------------------------
# Options that change the output
# --------------------------------------------------------------------------
class TestOutputOptions:
    def convert(self, runner, docx: Path, target: Path, *extra: str):
        args = [str(docx), "-o", str(target), "--engine", "python", *extra]
        result = runner.invoke(cli, args)
        assert result.exit_code == 0, output_of(result)
        return target

    def test_page_size(self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice):
        target = self.convert(runner, simple_docx, tmp_path / "a5.pdf", "--page-size", "A5")
        width, height = pdf_page_size(target)
        assert (round(width), round(height)) == (420, 595)

    def test_orientation(self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice):
        target = self.convert(
            runner, simple_docx, tmp_path / "ls.pdf", "--orientation", "landscape"
        )
        width, height = pdf_page_size(target)
        assert width > height

    def test_page_size_and_orientation_together(
        self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        target = self.convert(
            runner,
            simple_docx,
            tmp_path / "a4l.pdf",
            "--page-size",
            "A4",
            "--orientation",
            "landscape",
        )
        width, height = pdf_page_size(target)
        assert (round(width), round(height)) == (842, 595)

    def test_margin(self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice):
        """A wider margin means less room for text, so more pages."""
        narrow = self.convert(runner, simple_docx, tmp_path / "narrow.pdf", "--margin", "1cm")
        wide = self.convert(runner, simple_docx, tmp_path / "wide.pdf", "--margin", "6cm")
        assert len(pdf_text(narrow)) > 0
        assert pdf_pages(wide) >= pdf_pages(narrow)

    def test_watermark(self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice):
        target = self.convert(
            runner, simple_docx, tmp_path / "wm.pdf", "--watermark", "CONFIDENTIAL"
        )
        assert "CONFIDENTIAL" in pdf_text(target)

    def test_metadata_from_a_json_string(
        self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        from pypdf import PdfReader

        target = self.convert(
            runner,
            simple_docx,
            tmp_path / "meta.pdf",
            "--metadata",
            '{"title": "CLI Title", "author": "CLI Author", "keywords": "a, b"}',
        )
        info = PdfReader(str(target)).metadata
        assert info.title == "CLI Title"
        assert info.author == "CLI Author"

    def test_metadata_from_a_file(
        self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        from pypdf import PdfReader

        meta_file = tmp_path / "meta.json"
        meta_file.write_text(json.dumps({"title": "From File"}), encoding="utf-8")

        target = self.convert(
            runner, simple_docx, tmp_path / "meta.pdf", "--metadata", str(meta_file)
        )
        assert PdfReader(str(target)).metadata.title == "From File"

    def test_encryption(self, runner, simple_docx: Path, tmp_path: Path, no_libreoffice):
        from pypdf import PdfReader

        target = self.convert(
            runner, simple_docx, tmp_path / "enc.pdf", "--encrypt", "--password", "hunter2"
        )
        assert PdfReader(str(target)).is_encrypted
        assert "Quarterly Report" in pdf_text(target, password="hunter2")

    @pytest.mark.parametrize("quality", ["low", "medium", "high"])
    def test_quality_levels_all_produce_output(
        self, runner, docx_factory, tmp_path: Path, no_libreoffice, quality
    ):
        source = docx_factory("images")
        target = self.convert(
            runner, source, tmp_path / "{0}.pdf".format(quality), "--quality", quality
        )
        assert target.stat().st_size > 0

    def test_lower_quality_produces_a_smaller_file(
        self, runner, docx_factory, tmp_path: Path, no_libreoffice
    ):
        source = docx_factory("images")
        low = self.convert(runner, source, tmp_path / "low.pdf", "--quality", "low")
        high = self.convert(runner, source, tmp_path / "high.pdf", "--quality", "high")
        assert low.stat().st_size <= high.stat().st_size


# --------------------------------------------------------------------------
# Engine selection through the CLI
# --------------------------------------------------------------------------
class TestEngineOption:
    def test_forcing_libreoffice_without_it_installed_exits_one(
        self, runner: CliRunner, simple_docx: Path, no_libreoffice
    ):
        result = runner.invoke(cli, [str(simple_docx), "--engine", "libreoffice"])
        assert result.exit_code == 1
        assert "LibreOffice" in output_of(result)

    def test_auto_uses_libreoffice_when_present(
        self, runner: CliRunner, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        result = runner.invoke(cli, [str(simple_docx), "-o", str(tmp_path / "lo.pdf")])
        assert result.exit_code == 0
        assert "libreoffice engine" in result.output

    def test_python_engine_can_be_forced(
        self, runner: CliRunner, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        result = runner.invoke(
            cli, [str(simple_docx), "-o", str(tmp_path / "py.pdf"), "--engine", "python"]
        )
        assert result.exit_code == 0
        assert "python engine" in result.output
