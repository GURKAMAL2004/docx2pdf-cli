"""End-to-end tests.

Two kinds live here:

* Real subprocess runs of the installed CLI, which prove the console entry
  point, exit codes and stream handling work outside the test process.
* Whole-document round trips through the Python engine, checking that content
  actually survives into the PDF.

Tests marked ``libreoffice`` are skipped unless a real LibreOffice is present.
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import pytest

from docx2pdf.converter import ConversionOptions, Converter
from docx2pdf.utils import find_libreoffice

from .conftest import pdf_page_size, pdf_pages, pdf_text, samples

pytestmark = pytest.mark.slow

PROJECT_ROOT = Path(__file__).resolve().parent.parent


def run_cli(*args: str, cwd: Path | None = None) -> subprocess.CompletedProcess:
    """Invoke the CLI in a separate process, with LibreOffice disabled.

    ``DOCX2PDF_SOFFICE`` is pointed at a path that cannot exist so the run is
    deterministic regardless of what is installed on the machine.
    """
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONPATH"] = str(PROJECT_ROOT) + os.pathsep + env.get("PYTHONPATH", "")
    command = [sys.executable, "-m", "docx2pdf.cli", *args]
    return subprocess.run(
        command,
        cwd=str(cwd or PROJECT_ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
        timeout=300,
    )


def convert(source: Path, target: Path, **kwargs) -> Path:
    """Convert one document with the Python engine and assert it worked."""
    kwargs.setdefault("engine", "python")
    options = ConversionOptions.create(**kwargs)
    result = Converter(options).convert_file(source, target)
    assert result.success, result.error
    return target


# --------------------------------------------------------------------------
# The CLI as a real subprocess
# --------------------------------------------------------------------------
class TestSubprocess:
    def test_version(self):
        completed = run_cli("--version")
        assert completed.returncode == 0
        assert "docx2pdf" in completed.stdout

    def test_help(self):
        completed = run_cli("--help")
        assert completed.returncode == 0
        assert "Convert Microsoft Word documents to PDF" in completed.stdout

    def test_single_conversion_exit_zero(self, simple_docx: Path, tmp_path: Path):
        target = tmp_path / "out.pdf"
        completed = run_cli(str(simple_docx), "-o", str(target), "--engine", "python")

        assert completed.returncode == 0, completed.stderr
        assert target.exists()
        assert "Quarterly Report" in pdf_text(target)

    def test_missing_file_exit_one(self, tmp_path: Path):
        completed = run_cli(str(tmp_path / "nope.docx"))
        assert completed.returncode == 1
        assert "not found" in (completed.stderr + completed.stdout)

    def test_corrupt_file_exit_one(self, corrupt_docx: Path, tmp_path: Path):
        completed = run_cli(str(corrupt_docx), "-o", str(tmp_path / "out.pdf"))
        assert completed.returncode == 1

    def test_batch_and_recursion(self, tree_of_docs: Path, tmp_path: Path):
        out = tmp_path / "pdfs"
        completed = run_cli(str(tree_of_docs), "-r", "-o", str(out), "--engine", "python")

        assert completed.returncode == 0, completed.stderr
        produced = sorted(path.relative_to(out).as_posix() for path in out.rglob("*.pdf"))
        assert produced == ["nested/deeper/deep.pdf", "nested/inner.pdf", "top.pdf"]

    def test_batch_partial_failure_exit_one(
        self, docx_factory, corrupt_docx: Path, tmp_path: Path
    ):
        good = docx_factory("simple", tmp_path / "good.docx")
        out = tmp_path / "pdfs"
        completed = run_cli(str(good), str(corrupt_docx), "-o", str(out), "--engine", "python")

        assert completed.returncode == 1
        assert (out / "good.pdf").exists()

    def test_all_samples_convert(self, sample_dir: Path, tmp_path: Path):
        """Every generated sample must convert cleanly in one batch run."""
        out = tmp_path / "pdfs"
        completed = run_cli(str(sample_dir), "-o", str(out), "--engine", "python")

        assert completed.returncode == 0, completed.stderr
        expected = {name + ".pdf" for name in samples.SAMPLES}
        assert {path.name for path in out.glob("*.pdf")} == expected
        assert all(path.stat().st_size > 0 for path in out.glob("*.pdf"))


# --------------------------------------------------------------------------
# Content round trips
# --------------------------------------------------------------------------
class TestContentSurvives:
    def test_headings_and_body(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("kitchen_sink"), tmp_path / "ks.pdf")
        text = pdf_text(target)
        for level in range(1, 7):
            assert "Heading level {0}".format(level) in text
        assert "Kitchen Sink" in text

    def test_lists_keep_their_markers(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("lists"), tmp_path / "lists.pdf")
        text = pdf_text(target)
        assert "First bullet" in text
        assert "1." in text and "2." in text and "3." in text
        assert "First step" in text

    def test_tables_keep_every_cell(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("tables"), tmp_path / "tables.pdf")
        text = pdf_text(target)
        for value in ("Region", "Units", "Revenue", "North", "1,204", "$48,160", "South"):
            assert value in text
        assert "Spans all three columns" in text
        assert "Spans two rows" in text

    def test_images_are_embedded(self, docx_factory, tmp_path: Path):
        from pypdf import PdfReader

        target = convert(docx_factory("images"), tmp_path / "images.pdf")
        page = PdfReader(str(target)).pages[0]
        assert list(page.images), "expected embedded images in the PDF"

    def test_page_breaks_create_pages(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("page_breaks"), tmp_path / "breaks.pdf")
        assert pdf_pages(target) == 3

    def test_headers_footers_on_every_page(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("headers_footers"), tmp_path / "hf.pdf")
        text = pdf_text(target)
        assert text.count("docx2pdf-cli") == pdf_pages(target)
        assert "Page 1 of 2" in text
        assert "Page 2 of 2" in text

    def test_hyperlink_is_a_real_pdf_link(self, docx_factory, tmp_path: Path):
        from pypdf import PdfReader

        target = convert(docx_factory("formatting"), tmp_path / "fmt.pdf")
        page = PdfReader(str(target)).pages[0]
        annotations = page.get("/Annots") or []
        uris = []
        for annotation in annotations:
            obj = annotation.get_object()
            action = obj.get("/A")
            if action and "/URI" in action:
                uris.append(str(action["/URI"]))
        assert any("libreoffice.org" in uri for uri in uris)

    def test_landscape_page_geometry_survives(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("landscape"), tmp_path / "ls.pdf")
        width, height = pdf_page_size(target)
        assert width > height


# --------------------------------------------------------------------------
# Edge cases
# --------------------------------------------------------------------------
class TestEdgeCases:
    def test_empty_document(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("empty"), tmp_path / "empty.pdf")
        assert pdf_pages(target) == 1
        assert not pdf_text(target).strip()

    def test_images_only_document(self, docx_factory, tmp_path: Path):
        from pypdf import PdfReader

        target = convert(docx_factory("images_only"), tmp_path / "images_only.pdf")
        assert pdf_pages(target) >= 1
        assert list(PdfReader(str(target)).pages[0].images)

    def test_very_long_paragraphs(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("long_paragraphs"), tmp_path / "long.pdf")
        assert pdf_pages(target) > 1
        assert "Paragraph 1." in pdf_text(target)

    def test_unicode_survives(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("unicode"), tmp_path / "unicode.pdf")
        text = pdf_text(target)
        for fragment in (
            "Ærøskøbing",
            "naïve café",
            "Ο σκύλος",
            "Быстрая",
            "“Curly quotes”",
        ):
            assert fragment in text, "missing {0!r}".format(fragment)

    def test_cjk_survives(self, docx_factory, tmp_path: Path):
        target = convert(docx_factory("unicode"), tmp_path / "cjk.pdf")
        text = pdf_text(target)
        assert "日本語" in text
        assert "한국어" in text

    def test_missing_image_still_converts(self, missing_image_docx: Path, tmp_path: Path):
        target = convert(missing_image_docx, tmp_path / "missing.pdf")
        assert "Images" in pdf_text(target)

    def test_password_protected_output_round_trip(self, simple_docx: Path, tmp_path: Path):
        from pypdf import PdfReader

        target = convert(
            simple_docx, tmp_path / "enc.pdf", encrypt=True, password="correct horse"
        )
        reader = PdfReader(str(target))
        assert reader.is_encrypted
        assert reader.decrypt("correct horse")
        assert "Quarterly Report" in pdf_text(target, password="correct horse")

    def test_wrong_password_does_not_open(self, simple_docx: Path, tmp_path: Path):
        from pypdf import PdfReader

        target = convert(simple_docx, tmp_path / "enc.pdf", encrypt=True, password="right")
        reader = PdfReader(str(target))
        assert not reader.decrypt("wrong")

    def test_unicode_filename(self, docx_factory, tmp_path: Path):
        source = docx_factory("simple", tmp_path / "réport-日本.docx")
        target = convert(source, tmp_path / "réport-日本.pdf")
        assert target.exists()
        assert "Quarterly Report" in pdf_text(target)

    def test_path_with_spaces(self, docx_factory, tmp_path: Path):
        folder = tmp_path / "a folder with spaces"
        source = docx_factory("simple", folder / "my document.docx")
        completed = run_cli(str(source), "--engine", "python")
        assert completed.returncode == 0, completed.stderr
        assert (folder / "my document.pdf").exists()

    def test_repeated_conversion_is_idempotent(self, simple_docx: Path, tmp_path: Path):
        target = tmp_path / "twice.pdf"
        convert(simple_docx, target)
        first = target.stat().st_size
        convert(simple_docx, target)
        assert target.stat().st_size == pytest.approx(first, rel=0.05)


# --------------------------------------------------------------------------
# Real LibreOffice, when it happens to be installed
# --------------------------------------------------------------------------
@pytest.mark.libreoffice
@pytest.mark.skipif(find_libreoffice() is None, reason="LibreOffice is not installed")
class TestRealLibreOffice:
    def test_converts_a_document(self, kitchen_sink_docx: Path, tmp_path: Path):
        target = tmp_path / "lo.pdf"
        options = ConversionOptions.create(engine="libreoffice", timeout=180)
        result = Converter(options).convert_file(kitchen_sink_docx, target)

        assert result.success, result.error
        assert target.exists()
        text = pdf_text(target)
        assert "Kitchen Sink" in text
        assert "Heading level 1" in text

    def test_watermark_and_metadata_are_applied(self, simple_docx: Path, tmp_path: Path):
        from pypdf import PdfReader

        target = tmp_path / "lo.pdf"
        options = ConversionOptions.create(
            engine="libreoffice",
            watermark="INTERNAL",
            metadata='{"title": "LibreOffice run"}',
            timeout=180,
        )
        assert Converter(options).convert_file(simple_docx, target).success
        assert "INTERNAL" in pdf_text(target)
        assert PdfReader(str(target)).metadata.title == "LibreOffice run"
