"""Shared fixtures and helpers for the test-suite.

The sample builders in ``sample_docs/generate_samples.py`` are imported by
path, so the demo documents and the fixtures can never drift apart.
"""

from __future__ import annotations

import importlib.util
import sys
import zipfile
from pathlib import Path
from types import ModuleType

import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SAMPLE_SCRIPT = PROJECT_ROOT / "sample_docs" / "generate_samples.py"


def _load_sample_module() -> ModuleType:
    """Import ``sample_docs/generate_samples.py`` without making it a package."""
    spec = importlib.util.spec_from_file_location("_generate_samples", SAMPLE_SCRIPT)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules["_generate_samples"] = module
    spec.loader.exec_module(module)
    return module


samples = _load_sample_module()


# --------------------------------------------------------------------------
# Sample documents
# --------------------------------------------------------------------------
@pytest.fixture(scope="session")
def sample_dir(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """A directory containing every generated sample document."""
    directory = tmp_path_factory.mktemp("samples")
    samples.generate_all(directory)
    return directory


@pytest.fixture
def docx_factory(tmp_path: Path):
    """Return ``build(name) -> Path``, writing one named sample into ``tmp_path``.

    Each call produces a fresh file, so tests can mutate it freely.
    """

    def build(name: str, target: Path | None = None) -> Path:
        if name not in samples.SAMPLES:
            raise KeyError(
                "unknown sample {0!r}; choose from {1}".format(
                    name, ", ".join(sorted(samples.SAMPLES))
                )
            )
        destination = Path(target) if target else tmp_path / "{0}.docx".format(name)
        destination.parent.mkdir(parents=True, exist_ok=True)
        return samples.SAMPLES[name](destination)

    return build


@pytest.fixture
def simple_docx(docx_factory) -> Path:
    """A short document with a title and a couple of paragraphs."""
    return docx_factory("simple")


@pytest.fixture
def kitchen_sink_docx(docx_factory) -> Path:
    """A document exercising every supported feature."""
    return docx_factory("kitchen_sink")


@pytest.fixture
def corrupt_docx(tmp_path: Path) -> Path:
    """A file with a ``.docx`` name that is not a valid Word package."""
    path = tmp_path / "corrupt.docx"
    path.write_bytes(b"PK\x03\x04 this is not really a docx at all")
    return path


@pytest.fixture
def missing_image_docx(docx_factory, tmp_path: Path) -> Path:
    """A document whose image part has been stripped from the archive.

    Exercises the "broken relationship" path: the conversion must warn and
    still produce a PDF.
    """
    source = docx_factory("images")
    target = tmp_path / "missing_image.docx"

    with zipfile.ZipFile(source) as original:
        entries = [item for item in original.infolist() if not item.filename.startswith("word/media/")]
        with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as stripped:
            for item in entries:
                stripped.writestr(item, original.read(item.filename))
    return target


@pytest.fixture
def tree_of_docs(tmp_path: Path, docx_factory) -> Path:
    """A nested directory tree of documents, for recursion tests.

    Layout::

        root/top.docx
        root/nested/inner.docx
        root/nested/deeper/deep.docx
    """
    root = tmp_path / "tree"
    docx_factory("simple", root / "top.docx")
    docx_factory("simple", root / "nested" / "inner.docx")
    docx_factory("simple", root / "nested" / "deeper" / "deep.docx")
    return root


# --------------------------------------------------------------------------
# PDF inspection helpers
# --------------------------------------------------------------------------
def pdf_pages(path: Path, password: str | None = None) -> int:
    """Return the number of pages in a PDF."""
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    if reader.is_encrypted and password is not None:
        reader.decrypt(password)
    return len(reader.pages)


def pdf_text(path: Path, password: str | None = None) -> str:
    """Return all extractable text from a PDF, pages joined by newlines."""
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    if reader.is_encrypted and password is not None:
        reader.decrypt(password)
    return "\n".join((page.extract_text() or "") for page in reader.pages)


def pdf_page_size(path: Path) -> tuple[float, float]:
    """Return the first page's ``(width, height)`` in points."""
    from pypdf import PdfReader

    box = PdfReader(str(path)).pages[0].mediabox
    return (float(box.width), float(box.height))


def normalize(text: str) -> str:
    """Collapse whitespace so assertions survive line-wrapping differences."""
    return " ".join(text.split())


@pytest.fixture
def pdf_helpers():
    """Bundle the PDF inspection helpers for convenient injection."""

    class Helpers:
        pages = staticmethod(pdf_pages)
        text = staticmethod(pdf_text)
        page_size = staticmethod(pdf_page_size)
        normalize = staticmethod(normalize)

    return Helpers


# --------------------------------------------------------------------------
# Engine control
# --------------------------------------------------------------------------
@pytest.fixture
def no_libreoffice(monkeypatch: pytest.MonkeyPatch):
    """Force ``auto`` engine selection down the pure-Python path.

    Without this, results would depend on whether the machine running the
    tests happens to have LibreOffice installed.
    """
    monkeypatch.setattr("docx2pdf.utils.find_libreoffice", lambda *a, **k: None)
    monkeypatch.setattr(
        "docx2pdf.engines.libreoffice_engine.find_libreoffice", lambda *a, **k: None
    )
    monkeypatch.delenv("DOCX2PDF_SOFFICE", raising=False)


@pytest.fixture
def fake_libreoffice(monkeypatch: pytest.MonkeyPatch, tmp_path: Path):
    """Pretend LibreOffice is installed and have it emit a real PDF.

    ``subprocess.run`` is replaced inside the engine module, so the command
    construction, output discovery and move-into-place logic are all exercised
    for real without needing the actual program.
    """
    import subprocess

    from reportlab.pdfgen import canvas as pdf_canvas

    executable = tmp_path / ("soffice.exe" if sys.platform == "win32" else "soffice")
    executable.write_text("#!/bin/sh\nexit 0\n", encoding="utf-8")
    executable.chmod(0o755)

    calls: list[list[str]] = []
    behaviour = {"returncode": 0, "produce": True, "stderr": "", "pages": 1}

    def fake_run(command, **kwargs):
        calls.append(list(command))
        if "--version" in command:
            return subprocess.CompletedProcess(command, 0, "LibreOffice 24.2.0.0\n", "")

        out_dir = Path(command[command.index("--outdir") + 1])
        source = Path(command[-1])
        if behaviour["produce"]:
            target = out_dir / (source.stem + ".pdf")
            canvas = pdf_canvas.Canvas(str(target))
            for index in range(int(behaviour["pages"])):
                canvas.drawString(72, 720, "LibreOffice output page {0}".format(index + 1))
                canvas.showPage()
            canvas.save()
        return subprocess.CompletedProcess(
            command, behaviour["returncode"], "", behaviour["stderr"]
        )

    monkeypatch.setattr(
        "docx2pdf.engines.libreoffice_engine.find_libreoffice", lambda *a, **k: executable
    )
    monkeypatch.setattr("docx2pdf.engines.libreoffice_engine.subprocess.run", fake_run)

    class Handle:
        path = executable
        commands = calls
        settings = behaviour

    return Handle
