"""Tests for option validation, path resolution, engine selection and the
conversion pipeline.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from docx2pdf.converter import ConversionOptions, ConversionSummary, Converter, convert
from docx2pdf.engines import EngineResult, available_engines, select_engine
from docx2pdf.engines.libreoffice_engine import LibreOfficeEngine
from docx2pdf.engines.python_engine import PythonEngine
from docx2pdf.utils import (
    ConversionError,
    InputError,
    apply_orientation,
    build_jobs,
    format_number,
    get_page_size,
    iter_docx_files,
    parse_length,
    parse_metadata,
)

from .conftest import pdf_pages, pdf_text


# --------------------------------------------------------------------------
# Units, page sizes and number formatting
# --------------------------------------------------------------------------
class TestUnits:
    @pytest.mark.parametrize(
        "raw,expected",
        [
            ("72pt", 72.0),
            ("1in", 72.0),
            ('1"', 72.0),
            ("2cm", 56.6929),
            ("25.4mm", 72.0),
            ("36", 36.0),
            ("0", 0.0),
            ("1pc", 12.0),
            (" 2 cm ", 56.6929),
            (18, 18.0),
        ],
    )
    def test_parse_length(self, raw, expected):
        assert parse_length(raw) == pytest.approx(expected, abs=1e-3)

    @pytest.mark.parametrize("raw", ["", "abc", "2 furlongs", "-3cm", "cm", "1.2.3pt"])
    def test_parse_length_rejects_junk(self, raw):
        with pytest.raises(InputError):
            parse_length(raw)

    def test_page_sizes(self):
        assert get_page_size("A4") == pytest.approx((595.28, 841.89), abs=0.1)
        assert get_page_size("letter") == (612.0, 792.0)
        assert get_page_size("LEGAL") == (612.0, 1008.0)
        assert get_page_size("  a3 ") == pytest.approx((841.89, 1190.55), abs=0.1)

    def test_explicit_page_size_pair(self):
        assert get_page_size("100ptx200pt") == pytest.approx((100.0, 200.0))

    def test_unknown_page_size(self):
        with pytest.raises(InputError, match="unknown page size"):
            get_page_size("A99")

    def test_apply_orientation(self):
        assert apply_orientation((595.0, 842.0), "landscape") == (842.0, 595.0)
        assert apply_orientation((842.0, 595.0), "portrait") == (595.0, 842.0)
        assert apply_orientation((595.0, 842.0), "portrait") == (595.0, 842.0)

    @pytest.mark.parametrize(
        "value,fmt,expected",
        [
            (1, "decimal", "1"),
            (12, "decimal", "12"),
            (3, "decimalZero", "03"),
            (1, "lowerLetter", "a"),
            (26, "lowerLetter", "z"),
            (27, "lowerLetter", "aa"),
            (2, "upperLetter", "B"),
            (4, "lowerRoman", "iv"),
            (9, "upperRoman", "IX"),
            (2024, "upperRoman", "MMXXIV"),
            (5, "somethingUnknown", "5"),
        ],
    )
    def test_format_number(self, value, fmt, expected):
        assert format_number(value, fmt) == expected


# --------------------------------------------------------------------------
# Metadata parsing
# --------------------------------------------------------------------------
class TestMetadata:
    def test_none_returns_none(self):
        assert parse_metadata(None) is None

    def test_json_string(self):
        metadata = parse_metadata('{"title": "T", "author": "A"}')
        assert metadata.title == "T"
        assert metadata.author == "A"

    def test_json_file(self, tmp_path: Path):
        path = tmp_path / "meta.json"
        path.write_text(json.dumps({"Title": "From file", "tags": ["a", "b"]}), encoding="utf-8")
        metadata = parse_metadata(str(path))
        assert metadata.title == "From file"
        assert metadata.keywords == "a, b"

    def test_aliases_and_case_insensitivity(self):
        metadata = parse_metadata('{"DESCRIPTION": "d", "Tags": "t"}')
        assert metadata.subject == "d"
        assert metadata.keywords == "t"

    def test_unknown_keys_are_ignored(self):
        metadata = parse_metadata('{"title": "T", "nonsense": 1}')
        assert metadata.title == "T"
        assert "nonsense" not in metadata.as_dict()

    def test_malformed_json(self):
        with pytest.raises(InputError, match="valid JSON"):
            parse_metadata("{not json")

    def test_non_object_json(self):
        with pytest.raises(InputError, match="must be an object"):
            parse_metadata("[1, 2, 3]")

    def test_as_dict_skips_empty_fields(self):
        assert parse_metadata('{"title": "T"}').as_dict() == {"title": "T"}

    def test_merge_prefers_the_override(self):
        base = parse_metadata('{"title": "base", "author": "keep"}')
        override = parse_metadata('{"title": "override"}')
        merged = base.merge(override)
        assert merged.title == "override"
        assert merged.author == "keep"


# --------------------------------------------------------------------------
# Output path resolution
# --------------------------------------------------------------------------
class TestJobResolution:
    def test_single_file_defaults_next_to_the_input(self, simple_docx: Path):
        jobs = build_jobs([simple_docx])
        assert jobs == [(simple_docx, simple_docx.with_suffix(".pdf"))]

    def test_single_file_to_an_explicit_pdf(self, simple_docx: Path, tmp_path: Path):
        target = tmp_path / "custom.pdf"
        assert build_jobs([simple_docx], target) == [(simple_docx, target)]

    def test_single_file_to_a_directory(self, simple_docx: Path, tmp_path: Path):
        out = tmp_path / "pdfs"
        jobs = build_jobs([simple_docx], out)
        assert jobs == [(simple_docx, out / "simple.pdf")]

    def test_output_that_exists_as_a_directory_wins_over_the_suffix(
        self, simple_docx: Path, tmp_path: Path
    ):
        out = tmp_path / "weird.pdf"
        out.mkdir()
        jobs = build_jobs([simple_docx], out)
        assert jobs[0][1] == out / "simple.pdf"

    def test_multiple_files_to_a_single_pdf_is_rejected(self, docx_factory, tmp_path: Path):
        first = docx_factory("simple", tmp_path / "a.docx")
        second = docx_factory("simple", tmp_path / "b.docx")
        with pytest.raises(InputError, match="single PDF file"):
            build_jobs([first, second], tmp_path / "one.pdf")

    def test_directory_input_is_not_recursive_by_default(self, tree_of_docs: Path):
        jobs = build_jobs([tree_of_docs], recursive=False)
        assert [job[0].name for job in jobs] == ["top.docx"]

    def test_recursive_directory_input(self, tree_of_docs: Path):
        jobs = build_jobs([tree_of_docs], recursive=True)
        assert sorted(job[0].name for job in jobs) == ["deep.docx", "inner.docx", "top.docx"]

    def test_recursion_preserves_relative_structure(self, tree_of_docs: Path, tmp_path: Path):
        out = tmp_path / "pdfs"
        jobs = dict(build_jobs([tree_of_docs], out, recursive=True))
        assert jobs[tree_of_docs / "top.docx"] == out / "top.pdf"
        assert jobs[tree_of_docs / "nested" / "inner.docx"] == out / "nested" / "inner.pdf"
        assert (
            jobs[tree_of_docs / "nested" / "deeper" / "deep.docx"]
            == out / "nested" / "deeper" / "deep.pdf"
        )

    def test_name_collisions_are_disambiguated(self, docx_factory, tmp_path: Path):
        first = docx_factory("simple", tmp_path / "one" / "report.docx")
        second = docx_factory("simple", tmp_path / "two" / "report.docx")
        out = tmp_path / "pdfs"
        targets = [job[1].name for job in build_jobs([first, second], out)]
        assert targets == ["report.pdf", "report_2.pdf"]

    def test_missing_input_raises(self, tmp_path: Path):
        with pytest.raises(InputError, match="not found"):
            build_jobs([tmp_path / "nope.docx"])

    def test_non_docx_input_raises(self, tmp_path: Path):
        other = tmp_path / "notes.txt"
        other.write_text("hi", encoding="utf-8")
        with pytest.raises(InputError, match="not a .docx file"):
            build_jobs([other])

    def test_no_inputs_raises(self):
        with pytest.raises(InputError, match="no input files"):
            build_jobs([])

    def test_empty_directory_raises(self, tmp_path: Path):
        empty = tmp_path / "empty"
        empty.mkdir()
        with pytest.raises(InputError, match="no .docx files found"):
            build_jobs([empty])

    def test_word_lock_files_are_ignored(self, docx_factory, tmp_path: Path):
        folder = tmp_path / "docs"
        docx_factory("simple", folder / "real.docx")
        (folder / "~$real.docx").write_bytes(b"lock")
        assert [path.name for path in iter_docx_files(folder)] == ["real.docx"]


# --------------------------------------------------------------------------
# Option validation
# --------------------------------------------------------------------------
class TestOptions:
    def test_defaults_leave_geometry_alone(self):
        options = ConversionOptions.create()
        assert options.page_size is None
        assert options.margin is None
        assert options.orientation is None
        assert options.quality == "high"

    def test_page_size_and_orientation_combine(self):
        options = ConversionOptions.create(page_size="A4", orientation="landscape")
        assert options.page_size[0] > options.page_size[1]

    def test_margin_is_parsed_to_points(self):
        assert ConversionOptions.create(margin="1in").margin == pytest.approx(72.0)

    def test_encrypt_requires_a_password(self):
        with pytest.raises(InputError, match="--encrypt requires --password"):
            ConversionOptions.create(encrypt=True)

    def test_password_requires_encrypt(self):
        with pytest.raises(InputError, match="without --encrypt"):
            ConversionOptions.create(password="secret")

    def test_bad_quality(self):
        with pytest.raises(InputError, match="--quality"):
            ConversionOptions.create(quality="ultra")

    def test_bad_orientation(self):
        with pytest.raises(InputError, match="--orientation"):
            ConversionOptions.create(orientation="sideways")

    def test_bad_timeout(self):
        with pytest.raises(InputError, match="--timeout"):
            ConversionOptions.create(timeout=0)

    def test_quality_is_normalised(self):
        assert ConversionOptions.create(quality="HIGH").quality == "high"


# --------------------------------------------------------------------------
# Engine selection
# --------------------------------------------------------------------------
class TestEngineSelection:
    def test_auto_falls_back_to_python(self, no_libreoffice):
        assert isinstance(select_engine("auto"), PythonEngine)

    def test_auto_prefers_libreoffice(self, fake_libreoffice):
        assert isinstance(select_engine("auto"), LibreOfficeEngine)

    def test_explicit_python_ignores_libreoffice(self, fake_libreoffice):
        assert isinstance(select_engine("python"), PythonEngine)

    def test_explicit_libreoffice_without_it_installed_fails(self, no_libreoffice):
        with pytest.raises(ConversionError, match="not found"):
            select_engine("libreoffice")

    def test_unknown_engine(self):
        with pytest.raises(InputError, match="unknown engine"):
            select_engine("magic")

    def test_available_engines_always_lists_python(self, no_libreoffice):
        assert available_engines() == ["python"]

    def test_python_engine_is_always_available(self):
        assert PythonEngine().is_available()

    def test_describe_mentions_reportlab(self):
        assert "reportlab" in PythonEngine().describe()


# --------------------------------------------------------------------------
# The conversion pipeline
# --------------------------------------------------------------------------
class TestConvertFile:
    def test_success(self, simple_docx: Path, tmp_path: Path, no_libreoffice):
        target = tmp_path / "out.pdf"
        result = Converter(ConversionOptions.create()).convert_file(simple_docx, target)

        assert result.success
        assert result.error is None
        assert result.engine == "python"
        assert target.exists() and result.size > 0
        assert "Quarterly Report" in pdf_text(target)

    def test_corrupt_input_is_reported_not_raised(
        self, corrupt_docx: Path, tmp_path: Path, no_libreoffice
    ):
        result = Converter(ConversionOptions.create()).convert_file(
            corrupt_docx, tmp_path / "out.pdf"
        )
        assert not result.success
        assert "readable .docx" in result.error

    def test_failure_leaves_no_empty_file_behind(
        self, corrupt_docx: Path, tmp_path: Path, no_libreoffice
    ):
        target = tmp_path / "out.pdf"
        Converter(ConversionOptions.create()).convert_file(corrupt_docx, target)
        assert not target.exists() or target.stat().st_size > 0

    def test_output_directory_is_created(self, simple_docx: Path, tmp_path: Path, no_libreoffice):
        target = tmp_path / "a" / "b" / "c" / "out.pdf"
        assert Converter(ConversionOptions.create()).convert_file(simple_docx, target).success
        assert target.exists()

    def test_target_that_is_a_directory_fails_clearly(
        self, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        target = tmp_path / "adirectory.pdf"
        target.mkdir()
        result = Converter(ConversionOptions.create()).convert_file(simple_docx, target)
        assert not result.success
        assert "directory" in result.error

    def test_warnings_are_propagated(
        self, missing_image_docx: Path, tmp_path: Path, no_libreoffice
    ):
        result = Converter(ConversionOptions.create()).convert_file(
            missing_image_docx, tmp_path / "out.pdf"
        )
        assert result.success
        assert result.warnings

    def test_existing_output_is_overwritten(
        self, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        target = tmp_path / "out.pdf"
        target.write_bytes(b"stale content")
        assert Converter(ConversionOptions.create()).convert_file(simple_docx, target).success
        assert target.read_bytes().startswith(b"%PDF")


class TestBatch:
    def test_batch_continues_after_a_failure(
        self, docx_factory, corrupt_docx: Path, tmp_path: Path, no_libreoffice
    ):
        good_one = docx_factory("simple", tmp_path / "good1.docx")
        good_two = docx_factory("simple", tmp_path / "good2.docx")
        out = tmp_path / "pdfs"

        summary = Converter(ConversionOptions.create()).run(
            [good_one, corrupt_docx, good_two], out
        )

        assert summary.total == 3
        assert len(summary.succeeded) == 2
        assert len(summary.failed) == 1
        assert summary.exit_code == 1
        assert (out / "good1.pdf").exists()
        assert (out / "good2.pdf").exists()

    def test_all_success_exits_zero(self, tree_of_docs: Path, tmp_path: Path, no_libreoffice):
        summary = Converter(ConversionOptions.create(recursive=True)).run(
            [tree_of_docs], tmp_path / "pdfs"
        )
        assert summary.total == 3
        assert summary.exit_code == 0

    def test_recursive_output_mirrors_the_input_tree(
        self, tree_of_docs: Path, tmp_path: Path, no_libreoffice
    ):
        out = tmp_path / "pdfs"
        Converter(ConversionOptions.create(recursive=True)).run([tree_of_docs], out)
        assert (out / "top.pdf").exists()
        assert (out / "nested" / "inner.pdf").exists()
        assert (out / "nested" / "deeper" / "deep.pdf").exists()

    def test_summary_deduplicates_warnings(self):
        from docx2pdf.converter import ConversionResult

        summary = ConversionSummary(
            results=[
                ConversionResult(source=Path("a"), warnings=["same", "other"]),
                ConversionResult(source=Path("b"), warnings=["same"]),
            ]
        )
        assert summary.warnings == ["same", "other"]

    def test_convenience_function_accepts_a_bare_path(
        self, simple_docx: Path, tmp_path: Path, no_libreoffice
    ):
        summary = convert(simple_docx, tmp_path / "pdfs", engine="python")
        assert summary.exit_code == 0
        assert (tmp_path / "pdfs" / "simple.pdf").exists()


# --------------------------------------------------------------------------
# Post-processing
# --------------------------------------------------------------------------
class TestPostProcessing:
    def test_metadata_is_applied(self, simple_docx: Path, tmp_path: Path, no_libreoffice):
        from pypdf import PdfReader

        target = tmp_path / "meta.pdf"
        options = ConversionOptions.create(metadata='{"title": "Set By CLI", "author": "Ada"}')
        assert Converter(options).convert_file(simple_docx, target).success

        info = PdfReader(str(target)).metadata
        assert info.title == "Set By CLI"
        assert info.author == "Ada"

    def test_encryption(self, simple_docx: Path, tmp_path: Path, no_libreoffice):
        from pypdf import PdfReader

        target = tmp_path / "locked.pdf"
        options = ConversionOptions.create(encrypt=True, password="s3cret")
        assert Converter(options).convert_file(simple_docx, target).success

        reader = PdfReader(str(target))
        assert reader.is_encrypted
        with pytest.raises(Exception):
            _ = reader.pages[0].extract_text()

        assert "Quarterly Report" in pdf_text(target, password="s3cret")

    def test_watermark(self, simple_docx: Path, tmp_path: Path, no_libreoffice):
        target = tmp_path / "wm.pdf"
        options = ConversionOptions.create(watermark="DRAFT COPY")
        assert Converter(options).convert_file(simple_docx, target).success
        assert "DRAFT COPY" in pdf_text(target)

    def test_bookmarks_survive_metadata_post_processing(
        self, kitchen_sink_docx: Path, tmp_path: Path, no_libreoffice
    ):
        from pypdf import PdfReader

        target = tmp_path / "book.pdf"
        options = ConversionOptions.create(metadata='{"title": "T"}')
        Converter(options).convert_file(kitchen_sink_docx, target)
        assert PdfReader(str(target)).outline


# --------------------------------------------------------------------------
# LibreOffice engine (mocked)
# --------------------------------------------------------------------------
class TestLibreOfficeEngine:
    def test_conversion_runs_the_expected_command(
        self, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        target = tmp_path / "lo.pdf"
        result = Converter(ConversionOptions.create(engine="libreoffice")).convert_file(
            simple_docx, target
        )

        assert result.success
        assert target.exists()
        assert result.engine == "libreoffice"

        command = next(c for c in fake_libreoffice.commands if "--convert-to" in c)
        assert "--headless" in command
        assert command[command.index("--convert-to") + 1].startswith("pdf")
        assert str(simple_docx) == command[-1]

    def test_a_private_profile_is_used(self, simple_docx: Path, tmp_path: Path, fake_libreoffice):
        Converter(ConversionOptions.create(engine="libreoffice")).convert_file(
            simple_docx, tmp_path / "lo.pdf"
        )
        command = next(c for c in fake_libreoffice.commands if "--convert-to" in c)
        assert any(arg.startswith("-env:UserInstallation=") for arg in command)

    def test_quality_presets_change_the_export_filter(
        self, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        Converter(ConversionOptions.create(engine="libreoffice", quality="low")).convert_file(
            simple_docx, tmp_path / "lo.pdf"
        )
        command = next(c for c in fake_libreoffice.commands if "--convert-to" in c)
        assert "ReduceImageResolution" in command[command.index("--convert-to") + 1]

    def test_failure_when_no_output_is_produced(
        self, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        fake_libreoffice.settings["produce"] = False
        fake_libreoffice.settings["returncode"] = 1
        fake_libreoffice.settings["stderr"] = "Error: source file could not be loaded"

        result = Converter(ConversionOptions.create(engine="libreoffice")).convert_file(
            simple_docx, tmp_path / "lo.pdf"
        )
        assert not result.success
        assert "could not be loaded" in result.error

    def test_geometry_options_warn_that_they_are_ignored(
        self, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        options = ConversionOptions.create(engine="libreoffice", page_size="A4", margin="2cm")
        result = Converter(options).convert_file(simple_docx, tmp_path / "lo.pdf")
        assert result.success
        assert any("--page-size" in warning for warning in result.warnings)

    def test_watermark_is_applied_after_libreoffice(
        self, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        target = tmp_path / "lo.pdf"
        options = ConversionOptions.create(engine="libreoffice", watermark="SECRET")
        assert Converter(options).convert_file(simple_docx, target).success
        assert "SECRET" in pdf_text(target)

    def test_metadata_is_applied_after_libreoffice(
        self, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        from pypdf import PdfReader

        target = tmp_path / "lo.pdf"
        options = ConversionOptions.create(engine="libreoffice", metadata='{"title": "LO"}')
        assert Converter(options).convert_file(simple_docx, target).success
        assert PdfReader(str(target)).metadata.title == "LO"

    def test_multi_page_output_is_moved_intact(
        self, simple_docx: Path, tmp_path: Path, fake_libreoffice
    ):
        fake_libreoffice.settings["pages"] = 3
        target = tmp_path / "lo.pdf"
        Converter(ConversionOptions.create(engine="libreoffice")).convert_file(simple_docx, target)
        assert pdf_pages(target) == 3

    def test_engine_result_defaults(self):
        result = EngineResult(engine="x")
        assert result.warnings == []
        assert not result.metadata_applied
        assert not result.watermark_applied
