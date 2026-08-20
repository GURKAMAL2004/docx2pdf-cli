"""Unit tests for the WordprocessingML parser and the style mapping."""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt, RGBColor

from docx2pdf.models import (
    Alignment,
    ImageElement,
    ListElement,
    ListType,
    PageBreakElement,
    ParagraphElement,
    TableElement,
)
from docx2pdf.parser import DocxParser, NumberingResolver, parse_docx
from docx2pdf.styles import (
    heading_level_for_style,
    map_style_name,
    normalize_style_name,
    resolve_font,
)
from docx2pdf.utils import ConversionError


def paragraphs(model) -> list[ParagraphElement]:
    """Every paragraph in a model, list items included."""
    found: list[ParagraphElement] = []
    for element in model.elements:
        if isinstance(element, ParagraphElement):
            found.append(element)
        elif isinstance(element, ListElement):
            found.extend(element.items)
    return found


def texts(model) -> list[str]:
    """The plain text of every paragraph in a model."""
    return [paragraph.text for paragraph in paragraphs(model)]


# --------------------------------------------------------------------------
# Style mapping
# --------------------------------------------------------------------------
class TestStyleMapping:
    @pytest.mark.parametrize(
        "raw,expected",
        [
            ("Heading 1", "heading1"),
            ("heading 1", "heading1"),
            ("  Heading   1 ", "heading1"),
            ("List Bullet 2", "listbullet2"),
            ("Normal", "normal"),
            (None, "normal"),
            ("", "normal"),
        ],
    )
    def test_normalize_style_name(self, raw, expected):
        assert normalize_style_name(raw) == expected

    @pytest.mark.parametrize(
        "raw,expected",
        [
            ("Heading 1", "Heading1"),
            ("Heading 6", "Heading6"),
            ("Heading 9", "Heading6"),  # clamped to the deepest style we define
            ("Title", "Title"),
            ("Subtitle", "Subtitle"),
            ("List Bullet", "ListBullet"),
            ("List Number", "ListNumber"),
            ("List Paragraph", "Normal"),
            ("Quote", "Quote"),
            ("Caption", "Caption"),
            ("Some Custom Style", "Normal"),
            (None, "Normal"),
        ],
    )
    def test_map_style_name(self, raw, expected):
        assert map_style_name(raw) == expected

    @pytest.mark.parametrize(
        "raw,expected",
        [("Heading 1", 0), ("Heading 3", 2), ("Title", 0), ("Normal", None), ("Quote", None)],
    )
    def test_heading_level_for_style(self, raw, expected):
        assert heading_level_for_style(raw) == expected

    def test_resolve_font_returns_a_registered_name(self):
        for bold in (False, True):
            for italic in (False, True):
                name = resolve_font("Calibri", bold, italic)
                assert isinstance(name, str) and name

    def test_resolve_font_falls_back_for_unknown_families(self):
        assert resolve_font("Totally Made Up Font", False, False)
        assert resolve_font(None, False, False)

    def test_monospace_request_resolves_to_a_monospace_font(self):
        name = resolve_font("Consolas", False, False).lower()
        assert "cour" in name or "mono" in name


# --------------------------------------------------------------------------
# Loading and error handling
# --------------------------------------------------------------------------
class TestLoading:
    def test_missing_file_raises(self, tmp_path: Path):
        with pytest.raises(ConversionError, match="not found"):
            parse_docx(tmp_path / "nope.docx")

    def test_directory_raises(self, tmp_path: Path):
        with pytest.raises(ConversionError, match="directory"):
            parse_docx(tmp_path)

    def test_corrupt_file_raises(self, corrupt_docx: Path):
        with pytest.raises(ConversionError, match="readable .docx"):
            parse_docx(corrupt_docx)

    def test_accepts_an_open_document_object(self):
        document = Document()
        document.add_paragraph("In memory")
        model = DocxParser(document).parse()
        assert "In memory" in texts(model)


# --------------------------------------------------------------------------
# Paragraphs and runs
# --------------------------------------------------------------------------
class TestParagraphs:
    def test_simple_document_structure(self, simple_docx: Path):
        model = parse_docx(simple_docx)
        content = texts(model)
        assert "Quarterly Report" in content
        assert "Summary" in content
        assert any("conversion output" in text for text in content)

    def test_heading_styles_and_outline_levels(self, tmp_path: Path):
        document = Document()
        document.add_heading("Top", level=1)
        document.add_heading("Sub", level=2)
        path = tmp_path / "headings.docx"
        document.save(str(path))

        model = parse_docx(path)
        found = {p.text: p for p in paragraphs(model)}
        assert found["Top"].style_name == "Heading 1"
        assert found["Top"].outline_level == 0
        assert found["Sub"].outline_level == 1

    def test_run_formatting_is_resolved(self, tmp_path: Path):
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("plain")
        paragraph.add_run("bold").bold = True
        paragraph.add_run("italic").italic = True
        paragraph.add_run("under").underline = True
        struck = paragraph.add_run("struck")
        struck.font.strike = True
        colored = paragraph.add_run("red")
        colored.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
        sized = paragraph.add_run("big")
        sized.font.size = Pt(24)
        named = paragraph.add_run("courier")
        named.font.name = "Courier New"
        superscript = paragraph.add_run("sup")
        superscript.font.superscript = True

        path = tmp_path / "runs.docx"
        document.save(str(path))

        runs = {run.text: run for run in parse_docx(path).elements[0].runs}
        assert not runs["plain"].bold and not runs["plain"].italic
        assert runs["bold"].bold
        assert runs["italic"].italic
        assert runs["under"].underline
        assert runs["struck"].strike
        assert runs["red"].color == "FF0000"
        assert runs["big"].font_size == 24.0
        assert runs["courier"].font_name == "Courier New"
        assert runs["sup"].superscript

    def test_alignment_is_parsed(self, tmp_path: Path):
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        document = Document()
        for alignment, label in (
            (WD_ALIGN_PARAGRAPH.CENTER, "middle"),
            (WD_ALIGN_PARAGRAPH.RIGHT, "end"),
            (WD_ALIGN_PARAGRAPH.JUSTIFY, "spread"),
        ):
            document.add_paragraph(label).alignment = alignment
        path = tmp_path / "align.docx"
        document.save(str(path))

        found = {p.text: p.alignment for p in paragraphs(parse_docx(path))}
        assert found["middle"] is Alignment.CENTER
        assert found["end"] is Alignment.RIGHT
        assert found["spread"] is Alignment.JUSTIFY

    def test_hyperlink_target_and_styling(self, docx_factory):
        model = parse_docx(docx_factory("formatting"))
        links = [
            run
            for paragraph in paragraphs(model)
            for run in paragraph.runs
            if run.hyperlink
        ]
        assert links, "expected at least one hyperlink run"
        assert links[0].hyperlink == "https://www.libreoffice.org/"
        assert links[0].text == "the LibreOffice site"

    def test_empty_document_parses_to_no_content(self, docx_factory):
        model = parse_docx(docx_factory("empty"))
        assert all(paragraph.is_empty for paragraph in paragraphs(model))

    def test_line_break_inside_a_run_becomes_a_newline(self, tmp_path: Path):
        document = Document()
        run = document.add_paragraph().add_run("before")
        run.add_break()
        run.add_text("after")
        path = tmp_path / "break.docx"
        document.save(str(path))

        assert "\n" in parse_docx(path).elements[0].text


# --------------------------------------------------------------------------
# Lists
# --------------------------------------------------------------------------
class TestLists:
    def test_bullet_and_number_lists_are_grouped(self, docx_factory):
        model = parse_docx(docx_factory("lists"))
        lists = [element for element in model.elements if isinstance(element, ListElement)]
        assert len(lists) >= 4

        bullets = [group for group in lists if group.list_type is ListType.BULLET]
        numbers = [group for group in lists if group.list_type is ListType.NUMBER]
        assert bullets and numbers
        assert [item.text for item in bullets[0].items] == [
            "First bullet",
            "Second bullet",
            "Third bullet",
        ]

    def test_list_indentation_comes_from_the_numbering_definition(self, docx_factory):
        """Word stores list indents in numbering.xml, not on the paragraph."""
        model = parse_docx(docx_factory("lists"))
        by_text = {
            item.text: item.list_info
            for element in model.elements
            if isinstance(element, ListElement)
            for item in element.items
        }
        assert by_text["First bullet"].indent_left == pytest.approx(18.0)
        assert by_text["Nested bullet"].indent_left == pytest.approx(36.0)
        assert by_text["First bullet"].hanging == pytest.approx(18.0)

    def test_bullet_glyph_is_translated_out_of_the_symbol_font(self, docx_factory):
        model = parse_docx(docx_factory("lists"))
        bullets = [
            item.list_info
            for element in model.elements
            if isinstance(element, ListElement)
            for item in element.items
            if item.list_info and item.list_info.list_type is ListType.BULLET
        ]
        # Word stores U+F0B7 (Symbol font); it must not leak into the PDF.
        assert all(ord(info.bullet_char) < 0xE000 for info in bullets)

    def test_numbering_format_is_read(self, docx_factory):
        model = parse_docx(docx_factory("lists"))
        numbers = [
            item.list_info
            for element in model.elements
            if isinstance(element, ListElement)
            for item in element.items
            if item.list_info and item.list_info.list_type is ListType.NUMBER
        ]
        assert numbers
        assert numbers[0].number_format == "decimal"
        assert numbers[0].level_text == "%1."

    def test_plain_paragraph_is_not_a_list(self, simple_docx: Path):
        model = parse_docx(simple_docx)
        assert all(paragraph.list_info is None for paragraph in paragraphs(model))

    def test_list_paragraph_style_alone_is_not_a_list(self):
        assert DocxParser._list_info_from_style("List Paragraph") is None
        assert DocxParser._list_info_from_style("Normal") is None
        assert DocxParser._list_info_from_style("Body Text") is None

    def test_style_name_list_detection(self):
        bullet = DocxParser._list_info_from_style("List Bullet")
        assert bullet is not None and bullet.list_type is ListType.BULLET

        number = DocxParser._list_info_from_style("List Number 3")
        assert number is not None
        assert number.list_type is ListType.NUMBER
        assert number.level == 2

    def test_numbering_resolver_without_a_numbering_part(self):
        """A document with no numbering.xml must not raise."""
        resolver = NumberingResolver(Document())
        assert resolver.resolve(None, 0) is None
        assert resolver.resolve(999, 0) is None


# --------------------------------------------------------------------------
# Tables
# --------------------------------------------------------------------------
class TestTables:
    def test_simple_table_grid(self, docx_factory):
        model = parse_docx(docx_factory("tables"))
        tables = [element for element in model.elements if isinstance(element, TableElement)]
        assert len(tables) == 2

        table = tables[0]
        assert table.n_rows == 3
        assert table.n_cols == 3
        assert table.rows[0][0].text == "Region"
        assert table.rows[2][2].text == "$39,480"
        assert table.has_borders
        assert table.col_widths and len(table.col_widths) == 3

    def test_merged_cells_produce_spans(self, docx_factory):
        model = parse_docx(docx_factory("tables"))
        merged = [element for element in model.elements if isinstance(element, TableElement)][1]

        assert merged.rows[0][0].col_span == 3
        assert merged.rows[0][1].is_span_continuation
        assert merged.rows[0][2].is_span_continuation

        assert merged.rows[1][0].row_span == 2
        assert merged.rows[2][0].is_span_continuation
        assert "Spans two rows" in merged.rows[1][0].text

    def test_every_row_is_rectangular(self, docx_factory):
        """The renderer relies on a full grid, spans included."""
        model = parse_docx(docx_factory("tables"))
        for table in (e for e in model.elements if isinstance(e, TableElement)):
            widths = {len(row) for row in table.rows}
            assert len(widths) == 1

    def test_cell_paragraphs_are_parsed_as_elements(self, docx_factory):
        model = parse_docx(docx_factory("tables"))
        table = [e for e in model.elements if isinstance(e, TableElement)][0]
        cell = table.rows[0][0]
        assert cell.elements
        assert isinstance(cell.elements[0], ParagraphElement)


# --------------------------------------------------------------------------
# Images, breaks, headers and footers
# --------------------------------------------------------------------------
class TestImagesAndBreaks:
    def test_images_are_extracted_with_their_size(self, docx_factory):
        model = parse_docx(docx_factory("images"))
        images = [element for element in model.elements if isinstance(element, ImageElement)]
        assert len(images) == 2
        assert all(image.data.startswith(b"\x89PNG") for image in images)
        # The first picture was inserted at 3 inches wide.
        assert images[0].width == pytest.approx(216.0, abs=1.0)

    def test_images_only_document(self, docx_factory):
        model = parse_docx(docx_factory("images_only"))
        images = [element for element in model.elements if isinstance(element, ImageElement)]
        assert len(images) == 3

    def test_missing_image_warns_but_keeps_parsing(self, missing_image_docx: Path):
        model = parse_docx(missing_image_docx)
        assert any("image" in warning for warning in model.warnings)
        assert any(
            isinstance(element, ParagraphElement) and "Images" in element.text
            for element in model.elements
        )

    def test_page_breaks_become_elements(self, docx_factory):
        model = parse_docx(docx_factory("page_breaks"))
        assert any(isinstance(element, PageBreakElement) for element in model.elements)
        assert any(
            isinstance(element, ParagraphElement) and element.page_break_before
            for element in model.elements
        )

    def test_page_break_splits_its_paragraph(self, docx_factory):
        model = parse_docx(docx_factory("page_breaks"))
        joined = " ".join(texts(model))
        assert "Text, then a break." in joined
        assert "Text after the break, on the next page." in joined


class TestHeadersFooters:
    def test_header_and_footer_are_parsed(self, docx_factory):
        model = parse_docx(docx_factory("headers_footers"))
        assert model.header is not None
        assert model.footer is not None
        assert "docx2pdf-cli" in model.header.paragraphs[0].text

    def test_page_number_fields_become_placeholders(self, docx_factory):
        model = parse_docx(docx_factory("headers_footers"))
        footer_text = " ".join(p.text for p in model.footer.paragraphs)
        assert "{PAGE}" in footer_text
        assert "{NUMPAGES}" in footer_text
        # The cached "1" Word stores alongside the field must not leak through.
        assert "Page 1 of 1" not in footer_text

    def test_tab_stops_survive_into_the_header(self, docx_factory):
        model = parse_docx(docx_factory("headers_footers"))
        assert "\t" in " ".join(p.text for p in model.header.paragraphs)

    def test_document_without_a_header_has_none(self, simple_docx: Path):
        model = parse_docx(simple_docx)
        assert model.header is None
        assert model.footer is None


# --------------------------------------------------------------------------
# Page setup and metadata
# --------------------------------------------------------------------------
class TestPageSetupAndMetadata:
    def test_page_setup_is_read(self, simple_docx: Path):
        setup = parse_docx(simple_docx).page_setup
        assert setup.width == pytest.approx(612.0, abs=1.0)  # Letter, python-docx default
        assert setup.height == pytest.approx(792.0, abs=1.0)
        assert setup.orientation == "portrait"

    def test_landscape_is_detected(self, docx_factory):
        setup = parse_docx(docx_factory("landscape")).page_setup
        assert setup.orientation == "landscape"
        assert setup.width > setup.height
        assert setup.margin_left == pytest.approx(36.0, abs=1.0)

    def test_content_area_excludes_margins(self, simple_docx: Path):
        setup = parse_docx(simple_docx).page_setup
        assert setup.content_width == pytest.approx(
            setup.width - setup.margin_left - setup.margin_right
        )

    def test_core_properties_are_copied(self, tmp_path: Path):
        document = Document()
        document.core_properties.title = "The Title"
        document.core_properties.author = "The Author"
        document.add_paragraph("body")
        path = tmp_path / "meta.docx"
        document.save(str(path))

        metadata = parse_docx(path).metadata
        assert metadata.title == "The Title"
        assert metadata.author == "The Author"
        assert metadata.creator == "docx2pdf-cli"
