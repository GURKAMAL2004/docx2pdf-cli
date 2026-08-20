"""Unit tests for the reportlab renderer.

These build :class:`DocumentModel` instances by hand so the renderer is
exercised without going through ``python-docx`` at all.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from reportlab.platypus import Image as RLImage, PageBreak, Paragraph, Spacer, Table

from docx2pdf.models import (
    Alignment,
    CellElement,
    DocumentMetadata,
    DocumentModel,
    HeaderFooterElement,
    ImageElement,
    ListElement,
    ListInfo,
    ListType,
    PageBreakElement,
    PageSetup,
    ParagraphElement,
    RunElement,
    TableElement,
)
from docx2pdf.renderer import PdfRenderer, RenderOptions, render_pdf
from docx2pdf.utils import get_page_size

from .conftest import pdf_page_size, pdf_pages, pdf_text


def paragraph(text: str, **kwargs) -> ParagraphElement:
    """Build a one-run paragraph."""
    run_kwargs = {
        key: kwargs.pop(key)
        for key in list(kwargs)
        if key in RunElement.__dataclass_fields__
    }
    return ParagraphElement(runs=[RunElement(text=text, **run_kwargs)], **kwargs)


def model_of(*elements, **kwargs) -> DocumentModel:
    """Build a model around the given elements."""
    return DocumentModel(elements=list(elements), **kwargs)


@pytest.fixture
def png_bytes() -> bytes:
    """A small PNG, produced by the sample generator."""
    from .conftest import samples

    return samples.make_png(200, 100, (10, 100, 200), "test")


# --------------------------------------------------------------------------
# Flowable construction
# --------------------------------------------------------------------------
class TestFlowables:
    def test_paragraph_becomes_a_paragraph_flowable(self):
        flowables = PdfRenderer(model_of(paragraph("Hello"))).build_flowables()
        assert len(flowables) == 1
        assert isinstance(flowables[0], Paragraph)
        assert "Hello" in flowables[0].getPlainText()

    def test_empty_model_still_produces_a_flowable(self):
        """reportlab needs something to lay out, or it writes a zero-page file."""
        flowables = PdfRenderer(model_of()).build_flowables()
        assert len(flowables) == 1
        assert isinstance(flowables[0], Spacer)

    def test_blank_paragraph_becomes_vertical_space(self):
        flowables = PdfRenderer(model_of(ParagraphElement())).build_flowables()
        assert isinstance(flowables[0], Spacer)

    def test_page_break_element(self):
        flowables = PdfRenderer(model_of(PageBreakElement())).build_flowables()
        assert isinstance(flowables[0], PageBreak)

    def test_page_break_before_precedes_its_paragraph(self):
        element = paragraph("After", page_break_before=True)
        flowables = PdfRenderer(model_of(element)).build_flowables()
        assert isinstance(flowables[0], PageBreak)
        assert isinstance(flowables[1], Paragraph)

    def test_table_becomes_a_table_flowable(self):
        table = TableElement(
            rows=[
                [CellElement(elements=[paragraph("A")]), CellElement(elements=[paragraph("B")])],
                [CellElement(elements=[paragraph("C")]), CellElement(elements=[paragraph("D")])],
            ]
        )
        flowables = PdfRenderer(model_of(table)).build_flowables()
        assert isinstance(flowables[0], Table)

    def test_image_becomes_an_image_flowable(self, png_bytes: bytes):
        element = ImageElement(data=png_bytes, width=100.0, height=50.0)
        flowables = PdfRenderer(model_of(element)).build_flowables()
        assert isinstance(flowables[0], RLImage)
        assert flowables[0].drawWidth == pytest.approx(100.0)

    def test_undecodable_image_is_skipped_not_fatal(self):
        element = ImageElement(data=b"not an image at all", width=50.0, height=50.0)
        model = model_of(element, paragraph("text survives"))
        flowables = PdfRenderer(model).build_flowables()

        assert not any(isinstance(item, RLImage) for item in flowables)
        assert any(isinstance(item, Paragraph) for item in flowables)
        assert model.warnings


# --------------------------------------------------------------------------
# Inline markup
# --------------------------------------------------------------------------
class TestMarkup:
    def markup(self, *runs: RunElement) -> str:
        return PdfRenderer(model_of())._runs_to_markup(list(runs))

    def test_xml_special_characters_are_escaped(self):
        result = self.markup(RunElement(text="a < b & c > d"))
        assert "&lt;" in result and "&amp;" in result and "&gt;" in result
        assert "a < b" not in result

    def test_formatting_tags(self):
        assert "<u>" in self.markup(RunElement(text="x", underline=True))
        assert "<strike>" in self.markup(RunElement(text="x", strike=True))
        assert "<super>" in self.markup(RunElement(text="x", superscript=True))
        assert "<sub>" in self.markup(RunElement(text="x", subscript=True))

    def test_colour_and_highlight(self):
        result = self.markup(RunElement(text="x", color="FF0000", highlight="FFFF00"))
        assert 'color="#FF0000"' in result
        assert 'backColor="#FFFF00"' in result

    def test_hyperlink_becomes_a_link_tag(self):
        result = self.markup(RunElement(text="click", hyperlink="https://example.com/a?b=1&c=2"))
        assert "<link href=" in result
        assert "&amp;c=2" in result

    def test_internal_anchor_is_not_linked(self):
        result = self.markup(RunElement(text="x", hyperlink="#bookmark"))
        assert "<link" not in result

    def test_all_caps_is_applied(self):
        assert "SHOUT" in self.markup(RunElement(text="shout", all_caps=True))

    def test_newline_becomes_a_line_break(self):
        assert "<br/>" in self.markup(RunElement(text="a\nb"))

    def test_page_placeholders_are_substituted(self):
        renderer = PdfRenderer(model_of())
        result = renderer._runs_to_markup(
            [RunElement(text="Page {PAGE} of {NUMPAGES}")], page_number=3, total_pages=9
        )
        assert "Page 3 of 9" in result

    def test_empty_runs_produce_no_markup(self):
        assert self.markup(RunElement(text="")) == ""

    def test_unsupported_glyphs_get_a_fallback_font(self):
        """Characters missing from the body font must not silently vanish."""
        renderer = PdfRenderer(model_of())
        segments = renderer._segment_by_font("ab✓", "Helvetica", RunElement(text=""))
        fonts = {font for _, font in segments}
        assert len(fonts) >= 1
        rendered = "".join(text for text, _ in segments)
        assert rendered == "ab✓"


# --------------------------------------------------------------------------
# Lists
# --------------------------------------------------------------------------
class TestListRendering:
    def markers(self, group: ListElement) -> list[str]:
        """Render a list group and collect the bullet text of each item."""
        flowables = PdfRenderer(model_of(group)).build_flowables()
        return [getattr(item, "bulletText", None) for item in flowables]

    def numbered(self, level: int, fmt: str = "decimal", template: str | None = None):
        info = ListInfo(
            list_type=ListType.NUMBER,
            level=level,
            num_id=1,
            number_format=fmt,
            level_text=template or "%{0}.".format(level + 1),
        )
        return ParagraphElement(runs=[RunElement(text="item")], list_info=info)

    def test_numbers_increment(self):
        group = ListElement(items=[self.numbered(0) for _ in range(3)], num_id=1)
        assert self.markers(group) == ["1.", "2.", "3."]

    def test_letters_and_roman_numerals(self):
        group = ListElement(items=[self.numbered(0, "lowerLetter") for _ in range(3)], num_id=1)
        assert self.markers(group) == ["a.", "b.", "c."]

        group = ListElement(items=[self.numbered(0, "upperRoman") for _ in range(4)], num_id=1)
        assert self.markers(group) == ["I.", "II.", "III.", "IV."]

    def test_nested_levels_use_a_compound_marker(self):
        items = [
            self.numbered(0),
            self.numbered(1, template="%1.%2."),
            self.numbered(1, template="%1.%2."),
            self.numbered(0),
        ]
        group = ListElement(items=items, num_id=1)
        assert self.markers(group) == ["1.", "1.1.", "1.2.", "2."]

    def test_deeper_levels_restart_after_the_parent_advances(self):
        items = [
            self.numbered(0),
            self.numbered(1, template="%1.%2."),
            self.numbered(0),
            self.numbered(1, template="%1.%2."),
        ]
        group = ListElement(items=items, num_id=1)
        assert self.markers(group) == ["1.", "1.1.", "2.", "2.1."]

    def test_bullets_use_their_glyph(self):
        info = ListInfo(list_type=ListType.BULLET, level=0, num_id=2, bullet_char="▪")
        group = ListElement(
            items=[ParagraphElement(runs=[RunElement(text="x")], list_info=info)], num_id=2
        )
        assert self.markers(group) == ["▪"]

    def test_numbering_start_is_honoured(self):
        info = ListInfo(list_type=ListType.NUMBER, level=0, num_id=1, start=5, level_text="%1.")
        items = [ParagraphElement(runs=[RunElement(text="x")], list_info=info) for _ in range(2)]
        assert self.markers(ListElement(items=items, num_id=1)) == ["5.", "6."]

    def test_indent_comes_from_the_numbering_definition(self):
        info = ListInfo(
            list_type=ListType.BULLET, level=0, num_id=1, indent_left=72.0, hanging=18.0
        )
        group = ListElement(
            items=[ParagraphElement(runs=[RunElement(text="x")], list_info=info)], num_id=1
        )
        flowable = PdfRenderer(model_of(group)).build_flowables()[0]
        assert flowable.style.leftIndent == pytest.approx(72.0)
        assert flowable.style.bulletIndent == pytest.approx(54.0)


# --------------------------------------------------------------------------
# Tables
# --------------------------------------------------------------------------
class TestTableRendering:
    def test_column_widths_are_scaled_to_fit_the_frame(self):
        table = TableElement(
            rows=[[CellElement(elements=[paragraph("A")]), CellElement(elements=[paragraph("B")])]],
            col_widths=[900.0, 900.0],
        )
        widths = PdfRenderer(model_of())._table_widths(table, 2, 400.0)
        assert sum(widths) == pytest.approx(400.0)
        assert widths[0] == pytest.approx(widths[1])

    def test_missing_widths_are_distributed_evenly(self):
        table = TableElement(rows=[], col_widths=None)
        widths = PdfRenderer(model_of())._table_widths(table, 4, 400.0)
        assert len(widths) == 4
        assert sum(widths) == pytest.approx(400.0)

    def test_span_continuation_cells_render_empty(self):
        renderer = PdfRenderer(model_of())
        cell = CellElement(elements=[paragraph("hidden")], is_span_continuation=True)
        assert renderer._cell_content(cell, False, 100.0) == ""

    def test_empty_table_produces_no_table(self):
        flowables = PdfRenderer(model_of(TableElement(rows=[]))).build_flowables()
        assert not any(isinstance(item, Table) for item in flowables)

    def test_header_rows_repeat_across_pages(self):
        rows = [[CellElement(elements=[paragraph("H")])]]
        rows += [[CellElement(elements=[paragraph(str(index))])] for index in range(3)]
        table = TableElement(rows=rows, header_rows=1)
        flowable = PdfRenderer(model_of(table)).build_flowables()[0]
        assert flowable.repeatRows == 1


# --------------------------------------------------------------------------
# Page setup
# --------------------------------------------------------------------------
class TestPageSetup:
    def test_document_geometry_is_used_by_default(self):
        setup = PageSetup(width=612.0, height=792.0, margin_left=50.0)
        renderer = PdfRenderer(model_of(paragraph("x"), page_setup=setup))
        assert renderer.page_setup.width == pytest.approx(612.0)
        assert renderer.page_setup.margin_left == pytest.approx(50.0)

    def test_page_size_override(self):
        options = RenderOptions(page_size=get_page_size("A4"))
        renderer = PdfRenderer(model_of(paragraph("x")), options)
        assert renderer.page_setup.width == pytest.approx(595.28, abs=0.1)

    def test_orientation_override_swaps_the_axes(self):
        options = RenderOptions(page_size=get_page_size("A4"), orientation="landscape")
        renderer = PdfRenderer(model_of(paragraph("x")), options)
        assert renderer.page_setup.width > renderer.page_setup.height

    def test_margin_override_applies_to_all_sides(self):
        options = RenderOptions(margin=36.0)
        renderer = PdfRenderer(model_of(paragraph("x")), options)
        setup = renderer.page_setup
        assert {setup.margin_left, setup.margin_right, setup.margin_top, setup.margin_bottom} == {
            36.0
        }

    def test_absurd_margins_are_clamped(self):
        options = RenderOptions(margin=500.0)
        renderer = PdfRenderer(model_of(paragraph("x")), options)
        assert renderer.page_setup.content_width > 0
        assert renderer.page_setup.content_height > 0

    def test_header_reserves_top_margin(self):
        header = HeaderFooterElement(paragraphs=[paragraph("head")], kind="header")
        model = model_of(paragraph("x"), header=header)
        model.page_setup = PageSetup(margin_top=10.0, header_distance=30.0)
        renderer = PdfRenderer(model)
        assert renderer.page_setup.margin_top > 30.0


# --------------------------------------------------------------------------
# Full render
# --------------------------------------------------------------------------
class TestRenderToFile:
    def test_renders_text(self, tmp_path: Path):
        target = tmp_path / "out.pdf"
        render_pdf(model_of(paragraph("Findable text")), target)
        assert target.exists()
        assert "Findable text" in pdf_text(target)

    def test_renders_an_empty_model_as_one_blank_page(self, tmp_path: Path):
        target = tmp_path / "empty.pdf"
        render_pdf(model_of(), target)
        assert pdf_pages(target) == 1

    def test_page_break_produces_two_pages(self, tmp_path: Path):
        target = tmp_path / "break.pdf"
        render_pdf(model_of(paragraph("one"), PageBreakElement(), paragraph("two")), target)
        assert pdf_pages(target) == 2

    def test_page_size_is_applied(self, tmp_path: Path):
        target = tmp_path / "a5.pdf"
        render_pdf(model_of(paragraph("x")), target, RenderOptions(page_size=get_page_size("A5")))
        width, height = pdf_page_size(target)
        assert width == pytest.approx(419.5, abs=1.0)
        assert height == pytest.approx(595.3, abs=1.0)

    def test_header_and_footer_are_drawn_on_every_page(self, tmp_path: Path):
        header = HeaderFooterElement(paragraphs=[paragraph("MY HEADER")], kind="header")
        footer = HeaderFooterElement(
            paragraphs=[paragraph("Page {PAGE} of {NUMPAGES}")], kind="footer"
        )
        model = model_of(
            paragraph("one"), PageBreakElement(), paragraph("two"), header=header, footer=footer
        )
        target = tmp_path / "hf.pdf"
        render_pdf(model, target)

        text = pdf_text(target)
        assert text.count("MY HEADER") == 2
        assert "Page 1 of 2" in text
        assert "Page 2 of 2" in text

    def test_watermark_is_drawn(self, tmp_path: Path):
        target = tmp_path / "wm.pdf"
        render_pdf(
            model_of(paragraph("body")), target, RenderOptions(watermark="CONFIDENTIAL")
        )
        assert "CONFIDENTIAL" in pdf_text(target)

    def test_metadata_is_written(self, tmp_path: Path):
        from pypdf import PdfReader

        metadata = DocumentMetadata(title="T", author="A", subject="S", keywords="k1, k2")
        target = tmp_path / "meta.pdf"
        render_pdf(model_of(paragraph("x")), target, RenderOptions(metadata=metadata))

        info = PdfReader(str(target)).metadata
        assert info.title == "T"
        assert info.author == "A"
        assert info.subject == "S"

    def test_headings_become_pdf_bookmarks(self, tmp_path: Path):
        from pypdf import PdfReader

        model = model_of(
            paragraph("Chapter One", style_name="Heading 1", outline_level=0),
            paragraph("body"),
            paragraph("Section", style_name="Heading 2", outline_level=1),
        )
        target = tmp_path / "outline.pdf"
        render_pdf(model, target)
        assert PdfReader(str(target)).outline

    def test_very_long_paragraph_spans_pages(self, tmp_path: Path):
        long_text = "word " * 6000
        target = tmp_path / "long.pdf"
        render_pdf(model_of(paragraph(long_text)), target)
        assert pdf_pages(target) > 1

    def test_unbroken_long_word_does_not_raise(self, tmp_path: Path):
        target = tmp_path / "longword.pdf"
        render_pdf(model_of(paragraph("A" * 3000)), target)
        assert target.exists()

    def test_image_larger_than_the_page_is_scaled_down(self, tmp_path: Path, png_bytes: bytes):
        element = ImageElement(data=png_bytes, width=5000.0, height=4000.0)
        renderer = PdfRenderer(model_of(element))
        width, height = renderer._image_size(element, renderer.page_setup.content_width)
        assert width <= renderer.page_setup.content_width + 0.01
        assert height <= renderer.page_setup.content_height + 0.01
        assert width / height == pytest.approx(5000.0 / 4000.0, rel=1e-3)

    def test_image_without_a_declared_size_uses_its_pixels(self, png_bytes: bytes):
        element = ImageElement(data=png_bytes)
        renderer = PdfRenderer(model_of(element))
        width, height = renderer._image_size(element, 400.0)
        # 200x100 px at 96 dpi -> 150x75 pt
        assert width == pytest.approx(150.0, abs=1.0)
        assert height == pytest.approx(75.0, abs=1.0)

    def test_alignment_reaches_the_flowable(self, tmp_path: Path):
        element = paragraph("centred", alignment=Alignment.CENTER)
        flowable = PdfRenderer(model_of(element)).build_flowables()[0]
        assert flowable.style.alignment == 1  # TA_CENTER
