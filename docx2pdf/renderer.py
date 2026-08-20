"""Render a :class:`~docx2pdf.models.DocumentModel` to PDF with ``reportlab``.

The renderer never imports ``python-docx``: it only sees the intermediate
model, which keeps it testable with hand-built inputs.

Page decoration (headers, footers, watermark) happens in
:class:`_DecoratedCanvas`, which buffers pages until ``save()``.  That deferral
is what makes ``{NUMPAGES}`` -- "Page 2 of 7" -- possible in a single build.
"""

from __future__ import annotations

import io
import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Sequence

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfgen import canvas as pdf_canvas
from reportlab.platypus import (
    Image as RLImage,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from .models import (
    Alignment,
    CellElement,
    DocumentElement,
    DocumentMetadata,
    DocumentModel,
    HeaderFooterElement,
    ImageElement,
    ListElement,
    ListType,
    PageBreakElement,
    PageSetup,
    ParagraphElement,
    RunElement,
    TableElement,
    VerticalAlignment,
)
from .styles import (
    alignment_to_reportlab,
    build_stylesheet,
    find_font_for_char,
    font_supports_char,
    map_style_name,
    register_fonts,
    resolve_font,
)
from .utils import ConversionError, compress_image, format_number
from .watermark import DEFAULT_ANGLE, DEFAULT_COLOR, DEFAULT_OPACITY, draw_watermark

__all__ = ["RenderOptions", "PdfRenderer", "render_pdf"]

logger = logging.getLogger("docx2pdf.renderer")

#: Indent applied per list nesting level, in points (Word's default 0.25in step).
LIST_INDENT_STEP = 18.0
#: Gap between a list marker and its text.
LIST_BULLET_GAP = 18.0
#: Padding inside table cells.
TABLE_CELL_PADDING = 4.0
#: Assumed pixel density of images with no authored size (Word's default).
IMAGE_DEFAULT_DPI = 96.0


@dataclass
class RenderOptions:
    """Rendering overrides supplied by the CLI.

    Every field defaults to ``None``/off, meaning "use what the document says".
    """

    page_size: tuple[float, float] | None = None
    orientation: str | None = None
    #: Uniform margin in points, applied to all four sides.
    margin: float | None = None
    watermark: str | None = None
    watermark_color: str = DEFAULT_COLOR
    watermark_opacity: float = DEFAULT_OPACITY
    watermark_angle: float = DEFAULT_ANGLE
    metadata: DocumentMetadata | None = None
    quality: str = "high"
    #: Emit PDF outline entries for headings.
    bookmarks: bool = True


class _DecoratedCanvas(pdf_canvas.Canvas):
    """Canvas that defers page decoration until the total page count is known.

    ``reportlab`` draws pages as it goes, so a footer saying "Page 1 of 9"
    cannot be written during the first pass.  This canvas stores each page's
    state, then replays them at save time with the real total in hand.
    """

    #: Injected by :meth:`PdfRenderer._canvas_maker`.
    decorator = None

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        super().__init__(*args, **kwargs)
        self._saved_page_states: list[dict[str, Any]] = []

    def showPage(self) -> None:  # noqa: N802 - reportlab's API
        """Buffer the finished page instead of emitting it immediately."""
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self) -> None:
        """Replay every buffered page, decorating each, then write the file."""
        total = len(self._saved_page_states)
        for index, state in enumerate(self._saved_page_states, start=1):
            self.__dict__.update(state)
            if self.decorator is not None:
                try:
                    self.decorator(self, index, total)
                except Exception as exc:  # noqa: BLE001 - decoration is cosmetic
                    logger.warning("Could not draw page decoration on page %d: %s", index, exc)
            super().showPage()
        super().save()


class _OutlineDocTemplate(SimpleDocTemplate):
    """Document template that records heading paragraphs as PDF bookmarks."""

    def afterFlowable(self, flowable: Any) -> None:  # noqa: N802 - reportlab's API
        """Add an outline entry when a heading paragraph has been laid out."""
        level = getattr(flowable, "_outline_level", None)
        if level is None:
            return
        text = getattr(flowable, "getPlainText", lambda: "")()
        if not text.strip():
            return
        key = "sec-{0}".format(id(flowable))
        try:
            self.canv.bookmarkPage(key)
            self.canv.addOutlineEntry(text[:120], key, level=min(int(level), 6), closed=False)
        except Exception as exc:  # noqa: BLE001 - bookmarks are cosmetic
            logger.debug("Could not add outline entry: %s", exc)


class PdfRenderer:
    """Render one :class:`DocumentModel` to a PDF file."""

    def __init__(self, model: DocumentModel, options: RenderOptions | None = None) -> None:
        self.model = model
        self.options = options or RenderOptions()
        register_fonts()
        self.page_setup = self._resolve_page_setup()
        self.styles = build_stylesheet(
            self.page_setup, model.default_font_name, model.default_font_size
        )
        self._style_cache: dict[tuple, ParagraphStyle] = {}

    # -- page geometry -----------------------------------------------------
    def _resolve_page_setup(self) -> PageSetup:
        """Apply CLI page-size/orientation/margin overrides to the document's setup."""
        setup = PageSetup(
            width=self.model.page_setup.width,
            height=self.model.page_setup.height,
            margin_left=self.model.page_setup.margin_left,
            margin_right=self.model.page_setup.margin_right,
            margin_top=self.model.page_setup.margin_top,
            margin_bottom=self.model.page_setup.margin_bottom,
            header_distance=self.model.page_setup.header_distance,
            footer_distance=self.model.page_setup.footer_distance,
        )

        if self.options.page_size is not None:
            setup.width, setup.height = self.options.page_size
        if self.options.orientation is not None:
            wide = self.options.orientation.strip().lower() == "landscape"
            long_side, short_side = max(setup.width, setup.height), min(setup.width, setup.height)
            setup.width, setup.height = (
                (long_side, short_side) if wide else (short_side, long_side)
            )
        if self.options.margin is not None:
            margin = float(self.options.margin)
            setup.margin_left = setup.margin_right = margin
            setup.margin_top = setup.margin_bottom = margin
            setup.header_distance = min(setup.header_distance, max(0.0, margin / 2.0))
            setup.footer_distance = min(setup.footer_distance, max(0.0, margin / 2.0))

        # Reserve room for a header/footer so they never collide with the text.
        if self.model.header is not None:
            needed = setup.header_distance + 24.0
            setup.margin_top = max(setup.margin_top, needed)
        if self.model.footer is not None:
            needed = setup.footer_distance + 24.0
            setup.margin_bottom = max(setup.margin_bottom, needed)

        if setup.margin_left + setup.margin_right >= setup.width - 36.0:
            logger.warning("Margins leave too little width; reducing them to fit the page")
            setup.margin_left = setup.margin_right = max(0.0, (setup.width - 144.0) / 2.0)
        if setup.margin_top + setup.margin_bottom >= setup.height - 36.0:
            logger.warning("Margins leave too little height; reducing them to fit the page")
            setup.margin_top = setup.margin_bottom = max(0.0, (setup.height - 144.0) / 2.0)
        return setup

    # -- public API --------------------------------------------------------
    def render(self, output_path: str | Path) -> Path:
        """Build the PDF and write it to ``output_path``.

        :returns: the path written.
        :raises ConversionError: if the document cannot be laid out.
        """
        output_path = Path(output_path)
        if output_path.parent and not output_path.parent.exists():
            output_path.parent.mkdir(parents=True, exist_ok=True)

        metadata = self.model.metadata.merge(self.options.metadata)
        flowables = self.build_flowables()

        template_class = _OutlineDocTemplate if self.options.bookmarks else SimpleDocTemplate
        doc = template_class(
            str(output_path),
            pagesize=(self.page_setup.width, self.page_setup.height),
            leftMargin=self.page_setup.margin_left,
            rightMargin=self.page_setup.margin_right,
            topMargin=self.page_setup.margin_top,
            bottomMargin=self.page_setup.margin_bottom,
            title=metadata.title or output_path.stem,
            author=metadata.author or "",
            subject=metadata.subject or "",
            creator=metadata.creator or "docx2pdf-cli",
            keywords=metadata.keywords or "",
        )

        try:
            doc.build(flowables, canvasmaker=self._canvas_maker())
        except Exception as exc:  # noqa: BLE001 - reportlab raises many layout errors
            raise ConversionError(
                "failed to lay out {0}: {1}: {2}".format(output_path.name, type(exc).__name__, exc)
            ) from exc
        return output_path

    def _canvas_maker(self):
        """Create a canvas class bound to this render's page decorator."""
        decorator = self._decorate_page
        return type("BoundDecoratedCanvas", (_DecoratedCanvas,), {"decorator": staticmethod(decorator)})

    # -- page decoration ---------------------------------------------------
    def _decorate_page(self, canvas: Any, page_number: int, total_pages: int) -> None:
        """Draw the watermark, header and footer onto one finished page."""
        if self.options.watermark:
            draw_watermark(
                canvas,
                self.options.watermark,
                self.page_setup.width,
                self.page_setup.height,
                color=self.options.watermark_color,
                opacity=self.options.watermark_opacity,
                angle=self.options.watermark_angle,
            )
        if self.model.header is not None:
            self._draw_header_footer(canvas, self.model.header, page_number, total_pages)
        if self.model.footer is not None:
            self._draw_header_footer(canvas, self.model.footer, page_number, total_pages)

    def _draw_header_footer(
        self,
        canvas: Any,
        block: HeaderFooterElement,
        page_number: int,
        total_pages: int,
    ) -> None:
        """Lay out a header or footer band on the current page.

        Word authors align header content with tab stops; each tab-separated
        segment is drawn as its own left/centre/right aligned paragraph, which
        reproduces the usual three-column header without a real tab engine.
        """
        is_footer = block.kind == "footer"
        width = self.page_setup.content_width
        x = self.page_setup.margin_left

        rendered: list[list[Paragraph]] = []
        for paragraph in block.paragraphs:
            segments = self._split_on_tabs(paragraph.runs)
            alignments = self._segment_alignments(paragraph, len(segments))
            line: list[Paragraph] = []
            for runs, alignment in zip(segments, alignments):
                markup = self._runs_to_markup(runs, page_number, total_pages)
                if not markup.strip():
                    continue
                style = ParagraphStyle(
                    "hf",
                    parent=self.styles["HeaderFooter"],
                    alignment=alignment,
                )
                line.append(Paragraph(markup, style))
            rendered.append(line)

        if not any(rendered):
            return

        # Measure first so the block can be anchored to the correct edge.
        heights: list[float] = []
        for line in rendered:
            line_height = 0.0
            for paragraph in line:
                _, height = paragraph.wrap(width, self.page_setup.height)
                line_height = max(line_height, height)
            heights.append(line_height)
        total_height = sum(heights)

        if is_footer:
            y = self.page_setup.footer_distance + total_height
        else:
            y = self.page_setup.height - self.page_setup.header_distance

        for line, height in zip(rendered, heights):
            y -= height
            for paragraph in line:
                paragraph.drawOn(canvas, x, y)

    @staticmethod
    def _split_on_tabs(runs: Sequence[RunElement]) -> list[list[RunElement]]:
        """Split a run sequence at tab characters into at most three segments."""
        segments: list[list[RunElement]] = [[]]
        for run in runs:
            if "\t" not in run.text:
                segments[-1].append(run)
                continue
            parts = run.text.split("\t")
            for index, part in enumerate(parts):
                if index > 0 and len(segments) < 3:
                    segments.append([])
                if part:
                    clone = RunElement(**{**run.__dict__, "text": part})
                    segments[-1].append(clone)
        return [segment for segment in segments if segment] or [[]]

    @staticmethod
    def _segment_alignments(paragraph: ParagraphElement, count: int) -> list[int]:
        """Choose alignments for tab-separated header/footer segments."""
        if count <= 1:
            return [alignment_to_reportlab(paragraph.alignment)]
        if count == 2:
            return [TA_LEFT, TA_RIGHT]
        return [TA_LEFT, TA_CENTER, TA_RIGHT] + [TA_RIGHT] * (count - 3)

    # -- flowable construction --------------------------------------------
    def build_flowables(self) -> list[Any]:
        """Convert every element of the model into reportlab flowables."""
        flowables: list[Any] = []
        for element in self.model.elements:
            flowables.extend(self._element_to_flowables(element, self.page_setup.content_width))
        if not flowables:
            # reportlab needs something to lay out; emit a blank page.
            flowables.append(Spacer(1, 1))
        return flowables

    def _element_to_flowables(self, element: DocumentElement, available_width: float) -> list[Any]:
        """Dispatch one model element to its flowable builder."""
        if isinstance(element, ParagraphElement):
            return self._paragraph_flowables(element)
        if isinstance(element, ListElement):
            return self._list_flowables(element)
        if isinstance(element, TableElement):
            return self._table_flowables(element, available_width)
        if isinstance(element, ImageElement):
            return self._image_flowables(element, available_width)
        if isinstance(element, PageBreakElement):
            return [PageBreak()]
        logger.debug("Ignoring unknown element type %s", type(element).__name__)
        return []

    # -- paragraphs --------------------------------------------------------
    def _paragraph_flowables(self, paragraph: ParagraphElement) -> list[Any]:
        """Build the flowables for a body paragraph."""
        flowables: list[Any] = []
        if paragraph.page_break_before:
            flowables.append(PageBreak())

        style = self._paragraph_style(paragraph)
        markup = self._runs_to_markup(paragraph.runs)

        if not markup.strip():
            # Preserve the vertical space an empty Word paragraph occupies.
            flowables.append(Spacer(1, style.leading))
            return flowables

        flowable = Paragraph(markup, style)
        if self.options.bookmarks and paragraph.outline_level is not None:
            flowable._outline_level = paragraph.outline_level
        flowables.append(flowable)
        return flowables

    def _paragraph_style(
        self,
        paragraph: ParagraphElement,
        base_key: str | None = None,
        extra: dict[str, Any] | None = None,
    ) -> ParagraphStyle:
        """Derive a :class:`ParagraphStyle` for one paragraph, with caching."""
        key = base_key or map_style_name(paragraph.style_name)
        base = self.styles.get(key, self.styles["Normal"])

        size = self._effective_font_size(paragraph, base)
        leading = size * 1.2 * (paragraph.line_spacing or 1.0)
        alignment = (
            alignment_to_reportlab(paragraph.alignment)
            if paragraph.alignment is not None
            else base.alignment
        )
        space_before = paragraph.space_before if paragraph.space_before is not None else base.spaceBefore
        space_after = paragraph.space_after if paragraph.space_after is not None else base.spaceAfter

        overrides: dict[str, Any] = {
            "fontSize": size,
            "leading": leading,
            "alignment": alignment,
            "spaceBefore": space_before,
            "spaceAfter": space_after,
            "leftIndent": paragraph.indent_left,
            "rightIndent": paragraph.indent_right,
            "firstLineIndent": paragraph.first_line_indent,
        }
        if extra:
            overrides.update(extra)

        cache_key = (key, tuple(sorted((k, str(v)) for k, v in overrides.items())))
        cached = self._style_cache.get(cache_key)
        if cached is not None:
            return cached

        style = ParagraphStyle("{0}-{1}".format(key, len(self._style_cache)), parent=base, **overrides)
        self._style_cache[cache_key] = style
        return style

    @staticmethod
    def _effective_font_size(paragraph: ParagraphElement, base: ParagraphStyle) -> float:
        """The font size that drives leading: the largest size any run requests."""
        sizes = [run.font_size for run in paragraph.runs if run.font_size]
        if sizes:
            return float(max(sizes))
        return float(base.fontSize)

    # -- inline markup -----------------------------------------------------
    @staticmethod
    def _escape(text: str) -> str:
        """Escape text for reportlab's mini-HTML paragraph parser."""
        return (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )

    def _runs_to_markup(
        self,
        runs: Sequence[RunElement],
        page_number: int | None = None,
        total_pages: int | None = None,
    ) -> str:
        """Turn runs into the inline markup ``reportlab``'s Paragraph understands.

        ``page_number``/``total_pages`` fill in the ``{PAGE}``/``{NUMPAGES}``
        placeholders produced by the parser for header and footer fields.
        """
        parts: list[str] = []
        for run in runs:
            text = run.text
            if not text:
                continue
            if page_number is not None:
                text = text.replace("{PAGE}", str(page_number))
            if total_pages is not None:
                text = text.replace("{NUMPAGES}", str(total_pages))
            if run.all_caps or run.small_caps:
                text = text.upper()

            base_font = resolve_font(run.font_name or self.model.default_font_name,
                                     run.bold, run.italic)
            size = run.font_size or self.model.default_font_size

            body = "".join(
                self._font_span(segment, font, size, run)
                for segment, font in self._segment_by_font(text, base_font, run)
            )
            if not body:
                continue
            if run.underline:
                body = "<u>{0}</u>".format(body)
            if run.strike:
                body = "<strike>{0}</strike>".format(body)
            if run.superscript:
                body = "<super>{0}</super>".format(body)
            elif run.subscript:
                body = "<sub>{0}</sub>".format(body)
            if run.hyperlink and not run.hyperlink.startswith("#"):
                body = '<link href="{0}">{1}</link>'.format(
                    self._escape(run.hyperlink).replace('"', "&quot;"), body
                )
            parts.append(body)
        return "".join(parts)

    def _font_span(self, text: str, font_name: str, size: float, run: RunElement) -> str:
        """Wrap one same-font text segment in a ``<font>`` tag."""
        escaped = self._escape(text)
        # reportlab has no tab stops; approximate with fixed-width spacing.
        escaped = escaped.replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
        escaped = escaped.replace("\n", "<br/>")
        if not escaped:
            return ""

        attributes = ['name="{0}"'.format(font_name), 'size="{0:.2f}"'.format(size)]
        if run.color:
            attributes.append('color="#{0}"'.format(run.color.lstrip("#")))
        if run.highlight:
            attributes.append('backColor="#{0}"'.format(run.highlight.lstrip("#")))
        return "<font {0}>{1}</font>".format(" ".join(attributes), escaped)

    def _segment_by_font(
        self, text: str, font_name: str, run: RunElement
    ) -> list[tuple[str, str]]:
        """Split ``text`` so every segment uses a font that can render it.

        Word documents routinely mix scripts that no single installed font
        covers.  Rather than emitting blank boxes, unsupported characters are
        re-homed into whichever registered font does have the glyph.
        """
        segments: list[tuple[str, str]] = []
        buffer: list[str] = []
        current_font = font_name

        for char in text:
            if char in ("\n", "\t") or font_supports_char(font_name, char):
                chosen = font_name
            else:
                chosen = find_font_for_char(char, run.bold, run.italic) or font_name
                if chosen == font_name:
                    logger.debug("No font covers U+%04X; it may render as a blank box", ord(char))
            if chosen != current_font and buffer:
                segments.append(("".join(buffer), current_font))
                buffer = []
            current_font = chosen
            buffer.append(char)

        if buffer:
            segments.append(("".join(buffer), current_font))
        return segments

    # -- lists -------------------------------------------------------------
    def _list_flowables(self, element: ListElement) -> list[Any]:
        """Build flowables for a group of list items, computing the numbering."""
        flowables: list[Any] = []
        counters: dict[int, int] = {}
        formats: dict[int, str] = {}

        for item in element.items:
            info = item.list_info
            if info is None:  # pragma: no cover - grouping guarantees this
                flowables.extend(self._paragraph_flowables(item))
                continue

            level = max(0, min(info.level, 8))
            formats[level] = info.number_format

            if info.list_type is ListType.NUMBER:
                if level not in counters:
                    counters[level] = info.start
                else:
                    counters[level] += 1
                # A new item at this level restarts everything nested below it.
                for deeper in [key for key in counters if key > level]:
                    del counters[deeper]
                marker = self._format_marker(info, counters, formats, level)
            else:
                marker = info.bullet_char or "•"

            flowables.extend(self._list_item_flowables(item, marker, level))
        return flowables

    @staticmethod
    def _format_marker(
        info: Any, counters: dict[int, int], formats: dict[int, str], level: int
    ) -> str:
        """Expand a ``w:lvlText`` template such as ``%1.%2.`` into ``1.3.``."""
        template = info.level_text or "%{0}.".format(level + 1)
        result = template
        for index in range(9, 0, -1):
            token = "%{0}".format(index)
            if token not in result:
                continue
            value = counters.get(index - 1, 1)
            fmt = formats.get(index - 1, "decimal")
            result = result.replace(token, format_number(value, fmt))
        return result

    def _list_item_flowables(self, item: ParagraphElement, marker: str, level: int) -> list[Any]:
        """Build the flowables for one list item, including its marker."""
        flowables: list[Any] = []
        if item.page_break_before:
            flowables.append(PageBreak())

        info = item.list_info
        base_key = "ListNumber" if (info and info.list_type is ListType.NUMBER) else "ListBullet"

        # Indentation is looked up in three places, most specific first: the
        # paragraph, the numbering definition (where Word actually stores it,
        # including for the "List Bullet 2" style ladder), then a default step.
        left_indent = item.indent_left or (info.indent_left if info else None)
        if not left_indent:
            left_indent = LIST_INDENT_STEP * level + LIST_BULLET_GAP + LIST_INDENT_STEP

        if item.first_line_indent < 0:
            hanging = -item.first_line_indent
        elif info is not None and info.hanging:
            hanging = info.hanging
        else:
            hanging = LIST_BULLET_GAP
        bullet_indent = max(0.0, left_indent - hanging)

        marker_font = self._marker_font(marker)
        style = self._paragraph_style(
            item,
            base_key=base_key,
            extra={
                "leftIndent": left_indent,
                "firstLineIndent": 0.0,
                "bulletIndent": bullet_indent,
                "bulletFontName": marker_font,
                "bulletFontSize": item.runs[0].font_size if item.runs and item.runs[0].font_size
                else self.model.default_font_size,
            },
        )

        markup = self._runs_to_markup(item.runs)
        if not markup.strip():
            markup = "&nbsp;"
        flowables.append(Paragraph(markup, style, bulletText=marker or None))
        return flowables

    def _marker_font(self, marker: str) -> str:
        """Pick a font able to draw every character of a list marker."""
        default = resolve_font(self.model.default_font_name, False, False)
        for char in marker:
            if char.isspace():
                continue
            if not font_supports_char(default, char):
                replacement = find_font_for_char(char, False, False)
                if replacement:
                    return replacement
        return default

    # -- tables ------------------------------------------------------------
    def _table_flowables(self, element: TableElement, available_width: float) -> list[Any]:
        """Build a reportlab ``Table`` from a parsed table grid."""
        if not element.rows or not element.n_cols:
            return []

        n_cols = element.n_cols
        col_widths = self._table_widths(element, n_cols, available_width)
        data: list[list[Any]] = []
        commands: list[tuple] = []

        for row_index, row in enumerate(element.rows):
            cells: list[Any] = []
            for col_index in range(n_cols):
                cell = row[col_index] if col_index < len(row) else CellElement()
                is_header = row_index < element.header_rows
                cell_width = col_widths[col_index] if col_index < len(col_widths) else available_width
                cells.append(self._cell_content(cell, is_header, cell_width))

                if cell.background:
                    commands.append(
                        (
                            "BACKGROUND",
                            (col_index, row_index),
                            (col_index, row_index),
                            colors.HexColor("#" + cell.background.lstrip("#")),
                        )
                    )
                if cell.valign is not VerticalAlignment.TOP:
                    commands.append(
                        (
                            "VALIGN",
                            (col_index, row_index),
                            (col_index, row_index),
                            "MIDDLE" if cell.valign is VerticalAlignment.MIDDLE else "BOTTOM",
                        )
                    )
                if (cell.col_span > 1 or cell.row_span > 1) and not cell.is_span_continuation:
                    commands.append(
                        (
                            "SPAN",
                            (col_index, row_index),
                            (
                                min(n_cols - 1, col_index + cell.col_span - 1),
                                min(len(element.rows) - 1, row_index + cell.row_span - 1),
                            ),
                        )
                    )
            data.append(cells)

        style_commands: list[tuple] = [
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), TABLE_CELL_PADDING),
            ("RIGHTPADDING", (0, 0), (-1, -1), TABLE_CELL_PADDING),
            ("TOPPADDING", (0, 0), (-1, -1), TABLE_CELL_PADDING / 2.0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), TABLE_CELL_PADDING / 2.0),
        ]
        if element.has_borders:
            style_commands.append(("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#7F7F7F")))
        if element.header_rows:
            style_commands.append(
                ("BACKGROUND", (0, 0), (-1, element.header_rows - 1), colors.HexColor("#D9D9D9"))
            )
        style_commands.extend(commands)

        try:
            table = Table(
                data,
                colWidths=col_widths,
                repeatRows=element.header_rows,
                hAlign="LEFT",
            )
            table.setStyle(TableStyle(style_commands))
        except Exception as exc:  # noqa: BLE001 - malformed spans etc.
            logger.warning("Falling back to a plain table (%s)", exc)
            table = Table(data, colWidths=col_widths, hAlign="LEFT")
        return [table]

    @staticmethod
    def _table_widths(
        element: TableElement, n_cols: int, available_width: float
    ) -> list[float]:
        """Resolve column widths, scaling the table to fit the text frame."""
        widths = list(element.col_widths or [])
        if len(widths) < n_cols:
            missing = n_cols - len(widths)
            fill = (available_width - sum(widths)) / missing if missing else 0.0
            widths.extend([max(24.0, fill)] * missing)
        widths = widths[:n_cols]
        widths = [width if width > 0 else 24.0 for width in widths]

        total = sum(widths)
        if total > available_width and total > 0:
            scale = available_width / total
            widths = [width * scale for width in widths]
        return widths

    def _cell_content(self, cell: CellElement, is_header: bool, cell_width: float) -> Any:
        """Render one cell's block elements into reportlab content."""
        if cell.is_span_continuation or not cell.elements:
            return ""

        inner_width = max(12.0, cell_width - 2 * TABLE_CELL_PADDING)
        flowables: list[Any] = []
        for element in cell.elements:
            if isinstance(element, ParagraphElement):
                markup = self._runs_to_markup(element.runs)
                if not markup.strip():
                    continue
                style = self._paragraph_style(
                    element,
                    base_key="TableHeader" if is_header else "TableCell",
                    extra={"leftIndent": 0.0, "rightIndent": 0.0, "firstLineIndent": 0.0},
                )
                flowables.append(Paragraph(markup, style))
            else:
                flowables.extend(self._element_to_flowables(element, inner_width))

        if not flowables:
            return ""
        if len(flowables) == 1:
            return flowables[0]
        return flowables

    # -- images ------------------------------------------------------------
    def _image_flowables(self, element: ImageElement, available_width: float) -> list[Any]:
        """Build an image flowable, scaled to fit inside the text frame."""
        if not element.data:
            return []

        width, height = self._image_size(element, available_width)
        if width is None or height is None:
            return []

        data = compress_image(element.data, self.options.quality, width, height)
        try:
            flowable = RLImage(io.BytesIO(data), width=width, height=height)
        except Exception as exc:  # noqa: BLE001 - unsupported/corrupt image data
            logger.warning("Skipping image %s: %s", element.name, exc)
            self.model.add_warning("an image could not be decoded and was skipped")
            return []

        flowable.hAlign = {
            Alignment.CENTER: "CENTER",
            Alignment.RIGHT: "RIGHT",
        }.get(element.alignment, "LEFT")
        return [flowable]

    def _image_size(
        self, element: ImageElement, available_width: float
    ) -> tuple[float | None, float | None]:
        """Compute the on-page size of an image, honouring the frame bounds."""
        width = element.width
        height = element.height

        if not width or not height:
            intrinsic = self._intrinsic_size(element.data)
            if intrinsic is None:
                return (None, None)
            width, height = intrinsic

        if width <= 0 or height <= 0:
            return (None, None)

        max_width = available_width
        max_height = self.page_setup.content_height
        scale = min(1.0, max_width / width, max_height / height)
        return (width * scale, height * scale)

    @staticmethod
    def _intrinsic_size(data: bytes) -> tuple[float, float] | None:
        """Read an image's pixel size and convert it to points at 96 dpi."""
        try:
            from PIL import Image as PILImage

            with PILImage.open(io.BytesIO(data)) as image:
                pixel_width, pixel_height = image.size
                dpi = image.info.get("dpi")
            x_dpi, y_dpi = (dpi if isinstance(dpi, tuple) and len(dpi) == 2 else
                            (IMAGE_DEFAULT_DPI, IMAGE_DEFAULT_DPI))
            x_dpi = float(x_dpi) or IMAGE_DEFAULT_DPI
            y_dpi = float(y_dpi) or IMAGE_DEFAULT_DPI
        except Exception as exc:  # noqa: BLE001 - Pillow cannot open it
            logger.debug("Could not measure image: %s", exc)
            return None
        return (pixel_width * 72.0 / x_dpi, pixel_height * 72.0 / y_dpi)


def render_pdf(
    model: DocumentModel, output_path: str | Path, options: RenderOptions | None = None
) -> Path:
    """Render ``model`` to ``output_path``.

    :returns: the path written.
    """
    return PdfRenderer(model, options).render(output_path)
