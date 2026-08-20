"""Engine-independent representation of a parsed Word document.

:mod:`docx2pdf.parser` turns a ``python-docx`` ``Document`` into a
:class:`DocumentModel`, and :mod:`docx2pdf.renderer` turns a
:class:`DocumentModel` into a PDF.  Keeping plain dataclasses in the middle
means the parser never imports ``reportlab`` and the renderer never imports
``python-docx``, which makes both halves easy to unit test.

All measurements in this module are in PostScript points (1 pt = 1/72 inch).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum

__all__ = [
    "Alignment",
    "ListType",
    "VerticalAlignment",
    "DocumentElement",
    "RunElement",
    "ParagraphElement",
    "ListInfo",
    "ListElement",
    "ImageElement",
    "CellElement",
    "TableElement",
    "PageBreakElement",
    "HeaderFooterElement",
    "PageSetup",
    "DocumentMetadata",
    "DocumentModel",
]


class Alignment(str, Enum):
    """Horizontal paragraph alignment."""

    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"
    JUSTIFY = "justify"


class VerticalAlignment(str, Enum):
    """Vertical alignment of table cell content."""

    TOP = "top"
    MIDDLE = "middle"
    BOTTOM = "bottom"


class ListType(str, Enum):
    """Whether a list item is bulleted or numbered."""

    BULLET = "bullet"
    NUMBER = "number"


@dataclass
class DocumentElement:
    """Base class for every block-level element in a document body."""


@dataclass
class RunElement:
    """A contiguous span of text sharing one set of character properties."""

    text: str = ""
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    font_name: str | None = None
    #: Font size in points.
    font_size: float | None = None
    #: Foreground colour as an uppercase RRGGBB string.
    color: str | None = None
    #: Highlight/background colour as an uppercase RRGGBB string.
    highlight: str | None = None
    superscript: bool = False
    subscript: bool = False
    all_caps: bool = False
    small_caps: bool = False
    #: Target URL when this run sits inside a w:hyperlink element.
    hyperlink: str | None = None

    @property
    def is_empty(self) -> bool:
        """True when the run carries no text at all."""
        return not self.text


@dataclass
class ListInfo:
    """Numbering properties attached to a list paragraph."""

    list_type: ListType = ListType.BULLET
    #: Zero-based indent level (w:ilvl).
    level: int = 0
    #: Word numbering definition id (w:numId); None for style-only lists.
    num_id: int | None = None
    #: Raw w:numFmt value, e.g. decimal, lowerLetter, bullet.
    number_format: str = "bullet"
    #: Raw w:lvlText template, e.g. "%1." or "%1.%2.".
    level_text: str = "%1."
    #: First number of the level (w:start).
    start: int = 1
    #: Literal bullet glyph for bullet levels.
    bullet_char: str = "•"
    #: Left indent declared by the numbering level, in points.
    #: Word puts the real list indentation here, not on the paragraph.
    indent_left: float | None = None
    #: Hanging indent declared by the numbering level, in points.
    hanging: float | None = None


@dataclass
class ParagraphElement(DocumentElement):
    """A Word paragraph: an ordered sequence of runs plus block properties."""

    runs: list[RunElement] = field(default_factory=list)
    style_name: str = "Normal"
    alignment: Alignment | None = None
    #: Left indent in points.
    indent_left: float = 0.0
    #: Right indent in points.
    indent_right: float = 0.0
    #: First-line indent in points (negative means a hanging indent).
    first_line_indent: float = 0.0
    space_before: float | None = None
    space_after: float | None = None
    #: Multiple-of-single line spacing (1.0 = single, 2.0 = double).
    line_spacing: float | None = None
    list_info: ListInfo | None = None
    page_break_before: bool = False
    #: Heading depth (0 = Heading 1); None for body text.
    outline_level: int | None = None

    @property
    def text(self) -> str:
        """The paragraph's plain text, runs concatenated."""
        return "".join(run.text for run in self.runs)

    @property
    def is_empty(self) -> bool:
        """True when the paragraph holds nothing but whitespace."""
        return not self.text.strip()


@dataclass
class ListElement(DocumentElement):
    """A run of consecutive list paragraphs sharing one numbering sequence.

    The parser groups adjacent list paragraphs so the renderer can compute
    per-level counters (1., 1.1., a. ...) without carrying numbering state
    across unrelated parts of the document.
    """

    items: list[ParagraphElement] = field(default_factory=list)
    num_id: int | None = None

    @property
    def list_type(self) -> ListType:
        """The list type of the first item that declares one."""
        for item in self.items:
            if item.list_info is not None:
                return item.list_info.list_type
        return ListType.BULLET


@dataclass
class ImageElement(DocumentElement):
    """A raster image extracted from the .docx package."""

    data: bytes = b""
    #: Display width in points, as authored in Word.
    width: float | None = None
    #: Display height in points, as authored in Word.
    height: float | None = None
    #: Part name inside the archive, used for logging.
    name: str = "image"
    #: MIME type reported by the package, e.g. image/png.
    content_type: str = ""
    alignment: Alignment = Alignment.LEFT
    alt_text: str = ""


@dataclass
class CellElement:
    """One cell of a table grid."""

    elements: list[DocumentElement] = field(default_factory=list)
    col_span: int = 1
    row_span: int = 1
    #: Cell shading as RRGGBB.
    background: str | None = None
    valign: VerticalAlignment = VerticalAlignment.TOP
    #: True for grid slots covered by another cell's span.
    is_span_continuation: bool = False

    @property
    def text(self) -> str:
        """Concatenated text of the cell's paragraphs."""
        parts: list[str] = []
        for element in self.elements:
            if isinstance(element, ParagraphElement):
                parts.append(element.text)
            elif isinstance(element, ListElement):
                parts.extend(item.text for item in element.items)
        return "\n".join(parts)


@dataclass
class TableElement(DocumentElement):
    """A table as a fully rectangular grid of :class:`CellElement`."""

    rows: list[list[CellElement]] = field(default_factory=list)
    #: Column widths in points; None means "distribute evenly".
    col_widths: list[float] | None = None
    style_name: str = "Table Grid"
    #: Whether to stroke cell borders.
    has_borders: bool = True
    #: Number of leading rows to repeat when the table spans pages.
    header_rows: int = 0

    @property
    def n_rows(self) -> int:
        """Number of grid rows."""
        return len(self.rows)

    @property
    def n_cols(self) -> int:
        """Number of grid columns."""
        return max((len(row) for row in self.rows), default=0)


@dataclass
class PageBreakElement(DocumentElement):
    """An explicit page break."""

    #: True when the break came from a section break rather than w:br.
    is_section_break: bool = False


@dataclass
class HeaderFooterElement:
    """The contents of a section header or footer.

    Page-number fields are parsed into the literal placeholders ``{PAGE}`` and
    ``{NUMPAGES}``; the renderer substitutes real values once the total page
    count is known.
    """

    paragraphs: list[ParagraphElement] = field(default_factory=list)
    #: Either "header" or "footer".
    kind: str = "header"

    @property
    def is_empty(self) -> bool:
        """True when every paragraph is blank."""
        return all(paragraph.is_empty for paragraph in self.paragraphs)


@dataclass
class PageSetup:
    """Physical page geometry, in points."""

    width: float = 595.276  # A4 portrait
    height: float = 841.890
    margin_left: float = 72.0
    margin_right: float = 72.0
    margin_top: float = 72.0
    margin_bottom: float = 72.0
    header_distance: float = 36.0
    footer_distance: float = 36.0

    @property
    def orientation(self) -> str:
        """Either ``landscape`` (wider than tall) or ``portrait``."""
        return "landscape" if self.width > self.height else "portrait"

    @property
    def content_width(self) -> float:
        """Usable width between the left and right margins."""
        return max(1.0, self.width - self.margin_left - self.margin_right)

    @property
    def content_height(self) -> float:
        """Usable height between the top and bottom margins."""
        return max(1.0, self.height - self.margin_top - self.margin_bottom)


@dataclass
class DocumentMetadata:
    """PDF document information dictionary values."""

    title: str | None = None
    author: str | None = None
    subject: str | None = None
    keywords: str | None = None
    creator: str | None = None

    def as_dict(self) -> dict[str, str]:
        """Return only the fields that were actually set."""
        candidates = {
            "title": self.title,
            "author": self.author,
            "subject": self.subject,
            "keywords": self.keywords,
            "creator": self.creator,
        }
        return {key: value for key, value in candidates.items() if value}

    def merge(self, other: "DocumentMetadata | None") -> "DocumentMetadata":
        """Return a copy with the non-empty fields of ``other`` layered on top."""
        if other is None:
            return self
        return DocumentMetadata(
            title=other.title or self.title,
            author=other.author or self.author,
            subject=other.subject or self.subject,
            keywords=other.keywords or self.keywords,
            creator=other.creator or self.creator,
        )


@dataclass
class DocumentModel:
    """Everything the renderer needs in order to produce a PDF."""

    elements: list[DocumentElement] = field(default_factory=list)
    page_setup: PageSetup = field(default_factory=PageSetup)
    metadata: DocumentMetadata = field(default_factory=DocumentMetadata)
    header: HeaderFooterElement | None = None
    footer: HeaderFooterElement | None = None
    #: Human-readable notes about features that could not be represented.
    warnings: list[str] = field(default_factory=list)
    default_font_name: str = "Calibri"
    default_font_size: float = 11.0

    def add_warning(self, message: str) -> None:
        """Record a de-duplicated conversion warning."""
        if message not in self.warnings:
            self.warnings.append(message)
