"""Turn a ``.docx`` package into a :class:`~docx2pdf.models.DocumentModel`.

The parser walks the raw WordprocessingML tree rather than only the convenience
API of ``python-docx``.  That is necessary because document order matters
(paragraphs and tables interleave), and because several features we care about
-- hyperlinks, page breaks inside runs, field codes, merged table cells -- are
not exposed as first-class objects.

Nothing in this module imports ``reportlab``.
"""

from __future__ import annotations

import io
import logging
import posixpath
import zipfile
from pathlib import Path
from typing import Any, Iterable, Iterator

from docx import Document as open_document
from docx.oxml.ns import qn
from docx.shared import Length

from .models import (
    Alignment,
    CellElement,
    DocumentElement,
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
    VerticalAlignment,
)
from .utils import ConversionError, emu_to_points, twips_to_points

__all__ = ["DocxParser", "parse_docx", "NumberingResolver"]

logger = logging.getLogger("docx2pdf.parser")

# Namespaces we test for directly.
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NS_V = "urn:schemas-microsoft-com:vml"
NS_MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
NS_DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
NS_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"

#: Word features the fallback engine cannot reproduce, keyed by element tag.
_UNSUPPORTED_TAGS: dict[str, str] = {
    "{%s}object" % NS_W: "embedded OLE objects are rendered as a placeholder",
    "{%s}oMath" % NS_MATH: "equations are not rendered by the Python engine",
    "{%s}oMathPara" % NS_MATH: "equations are not rendered by the Python engine",
    "{%s}txbxContent" % NS_W: "text boxes are rendered inline, losing their position",
    "{%s}wsp" % NS_WPS: "drawing canvas shapes are not rendered",
    "{%s}relIds" % NS_DGM: "SmartArt graphics are not rendered",
    "{%s}chart" % NS_CHART: "charts are not rendered",
    "{%s}footnoteReference" % NS_W: "footnotes are not rendered",
    "{%s}endnoteReference" % NS_W: "endnotes are not rendered",
}

#: Symbol/Wingdings private-use bullet glyphs mapped to real Unicode.
_BULLET_GLYPHS: dict[str, str] = {
    "": "•",  # Symbol bullet
    "": "▪",  # Wingdings filled square
    "": "□",  # Wingdings hollow square
    "": "➢",  # Wingdings arrowhead
    "": "✓",  # Wingdings check mark
    "": "❖",  # Wingdings diamond
    "": "→",
    "o": "○",
    "§": "▪",
    "Ø": "➢",
    "ü": "✓",
    "-": "–",
}

#: WD_COLOR_INDEX member names mapped to RGB.
_HIGHLIGHT_COLORS: dict[str, str] = {
    "YELLOW": "FFFF00",
    "BRIGHT_GREEN": "00FF00",
    "TURQUOISE": "00FFFF",
    "PINK": "FF00FF",
    "BLUE": "0000FF",
    "RED": "FF0000",
    "DARK_BLUE": "000080",
    "TEAL": "008080",
    "GREEN": "008000",
    "VIOLET": "800080",
    "DARK_RED": "800000",
    "DARK_YELLOW": "808000",
    "GRAY_50": "808080",
    "GRAY_25": "C0C0C0",
    "BLACK": "000000",
    "WHITE": "FFFFFF",
}

#: Approximate RGB values for Word's default Office theme colours.
_THEME_COLORS: dict[str, str] = {
    "DARK_1": "000000",
    "LIGHT_1": "FFFFFF",
    "DARK_2": "44546A",
    "LIGHT_2": "E7E6E6",
    "ACCENT_1": "4472C4",
    "ACCENT_2": "ED7D31",
    "ACCENT_3": "A5A5A5",
    "ACCENT_4": "FFC000",
    "ACCENT_5": "5B9BD5",
    "ACCENT_6": "70AD47",
    "HYPERLINK": "0563C1",
    "FOLLOWED_HYPERLINK": "954F72",
    "TEXT_1": "000000",
    "TEXT_2": "44546A",
    "BACKGROUND_1": "FFFFFF",
    "BACKGROUND_2": "E7E6E6",
}

_ALIGNMENT_MAP: dict[str, Alignment] = {
    "LEFT": Alignment.LEFT,
    "CENTER": Alignment.CENTER,
    "RIGHT": Alignment.RIGHT,
    "JUSTIFY": Alignment.JUSTIFY,
    "JUSTIFY_LOW": Alignment.JUSTIFY,
    "JUSTIFY_MED": Alignment.JUSTIFY,
    "JUSTIFY_HI": Alignment.JUSTIFY,
    "DISTRIBUTE": Alignment.JUSTIFY,
    "THAI_JUSTIFY": Alignment.JUSTIFY,
}


def _local_name(tag: Any) -> str:
    """Return the local part of an lxml tag, tolerating comments/PIs."""
    if not isinstance(tag, str):
        return ""
    return tag.rpartition("}")[2]


def _strip_dangling_relationships(
    payload: bytes, rels_name: str, existing: set[str]
) -> tuple[bytes, int]:
    """Remove ``Relationship`` entries whose target is absent from the package.

    :param payload: the raw ``.rels`` XML.
    :param rels_name: the archive name of the ``.rels`` part, used to resolve
        relative targets (``word/_rels/document.xml.rels`` -> base ``word/``).
    :param existing: every entry name present in the archive.
    :returns: ``(possibly rewritten xml, number of relationships dropped)``.
    """
    from lxml import etree

    try:
        root = etree.fromstring(payload)
    except Exception:  # noqa: BLE001 - malformed rels part
        return (payload, 0)

    # "word/_rels/document.xml.rels" -> "word"
    base = posixpath.dirname(posixpath.dirname(rels_name))
    dropped = 0

    for relationship in list(root):
        if relationship.get("TargetMode") == "External":
            continue
        target = relationship.get("Target")
        if not target or target.startswith("#"):
            continue
        resolved = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
        if resolved not in existing:
            root.remove(relationship)
            dropped += 1

    if not dropped:
        return (payload, 0)
    return (etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), dropped)


def _to_points(value: Any) -> float | None:
    """Convert a ``python-docx`` ``Length`` (or raw EMU int) to points."""
    if value is None:
        return None
    if isinstance(value, Length):
        return float(value.pt)
    try:
        return emu_to_points(float(value))
    except (TypeError, ValueError):  # pragma: no cover - defensive
        return None


class NumberingResolver:
    """Resolves ``w:numPr`` references against ``numbering.xml``.

    Word stores list formatting indirectly: a paragraph points at a *numbering
    instance* (``numId``), which points at an *abstract numbering definition*,
    which holds one ``w:lvl`` per indent level.  Overrides may be attached to
    the instance.  This class flattens all of that into :class:`ListInfo`.
    """

    def __init__(self, document: Any) -> None:
        #: numId -> abstractNumId
        self._instances: dict[int, int] = {}
        #: numId -> {ilvl: level dict} overrides
        self._overrides: dict[int, dict[int, dict[str, Any]]] = {}
        #: abstractNumId -> {ilvl: level dict}
        self._abstract: dict[int, dict[int, dict[str, Any]]] = {}
        self._load(document)

    def _load(self, document: Any) -> None:
        """Read numbering definitions, tolerating documents that have none."""
        try:
            numbering = document.part.numbering_part.element
        except Exception:  # noqa: BLE001 - many docs simply have no numbering part
            logger.debug("Document has no numbering part")
            return

        for abstract in numbering.findall(qn("w:abstractNum")):
            abstract_id = self._int_attr(abstract, qn("w:abstractNumId"))
            if abstract_id is None:
                continue
            self._abstract[abstract_id] = self._read_levels(abstract)

        for num in numbering.findall(qn("w:num")):
            num_id = self._int_attr(num, qn("w:numId"))
            if num_id is None:
                continue
            ref = num.find(qn("w:abstractNumId"))
            if ref is not None:
                abstract_id = self._int_val(ref)
                if abstract_id is not None:
                    self._instances[num_id] = abstract_id
            overrides: dict[int, dict[str, Any]] = {}
            for override in num.findall(qn("w:lvlOverride")):
                level_index = self._int_attr(override, qn("w:ilvl"))
                lvl = override.find(qn("w:lvl"))
                if level_index is None:
                    continue
                data: dict[str, Any] = {}
                if lvl is not None:
                    data = self._read_level(lvl)
                start_override = override.find(qn("w:startOverride"))
                if start_override is not None:
                    start = self._int_val(start_override)
                    if start is not None:
                        data["start"] = start
                if data:
                    overrides[level_index] = data
            if overrides:
                self._overrides[num_id] = overrides

    @staticmethod
    def _int_attr(element: Any, name: str) -> int | None:
        """Read an integer XML attribute, returning ``None`` when absent."""
        raw = element.get(name)
        try:
            return int(raw)
        except (TypeError, ValueError):
            return None

    @staticmethod
    def _int_val(element: Any) -> int | None:
        """Read the ``w:val`` attribute of ``element`` as an integer."""
        raw = element.get(qn("w:val"))
        try:
            return int(raw)
        except (TypeError, ValueError):
            return None

    def _read_levels(self, abstract: Any) -> dict[int, dict[str, Any]]:
        """Read every ``w:lvl`` child of an abstract numbering definition."""
        levels: dict[int, dict[str, Any]] = {}
        for lvl in abstract.findall(qn("w:lvl")):
            index = self._int_attr(lvl, qn("w:ilvl"))
            if index is None:
                continue
            levels[index] = self._read_level(lvl)
        return levels

    @staticmethod
    def _read_level(lvl: Any) -> dict[str, Any]:
        """Flatten a single ``w:lvl`` element into a plain dict."""
        data: dict[str, Any] = {}
        num_fmt = lvl.find(qn("w:numFmt"))
        if num_fmt is not None:
            data["numFmt"] = num_fmt.get(qn("w:val")) or "decimal"
        lvl_text = lvl.find(qn("w:lvlText"))
        if lvl_text is not None:
            data["lvlText"] = lvl_text.get(qn("w:val")) or ""
        start = lvl.find(qn("w:start"))
        if start is not None:
            try:
                data["start"] = int(start.get(qn("w:val")))
            except (TypeError, ValueError):
                pass
        # Hanging indent for the level, used when the paragraph does not override it.
        p_pr = lvl.find(qn("w:pPr"))
        if p_pr is not None:
            ind = p_pr.find(qn("w:ind"))
            if ind is not None:
                left = ind.get(qn("w:left")) or ind.get(qn("w:start"))
                hanging = ind.get(qn("w:hanging"))
                if left is not None:
                    try:
                        data["indent_left"] = twips_to_points(int(left))
                    except (TypeError, ValueError):
                        pass
                if hanging is not None:
                    try:
                        data["hanging"] = twips_to_points(int(hanging))
                    except (TypeError, ValueError):
                        pass
        return data

    def resolve(self, num_id: int | None, level: int) -> ListInfo | None:
        """Build a :class:`ListInfo` for ``(num_id, level)``.

        :returns: ``None`` when the numbering definition is unknown, so the
            caller can fall back to style-name heuristics.
        """
        if num_id is None:
            return None
        data: dict[str, Any] = {}
        abstract_id = self._instances.get(num_id)
        if abstract_id is not None:
            levels = self._abstract.get(abstract_id, {})
            data.update(levels.get(level, {}) or levels.get(0, {}))
        data.update(self._overrides.get(num_id, {}).get(level, {}))
        if not data:
            return None

        num_fmt = str(data.get("numFmt", "decimal"))
        level_text = str(data.get("lvlText", "%{0}.".format(level + 1)))
        indent_left = data.get("indent_left")
        hanging = data.get("hanging")

        if num_fmt == "bullet":
            glyph = level_text.strip()[:1] if level_text.strip() else "•"
            return ListInfo(
                list_type=ListType.BULLET,
                level=level,
                num_id=num_id,
                number_format="bullet",
                level_text=level_text,
                bullet_char=_BULLET_GLYPHS.get(glyph, glyph or "•"),
                indent_left=indent_left,
                hanging=hanging,
            )
        if num_fmt == "none":
            return ListInfo(
                list_type=ListType.BULLET,
                level=level,
                num_id=num_id,
                number_format="none",
                level_text="",
                bullet_char="",
                indent_left=indent_left,
                hanging=hanging,
            )
        return ListInfo(
            list_type=ListType.NUMBER,
            level=level,
            num_id=num_id,
            number_format=num_fmt,
            level_text=level_text,
            start=int(data.get("start", 1)),
            indent_left=indent_left,
            hanging=hanging,
        )


class DocxParser:
    """Parse one ``.docx`` file into a :class:`DocumentModel`."""

    def __init__(self, source: str | Path | Any) -> None:
        """
        :param source: a path to a ``.docx`` file, or an already-open
            ``python-docx`` ``Document`` (used by the tests).
        """
        self.source_path: Path | None = None
        self._load_warnings: list[str] = []
        if isinstance(source, (str, Path)):
            self.source_path = Path(source)
            self.document = self._open(self.source_path)
        else:
            self.document = source
        self.numbering = NumberingResolver(self.document)
        self.model = DocumentModel()
        self._style_cache: dict[int, list[Any]] = {}

    # -- loading -----------------------------------------------------------
    def _open(self, path: Path) -> Any:
        """Open a ``.docx`` file, converting library errors into our own."""
        if not path.exists():
            raise ConversionError("input file not found: {0}".format(path))
        if path.is_dir():
            raise ConversionError("expected a file but got a directory: {0}".format(path))
        try:
            return open_document(str(path))
        except PermissionError as exc:
            raise ConversionError(
                "permission denied reading {0}; close it in Word and try again".format(path.name)
            ) from exc
        except Exception as exc:  # noqa: BLE001 - python-docx raises a wide range
            # A relationship pointing at a part that is not in the archive makes
            # python-docx refuse the whole document.  That is usually one lost
            # image in an otherwise fine file, so try again without the dangling
            # references rather than failing the conversion outright.
            repaired = self._repair_package(path)
            if repaired is not None:
                try:
                    document = open_document(repaired)
                except Exception:  # noqa: BLE001 - repair did not help
                    document = None
                if document is not None:
                    logger.warning(
                        "%s contains broken internal references; they were skipped", path.name
                    )
                    self._load_warnings.append(
                        "the document referenced parts that are missing from the archive "
                        "(usually images); they were skipped"
                    )
                    return document
            raise ConversionError(
                "{0} is not a readable .docx file ({1}: {2}). Files saved as .doc or "
                "renamed from another format are not supported.".format(
                    path.name, type(exc).__name__, exc
                )
            ) from exc

    @staticmethod
    def _repair_package(path: Path) -> "io.BytesIO | None":
        """Rebuild the package in memory without relationships to missing parts.

        :returns: a seekable buffer holding the repaired package, or ``None``
            when nothing could be repaired.
        """
        try:
            with zipfile.ZipFile(path) as archive:
                names = set(archive.namelist())
                entries = {name: archive.read(name) for name in names}
        except Exception as exc:  # noqa: BLE001 - not a zip at all
            logger.debug("Cannot repair %s: %s", path.name, exc)
            return None

        changed = False
        for name in list(entries):
            if not name.endswith(".rels"):
                continue
            repaired, dropped = _strip_dangling_relationships(entries[name], name, names)
            if dropped:
                entries[name] = repaired
                changed = True
                logger.debug("Dropped %d dangling relationship(s) from %s", dropped, name)

        if not changed:
            return None

        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as output:
            for name, payload in entries.items():
                output.writestr(name, payload)
        buffer.seek(0)
        return buffer

    # -- entry point -------------------------------------------------------
    def parse(self) -> DocumentModel:
        """Parse the document and return the populated model."""
        self.model = DocumentModel()
        for warning in self._load_warnings:
            self.model.add_warning(warning)
        self._read_defaults()
        self._read_page_setup()
        self._read_metadata()
        self._detect_unsupported()

        body = self.document.element.body
        elements = self._parse_block_container(body, self.document.part)
        self.model.elements = self._group_lists(elements)

        self._read_headers_footers()
        return self.model

    # -- document level ----------------------------------------------------
    def _read_defaults(self) -> None:
        """Read ``w:docDefaults`` for the document's base font and size."""
        try:
            styles_element = self.document.styles.element
        except Exception:  # noqa: BLE001 - defensive
            return
        doc_defaults = styles_element.find(qn("w:docDefaults"))
        if doc_defaults is None:
            return
        rpr_default = doc_defaults.find(qn("w:rPrDefault"))
        if rpr_default is None:
            return
        rpr = rpr_default.find(qn("w:rPr"))
        if rpr is None:
            return
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is not None:
            name = fonts.get(qn("w:ascii")) or fonts.get(qn("w:hAnsi"))
            if name:
                self.model.default_font_name = name
        size = rpr.find(qn("w:sz"))
        if size is not None:
            try:
                # w:sz is in half-points.
                self.model.default_font_size = int(size.get(qn("w:val"))) / 2.0
            except (TypeError, ValueError):
                pass

    def _read_page_setup(self) -> None:
        """Read page geometry from the first section."""
        sections = list(self.document.sections)
        if not sections:
            return
        section = sections[0]
        setup = PageSetup()

        width = _to_points(section.page_width)
        height = _to_points(section.page_height)
        if width:
            setup.width = width
        if height:
            setup.height = height
        for attr, target in (
            ("left_margin", "margin_left"),
            ("right_margin", "margin_right"),
            ("top_margin", "margin_top"),
            ("bottom_margin", "margin_bottom"),
            ("header_distance", "header_distance"),
            ("footer_distance", "footer_distance"),
        ):
            value = _to_points(getattr(section, attr, None))
            if value is not None:
                setattr(setup, target, value)

        # Guard against pathological margins that would leave no content area.
        if setup.margin_left + setup.margin_right >= setup.width:
            self.model.add_warning("horizontal margins exceed the page width; using 1in margins")
            setup.margin_left = setup.margin_right = 72.0
        if setup.margin_top + setup.margin_bottom >= setup.height:
            self.model.add_warning("vertical margins exceed the page height; using 1in margins")
            setup.margin_top = setup.margin_bottom = 72.0

        self.model.page_setup = setup
        if len(sections) > 1:
            self.model.add_warning(
                "document has {0} sections; the first section's page setup is applied to "
                "the whole PDF".format(len(sections))
            )

    def _read_metadata(self) -> None:
        """Copy the document's core properties into the model metadata."""
        try:
            props = self.document.core_properties
        except Exception:  # noqa: BLE001 - defensive
            return
        self.model.metadata = DocumentMetadata(
            title=(props.title or None),
            author=(props.author or None),
            subject=(props.subject or None),
            keywords=(props.keywords or None),
            creator="docx2pdf-cli",
        )

    def _detect_unsupported(self) -> None:
        """Warn about Word features the Python engine cannot reproduce."""
        seen: set[str] = set()
        try:
            iterator = self.document.element.body.iter()
        except Exception:  # noqa: BLE001 - defensive
            return
        for element in iterator:
            tag = element.tag
            if not isinstance(tag, str) or tag in seen:
                continue
            seen.add(tag)
            message = _UNSUPPORTED_TAGS.get(tag)
            if message:
                self.model.add_warning(message)

    # -- block containers --------------------------------------------------
    def _parse_block_container(self, container: Any, part: Any) -> list[DocumentElement]:
        """Parse the paragraphs and tables of a body or table cell, in order."""
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        elements: list[DocumentElement] = []
        for child in container.iterchildren():
            name = _local_name(child.tag)
            if name == "p":
                elements.extend(self._parse_paragraph(Paragraph(child, part), part))
            elif name == "tbl":
                try:
                    elements.append(self._parse_table(Table(child, part), part))
                except Exception as exc:  # noqa: BLE001 - a bad table must not stop us
                    logger.warning("Skipping a table that could not be parsed: %s", exc)
                    self.model.add_warning("a table could not be parsed and was skipped")
            elif name == "sdt":
                # Structured document tag (content control): parse its content.
                content = child.find(qn("w:sdtContent"))
                if content is not None:
                    elements.extend(self._parse_block_container(content, part))
            elif name == "sectPr":
                continue
        return elements

    # -- paragraphs --------------------------------------------------------
    def _parse_paragraph(self, paragraph: Any, part: Any) -> list[DocumentElement]:
        """Parse one ``w:p`` into one or more block elements.

        A single Word paragraph can yield several elements: an inline page
        break splits it in two, and images are lifted out as their own blocks.
        """
        style_name = self._paragraph_style_name(paragraph)
        base = self._paragraph_properties(paragraph, style_name)

        emitted: list[DocumentElement] = []
        current = self._clone_paragraph_shell(base)
        first_chunk = True

        for kind, payload in self._iter_paragraph_content(paragraph, part):
            if kind == "run":
                current.runs.append(payload)
            elif kind == "break":
                emitted.append(current)
                emitted.append(PageBreakElement())
                current = self._clone_paragraph_shell(base)
                current.page_break_before = False
                first_chunk = False
            elif kind == "image":
                payload.alignment = base.alignment or Alignment.LEFT
                if current.runs and not current.is_empty:
                    emitted.append(current)
                    self.model.add_warning(
                        "an image sharing a paragraph with text was moved onto its own line"
                    )
                    current = self._clone_paragraph_shell(base)
                    current.page_break_before = False
                emitted.append(payload)
                first_chunk = False

        # Keep empty paragraphs: in Word they are deliberate vertical spacing.
        if current.runs or first_chunk:
            emitted.append(current)

        if base.page_break_before and emitted:
            first = emitted[0]
            if isinstance(first, ParagraphElement):
                first.page_break_before = True
            else:
                emitted.insert(0, PageBreakElement())
        return emitted

    @staticmethod
    def _clone_paragraph_shell(base: ParagraphElement) -> ParagraphElement:
        """Copy a paragraph's block properties without its runs."""
        return ParagraphElement(
            runs=[],
            style_name=base.style_name,
            alignment=base.alignment,
            indent_left=base.indent_left,
            indent_right=base.indent_right,
            first_line_indent=base.first_line_indent,
            space_before=base.space_before,
            space_after=base.space_after,
            line_spacing=base.line_spacing,
            list_info=base.list_info,
            page_break_before=base.page_break_before,
            outline_level=base.outline_level,
        )

    def _paragraph_style_name(self, paragraph: Any) -> str:
        """Return the paragraph's style name, defaulting to ``Normal``."""
        try:
            style = paragraph.style
            if style is not None and style.name:
                return str(style.name)
        except Exception:  # noqa: BLE001 - broken style references happen
            pass
        return "Normal"

    def _paragraph_properties(self, paragraph: Any, style_name: str) -> ParagraphElement:
        """Build a run-less :class:`ParagraphElement` holding block properties."""
        element = ParagraphElement(style_name=style_name)

        alignment = self._paragraph_prop(paragraph, "alignment")
        if alignment is not None:
            element.alignment = _ALIGNMENT_MAP.get(getattr(alignment, "name", ""), Alignment.LEFT)

        element.indent_left = _to_points(self._paragraph_prop(paragraph, "left_indent")) or 0.0
        element.indent_right = _to_points(self._paragraph_prop(paragraph, "right_indent")) or 0.0
        element.first_line_indent = (
            _to_points(self._paragraph_prop(paragraph, "first_line_indent")) or 0.0
        )
        element.space_before = _to_points(self._paragraph_prop(paragraph, "space_before"))
        element.space_after = _to_points(self._paragraph_prop(paragraph, "space_after"))
        element.page_break_before = bool(self._paragraph_prop(paragraph, "page_break_before"))

        spacing = self._paragraph_prop(paragraph, "line_spacing")
        if isinstance(spacing, Length):
            size = self.model.default_font_size or 11.0
            element.line_spacing = max(0.5, float(spacing.pt) / size)
        elif isinstance(spacing, (int, float)):
            element.line_spacing = float(spacing)

        element.list_info = self._list_info(paragraph, style_name)
        element.outline_level = self._outline_level(style_name)
        return element

    def _paragraph_prop(self, paragraph: Any, attr: str) -> Any:
        """Read a paragraph_format attribute, walking the style chain if unset."""
        try:
            value = getattr(paragraph.paragraph_format, attr, None)
        except Exception:  # noqa: BLE001
            value = None
        if value is not None:
            return value
        for style in self._style_chain(getattr(paragraph, "style", None)):
            try:
                value = getattr(style.paragraph_format, attr, None)
            except Exception:  # noqa: BLE001
                continue
            if value is not None:
                return value
        return None

    def _style_chain(self, style: Any) -> list[Any]:
        """Return ``style`` followed by its base styles, innermost first."""
        if style is None:
            return []
        key = id(style)
        cached = self._style_cache.get(key)
        if cached is not None:
            return cached
        chain: list[Any] = []
        seen: set[int] = set()
        current = style
        while current is not None and id(current) not in seen and len(chain) < 16:
            seen.add(id(current))
            chain.append(current)
            try:
                current = current.base_style
            except Exception:  # noqa: BLE001 - dangling basedOn references
                break
        self._style_cache[key] = chain
        return chain

    @staticmethod
    def _outline_level(style_name: str) -> int | None:
        """Derive a heading depth from a style name, for PDF bookmarks."""
        from .styles import heading_level_for_style

        return heading_level_for_style(style_name)

    def _list_info(self, paragraph: Any, style_name: str) -> ListInfo | None:
        """Determine whether a paragraph is a list item, and how it is numbered."""
        num_id: int | None = None
        level = 0

        p_pr = paragraph._p.find(qn("w:pPr"))
        num_pr = p_pr.find(qn("w:numPr")) if p_pr is not None else None
        if num_pr is None:
            # Numbering may come from the paragraph style rather than the paragraph.
            for style in self._style_chain(getattr(paragraph, "style", None)):
                style_ppr = getattr(style, "element", None)
                if style_ppr is None:
                    continue
                found = style_ppr.find(qn("w:pPr"))
                if found is not None:
                    candidate = found.find(qn("w:numPr"))
                    if candidate is not None:
                        num_pr = candidate
                        break

        if num_pr is not None:
            num_id_el = num_pr.find(qn("w:numId"))
            ilvl_el = num_pr.find(qn("w:ilvl"))
            if num_id_el is not None:
                try:
                    num_id = int(num_id_el.get(qn("w:val")))
                except (TypeError, ValueError):
                    num_id = None
            if ilvl_el is not None:
                try:
                    level = int(ilvl_el.get(qn("w:val")))
                except (TypeError, ValueError):
                    level = 0

        # numId 0 explicitly means "no numbering".
        if num_id == 0:
            return None

        if num_id is not None:
            resolved = self.numbering.resolve(num_id, level)
            if resolved is not None:
                return resolved
            # Referenced but undefined: fall back to a sensible bullet.
            return ListInfo(list_type=ListType.BULLET, level=level, num_id=num_id)

        return self._list_info_from_style(style_name)

    @staticmethod
    def _list_info_from_style(style_name: str) -> ListInfo | None:
        """Detect a list from its style name when no ``w:numPr`` is present."""
        key = "".join(ch for ch in (style_name or "").lower() if ch.isalnum())
        if not key.startswith("list"):
            return None
        if key in ("listparagraph", "list"):
            # "List Paragraph" alone is just an indent style, not a list.
            return None
        suffix = key[4:]
        level = 0
        for index in range(2, 10):
            if suffix.endswith(str(index)):
                level = index - 1
                suffix = suffix[: -len(str(index))]
                break
        if suffix.startswith("number"):
            return ListInfo(
                list_type=ListType.NUMBER,
                level=level,
                number_format="decimal",
                level_text="%{0}.".format(level + 1),
            )
        if suffix.startswith("bullet") or suffix.startswith("continue") or suffix == "":
            return ListInfo(list_type=ListType.BULLET, level=level)
        return None

    # -- paragraph content -------------------------------------------------
    def _iter_paragraph_content(
        self, paragraph: Any, part: Any
    ) -> Iterator[tuple[str, Any]]:
        """Yield ``("run"|"break"|"image", payload)`` in document order.

        Field codes are interpreted here so that ``PAGE``/``NUMPAGES`` in
        headers and footers become the placeholders the renderer understands.
        """
        state = {"instr": "", "collecting": False, "in_result": False, "suppress": False}
        for child in paragraph._p.iterchildren():
            name = _local_name(child.tag)
            if name == "r":
                yield from self._iter_run(child, paragraph, part, None, state)
            elif name == "hyperlink":
                url = self._hyperlink_target(child, part)
                for run_element in child.findall(qn("w:r")):
                    yield from self._iter_run(run_element, paragraph, part, url, state)
            elif name == "fldSimple":
                yield from self._iter_simple_field(child, paragraph, part, state)
            elif name in ("ins", "smartTag", "sdt", "bookmarkStart", "bookmarkEnd", "proofErr"):
                # Accept tracked insertions and unwrap transparent containers.
                container = child.find(qn("w:sdtContent")) if name == "sdt" else child
                if container is None:
                    continue
                for run_element in container.iter(qn("w:r")):
                    yield from self._iter_run(run_element, paragraph, part, None, state)
            elif name == "del":
                # Tracked deletion: the text is not part of the final document.
                self.model.add_warning("tracked deletions were omitted; accept changes in Word "
                                       "for an exact match")

    def _iter_simple_field(
        self, element: Any, paragraph: Any, part: Any, state: dict[str, Any]
    ) -> Iterator[tuple[str, Any]]:
        """Handle ``w:fldSimple`` (a field with its instruction inline)."""
        instruction = (element.get(qn("w:instr")) or "").strip().upper()
        placeholder = self._field_placeholder(instruction)
        if placeholder is not None:
            template = next(
                (r for r in element.findall(qn("w:r"))), None
            )
            run = (
                self._run_element(template, paragraph, None)
                if template is not None
                else RunElement()
            )
            run.text = placeholder
            yield ("run", run)
            return
        for run_element in element.findall(qn("w:r")):
            yield from self._iter_run(run_element, paragraph, part, None, state)

    @staticmethod
    def _field_placeholder(instruction: str) -> str | None:
        """Map a field instruction to a renderer placeholder, if we support it."""
        tokens = instruction.replace("\\", " ").split()
        if not tokens:
            return None
        head = tokens[0].upper()
        if head == "PAGE":
            return "{PAGE}"
        if head == "NUMPAGES":
            return "{NUMPAGES}"
        if head == "SECTIONPAGES":
            return "{NUMPAGES}"
        return None

    def _iter_run(
        self,
        run_element: Any,
        paragraph: Any,
        part: Any,
        hyperlink: str | None,
        state: dict[str, Any],
    ) -> Iterator[tuple[str, Any]]:
        """Yield the content of a single ``w:r`` element."""
        text_parts: list[str] = []

        def flush() -> Iterator[tuple[str, Any]]:
            if text_parts:
                run = self._run_element(run_element, paragraph, hyperlink)
                run.text = "".join(text_parts)
                text_parts.clear()
                yield ("run", run)

        for child in run_element.iterchildren():
            name = _local_name(child.tag)
            if name == "fldChar":
                char_type = child.get(qn("w:fldCharType"))
                if char_type == "begin":
                    state["collecting"] = True
                    state["instr"] = ""
                    state["in_result"] = False
                elif char_type == "separate":
                    state["collecting"] = False
                    state["in_result"] = True
                    placeholder = self._field_placeholder(state["instr"].strip().upper())
                    state["suppress"] = placeholder is not None
                    if placeholder is not None:
                        yield from flush()
                        run = self._run_element(run_element, paragraph, hyperlink)
                        run.text = placeholder
                        yield ("run", run)
                elif char_type == "end":
                    state["collecting"] = False
                    state["in_result"] = False
                    state["suppress"] = False
                    state["instr"] = ""
            elif name == "instrText":
                state["instr"] += child.text or ""
            elif name == "t":
                if state["collecting"] or state["suppress"]:
                    continue
                text_parts.append(child.text or "")
            elif name == "tab":
                text_parts.append("\t")
            elif name == "noBreakHyphen":
                text_parts.append("‑")
            elif name == "softHyphen":
                continue
            elif name == "sym":
                text_parts.append(self._symbol_char(child))
            elif name == "br":
                break_type = child.get(qn("w:type"))
                if break_type == "page":
                    yield from flush()
                    yield ("break", None)
                elif break_type == "column":
                    yield from flush()
                    yield ("break", None)
                else:
                    text_parts.append("\n")
            elif name == "cr":
                text_parts.append("\n")
            elif name in ("drawing", "pict", "object"):
                yield from flush()
                for image in self._extract_images(child, part):
                    yield ("image", image)

        yield from flush()

    @staticmethod
    def _symbol_char(element: Any) -> str:
        """Decode a ``w:sym`` element into a Unicode character."""
        raw = element.get(qn("w:char"))
        if not raw:
            return ""
        try:
            codepoint = int(raw, 16)
        except ValueError:
            return ""
        char = chr(codepoint)
        return _BULLET_GLYPHS.get(char, char)

    def _hyperlink_target(self, element: Any, part: Any) -> str | None:
        """Resolve the URL of a ``w:hyperlink`` element."""
        rel_id = element.get(qn("r:id"))
        if rel_id:
            try:
                return part.rels[rel_id].target_ref
            except Exception:  # noqa: BLE001 - broken relationship
                self.model.add_warning("a hyperlink target could not be resolved")
                return None
        anchor = element.get(qn("w:anchor"))
        if anchor:
            return "#" + anchor
        return None

    # -- run formatting ----------------------------------------------------
    def _run_element(self, run_element: Any, paragraph: Any, hyperlink: str | None) -> RunElement:
        """Build a :class:`RunElement` with fully resolved character formatting."""
        from docx.text.run import Run

        run = Run(run_element, paragraph)
        element = RunElement(hyperlink=hyperlink)

        element.bold = bool(self._run_prop(run, paragraph, "bold"))
        element.italic = bool(self._run_prop(run, paragraph, "italic"))
        element.underline = bool(self._run_prop(run, paragraph, "underline"))
        element.strike = bool(self._run_prop(run, paragraph, "strike"))
        element.all_caps = bool(self._run_prop(run, paragraph, "all_caps"))
        element.small_caps = bool(self._run_prop(run, paragraph, "small_caps"))
        element.superscript = bool(self._run_prop(run, paragraph, "superscript"))
        element.subscript = bool(self._run_prop(run, paragraph, "subscript"))

        name = self._run_prop(run, paragraph, "name")
        element.font_name = str(name) if name else None

        size = self._run_prop(run, paragraph, "size")
        size_pt = _to_points(size)
        if size_pt:
            element.font_size = size_pt

        element.color = self._run_color(run, paragraph)
        element.highlight = self._run_highlight(run, paragraph)

        if hyperlink and element.color is None:
            element.color = _THEME_COLORS["HYPERLINK"]
            element.underline = True
        return element

    def _run_prop(self, run: Any, paragraph: Any, attr: str) -> Any:
        """Read a font attribute, resolving through character and paragraph styles."""
        try:
            value = getattr(run.font, attr, None)
        except Exception:  # noqa: BLE001
            value = None
        if value is not None:
            return value

        for source in (getattr(run, "style", None), getattr(paragraph, "style", None)):
            for style in self._style_chain(source):
                try:
                    value = getattr(style.font, attr, None)
                except Exception:  # noqa: BLE001 - styles without a font element
                    continue
                if value is not None:
                    return value
        return None

    def _run_color(self, run: Any, paragraph: Any) -> str | None:
        """Resolve a run's text colour to an ``RRGGBB`` string."""
        for source in (run, *self._style_chain(getattr(run, "style", None)),
                       *self._style_chain(getattr(paragraph, "style", None))):
            try:
                color = source.font.color
            except Exception:  # noqa: BLE001
                continue
            if color is None:
                continue
            try:
                if color.rgb is not None:
                    return str(color.rgb).upper()
            except Exception:  # noqa: BLE001 - theme colours raise here
                pass
            try:
                theme = color.theme_color
            except Exception:  # noqa: BLE001
                theme = None
            if theme is not None:
                mapped = _THEME_COLORS.get(getattr(theme, "name", ""), None)
                if mapped:
                    return mapped
        return None

    def _run_highlight(self, run: Any, paragraph: Any) -> str | None:
        """Resolve a run's highlight colour to an ``RRGGBB`` string."""
        value = self._run_prop(run, paragraph, "highlight_color")
        if value is None:
            return None
        return _HIGHLIGHT_COLORS.get(getattr(value, "name", ""), None)

    # -- images ------------------------------------------------------------
    def _extract_images(self, element: Any, part: Any) -> list[ImageElement]:
        """Pull every embedded raster image out of a drawing/picture element."""
        images: list[ImageElement] = []

        if element.find(qn("wp:anchor")) is not None:
            self.model.add_warning(
                "floating images were placed inline; text will not wrap around them"
            )

        width, height = self._drawing_extent(element)

        rel_ids: list[str] = []
        for blip in element.iter("{%s}blip" % NS_A):
            rel_id = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
            if rel_id:
                rel_ids.append(rel_id)
        for imagedata in element.iter("{%s}imagedata" % NS_V):
            rel_id = imagedata.get(qn("r:id"))
            if rel_id:
                rel_ids.append(rel_id)

        for rel_id in rel_ids:
            image = self._image_from_relationship(rel_id, part, width, height)
            if image is not None:
                images.append(image)

        if not images and element.find(qn("w:object")) is not None:
            self.model.add_warning("an embedded object could not be rendered")
        return images

    def _image_from_relationship(
        self, rel_id: str, part: Any, width: float | None, height: float | None
    ) -> ImageElement | None:
        """Load image bytes for a relationship id, warning if it is broken."""
        try:
            image_part = part.related_parts[rel_id]
        except (KeyError, AttributeError, ValueError):
            logger.warning("Image relationship %s is missing from the package", rel_id)
            self.model.add_warning("an image was missing from the document and was skipped")
            return None
        try:
            blob = image_part.blob
        except Exception as exc:  # noqa: BLE001 - unreadable part
            logger.warning("Could not read image %s: %s", rel_id, exc)
            self.model.add_warning("an image could not be read and was skipped")
            return None
        if not blob:
            self.model.add_warning("an image was empty and was skipped")
            return None

        name = str(getattr(image_part, "partname", rel_id))
        content_type = str(getattr(image_part, "content_type", ""))
        if content_type in ("image/x-emf", "image/x-wmf", "image/emf", "image/wmf"):
            self.model.add_warning(
                "EMF/WMF vector images cannot be rendered by the Python engine and were skipped"
            )
            return None
        return ImageElement(
            data=blob,
            width=width,
            height=height,
            name=name,
            content_type=content_type,
        )

    @staticmethod
    def _drawing_extent(element: Any) -> tuple[float | None, float | None]:
        """Read the authored display size of a drawing, in points."""
        for extent in element.iter("{%s}extent" % NS_WP):
            try:
                width = emu_to_points(int(extent.get("cx")))
                height = emu_to_points(int(extent.get("cy")))
            except (TypeError, ValueError):
                continue
            if width and height:
                return (width, height)
        for ext in element.iter("{%s}ext" % NS_A):
            try:
                width = emu_to_points(int(ext.get("cx")))
                height = emu_to_points(int(ext.get("cy")))
            except (TypeError, ValueError):
                continue
            if width and height:
                return (width, height)
        return (None, None)

    # -- tables ------------------------------------------------------------
    def _parse_table(self, table: Any, part: Any) -> TableElement:
        """Parse a ``w:tbl`` into a rectangular grid with span information."""
        tbl = table._tbl
        col_widths = self._table_column_widths(tbl)
        n_cols = len(col_widths) if col_widths else 0

        rows_xml = tbl.findall(qn("w:tr"))
        if not n_cols:
            n_cols = max(
                (sum(self._grid_span(tc) for tc in row.findall(qn("w:tc"))) for row in rows_xml),
                default=1,
            )

        grid: list[list[CellElement]] = []
        origins: dict[tuple[int, int], CellElement] = {}
        header_rows = 0

        for row_index, row_xml in enumerate(rows_xml):
            row_props = row_xml.find(qn("w:trPr"))
            if row_props is not None and row_props.find(qn("w:tblHeader")) is not None:
                if row_index == header_rows:
                    header_rows += 1

            row: list[CellElement | None] = [None] * n_cols
            column = 0
            for cell_xml in row_xml.findall(qn("w:tc")):
                while column < n_cols and row[column] is not None:
                    column += 1
                span = self._grid_span(cell_xml)
                if column >= n_cols:
                    # The row declares more cells than the grid: widen it.
                    extra = column + span - n_cols
                    n_cols += extra
                    row.extend([None] * extra)
                    for previous in grid:
                        previous.extend(CellElement() for _ in range(extra))
                    if col_widths:
                        col_widths.extend([col_widths[-1]] * extra)

                merge = self._vertical_merge(cell_xml)
                if merge == "continue" and row_index > 0:
                    origin = origins.get((row_index - 1, column))
                    if origin is not None:
                        origin.row_span += 1
                    for offset in range(span):
                        if column + offset < n_cols:
                            row[column + offset] = CellElement(is_span_continuation=True)
                            if origin is not None:
                                origins[(row_index, column + offset)] = origin
                else:
                    cell = CellElement(
                        elements=self._parse_block_container(cell_xml, part),
                        col_span=span,
                        background=self._cell_shading(cell_xml),
                        valign=self._cell_valign(cell_xml),
                    )
                    row[column] = cell
                    origins[(row_index, column)] = cell
                    for offset in range(1, span):
                        if column + offset < n_cols:
                            row[column + offset] = CellElement(is_span_continuation=True)
                            origins[(row_index, column + offset)] = cell
                column += span

            grid.append([cell if cell is not None else CellElement() for cell in row])

        style_name = "Table Grid"
        try:
            if table.style is not None and table.style.name:
                style_name = str(table.style.name)
        except Exception:  # noqa: BLE001 - missing style definition
            pass

        return TableElement(
            rows=grid,
            col_widths=col_widths or None,
            style_name=style_name,
            has_borders=self._table_has_borders(tbl, style_name),
            header_rows=header_rows,
        )

    @staticmethod
    def _grid_span(cell_xml: Any) -> int:
        """Number of grid columns a ``w:tc`` spans."""
        properties = cell_xml.find(qn("w:tcPr"))
        if properties is None:
            return 1
        span = properties.find(qn("w:gridSpan"))
        if span is None:
            return 1
        try:
            return max(1, int(span.get(qn("w:val"))))
        except (TypeError, ValueError):
            return 1

    @staticmethod
    def _vertical_merge(cell_xml: Any) -> str | None:
        """Return ``"restart"``, ``"continue"`` or ``None`` for a cell's vMerge."""
        properties = cell_xml.find(qn("w:tcPr"))
        if properties is None:
            return None
        merge = properties.find(qn("w:vMerge"))
        if merge is None:
            return None
        value = merge.get(qn("w:val"))
        return "restart" if value == "restart" else "continue"

    @staticmethod
    def _cell_shading(cell_xml: Any) -> str | None:
        """Read a cell's background fill colour."""
        properties = cell_xml.find(qn("w:tcPr"))
        if properties is None:
            return None
        shading = properties.find(qn("w:shd"))
        if shading is None:
            return None
        fill = shading.get(qn("w:fill"))
        if not fill or fill.lower() in ("auto", "ffffff"):
            return None
        return fill.upper()

    @staticmethod
    def _cell_valign(cell_xml: Any) -> VerticalAlignment:
        """Read a cell's vertical alignment."""
        properties = cell_xml.find(qn("w:tcPr"))
        if properties is None:
            return VerticalAlignment.TOP
        valign = properties.find(qn("w:vAlign"))
        if valign is None:
            return VerticalAlignment.TOP
        value = (valign.get(qn("w:val")) or "top").lower()
        if value == "center":
            return VerticalAlignment.MIDDLE
        if value == "bottom":
            return VerticalAlignment.BOTTOM
        return VerticalAlignment.TOP

    @staticmethod
    def _table_column_widths(tbl: Any) -> list[float]:
        """Read column widths from ``w:tblGrid``, in points."""
        grid = tbl.find(qn("w:tblGrid"))
        if grid is None:
            return []
        widths: list[float] = []
        for col in grid.findall(qn("w:gridCol")):
            try:
                widths.append(twips_to_points(int(col.get(qn("w:w")))) or 0.0)
            except (TypeError, ValueError):
                widths.append(0.0)
        return widths if any(widths) else []

    @staticmethod
    def _table_has_borders(tbl: Any, style_name: str) -> bool:
        """Decide whether to stroke this table's cell borders."""
        properties = tbl.find(qn("w:tblPr"))
        if properties is not None:
            borders = properties.find(qn("w:tblBorders"))
            if borders is not None:
                for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    child = borders.find(qn("w:" + edge))
                    if child is not None and (child.get(qn("w:val")) or "none") not in (
                        "none",
                        "nil",
                    ):
                        return True
                return False
        key = "".join(ch for ch in (style_name or "").lower() if ch.isalnum())
        if key in ("tablenormal", "normaltable", "plaintable", ""):
            return False
        return True

    # -- headers and footers ----------------------------------------------
    def _read_headers_footers(self) -> None:
        """Parse the first section's primary header and footer."""
        sections = list(self.document.sections)
        if not sections:
            return
        section = sections[0]

        for kind in ("header", "footer"):
            try:
                part_wrapper = getattr(section, kind)
            except Exception:  # noqa: BLE001
                continue
            if part_wrapper is None:
                continue
            try:
                if getattr(part_wrapper, "is_linked_to_previous", False):
                    continue
            except Exception:  # noqa: BLE001
                pass

            paragraphs: list[ParagraphElement] = []
            try:
                source_paragraphs = list(part_wrapper.paragraphs)
                part = part_wrapper.part
            except Exception as exc:  # noqa: BLE001
                logger.debug("Could not read %s: %s", kind, exc)
                continue

            for paragraph in source_paragraphs:
                for element in self._parse_paragraph(paragraph, part):
                    if isinstance(element, ParagraphElement):
                        paragraphs.append(element)

            element = HeaderFooterElement(paragraphs=paragraphs, kind=kind)
            if not element.is_empty:
                setattr(self.model, kind, element)

            if self._has_distinct_first_or_even(section, kind):
                self.model.add_warning(
                    "different first-page/even-page {0}s are not supported; the primary "
                    "{0} is used on every page".format(kind)
                )

    @staticmethod
    def _has_distinct_first_or_even(section: Any, kind: str) -> bool:
        """True when the section defines distinct first/even header or footer."""
        for prefix in ("first_page_", "even_page_"):
            candidate = getattr(section, prefix + kind, None)
            if candidate is None:
                continue
            try:
                if not candidate.is_linked_to_previous:
                    return True
            except Exception:  # noqa: BLE001
                continue
        return False

    # -- list grouping -----------------------------------------------------
    @staticmethod
    def _group_lists(elements: Iterable[DocumentElement]) -> list[DocumentElement]:
        """Collapse consecutive list paragraphs into :class:`ListElement` groups.

        A group ends at the first non-list element or when the numbering
        instance changes, which is what makes ``1. 2. 3.`` restart correctly
        after an intervening heading.
        """
        grouped: list[DocumentElement] = []
        current: ListElement | None = None

        for element in elements:
            is_item = isinstance(element, ParagraphElement) and element.list_info is not None
            if is_item:
                num_id = element.list_info.num_id  # type: ignore[union-attr]
                if current is None or current.num_id != num_id:
                    current = ListElement(items=[], num_id=num_id)
                    grouped.append(current)
                current.items.append(element)
                continue

            # A blank paragraph between two list items does not break the list.
            if (
                current is not None
                and isinstance(element, ParagraphElement)
                and element.is_empty
            ):
                continue

            current = None
            grouped.append(element)
        return grouped


def parse_docx(source: str | Path | Any) -> DocumentModel:
    """Parse a ``.docx`` file into a :class:`DocumentModel`.

    :raises ConversionError: when the file is missing, unreadable or corrupt.
    """
    return DocxParser(source).parse()
