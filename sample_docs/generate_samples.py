"""Generate the sample ``.docx`` documents used for manual checks and tests.

Run it directly to fill this directory:

.. code-block:: console

    python sample_docs/generate_samples.py            # writes next to this file
    python sample_docs/generate_samples.py /tmp/docs   # writes elsewhere

The builders are also imported by ``tests/conftest.py``, so the test-suite and
the demo files never drift apart.
"""

from __future__ import annotations

import io
import sys
from pathlib import Path
from typing import Callable

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

__all__ = [
    "SAMPLES",
    "generate_all",
    "make_png",
    "add_page_number_field",
    "add_hyperlink",
]


# --------------------------------------------------------------------------
# Low-level helpers
# --------------------------------------------------------------------------
def make_png(
    width: int = 320,
    height: int = 200,
    color: tuple[int, int, int] = (70, 114, 196),
    label: str = "",
) -> bytes:
    """Build a small PNG in memory so the samples need no binary assets.

    Falls back to a hand-assembled 1x1 PNG if Pillow is unavailable.
    """
    try:
        from PIL import Image, ImageDraw
    except ImportError:  # pragma: no cover - Pillow is a hard dependency
        return (
            b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
            b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc```\x00\x00"
            b"\x00\x04\x00\x01\xf6\x178U\x00\x00\x00\x00IEND\xaeB`\x82"
        )

    image = Image.new("RGB", (width, height), color)
    draw = ImageDraw.Draw(image)
    draw.rectangle([(0, 0), (width - 1, height - 1)], outline=(255, 255, 255), width=3)
    draw.line([(0, 0), (width, height)], fill=(255, 255, 255), width=2)
    draw.line([(0, height), (width, 0)], fill=(255, 255, 255), width=2)
    if label:
        draw.text((10, 10), label, fill=(255, 255, 255))

    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    return buffer.getvalue()


def add_page_number_field(paragraph, template: str = "Page {PAGE} of {NUMPAGES}") -> None:
    """Insert real ``PAGE``/``NUMPAGES`` fields into a paragraph.

    ``python-docx`` has no API for field codes, so the ``w:fldChar`` run
    structure is assembled by hand -- the same structure Word itself writes.
    """
    remaining = template
    for token, instruction in (("{PAGE}", "PAGE"), ("{NUMPAGES}", "NUMPAGES")):
        while token in remaining:
            head, _, remaining = remaining.partition(token)
            if head:
                paragraph.add_run(head)
            _append_field(paragraph, instruction)
    if remaining:
        paragraph.add_run(remaining)


def _append_field(paragraph, instruction: str) -> None:
    """Append one complete ``begin/instrText/separate/result/end`` field."""
    run = paragraph.add_run()

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " {0} ".format(instruction)

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")

    # Word stores a cached result so the field renders before it is updated.
    cached = OxmlElement("w:t")
    cached.text = "1"

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")

    for child in (begin, instr, separate, cached, end):
        run._r.append(child)


def add_hyperlink(paragraph, url: str, text: str) -> None:
    """Add a real external hyperlink (``python-docx`` has no helper for this)."""
    part = paragraph.part
    rel_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )

    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rel_id)

    run = OxmlElement("w:r")
    properties = OxmlElement("w:rPr")

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    properties.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    properties.append(underline)

    run.append(properties)

    text_element = OxmlElement("w:t")
    text_element.text = text
    run.append(text_element)

    link.append(run)
    paragraph._p.append(link)


def _picture(document, data: bytes, width: Inches | None = None):
    """Insert a PNG from memory as a picture."""
    return document.add_picture(io.BytesIO(data), width=width)


# --------------------------------------------------------------------------
# Sample builders
# --------------------------------------------------------------------------
def build_simple(path: Path) -> Path:
    """A short, plain document: a heading and a few paragraphs."""
    document = Document()
    document.add_heading("Quarterly Report", level=0)
    document.add_paragraph("Prepared by the Documentation Team.")
    document.add_heading("Summary", level=1)
    document.add_paragraph(
        "This document exercises the most common Word features so that the "
        "conversion output can be checked at a glance."
    )
    document.add_paragraph("A second paragraph follows the first.")
    document.save(str(path))
    return path


def build_formatting(path: Path) -> Path:
    """Every run-level formatting feature the parser claims to support."""
    document = Document()
    document.add_heading("Run formatting", level=1)

    paragraph = document.add_paragraph()
    paragraph.add_run("Plain. ")
    paragraph.add_run("Bold. ").bold = True
    paragraph.add_run("Italic. ").italic = True
    paragraph.add_run("Underlined. ").underline = True

    struck = paragraph.add_run("Struck through. ")
    struck.font.strike = True

    colored = paragraph.add_run("Coloured. ")
    colored.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

    sized = paragraph.add_run("Large. ")
    sized.font.size = Pt(18)

    named = paragraph.add_run("Courier New. ")
    named.font.name = "Courier New"

    superscript = paragraph.add_run("super")
    superscript.font.superscript = True
    paragraph.add_run(" and ")
    subscript = paragraph.add_run("sub")
    subscript.font.subscript = True
    paragraph.add_run("script.")

    document.add_heading("Alignment", level=1)
    for alignment, label in (
        (WD_ALIGN_PARAGRAPH.LEFT, "Left aligned."),
        (WD_ALIGN_PARAGRAPH.CENTER, "Centre aligned."),
        (WD_ALIGN_PARAGRAPH.RIGHT, "Right aligned."),
        (WD_ALIGN_PARAGRAPH.JUSTIFY, "Justified. " * 12),
    ):
        aligned = document.add_paragraph(label)
        aligned.alignment = alignment

    document.add_heading("Hyperlink", level=1)
    link_paragraph = document.add_paragraph("Visit ")
    add_hyperlink(link_paragraph, "https://www.libreoffice.org/", "the LibreOffice site")
    link_paragraph.add_run(" for the optional high-fidelity engine.")

    document.save(str(path))
    return path


def build_lists(path: Path) -> Path:
    """Bulleted and numbered lists, including nested levels."""
    document = Document()
    document.add_heading("Bulleted list", level=1)
    for item in ("First bullet", "Second bullet", "Third bullet"):
        document.add_paragraph(item, style="List Bullet")
    document.add_paragraph("Nested bullet", style="List Bullet 2")

    document.add_heading("Numbered list", level=1)
    for item in ("First step", "Second step", "Third step"):
        document.add_paragraph(item, style="List Number")
    document.add_paragraph("Nested step", style="List Number 2")

    document.add_heading("Mixed content", level=1)
    document.add_paragraph("A paragraph between the lists.")
    document.add_paragraph("A restarted list item", style="List Number")

    document.save(str(path))
    return path


def build_tables(path: Path) -> Path:
    """Tables with a header row, shading and merged cells."""
    document = Document()
    document.add_heading("Simple table", level=1)

    table = document.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    headers = ("Region", "Units", "Revenue")
    for index, title in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = title
        cell.paragraphs[0].runs[0].bold = True
    data = (("North", "1,204", "$48,160"), ("South", "987", "$39,480"))
    for row_index, row_data in enumerate(data, start=1):
        for col_index, value in enumerate(row_data):
            table.rows[row_index].cells[col_index].text = value

    document.add_heading("Merged cells", level=1)
    merged = document.add_table(rows=3, cols=3)
    merged.style = "Table Grid"
    merged.rows[0].cells[0].merge(merged.rows[0].cells[2]).text = "Spans all three columns"
    merged.rows[1].cells[0].merge(merged.rows[2].cells[0]).text = "Spans two rows"
    merged.rows[1].cells[1].text = "B2"
    merged.rows[1].cells[2].text = "C2"
    merged.rows[2].cells[1].text = "B3"
    merged.rows[2].cells[2].text = "C3"

    document.save(str(path))
    return path


def build_images(path: Path) -> Path:
    """A document containing images at several sizes."""
    document = Document()
    document.add_heading("Images", level=1)
    document.add_paragraph("A sized image:")
    _picture(document, make_png(400, 250, (70, 114, 196), "sized"), Inches(3.0))
    document.add_paragraph("An unsized image (its intrinsic size is used):")
    _picture(document, make_png(200, 120, (112, 173, 71), "intrinsic"))
    document.save(str(path))
    return path


def build_images_only(path: Path) -> Path:
    """Edge case: a document whose entire body is images."""
    document = Document()
    for index, color in enumerate(((196, 89, 73), (112, 173, 71), (70, 114, 196)), start=1):
        _picture(document, make_png(300, 180, color, "image {0}".format(index)), Inches(2.5))
    document.save(str(path))
    return path


def build_headers_footers(path: Path) -> Path:
    """Headers and footers with tab stops and live page-number fields."""
    document = Document()
    section = document.sections[0]

    header = section.header.paragraphs[0]
    header.text = "docx2pdf-cli\tSample document\tInternal"

    footer = section.footer.paragraphs[0]
    footer.text = ""
    add_page_number_field(footer, "Page {PAGE} of {NUMPAGES}")

    document.add_heading("Page one", level=1)
    document.add_paragraph("The header and footer should appear on every page.")
    document.add_page_break()
    document.add_heading("Page two", level=1)
    document.add_paragraph("This is the second page.")
    document.save(str(path))
    return path


def build_page_breaks(path: Path) -> Path:
    """Explicit page breaks, both as a break run and as page-break-before."""
    document = Document()
    document.add_heading("First page", level=1)
    document.add_paragraph("Content before the break.")

    paragraph = document.add_paragraph()
    paragraph.add_run("Text, then a break.").add_break(WD_BREAK.PAGE)
    paragraph.add_run("Text after the break, on the next page.")

    document.add_heading("Third page", level=1).paragraph_format.page_break_before = True
    document.add_paragraph("This heading forced a page break before itself.")
    document.save(str(path))
    return path


def build_unicode(path: Path) -> Path:
    """Non-ASCII text across several scripts."""
    document = Document()
    document.add_heading("Unicode", level=1)
    samples = {
        "Latin (accents)": "Ærøskøbing, naïve café, Bâle, Ångström, ¿Cómo está?",
        "Greek": "Ο σκύλος τρέχει γρήγορα.",
        "Cyrillic": "Быстрая коричневая лиса.",
        "Symbols": "α β γ · † ‡ € £ ¥ → ⇒ ≤ ≥ ≠ ∞ ✓ ✗ • ▪ ° ± ×",
        "Punctuation": "“Curly quotes”, em—dash, ellipsis…, non-breaking space.",
        "CJK": "日本語のテキスト / 中文文本 / 한국어 텍스트",
        "Emoji": "★ ☆ ♥ ♦ ♣ ♠",
    }
    for label, text in samples.items():
        paragraph = document.add_paragraph()
        paragraph.add_run("{0}: ".format(label)).bold = True
        paragraph.add_run(text)
    document.save(str(path))
    return path


def build_long_paragraphs(path: Path) -> Path:
    """Edge case: paragraphs long enough to span multiple pages."""
    document = Document()
    document.add_heading("Long paragraphs", level=1)
    sentence = (
        "This sentence exists purely to make the paragraph long enough that it "
        "must break across several lines and, eventually, across pages. "
    )
    for index in range(4):
        document.add_paragraph("Paragraph {0}. ".format(index + 1) + sentence * 40)
    document.add_paragraph("A" * 2000)  # one unbroken "word"
    document.save(str(path))
    return path


def build_empty(path: Path) -> Path:
    """Edge case: a document with no content at all."""
    Document().save(str(path))
    return path


def build_landscape(path: Path) -> Path:
    """A landscape document with custom margins."""
    document = Document()
    section = document.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    for attribute in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, attribute, Inches(0.5))

    document.add_heading("Landscape", level=1)
    document.add_paragraph("This document is wider than it is tall.")
    table = document.add_table(rows=2, cols=6)
    table.style = "Table Grid"
    for index in range(6):
        table.rows[0].cells[index].text = "Column {0}".format(index + 1)
        table.rows[1].cells[index].text = str((index + 1) * 100)
    document.save(str(path))
    return path


def build_kitchen_sink(path: Path) -> Path:
    """One document containing every supported feature, for eyeball checks."""
    document = Document()
    section = document.sections[0]
    section.header.paragraphs[0].text = "Kitchen sink\tdocx2pdf-cli"
    add_page_number_field(section.footer.paragraphs[0], "Page {PAGE} of {NUMPAGES}")

    document.add_heading("Kitchen Sink", level=0)
    document.add_paragraph("Every supported feature, in one document.").italic = True

    for level in range(1, 7):
        document.add_heading("Heading level {0}".format(level), level=level)
        document.add_paragraph("Body text under heading {0}.".format(level))

    document.add_heading("Formatting", level=1)
    paragraph = document.add_paragraph()
    paragraph.add_run("Bold ").bold = True
    paragraph.add_run("italic ").italic = True
    paragraph.add_run("underline ").underline = True
    highlighted = paragraph.add_run("highlighted")
    try:
        from docx.enum.text import WD_COLOR_INDEX

        highlighted.font.highlight_color = WD_COLOR_INDEX.YELLOW
    except Exception:  # noqa: BLE001 - pragma: no cover
        pass

    document.add_heading("Lists", level=1)
    for item in ("Alpha", "Beta", "Gamma"):
        document.add_paragraph(item, style="List Bullet")
    for item in ("One", "Two", "Three"):
        document.add_paragraph(item, style="List Number")

    document.add_heading("Table", level=1)
    table = document.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    for row_index in range(3):
        for col_index in range(3):
            table.rows[row_index].cells[col_index].text = "R{0}C{1}".format(
                row_index + 1, col_index + 1
            )

    document.add_heading("Image", level=1)
    _picture(document, make_png(360, 220, (112, 173, 71), "kitchen sink"), Inches(3.0))

    document.add_page_break()
    document.add_heading("After the page break", level=1)
    document.add_paragraph("Ünïcödé: Ο σκύλος, Быстрая, 日本語, ✓ ✗ € →")

    document.save(str(path))
    return path


#: Every sample, keyed by output filename stem.
SAMPLES: dict[str, Callable[[Path], Path]] = {
    "simple": build_simple,
    "formatting": build_formatting,
    "lists": build_lists,
    "tables": build_tables,
    "images": build_images,
    "images_only": build_images_only,
    "headers_footers": build_headers_footers,
    "page_breaks": build_page_breaks,
    "unicode": build_unicode,
    "long_paragraphs": build_long_paragraphs,
    "empty": build_empty,
    "landscape": build_landscape,
    "kitchen_sink": build_kitchen_sink,
}


def generate_all(output_dir: Path | str | None = None) -> list[Path]:
    """Write every sample document into ``output_dir``.

    :param output_dir: destination; defaults to this file's directory.
    :returns: the paths written, in name order.
    """
    directory = Path(output_dir) if output_dir else Path(__file__).parent
    directory.mkdir(parents=True, exist_ok=True)

    written: list[Path] = []
    for name, builder in SAMPLES.items():
        target = directory / "{0}.docx".format(name)
        written.append(builder(target))
    return written


def main(argv: list[str] | None = None) -> int:
    """Entry point for ``python sample_docs/generate_samples.py``."""
    argv = list(sys.argv[1:] if argv is None else argv)
    destination = Path(argv[0]) if argv else Path(__file__).parent
    paths = generate_all(destination)
    for path in paths:
        print("wrote {0}".format(path))
    print("\n{0} sample document(s) written to {1}".format(len(paths), destination))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
