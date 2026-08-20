"""Word style and font mapping for the pure-Python rendering engine.

Two jobs live here:

1. **Fonts.**  ``reportlab``'s built-in Base-14 fonts only cover Latin-1, which
   is not enough for a converter that must handle arbitrary Word documents.
   :func:`register_fonts` indexes the system font directories once and
   registers whichever Unicode-capable TrueType families it finds, always
   keeping the Vera family shipped inside ``reportlab`` as a last resort.

2. **Styles.**  :func:`build_stylesheet` produces ``ParagraphStyle`` objects
   approximating Word's built-in styles.  These are only defaults: anything the
   document states explicitly is applied on top by the renderer.
"""

from __future__ import annotations

import logging
import os
import platform
import unicodedata
from functools import lru_cache
from pathlib import Path

from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

from .models import Alignment, PageSetup

__all__ = [
    "register_fonts",
    "resolve_font",
    "font_supports_char",
    "find_font_for_char",
    "build_stylesheet",
    "normalize_style_name",
    "map_style_name",
    "alignment_to_reportlab",
    "heading_level_for_style",
    "DEFAULT_FONT_FAMILY",
]

logger = logging.getLogger("docx2pdf.styles")

#: Family used when a document's requested font is not installed.
DEFAULT_FONT_FAMILY = "Helvetica"

#: Base-14 fonts, keyed by (bold, italic).
_BASE14 = {
    "helvetica": {
        (False, False): "Helvetica",
        (True, False): "Helvetica-Bold",
        (False, True): "Helvetica-Oblique",
        (True, True): "Helvetica-BoldOblique",
    },
    "times": {
        (False, False): "Times-Roman",
        (True, False): "Times-Bold",
        (False, True): "Times-Italic",
        (True, True): "Times-BoldItalic",
    },
    "courier": {
        (False, False): "Courier",
        (True, False): "Courier-Bold",
        (False, True): "Courier-Oblique",
        (True, True): "Courier-BoldOblique",
    },
    "symbol": {key: "Symbol" for key in ((False, False), (True, False), (False, True), (True, True))},
    "zapfdingbats": {
        key: "ZapfDingbats"
        for key in ((False, False), (True, False), (False, True), (True, True))
    },
}

#: TrueType families we try to register, as
#: ``family key -> (registered name, (regular, bold, italic, bold-italic))``.
#: Filenames are matched case-insensitively against the font index.
_TTF_FAMILIES: dict[str, tuple[str, tuple[str, str, str, str]]] = {
    "dejavusans": ("DejaVuSans", ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf",
                                  "DejaVuSans-Oblique.ttf", "DejaVuSans-BoldOblique.ttf")),
    "dejavuserif": ("DejaVuSerif", ("DejaVuSerif.ttf", "DejaVuSerif-Bold.ttf",
                                    "DejaVuSerif-Italic.ttf", "DejaVuSerif-BoldItalic.ttf")),
    "dejavusansmono": ("DejaVuSansMono", ("DejaVuSansMono.ttf", "DejaVuSansMono-Bold.ttf",
                                          "DejaVuSansMono-Oblique.ttf",
                                          "DejaVuSansMono-BoldOblique.ttf")),
    "liberationsans": ("LiberationSans", ("LiberationSans-Regular.ttf", "LiberationSans-Bold.ttf",
                                          "LiberationSans-Italic.ttf",
                                          "LiberationSans-BoldItalic.ttf")),
    "liberationserif": ("LiberationSerif", ("LiberationSerif-Regular.ttf",
                                            "LiberationSerif-Bold.ttf",
                                            "LiberationSerif-Italic.ttf",
                                            "LiberationSerif-BoldItalic.ttf")),
    "arial": ("Arial", ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf")),
    "calibri": ("Calibri", ("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf")),
    "cambria": ("Cambria", ("cambria.ttc", "cambriab.ttf", "cambriai.ttf", "cambriaz.ttf")),
    "timesnewroman": ("TimesNewRoman", ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf")),
    "couriernew": ("CourierNew", ("cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf")),
    "georgia": ("Georgia", ("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf")),
    "verdana": ("Verdana", ("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf")),
    "tahoma": ("Tahoma", ("tahoma.ttf", "tahomabd.ttf", "tahoma.ttf", "tahomabd.ttf")),
    "segoeui": ("SegoeUI", ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf")),
    "notosans": ("NotoSans", ("NotoSans-Regular.ttf", "NotoSans-Bold.ttf",
                              "NotoSans-Italic.ttf", "NotoSans-BoldItalic.ttf")),
    "vera": ("Vera", ("Vera.ttf", "VeraBd.ttf", "VeraIt.ttf", "VeraBI.ttf")),
}

#: Word font name (normalised) -> family key, in preference order.
_FONT_ALIASES: dict[str, tuple[str, ...]] = {
    "calibri": ("calibri", "carlito", "liberationsans", "dejavusans", "arial", "helvetica"),
    "calibrilight": ("calibri", "liberationsans", "dejavusans", "arial", "helvetica"),
    "arial": ("arial", "liberationsans", "dejavusans", "helvetica"),
    "helvetica": ("helvetica",),
    "arialnarrow": ("arial", "liberationsans", "dejavusans", "helvetica"),
    "segoeui": ("segoeui", "arial", "dejavusans", "helvetica"),
    "verdana": ("verdana", "dejavusans", "helvetica"),
    "tahoma": ("tahoma", "verdana", "dejavusans", "helvetica"),
    "timesnewroman": ("timesnewroman", "liberationserif", "dejavuserif", "times"),
    "times": ("timesnewroman", "liberationserif", "dejavuserif", "times"),
    "cambria": ("cambria", "timesnewroman", "liberationserif", "dejavuserif", "times"),
    "georgia": ("georgia", "timesnewroman", "dejavuserif", "times"),
    "garamond": ("timesnewroman", "liberationserif", "dejavuserif", "times"),
    "bookantiqua": ("timesnewroman", "dejavuserif", "times"),
    "couriernew": ("couriernew", "dejavusansmono", "courier"),
    "courier": ("couriernew", "dejavusansmono", "courier"),
    "consolas": ("couriernew", "dejavusansmono", "courier"),
    "monaco": ("dejavusansmono", "courier"),
    "menlo": ("dejavusansmono", "courier"),
    "symbol": ("symbol",),
    "wingdings": ("zapfdingbats",),
    "webdings": ("zapfdingbats",),
}

#: Families tried, in order, when a glyph is missing from the requested font.
_UNICODE_FALLBACK_ORDER = (
    "dejavusans",
    "notosans",
    "arial",
    "segoeui",
    "liberationsans",
    "calibri",
    "vera",
)

#: Large or specialised families registered only when a glyph actually needs
#: them.  Loading a 20 MB CJK font on every run would be pure waste, so these
#: stay out of :func:`register_fonts` and are pulled in by
#: :func:`find_font_for_char`.  A ``#N`` suffix selects a face inside a
#: TrueType collection.
_FALLBACK_FAMILIES: dict[str, tuple[str, tuple[str, str, str, str]]] = {
    # Symbols, dingbats, arrows, geometric shapes.
    "segoeuisymbol": ("SegoeUISymbol", ("seguisym.ttf",) * 4),
    "notosanssymbols2": ("NotoSansSymbols2", ("NotoSansSymbols2-Regular.ttf",) * 4),
    "symbola": ("Symbola", ("Symbola.ttf",) * 4),
    "arialunicode": ("ArialUnicodeMS", ("arialuni.ttf",) * 4),
    "segoeuiemoji": ("SegoeUIEmoji", ("seguiemj.ttf",) * 4),
    # CJK.
    "malgungothic": ("MalgunGothic", ("malgun.ttf", "malgunbd.ttf",
                                      "malgun.ttf", "malgunbd.ttf")),
    "microsoftyahei": ("MicrosoftYaHei", ("msyh.ttc#0", "msyhbd.ttc#0",
                                         "msyh.ttc#0", "msyhbd.ttc#0")),
    "yugothic": ("YuGothic", ("YuGothR.ttc#0", "YuGothB.ttc#0",
                              "YuGothR.ttc#0", "YuGothB.ttc#0")),
    "meiryo": ("Meiryo", ("meiryo.ttc#0", "meiryob.ttc#0",
                          "meiryo.ttc#0", "meiryob.ttc#0")),
    "msgothic": ("MSGothic", ("msgothic.ttc#0",) * 4),
    "simsun": ("SimSun", ("simsun.ttc#0",) * 4),
    "notosanscjk": ("NotoSansCJK", ("NotoSansCJK-Regular.ttc#0",) * 4),
    "wqyzenhei": ("WenQuanYiZenHei", ("wqy-zenhei.ttc#0",) * 4),
    "hiragino": ("HiraginoSans", ("ヒラギノ角ゴシック W3.ttc#0",) * 4),
    "applegothic": ("AppleGothic", ("AppleGothic.ttf",) * 4),
}

#: Fallback families tried first for symbol-ish characters.
_SYMBOL_FALLBACKS = (
    "segoeuisymbol",
    "notosanssymbols2",
    "symbola",
    "arialunicode",
    "segoeuiemoji",
)

#: Fallback families tried first for CJK characters.
_CJK_FALLBACKS = (
    "notosanscjk",
    "malgungothic",
    "microsoftyahei",
    "yugothic",
    "meiryo",
    "msgothic",
    "simsun",
    "wqyzenhei",
    "hiragino",
    "applegothic",
    "arialunicode",
)

#: Adobe CID fonts bundled with reportlab, used as the last CJK resort.  These
#: embed no outlines, so they depend on the reader having the Asian font pack;
#: a real TrueType font is always preferred when one is installed.
_CJK_CID_FONTS = {
    "japanese": "HeiseiKakuGo-W5",
    "korean": "HYSMyeongJo-Medium",
    "chinese": "STSong-Light",
}

_registered_families: dict[str, dict[tuple[bool, bool], str]] = {}
_failed_families: set[str] = set()
_registered_cid: dict[str, str] = {}
_fonts_ready = False


# --------------------------------------------------------------------------
# Font discovery / registration
# --------------------------------------------------------------------------
def _font_search_dirs() -> list[Path]:
    """Directories scanned for TrueType fonts, most specific first."""
    dirs: list[Path] = []
    system = platform.system()
    if system == "Windows":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        dirs += [Path(windir) / "Fonts"]
        local = os.environ.get("LOCALAPPDATA")
        if local:
            dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    elif system == "Darwin":
        dirs += [
            Path("/System/Library/Fonts"),
            Path("/Library/Fonts"),
            Path.home() / "Library" / "Fonts",
            Path("/opt/homebrew/share/fonts"),
        ]
    else:
        dirs += [
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
            Path.home() / ".fonts",
            Path.home() / ".local" / "share" / "fonts",
        ]

    # reportlab ships the Vera family, which guarantees a usable TTF everywhere.
    try:
        import reportlab

        dirs.append(Path(reportlab.__file__).parent / "fonts")
    except Exception:  # pragma: no cover - reportlab is a hard dependency
        pass
    return [d for d in dirs if d.is_dir()]


@lru_cache(maxsize=1)
def _font_index() -> dict[str, Path]:
    """Map lowercase font filenames to their location on disk."""
    index: dict[str, Path] = {}
    for directory in _font_search_dirs():
        try:
            entries = directory.rglob("*") if directory.name != "Fonts" else directory.iterdir()
        except OSError:  # pragma: no cover - unreadable font dir
            continue
        try:
            for entry in entries:
                if entry.suffix.lower() in (".ttf", ".otf") and entry.is_file():
                    index.setdefault(entry.name.lower(), entry)
        except OSError:  # pragma: no cover - permission denied mid-walk
            continue
    return index


def _register_family(key: str) -> bool:
    """Register one TrueType family; return True when at least regular loaded."""
    if key in _registered_families:
        return True
    if key in _failed_families:
        return False
    spec = _TTF_FAMILIES.get(key) or _FALLBACK_FAMILIES.get(key)
    if spec is None:
        return False
    family_name, filenames = spec
    index = _font_index()

    variants: dict[tuple[bool, bool], str] = {}
    slots = ((False, False), (True, False), (False, True), (True, True))
    suffixes = ("", "-Bold", "-Italic", "-BoldItalic")

    for slot, filename, suffix in zip(slots, filenames, suffixes):
        # A "file.ttc#2" spec selects one face inside a TrueType collection.
        base_name, _, subfont = filename.partition("#")
        path = index.get(base_name.lower())
        if path is None:
            continue
        font_name = family_name + suffix
        try:
            if font_name not in pdfmetrics.getRegisteredFontNames():
                if subfont:
                    pdfmetrics.registerFont(
                        TTFont(font_name, str(path), subfontIndex=int(subfont))
                    )
                else:
                    pdfmetrics.registerFont(TTFont(font_name, str(path)))
            variants[slot] = font_name
        except Exception as exc:  # noqa: BLE001 - a broken font must not be fatal
            logger.debug("Could not register %s from %s: %s", font_name, path, exc)

    if (False, False) not in variants:
        _failed_families.add(key)
        return False

    regular = variants[(False, False)]
    for slot in slots:
        variants.setdefault(slot, regular)

    try:
        pdfmetrics.registerFontFamily(
            family_name,
            normal=variants[(False, False)],
            bold=variants[(True, False)],
            italic=variants[(False, True)],
            boldItalic=variants[(True, True)],
        )
    except Exception as exc:  # noqa: BLE001
        logger.debug("registerFontFamily failed for %s: %s", family_name, exc)

    _registered_families[key] = variants
    logger.debug("Registered font family %s", family_name)
    return True


def register_fonts() -> dict[str, dict[tuple[bool, bool], str]]:
    """Discover and register every TrueType family we know how to use.

    Safe to call repeatedly; the work happens only once per process.

    :returns: the mapping of family key to per-variant PDF font names.
    """
    global _fonts_ready
    if _fonts_ready:
        return _registered_families

    for key in _TTF_FAMILIES:
        _register_family(key)

    if not _registered_families:
        logger.warning(
            "No TrueType fonts could be registered; falling back to the Base-14 fonts, "
            "which only cover Latin-1 text."
        )
    _fonts_ready = True
    return _registered_families


def _register_cid_font(script: str) -> str | None:
    """Register reportlab's bundled CID font for ``script`` on first use."""
    cached = _registered_cid.get(script)
    if cached:
        return cached
    name = _CJK_CID_FONTS.get(script)
    if name is None:
        return None
    try:
        from reportlab.pdfbase.cidfonts import UnicodeCIDFont

        if name not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(UnicodeCIDFont(name))
    except Exception as exc:  # noqa: BLE001 - optional reportlab feature
        logger.debug("Could not register CID font %s: %s", name, exc)
        return None
    _registered_cid[script] = name
    return name


def _normalize_font_name(name: str | None) -> str:
    """Normalise a Word font name to an alias key."""
    if not name:
        return ""
    cleaned = unicodedata.normalize("NFKD", str(name))
    return "".join(ch for ch in cleaned.lower() if ch.isalnum())


def resolve_font(name: str | None, bold: bool = False, italic: bool = False) -> str:
    """Return the PDF font name to use for a Word font request.

    Falls back through the alias chain for the requested family, then to the
    best available Unicode family, and finally to Helvetica.
    """
    register_fonts()
    key = _normalize_font_name(name)
    slot = (bool(bold), bool(italic))

    chain: tuple[str, ...] = _FONT_ALIASES.get(key, ())
    if not chain and key:
        # Unknown font: try the name itself, then guess a generic family.
        chain = (key,) + _guess_generic_chain(key)
    if not chain:
        chain = _UNICODE_FALLBACK_ORDER + ("helvetica",)

    for candidate in chain:
        if candidate in _BASE14:
            return _BASE14[candidate][slot]
        if candidate in _registered_families:
            return _registered_families[candidate][slot]

    for candidate in _UNICODE_FALLBACK_ORDER:
        if candidate in _registered_families:
            return _registered_families[candidate][slot]
    return _BASE14["helvetica"][slot]


def _guess_generic_chain(key: str) -> tuple[str, ...]:
    """Guess sans/serif/mono for an unknown font name."""
    if any(token in key for token in ("mono", "consol", "code", "courier")):
        return ("couriernew", "dejavusansmono", "courier")
    if any(token in key for token in ("serif", "times", "georgia", "garamond", "book", "roman")):
        return ("timesnewroman", "liberationserif", "dejavuserif", "times")
    return _UNICODE_FALLBACK_ORDER + ("helvetica",)


# --------------------------------------------------------------------------
# Glyph coverage
# --------------------------------------------------------------------------
@lru_cache(maxsize=8192)
def font_supports_char(font_name: str, char: str) -> bool:
    """True when ``font_name`` can render ``char``.

    TrueType fonts are checked against their real character map; the Base-14
    fonts are assumed to cover Latin-1 only, which matches their WinAnsi
    encoding closely enough for fallback decisions.
    """
    if not char:
        return True
    codepoint = ord(char)
    if char in "\n\r\t":
        return True
    try:
        font = pdfmetrics.getFont(font_name)
    except Exception:  # noqa: BLE001 - unknown font: assume it cannot help
        return False

    face = getattr(font, "face", None)
    char_to_glyph = getattr(face, "charToGlyph", None)
    if isinstance(char_to_glyph, dict):
        return codepoint in char_to_glyph
    # Base-14 and CID fonts expose no usable character map. The Base-14 fonts
    # use WinAnsi encoding, so treating them as Latin-1 is close enough to
    # decide whether a fallback font is needed.
    return codepoint < 0x100


def _cjk_script(char: str) -> str | None:
    """Classify a CJK character as Japanese, Korean or Chinese.

    Kana and Hangul are decisive; shared Han ideographs default to Chinese.
    """
    codepoint = ord(char)
    if 0x3040 <= codepoint <= 0x30FF or 0x31F0 <= codepoint <= 0x31FF:
        return "japanese"
    if (
        0xAC00 <= codepoint <= 0xD7AF
        or 0x1100 <= codepoint <= 0x11FF
        or 0x3130 <= codepoint <= 0x318F
    ):
        return "korean"
    if (
        0x2E80 <= codepoint <= 0x9FFF
        or 0xF900 <= codepoint <= 0xFAFF
        or 0xFF00 <= codepoint <= 0xFFEF
        or 0x20000 <= codepoint <= 0x2FA1F
    ):
        return "chinese"
    return None


def _is_cjk(char: str) -> bool:
    """True for CJK ideographs, kana and Hangul."""
    return _cjk_script(char) is not None


@lru_cache(maxsize=8192)
def find_font_for_char(char: str, bold: bool = False, italic: bool = False) -> str | None:
    """Find any font able to render ``char``, loading fallbacks on demand.

    Order of preference: an already-registered text family, then the
    specialised symbol or CJK families that match the character's script, then
    the remaining fallbacks, and finally a bundled CID font for CJK.

    :returns: a PDF font name, or ``None`` if nothing covers the character.
    """
    register_fonts()
    slot = (bool(bold), bool(italic))

    for key in _UNICODE_FALLBACK_ORDER:
        variants = _registered_families.get(key)
        if variants and font_supports_char(variants[slot], char):
            return variants[slot]

    for variants in list(_registered_families.values()):
        if font_supports_char(variants[slot], char):
            return variants[slot]

    script = _cjk_script(char)
    preferred = _CJK_FALLBACKS if script else _SYMBOL_FALLBACKS
    remaining = tuple(key for key in _FALLBACK_FAMILIES if key not in preferred)
    for key in preferred + remaining:
        if not _register_family(key):
            continue
        variants = _registered_families[key]
        if font_supports_char(variants[slot], char):
            logger.debug("Loaded fallback font %s for U+%04X", variants[slot], ord(char))
            return variants[slot]

    if script:
        return _register_cid_font(script)
    return None


# --------------------------------------------------------------------------
# Paragraph styles
# --------------------------------------------------------------------------
def normalize_style_name(name: str | None) -> str:
    """Normalise a Word style name to a lookup key ("Heading 1" -> "heading1")."""
    if not name:
        return "normal"
    return "".join(ch for ch in str(name).lower() if ch.isalnum())


#: Word style key -> canonical stylesheet key.
_STYLE_MAP = {
    "normal": "Normal",
    "default": "Normal",
    "bodytext": "BodyText",
    "body": "BodyText",
    "nospacing": "NoSpacing",
    "title": "Title",
    "subtitle": "Subtitle",
    "heading1": "Heading1",
    "heading2": "Heading2",
    "heading3": "Heading3",
    "heading4": "Heading4",
    "heading5": "Heading5",
    "heading6": "Heading6",
    "heading7": "Heading6",
    "heading8": "Heading6",
    "heading9": "Heading6",
    "listbullet": "ListBullet",
    "listbullet2": "ListBullet",
    "listbullet3": "ListBullet",
    "listnumber": "ListNumber",
    "listnumber2": "ListNumber",
    "listnumber3": "ListNumber",
    "listparagraph": "Normal",
    "quote": "Quote",
    "intensequote": "IntenseQuote",
    "blockquote": "Quote",
    "caption": "Caption",
    "header": "HeaderFooter",
    "footer": "HeaderFooter",
    "footnotetext": "Caption",
    "code": "Code",
    "htmlpreformatted": "Code",
    "macrotext": "Code",
}


def map_style_name(name: str | None) -> str:
    """Map a Word style name onto one of our stylesheet keys."""
    return _STYLE_MAP.get(normalize_style_name(name), "Normal")


def heading_level_for_style(name: str | None) -> int | None:
    """Return the zero-based heading depth for a Word style name.

    ``"Heading 1"`` -> ``0``, ``"Title"`` -> ``0``, body styles -> ``None``.
    Used to build the PDF outline/bookmarks.
    """
    key = normalize_style_name(name)
    if key == "title":
        return 0
    if key.startswith("heading") and key[7:].isdigit():
        return max(0, int(key[7:]) - 1)
    return None


def alignment_to_reportlab(alignment: Alignment | None) -> int:
    """Translate our :class:`~docx2pdf.models.Alignment` to a reportlab constant."""
    return {
        Alignment.LEFT: TA_LEFT,
        Alignment.CENTER: TA_CENTER,
        Alignment.RIGHT: TA_RIGHT,
        Alignment.JUSTIFY: TA_JUSTIFY,
    }.get(alignment, TA_LEFT)


#: Heading defaults approximating Word 2016+: (size pt, colour, space before, space after).
_HEADING_DEFAULTS = {
    "Heading1": (16.0, "#2F5496", 12.0, 4.0),
    "Heading2": (13.0, "#2F5496", 10.0, 4.0),
    "Heading3": (12.0, "#1F3763", 10.0, 4.0),
    "Heading4": (11.0, "#2F5496", 8.0, 3.0),
    "Heading5": (11.0, "#2F5496", 8.0, 3.0),
    "Heading6": (10.5, "#1F3763", 8.0, 3.0),
}


def build_stylesheet(
    page_setup: PageSetup | None = None,
    default_font: str = "Calibri",
    default_size: float = 11.0,
) -> dict[str, ParagraphStyle]:
    """Build the fallback stylesheet used by the Python engine.

    :param page_setup: unused today, accepted so callers can pass page context
        without a signature change when width-relative styles are added.
    :param default_font: the document's default font name (a Word name).
    :param default_size: the document's default font size in points.
    """
    register_fonts()
    body_font = resolve_font(default_font, False, False)
    body_bold = resolve_font(default_font, True, False)
    body_italic = resolve_font(default_font, False, True)
    leading = default_size * 1.15

    styles: dict[str, ParagraphStyle] = {}

    styles["Normal"] = ParagraphStyle(
        "Normal",
        fontName=body_font,
        fontSize=default_size,
        leading=leading,
        alignment=TA_LEFT,
        spaceBefore=0,
        spaceAfter=default_size * 0.727,  # Word's 8pt after at 11pt body text
        textColor="#000000",
        allowWidows=1,
        allowOrphans=0,
        wordWrap=None,
        splitLongWords=1,
    )
    styles["BodyText"] = ParagraphStyle("BodyText", parent=styles["Normal"])
    styles["NoSpacing"] = ParagraphStyle("NoSpacing", parent=styles["Normal"], spaceAfter=0)

    styles["Title"] = ParagraphStyle(
        "Title",
        parent=styles["Normal"],
        fontName=body_font,
        fontSize=28.0,
        leading=32.0,
        spaceBefore=0,
        spaceAfter=8.0,
        textColor="#000000",
    )
    styles["Subtitle"] = ParagraphStyle(
        "Subtitle",
        parent=styles["Normal"],
        fontName=body_italic,
        fontSize=15.0,
        leading=18.0,
        spaceAfter=10.0,
        textColor="#5A5A5A",
    )

    for name, (size, color, before, after) in _HEADING_DEFAULTS.items():
        styles[name] = ParagraphStyle(
            name,
            parent=styles["Normal"],
            fontName=body_bold if name in ("Heading1", "Heading2", "Heading3") else body_bold,
            fontSize=size,
            leading=size * 1.2,
            spaceBefore=before,
            spaceAfter=after,
            textColor=color,
            keepWithNext=1,
        )
    styles["Heading4"].fontName = body_italic

    styles["ListBullet"] = ParagraphStyle(
        "ListBullet",
        parent=styles["Normal"],
        leftIndent=18.0,
        bulletIndent=6.0,
        spaceAfter=2.0,
    )
    styles["ListNumber"] = ParagraphStyle(
        "ListNumber",
        parent=styles["ListBullet"],
    )
    styles["Quote"] = ParagraphStyle(
        "Quote",
        parent=styles["Normal"],
        fontName=body_italic,
        leftIndent=36.0,
        rightIndent=36.0,
        textColor="#404040",
        spaceBefore=6.0,
        spaceAfter=6.0,
    )
    styles["IntenseQuote"] = ParagraphStyle(
        "IntenseQuote",
        parent=styles["Quote"],
        textColor="#2F5496",
    )
    styles["Caption"] = ParagraphStyle(
        "Caption",
        parent=styles["Normal"],
        fontSize=9.0,
        leading=11.0,
        textColor="#44546A",
        spaceAfter=6.0,
    )
    styles["Code"] = ParagraphStyle(
        "Code",
        parent=styles["Normal"],
        fontName=resolve_font("Courier New", False, False),
        fontSize=max(8.0, default_size - 1.0),
        leading=max(9.5, default_size * 1.15),
        spaceAfter=6.0,
    )
    styles["HeaderFooter"] = ParagraphStyle(
        "HeaderFooter",
        parent=styles["Normal"],
        fontSize=max(8.0, default_size - 2.0),
        leading=max(9.5, default_size),
        spaceAfter=0,
        textColor="#404040",
    )
    styles["TableCell"] = ParagraphStyle(
        "TableCell",
        parent=styles["Normal"],
        fontSize=max(8.0, default_size - 1.0),
        leading=max(9.5, (default_size - 1.0) * 1.2),
        spaceBefore=0,
        spaceAfter=0,
    )
    styles["TableHeader"] = ParagraphStyle(
        "TableHeader",
        parent=styles["TableCell"],
        fontName=body_bold,
    )
    return styles
