"""The program's own PDF writer for fb2_to_docx: PDF files without LibreOffice.

The pages look like the Word document the program makes: the same page size, margins, fonts,
font size and headings. Notes become footnotes at the bottom of the page, the table of
contents gets page numbers and clickable entries, and the chapters appear in the PDF reader's
bookmarks. Comments of a document become small notes that open with a click, and its headers
and footers stand in the margins of the pages. Fonts are taken from the computer (on Windows, Word's Calibri and Cambria) and
embedded in the file, so the PDF looks the same everywhere. Characters that these fonts do not
have, such as Chinese ones, are taken from other fonts of the computer.
"""
import base64
import copy
import html
import io
import itertools
import os
import re
import shutil
import struct
import sys
import tempfile
import unicodedata
import weakref
from collections import namedtuple
from xml.sax.saxutils import escape

from lxml import etree
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab import rl_config

# Pictures and pages are stored in the PDF file as they are, not also written out as ASCII85 text, which
# made every picture a quarter larger in the file. PDF readers have read binary data since PDF 1.0.
rl_config.useA85 = 0
from reportlab.lib.abag import ABag
from reportlab.pdfbase import pdfdoc, pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate, Flowable, Frame, Image, NextPageTemplate, PageBreak, PageTemplate, Paragraph, Spacer, Table,
    TableStyle)
from reportlab.platypus.doctemplate import LayoutError
from reportlab.pdfgen.canvas import Canvas, _digester
from reportlab.platypus.doctemplate import ActionFlowable, NullActionFlowable
from reportlab.platypus.flowables import HRFlowable, PageBreakIfNotEmpty
from reportlab.platypus.paragraph import FragLine, ParaLines
from reportlab.platypus.tableofcontents import TableOfContents

import book_extras as extras
import fb2_bidi
import fb2_cancel
import fb2_formula
import fb2_math
import fb2_pictures
import office_math
from docx_to_fb2 import comments_note
from fb2_to_docx import (
    ConversionError, INFO_LABELS, PAPER_SIZES, TOC_LABELS, book_info, clean, find, full_name, get_href, hard_spaces, is_mark, local,
    TOO_MANY_PIXELS, WEB_LINK, loads_fully, plain_text, resolution, table_layout, title_text, to_png_or_jpeg,
    too_many_pixels)

NOTE_HEADINGS = {"ru": "Примечания", "uk": "Примітки", "be": "Заўвагі", "fr": "Notes", "de": "Anmerkungen", "es": "Notas",
                 "it": "Note", "pl": "Przypisy", "he": "הערות", "ar": "الهوامش", "fa": "یادداشت‌ها", "ur": "حواشی"}
INLINE = {"strong": ("<b>", "</b>"), "emphasis": ("<i>", "</i>"), "strikethrough": ("<strike>", "</strike>"),
          "sup": ("<super>", "</super>"), "sub": ("<sub>", "</sub>"), "code": ('<font face="FbMono">', "</font>")}
QUOTES = {'"': "&quot;", "'": "&#39;"}  # so a link cannot add attributes of its own to the markup
# Word's standard fonts first, then fonts with the same letter widths (Carlito, Caladea), then
# common fonts that have Cyrillic letters.
BODY_FONTS = ("Calibri", "Carlito", "Segoe UI", "Arial", "Liberation Sans", "DejaVu Sans", "Noto Sans", "Verdana")
HEADING_FONTS = ("Cambria", "Caladea", "Times New Roman", "Liberation Serif", "DejaVu Serif", "Noto Serif",
                 "Georgia")
MONO_FONTS = ("Courier New", "Consolas", "Liberation Mono", "DejaVu Sans Mono", "Noto Sans Mono")
# Fonts whose letters have the same shapes or widths, for documents made on another system.
TWINS = {}
for group in (("Times New Roman", "Liberation Serif", "Times", "Tinos"), ("Arial", "Liberation Sans", "Helvetica", "Arimo"),
              ("Courier New", "Liberation Mono", "Courier", "Cousine"), ("Calibri", "Carlito"), ("Cambria", "Caladea")):
    for name in group:
        TWINS[name.lower()] = tuple(other for other in group if other != name)
# Fonts for the characters that the fonts above do not have: first signs and symbols, then Chinese,
# Japanese and Korean, then other scripts. The names are those of Windows, macOS and Linux fonts.
SIGN_FONTS = ("Cambria Math", "Segoe UI", "Segoe UI Symbol", "Arial Unicode MS", "Apple Symbols", "DejaVu Sans",
              "FreeSans", "FreeSerif", "Noto Sans Symbols", "Noto Sans Symbols2", "Noto Sans Math", "Symbola",
              "OpenSymbol")
# The fonts of formulas: serif ones, whose slanted letters are told apart easily. Their signs come from SIGN_FONTS.
FORMULA_FONTS = ("Cambria", "Times New Roman", "Liberation Serif", "FreeSerif", "DejaVu Serif", "Noto Serif",
                 "Caladea", "Georgia")
CHINESE_FONTS = ("Microsoft YaHei", "SimSun", "SimHei", "Microsoft JhengHei", "PMingLiU", "STHeiti", "Songti SC",
                 "WenQuanYi Zen Hei", "WenQuanYi Micro Hei", "Noto Sans SC", "AR PL UMing CN", "Droid Sans Fallback")
TAIWAN_FONTS = ("Microsoft JhengHei", "PMingLiU", "MingLiU", "Noto Sans TC", "AR PL UMing TW")
JAPANESE_FONTS = ("Yu Gothic", "MS Gothic", "Meiryo", "MS Mincho", "Noto Sans JP", "IPAGothic", "IPAexGothic",
                  "TakaoGothic", "VL Gothic")
KOREAN_FONTS = ("Malgun Gothic", "Gulim", "Batang", "AppleGothic", "NanumGothic", "Noto Sans KR", "UnDotum")
OTHER_FONTS = ("SimSun-ExtB", "MingLiU-ExtB", "Nirmala UI", "Leelawadee UI", "Sylfaen", "Ebrima", "Gadugi",
               "Segoe UI Historic", "Segoe UI Emoji", "Times New Roman", "Noto Sans", "Unifont")
# Word's default template: (size in points at 11-point body text, colour, bold, italic, space before)
HEADING_LOOK = {0: (26, "#17365D", False, False, 0), 1: (14, "#365F91", True, False, 24),
                2: (13, "#4F81BD", True, False, 10), 3: (11, "#4F81BD", True, False, 10)}
DEEP_HEADING = (11, "#4F81BD", True, True, 10)
LINK_COLOR = "#0563C1"
RUBY = '<onDraw name="ruby"'  # stands before a word with a reading mark, between the two, and after the reading
FORMULA = '<onDraw name="formula"'  # the place of a formula in the markup of a paragraph
TAB = '<onDraw name="tab"/>'
COMMENT = '<onDraw name="comment"'  # the place of a comment in the margin
MAX_NOTE_SHARE = 0.4  # a footnote taller than this part of the page goes to the notes at the end
SEPARATOR = 10  # points above the footnotes, with a short line
MAX_HEAD_SHARE = 0.3  # a header or footer taller than this part of the page is cut
HEAD_ROOM = 3  # points between the text of a header or footer and the lines around it
MIN_TEXT_HEIGHT = 72  # points that headers and footers leave to the text on a page with the paper of the document
HEAD_GAP = 6  # points between its text and a picture beside it
HeadLayout = namedtuple("HeadLayout", """start height room rows free""")
HeadLayout.__doc__ = """A header or footer on its page. start: where it begins, in points above the lower edge of the page.
height: of its lines. room: how much of the page, from its nearer edge, it takes. rows: [(how far its upper end is above
start, height, left end, width, [paragraphs side by side], the lines around it)]. free: [(file, left end, lower end, width,
height, wrap)] of the pictures that stand by themselves."""
HEAD_CUT = "The header or footer of the document is too tall for the page, so only its first lines were kept."


NO_FONT = ("No font for the PDF was found on this computer. Install a TrueType font such as DejaVu Sans or "
           "Liberation Sans, or choose LibreOffice in Settings.")


# ---------- fonts ----------
def font_dirs():
    if sys.platform.startswith("win"):
        windir = os.environ.get("WINDIR", r"C:\Windows")
        dirs = [os.path.join(windir, "Fonts")]
        if os.environ.get("LOCALAPPDATA"):
            dirs.append(os.path.join(os.environ["LOCALAPPDATA"], "Microsoft", "Windows", "Fonts"))
        return dirs
    if sys.platform == "darwin":
        return ["/System/Library/Fonts", "/Library/Fonts", os.path.expanduser("~/Library/Fonts")]
    return ["/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.local/share/fonts"),
            os.path.expanduser("~/.fonts")]


def font_faces(path):
    """[(face index, family, bold, italic)] of the TrueType faces in a .ttf or .ttc file."""
    faces = []
    with open(path, "rb") as f:
        head = f.read(12)
        if head[:4] == b"ttcf":
            count = struct.unpack(">I", head[8:12])[0]
            offsets = struct.unpack(f">{min(count, 64)}I", f.read(4 * min(count, 64)))
        else:
            offsets = (0,)
        for index, offset in enumerate(offsets):
            f.seek(offset)
            header = f.read(12)
            if len(header) < 12:
                continue
            tables = {}
            for _ in range(struct.unpack(">H", header[4:6])[0]):
                rec = f.read(16)
                if len(rec) < 16:
                    break
                tables[rec[:4]] = struct.unpack(">II", rec[8:16])
            if not {b"glyf", b"name", b"head", b"cmap"} <= set(tables):
                continue  # PostScript outlines (CFF), which cannot be embedded here
            f.seek(tables[b"head"][0] + 44)
            mac_style = struct.unpack(">H", f.read(2))[0]
            f.seek(tables[b"name"][0])
            name_data = f.read(tables[b"name"][1])
            family = name_of(name_data, 16) or name_of(name_data, 1)
            if family:
                faces.append((index, family, bool(mac_style & 1), bool(mac_style & 2)))
    return faces


def name_of(data, name_id):
    """The English (or else any Windows) name with name_id from a font's name table."""
    if len(data) < 6:
        return ""
    count, start = struct.unpack(">HH", data[2:6])
    found = {}
    for i in range(count):
        rec = data[6 + 12 * i:18 + 12 * i]
        if len(rec) < 12:
            break
        platform, encoding, lang, nid, length, offset = struct.unpack(">HHHHHH", rec)
        if nid == name_id and platform == 3 and encoding in (0, 1):
            raw = data[start + offset:start + offset + length]
            found[lang] = raw.decode("utf-16-be", "replace")
    return found.get(0x409) or next(iter(found.values()), "")


_FONT_INDEX = None


def font_index():
    """{family in lower case: {(bold, italic): (path, face index)}} of the computer's fonts."""
    global _FONT_INDEX
    if _FONT_INDEX is None:
        index = {}
        for folder in font_dirs():
            for top, _, files in os.walk(folder):
                for name in files:
                    if not name.lower().endswith((".ttf", ".ttc")):
                        continue
                    path = os.path.join(top, name)
                    try:
                        faces = font_faces(path)
                    except (OSError, struct.error):
                        continue
                    for face, family, bold, italic in faces:
                        index.setdefault(family.lower(), {}).setdefault((bold, italic), (path, face))
        _FONT_INDEX = index
    return _FONT_INDEX


_FONT_FILES = {}


def forget_font(name):
    """Take the font registered as name off ReportLab's list. ReportLab keeps the first font registered
    under a name and quietly ignores any later one, so without this a font chosen for a later PDF
    would not be used until the program is started again."""
    font = pdfmetrics._fonts.pop(name, None)
    if font is None or font in _FONT_FILES.values():  # a font shared by several names stays known by its own
        return
    if pdfmetrics._dynFaceNames.get(getattr(getattr(font, "face", None), "name", None)) is font:
        del pdfmetrics._dynFaceNames[font.face.name]


def register_file(name, path, face):
    """Register the font in path (face: its number inside a collection) as name. A font file is read only once:
    when two names, such as a book's main font and the font for its Arabic text, or a regular style that stands in
    for a missing italic, lead to the same file, they share one font. Two fonts made from one file would be put
    into the PDF under the same name, which ReportLab refuses."""
    font = _FONT_FILES.get((path, face))
    if font is None:
        # its own name, never used for anything else: ReportLab files each font in a PDF under the name it was made with
        font = TTFont(f"FbFile{len(_FONT_FILES) + 1}", path, subfontIndex=face)
        _FONT_FILES[(path, face)] = font
        pdfmetrics.registerFont(font)
    pdfmetrics._fonts[name] = font


def register_family(alias, family):
    """Register the four styles of family as alias, alias-B, alias-I and alias-BI; True if it worked."""
    styles = font_index().get(family.lower())
    if not styles:
        return False
    regular = styles.get((False, False)) or next(iter(styles.values()))
    names = {}
    for key, suffix in (((False, False), ""), ((True, False), "-B"), ((False, True), "-I"), ((True, True), "-BI")):
        path, face = styles.get(key) or (styles.get((True, False)) if key == (True, True) else None) or regular
        forget_font(alias + suffix)
        try:
            register_file(alias + suffix, path, face)
        except Exception:  # damaged, or the font's maker does not allow embedding it
            if key == (False, False):
                return False
            register_file(alias + suffix, *regular)
        names[key] = alias + suffix
    pdfmetrics.registerFontFamily(alias, normal=names[(False, False)], bold=names[(True, False)],
                                  italic=names[(False, True)], boldItalic=names[(True, True)])
    return True


def coverage(family, chars):
    """How many of chars the regular style of family has, or -1 if it cannot be used."""
    styles = font_index().get(family.lower())
    if not styles:
        return -1
    path, face = styles.get((False, False)) or next(iter(styles.values()))
    try:
        known = TTFont("FbTest", path, subfontIndex=face).face.charToGlyph
    except Exception:
        return -1
    return sum(1 for c in chars if ord(c) in known)


def first_family(alias, families, chars=()):
    """The first of families that has all of chars (or else the one with the most), registered as
    alias; or None."""
    best, best_count = None, -1
    for family in families:
        count = coverage(family, chars)
        if count > best_count:
            best, best_count = family, count
            if count == len(chars):
                break
    for family in ([best] if best else []) + [f for f in families if f != best]:
        if register_family(alias, family):
            return family
    return None


def known_chars(alias):
    """The characters (as numbers) that the font registered as alias has."""
    return pdfmetrics.getFont(alias).face.charToGlyph


def needs_glyph(char):
    """False for spaces, invisible marks and codes that no font has a picture for."""
    return ord(char) > 32 and char != "\u00ad" and unicodedata.category(char) not in ("Cc", "Cf", "Cn", "Co", "Cs")


IDEOGRAPH = re.compile("[\u3000-\u31ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef\U00020000-\U0003ffff]")


def is_ideograph(char):
    """True for Chinese characters and Japanese letters, which are written without spaces between words."""
    return IDEOGRAPH.match(char) is not None


def extra_families(chars, lang):
    """The fonts to try for chars that the main fonts do not have, in order. The same Chinese character
    is drawn a little differently in China, Taiwan and Japan, so the language of the book counts."""
    asian = [CHINESE_FONTS, TAIWAN_FONTS, JAPANESE_FONTS, KOREAN_FONTS]
    if lang.startswith("ja") or any("\u3040" <= c <= "\u30ff" for c in chars):
        first = JAPANESE_FONTS
    elif lang.startswith("ko"):
        first = KOREAN_FONTS
    elif re.match(r"zh[-_](tw|hk|mo|hant)", lang):
        first = TAIWAN_FONTS
    else:
        first = CHINESE_FONTS
    asian.remove(first)
    names = [name for group in (first, *asian) for name in group]
    return list(dict.fromkeys(names)), list(dict.fromkeys(SIGN_FONTS + BODY_FONTS + OTHER_FONTS))


# ---------- formulas in the text ----------
class Piece:
    """A part of a formula between two places where a line can be broken, as a paragraph holds it."""

    def __init__(self, frag, lead, box, size, first, whole):
        self.frag = frag  # the settings of the text around it
        self.lead = lead * size  # the space before it, unless it starts a line
        self.box, self.size = box, size
        self.first = first  # the first piece of its formula
        self.whole = whole * size  # the width of the whole formula; a short one stays in one piece


class PngPicture(pdfdoc.PDFImageXObject):
    """A PNG picture in the PDF file with its pixels packed as in the PNG file. ReportLab packs the plain pixels
    instead, which takes two to three times as much space for a photo."""

    def __init__(self, name, layer):
        super().__init__(name)
        self.layer, self.width, self.height = layer, layer.width, layer.height

    def format(self, document):
        layer, name = self.layer, pdfdoc.PDFName
        stream = pdfdoc.PDFStream(content=layer.pixels)
        space = name("DeviceRGB" if layer.bands == 3 else "DeviceGray")
        if layer.palette:
            space = pdfdoc.PDFArray([name("Indexed"), name("DeviceRGB"), len(layer.palette) // 3 - 1,
                                     f"<{layer.palette.hex()}>"])
        values = {"Type": name("XObject"), "Subtype": name("Image"), "Width": layer.width, "Height": layer.height,
                  "BitsPerComponent": layer.depth, "ColorSpace": space, "Filter": name("FlateDecode"),
                  "DecodeParms": pdfdoc.PDFDictionary({"Predictor": 15, "Colors": layer.bands, "Columns": layer.width,
                                                       "BitsPerComponent": layer.depth})}
        for key, value in values.items():
            stream.dictionary[key] = value
        if getattr(self, "smask", None):
            stream.dictionary["SMask"] = self.smask
        return stream.format(document)


class BookCanvas(Canvas):
    """A canvas that draws formulas among the words of a paragraph, where paragraphs otherwise have pictures."""
    current_text = None
    comment_sign = None  # the drawing that all comments share

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.drawn = {}  # the names of the pictures already in the file

    def beginText(self, *args, **kw):
        self.current_text = super().beginText(*args, **kw)
        return self.current_text

    def drawImage(self, image, x, y, *args, **kw):
        if isinstance(image, (Blank, Mark, CommentMark, Leader)):
            return image.draw(self.current_text, x)
        if not isinstance(image, Piece):
            return self.draw_picture(image, x, y, *args, **kw)
        text = self.current_text
        size = image.size * image.scale
        fb2_formula.draw(self, text, image.box, x + image.before, y + image.box.d * size, size, image.frag.textColor)
        text._code.append("1 0 0 1 %.4f %.4f Tm" % (text._x0, text.XtraState.cur_y))
        return image.box.w, image.box.h

    def draw_picture(self, image, x, y, width=None, height=None, mask=None):
        """Draw a picture. ReportLab unpacks a picture again at each of its places, only to see that it has it already."""
        path = getattr(image, "fileName", None)
        key = path if isinstance(path, str) else None
        if key and key not in self.drawn and path.endswith(".png"):
            self.drawn[key] = self.add_png(path)
        if key in self.drawn and width is not None and height is not None:
            name, size = self.drawn[key]
            self._currentPageHasImages = 1
            self.saveState()
            self.translate(x, y)
            self.scale(width, height)
            self._code.append(f"/{self._doc.getXObjectName(name)} Do")
            self.restoreState()
            self._formsinuse.append(name)
            return size
        found = {"name": None}
        size = super().drawImage(image, x, y, width, height, mask=mask, extraReturn=found)
        if key:
            self.drawn[key] = found["name"], size
        return size

    def add_png(self, path):
        """Put the PNG picture into the file; (its name there, its size)."""
        name = _digester(path.encode("utf-8", "surrogateescape"))
        with open(path, "rb") as file:
            layers = fb2_pictures.png_layers(file.read())
        parts = [PngPicture(part, layer) for part, layer in zip((name, name + "-clear"), layers) if layer]
        for picture in parts:
            self._setXObjects(picture)
            reference = self._doc.Reference(picture, self._doc.getXObjectName(picture.name))
        if len(parts) == 2:
            parts[0].smask = reference
        self._doc.addForm(name, parts[0])
        return name, (parts[0].width, parts[0].height)


BLANK = re.compile("([ \t\n\r\f\v\u1680\u2000-\u200b\u2028\u2029\u202f\u205f\u3000]+)")


TALL = "<img  "  # with two spaces: a picture that makes its line higher


FRAME_ROOM = 4  # points between the text and the lines at its left and right


def line_room(line):
    """How far the middle of a line, as extras.edge gives it, moves away from where a usual one stands."""
    kind, size, _ = extras.line_parts(line)
    return max(0, size * (3 if kind in extras.OF_THREE else 1) - 0.5) / 2


def draw_edge(canv, place, line, usual=extras.USUAL_EDGE):
    """Draw a line, as extras.edge gives it, along or down the page. place: (x, y) of its two ends."""
    kind, size, colour = extras.line_parts(line, usual)
    canv.saveState()
    canv.setLineWidth(size)
    canv.setStrokeColor(colors.HexColor(colour))
    canv.setLineCap(0 if kind == "dotted" else 2)
    if kind in EDGE_DASHES:
        canv.setDash([part * max(1, size) for part in EDGE_DASHES[kind]])
    along = place[1] == place[3]
    shades = ("#c0c0c0", "#606060", colour)  # from the left and from the top
    for apart in (-size, size) if kind == "double" else (-size, 0, size) if kind in extras.OF_THREE else (0,):
        if kind in ("ridge", "groove"):
            n = round(apart / size) * (-1 if along else 1) * (1 if kind == "ridge" else -1) + 1
            canv.setStrokeColor(colors.HexColor(shades[n]))
        canv.line(place[0] + apart * (not along), place[1] + apart * along, place[2] + apart * (not along), place[3] + apart * along)
    canv.restoreState()


class RuleFlowable(HRFlowable):
    """A line across the page. line: as extras.RULE has it."""

    def __init__(self, line, **room):
        self.look = line
        kind, size, _ = extras.line_parts(line, extras.USUAL_RULE)
        super().__init__(width="100%", thickness=size * (3 if kind in extras.OF_THREE else 1), **room)

    def draw(self):
        draw_edge(self.canv, (0, 0, self._width, 0), self.look, extras.USUAL_RULE)


class TextParagraph(Paragraph):
    """A paragraph that keeps its line breaks. ReportLab asks for them again and again: for each try to place a table,
    and for the whole book once more when it has a table of contents."""

    broken = None  # (widths, parts of the text, line breaks) of the last time
    above = None  # the space to the paragraph before it, in the same frame
    listed = False  # it is the rest of a paragraph with a bullet or number
    below = False  # its frame goes on in the paragraph after it

    def draw(self):
        sides = getattr(self.style, "frame", None)
        if sides:
            self.draw_frame(sides)
        super().draw()

    def draw_frame(self, sides):
        """The lines on these sides of the paragraph, as extras.frame gives them. The left and right ones stand outside the
        text, as in Word."""
        style, frame = self.style, getattr(self, "_frame", None)
        start = min(style.leftIndent, style.leftIndent + style.firstLineIndent, *[style.bulletIndent] * bool(self.bulletText or self.listed))
        left = start - FRAME_ROOM * ("left" in sides)
        right = self.width - style.rightIndent + FRAME_ROOM * ("right" in sides)
        top, bottom = self.height + 1, -2
        if self.above is not None:
            top = self.height + (0 if getattr(frame, "_atTop", False) else self.above)
        if self.below:
            bottom = 0
        out = {side: line_room(line) for side, line in sides.items()}  # a thick line grows away from the text
        left, right = left - out.get("left", 0), right + out.get("right", 0)
        top, bottom = top + out.get("top", 0) * (self.above is None), bottom - out.get("bottom", 0) * (not self.below)
        for side, line in (("left", (left, bottom, left, top)), ("right", (right, bottom, right, top)),
                           ("top", (left, top, right, top)), ("bottom", (left, bottom, right, bottom))):
            if side in sides and not (side == "top" and self.above is not None or side == "bottom" and self.below):
                draw_edge(self.canv, line, sides[side])

    def split(self, width, height):
        if self.frags and not hasattr(self, "blPara"):
            self.wrap(width, height)
        broken = getattr(self, "blPara", None)
        if (broken is not None and broken.kind == 0 and broken.lines
                and getattr(self, "autoLeading", getattr(self.style, "autoLeading", "")) == "max"):
            # ReportLab counts the lines that fit by the text size of the style. A paragraph that is all in larger letters
            # has higher lines, and one that did not fit was not moved to the next page: the PDF could not be made.
            real, taken = self.line_heights()[0], max(self.style.leading, 1.2 * self.style.fontSize)
            if real > taken:
                height = height * taken / real - 1e-6
        parts = super().split(width, height)
        if len(parts) == 2:
            parts[0].above, parts[0].below = self.above, True
            parts[1].above, parts[1].below = 0, self.below
            parts[1].listed = self.listed or bool(self.bulletText)
        return parts

    def line_heights(self):
        """The heights of the lines, as wrap() counts them."""
        leading, broken = self.style.leading, self.blPara
        if getattr(self, "autoLeading", getattr(self.style, "autoLeading", "")) != "max":
            return [leading] * len(broken.lines)
        if broken.kind == 1:
            return [max(line.ascent - line.descent, leading) for line in broken.lines]
        return [max(broken.ascent - broken.descent, leading)] * len(broken.lines)

    def lines_above(self, height):
        """How many lines begin above this height, counted from the top; 0 if that is all of them."""
        starts = [0, *itertools.accumulate(self.line_heights())][:-1]
        count = sum(start < height for start in starts)
        return count if count < len(starts) else 0

    def split_after(self, count, narrow, wide):
        """The paragraph in two: count lines of the narrow width, and the rest with lines of the full one."""
        style = self.style
        side = style.leftIndent + style.rightIndent
        widths = [narrow - side - style.firstLineIndent] + [narrow - side] * (count - 1) + [wide - side]
        self.width = narrow
        self.blPara = (self.breakLinesCJK if style.wordWrap == "CJK" else self.breakLines)(widths)
        self.allowOrphans = 1  # one line may stand beside the picture
        return self.split(narrow, sum(self.line_heights()[:count]) + 0.01)

    def breakLines(self, width):
        widths = tuple(width) if isinstance(width, (list, tuple)) else (width,)
        if self.broken and self.broken[0] == widths and self.broken[1] is self.frags:
            return self.broken[2]
        found = self.find_breaks(width)
        if not self.bulletText:  # which changes the widths
            self.broken = widths, self.frags, found
        return found

    def find_breaks(self, width):
        return super().breakLines(width)


class TabWidth(float):
    """The width of a tab and the sign that fills it."""

    def __new__(cls, width, leader):
        self = super().__new__(cls, width)
        self.leader = leader
        return self


def leader_line(frag, width):
    """The frag for a tab: empty room, or a row of its signs."""
    new = blank(frag, width)
    if width.leader:
        new.cbDefn.image = Leader(frag, width)
    elif getattr(frag, "us_lines", None):  # an underlined tab is a line to write on
        new.cbDefn.image = Leader(frag, width, "_")
    return new


class Leader:
    """The signs that fill the room of a tab up to what follows it."""

    def __init__(self, frag, width, sign=""):
        self.frag, self.width, self.sign = frag, width, sign or width.leader

    def draw(self, text, x):
        frag, one = self.frag, pdfmetrics.stringWidth(self.sign, self.frag.fontName, self.frag.fontSize)
        count = int((self.width - (0 if self.sign == "_" else one)) / max(one, 0.1)) if self.sign else 0
        if count > 0:
            state = text.XtraState
            text._setFont(frag.fontName, frag.fontSize)
            text._code.append("1 0 0 1 %.4f %.4f Tm" % (x + self.width - count * one, state.cur_y))
            text._textOut(self.sign * count)
            text._code.append("1 0 0 1 %.4f %.4f Tm" % (text._x0, state.cur_y))
        return 0, 0


class FormulaParagraph(TextParagraph):
    """A paragraph with formulas. It finds its line breaks itself: ReportLab would let a line start with the comma
    after a formula, and could not break a long formula. self.frags becomes a list of the parts of the text:
    (kind, frag, text or Piece), where kind is "text", "space", "formula", "mark" (such as an anchor) or "break"."""

    formulas = ()  # the formulas of the book, set by the writer
    spaces = BLANK
    number = ""  # the number of the equation, for the right margin
    lone = False  # it is a formula on a line of its own

    def draw(self):
        super().draw()
        lines = getattr(self.blPara, "lines", None)
        if self.number and lines:
            self.canv.setFont(self.style.fontName, self.style.fontSize)
            self.canv.setFillColor(self.style.textColor)
            self.canv.drawRightString(self.width - self.style.rightIndent, self.height - lines[0].fontSize, self.number)

    def parts(self):
        found = []
        for frag in self.frags:
            if isinstance(frag, tuple):
                return self.frags
            defn = getattr(frag, "cbDefn", None)
            if hasattr(frag, "lineBreak"):
                found.append(("break", frag, ""))
            elif defn is not None and defn.kind == "onDraw" and defn.name == "formula":
                formula = self.formulas[int(defn.label)]
                for n, (lead, box) in enumerate(formula.pieces):
                    found.append(("formula", frag, Piece(frag, lead, box, frag.fontSize, n == 0, formula.width)))
            elif defn is not None and defn.kind == "onDraw" and defn.name == "tab":
                found.append(("tab", frag, ""))
            elif defn is not None:
                found.append(("picture" if getattr(defn, "width", 0) else "mark", frag, ""))
            else:
                for n, text in enumerate(self.spaces.split(frag.text)):
                    if n % 2:
                        if found and found[-1][0] not in ("space", "break"):
                            found.append(("space", frag, " "))
                    elif text:
                        found.append(("text", frag, text))
        while found and found[-1][0] == "space":
            found.pop()
        return found

    @staticmethod
    def measure(text, frag):
        return pdfmetrics.stringWidth(text, frag.fontName, frag.fontSize)

    def words(self, room):
        """The parts in groups that stay on one line: [(space before, [part], width)]."""
        words, current, size, space = [], [], 0.0, None

        def finish():
            nonlocal current, size, space
            if current:
                words.append((space, current, size))
                current, size, space = [], 0.0, None

        def add(part, width):
            nonlocal size
            if current and size + width > room and width:  # longer than a line: broken anywhere
                finish()
            current.append(part)
            size += width
        for part in self.frags:
            kind, frag, content = part
            if kind == "space":
                finish()
                space = part
            elif kind == "break":
                finish()
                words.append((None, [part], 0))
                space = None
            elif kind == "tab":
                finish()
                words.append((space, [part], 0))
                space = None
            elif kind == "formula":
                if not content.first and content.whole > room * 0.4:
                    finish()
                width = content.box.w * content.size
                content.scale = min(1, room / max(width, 1e-6))
                add(part, width * content.scale + (0 if content.first else content.lead))
            elif kind == "text":
                width = self.measure(content, frag)
                if len(content) > 1 and (width > room or IDEOGRAPH.search(content)):
                    for char in content:
                        if is_ideograph(char) and unicodedata.category(char)[0] == "L":
                            finish()
                        add(("text", frag, char), self.measure(char, frag))
                else:
                    add(part, width)
            else:
                add(part, getattr(frag.cbDefn, "width", 0))
        finish()
        return words

    def find_breaks(self, width):
        widths = list(width) if isinstance(width, (list, tuple)) else [width]
        if self.bulletText:  # as ReportLab does: a wide bullet pushes the first line
            from reportlab.platypus.paragraph import _handleBulletWidth
            _handleBulletWidth(self.bulletText, self.style, widths)
        self.frags = self.parts()
        lines, line, used, ended = [], [], 0.0, []
        self._width_max = 0

        def room():
            return max(widths[min(len(lines), len(widths) - 1)], 1)

        def finish(forced=False):
            nonlocal line, used
            forced = forced or any(kind == "tab" for kind, _, _ in line)  # its words stay where the tabs put them
            lines.append(self.line(line, room(), used, forced))
            self._width_max = max(self._width_max, used)
            ended.extend(line)
            self.starts.append(len(ended))
            line, used = [], 0.0
        self.starts = [0]
        words = self.words(min(widths))
        for n, (space, word, size) in enumerate(words):
            if word[0][0] == "break":
                line.append(word[0])
                finish(True)
                continue
            gap = pdfmetrics.stringWidth(" ", space[1].fontName, space[1].fontSize) if space and line else 0
            if word[0][0] == "tab":
                begins = self.style.leftIndent + (self.style.firstLineIndent if not lines else 0)
                size = self.tab_width(words, n, begins + used + gap, begins + room())
                if line and used + gap + size > room() + 1e-6:
                    finish()
                    gap = 0
                    size = self.tab_width(words, n, self.style.leftIndent, self.style.leftIndent + room())
                word = [("tab", word[0][1], size)]
            if line and used + gap + size > room() + 1e-6:
                finish()
                if space:  # it goes with the next line, so that a part split off after a page keeps its spaces
                    ended.append(space)
                gap = 0
            if space and line:
                line.append(space)
            first = word[0]
            if first[0] == "formula" and not line:
                size -= 0 if first[2].first else first[2].lead
            line += word
            used += gap + size
        if line:
            finish()
        self.ended = ended
        return ParaLines(kind=1, lines=lines)

    def tab_width(self, words, n, here, end):
        """How wide the tab words[n] is, and what stands in it, for a tab that begins at the place here; the line ends at
        the place end. What comes after it up to the next tab may stand left of the tab stop."""
        width = up_to_sign = 0
        for space, word, size in words[n + 1:]:
            if word[0][0] in ("tab", "break"):
                break
            if space and width:
                width += self.measure(" ", space[1])
            for kind, frag, content in word if not up_to_sign else ():
                m = re.search(r"[.,](?=\d*\D*$)", content) if kind == "text" else None
                if m:
                    up_to_sign = width + self.measure(content[:m.start()], frag)
            width += size
        place, kind, leader = extras.next_tab(here, self.style.leftIndent, getattr(self.style, "tabs", ()), end)
        place -= {"r": width, "c": width / 2, "d": up_to_sign or width}.get(kind, 0)
        return TabWidth(max(place - here, 0), leader)

    def line(self, parts, room, used, forced):
        """The FragLine for the parts of a line."""
        high, deep = self.style.leading * 5 / 6, self.style.leading / 6
        words, spaces = [], 0
        started = False
        for kind, frag, content in parts:
            if kind == "formula":
                new = frag.clone(text="")
                size = content.size * content.scale
                piece = copy.copy(content)
                piece.before = content.lead if started and not content.first else 0
                new.cbDefn = ABag(kind="img", image=piece, width=piece.before + content.box.w * size, valign=-content.box.d * size,
                                  height=(content.box.h + content.box.d) * size)
                rise = getattr(frag, "rise", 0)
                new.cbDefn.valign += rise
                high = max(high, content.box.h * size + rise + 1)
                deep = max(deep, content.box.d * size - rise + 1)
                words.append(new)
            elif kind == "tab":
                words.append(leader_line(frag, content))
            elif kind in ("text", "space"):
                ascent, descent = pdfmetrics.getAscentDescent(frag.fontName, frag.fontSize)
                if getattr(self.style, "autoLeading", "") == "max":
                    high, deep = max(high, ascent), max(deep, -descent)
                spaces += content.count(" ")
                if words and words[-1].source is frag:
                    words[-1].text += content
                else:
                    words.append(frag.clone(text=content))
            else:
                words.append(frag.clone(text=""))
                if kind == "picture":
                    defn = frag.cbDefn
                    low = frag.fontSize - (1.2 * frag.fontSize + defn.height) / 2 if defn.valign == "middle" else 0
                    low = defn.valign if isinstance(defn.valign, (int, float)) else low
                    high, deep = max(high, low + defn.height), max(deep, -low)
            words[-1].source = frag if kind in ("text", "space") else None
            started = started or kind != "mark"
        return FragLine(extraSpace=room - used, wordCount=spaces + 1, lineBreak=forced, words=words,
                        fontSize=high - self.style.leading * 5 / 6 + self.style.fontSize, ascent=high, descent=-deep, maxWidth=room, sFW=0)

    def _get_split_blParaFunc(self):
        def part(lines, start, stop):
            return self.ended[self.starts[start]:self.starts[stop]]
        return part


# ---------- reading marks over Japanese and Chinese words ----------
NO_START = set("、。，．・：；？！゛゜ヽヾゝゞ々ー’”）〕］｝〉》」』】°′″℃¢％‰‐–—…‥ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶ〜～｠»,.:;?!)]}%")
TEXT_UNIT = re.compile(IDEOGRAPH.pattern + "|[^" + IDEOGRAPH.pattern[1:] + "+")  # one such sign, or a run of others
NO_END = set("‘“（〔［｛〈《「『【｟«([{")


class Word:
    """A word with a reading mark: both as lists of (frag, text), their widths, and the width that they take together."""

    def __init__(self, parts, mark, measure):
        self.parts, self.mark = parts, mark
        self.size = sum(measure(text, frag) for frag, text in parts)
        self.mark_size = sum(measure(text, frag) for frag, text in mark) * 0.5
        self.width = max(self.size, self.mark_size)

    def divided(self, room, measure):
        """The word, or its parts if it is too long to stay on one line, each with its share of the mark."""
        signs = [(frag, char) for frag, text in self.parts for char in text]
        count = min(len(signs), int(self.width / (room * 0.25)) + 1) if self.width > room * 0.4 else 1
        if count == 1:
            return [self]
        marks = [(frag, char) for frag, text in self.mark for char in text]
        cuts = [[len(part) * n // count for part in (signs, marks)] for n in range(count + 1)]
        for cut in cuts[1:-1]:  # words of a mark in Latin letters stay whole
            spaces = [n + 1 for n, (_, char) in enumerate(marks) if char == " "]
            cut[1] = min(spaces, key=lambda n: abs(n - cut[1])) if spaces else cut[1]
        return [Word(signs[a:b], marks[c:d], measure) for (a, c), (b, d) in zip(cuts, cuts[1:])]


class RubyParagraph(FormulaParagraph):
    """A paragraph with reading marks over some words, which stay with their words when the lines are broken. The marks
    are drawn after the text of the paragraph, so that a search finds words with marks over each of their letters."""

    spaces = re.compile(BLANK.pattern.replace("\u3000", ""))  # the wide space of Asian text keeps its width
    waiting = None  # the marks to draw: (x, y, text, frag)

    def parts(self):
        if any(isinstance(frag, tuple) for frag in self.frags):
            return self.frags
        whole, inside = self.frags, None
        self.frags, words = [], {}
        for frag in whole:
            defn = getattr(frag, "cbDefn", None)
            if getattr(defn, "name", None) == "ruby":
                if defn.label == "word":
                    word, mark = [], []
                elif defn.label == "end" and word:
                    self.frags.append(frag)
                    words[id(frag)] = Word(word, mark, self.measure)
                inside = {"word": word, "reading": mark}.get(defn.label)
            elif inside is None:
                self.frags.append(frag)
            elif frag.text:
                inside.append((frag, frag.text))
        found = [("word", part[1], words[id(part[1])]) if id(part[1]) in words else part for part in super().parts()]
        self.frags = whole
        return found

    def units(self, room):
        """The parts in pieces between which a line may be broken: (part, width, first sign, last sign)."""
        for part in self.frags:
            kind, frag, content = part
            if kind == "text":
                for text in TEXT_UNIT.findall(content):
                    width = self.measure(text, frag)
                    for piece in text if width > room else (text,):
                        yield ("text", frag, piece), self.measure(piece, frag), piece[0], piece[-1]
            elif kind == "word":
                for word in content.divided(room, self.measure):
                    text = "".join(text for _, text in word.parts)
                    yield ("word", frag, word), word.width, text[:1], text[-1:]
            elif kind == "formula":
                width = content.box.w * content.size
                content.scale = min(1, room / max(width, 1e-6))
                sign = "" if content.first else " " if content.whole > room * 0.4 else "x"  # " ": may start a line
                yield part, width * content.scale + (0 if content.first else content.lead), sign, "x"
            else:
                yield part, getattr(frag.cbDefn, "width", 0) if kind == "picture" else 0, "", ""

    def words(self, room):
        words, current, size, space, last = [], [], 0.0, None, ""

        def finish():
            nonlocal current, size, space, last
            if current:
                words.append((space, current, size))
                current, size, space = [], 0.0, None
            last = ""
        for part, width, first, end in self.units(room):
            if part[0] == "space":
                finish()
                space = part
                continue
            if part[0] == "break":
                finish()
                words.append((None, [part], 0))
                space = None
                continue
            if first == " " or first and last and (is_ideograph(first) or is_ideograph(last)) and \
                    first not in NO_START and last not in NO_END or current and width and size + width > room:
                finish()
            current.append(part)
            size += width
            last = end or last
        finish()
        return words

    def line(self, parts, room, used, forced):
        shown = []
        for part in parts:
            if part[0] != "word":
                shown.append(part)
                continue
            word = part[2]
            frag, _ = word.parts[0]
            edge = (word.width - word.size) / 2
            shown.append(("picture", self.over(word, frag), ""))
            if edge:
                shown.append(("picture", blank(frag, edge), ""))
            shown += [("text", frag, text) for frag, text in word.parts]
            if edge:
                shown.append(("picture", blank(frag, edge), ""))
        return super().line(shown, room, used, forced)

    def over(self, word, frag):
        """An empty place before the word that draws its mark."""
        new = blank(frag, 0)
        size = max(frag.fontSize for frag, _ in word.parts)
        new.cbDefn.image = Mark(self, word, size)
        new.cbDefn.height = size * 1.4 + getattr(frag, "rise", 0)
        return new

    def draw(self):
        self.waiting = []
        super().draw()
        for x, y, word, size in self.waiting:
            signs = sum(len(text) for _, text in word.mark)
            if not signs:  # a part of a long word with a short mark
                continue
            asian = all(is_ideograph(char) for _, text in word.mark for char in text if char != " ")
            space = (word.width - word.mark_size) / signs if asian else 0  # between the signs, half of it at the ends
            x += space / 2 if asian else (word.width - word.mark_size) / 2
            for frag, text in word.mark:
                self.canv.setFillColor(frag.textColor)
                self.canv.setFont(frag.fontName, frag.fontSize / 2)
                self.canv.drawString(x, y + size * (0.93 if asian else 0.98), text, charSpace=space)
                x += self.measure(text, frag) / 2 + space * len(text)
        self.waiting = None


class Mark:
    """The place where a word with a reading mark starts; it tells its paragraph where to draw the mark."""

    def __init__(self, paragraph, word, size):
        self.paragraph, self.word, self.size = paragraph, word, size

    def draw(self, text, x):
        y = text.XtraState.cur_y + getattr(self.word.parts[0][0], "rise", 0)
        self.paragraph.waiting.append((x, y, self.word, self.size))
        return 0, 0


# ---------- text from right to left ----------
class Blank:
    """An empty place in a line, or a mark such as a vowel sign (char) at its place over or under a letter."""

    def __init__(self, char="", frag=None, shift=(0, 0)):
        self.char, self.frag, self.shift = char, frag, shift

    def draw(self, text, x):
        if self.char:
            state = text.XtraState
            text._setFont(self.frag.fontName, self.frag.fontSize)
            text._code.append("1 0 0 1 %.4f %.4f Tm" % (x + self.shift[0], state.cur_y + self.shift[1]))
            text._textOut(self.char)
            text._code.append("1 0 0 1 %.4f %.4f Tm" % (text._x0, state.cur_y))
        return 0, 0


def blank(frag, width, char="", shift=(0, 0)):
    """A frag that keeps width points free, and draws char if there is one."""
    new = frag.clone(text="")
    new.cbDefn = ABag(kind="img", image=Blank(char, frag, shift), width=width, height=0, valign=0)
    return new


# ---------- comments ----------
class CommentAnnotation(pdfdoc.Annotation):
    """A note that PDF readers show as a small sign and open with a click."""
    permitted = pdfdoc.Annotation.permitted + ("Name",)

    def __init__(self, **entries):
        self.entries = entries

    def Dict(self):
        return self.AnnotationDict(Subtype="/Text", Name="/Comment", **self.entries)


# The sign of a comment, 10 units wide and high: a yellow bubble with two lines of writing.
COMMENT_SIGN = b"""1 0.86 0.3 rg 0.55 0.42 0 RG 0.7 w 1 j
0.5 3 m 0.5 9.5 l 9.5 9.5 l 9.5 3 l 5 3 l 2.6 0.6 l 2.6 3 l h B
0.8 w 2.3 7.5 m 7.7 7.5 l S 2.3 5.3 m 6.3 5.3 l S"""


class CommentMark:
    """The place of a comment in a line of text."""

    def __init__(self, writer, number, size):
        self.writer, self.number, self.size = writer, number, size

    def draw(self, text, x):
        canvas, size = text._canvas, self.size * 0.8
        x, y = x + self.size * 0.08, text.XtraState.cur_y + self.size * 0.08
        author, date, lines = self.writer.comments[self.number]
        entries = {"T": pdfdoc.PDFString(author)} if author else {}
        if date:
            entries["M"] = pdfdoc.PDFString("D:" + re.sub(r"\D", "", date[:19]))
        canvas._addAnnotation(CommentAnnotation(
            Rect=canvas._absRect((x, y, x + size, y + size), 1), Contents="\n".join(lines), C=pdfdoc.PDFArray([1, 0.86, 0.3]),
            AP=pdfdoc.PDFDictionary({"N": self.sign(canvas)}), **entries))
        self.writer.shown_comments.add(self.number)
        return 0, 0

    @staticmethod
    def sign(canvas):
        """The drawing of the sign, which is in the file once."""
        if canvas.comment_sign is None:
            canvas.comment_sign = canvas._doc.Reference(pdfdoc.PDFStream(pdfdoc.PDFDictionary({
                "Type": pdfdoc.PDFName("XObject"), "Subtype": pdfdoc.PDFName("Form"),
                "BBox": pdfdoc.PDFArray([0, 0, 10, 10])}), COMMENT_SIGN))
        return canvas.comment_sign


class Leveled(str):
    """Text that knows in which direction each of its characters runs."""
    levels = ()

    def __iter__(self):
        for char, level in zip(str(self), self.levels):
            yield leveled(char, (level,))


def leveled(text, levels):
    new = Leveled(text)
    new.levels = levels
    return new


_GLYPH_BOXES = {}


def glyph_box(font_name, size, char):
    """(left, bottom, right, top) of what the font draws for char, in points; None if it draws nothing."""
    face = pdfmetrics.getFont(font_name).face
    key = (id(face), char)
    if key not in _GLYPH_BOXES:
        box = None
        glyph = face.charToGlyph.get(ord(char))
        try:
            if glyph is not None and face.glyphPos[glyph + 1] > face.glyphPos[glyph]:
                box = struct.unpack_from(">4h", face.get_table("glyf"), face.glyphPos[glyph] + 2)
        except (AttributeError, IndexError, KeyError, struct.error):
            pass
        if len(_GLYPH_BOXES) > 5000:
            _GLYPH_BOXES.clear()
        _GLYPH_BOXES[key] = face, box  # the face is kept, so that its id stays its own
    box = _GLYPH_BOXES[key][1]
    return box and tuple(v * size / face.unitsPerEm for v in box)


class RtlParagraph(FormulaParagraph):
    """A paragraph with text written from right to left. The lines are broken in the order in which the text is read;
    then the characters of each line are put in the order of the page."""

    rtl = True  # the paragraph starts at the right
    indent = 0  # of the first line
    label = ""  # the number or sign of a list, at the right

    def parts(self):
        found = super().parts()
        if found is self.frags:
            return found
        text = "".join(content if kind in ("text", "space") else "" if kind == "mark" else "\ufffc"
                       for kind, _, content in found)
        places = []
        at = 0
        for kind, _, content in found:
            if kind == "formula":
                places.append(at)
            at += len(content) if kind in ("text", "space") else kind != "mark"
        levels = fb2_bidi.levels(text, self.rtl, places)
        out, at = [], 0
        if self.indent and found:
            frag = next((frag for kind, frag, _ in found if kind == "text"), found[0][1])
            out.append(("picture", blank(frag, self.indent), leveled("", (int(self.rtl),))))
        for kind, frag, content in found:
            if kind in ("text", "space"):
                content = leveled(content, levels[at:at + len(content)])
                at += len(content)
            elif kind == "picture":
                content = leveled("", (levels[at],))
                at += 1
            elif kind != "mark":
                at += 1
            out.append((kind, frag, content))
        return out

    @staticmethod
    def measure(text, frag):
        """The width of text without the marks that stand over and under the letters."""
        if fb2_bidi.INVISIBLE.search(text) or any(map(unicodedata.combining, text)):
            text = "".join(c for c, level in zip(str(text), text.levels) if not fb2_bidi.INVISIBLE.match(c)
                           and not (level % 2 and unicodedata.combining(c)))
        return pdfmetrics.stringWidth(text, frag.fontName, frag.fontSize)

    def find_breaks(self, width):
        found = super().find_breaks(width)
        if self.rtl and self.style.alignment == TA_JUSTIFY:
            for n, line in enumerate(found.lines):  # the lines that are not as wide as the others start at the right
                last = n == len(found.lines) - 1 and not getattr(self, "_JustifyLast", False)
                if (last or line.lineBreak) and line.extraSpace > 0 and line.words:
                    line.words.insert(0, blank(line.words[0], line.extraSpace))
                    line.extraSpace = 0
        return found

    def line(self, parts, room, used, forced):
        units = []  # [level, kind, frag, content, marks]
        for kind, frag, content in parts:
            if kind not in ("text", "space"):
                level = 2 if kind == "formula" else content.levels[0] if kind == "picture" else \
                    units[-1][0] if units else int(self.rtl)
                units.append([level, kind, frag, content, ""])
                continue
            for char, level in zip(str(content), content.levels):
                if fb2_bidi.INVISIBLE.match(char):
                    continue
                if level % 2 and unicodedata.combining(char) and units and units[-1][1] == "text":
                    units[-1][4] += char
                    continue
                units.append([level, kind, frag, fb2_bidi.MIRRORED.get(char, char) if level % 2 else char, ""])
        out = []
        for n in fb2_bidi.visual_order([unit[0] for unit in units], int(self.rtl)):
            _, kind, frag, content, marks = units[n]
            if out and kind in ("text", "space") and out[-1][0] == "text" and out[-1][1] is frag:
                out[-1][2].append(content)
            elif kind in ("text", "space"):
                out.append(("text", frag, [content]))
            else:
                out.append((kind, frag, content))
            if marks:
                out += [("picture", mark, "") for mark in self.marks(content, marks, frag)]
        parts = [(kind, frag, "".join(content) if kind == "text" else content) for kind, frag, content in out]
        return super().line(parts, room, used, forced)

    @staticmethod
    def marks(letter, marks, frag):
        """The marks over and under a letter, each at its place."""
        name, size = frag.fontName, frag.fontSize
        advance = pdfmetrics.stringWidth(letter, name, size)
        left, bottom, right, top = glyph_box(name, size, letter) or (0, 0, advance, size * 0.5)
        gap = size * 0.06
        hebrew = letter < "\u0600" or "\ufb1d" <= letter < "\ufb50"
        for mark in sorted(marks, key=lambda c: 0 if c == "\u0651" else 1):  # shadda stands nearest to the letter
            box = glyph_box(name, size, mark)
            if box is None:
                continue
            middle = (left + right) / 2
            if mark in "\u05c1\u05b9\u05c2":  # the dots at the right and left top of a Hebrew letter
                middle = right - (box[2] - box[0]) / 2 if mark == "\u05c1" else left + (box[2] - box[0]) / 2
            up = 0
            kind = unicodedata.combining(mark)
            if not hebrew and kind in (27, 28, 30, 31, 33, 34, 35, 230):
                up = max(0, top + gap - box[1])
                top = box[3] + up
            elif not hebrew and kind in (29, 32, 220):
                up = min(0, bottom - gap - box[3])
                bottom = box[1] + up
            yield blank(frag, 0, mark, (middle - (box[0] + box[2]) / 2 - advance, up))

    def draw(self):
        super().draw()
        lines = getattr(self.blPara, "lines", None)
        if self.label and lines:
            size = self.style.bulletFontSize
            self.canv.setFont(self.style.bulletFontName, size)
            self.canv.setFillColor(self.style.textColor)
            self.canv.drawRightString(self.width - self.style.bulletIndent, self.height - lines[0].fontSize, self.label)

    def split(self, *room):
        parts = super().split(*room)
        for n, part in enumerate(parts):
            if part is not self:
                part.rtl = self.rtl
                if n == 0:
                    part.label = self.label
        return parts


def on_page(text, rtl):
    """One line of text in the order of the page."""
    levels = fb2_bidi.levels(text, rtl)
    return "".join(fb2_bidi.MIRRORED.get(text[n], text[n]) if levels[n] % 2 else text[n]
                   for n in fb2_bidi.visual_order(levels, int(rtl)))


class RtlContentsLine(RtlParagraph):
    """A line of the table of contents, with the page number at the left."""

    page, key = 0, None

    def draw(self):
        super().draw()
        style, line, canvas = self.style, self.blPara.lines[-1], self.canv
        y = self.height - style.leading * (len(self.blPara.lines) - 1) - line.fontSize
        width = pdfmetrics.stringWidth(str(self.page), style.fontName, style.fontSize)
        canvas.setFont(style.fontName, style.fontSize)
        canvas.setFillColor(style.textColor)
        canvas.drawString(0, y, str(self.page))
        dots = pdfmetrics.stringWidth(" . ", style.fontName, style.fontSize)
        canvas.drawString(width, y, " . " * int((style.leftIndent + line.extraSpace - width) / dots))
        if self.key:
            canvas.linkRect("", self.key, (0, y, width, y + style.leading), relative=1)


class RtlContents(TableOfContents):
    """The table of contents of a book written from right to left."""

    writer = None

    def wrap(self, availWidth, availHeight):
        rows = []
        for level, text, page, key in self._lastEntries or [(0, "0", 0, None)]:
            line = self.writer.rtl_paragraph(f'<a href="#{key}">{text}</a>' if key else text, self.getLevelStyle(level),
                                             kind=RtlContentsLine)
            line.page, line.key = self.writer.page_label(page), key
            rows.append([line])
        self._table = Table(rows, colWidths=(availWidth,), style=self.tableStyle)
        self.width, self.height = self._table.wrapOn(self.canv, availWidth, availHeight)
        return self.width, self.height


# ---------- page layout with footnotes ----------
class Note:
    """A footnote: its number and the flowables of its text."""

    def __init__(self, number, flows):
        self.number = number
        self.flows = flows
        self.height = 0


class WithNotes(Flowable):
    """A paragraph with note references. Its footnotes need room at the bottom of the page where
    the paragraph ends up, so the paragraph claims that room as well; once it is placed, the room
    moves to the bottom of the page (see BookDoc.afterFlowable)."""

    def __init__(self, para, notes, doc):
        super().__init__()
        self.para = para
        self.notes = notes
        self.doc = doc
        self.notes_height = 0

    def notes_needed(self, width):
        height = 0 if self.doc.page_notes else SEPARATOR
        for note in self.notes:
            note.height = sum(f.wrap(width, 1e6)[1] + f.getSpaceAfter() for f in note.flows)
            height += note.height
        return height

    def wrap(self, aw, ah):
        self.notes_height = self.notes_needed(aw)
        w, h = self.para.wrap(aw, max(ah - self.notes_height, 1))
        self.width, self.height = w, h + self.notes_height
        return self.width, self.height

    def split(self, aw, ah):
        need = self.notes_needed(aw)
        parts = self.para.split(aw, ah - need) if ah - need > 0 else []
        if len(parts) < 2:
            return self.with_fewer_notes(aw, ah) if self.doc.frame._atTop else []
        first, rest = [], []
        numbers = note_marks(parts[0])
        for note in self.notes:
            (first if note.number in numbers else rest).append(note)
        out = [WithNotes(parts[0], first, self.doc) if first else parts[0]]
        out.extend(WithNotes(p, rest, self.doc) if rest and i == 0 else p for i, p in enumerate(parts[1:]))
        return out

    def with_fewer_notes(self, aw, ah):
        """The parts for two pages where not even one line fits on an empty page with all of its notes: the last notes go
        to the next page."""
        for count in range(len(self.notes) - 1, 0, -1):
            room = ah - WithNotes(self.para, self.notes[:count], self.doc).notes_needed(aw)
            parts = [self.para] if self.para.wrap(aw, ah)[1] <= room else self.para.split(aw, room) if room > 0 else []
            if parts:
                following = parts[1:] or [Spacer(0, 0)]
                return [WithNotes(parts[0], self.notes[:count], self.doc),
                        WithNotes(following[0], self.notes[count:], self.doc), *following[1:]]
        return []

    def drawOn(self, canvas, x, y, _sW=0):
        self.para._frame = getattr(self, "_frame", None)
        self.para.drawOn(canvas, x, y + self.notes_height, _sW)
        self.doc.page_notes.extend(self.notes)
        for note in self.notes:
            self.doc.writer.note_pages[note.number] = (self.doc.page, None)
        self.doc.notes_shift += self.notes_height

    def getSpaceBefore(self):
        return self.para.getSpaceBefore()

    def getSpaceAfter(self):
        return self.para.getSpaceAfter()


class Picture(Image):
    """A picture with a place of its own."""
    place = "center", 0, 0  # as extras.picture_place gives it

    def _hAlignAdjust(self, x, sW=0):
        side, left, right = self.place
        if not sW:  # beside the text
            return x
        return x + {"left": left, "center": (left + sW - right) / 2, "right": sW - right}[side]


class Beside(Flowable):
    """Pictures at the sides of the page and the lines of text beside them."""
    room = 10  # between a picture and the text
    least = 0.25  # of the width of the text: the room that the words of a paragraph beside a picture need

    def __init__(self, left, right, width):
        """left, right: the pictures of each side, from the top."""
        super().__init__()
        self.sides = left, right
        self.text_width = width
        wide = [max((img.drawWidth for img in side), default=-self.room) + self.room for side in self.sides]
        self.start, self.narrow = wide[0], width - sum(wide)
        self.high = max(sum(img.drawHeight + 4 for img in side) for side in self.sides)
        self.lines = []  # (paragraph, how far its top is from the top)
        self.used = self.after = 0

    def add(self, para):
        """Take the paragraph, or the lines of it for which there is room: (the lines taken, the paragraph with the rest)."""
        top = self.used + (max(para.getSpaceBefore(), self.after) if self.lines else 0)
        left = self.high - top
        style = para.style
        leading = style.leading
        if left < leading * 0.4:
            return None, para
        # An indented paragraph may have too little room left for its words, and one that begins left of the lines
        # would stand on the picture.
        indents = style.leftIndent + style.rightIndent + max(style.firstLineIndent, 0)
        if self.narrow - indents < self.text_width * self.least or style.leftIndent + min(style.firstLineIndent, 0) < 0:
            return None, para
        _, height = para.wrap(self.narrow, 1e6)
        rest = None
        count = para.lines_above(left - leading * 0.3)
        if count:
            parts = para.split_after(count, self.narrow, self.text_width)
            if len(parts) == 2:
                para, rest = parts
            height = para.wrap(self.narrow, 1e6)[1]
        self.lines.append((para, top))
        self.used, self.after = top + height, para.getSpaceAfter() if rest is None else 0
        return para, rest

    def wrap(self, aw, ah):
        return self.text_width, max(self.high, self.used)

    def drawOn(self, canvas, x, y, _sW=0):
        top = y + max(self.high, self.used)
        for n, side in enumerate(self.sides):
            down = 2
            for img in side:
                img.drawOn(canvas, x + self.text_width - img.drawWidth if n else x, top - down - img.drawHeight)
                down += img.drawHeight + 4
        for para, at in self.lines:
            para.drawOn(canvas, x + self.start, top - at - para.height)

    def getSpaceBefore(self):
        return self.lines[0][0].getSpaceBefore() if self.lines else 0

    def getSpaceAfter(self):
        return self.after


class RightSide(NullActionFlowable):
    """Leaves a page empty if the part of the document that begins on this new page would not begin on an odd or even one, as
    it asks for."""

    def __init__(self, pages):
        super().__init__()
        self.pages = pages

    def apply(self, doc):
        here = doc.page + doc.shift
        if doc.page > 1 + doc.writer.has_cover and (here % 2 != (self.pages.side == "odd") if self.pages.start is None
                                                    else (here - 1) % 2 == self.pages.start % 2):
            doc.empty_page = True
            doc.handle_pageBreak()


class PartStart(Flowable):
    """The place where a part of the document with headers and footers, or page numbers, of its own begins."""

    def __init__(self, number, doc):
        super().__init__()
        self.number = number
        self.doc = doc

    def wrap(self, aw, ah):
        return 0, 0

    def draw(self):
        """The headers of a page are those of the part at its top."""
        doc = self.doc
        doc.part = self.number
        pages = doc.writer.pages.get(self.number, extras.Pages())
        if pages.start is not None:  # the number of this page; if the part begins further down, seen from the next page on
            doc.shift = pages.start - self.canv.getPageNumber()
        if self._frame._atTop and self._frame is doc.pageTemplate.frames[0] and self._frame._y > self._frame._y2 - 1:
            doc.page_part, doc.part_begins = self.number, True
            doc.page_number = self.canv.getPageNumber() + doc.shift


def largest(para):
    """The size of the largest letters of a paragraph, also after it was laid out, when its words are kept with their looks."""
    return max((getattr(part, "fontSize", 0) for frag in para.frags for part in (
        [look for look, *_ in frag[1:]] if isinstance(frag, list) else [frag])), default=0)


def note_marks(para):
    """The footnote numbers whose marks are in a (split) paragraph."""
    found = set()
    for frag in getattr(para, "frags", []) or []:
        for part in [look for look, *_ in frag[1:]] if isinstance(frag, list) else [frag]:  # a word after the paragraph was split
            found.update(note_numbers(part))
    bl = getattr(para, "blPara", None)
    for line in getattr(bl, "lines", []) or []:
        for word in getattr(line, "words", []) or []:
            found.update(note_numbers(word))
        for frag in (line[1] if isinstance(line, tuple) else []):
            found.update(note_numbers(frag))
    return found


def note_numbers(frag):
    link = getattr(frag, "link", None) or []
    if isinstance(link, (list, tuple)):
        targets = [item[-1] if isinstance(item, tuple) and item else item for item in link]  # (its number, "#fbfn1")
    else:
        targets = [link]
    found = set()
    for target in targets:
        m = re.match(r"^#fbfn(\d+)$", str(target or ""))
        if m:
            found.add(int(m.group(1)))
    return found


class Columns(ActionFlowable):
    """Goes on with another number of columns on the same page."""

    def __init__(self, template):
        super().__init__()
        self.template = template

    def apply(self, doc):
        doc.take_columns(self.template)


SPACED = "FbLookSpaced:"  # stands in markup for the font around it with its letters further apart
COLUMN_GAP = 35.4  # points between columns side by side, as Word has it
MIN_COLUMN_HEIGHT = 48  # points: with less room left on a page, other columns begin on the next one


class BookDoc(BaseDocTemplate):
    def __init__(self, filename, writer, **kw):
        super().__init__(filename, **kw)
        self.writer = writer
        self.page_notes = []  # the footnotes at the bottom of the column being written
        self.column_notes = []  # those of the columns before it on this page: (frame, how high they begin, the notes)
        self.notes_frame = None  # the column being written
        self.low = 0  # the bottom of the columns being written
        self.unlike = False  # the columns being written are shorter than a page, or shall be of the same height
        self.to_balance = False
        self.notes_shift = 0
        self.last_level = 0
        self.part = self.page_part = 1  # of the document: at this place, and at the top of the page
        self.part_begins = False  # with this page
        self.page_count = self.pages_before = 0  # pages made this time, and the time before
        self.shift = 0  # what the document adds to the number of a page, counted from the first one of the file
        self.page_number = 1  # as the document counts them
        self.empty_page = False  # it is left empty so that the next one is odd or even
        self.labels, self.labels_before = {}, {}  # number of a page in the file -> how the document writes it, likewise
        templates = []
        for n, (paper, top, bottom, columns) in enumerate(writer.all_sheets):
            width, gap = column_width(paper.width - paper.left - paper.right, columns)
            frames = [Frame(paper.left + (width + gap) * column, bottom, width, paper.height - top - bottom, id=f"text{column}",
                            leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0) for column in range(columns)]
            if writer.rtl_book:
                frames.reverse()
            size = {"pagesize": (paper.width, paper.height)} if n else {}
            templates.append(PageTemplate(f"page{n}", frames, onPage=self.page_start, onPageEnd=self.page_end, **size))
        for template, sheet in zip(templates, writer.all_sheets):
            template.sheet = sheet
        self.addPageTemplates(templates)

    def page_start(self, canvas, doc):
        self.page_notes, self.column_notes, self.notes_frame = [], [], None
        self.notes_shift = 0
        self.low, self.unlike, self.to_balance = self.pageTemplate.sheet[2], False, len(self.pageTemplate.frames) > 1
        self.under_text = len(canvas._code)  # the place in the page for what lies under its text
        self.page_part = self.part
        self.page_number = canvas.getPageNumber() + self.shift
        self.empty_page = False
        self.part_begins = self.part == 1 and canvas.getPageNumber() == 1 + self.writer.has_cover
        for frame in doc.pageTemplate.frames:
            frame._geom()  # undo the room the last page's footnotes took

    def page_end(self, canvas, doc):
        w = self.writer
        w.take_sheet(self.pageTemplate.sheet)
        self.end_column()
        for frame, low, notes in self.column_notes:
            left, width = frame._x1, frame._width
            y = low + sum(n.height for n in notes)
            canvas.saveState()
            canvas.setLineWidth(0.5)
            start = left + (width * 2 / 3 if w.rtl_book else 0)
            canvas.line(start, y + SEPARATOR * 0.6, start + width / 3, y + SEPARATOR * 0.6)
            canvas.restoreState()
            for note in notes:
                w.note_pages[note.number] = (w.note_pages[note.number][0], canvas.getPageNumber())
                for f in note.flows:
                    _, h = f.wrap(width, 1e6)
                    y -= h
                    f.drawOn(canvas, left, y)
                    y -= f.getSpaceAfter()
        self.page_count = canvas.getPageNumber()
        self.note_label()
        first = self.part_begins or canvas.getPageNumber() == 1 + w.has_cover
        border = extras.Border.read(w.pages.get(self.page_part, extras.Pages()).border)
        if border and not (canvas.getPageNumber() == 1 and w.has_cover) and not self.empty_page and \
                (border.show == "all" or (border.show == "first") == first):
            shown = {kind for part, kind, _ in w.heads if part == self.page_part}
            left, top, right, bottom = border.box(w.paper._replace(top=w.top, bottom=w.bottom), shown)
            right, top = w.page_w - right, w.page_h - top
            for side, ends in (("left", (left, bottom, left, top)), ("right", (right, bottom, right, top)),
                               ("top", (left, top, right, top)), ("bottom", (left, bottom, right, bottom))):
                if side in border.sides:
                    draw_edge(canvas, ends, border.sides[side])
        if w.heads and not (canvas.getPageNumber() == 1 and w.has_cover) and not self.empty_page:
            text = canvas._code[self.under_text:]
            del canvas._code[self.under_text:]
            w.draw_heads(canvas, self.page_number, self.pages_before or self.page_count,
                         self.page_part, self.part_begins)
            canvas._code.extend(text)
        if w.page_numbers and not (canvas.getPageNumber() == 1 and w.has_cover) and not self.empty_page:
            canvas.saveState()
            canvas.setFont("FbBody", w.size * 0.82)
            canvas.drawCentredString(w.left + w.full_w / 2, w.paper.footer,
                                     str(canvas.getPageNumber()))
            canvas.restoreState()

    def end_column(self):
        """Keep the footnotes of the column that ends."""
        if self.page_notes:
            self.column_notes.append((self.notes_frame, self.low, self.page_notes))
        self.page_notes = []

    def handle_frameBegin(self, *args, **kw):
        self.end_column()
        self.notes_frame = self.frame
        super().handle_frameBegin(*args, **kw)

    def handle_flowable(self, flowables):
        if self.to_balance:
            self.to_balance = False
            self.balance(flowables)
        if self.unlike and hasattr(flowables[0], "_postponed"):  # a whole page may still have room for it
            flow = flowables[0]
            del flow._postponed
            edits = getattr(getattr(self, "_multiBuildEdits", None), "__self__", ())
            for n in reversed(range(len(edits))):
                if edits[n][1] is flow and edits[n][-1] == "_postponed":
                    del edits[n]
                    break
        super().handle_flowable(flowables)

    def take_columns(self, name):
        """Go on below the text of this page with the columns of the template name."""
        template = next(t for t in self.pageTemplates if t.id == name)
        frames = self.pageTemplate.frames
        used = frames[:frames.index(self.frame) + 1]
        self.end_column()
        top = min(frame._y for frame in used)
        low = max([self.low] + [at + SEPARATOR + sum(note.height for note in notes) for _, at, notes in self.column_notes])
        if top - low < MIN_COLUMN_HEIGHT and self._curPageFlowableCount:
            self.handle_nextPageTemplate(name)
            self.handle_pageBreak()
            return
        self.pageTemplate = template
        for frame in template.frames:
            frame._geom()
            frame._reset()
            frame._y, frame._y1p = top, low
        self.low, self.unlike, self.to_balance = low, True, len(template.frames) > 1
        self.frame = template.frames[0]
        self.handle_frameBegin()

    def balance(self, flowables):
        """Make the columns that begin here of the same height, if what stands in them ends on this page and something
        else follows below them."""
        frames = self.pageTemplate.frames
        flows, high = [], frames[0]._y - frames[0]._y1p
        width, room = frames[0]._width, high * len(frames)
        for flow in flowables:
            if isinstance(flow, Columns):
                break
            flow.canv = self.canv  # a table of contents asks for it
            if isinstance(flow, (PageBreak, NextPageTemplate)):
                return
            flows.append(flow)
            if not isinstance(flow, ActionFlowable):
                room -= flow.wrap(width, 1e6)[1]
                if room < 0:
                    return
        else:
            return
        least = (high * len(frames) - room) / len(frames)
        if not fits_columns(flows, width, high, len(frames)):
            return
        while high - least > 2:
            middle = (high + least) / 2
            if fits_columns(flows, width, middle, len(frames)):
                high = middle
            else:
                least = middle
        self.unlike = True
        for frame in frames[:-1]:
            frame._y1p = max(frame._y1p, frame._y - high - 0.5)

    def note_label(self):
        if self.writer.pages:
            self.labels[self.page] = extras.page_number(self.page_number, self.writer.pages.get(
                self.page_part, extras.Pages()).format)

    def afterFlowable(self, flowable):
        fb2_cancel.check()  # each paragraph, table or picture laid out on a page
        if self.notes_shift:
            self.frame._y += self.notes_shift
            self.frame._y1p += self.notes_shift
            self.notes_shift = 0
        entry = getattr(flowable, "toc_entry", None)
        if entry is None and isinstance(flowable, WithNotes):
            entry = getattr(flowable.para, "toc_entry", None)
        if entry:
            level, text, key, in_toc = entry
            outline_level = min(max(level - 1, 0), self.last_level + 1)
            self.canv.addOutlineEntry(text, key, level=outline_level, closed=outline_level >= 1)
            self.last_level = outline_level
            if in_toc:
                self.notify("TOCEntry", (level - 1, self.writer.contents_text(text), self.page, key))

    def _allSatisfied(self):
        """Called by multiBuild: False to make all pages once more, here because their number has changed."""
        same = not self.writer.counts_pages or self.page_count == self.pages_before
        same = same and self.labels == self.labels_before
        self.pages_before, self.labels_before, self.labels = self.page_count, self.labels, {}
        return super()._allSatisfied() and same

    def handle_documentBegin(self):
        self.last_level = -1
        self.part = 1
        first = self.writer.pages.get(1, extras.Pages()).start
        self.shift = 0 if first is None else first - 1  # a cover counts, as in the document
        super().handle_documentBegin()


def column_width(width, columns):
    """(the width of each of so many columns side by side, the room between them)."""
    gap = min(COLUMN_GAP, width * 0.07) if columns > 1 else 0
    return (width - gap * (columns - 1)) / columns, gap


def fits_columns(flows, width, high, columns):
    """True if the flowables fit in so many columns of this height."""
    waiting, y, after, new = list(reversed(flows)), high, 0, True
    while waiting:
        flow = waiting.pop()
        if isinstance(flow, ActionFlowable):
            continue
        before = 0 if new else max(flow.getSpaceBefore() - after, 0)
        needed = flow.wrap(width, max(y - before, 1))[1]
        if needed <= y - before:
            y -= before + needed + flow.getSpaceAfter()
            after, new = flow.getSpaceAfter(), new and not needed
            continue
        parts = flow.split(width, y - before) if y > before else []
        if len(parts) > 1:
            waiting += reversed(parts[1:])
        else:
            if new:
                return False
            waiting.append(flow)
        columns -= 1
        if not columns:
            return False
        y, after, new = high, 0, True
    return True


# ---------- the writer ----------
EDGE_DASHES = {"dotted": (1, 1.5), "dashed": (4, 2)}


def joined_lines(lines):
    """The commands for the lines of the cells of a table, with the lines that continue each other in one command: a long
    table with a command for every side of every cell takes very long to spread over its pages. Where two cells say
    different things of the line between them, that of the cell to the right or below is drawn last, as it comes later."""
    kinds = {}  # (name, how the line looks) -> [how it looks, {row or column: the cells along it}]
    for name, start, end, *look in lines:
        places = kinds.setdefault((name, repr(look)), [look, {}])[1]
        if name in ("LINEABOVE", "LINEBELOW"):
            places.setdefault(start[1], set()).update(range(start[0], end[0] + 1))
        else:
            places.setdefault(start[0], set()).update(range(start[1], end[1] + 1))
    found = []
    for wanted in ("LINEAFTER", "LINEBELOW", "LINEBEFORE", "LINEABOVE"):
        for (name, _), (look, places) in kinds.items():
            if name != wanted:
                continue
            for at in sorted(places):
                cells = sorted(places[at])
                first = last = cells[0]
                for cell in [*cells[1:], None]:
                    if cell != last + 1:
                        corners = ((first, at), (last, at)) if name in ("LINEABOVE", "LINEBELOW") else ((at, first), (at, last))
                        found.append((name, *corners, *look))
                        first = cell
                    last = cell
    return found


class BookTable(Table):
    """A table whose parts on the following pages stand at the same place as the first one."""
    whole = 0  # the rows with a height of their own stay in one piece, unless the place left is higher than this

    def split(self, aw, ah):
        parts = []
        if self.whole:
            self.splitInRow = 0
            parts = super().split(aw, ah)
            self.splitInRow = 1
        if not parts and ah >= self.whole:
            parts = super().split(aw, ah)
        for part in parts:
            part.hAlign, part.whole, part.spaceAfter = self.hAlign, self.whole, self.spaceAfter
        return parts


class SideBySide(Flowable):
    """Paragraphs of a line in a table cell of a header, at its left, in its middle and at its right."""

    def __init__(self, parts):
        super().__init__()
        self.parts = parts

    def wrap(self, room, height):
        self.width, self.height = room, max((part.wrap(room, height)[1] for part in self.parts), default=0)
        return self.width, self.height

    def draw(self):
        for part in self.parts:
            part.drawOn(self.canv, 0, 0)


class Framed(Flowable):
    """A line in a table cell of a header with lines at these sides."""

    def __init__(self, inner, sides):
        super().__init__()
        self.inner, self.sides = inner, sides

    def wrap(self, room, height):
        self.width, self.height = room, self.inner.wrap(room, height)[1] + 2 * HEAD_ROOM
        return self.width, self.height

    def draw(self):
        self.inner.drawOn(self.canv, 0, HEAD_ROOM)
        w, h = self.width, self.height
        for side, ends in (("left", (0, 0, 0, h)), ("right", (w, 0, w, h)), ("top", (0, h, w, h)), ("bottom", (0, 0, w, 0))):
            if side in self.sides:
                draw_edge(self.canv, ends, self.sides[side])


class PdfWriter:
    def __init__(self, root, options):
        self.root = root
        self.options = options
        self.details = book_info(root)
        lang_el = find(root, "description", "title-info", "lang")
        self.lang = ((lang_el.text or "").strip().lower() if lang_el is not None else "")
        self.short_lang = self.lang.split("-")[0]
        self.binaries = {b.get("id"): b for b in root if local(b.tag) == "binary" and b.get("id")}
        self.bodies = [b for b in root if local(b.tag) == "body"]
        self.warnings = []
        self.warned = set()
        # FB2 picture name: (its file in self.tmp, width in points, height in points) or None. The pictures
        # wait on disk, not in memory, and are given to the PDF maker by file name, so that it copies a
        # JPEG picture as it is instead of unpacking every picture into pixels.
        self.pictures = {}
        self.tmp = None  # folder for the pictures
        self.size = options.font_size
        margin = options.margins * cm
        paper = extras.Paper(*(v * cm for v in PAPER_SIZES[options.paper]), *[margin] * 4, margin / 2, margin / 2)
        self.papers = extras.papers(root)  # number of a part -> the document's paper for it
        self.sheets = {}  # number of a part of the document -> how its pages are, see take_sheet()
        self.usual_sheet = paper, paper.top, paper.bottom, 1
        self.all_sheets = [self.usual_sheet]
        self.take_sheet(self.usual_sheet)
        self.has_cover = False
        self.notes = {}  # note section id: section, for notes that may become footnotes
        if options.footnotes:
            for body in self.bodies[1:]:
                for sec in body.iter():
                    if local(sec.tag) == "section" and sec.get("id"):
                        self.notes.setdefault(sec.get("id"), sec)
        self.footnoted = {}  # note section id: footnote number
        self.long_notes = {id for id, sec in self.notes.items() if extras.endnote(sec)}  # and those too long for the page bottom
        self.end_numbers = {}  # note section id of an endnote: its number as it is shown, "i"
        self.marks = {}  # footnote number: what is shown for it, the same or a mark typed by hand such as "*"
        self.marked = 0  # the footnotes with such a mark
        self.end_count = 0  # the endnotes with a number so far, in this part of the document if each begins with 1 again
        self.waiting_ends = []  # note section ids of the endnotes that have no place yet
        self.placed_ends = set()  # those that stand at the end of their part of the document
        self.note_pages = {}  # footnote number: (page of its mark, page of its text), for checks
        self.pending = []  # footnotes of the paragraph being written
        self.counter = 0
        self.in_cell = 0  # inside a table cell or a footnote: no footnotes there
        self.used_ids = set()
        self.doc = None
        self.chars = set()
        self.look_fonts = {}  # name of a font that some of the text has -> its alias, or None if it is not here
        self.spaced = {}  # (alias of a font, how far its letters are apart) -> its alias with that
        self.look_styles = {}  # (style, look) -> the style with that look
        self.text_size = self.size  # of the text being written
        self.small_caps = self.capitals = False
        self.formulas = {}  # MathML of a formula -> its number in self.shown, or None if it cannot be drawn
        self.shown = []  # the formulas as fb2_formula lays them out
        self.formula_room = fb2_formula.MAX_BOOK_SIZE  # characters of MathML that may still be laid out
        self.flat = {}  # MathML of a formula written in one line -> its element
        self.formula_chars = set()
        self.formula_fonts = None
        self.in_link = 0
        self.in_code = 0  # inside program code, whose spaces stay
        self.room = None  # the width of the table cell being written
        self.rtl_book = self.has_rtl = False  # written from right to left; has some text that is
        self.readings = self.length = 0  # letters of the reading marks in the book, and of its text
        self.rtl_styles = {}  # a style -> the same one for paragraphs that start at the right
        self.comments = extras.comments_of(root)
        self.comment_places = {}  # number of a comment -> which of its marks shows it: "", "end" or "start"
        self.shown_comments = set()
        for el in (el for body in self.bodies for el in body.iter(extras.COMMENT)):
            number, at = el.get("number"), el.get("at") or ""
            if number in self.comments and at in ("", "end", "start"):
                self.comment_places[number] = min(at, self.comment_places.get(number, at), key=("", "end", "start").index)
        self.heads = {}  # (part of the document, kind, page) -> lines, as extras.heads_of gives them
        for part, kind, page, lines in extras.heads_of(root):
            if any(piece if isinstance(piece, tuple) else piece.strip() for _, pieces in lines for piece in pieces) \
                    or (part, kind, page) not in self.heads:
                self.heads[part, kind, page] = lines
        self.pages = extras.pages_of(root)  # number of a part -> how it numbers its pages
        fields = {piece[0] for lines in self.heads.values() for piece in extras.pieces_in(lines)
                  if isinstance(piece, tuple) and not isinstance(piece, extras.Logo)}
        self.head_numbers = {}  # "page" and "pages" -> (the number, how it is written) on the page being made
        # A document that numbers its pages does it itself, and that of a word processor which does not has no numbers.
        self.page_numbers = "page" not in fields and root.get(extras.DOCUMENT) != "office" and options.headers
        self.counts_pages = "pages" in fields
        self.part = 1  # of the document, the one being written

    # ---------- helpers ----------
    def warn(self, href, problem):
        if (href, problem) in self.warned:
            return
        self.warned.add((href, problem))
        name = href if len(href) <= 60 else href[:57] + "..."
        self.warnings.append(f'Picture "{name}" {problem}')

    def new_key(self):
        self.counter += 1
        return f"fbk{self.counter}"

    def setup_fonts(self):
        wanted = self.options.font
        if wanted:
            family = next((found for name in (wanted, *TWINS.get(wanted.lower(), ())) if coverage(name, ()) >= 0
                           for found in [first_family("FbBody", (name,))] if found), None)
            if family:
                register_family("FbHead", family)
                self.fonts = (family, family)
            else:
                body = first_family("FbBody", BODY_FONTS, self.book_chars)
                head = first_family("FbHead", HEADING_FONTS, self.book_chars) or body
                if body is None:
                    raise ConversionError(NO_FONT)
                if head == body:
                    register_family("FbHead", body)
                self.warnings.append(f'The font "{wanted}" was not found on this computer, so {body} was used.')
                self.fonts = (body, head)
        else:
            body = first_family("FbBody", BODY_FONTS, self.book_chars)
            if body is None:
                raise ConversionError(NO_FONT)
            head = first_family("FbHead", HEADING_FONTS, self.book_chars)
            if head is None:
                register_family("FbHead", body)
                head = body
            self.fonts = (body, head)
        if not first_family("FbMono", MONO_FONTS, self.book_chars):
            register_family("FbMono", self.fonts[0])
        if self.formula_chars:
            first_family("FbMath", FORMULA_FONTS, {c for c in self.formula_chars if c.isalpha() and c < "\u2000"})
        self.setup_extra_fonts()

    def setup_extra_fonts(self):
        """Register more fonts for the characters that the main fonts do not have (Chinese, rare signs)."""
        self.known = {alias: known_chars(alias) for alias in ("FbBody", "FbHead", "FbMono")}
        self.extra = {}  # character: the alias of the font that has it
        self.asian_styles = {}
        missing = {c for c in self.all_chars
                   if needs_glyph(c) and any(ord(c) not in known for known in self.known.values())}
        if not missing:
            return
        asian, others = extra_families(missing, self.lang)
        ideographs = {c for c in missing if is_ideograph(c)}
        count = 0
        for wanted, families in ((ideographs, asian), (missing - ideographs, others + asian),
                                 (ideographs, others)):
            wanted = {c for c in wanted if c not in self.extra}
            for family in families:
                if not wanted:
                    break
                if coverage(family, wanted) <= 0:
                    continue
                alias = f"FbMore{count}"
                if not register_family(alias, family):
                    continue
                count += 1
                known = known_chars(alias)
                self.extra.update((c, alias) for c in wanted if ord(c) in known)
                wanted = {c for c in wanted if ord(c) not in known}

    def with_fonts(self, markup, font):
        """The markup with every character that font (such as "FbBody" or "FbHead-B") does not have
        put into a font that has it. Text that font has in full comes back as it is."""
        if (not self.extra or not any(c in self.extra for c in markup)) and '"FbLook' not in markup:
            return markup
        family, _, style = font.partition("-")
        bold, italic = int("B" in style), int("I" in style)
        fonts = [family]
        out = []
        for token in TAG.split(markup):
            if token.startswith("<"):
                if token == "</font>":
                    if len(fonts) > 1:
                        fonts.pop()
                elif token.startswith("<font "):
                    name = re.search(r'(?:face|name)="([^"]*)"', token)
                    if name and name.group(1).startswith(SPACED):  # the font around it, with its letters further apart
                        fonts.append(self.spaced_font(fonts[-1], float(name.group(1)[len(SPACED):])))
                        out.append(f'<font face="{fonts[-1]}">')
                        continue
                    fonts.append(name.group(1) if name else fonts[-1])
                elif token in ("<b>", "</b>"):
                    bold += 1 if token == "<b>" else -1
                elif token in ("<i>", "</i>"):
                    italic += 1 if token == "<i>" else -1
                out.append(token)
                continue
            known = self.known.get(fonts[-1])
            if known is None or not token:  # already in one of the added fonts
                out.append(token)
                continue
            suffix = ("B" if bold > 0 else "") + ("I" if italic > 0 else "")
            other = "FbBody" if fonts[-1].startswith("FbLook") else None
            out.append(self.token_with_fonts(token, known, "-" + suffix if suffix else "", other))
        return "".join(out)

    def token_with_fonts(self, token, known, suffix, other=None):
        """other: the font for characters that the known ones of the text's font and the added fonts lack."""
        runs = []  # [font or None, text]
        for char in token:
            font = self.extra.get(char, other) if ord(char) not in known else None
            if font and unicodedata.combining(char) and runs and runs[-1][0] is None:
                # A mark over a letter sits right only when both are from one font.
                letter = runs[-1][1][-1]
                if letter.isalpha() and ord(letter) in known_chars(font):
                    runs[-1][1] = runs[-1][1][:-1]
                    runs.append([font, letter])
            if runs and runs[-1][0] == font:
                runs[-1][1] += char
            else:
                runs.append([font, char])
        return "".join(f'<font face="{font}{suffix}">{text}</font>' if font else text for font, text in runs)

    def shaped(self, markup):
        """The markup with its Arabic letters in the forms in which they are joined."""
        if not fb2_bidi.RTL.search(markup):
            return markup
        tokens = TAG.split(markup)
        text = "".join(tokens[::2])
        new, places = fb2_bidi.joined(text)
        out, at, end = [], 0, 0
        for n, token in enumerate(tokens):
            if n % 2:
                out.append(token)
                continue
            end += len(token)
            while at < len(places) and places[at] < end:
                char = new[at]
                if char != text[places[at]] and not self.has_glyph(char):
                    after = places[at + 1] if at + 1 < len(places) else len(text)
                    char = text[places[at]] + "".join(c for c in text[places[at] + 1:after] if fb2_bidi.RTL.match(c))
                out.append(char)
                at += 1
        return "".join(out)

    def has_glyph(self, char):
        return char in self.extra or all(ord(char) in known for known in self.known.values())

    def contents_text(self, text):
        """The markup of a title for the table of contents."""
        if self.has_rtl and not self.rtl_book and fb2_bidi.RTL.search(text):
            text = on_page(self.shaped(text), False)
        return self.with_fonts(escape(text), "FbBody") if not self.rtl_book else escape(text)

    def rtl_paragraph(self, markup, style, rtl=True, kind=RtlParagraph):
        """A paragraph with text from right to left. rtl: it starts at the right."""
        source, label = markup, BULLET.match(markup)
        if rtl:
            if id(style) not in self.rtl_styles:
                side = style.alignment if getattr(style, "at_right", False) else \
                    {TA_LEFT: TA_RIGHT, TA_RIGHT: TA_LEFT}.get(style.alignment, style.alignment)
                room = self.size * 4 if kind is RtlContentsLine else style.rightIndent
                self.rtl_styles[id(style)] = style, ParagraphStyle(
                    style.name + "-rtl", parent=style, alignment=side, leftIndent=room, rightIndent=style.leftIndent,
                    firstLineIndent=0, wordWrap=None)
            old, style = self.rtl_styles[id(style)]
            if label:
                markup = markup[label.end():]
        markup = self.with_fonts(self.shaped(markup), style.fontName)
        made = kind(markup, style)
        made.formulas = self.shown
        made.rtl = rtl
        if rtl:
            made.indent = max(old.firstLineIndent, 0)
            if label:
                made.label = on_page(self.shaped(html.unescape(label.group(1))), True)
                wide = pdfmetrics.stringWidth(made.label, style.bulletFontName, style.bulletFontSize) + self.size * 0.3
                made.indent = max(wide - (style.rightIndent - style.bulletIndent), 0)
                made.text = source
        return made

    def paragraph(self, markup, style):
        """A paragraph with a font for each character, with the signs of its comments."""
        made = self.plain_paragraph(markup, style)
        if COMMENT in markup:
            for frag in made.frags:
                defn = getattr(frag, "cbDefn", None)
                if getattr(defn, "name", None) == "comment":
                    frag.cbDefn = ABag(kind="img", image=CommentMark(self, defn.label, self.size), width=self.size * 0.96,
                                       height=0, valign=0)
        return made

    def plain_paragraph(self, markup, style):
        """A paragraph with a font for each character, and with line breaks between Chinese characters."""
        if '<font size="' in markup:  # lines as high as their largest letters
            style = self.look_styles.setdefault((id(style), "size"), ParagraphStyle(style.name, parent=style,
                                                                                    autoLeading="max"))
        if FORMULA in markup or RUBY in markup or TALL in markup:
            style = self.look_styles.setdefault((id(style), "formula"), ParagraphStyle(
                style.name, parent=style, autoLeading="max", allowOrphans=1))
        if RUBY in markup:
            markup = markup.replace(TAB, " ")
            made = RubyParagraph(self.with_fonts(markup, style.fontName), style)
            made.formulas = self.shown
            return made
        if self.has_rtl:
            text = html.unescape(TAG.sub("", BULLET.sub("", markup)))
            rtl = fb2_bidi.is_rtl(text, self.rtl_book)
            if rtl or fb2_bidi.RTL.search(text):
                return self.rtl_paragraph(markup, style, rtl)
        if FORMULA in markup or COMMENT in markup or TALL in markup or TAB in markup:  # which stay with the word before them
            return self.formula_paragraph(self.with_fonts(markup, style.fontName), style)
        if not self.extra:
            return TextParagraph(self.with_fonts(markup, style.fontName), style)
        text = TAG.sub("", markup)
        ideographs = sum(map(is_ideograph, text))
        if ideographs and (ideographs * 3 > len(text) or LONG_RUN.search(text)):
            style = self.asian_styles.setdefault(id(style), ParagraphStyle(style.name, parent=style, wordWrap="CJK"))
        return TextParagraph(self.with_fonts(markup, style.fontName), style)

    def styles(self):
        s, k = self.size, self.size / 11
        # A book full of reading marks gets room for them between all lines; elsewhere only their own lines are higher.
        high = self.readings * 50 > self.length
        base = dict(fontName="FbBody", fontSize=s, leading=s * (1.75 if high else 1.38))
        self.st = {
            "p": ParagraphStyle("p", alignment=TA_JUSTIFY, spaceAfter=s * 10 / 11, **base),
            "v": ParagraphStyle("v", alignment=TA_LEFT, spaceAfter=0, **base),
            "center": ParagraphStyle("center", alignment=TA_CENTER, spaceAfter=s * 10 / 11, **base),
            "right": ParagraphStyle("right", alignment=TA_RIGHT, spaceAfter=s * 10 / 11, **base),
            "left": ParagraphStyle("left", alignment=TA_LEFT, spaceAfter=s * 10 / 11, **base),
            "cell": ParagraphStyle("cell", alignment=TA_LEFT, fontName="FbBody", fontSize=s, leading=s * (1.7 if high else 1.2)),
            "note": ParagraphStyle("note", alignment=TA_JUSTIFY, fontName="FbBody", fontSize=s * 10 / 11,
                                   leading=s * 10 / 11 * (1.7 if high else 1.2), spaceAfter=0),
            "toc_head": ParagraphStyle("toc_head", fontName="FbHead-B", fontSize=14 * k, leading=14 * k * 1.25,
                                       textColor=colors.HexColor("#365F91"), spaceBefore=24 * k, spaceAfter=6 * k),
        }
        for side, align in (("left", TA_LEFT), ("center", TA_CENTER), ("right", TA_RIGHT)):
            self.st[f"head-{side}"] = ParagraphStyle(f"head-{side}", alignment=align, fontName="FbBody", fontSize=s * 0.82,
                                                     leading=s * 0.82 * 1.2)
            self.st[f"head-{side}"].at_right = side == "right"
        for level in range(0, 10):
            size, color, bold, italic, before = HEADING_LOOK.get(level, DEEP_HEADING)
            font = "FbHead" + ("-BI" if bold and italic else "-B" if bold else "-I" if italic else "")
            self.st[f"h{level}"] = ParagraphStyle(
                f"h{level}", fontName=font, fontSize=size * k, leading=size * k * 1.25, alignment=TA_LEFT,
                textColor=colors.HexColor(color), spaceBefore=before * k, spaceAfter=(15 if level == 0 else 4) * k,
                keepWithNext=1)

    # ---------- the pages, their headers and footers ----------
    def take_sheet(self, sheet):
        """Lay out pages of this form. sheet: (extras.Paper, the margins above and below the text,
        the number of columns)."""
        self.sheet = sheet
        self.paper, self.top, self.bottom, columns = sheet
        self.page_w, self.page_h, self.left = self.paper.width, self.paper.height, self.paper.left
        self.full_w = self.page_w - self.left - self.paper.right
        self.text_w = column_width(self.full_w, columns)[0]
        self.text_h = self.page_h - self.top - self.bottom

    def turn(self, part):
        """Take the pages of this part of the document."""
        self.take_sheet(self.sheets.get(part, self.usual_sheet))

    def template(self, part):
        """The name of the template for the pages of this part of the document."""
        sheet = self.sheets.get(part, self.usual_sheet)
        return f"page{self.all_sheets.index(sheet)}"

    def set_sheets(self):
        """The form of the pages of each part of the document, with room for the headers and footers. If the margins are
        those of the Settings, it is the same on all pages, whatever their numbers."""
        gap = self.size * 0.5
        parts = {1, *self.pages, *(part for part, _, _ in self.heads)}
        for part in sorted(parts):
            paper = self.papers.get(part) or (self.paper.turned() if self.is_turned(part) else self.paper)
            self.sheets[part] = paper, paper.top, paper.bottom, int(self.pages.get(part, extras.Pages()).columns or 1)
        usual, own = self.usual_sheet, {}
        for part, kind, page in self.heads:
            self.turn(part)
            room = self.head_layout(part, kind, page, 8888, 8888).room
            place = part if part in self.papers else 0, kind
            own[place] = max(own.get(place, 0), room + gap if room else 0)
        for part in parts:
            paper = self.sheets[part][0]
            place = part if part in self.papers else 0
            top, bottom = max(paper.top, own.get((place, "header"), 0)), max(paper.bottom, own.get((place, "footer"), 0))
            more = top - paper.top + bottom - paper.bottom  # what the header and footer take from the text
            spare = max(0, paper.height - paper.top - paper.bottom - MIN_TEXT_HEIGHT)
            if place and more > spare:  # a small page: they move towards its edges, so that some lines of text fit
                cut = [(now - margin) * (1 - spare / more) for now, margin in ((top, paper.top), (bottom, paper.bottom))]
                paper = paper._replace(header=max(0, paper.header - cut[0]), footer=max(0, paper.footer - cut[1]))
                top, bottom = top - cut[0], bottom - cut[1]
            self.sheets[part] = paper, top, bottom, self.sheets[part][3]
        paper = usual[0]
        self.usual_sheet = self.sheets[1][:3] + (1,) if self.papers else (
            paper, max(paper.top, own.get((0, "header"), 0)), max(paper.bottom, own.get((0, "footer"), 0)), 1)
        self.all_sheets = list(dict.fromkeys([self.usual_sheet, *self.sheets.values()]))
        self.take_sheet(self.usual_sheet)

    def is_turned(self, part):
        """True if the pages of this part of the document are wider than high."""
        return self.pages.get(part, extras.Pages()).turned == "1"

    def page_label(self, page):
        """How the document writes the number of this page of the file, for the table of contents."""
        return self.doc.labels_before.get(page, str(page))

    @property
    def foot_line(self):
        """Where the lowest line of a footer ends, above the edge of the page."""
        return self.paper.footer + (self.size if self.page_numbers else -self.size * 0.2)

    def head_layout(self, part, kind, page, number, total):
        """The header or footer of a page with this number as a HeadLayout, not taller than the page allows."""
        usual = self.pages.get(part, extras.Pages()).format
        self.head_numbers = {"page": (number, usual), "pages": (total, "")}  # with the form for a field that says nothing
        lines = [self.head_pieces(*line) for line in self.heads.get((part, kind, page), ())]

        def is_empty(line):
            return not line[2] and all(isinstance(piece, str) and not piece.strip() for piece in line[1])
        while lines and is_empty(lines[0]):
            del lines[0]
        while lines and is_empty(lines[-1]):
            del lines[-1]
        if kind == "header":
            return self.place_head(lines, self.page_h - self.paper.header, True)
        height = self.place_head(lines, self.page_h / 2, False).height  # to know where it begins
        return self.place_head(lines, self.foot_line + height, False)

    def head_pieces(self, align, pieces):
        """A line of a header or footer as (alignment, its pieces with the numbers of this page, the lines around it, what
        extras.head_look says of it or None)."""
        def ready(piece):
            if isinstance(piece, (str, extras.Logo)) or piece[0] == "table":
                return piece
            number, usual = self.head_numbers[piece[0]]
            return extras.marked(extras.page_number(number, *piece[1:] or (usual,)), getattr(piece, "marks", ()))
        look = next((piece for piece in pieces if piece[0] == "frame"), None)
        return align, [ready(piece) for piece in pieces if piece[0] != "frame"], extras.frame(look[1]) if look else {}, look

    def place_head(self, lines, start, header):
        """The HeadLayout of the lines, the first of which begins at the height start on the page."""
        y, rows, free, most = start, [], [], self.page_h * MAX_HEAD_SHARE
        for n, (align, pieces, sides, look) in enumerate(lines):
            for logo in [piece for piece in pieces if isinstance(piece, extras.Logo) and piece.side]:
                made = self.logo(logo, self.page_w, self.page_h)
                if made is not None:
                    path, width, height = made
                    x = self.left + {"left": 0, "center": (self.full_w - width) / 2, "right": self.full_w - width}[logo.side] + logo.x
                    low = {"par": y - logo.y, "top": self.page_h - logo.y, "bottom": logo.y + height}[logo.base] - height
                    free.append((path, x, low, width, height, logo.wrap))
            pieces = [piece for piece in pieces if not (isinstance(piece, extras.Logo) and piece.side)]
            shows = any(isinstance(piece, tuple) or piece.strip() for piece in pieces)
            if not sides and pieces != lines[n][1] and not shows:
                continue  # only pictures that stand by themselves
            above = "top" in sides and not (n and lines[n - 1][2] == sides)
            below = "bottom" in sides and not (n + 1 < len(lines) and lines[n + 1][2] == sides)
            y -= HEAD_ROOM * above
            left = right = 0
            for _, x, low, width, height, wrap in free:
                if not wrap or low + height <= y - self.size or low >= y:
                    continue
                if wrap == "line" or not shows:  # an empty paragraph with a line around it takes the whole width
                    y = low - 2
                elif x + width / 2 < self.left + self.full_w / 2:
                    left = max(left, x + width + HEAD_GAP - self.left)
                else:
                    right = max(right, self.left + self.full_w - x + HEAD_GAP)
            room = self.full_w - left - right
            if room < self.full_w * 0.25:
                y, left, room = min([y, *(low - 2 for _, _, low, _, _, wrap in free if wrap)]), 0, self.full_w
            row = self.head_line(align, pieces, room, look)
            height = max([par.wrap(room, 1e6)[1] for par in row], default=0)
            if height > most and row and isinstance(row[0], Table):  # its words are worth more than the empty room in its rows
                table = copy.deepcopy(next(piece[1] for piece in pieces if isinstance(piece, tuple) and piece[0] == "table"))
                for tr in table.iter("{*}tr"):
                    tr.attrib.pop(extras.HEIGHT, None)
                row = self.head_line(align, [("table", table)], room, look)
                height = max([par.wrap(room, 1e6)[1] for par in row], default=0)
            if height > most:
                parts = row[0].split(room, most) if len(row) == 1 else []
                if len(parts) > 1:
                    height = parts[0].wrap(room, most)[1]
                    rows.append((y - start, height, self.left + left, room, parts[:1], {}))
                    y -= height
                if HEAD_CUT not in self.warnings:
                    self.warnings.append(HEAD_CUT)
                break
            rows.append((y - start, height, self.left + left, room, row, {
                side: line for side, line in sides.items() if (above if side == "top" else below if side == "bottom" else True)}))
            large = max((largest(par) for par in row if isinstance(par, Paragraph)), default=0)
            if large > self.st["head-left"].fontSize:  # their lines are only as high as the letters
                height += large * 0.2
            y -= height + HEAD_ROOM * below
            most -= height
        # The text of the page keeps clear of these, but not of a picture that covers much of the page.
        near = [(low, height) for _, _, low, _, height, _ in free if height < self.page_h / 4]
        if header:
            room = max([self.page_h - y if y < start else 0] + [self.page_h - low for low, _ in near if self.page_h - low < self.page_h / 3])
        else:
            room = max([start if y < start else 0] + [low + height for low, height in near if low + height < self.page_h / 3])
        return HeadLayout(start, start - y, room, rows, free)

    def logo(self, logo, width, height):
        """(file, width, height) of the picture of an extras.Logo, not wider or higher than these; None if it is left out."""
        pic = self.picture(logo.element(etree.Element))
        if pic is None:
            return None
        scale = min(1, width / logo.width, height / logo.height)
        return pic[0], logo.width * scale, logo.height * scale

    def head_line(self, align, pieces, room, look=None):
        """The paragraphs of a line of a header or footer that is so wide, or its table. pieces: its texts and pictures.
        look: what extras.head_look says of it, or None. Tabs divide it into a left, a middle and a right part, if it has
        no tab stops of its own."""
        for piece in pieces:
            if isinstance(piece, tuple) and piece[0] == "table":
                made = self.table(piece[1], room, lambda cell, wide: self.head_cell(cell, wide))
                return [made] if made is not None else []
        style = self.st["head-left"]
        stops = extras.head_stops(look, room) if look and not self.rtl_book else ()
        found = extras.looks(look[1]) if look else {}
        inside = [extras.length(found, name) for name in ("margin-left", "margin-right", "text-indent")]
        if sum(inside[:2]) > room / 2:
            inside = [0, 0, 0]

        def part_of(markup, side):
            return self.head_part(markup, side, inside, stops)
        if stops and any("\t" in piece for piece in pieces if isinstance(piece, str)):
            return [part_of(TAB.join(self.head_markup(pieces, room)), align or None)]
        ready = self.head_markup(pieces, room, 3)
        ready = [(markup, self.head_width(markup, style)) for markup in ready + [""] * (3 - len(ready))]
        room -= sum(inside[:2])

        def whole(side):
            return [part_of(" ".join(markup for markup, _ in ready if markup), side)]
        if align or not any(markup for markup, _ in ready[1:]):
            return whole(align or None)
        left, middle, right = (wide for _, wide in ready)
        gap = style.fontSize
        if middle and not right and (left + middle / 2 + gap > room / 2):
            ready, middle, right = [ready[0], ("", 0), ready[1]], 0, middle  # the next tab stop, as in Word
        fits = max(left, right) + middle / 2 + gap <= room / 2 if middle else left + right + gap <= room
        if not fits:
            return whole(None)
        sides = ("right", "center", "left") if self.rtl_book else ("left", "center", "right")
        return [part_of(markup, side) for (markup, _), side in zip(ready, sides) if markup]

    def head_markup(self, pieces, room, most=0):
        """[markup] of the parts between the tabs of a line of a header or footer. most: further tabs become spaces."""
        parts = [[]]
        for piece in pieces:
            for n, text in enumerate(piece.split("\t") if isinstance(piece, str) else [piece]):
                if n and (not most or len(parts) < most):
                    parts.append([])
                elif n:
                    parts[-1].append(" ")
                parts[-1].append(extras.marked(text, getattr(piece, "marks", ())) if isinstance(text, str) else text)
        ready = []
        for part in parts:
            markup = ""
            for n, piece in enumerate(part):
                if isinstance(piece, str):
                    marks = getattr(piece, "marks", ())
                    text = piece.lstrip() if not markup else str(piece)
                    text = text if any(part[n + 1:]) else text.rstrip()
                    markup += self.head_words(extras.marked(text, marks)) if text else ""
                else:
                    made = self.logo(piece, room, self.page_h * MAX_HEAD_SHARE * 0.9)
                    if made is not None:
                        tall = made[2] > self.st["head-left"].leading
                        markup += (f'{TALL if tall else "<img "}src="{escape(made[0])}" width="{made[1]:.1f}" '
                                   f'height="{made[2]:.1f}" valign="0"/>')
            ready.append(markup)
        return ready

    def head_words(self, piece):
        """The markup of a text in a header or footer."""
        names, look = extras.marks_of(piece)
        outer, self.text_size = self.text_size, self.st["head-left"].fontSize
        markup = self.with_look(extras.looks(look), lambda: self.text(piece))
        self.text_size = outer
        for name in extras.PLAIN_MARKS:
            if name in names:
                markup = markup.join(INLINE[name])
        return markup

    def head_width(self, markup, style):
        """How wide the markup is on one line."""
        if not markup:
            return 0
        if "<" not in markup:
            return sum(pdfmetrics.stringWidth(c, self.extra.get(c, style.fontName), style.fontSize) for c in html.unescape(markup))
        frags = TextParagraph(self.with_fonts(markup, style.fontName), style).frags
        return sum(getattr(getattr(frag, "cbDefn", None), "width", 0) or pdfmetrics.stringWidth(frag.text, frag.fontName, frag.fontSize)
                   for frag in frags)

    def head_part(self, markup, side, inside=(0, 0, 0), stops=()):
        """A paragraph of a header or footer at that side of the page; None: where its text starts. inside: how far it is
        set in at the left, at the right and in its first line. stops: its tab stops."""
        style = self.st.get(f"head-{side}", self.st["head-left"])
        if any(inside) or stops:
            key = "head", side, *inside, *stops
            if key not in self.look_styles:
                self.look_styles[key] = ParagraphStyle(
                    style.name, parent=style, leftIndent=inside[0], rightIndent=inside[1], firstLineIndent=inside[2], tabs=list(stops))
                self.look_styles[key].at_right = side == "right"
            style = self.look_styles[key]
        made = self.paragraph(markup or "&nbsp;", style)
        if side == "left" and getattr(made, "rtl", False):  # which would start at the right
            made.style = ParagraphStyle(made.style.name + "-left", parent=made.style, alignment=TA_LEFT)
        return made

    def head_cell(self, cell, wide):
        """The content of a table cell in a header or footer: a paragraph or table for each line."""
        found = []
        for line in cell.iterfind(extras.LINE):
            align, pieces, sides, look = self.head_pieces(*extras.read_line(line))
            row = self.head_line(align, pieces, wide, look)
            found.append(row[0] if len(row) == 1 else SideBySide(row))
            if sides and row:
                found[-1] = Framed(found[-1], sides)
        return found or [self.head_part("", None)]

    def draw_heads(self, canvas, number, total, part, first):
        """Draw the header and footer of the page with this number, which belongs to this part of the document. first: it is
        the first page of the part. The page of a cover has none."""
        page = "default"
        if first and any((part, kind, "first") in self.heads for kind in ("header", "footer")):
            page = "first"
        elif number % 2 == 0 and any((part, kind, "even") in self.heads for kind in ("header", "footer")):
            page = "even"
        for kind in ("header", "footer"):
            made = self.head_layout(part, kind, page, number, total)
            for path, x, low, width, height, _ in sorted(made.free, key=lambda one: one[-1] != ""):  # first those behind the others
                canvas.drawImage(path, x, low, width, height, mask="auto")
            for down, height, left, width, row, sides in made.rows:
                y = made.start + down
                for par in row:  # words beside a picture stand on the same line as it
                    aside = max(width - par.wrap(width, 1e6)[0], 0) if isinstance(par, Table) else 0
                    par.drawOn(canvas, left + aside * {"CENTER": 0.5, "RIGHT": 1}.get(getattr(par, "hAlign", ""), 0), y - height)
                place = left - HEAD_ROOM, y - height - HEAD_ROOM, left + width + HEAD_ROOM, y + HEAD_ROOM
                x1, y1, x2, y2 = (place if "left" in sides or "right" in sides else (left, place[1], left + width, place[3]))
                for side, line in sides.items():
                    ends = {"left": (x1, y1, x1, y2), "right": (x2, y1, x2, y2), "top": (x1, y2, x2, y2), "bottom": (x1, y1, x2, y1)}
                    if side in ends:
                        draw_edge(canvas, ends[side], line)

    # ---------- pictures ----------
    def picture(self, el):
        """(bytes, width, height in points) of a picture, or None if it is left out."""
        if not self.options.pictures:
            return None
        href = get_href(el) or "(no name)"
        if href in self.pictures:
            return self.pictures[href]
        binary = self.binaries.get(href)
        try:
            data = base64.b64decode(binary.text or "") if binary is not None else b""
        except ValueError:
            data = b""
        result = None
        if not data:
            self.warn(href, "is missing from the book file, so it was left out.")
        elif data.startswith(b"\xff\xd8") and too_many_pixels(data):
            self.warn(href, TOO_MANY_PIXELS)
        else:
            if not (data.startswith(b"\xff\xd8") or (data.startswith(b"\x89PNG") and loads_fully(data))):
                packed, problem = to_png_or_jpeg(data)
                if packed is None:
                    self.warn(href, problem)
                    data = None
                else:
                    if problem:
                        self.warn(href, problem)
                    data = packed
            if data:
                try:
                    w, h = (pixels * 72 / dots for pixels, dots in zip(ImageReader(io.BytesIO(data)).getSize(), resolution(data)))
                    if data.startswith(b"\xff\xd8"):
                        data = fb2_pictures.jpeg_for_pdf(data)
                    result = self.picture_file(data), w, h  # as large as in a Word file
                except Exception:
                    self.warn(href, "is damaged or in an unknown format, so it was left out.")
        self.pictures[href] = result
        return result

    def picture_file(self, data):
        """The path of a new file in self.tmp that holds the picture data."""
        if self.tmp is None:
            self.tmp = tempfile.mkdtemp(prefix="fb2pdf")
        ext = "jpg" if data[:2] == b"\xff\xd8" else "png"
        path = os.path.join(self.tmp, f"p{len(self.pictures)}.{ext}")
        with open(path, "wb") as f:
            f.write(data)
        return path

    def image(self, el):
        pic = self.picture(el)
        if pic is None:
            return None
        path, w, h = pic
        width, height = extras.picture_size(el)
        if width:
            w, h = width, height or h * width / w
        scale = min(1, self.text_w / w, self.text_h * 0.9 / h)
        img = Picture(path, width=w * scale, height=h * scale)
        img.place = extras.picture_place(el, w * scale, self.text_w, self.rtl_book)
        img.spaceAfter = self.size * 10 / 11
        return img

    def note_picture(self, img):
        """The picture img as a line of a footnote, not too high for the bottom of a page."""
        scale = min(1, self.text_h * 0.25 / img.drawHeight)
        height = img.drawHeight * scale
        return self.paragraph(f'<img src="{escape(img.filename)}" width="{img.drawWidth * scale:.1f}" '
                              f'height="{height:.1f}" valign="0"/>',
                              ParagraphStyle("note-picture", parent=self.st["note"], alignment=TA_CENTER, autoLeading="off",
                                             fontSize=height, leading=height + 4))  # stands on the line, all of it below the last one

    def inline_image(self, el):
        pic = self.picture(el)
        if pic is None:
            return ""
        path, w, h = pic
        height = self.size * 1.3  # about the height of a line, as in the Word document
        width = w * height / h
        shown = extras.picture_size(el)
        if all(shown):
            room = self.text_w / 2 if self.in_cell else self.text_w
            scale = min(1, room / shown[0], self.text_h * 0.5 / shown[1])
            width, height = shown[0] * scale, shown[1] * scale
        elif width > self.text_w:  # a very wide one would leave the page
            width, height = self.text_w, height * self.text_w / width
        down = extras.reach(el, height / shown[1]) if all(shown) else 0
        tall = height > self.size * 1.6 or abs(down) > self.size * 0.2
        place = f"{-down:.2f}" if tall or down else "middle"
        return f'{TALL if tall else "<img "}src="{escape(path)}" width="{width:.1f}" height="{height:.1f}" valign="{place}"/>'

    # ---------- inline content ----------
    def text(self, value):
        value = hard_spaces(value) if self.in_code else clean(value)
        if self.capitals:
            value = value.upper()
        if self.small_caps:
            self.chars.update(value.upper())
            return small_capitals(value, self.text_size)
        self.chars.update(value)
        return escape(value)

    def look(self, el):
        """The text of el with the look it asks for."""
        return self.with_look(extras.looks(el.get("style")), lambda: self.inline(el))

    def with_look(self, look, inline):
        """The markup that inline() gives, with the look (as extras.looks gives it)."""
        saved = self.text_size, self.small_caps, self.capitals
        self.text_size = extras.length(look, "font-size") or self.text_size
        self.small_caps = self.small_caps or "font-variant" in look
        self.capitals = self.capitals or "text-transform" in look
        text = inline()
        size, (self.text_size, self.small_caps, self.capitals) = self.text_size, saved
        if "letter-spacing" in look and not self.has_rtl:
            text = f'<font face="{SPACED}{extras.length(look, "letter-spacing") / size:.2f}">{text}</font>'
        font = self.look_font(look.get("font-family"))
        for name, value in (("size", f"{size:g}" if "font-size" in look else None), ("color", look.get("color")),
                            ("backColor", look.get("background-color")), ("face", font)):
            if value:
                text = f'<font {name}="{value}">{text}</font>'
        kind = ' kind="double"' if look.get("text-decoration") == "underline double" else ""
        return f"<u{kind}>{text}</u>" if "text-decoration" in look else text

    def ruby(self, el):
        """A word with a reading mark, which RubyParagraph puts over it."""
        word, reading = "".join(el.itertext()), el.get("reading") or ""
        if self.has_rtl or not extras.is_plain_word(el):
            return self.inline(el) + self.text(reading.join(extras.brackets(word)))
        around, self.text_size = self.text_size, self.text_size / 2
        mark = self.text(reading)
        self.text_size = around
        return f'{RUBY} label="word"/>{self.inline(el)}{RUBY} label="reading"/>{mark}{RUBY} label="end"/>'

    def formula(self, el):
        """The formula el: a mark that FormulaParagraph takes the drawing for, or its text in one line."""
        source = el.get("mathml") or ""
        if source not in self.formulas:
            self.formulas[source] = self.lay_out(source)
        number = self.formulas[source]
        if number is not None and not self.in_link:
            shown = self.shown[number]
            size = self.text_size
            room = (self.room or self.text_w) / size
            if shown.widest <= room * 1.6 and shown.high + shown.deep <= self.text_h * 0.8 / size:
                return f'{FORMULA} label="{number}"/>'
        if source not in self.flat:
            self.flat[source] = el
        return self.inline(el)

    def lay_out(self, source):
        """The number of the formula with the MathML source in self.shown, or None if it cannot be drawn."""
        self.formula_room -= len(source)
        if self.formula_fonts is None or self.formula_room < 0 or self.formula_fonts.parts > fb2_formula.MAX_BOOK_PARTS:
            return None
        math = office_math.from_text(source)
        if math is None:
            return None
        try:
            made = fb2_formula.lay_out(math, self.formula_fonts, math.get("display") == "block")
        except fb2_formula.Unable:
            return None
        self.shown.append(made)
        return len(self.shown) - 1

    def formula_paragraph(self, markup, style):
        made = FormulaParagraph(markup, style)
        made.formulas = self.shown
        return made

    def look_font(self, name):
        """The alias of the font called name, or None if this computer does not have it."""
        if name and name not in self.look_fonts and len(self.look_fonts) < 30:
            alias = f"FbLook{len(self.look_fonts)}"
            self.look_fonts[name] = alias if any(register_family(alias, one) for one in (name, *TWINS.get(name.lower(), ()))) else None
            if self.look_fonts[name]:
                self.known[alias] = known_chars(alias)
        return self.look_fonts.get(name)

    def spaced_font(self, family, apart):
        """The alias of the family with its letters further apart, or closer. apart: how far, in sizes of the font."""
        key = family, apart = family, round(apart, 2)
        if family not in self.known or not apart:
            return family
        if key not in self.spaced:
            if len(self.spaced) >= 30:
                return family
            alias = f"FbLookSpaced{len(self.spaced)}"
            for suffix in ("", "-B", "-I", "-BI"):
                font = copy.copy(pdfmetrics.getFont(family + suffix))
                font.fontName, font.state = alias + suffix, weakref.WeakKeyDictionary()
                font.face = face = copy.copy(font.face)
                face.charWidths = {char: max(0, width + 1000 * apart) if width else 0 for char, width in face.charWidths.items()}
                face.defaultWidth = max(0, face.defaultWidth + 1000 * apart)
                face.name = face.name + f"-{len(self.spaced)}{suffix}".encode()  # as each font in a PDF has its own name
                pdfmetrics._fonts[alias + suffix] = font
            pdfmetrics.registerFontFamily(alias, normal=alias, bold=alias + "-B", italic=alias + "-I", boldItalic=alias + "-BI")
            self.known[alias] = self.known[family]
            self.spaced[key] = alias
        return self.spaced[key]

    def inline(self, el):
        out = [self.text(el.text or "")]
        for child in el:
            tag = local(child.tag)
            if tag == "image":
                out.append(self.inline_image(child))
            elif tag == "a":
                out.append(self.link(child))
            elif tag in INLINE:
                start, end = INLINE[tag]
                self.in_code += tag == "code"
                out.append(start + self.inline(child) + end)
                self.in_code -= tag == "code"
            elif child.tag == extras.LOOK:
                out.append(self.look(child))
            elif child.tag == extras.RUBY:
                out.append(self.ruby(child))
            elif child.tag == extras.MATH:
                out.append(self.formula(child))
            elif child.tag == extras.TAB:
                self.chars.update("._-")
                out.append(" " if self.has_rtl else TAB)
            elif child.tag == extras.COMMENT:
                if self.comment_places.get(child.get("number")) == (child.get("at") or ""):
                    out.append(f'{COMMENT} label="{int(child.get("number"))}"/>')
            else:
                out.append(self.inline(child))
            out.append(self.text(child.tail or ""))
        return "".join(out)

    def link(self, el):
        href = get_href(el) or ""
        target = href if href and not WEB_LINK.match(href) else None
        is_note = el.get("type") == "note" or (target in self.notes)
        if (is_note and target in self.notes and target not in self.footnoted and target not in self.long_notes
                and not self.in_cell):
            sec = self.notes[target]
            number = len(self.footnoted) + 1
            own = extras.own_mark(sec)
            self.marks[number] = shown = self.text(own) if own else str(number - self.marked)
            flows = self.note_flows(sec, number)
            height = sum(f.wrap(self.text_w, 1e6)[1] for f in flows)
            if height <= self.text_h * MAX_NOTE_SHARE:
                self.footnoted[target] = number
                self.marked += bool(own)
                self.pending.append(Note(number, flows))
                words = "" if is_mark(el) or own else self.inline(el)
                return (words + f'<a name="fbref{number}"/><super><a href="#fbfn{number}">{shown}</a></super>')
            self.long_notes.add(target)
        self.in_link += 1  # a drawing could not be clicked on
        text = self.inline(el)
        self.in_link -= 1
        form = extras.endnote(self.notes[target]) if target in self.notes else None
        if form:
            own = extras.own_mark(self.notes[target])
            if target not in self.end_numbers:
                self.end_count += not own
                self.end_numbers[target] = own or extras.page_number(self.end_count, form)
                self.waiting_ends.append(target)
            text = ("" if is_mark(el) or own else text) + self.text(self.end_numbers[target])
        if target is not None and target in self.ids:
            if target in self.footnoted:
                n = self.footnoted[target]
                return ("" if is_mark(el) else text) + f'<super><a href="#fbfn{n}">{self.marks[n]}</a></super>'
            mark = f'<a href="#{self.ids[target]}">{text}</a>'
            if is_note:
                ref = self.new_key()
                self.backlinks.setdefault(target, ref)
                return f'<a name="{ref}"/><super>{mark}</super>'
            return mark
        if WEB_LINK.match(href):
            return f'<a href="{escape(href, QUOTES)}">{text}</a>'
        return f"<super>{text}</super>" if is_note else text

    def note_flows(self, sec, number):
        """The footnote text for a note section: the number, then its paragraphs."""
        self.in_cell += 1
        saved = self.pending
        self.pending = []
        flows = self.blocks(sec, 2, note=True)
        self.pending = saved
        self.in_cell -= 1
        flows = [f for f in flatten(flows) if isinstance(f, (Paragraph, HRFlowable, Table))]
        flows = join_frames(flows) or [self.paragraph("", self.st["note"])]
        mark = f'<a name="fbfn{number}"/><super><a href="#fbref{number}">{self.marks[number]}</a></super> '
        if sec.get("id") in self.ids:  # links to the note from other notes and from tables lead here
            mark = f'<a name="{self.ids[sec.get("id")]}"/>' + mark
        if not isinstance(flows[0], Paragraph) or flows[0].style.name == "note-picture":
            flows.insert(0, self.paragraph("", self.st["note"]))
        first = self.paragraph(mark + flows[0].text, self.place(self.st["note"], extras.framed("", getattr(flows[0].style, "frame", {}))))
        first.below = flows[0].below
        flows[0] = first
        return flows

    def with_formulas(self, el, style):
        """The paragraphs of el, in which formulas for a line of their own get one; None if it has no such formula."""
        lone = [child for child in el if child.tag == extras.MATH and 'display="block"' in (child.get("mathml") or "")]
        if not lone or self.in_cell:
            return None
        flows = []
        holder = None

        def fresh(text):
            nonlocal holder
            holder = el.makeelement("p", {})
            if not flows and el.get("id"):
                holder.set("id", el.get("id"))
            if el.get(extras.STYLE):
                holder.set(extras.STYLE, el.get(extras.STYLE))
            holder.text = text

        def finish(place):
            if len(holder) or (holder.text or "").strip():
                flows.append(self.para(holder, place))
        fresh(el.text)
        for child in el:
            new = copy.deepcopy(child)
            if child not in lone or self.formula(child).find(FORMULA) != 0:
                holder.append(new)
                continue
            finish(style)
            # What ends the sentence, or the number of the formula, stays beside it.
            beside = child is el[-1] and LINE_END.match(child.tail or "") or \
                re.match(r"(?:\s*[.,;:](?=\s|$))?", child.tail or "")
            new.tail = beside.group(0)
            number = "" if new.tail.strip() else self.take_number(new)
            fresh("")
            holder.append(new)
            finish("center")
            if isinstance(flows[-1], FormulaParagraph):
                flows[-1].lone, flows[-1].number = True, number
            fresh((child.tail or "")[len(new.tail):].lstrip())
        finish(style)
        return Parts(flows)

    def take_number(self, el):
        """Take the number of an equation out of the formula el, if its source marks one and the line has room for it."""
        math = office_math.from_text(el.get("mathml"))
        number = fb2_formula.take_number(math) if math is not None else ""
        if not number:
            return ""
        source = etree.tostring(math, encoding="unicode")
        if source not in self.formulas:
            self.formulas[source] = self.lay_out(source)
        style = self.st["center"]
        aside = pdfmetrics.stringWidth(number, style.fontName, style.fontSize) + self.size
        if self.formulas[source] is None or \
                self.shown[self.formulas[source]].width * self.text_size + 2 * aside > (self.room or self.text_w):
            return ""
        el.set("mathml", source)
        self.chars.update(number)
        return number

    def para(self, el, style="p", prefix="", suffix=""):
        markup = self.inline(el).strip(" \n") if local(el.tag) == "v" else extras.trimmed(self.inline(el))  # a line of verse may be set in with hard spaces
        if el.get("id") in self.ids:
            prefix = f'<a name="{self.ids[el.get("id")]}"/>' + prefix
        return self.make_para(prefix + markup + suffix, self.place(style, el.get(extras.STYLE)))

    def place(self, style, look, item=None, last=True):
        """The style with the alignment and indents look, or as the item of a list. last: nothing of the list follows."""
        found = extras.looks(look)
        if not found and item is None:
            return style
        style = self.st[style] if isinstance(style, str) else style
        key = (id(style), extras.css(found), item and (item.level, item.kind == "more"), last)
        if key not in self.look_styles:
            changes = {"leftIndent": min(extras.length(found, "margin-left"), self.text_w / 2),
                       "firstLineIndent": extras.length(found, "text-indent")}
            if "margin-right" in found:
                changes["rightIndent"] = min(extras.length(found, "margin-right"), self.text_w / 3)
            for name, side in (("spaceBefore", "margin-top"), ("spaceAfter", "margin-bottom")):
                if side in found:
                    changes[name] = extras.length(found, side)
            height = extras.line_height(found, style.fontSize)
            if height:
                changes["leading"] = max(height, style.fontSize * 1.1)
            if "tab-stops" in found:
                changes["tabs"] = extras.tab_stops(found)
            if "text-align" in found:
                changes["alignment"] = {"center": TA_CENTER, "right": TA_RIGHT, "left": TA_LEFT}.get(found["text-align"], TA_JUSTIFY)
                changes["at_right"] = found["text-align"] == "right"  # also where the text runs from right to left
            if "background-color" in found:
                changes["backColor"] = colors.HexColor(found["background-color"])
            if "border" in found:
                changes["frame"] = extras.frame(look)
            if item is not None:
                step = self.size * 1.8
                changes.update(leftIndent=step * (item.level + 1), firstLineIndent=0, bulletIndent=step * item.level,
                               bulletFontName=style.fontName, bulletFontSize=style.fontSize)
                if not last:
                    changes["spaceAfter"] = 0
            sides = changes.get("frame", {})
            for name, side in (("spaceBefore", "top"), ("spaceAfter", "bottom")):
                if side in sides and line_room(sides[side]):
                    changes[name] = changes.get(name, getattr(style, name)) + 2 * line_room(sides[side])
            if style.name.startswith("cell") and sides:  # the frame stays in the room of the cell, as in the Word document
                if "left" in sides:
                    start = min(changes["leftIndent"], changes["leftIndent"] + changes["firstLineIndent"],
                                changes.get("bulletIndent", changes["leftIndent"]))
                    more = max(0, FRAME_ROOM - start)
                    for name in ("leftIndent", "bulletIndent"):
                        if name in changes:
                            changes[name] += more
                if "right" in sides:
                    changes["rightIndent"] = max(FRAME_ROOM, changes.get("rightIndent", 0))
                changes.update({name: 2 for name, side in (("spaceBefore", "top"), ("spaceAfter", "bottom")) if side in sides})
            self.look_styles[key] = ParagraphStyle(style.name + "-look", parent=style, **changes)
        return self.look_styles[key]

    def list_item(self, el, style, item, last, look=None, wrap=("", "")):
        """The paragraph of a list."""
        el = copy.deepcopy(el)
        extras.take_label(el)
        style = self.place(style, look, item, last)
        prefix = f'<a name="{self.ids[el.get("id")]}"/>' if el.get("id") in self.ids else ""
        if item.kind != "more":
            label = extras.label_text(item)
            self.chars.update(label)
            prefix = f"<bullet>{escape(label)}</bullet>" + prefix
        return self.make_para(prefix + wrap[0] + extras.trimmed(self.inline(el)) + wrap[1], style)

    def make_para(self, markup, style, split=True):
        style = self.st[style] if isinstance(style, str) else style
        if split and len(markup) > CHUNK * 2:
            # A huge paragraph is laid out in parts: each page would otherwise lay out all the rest again.
            parts = split_markup(markup)
            if len(parts) > 1:
                inner = ParagraphStyle(style.name + "-part", parent=style, spaceBefore=0, spaceAfter=0)
                last = ParagraphStyle(style.name + "-end", parent=style, spaceBefore=0)
                flows = [self.paragraph(parts[0], ParagraphStyle(style.name + "-start", parent=style, spaceAfter=0))]
                flows += [self.paragraph(x, inner) for x in parts[1:-1]] + [self.paragraph(parts[-1], last)]
                for one, two in zip(flows, flows[1:]):
                    one.below, two.above = True, 0
                if self.pending and not self.in_cell:
                    notes, self.pending = self.pending, []
                    by_part = [[n for n in notes if f'"#fbfn{n.number}"' in x] for x in parts]
                    flows = [WithNotes(f, ns, self.doc) if ns else f for f, ns in zip(flows, by_part)]
                return Parts(flows)
        p = self.paragraph(markup or "&nbsp;", style)
        if self.pending and not self.in_cell:
            notes, self.pending = self.pending, []
            return WithNotes(p, notes, self.doc)
        return p

    # ---------- blocks ----------
    def heading(self, title_el, level, in_toc=True, anchor=None):
        letters = extras.heading_letters(title_el)
        around, self.text_size = self.text_size, extras.length(letters, "font-size") or self.text_size
        behind = {"font-variant": letters["font-variant"]} if "font-variant" in letters else {}
        lines = [self.with_look(behind, lambda p=p: self.inline(p)).strip() for p in title_el if local(p.tag) == "p"]
        self.text_size = around
        text = title_text(title_el)
        if not text:
            return []
        out = []
        if self.main_body and 1 <= level <= self.options.page_breaks:
            out.append(PageBreakIfNotEmpty())
        key = self.new_key()
        mark = f'<a name="{key}"/>' + (f'<a name="{anchor}"/>' if anchor else "")
        style = self.place(self.heading_style(f"h{min(extras.own_level(title_el, level), 9)}", letters), self.title_frame(title_el))
        para = self.make_para(mark + "<br/>".join(x for x in lines if x), style, split=False)
        target = para.para if isinstance(para, WithNotes) else para
        if level >= 1:
            target.toc_entry = (level, text, key, in_toc and level <= self.options.toc_levels)
            if in_toc and level <= self.options.toc_levels and self.toc_flow is not None and not self.toc_placed:
                out.extend(self.toc_flow)
                self.toc_placed = True
        out.append(para)
        return out

    def heading_style(self, name, letters):
        """The style for a heading whose letters the document gives this look (see extras.heading_letters)."""
        if not letters:
            return name
        key = name, extras.css(letters)
        if key not in self.look_styles:
            size = extras.length(letters, "font-size") or self.st[name].fontSize
            suffix = ("B" if letters.get("font-weight") == "bold" else "") + ("I" if letters.get("font-style") == "italic" else "")
            self.look_styles[key] = ParagraphStyle(
                f"{name}-own", parent=self.st[name], fontSize=size, leading=size * 1.25, textColor=colors.HexColor(letters["color"]),
                fontName=(self.look_font(letters.get("font-family")) or "FbHead") + (suffix and "-" + suffix))
        return self.look_styles[key]

    @staticmethod
    def title_frame(title_el):
        """The look of a heading: only the lines around it and its place."""
        look = next((p.get(extras.STYLE) for p in title_el if local(p.tag) == "p"), "")
        return extras.css({name: value for name, value in extras.looks(look).items() if name in ("border", "border-lines", "text-align", "background-color")})

    def blocks(self, el, depth, style=None, note=False, headings=True):
        out = []
        st = style or ("note" if note else "p")
        children = list(el)
        for n, child in enumerate(children):
            tag = local(child.tag)
            anchor = self.ids.get(child.get("id")) if child.get("id") else None
            if anchor and tag not in ("p", "title", "section", "v", "subtitle"):
                out.append(AnchorFlowable(anchor))
            if tag == "section":
                if not note and self.done(child):
                    continue
                inner = self.blocks(child, depth + 1, style, note, headings)
                if anchor and not any(isinstance(f, (Paragraph, WithNotes)) for f in inner[:1]):
                    out.append(AnchorFlowable(anchor))
                elif anchor:
                    out.append(AnchorFlowable(anchor))
                out.extend(inner)
            elif tag == "title":
                if note:
                    continue  # the note's own label: the footnote number takes its place
                if local(el.tag) == "body" and depth == 0 and extras.skips_title(self.root, self.options):
                    continue
                if local(el.tag) == "body" or (headings and local(el.tag) == "section"):
                    out.extend(self.heading(child, depth, in_toc=self.main_body))
                else:
                    out.extend(self.para(p, "center", "<b>", "</b>") for p in child if local(p.tag) == "p")
            elif tag == "p" and extras.list_item(child.get(extras.LIST)):
                follows = n + 1 < len(children) and children[n + 1].get(extras.LIST)
                out.append(self.list_item(child, st, extras.list_item(child.get(extras.LIST)), not follows,
                                          child.get(extras.STYLE)))
            elif tag == "p":
                out.append(self.with_formulas(child, st) or self.para(child, st))
            elif tag == "v":
                out.append(self.para(child, "v" if not note else "note"))
            elif tag == "subtitle":
                out.append(self.para(child, "center", "<b>", "</b>"))
            elif tag == "empty-line":
                out.append(RuleFlowable(child.get(extras.RULE), spaceBefore=self.size / 2,
                                        spaceAfter=self.size / (2 if not note else 4)) if child.get(extras.RULE) else
                           Spacer(1, self.empty_line(child.get(extras.STYLE))))
            elif tag == "image":
                img = self.image(child)
                if img is not None and not note:
                    out.append(img)
                elif img is not None:
                    out.append(self.note_picture(img))
                if img is not None and not note:
                    img.side = extras.beside(child, self.text_w)
                    img.room = self.text_w, self.text_h
            elif tag == "part" and child.tag == extras.PART and not note:
                number, new_page = extras.part_of(child)
                if number == 0:
                    out.append(PageBreakIfNotEmpty())
                    continue
                out += self.end_of_part()
                if "again" in self.notes_of(number):
                    self.end_count = 0
                if len(self.all_sheets) > 1:
                    before = self.sheet
                    self.turn(number)
                    new_page = new_page or self.sheet[:3] != before[:3]
                    out.append(NextPageTemplate(self.template(number)) if new_page else Columns(self.template(number)))
                self.part = number
                out += [PageBreakIfNotEmpty()] * new_page
                if new_page and number in self.pages and self.pages[number].side:
                    out.append(RightSide(self.pages[number]))
                out.append(PartStart(number, self.doc))
            elif tag in ("epigraph", "cite"):
                out.extend(self.blocks(child, depth, self.quote_style(note), note))
            elif tag in ("poem", "annotation"):
                out.extend(self.blocks(child, depth, style, note))
            elif tag == "stanza":
                out.extend(self.blocks(child, depth, style, note))
                out.append(Spacer(1, self.size * 0.6))
            elif tag in ("text-author", "date"):
                out.append(self.para(child, "right", "<i>", "</i>"))
            elif tag == "table":
                table = self.table(child, self.text_w if note else None)
                if table is not None:
                    out.append(table)
        return out

    def empty_line(self, look):
        """The height of an empty line with this look."""
        found = extras.looks(look)
        height = extras.line_height(found, self.size)
        return height + extras.length(found, "margin-top") + extras.length(found, "margin-bottom") if height else self.size

    def quote_style(self, note):
        name = "quote_note" if note else "quote"
        if name not in self.st:
            parent = self.st["note" if note else "p"]
            self.st[name] = ParagraphStyle(name, parent=parent, fontName="FbBody-I")
        return self.st[name]

    def table(self, el, room=None, fill=None):
        """A table, in the cell of another one not wider than room; as wide as the page if the book does not say its widths.
        fill(cell, room): gives the content of a cell in a header or footer."""
        rows = [r for r in el if local(r.tag) == "tr"]
        if not rows:
            return None
        places, cols = table_layout(rows)
        grid = [["" for _ in range(cols)] for _ in rows]
        lined = any(cell_el.get(extras.LINES) for cell_el, *_ in places)
        commands = [("VALIGN", (0, 0), (-1, -1), "TOP"), ("FONTNAME", (0, 0), (-1, -1), "FbBody")]
        if not lined:
            commands.insert(0, ("GRID", (0, 0), (-1, -1), 0.5, colors.black))
        lines = []
        self.in_cell += 1
        outer = self.room
        widths = extras.columns_of(el, cols, (room or self.text_w) + 12 * (room is None))
        known, widths = widths is not None, widths or [(room or self.text_w) / cols] * cols
        if self.rtl_book:
            widths.reverse()
        narrowest = min(widths)
        for cell_el, r, c, rowspan, colspan in places:
            if self.rtl_book:
                c = cols - c - colspan
            area = (c, r), (c + colspan - 1, r + rowspan - 1)
            ground = cell_el.get(extras.FILL) or ""
            if extras.COLOR.match(ground):
                commands.append(("BACKGROUND", *area, colors.HexColor(ground)))
            if rowspan > 1 or colspan > 1:
                commands.append(("SPAN", *area))
            if lined:
                lines += self.cell_lines(cell_el, *area)
            if cell_el.get(extras.VALIGN) in ("center", "bottom"):
                commands.append(("VALIGN", *area, "MIDDLE" if cell_el.get(extras.VALIGN) == "center" else "BOTTOM"))
            wide = sum(widths[c:c + colspan]) - 12
            self.room = max(wide, 1)
            if fill is not None:
                grid[r][c] = fill(cell_el, max(wide, 1))
                continue
            parts = self.cell(cell_el, wide) if extras.has_parts(cell_el) and narrowest >= 24 else None
            if parts:
                grid[r][c] = parts
                continue
            markup = extras.trimmed(self.inline(cell_el))
            if local(cell_el.tag) == "th":
                markup = f"<b>{markup}</b>"
            grid[r][c] = self.paragraph(markup or "&nbsp;", self.st["cell"])
        self.in_cell -= 1
        self.room = outer
        commands += joined_lines(lines)
        if narrowest < 24:  # very many columns: the usual 6 pt padding would leave no room for the text
            pad = min(max(0.5, narrowest / 10), narrowest / 4)
            commands += [(side, (0, 0), (-1, -1), pad) for side in ("LEFTPADDING", "RIGHTPADDING")]
        place = (extras.table_place(el) or "left").upper() if known else "CENTER"
        heights = [extras.row_height(row) for row in rows]
        shape = dict(colWidths=widths, style=TableStyle(commands), hAlign=place, splitInRow=1)
        table = BookTable(grid, **shape)
        if any(heights):  # which are the least that the rows have
            table.wrap(sum(widths), 1e6)
            most = self.text_h * 0.8
            heights = [max(this, min(least or 0, most)) for this, least in zip(table._rowHeights, heights)]
            table = BookTable(grid, rowHeights=heights, **shape)
            table.whole = self.text_h * 0.6
        table.spaceAfter = self.size * 10 / 11 if room is None and not lined else 0
        return table

    @staticmethod
    def cell_lines(cell_el, start, end):
        """The commands that draw the lines of a table cell, which reaches from start to end."""
        found = []
        for side, (kind, size, colour) in (extras.edges(cell_el) or {}).items():
            if kind == "none":
                continue
            corner, name = {"top": ((start, (end[0], start[1])), "LINEABOVE"), "bottom": (((start[0], end[1]), end), "LINEBELOW"),
                            "left": ((start, (start[0], end[1])), "LINEBEFORE"),
                            "right": (((end[0], start[1]), end), "LINEAFTER")}[side]
            found.append((name, *corner, size, colors.HexColor(colour), "projecting" if kind != "dotted" else "butt",
                          EDGE_DASHES.get(kind), None, *((2, size * 2) if kind == "double" else ())))
        return found

    def cell(self, cell_el, room):
        """The paragraphs and tables of a table cell; None if they need more than a page, which only plain text can
        be spread over."""
        flows = []
        wrap = ("<b>", "</b>") if local(cell_el.tag) == "th" else ("", "")
        for kind, part, *more in extras.cell_parts(cell_el):
            item = extras.list_item(more[1]) if more else None
            if kind == "table":
                inner = self.table(part, room)
                self.room = room
                flows += [inner] if inner is not None else []
            elif item is not None:
                flows.append(self.list_item(part, "cell", item, False, more[0], wrap))
            else:
                flows.append(self.paragraph(wrap[0] + (extras.trimmed(self.inline(part)) or "&nbsp;") + wrap[1],
                                            self.place(self.st["cell"], more[0])))
        flows = join_frames(flatten(flows))
        height = sum(flow.wrap(room, 1e6)[1] for flow in flows)
        return flows if height < self.text_h * 0.8 else None

    def done(self, sec):
        """True if sec holds notes and every one of them became a footnote."""
        ids = [s.get("id") for s in sec.iter() if local(s.tag) == "section" and s.get("id") in self.notes]
        return bool(ids) and all(i in self.footnoted or i in self.placed_ends for i in ids)

    # ---------- pages ----------
    def info_page(self):
        details = self.details
        labels = INFO_LABELS.get(self.short_lang, INFO_LABELS["en"])
        lines = []
        for seq in details["sequences"]:
            number = ", " + labels["book"] + " " + seq["number"] if seq["number"] else ""
            lines.append((labels["series"], seq["name"] + number))
        if details["translators"]:
            lines.append((labels["translator"], ", ".join(details["translators"])))
        publish = details["publish"]
        place = ", ".join(v for v in (publish["publisher"], publish["city"], publish["year"]) if v)
        if place:
            lines.append((labels["publisher"], place))
        if publish["isbn"]:
            lines.append(("ISBN", publish["isbn"]))
        if not lines and details["annotation"] is None:
            return []
        out = [self.paragraph(f"<b>{self.text(k)}:</b> {self.text(v)}", self.st["left"]) for k, v in lines]
        if details["annotation"] is not None:
            out.append(Spacer(1, self.size))
            out.extend(self.blocks(details["annotation"], 0))
        out.append(PageBreak())
        return out

    def story(self):
        out = []
        info = find(self.root, "description", "title-info")
        cover = find(info, "coverpage")
        if cover is not None and self.options.title_page:
            img = next((c for c in cover if local(c.tag) == "image"), None)
            pic = self.picture(img) if img is not None else None
            if pic:
                path, w, h = pic
                scale = min(self.text_w / w, self.text_h / h)
                image = Image(path, width=w * scale, height=h * scale)
                image.hAlign = "CENTER"
                out.extend([image, *[NextPageTemplate(self.template(1))] * (len(self.all_sheets) > 1), PageBreak()])
                self.has_cover = True
        self.turn(1)
        if not self.has_cover:
            self.doc.pageTemplates.sort(key=lambda template: template.id != self.template(1))
        if self.options.info_page:
            out.extend(self.info_page())
        if extras.wants_contents(self.root, self.options):
            label = TOC_LABELS.get(self.short_lang, "Contents")
            toc = (RtlContents if self.rtl_book else TableOfContents)(dotsMinLevel=0)
            toc.formatter = self.page_label
            toc.writer = self
            levels = []
            for level in range(9):
                color = LINK_COLOR if self.options.blue_links else "#000000"
                levels.append(ParagraphStyle(f"toc{level}", fontName="FbBody", fontSize=self.size,
                                             leading=self.size * 1.3, leftIndent=level * 0.39 * cm,
                                             firstLineIndent=0, spaceAfter=self.size * 5 / 11,
                                             textColor=colors.HexColor(color)))
            toc.levelStyles = levels
            toc.tableStyle = TableStyle(list(toc.tableStyle.getCommands()) + [("FONTNAME", (0, 0), (-1, -1), "FbBody")])
            self.toc_flow = [self.rtl_paragraph(escape(label), self.st["toc_head"]) if self.rtl_book else
                             self.paragraph(escape(label), self.st["toc_head"]), toc]
            self.toc_object = toc
        else:
            self.toc_flow = None
        self.toc_placed = False
        self.backlinks = {}
        for i, body in enumerate(self.bodies):
            if i == 0:
                self.main_body = True
                if find(body, "title") is None and extras.adds_title(self.root, self.options):
                    if self.details["title"] and not extras.nameless(self.root):
                        shown = extras.book_title(self.root)
                        if shown is not None:
                            out.extend(self.heading(shown, 0))
                        else:
                            out.append(self.paragraph(self.text(self.details["title"]), self.st["h0"]))
                    authors = ", ".join(n for n in map(full_name, self.details["authors"]) if n)
                    if authors:
                        out.append(self.paragraph(self.text(authors), self.st["center"]))
                if self.sheets[1][3] > 1:
                    self.turn(1)
                    out.append(Columns(self.template(1)))
                out.extend(self.blocks(body, 0))
                out.extend(self.end_of_part())
                self.main_body = False
                continue
            if self.done(body):
                continue
            out.append(PageBreakIfNotEmpty())
            if find(body, "title") is None and body.get("name") == "notes":
                title = NOTE_HEADINGS.get(self.short_lang, "Notes")
                key = self.new_key()
                para = self.paragraph(f'<a name="{key}"/>' + escape(title), self.st["h1"])
                para.toc_entry = (1, title, key, False)
                out.append(para)
            out.extend(self.end_notes(body))
        return out

    def beside(self, flows):
        """The story with the text beside the pictures that it flows round."""
        flows = list(reversed(flows))
        out = []
        while flows:
            if not getattr(flows[-1], "side", None):
                out.append(flows.pop())
                continue
            sides = {"left": [], "right": []}
            pictures = []
            while flows and getattr(flows[-1], "side", None):
                pictures.append(flows.pop())
                sides[pictures[-1].side].append(pictures[-1])
            room_w, room_h = pictures[0].room  # of the part of the document in which they are
            block = Beside(sides["left"], sides["right"], room_w)
            marks, notes, taken = [], [], []
            while flows and block.narrow >= room_w * 0.3 and block.high <= room_h * 0.7:
                flow = flows.pop()
                if isinstance(flow, AnchorFlowable):
                    marks.append(flow)
                    continue
                para = flow.para if isinstance(flow, WithNotes) else flow
                own = flow.notes if para is not flow else []
                part = None
                if isinstance(para, TextParagraph) and not hasattr(para, "toc_entry") and not getattr(para, "lone", False):
                    part, rest = block.add(para)
                if part is None:
                    flows.append(flow)
                    break
                taken.append(flow)
                if rest is not None:
                    numbers = note_marks(part)
                    left = [note for note in own if note.number not in numbers]
                    own = [note for note in own if note.number in numbers]
                    flows.append(WithNotes(rest, left, self.doc) if left else rest)
                notes += own
                if rest is not None:
                    break
            whole = WithNotes(block, notes, self.doc) if notes else block
            if not taken or whole.wrap(room_w, 1e6)[1] > room_h * 0.95:
                if taken and rest is not None:
                    flows.pop()
                for picture in pictures:
                    picture.side = None
                out += pictures
                flows += reversed(marks + taken)
            else:
                out += marks + [whole]
        return out

    def notes_of(self, part):
        """What is special in the endnotes of the part of the document with this number: see extras.note_words."""
        return self.pages.get(part, extras.Pages()).notes.split()

    def end_of_part(self):
        """The endnotes that stand at the end of the part of the document being written, under a short line."""
        if not self.waiting_ends or "end" not in self.notes_of(self.part):
            return []
        line = HRFlowable(width="33%", thickness=0.5, color=colors.black, hAlign="RIGHT" if self.rtl_book else "LEFT",
                          spaceBefore=self.size, spaceAfter=self.size * 0.5)
        line.keepWithNext = 1
        out = [line]
        while self.waiting_ends:
            note = self.waiting_ends.pop(0)
            out += self.end_notes([self.notes[note]])
            self.placed_ends.add(note)
        return out

    def end_notes(self, body):
        """The notes that did not become footnotes, with their own labels and a link back."""
        out = []
        for child in body:
            tag = local(child.tag)
            if tag == "section" and child.get("id") in self.notes and (
                    child.get("id") in self.footnoted or child.get("id") in self.placed_ends):
                continue
            if tag == "section" and self.done(child):
                continue
            if tag == "section":
                title = find(child, "title")
                label = " ".join(plain_text(p) for p in title if local(p.tag) == "p") if title is not None else ""
                anchor = self.ids.get(child.get("id"))
                inner = self.blocks(child, 2, note=False, headings=False)
                if label:
                    back = self.backlinks.get(child.get("id"))
                    mark = self.text(self.end_numbers.get(child.get("id"), label))
                    if back:
                        mark = f'<a href="#{back}">{mark}</a>'
                    head = (f'<a name="{anchor}"/>' if anchor else "") + f"<b>{mark}</b>"
                    inner = [p for p in inner if not (isinstance(p, Paragraph) and p.style.name == "center"
                                                      and plain_from(p.text) == label)]
                    if extras.END in child.attrib and inner and isinstance(inner[0], Paragraph) and not isinstance(
                            inner[0], RubyParagraph) and inner[0].text:
                        inner[0] = self.paragraph(head + "&nbsp; " + inner[0].text, inner[0].style)  # as at the foot of a page
                    else:
                        out.append(self.paragraph(head, self.st["left"]))
                elif anchor:
                    out.append(AnchorFlowable(anchor))
                out.extend(inner)
            elif tag == "title":
                out.extend(self.heading(child, 1, in_toc=False))
            else:
                out.extend(self.blocks(_Wrap([child]), 1))
        return out

    def plan_ids(self):
        self.ids = {}
        for body in self.bodies:
            for node in body.iter():
                if node.get("id") and node.get("id") not in self.ids:
                    self.ids[node.get("id")] = f"fbid{len(self.ids) + 1}"

    def check_glyphs(self):
        try:
            face = pdfmetrics.getFont("FbBody").face
            known = face.charToGlyph
        except Exception:
            return
        missing = sorted(c for c in self.chars if ord(c) > 32 and ord(c) not in known and c not in "\u00ad"
                         and c not in self.extra)
        if missing:
            sample = "".join(missing[:10])
            self.warnings.append(f"{len(missing)} different characters are not in the font {self.fonts[0]}, so "
                                 f"they show as empty boxes (for example: {sample}).")

    @staticmethod
    def is_built(el):
        math = office_math.from_text(el.get("mathml"))
        return math is None or any(local(e.tag) in fb2_math.MATHML_BUILT for e in math.iter())

    def properties(self):
        """(title, authors, series) of the book for the properties of the PDF file."""
        authors = ", ".join(n for n in map(full_name, self.details["authors"]) if n)
        subject = ""
        if self.details["sequences"]:
            seq = self.details["sequences"][0]
            subject = seq["name"] + (" " + seq["number"] if seq["number"] else "")
        return self.details["title"], authors, subject

    def write_pages(self, pages, out):
        """Write only pictures, each on a page of its size: pages is [(image element, width, height in points)], without a
        size for a picture that cannot be read. Returns the warnings, or None if there is nothing to show."""
        title, authors, subject = self.properties()
        canvas = BookCanvas(str(out), lang=self.lang or None)
        canvas.setTitle(title)
        canvas.setAuthor(authors)
        canvas.setSubject(subject)
        canvas.setCreator("Konvertum")
        canvas.setProducer("Konvertum")
        shown = 0
        try:
            for el, width, height in pages:
                fb2_cancel.check()
                picture = self.picture(el)  # names the pictures that are left out
                if picture is None:
                    continue
                if width is None:  # its size was not known, yet it can be shown
                    _, width, height = picture
                canvas.setPageSize((width, height))
                canvas.drawImage(ImageReader(picture[0]), 0, 0, width, height)
                canvas.showPage()
                shown += 1
            if shown:
                canvas.save()
        finally:
            if self.tmp:
                shutil.rmtree(self.tmp, ignore_errors=True)
        return self.warnings if shown else None

    def write(self, out):
        letters = set()
        for el in [find(self.root, "description", "title-info")] + self.bodies:
            if el is not None:
                for text in el.itertext():
                    letters.update(text)
                    self.length += len(text)
                for word in el.iter(extras.RUBY):
                    letters.update(word.get("reading") or "")
                    self.readings += len(word.get("reading") or "")
        for head in self.root.iter(extras.HEAD):
            letters.update(*head.itertext())
        titles = TOC_LABELS.get(self.short_lang, ""), NOTE_HEADINGS.get(self.short_lang, "")  # added by the program
        # The main fonts are chosen by the ordinary letters: a few Chinese characters or signs such as
        # \u211d come from other fonts and do not change the look of the whole book.
        self.book_chars = {c for c in letters if c.isalpha() and c < "\u2000"}
        publish = find(self.root, "description", "publish-info")
        self.all_chars = letters.union(*titles, *(publish.itertext() if publish is not None else ()))
        found = {c for c in self.all_chars if fb2_bidi.RTL.match(c)}
        if found:
            self.has_rtl, self.rtl_book = True, fb2_bidi.directions(self.root)[1]
            fb2_bidi.joined("")  # reads the forms of the letters
            self.all_chars = self.all_chars.union(*(forms.values() for letters, forms in fb2_bidi.FORMS.items()
                                                    if found.issuperset(letters)),
                                                  (c for both, c in fb2_bidi.COMPOSED.items() if found.issuperset(both)))
        formulas, room = set(), fb2_formula.MAX_BOOK_SIZE
        for el in (el for body in self.bodies for el in body.iter(extras.MATH)):
            fb2_cancel.check()
            source = el.get("mathml") or ""
            if source in formulas:
                continue
            room -= len(source)
            if room < 0:
                break
            formulas.add(source)
            math = office_math.from_text(source)
            if math is not None:
                self.formula_chars |= fb2_formula.characters(math)
        self.all_chars = self.all_chars | self.formula_chars
        self.setup_fonts()
        if self.formula_chars:
            names = [name for name in ("FbMath", "FbHead", "FbBody") if name in pdfmetrics.getRegisteredFontNames()]
            self.formula_fonts = fb2_formula.Fonts(names, self.extra)
        self.styles()
        self.set_sheets()
        self.plan_ids()
        title, authors, subject = self.properties()
        kw = dict(pagesize=(self.page_w, self.page_h), leftMargin=self.left, rightMargin=self.paper.right,
                  topMargin=self.top, bottomMargin=self.bottom, title=title,
                  author=authors, subject=subject, creator="Konvertum", producer="Konvertum",
                  initialFontName="FbBody", initialFontSize=self.size)
        if self.lang:
            kw["lang"] = self.lang
        try:
            self.doc = BookDoc(str(out), self, **kw)
            story = self.beside(join_frames(flatten(self.story())))
            for line, formula in zip(story, story[1:]):  # a line such as "It follows that:" stays with its formula
                if getattr(formula, "lone", False) and isinstance(line, Paragraph) and not getattr(line, "lone", False) \
                        and len(plain_from(line.text)) <= 200:
                    line.keepWithNext = 1
            self.check_glyphs()
            self.warnings += fb2_math.formula_note(sum(map(self.is_built, self.flat.values())))
            try:
                if self.toc_flow is not None and self.toc_placed or self.counts_pages:
                    self.doc.multiBuild(story, canvasmaker=BookCanvas)
                else:
                    self.doc.build(story, canvasmaker=BookCanvas)
            except (LayoutError, ValueError, TypeError) as exc:  # the last two: a cell narrower than its padding, or too high
                raise ConversionError(TOO_LARGE) from exc
            self.warnings += comments_note(len(self.comments) - len(self.shown_comments))
        finally:
            if self.tmp:
                shutil.rmtree(self.tmp, ignore_errors=True)
        return self.warnings


def small_capitals(value, size):
    """Markup of value with its small letters as smaller capitals."""
    out = []
    for small, letters in itertools.groupby(value, str.islower):
        text = escape("".join(letters).upper() if small else "".join(letters))
        out.append(f'<font size="{size * 0.8:.4g}">{text}</font>' if small else text)
    return "".join(out)


LINE_END = re.compile(r"\s*[.,;:]?\s*(?:[(\[][\w.\u2032'*-]{1,12}[)\]])?\s*[.,;:]?\s*$")
CHUNK = 4000  # characters of markup in one part of a huge paragraph
TAG = re.compile(r"(<[^>]*>)")
BULLET = re.compile(r"<bullet>(.*?)</bullet>")
LONG_RUN = re.compile("[\u3000-\u31ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef\U00020000-\U0003ffff]{12}")


def split_markup(markup):
    """Paragraph markup cut into parts of about CHUNK characters, at spaces where possible; tags open
    at a cut are closed before it and opened again after it."""
    parts, current, size, stack = [], [], 0, []
    in_word = False  # between a word with a reading mark and the end of its reading
    for token in TAG.split(markup):
        if not token:
            continue
        if token.startswith("<"):
            current.append(token)
            size += len(token)
            name = re.match(r"</?\s*(\w+)", token)
            if token.startswith(RUBY):
                in_word = 'label="end"' not in token
            if token.endswith("/>") or not name:
                continue
            if token.startswith("</"):
                for i in range(len(stack) - 1, -1, -1):
                    if stack[i][0] == name.group(1):
                        del stack[i]
                        break
            else:
                stack.append((name.group(1), token))
            continue
        while size + len(token) > CHUNK:
            room = max(CHUNK - size, 0)
            cut = token.rfind(" ", 0, room + 1)
            if cut <= 0:
                cut = token.find(" ", room)
            if cut <= 0 and size == 0:
                cut = min(len(token), CHUNK)  # a single huge word
            if cut <= 0:
                break
            if in_word or "a" in [n for n, _ in stack]:
                break  # never cut inside a link
            current.append(token[:cut])
            parts.append("".join(current) + "".join(f"</{n}>" for n, _ in reversed(stack)))
            token = token[cut:].lstrip(" ") if token[cut:cut + 1] == " " else token[cut:]
            current, size = [t for _, t in stack], sum(len(t) for _, t in stack)
        current.append(token)
        size += len(token)
    if current:
        parts.append("".join(current))
    return [p for p in parts if TAG.sub("", p).strip() or "<img" in p or FORMULA in p or COMMENT in p] or [markup]


class Parts(list):
    """The parts of a huge paragraph, which go into the story one after another."""


def flatten(flows):
    out = []
    for f in flows:
        if isinstance(f, Parts):
            out.extend(f)
        else:
            out.append(f)
    return out


def join_frames(flows):
    """The same flows; neighbours with lines on the same sides share one frame."""
    paras = [flow.para if isinstance(flow, WithNotes) else flow for flow in flows]
    for one, two in zip(paras, paras[1:]):
        sides = [(style and getattr(style, "frame", ()), style and style.leftIndent)
                 for style in (getattr(para, "style", None) if isinstance(para, TextParagraph) else None for para in (one, two))]
        if sides[0][0] and sides[0] == sides[1] and not one.below:
            one.below, two.above = True, max(one.getSpaceAfter(), two.getSpaceBefore())
    return flows


TOO_LARGE = ("A part of the book (such as a very large table) does not fit on a page, so the PDF could not be "
             "made. Choose LibreOffice in Settings to make the PDF of this book.")


class AnchorFlowable(Flowable):
    """An invisible place that links can point to."""

    def __init__(self, name):
        super().__init__()
        self.name = name
        self.width = self.height = 0

    def wrap(self, aw, ah):
        return 0, 0

    def draw(self):
        self.canv.bookmarkHorizontal(self.name, 0, 0)


class _Wrap(list):
    """A stand-in element holding some children, for blocks()."""

    def __init__(self, children):
        super().__init__(children)
        self.tag = "section"

    def get(self, name, default=None):
        return default


def plain_from(markup):
    return re.sub(r"<[^>]+>", "", markup).strip()


def write_pdf(root, out, options):
    """Write the FB2 tree root as a PDF file; return the warnings."""
    return PdfWriter(root, options).write(out)
