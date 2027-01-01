"""RTF (.rtf) to FictionBook 2 (.fb2).

Reads Rich Text Format as Word, LibreOffice, WordPad and this program write it: headings (by their
outline level or their style, such as "Heading 1" or "Заголовок 1") become chapters, footnotes and
endnotes become FB2 notes, and bold, italic, underlined, struck-out, raised and lowered text,
links, tables and PNG and JPEG pictures are kept. Formulas made in Word are read like those of .docx
files, and poems that this program wrote come back as poems. The title and authors come from the
document's properties. A table of contents made by the word processor is left out, because the converted
book makes its own, and so is text marked as hidden. Text in any of the usual code pages (Russian, Western, Greek and others) and in
Unicode is read.
"""
import binascii
import codecs
import copy
import re
from bisect import bisect_right
from pathlib import Path

from lxml import etree
from lxml import html as lxml_html

import book_extras as extras
import fb2_cancel
import fb2_changes
import fb2_encoding
import fb2_math
import fb2_pictures
import office_math
import old_formulas
import old_shapes
import symbol_fonts
import word_fields
import word_index
from drawing import DrawingError
from epub_to_fb2 import BESIDE, FIGURE, FRAME, ITEM, MARK, add_rule, draw_lines, is_code, note_aside
from zip_limits import MAX_ELEMENTS, ElementBudget, TooManyElements, too_many
from html_to_fb2 import (
    EPUB_NS, DocumentError, Pictures, looks_like_names, page_book, read_document, settle_code, split_names, tidy)
from odt_to_fb2 import POEM_STYLES
from odt_to_fb2 import Reader as OdtReader

CONTROL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
# Old programs name a font with the letters it has at the end, such as "Arial Cyr", and give no number for them.
FONT_LETTERS = {"cyr": "cp1251", "ce": "cp1250", "greek": "cp1253", "tur": "cp1254", "baltic": "cp1257",
                "(hebrew)": "cp1255", "(arabic)": "cp1256", "(vietnamese)": "cp1258"}
CHARSETS = {0: "cp1252", 77: "mac_roman", 128: "cp932", 129: "cp949", 130: "johab", 134: "gb2312", 136: "big5",
            161: "cp1253", 162: "cp1254", 163: "cp1258", 177: "cp1255", 178: "cp1256", 186: "cp1257",
            204: "cp1251", 222: "cp874", 238: "cp1250", 255: "cp437"}
SYMBOLS = {"emdash": "—", "endash": "–", "lquote": "‘", "rquote": "’", "ldblquote": "“", "rdblquote": "”",
           "bullet": "•", "emspace": " ", "enspace": " ", "qmspace": " ", "tab": " ", "zwj": "", "zwnj": "",
           "ltrmark": "", "rtlmark": "", "zwbo": "", "zwnbo": ""}
SKIPPED = {"colortbl", "header", "footer", "headerl", "headerr", "headerf", "footerl", "footerr", "footerf",
           "ftnsep", "ftnsepc", "ftncn", "aftnsep", "aftnsepc", "aftncn", "xe", "tc", "rxe", "txe", "nonshppict",
           "pn", "pntxta", "pntxtb", "shprslt", "objdata", "objclass", "themedata", "colorschememapping",
           "latentstyles", "datastore", "listtable", "listoverridetable", "rsidtbl", "generator", "mmathPr",
           "xmlnstbl", "pgdsctbl", "revtbl", "filetbl", "userprops", "docvar", "annotation", "atnid",
           "atnauthor", "atrfstart", "atrfend", "bkmkend", "fldtype", "operator", "company", "category",
           "manager", "hlinkbase", "comment", "printim", "buptim", "revtim", "creatim", "version", "vern",
           "edmin", "nofpages", "nofwords", "nofchars", "nofcharsws", "id", "passwordhash", "pgptbl",
           "protusertbl", "wgrffmtfilter", "fchars", "lchars", "template", "nesttableprops", "listpicture",
           "panose", "falt", "fname", "fontemb", "fontfile", "background", "mhtmltag", "htmltag",
           "oldcprops", "oldpprops", "oldsprops", "oldtprops", "ud"}
INFO_FIELDS = {"title", "author", "subject", "keywords", "doccomm"}
LANGUAGES = {1049: "ru", 1058: "uk", 1059: "be", 1033: "en", 2057: "en", 1031: "de", 1036: "fr", 3082: "es",
             1034: "es", 1040: "it", 1045: "pl", 1026: "bg", 1029: "cs", 1087: "kk", 2070: "pt", 1046: "pt",
             1043: "nl", 1035: "fi", 1053: "sv", 1062: "lv", 1063: "lt", 1061: "et", 1037: "he", 1041: "ja",
             1025: "ar", 1065: "fa", 1056: "ur",
             2052: "zh", 1032: "el", 1055: "tr", 1038: "hu", 1048: "ro", 1050: "hr", 1051: "sk", 1060: "sl"}
TOKEN = re.compile(r"\\([a-zA-Z]{1,32})(-?\d{1,10})? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z'])|([{}])|[\r\n]+|"
                   r"([^\\{}\r\n]+)", re.S)
HEADING_STYLE = re.compile(r"^(?:heading|заголовок|überschrift|titre|título|titolo|nagłówek)\s*(\d)$", re.I)
TITLE_STYLE = re.compile(r"^(?:title|название|заголовок|titel|titre|título|titolo|tytuł)$", re.I)
TOC_STYLE = re.compile(r"^(?:toc\s*\d*|toc heading|оглавление\s*\d*|заголовок оглавления|"
                       r"inhaltsverzeichnis\s*\d*|table des matières\s*\d*|contents\s*\d*)$", re.I)
QUOTE_STYLE = re.compile(r"quote|epigraph|цитата|эпиграф|zitat|citation", re.I)
SUBTITLE_STYLE = re.compile(r"^(?:(?:section )?subtitle|подзаголовок|untertitel|sous-titre)$", re.I)
MAX_CELLS = 1000  # cells of a table row that are described; Word allows 63
MAX_DESCRIBED = 10 * MAX_ELEMENTS  # cells described in the whole file
SHOWN_PICTURE = ("picwgoal", "pichgoal", "picscalex", "picscaley", "piccropl", "piccropt", "piccropr", "piccropb")  # how it is shown
MAX_IN_GROUP = 2000  # shapes in one group, or loose ones in a paragraph
MAX_VALUE = 400_000  # characters of a property of a shape: the outline of one drawn by hand has some thousands
MAX_ENTRIES = 100_000  # fonts, colours or styles in one file
MAX_PIECES = MAX_ELEMENTS  # pieces of the paragraphs being read, each with another look than the one before it
MAX_NAME = 1000  # letters in the name of a style, bookmark or author; Word allows 255
NUMBERING = {"form": None, "start": 1, "again": False, "side": "",  # of the pages of a part that says nothing about it
             "ends": None, "ends again": None}  # and of its endnotes
PAGE_FORMATS = {"pgndec": None, "pgnlcrm": "lowerRoman", "pgnucrm": "upperRoman", "pgnlcltr": "lowerLetter",
                "pgnucltr": "upperLetter"}
END_FORMS = {"aftnnar": "decimal", "aftnnrlc": "lowerRoman", "aftnnruc": "upperRoman", "aftnnalc": "lowerLetter",
             "aftnnauc": "upperLetter"}  # how endnotes are numbered
PART_PAGE = {"pgwsxn": "paperw", "pghsxn": "paperh", "marglsxn": "margl", "margrsxn": "margr", "margtsxn": "margt",
             "margbsxn": "margb", "headery": "headery", "footery": "footery", "guttersxn": "gutter", "cols": "cols"}
MAX_INSTRUCTION = 20_000  # letters in the instruction of a field, such as the address of a link
MAX_INFO = 1_000_000  # letters in one of the document's properties
MAX_GROUP_DEPTH = 300
OBJECT_START = "d0cf11e0a1b11ae1"  # how the file in an embedded object begins
MAX_OBJECT = 10_000_000  # signs of such an object that are read
MAX_FORMULA_DEPTH = 100  # parts of a formula inside each other
# The control words of formulas are the names of Word's formula elements with an "m" before them. Parts hold other parts
# or text; settings, inside a part whose name ends with "Pr", have a value.
# The borders of a paragraph, and the beginnings of the words for those of cells, rows, pages and letters.
CELL_SIDES = {"t": "top", "b": "bottom", "l": "left", "r": "right", "h": "insideH", "v": "insideV"}
LINE_KINDS = {"brdremboss": "ridge", "brdrengrave": "groove", "brdrdb": "double",
              "brdrtriple": "double", "brdrdot": "dotted", "brdrdash": "dashed", "brdrdashsm": "dashed",
              "brdrdashd": "dashed", "brdrdashdd": "dashed"}  # others are single
UNDERLINES = {"ul": "", "ulw": "", "ulth": "", "uld": "dotted", "ulthd": "dotted", "uldb": "double", "uldash": "dashed",
              "uldashd": "dashed", "uldashdd": "dashed", "ulldash": "dashed", "ulthdash": "dashed", "ulwave": "wavy",
              "ulhwave": "wavy", "ululdbwave": "wavy"}
TAB_KINDS = {"tqc": "c", "tqr": "r", "tqdec": "d", "tldot": ".", "tlmdot": ".", "tlhyph": "-", "tlul": "_", "tlth": "_"}
PAGE_BORDERS = {"pgbrdrt": "top", "pgbrdrb": "bottom", "pgbrdrl": "left", "pgbrdrr": "right"}
BORDERS = {"brdrt": ("top",), "brdrb": ("bottom",), "brdrl": ("left",), "brdrr": ("right",), "brdrbtw": ("between",),
           "box": ("top", "bottom", "left", "right")}
EDGES = "shpleft", "shpright", "shptop", "shpbottom"
OTHER_BORDERS = "clbrdr", "trbrdr", "chbrdr", "brdrbar"
FORMULA_PARTS = {"acc", "bar", "borderBox", "box", "d", "deg", "den", "e", "eqArr", "f", "fName", "func", "groupChr", "lim",
                 "limLow", "limUpp", "m", "mr", "nary", "num", "oMath", "oMathPara", "phant", "r", "rad", "sPre", "sSub",
                 "sSubSup", "sSup", "sub", "sup"}
FORMULA_PROPERTIES = {part + "Pr" for part in FORMULA_PARTS}
FORMULA_SETTINGS = {"begChr", "chr", "degHide", "endChr", "limLoc", "pos", "sepChr", "subHide", "supHide", "type"}
FORMULA_STYLES = ("p", "b", "i", "bi")  # \msty0 to \msty3
FORMULA_LETTERS = ("roman", "script", "fraktur", "double-struck", "sans-serif", "monospace")  # \mscr0 to \mscr5
NOT_IN_HEADS = ("sect", "sectd", "sbknone", "sbkcol", "sbkpage", "sbkeven", "sbkodd", "pgnrestart", "pgncont", "pgnstarts", "titlepg",
                "facingp", "page", "pagebb")
HEADS = {"header": ("header", "default"), "headerr": ("header", "default"), "headerl": ("header", "even"),
         "headerf": ("header", "first"), "footer": ("footer", "default"), "footerr": ("footer", "default"),
         "footerl": ("footer", "even"), "footerf": ("footer", "first")}
LOOK = ("face", "size", "fore", "marker", "back", "small")  # the parts of a text's look beyond FB2 (see book_extras)
NO_LOOK = dict.fromkeys(LOOK)
NO_LETTERS = {"under": "", "caps": False, "apart": 0}  # what a text has beside bold, italics and the like, and its font


class Field:
    def __init__(self):
        self.inst = Text(most=MAX_INSTRUCTION)
        self.link = None
        self.toc = self.figures = False  # a table of contents, or a list of figures or tables
        self.word = False  # it shows a word with a reading mark
        self.index = False
        self.around = None  # the field in whose result it stands
        self.shown = False  # True once its result has a text
        self.form = None  # [kind, value, usual value, choices] of a field of an older form
        self.page = None  # what extras.page_field gives for a field that shows the number of the page, or of all pages


class Reference(str):
    """The address of a link made from a cross-reference: a place in the document, which may be missing. Such a link,
    often only a number, is no mark of a note."""


def first_letters(segments):
    """The segments of a paragraph that holds only a large first letter (a drop cap), in the size of the text."""
    def ordinary(fmt):
        kept = {entry if not isinstance(entry, tuple) else (entry[0], "; ".join(
            part for part in entry[1].split("; ") if not part.startswith(("font-size", "letter-spacing")))) for entry in fmt}
        return frozenset(entry for entry in kept if entry not in ("sup", "sub") and not (isinstance(entry, tuple) and not entry[1]))
    return [(*seg[:2], ordinary(seg[2]), *seg[3:]) if seg[0] == "text" else seg for seg in segments]


def field_segments(parts, fmt, link, pictures):
    """The pieces of a paragraph for what word_fields.Shown.parts gives."""
    for kind, made in parts:
        if kind == "text":
            yield "text", made, fmt, link
        else:
            source = office_math.word_to_mathml(made) if extras.holds("math") else ""
            if not source:
                pictures.formulas += fb2_math.is_built(made)
            yield "math", fb2_math.formula(made), source, link


class Text:
    """Text that arrives in many small pieces. The pieces are joined a thousand at a time, so that they take no more
    room than the text itself; what comes after the first `most` letters is dropped."""
    __slots__ = ("most", "size", "parts", "new")

    def __init__(self, text="", most=None):
        self.most, self.size, self.parts, self.new = most, 0, [], []
        self.add(text)

    def add(self, text):
        if self.most is not None:
            text = text[:self.most - self.size]
        if text:
            self.size += len(text)
            self.new.append(text)
            if len(self.new) > 1000:
                self.parts.append("".join(self.new))
                self.new = []

    def __str__(self):
        return "".join(self.parts) + "".join(self.new)


class Segments:
    """The pieces of the paragraph being read: ("text", text, formats, link), ("br",), ("img", ...) and so on. All
    of them are added here. A text joins the one before it if it looks the same: RTF gives many letters one by one
    (each Cyrillic letter has its own code). counted is told of each new piece, and can refuse it."""

    def __init__(self, counted):
        self.counted = counted
        self.done = []
        self.run = None  # the text being put together: [Text, formats, link]

    def text(self, text, fmt, link):
        if self.run is None or self.run[1:] != [fmt, link]:
            self.counted(1)
            self.finish_run()
            self.run = [Text(text), fmt, link]
        else:
            self.run[0].add(text)

    def add(self, *piece):
        self.counted(1)
        self.finish_run()
        self.done.append(piece)

    def finish_run(self):
        if self.run is not None:
            text, fmt, link = self.run
            self.done.append(("text", str(text), fmt, link))
            self.run = None

    def take(self):
        """All the pieces; none are left here."""
        self.finish_run()
        done, self.done = self.done, []
        self.counted(-len(done))
        return done

    def drop_mark(self):
        """Leave out a mark typed by hand (such as a raised "*") at the end, and return it."""
        if self.run is not None and "sup" in self.run[1]:
            mark = str(self.run[0]).strip()
            if len(mark) <= 3 and not mark.isdigit():
                self.run = None
                self.counted(-1)
                return mark
        return ""


def joined_text(segments):
    """segments with each run of texts of the same look and link joined into one, for a reader that has a list."""
    joined = Segments(lambda new: None)
    for kind, *rest in segments:
        if kind == "text":
            joined.text(*rest)
        else:
            joined.add(kind, *rest)
    return joined.take()


def without_page_number(segments):
    """The segments of a line of a list of figures without the page number after its last tab: the new book has pages
    of its own."""
    after = ""
    for n in range(len(segments) - 1, -1, -1):
        if segments[n][0] != "text":
            continue
        before, tab, rest = segments[n][1].rpartition("\t")
        after = rest + after
        if tab:
            if extras.PAGE_NUMBER.fullmatch(after):
                segments = [*segments[:n], ("text", before, *segments[n][2:]), *(
                    seg for seg in segments[n + 1:] if seg[0] != "text")]
            break
    return [("text", seg[1].replace("\t", " "), *seg[2:]) if seg[0] == "text" else seg for seg in segments]


def joined_plain(segments):
    """The text of the segments without its looks."""
    return "".join(" " if seg[0] == "tab" else seg[1] for seg in segments if seg[0] in ("text", "ruby", "tab"))


def paragraph_element(segments, label="", item=None, budget=None):
    """The paragraph made of segments, as a <p> element, or None if it is empty. budget: an ElementBudget, charged for
    the elements of the paragraph as they are made."""
    made = 0

    def element(tag, attributes=None, **more):
        nonlocal made
        made += 1
        if budget is not None:
            budget.spend()  # before it is made: a paragraph can hold more of them than a whole book may
        return lxml_html.Element(tag, attributes, **more)
    p = element("p")
    has = False
    anchors = []
    node_stack = [(p, frozenset(), None)]  # (element, formats, link)
    tags = {"b": "strong", "i": "em", "u": "u", "s": "s", "sup": "sup", "sub": "sub", "code": "code"}

    def append_text(text):
        el = node_stack[-1][0]
        last = next(reversed(el), None)  # not len(el): lxml counts the children one by one
        if last is not None:
            last.tail = (last.tail or "") + text
        else:
            el.text = (el.text or "") + text

    def open_for(fmt, link):
        # Close what no longer applies, then open what is new.
        while len(node_stack) > 1 and (not node_stack[-1][1] <= fmt or node_stack[-1][2] != link):
            node_stack.pop()
        el, have, have_link = node_stack[-1]
        if link and have_link != link:
            a = element("a", href=link)
            if isinstance(link, Reference):
                a.set(FIGURE, "1")
            el.append(a)
            node_stack.append((a, have, link))
            el, have_link = a, link
        for key in ("b", "i", "u", "s", "sup", "sub", "code"):
            if key in fmt and key not in have:
                child = element(tags[key])
                el.append(child)
                have = have | {key}
                node_stack.append((child, have, have_link))
                el = child
        for look in sorted(entry for entry in fmt if isinstance(entry, tuple)) if len(fmt) else ():
            if look not in have:
                child = element("span", {"style" if look[0] == "look" else extras.STYLE: look[1]})
                el.append(child)
                have = have | {look}
                node_stack.append((child, have, have_link))
                el = child

    if item is not None:
        p.set(ITEM, str(item))
        mark = element("span", {MARK: "label"})
        mark.text = label
        p.append(mark)
    elif label:
        append_text(label)
    for seg in segments:
        fb2_cancel.check()
        kind = seg[0]
        if kind == "text":
            if not seg[1]:
                continue
            open_for(seg[2], seg[3])
            append_text(seg[1])
            has = has or bool(seg[1].strip())
        elif kind == "br":
            open_for(frozenset(), None)
            node_stack[-1][0].append(element("br"))
        elif kind == "tab":
            open_for(seg[1], seg[2])
            node_stack[-1][0].append(element("span", {MARK: "tab"}))
            node_stack[-1][0][-1].text = " "
        elif kind == "page":
            open_for(frozenset(), None)
            node_stack[-1][0].append(element("span", {MARK: "page"}))
        elif kind == "img":
            open_for(frozenset(), None)
            node_stack[-1][0].append(element("img", src=seg[1], alt=seg[3]))
            if seg[2]:
                node_stack[-1][0][-1].set("style", seg[2])
            has = True
        elif kind == "field":  # the number of a page in a header
            open_for(seg[2], None)
            node_stack[-1][0].append(element(extras.FIELD, dict(zip(("kind", "format"), seg[1]))))
            has = True
        elif kind == "logo":  # a picture in a header
            open_for(frozenset(), None)
            node_stack[-1][0].append(seg[1].element(element))
            has = True
        elif kind == "ruby":
            open_for(seg[3], seg[4])
            word = element("ruby")
            word.text = seg[1]
            word.append(element("rt"))
            word[0].text = seg[2]
            node_stack[-1][0].append(word)
            has = True
        elif kind == "math":
            open_for(frozenset(), seg[3])
            formula = element("span")
            if seg[2]:
                formula.set(fb2_math.FORMULA, seg[2])
            for text, level in seg[1]:
                part = element(level or "span")
                part.text = text
                formula.append(part)
            node_stack[-1][0].append(formula)
            has = True
        elif kind == "note":
            open_for(frozenset(), None)
            a = element("a", href=f"#rtfnote{seg[1]}")
            a.set(f"{{{EPUB_NS}}}type", "noteref")
            a.text = str(seg[1])
            node_stack[-1][0].append(a)
            has = True
        elif kind == "mark" and seg[2]:
            open_for(frozenset(), None)
            node_stack[-1][0].append(element("span", {MARK: f"comment {seg[2]} {seg[1]}"}))
        elif kind == "anchor":
            anchors.append(seg[1])
    if not has:
        if budget is not None:
            budget.used -= made
        return None
    if anchors:
        p.set("id", anchors[0])
        for extra in anchors[1:]:
            p.insert(0, element("a", id=extra))
    return p


class Flags(tuple):
    """What RowCells.flags gives; row: what the file says of the whole row."""
    row = {}


class RowCells:
    """How the cells of a table row are joined: (horizontal, vertical, right edge, colour, lines, place of the text) of each. A file says it once
    for many rows, or again for each row; rows between which nothing changed share one list."""

    def __init__(self, reader):
        self.reader = reader
        self.cells, self.shared = [], None
        self.row = {"lines": {}}  # "lines" of its cells, "height", "left" and "place" of the table

    def add(self, cell):
        if len(self.cells) < MAX_CELLS:
            self.cells.append(cell)
            self.shared = None

    def flags(self):
        if self.shared is None:
            self.reader.described += len(self.cells)
            self.shared = Flags(self.cells if self.reader.described <= MAX_DESCRIBED else ())
            self.shared.row = self.row
        return self.shared


def leave_dead_references(body):
    """Make plain text of the cross-references that lead to no place in the document."""
    places = {el.get("id") for el in body.iter() if el.get("id")}
    for a in body.iter("a"):
        href = a.get("href") or ""
        if a.get(FIGURE) and href.startswith("#") and href[1:] not in places:
            a.tag = "span"
            a.attrib.clear()


def codepage(number):
    """The Python codec for a Windows code page number; the Western one for a number that does not exist."""
    try:
        return codecs.lookup(f"cp{number}").name
    except LookupError:
        return "cp1252"


class Reader:
    def __init__(self, data, pictures, budget=None):
        self.data = data  # the file as a str with one character per byte
        self.pictures = pictures
        self.budget = budget  # an ElementBudget, charged for each paragraph as it is made
        self.high = None  # the first half of a character outside the basic range, waiting for its second half
        self.codepage = "cp1252"
        self.lost = 0  # characters that could not be read in their code page
        self.fonts = {}  # font number -> Python codec
        self.default_font = None
        self.styles = {}  # paragraph style number -> (name, outline level)
        self.info = {k: Text(most=MAX_INFO) for k in INFO_FIELDS}
        self.notes = []  # (number, [paragraph elements])
        self.ends = {}  # number of an endnote -> that of the part of the document in which it is, counted from 0
        self.own_marks = {}  # number of a note -> the mark typed by hand that it has in the place of a number
        self.ends_again = False  # their numbers begin with 1 again in each part
        self.end_places = False  # the endnotes stand at the end of each part of the document
        self.end_form = extras.USUAL_END  # how these are numbered, one of extras.NUMBERS
        self.blocks = []  # (kind, element): kind is "p", "h", "title", "quote", "table"
        self.state = self.new_state()
        self.stack = []
        self.para = self.new_para()
        self.pieces = 0  # of the paragraph being read, and of those that wait until a note or text box in them ends
        self.segments = Segments(self.count_pieces)  # the paragraph being read
        self.target = self.blocks  # where finished paragraphs go: the text or a note
        self.table = None  # rows of cells of paragraphs
        self.row = None
        self.cell = None
        self.cells_def = RowCells(self)  # how the cells of the current row are joined and coloured
        self.boxes = []  # paragraphs of text boxes and pictures, which follow the paragraph that they are anchored to
        self.in_line = False  # True in a drawing that stands in the line, as LibreOffice writes one
        self.around = []  # what was being read when a text box began
        self.bytes = bytearray()  # \'hh bytes waiting to be decoded together
        self.skip_chars = 0
        self.other_pictures = 0
        self.described = 0  # cells of table rows, see RowCells
        self.formats = {}  # the formats of a text -> one set of them, which all its pieces share
        self.style_now = None
        self.font_now = None
        self.pending_flags = None
        self.lang_counts = {}
        # What goes beyond FB2, read only if the result can hold it.
        self.wanted, self.looks = extras.wanted(), extras.look_wanted()
        self.font_names = {}  # font number -> name
        self.has_contents = False  # True once a table of contents was met
        self.colors, self.color_now = [], None
        self.look_counts = {}  # (font number, size) -> letters, to find the look of ordinary text
        self.inner = []  # the tables inside the cell being read, the innermost last: [rows, row, cell]
        self.comment_numbers = {}  # the file's number of a comment -> its number in the book
        self.comment_author = Text(most=MAX_NAME)
        self.filled = set()  # the comments whose text was found
        self.heads = {}  # (kind, page) -> {None: its blocks, width of the text: the lines made of them}, of the part being read
        self.own_heads = set()  # those that this part has of its own; the others are of the part before it
        self.sections = []  # the parts before it: [(their self.heads, self.first_page, self.new_page, self.numbers, page_shape())]
        self.new_page = True  # this part begins on a new page
        self.numbers = NUMBERING  # how its pages are numbered
        self.border_round_heads = False  # the lines round the pages go round their headers as well
        self.part_page = {}  # what it says of its own about self.page and the columns of the text
        self.too_many_heads = False
        self.parts = []  # [(element of the page or None, what stands for the part that begins after it)]
        self.page = {"paperw": 12240, "paperh": 15840, "margl": 1800, "margr": 1800, "margt": 1440, "margb": 1440,
                     "gutter": 0}  # the size of the page and its margins
        self.beside = []  # [(the edges of a drawing, the paragraph with its picture)] of the paragraph being read
        self.apart = extras.LineFinder()  # finds the lines across a note or a text box
        self.formula_texts = {}  # <m:t> elements of the formula being read -> their Text
        self.first_letter = None  # [target, segments, True if a new page begins before] of a large first letter that waits for its paragraph
        self.shown_fields = word_fields.Shown()
        self.noted = {}  # name of a bookmark -> number of the note whose mark stands in it
        self.index = word_index.Index() if re.search(r"\bINDEX\b", data) else None
        self.index_place = None  # the name of the place in the paragraph being read that lines of the index lead to
        self.index_line, self.index_lines = False, []  # True in a line of the index; [(paragraph, name of its style)]
        self.counted = {}  # the name of a kind of figures or tables -> how many are numbered so far
        self.first_page, self.even_pages = False, False
        self.lines = extras.LineFinder()
        self.edges = {}  # where the edges of the shape being read are
        self.file_data = []  # the pictures that drawn shapes show, by their numbers, from 1 on
        self.loose = []  # [(old_shapes.Shape, its edges, its paragraphs in boxes, how many boxes are around it)] of the paragraph being read
        self.drawn = self.drawn_apart = 0  # lines drawn in the paragraph being read, in the text and apart from it
        self.edge_now = None  # [kind, twips, number of the colour] of the line of a table cell that is being described
        self.before = None  # (element, para) of the paragraph read last
        self.side_now = ()  # the sides whose border is being described
        self.rules = []  # the elements of the page after which a line across it stands

    @staticmethod
    def new_state():
        return {"dest": "text", "skip": False, "b": False, "i": False, "u": False, "s": False, "sup": False,
                "sub": False, "font": None, "uc": 1, "field": None, "discard": False, "link": None,
                "star": False, "pict": None, "hidden": False, "math": None, "object": None,
                "deleted": False, "moved": False, "in_head": False, "label": False, "list": False, "index": False, "shape": None, "tree": None, "box": False, "figures": False,
                "number": None, **NO_LOOK, **NO_LETTERS}

    @staticmethod
    def new_para():
        return {"style": 0, "align": "", "left": False, "both": False, "rtl": False, "intbl": False, "outline": None,
                "li": 0, "fi": 0, "itap": 1, "ls": 0, "ilvl": 0, "borders": {}, "ground": None, "ri": 0, "sb": 0, "sa": 0,
                "sl": 0, "slmult": 0, "drop": False, "tabs": (), "tab": ("l", ""), "page": False, "close": False}

    # ---------- reading ----------
    def run(self):
        data = self.data
        pos, end = 0, len(data)
        while pos < end:
            fb2_cancel.check()
            m = TOKEN.match(data, pos)
            if m is None:
                pos += 1
                continue
            pos = m.end()
            word, arg, hexa, symbol, brace, text = m.groups()
            if word is not None:
                if word == "bin" and arg:
                    count = max(0, int(arg))
                    if self.state["pict"] is not None and not self.state["skip"]:
                        self.state["pict"]["bin"] = data[pos:pos + count].encode("latin-1")
                    pos += count
                    continue
                self.flush_bytes()
                self.control(word, int(arg) if arg is not None else None)
            elif hexa is not None:
                if self.skip_chars:
                    self.skip_chars -= 1
                    continue
                if not self.state["skip"]:
                    self.bytes.append(int(hexa, 16))
            elif symbol is not None:
                self.flush_bytes()
                self.symbol(symbol)
            elif brace == "{":
                self.flush_bytes()
                self.skip_chars = 0
                if len(self.stack) > MAX_GROUP_DEPTH:
                    raise DocumentError("nested too deeply")
                self.stack.append(self.state)
                self.state = dict(self.state, star=False)
            elif brace == "}":
                self.flush_bytes()
                self.skip_chars = 0
                self.close_group()
            elif text is not None:
                self.flush_bytes()
                if self.skip_chars:
                    cut = min(self.skip_chars, len(text))
                    self.skip_chars -= cut
                    text = text[cut:]
                if text:
                    self.raw_text(text)
        self.flush_bytes()
        if self.state["in_head"]:  # the file ends too early
            self.end_head()
        self.end_paragraph()
        if self.first_letter:  # no paragraph follows it
            self.end_paragraph()
        self.end_table()

    def raw_text(self, text):
        if self.state["skip"]:
            return
        font = self.signs_font()
        if font:
            text = symbol_fonts.text(font, text)
        elif not text.isascii():  # bytes written as they are, not as \'hh
            text = self.decode(text.encode("latin-1"))
        self.add_text(text)

    def signs_font(self):
        """The name of the font of the text, if it is one with signs in the places of letters; or ""."""
        state = self.state
        if state["dest"] not in ("text", "footnote") or state["list"]:
            return ""
        name = self.font_names.get(state["font"] if state["font"] is not None else self.default_font, "").strip().rstrip(";")
        return name if symbol_fonts.is_one(name) else ""

    def decode(self, raw):
        font = self.signs_font()
        if font:
            return symbol_fonts.text(font, raw.decode("latin-1"))
        text, lost = fb2_encoding.decode(raw, self.font_codec())
        self.lost += lost
        return text

    def codec_of(self, font):
        """The encoding of the letters of a font."""
        if font not in self.fonts:
            words = self.font_names.get(font, "").strip().rstrip(";").lower().split()
            if not words:
                return self.codepage
            self.fonts[font] = FONT_LETTERS.get(words[-1]) if len(words) > 1 else None
        return self.fonts[font] or self.codepage or "cp1252"

    def font_codec(self):
        return self.codec_of(self.state["font"]) if self.state["font"] is not None else \
            self.fonts.get(self.default_font, self.codepage)

    def flush_bytes(self):
        if self.bytes:
            raw, self.bytes = bytes(self.bytes), bytearray()
            self.add_text(self.decode(raw))

    def close_group(self):
        closing = self.state
        if not self.stack:
            return
        self.state = self.stack.pop()
        dest = closing["dest"]
        if closing["field"] is not self.state["field"] and closing["field"] is not None and not closing["skip"]:
            self.end_field(closing["field"])
        if closing["number"] and not self.state["number"] and closing["number"].page:  # a field without a result
            self.segments.add("field", closing["number"].page, self.text_formats()[0])
        if closing["in_head"] and not self.state["in_head"]:
            self.end_head()
            return
        if closing["skip"] and not self.state["skip"]:
            return
        if closing["tree"] is not self.state["tree"] and self.state["dest"] != "shape":
            (self.end_head_shape if self.state["in_head"] else self.end_shape)(closing["tree"])
        elif closing["box"] and self.state["dest"] == "shape":
            self.end_box()
        elif dest == "footnote" and self.state["dest"] != "footnote":
            self.end_paragraph()
            self.end_table()
            self.end_apart()
            self.target = self.saved_target
            for name, value in zip(self.OF_A_TABLE, self.saved_table):
                setattr(self, name, value)
            self.segments, self.para = self.saved_segments, self.saved_para
        elif dest == "annotation" and self.state["dest"] != "annotation":
            self.end_comment(closing["comment"])
        elif dest == "atrf" and self.state["dest"] != "atrf":
            self.segments.add("mark", closing["at"], self.comment_number(str(closing["ref"]).strip()))
        elif closing.get("outer_cells") is not None and self.state.get("outer_cells") is None:
            self.cells_def, self.pending_flags = closing["outer_cells"], None
        elif dest == "pict" and self.state["dest"] != "pict":
            self.picture(closing["pict"])
        elif dest == "math" and self.state["dest"] != "math":
            self.end_formula(closing["math"])
        elif dest == "objdata" and self.state["dest"] != "objdata":
            self.end_object(closing["object"])
        elif dest == "xe" and self.state["dest"] != "xe":
            self.index_mark(word_index.levels_of(str(closing["entry"])) if not closing["see"] else None)
        elif dest == "formfield" and self.state["dest"] == "fldinst" and closing["field"] is not None:
            closing["field"].form = closing["form"]
        elif dest == "fldinst" and self.state["dest"] != "fldinst":
            self.field_instruction(closing["field"])
        elif dest == "stylesheet-entry" and self.state["dest"] == "stylesheet":
            style = self.style_now
            if style and style["kind"] == "s":
                name = str(style["name"]).strip().rstrip(";").strip()
                if len(self.styles) < MAX_ENTRIES:
                    self.styles[style["num"]] = (name, style["outline"])
        elif dest == "bookmark" and self.state["dest"] != "bookmark":
            name = str(closing["bookmark"]).strip()
            if name and not self.state["discard"]:
                self.segments.add("anchor", name)

    # ---------- control words ----------
    def control(self, word, arg):
        state = self.state
        if word in ("u",) and arg is not None:
            self.flush_bytes()
            if not state["skip"]:
                code = arg + 65536 if arg < 0 else arg
                high, self.high = self.high, None
                if 0xD800 <= code < 0xDC00:  # the first half of a character outside the basic range, such as 😀
                    self.high = code
                elif state["dest"] in ("text", "footnote", "info", "stylesheet-entry", "fldinst", "annotation",
                                       "atnauthor", "picprop", "fonttbl-entry", "math", "xe", "choice"):
                    if 0xDC00 <= code < 0xE000 and high is not None:  # its second half
                        code = 0x10000 + ((high - 0xD800) << 10) + (code - 0xDC00)
                    elif high is not None:
                        self.add_text("\ufffd")
                    sign = symbol_fonts.sign(self.signs_font(), code)
                    self.add_text(sign if sign else chr(code) if code < 0x110000 and not 0xD800 <= code < 0xE000 else "\ufffd")
            self.skip_chars = state["uc"]
            return
        if self.skip_chars:  # a control word standing in for a Unicode letter already read
            self.skip_chars -= 1
            return
        if state["skip"]:
            return
        dest = state["dest"]
        star = state["star"]
        state["star"] = False
        if self.formula_word(word, arg, dest) or self.picture_word(word, dest) or self.wanted and self.beyond(word, arg, dest):
            return
        if word in ("shp", "do", "shpinst") or dest == "shape":
            self.shape(word, arg)
            return
        if word in ("listtext", "pntext"):
            state["list"], state["label"] = True, extras.lists_wanted()
        if word == "annotation":
            self.pictures.comments += 1
        if word == "xe" and self.index is not None and dest in ("text", "footnote"):
            state.update(dest="xe", entry=Text(most=MAX_NAME), see=False)
            return
        if dest == "xe":
            if word == "txe":  # "see ...": the entry has no place of its own
                for around in (*self.stack, state):
                    if around["dest"] == "xe":
                        around["see"] = True
                state["skip"] = True
            elif word == "rxe":
                state["skip"] = True
            return
        if word == "formfield" and dest == "fldinst":
            state.update(dest="formfield", form=[None, None, 0, []])
            return
        if dest in ("formfield", "choice"):
            form = state["form"]
            if word == "ffl" and dest == "formfield" and len(form[3]) < word_fields.MAX_ITEMS:
                form[3].append(Text(most=MAX_NAME))
                state["dest"] = "choice"
            elif word in ("fftype", "ffres", "ffdefres"):
                form[("fftype", "ffres", "ffdefres").index(word)] = arg
            elif star:
                state["skip"] = True
            return
        if word in SKIPPED or star and word not in ("shppict", "bkmkstart", "fldinst", "footnote", "cs", "ds"):
            state["skip"] = True
            return
        if dest == "fonttbl" or dest == "fonttbl-entry":
            if word == "f" and arg is not None:
                self.font_now = arg if len(self.fonts) + len(self.font_names) < 2 * MAX_ENTRIES else 0
                state["dest"] = "fonttbl-entry"
            elif word == "fcharset" and arg is not None and self.font_now is not None:
                codec = CHARSETS.get(arg)
                if codec:
                    self.fonts[self.font_now] = codec
            elif word == "cpg" and arg and self.font_now is not None:
                self.fonts[self.font_now] = codepage(arg)
            return
        if dest == "stylesheet":
            self.style_now = {"num": 0, "kind": "s", "name": Text(most=MAX_NAME), "outline": None}
            state["dest"] = dest = "stylesheet-entry"
        if dest == "stylesheet-entry":
            if word == "s" and arg is not None:
                self.style_now.update(num=arg, kind="s")
            elif word in ("cs", "ds", "ts"):
                self.style_now["kind"] = word
            elif word == "outlinelevel" and arg is not None:
                self.style_now["outline"] = arg
            return
        handler = DESTINATIONS.get(word)
        if handler:
            handler(self, arg)
            return
        if word == "bkmkstart":
            state["dest"] = "bookmark"
            state["bookmark"] = Text(most=MAX_NAME)
            return
        if dest in ("info", "fldinst", "bookmark"):
            return
        if dest == "pict":
            pict = state["pict"]
            if word in SHOWN_PICTURE and arg is not None:
                pict[word] = arg
                return
            if word in ("pngblip", "jpegblip", "emfblip", "wmetafile", "macpict", "dibitmap", "wbitmap",
                        "pmmetafile"):
                pict["kind"] = word
            return
        self.format(word, arg)

    def format(self, word, arg):
        state, para = self.state, self.para
        on = arg is None or arg != 0
        if self.left_out() and (word == "line" or word in SYMBOLS or word == "par" and not state["hidden"]):
            return  # a deleted end of a paragraph joins it with the next one
        if word == "par":
            self.end_paragraph(whole=True)
        elif word == "sect":
            self.end_section()
        elif word == "sectd":
            self.first_page, self.new_page, self.numbers, self.part_page = False, True, NUMBERING, {}
        elif word in ("sbknone", "sbkcol"):
            self.new_page = False
        elif word in ("sbkpage", "sbkeven", "sbkodd"):
            self.new_page = True
            self.numbers = {**self.numbers, "side": word[3:] if word != "sbkpage" else ""}
        elif word == "ftnalt" and state["dest"] == "footnote" and self.notes:
            self.ends[self.notes[-1][0]] = len(self.sections)
        elif word in END_FORMS:
            self.end_form = END_FORMS[word]
        elif word.replace("saftn", "aftn") in END_FORMS:
            self.numbers = {**self.numbers, "ends": END_FORMS[word.replace("saftn", "aftn")]}
        elif word in ("aendnotes", "aenddoc"):
            self.end_places = word == "aendnotes"
        elif word in ("aftnrestart", "aftnrstcont"):
            self.ends_again = word == "aftnrestart"
        elif word in ("saftnrestart", "saftnrstcont"):
            self.numbers = {**self.numbers, "ends again": word == "saftnrestart"}
        elif word in PAGE_FORMATS:
            self.numbers = {**self.numbers, "form": PAGE_FORMATS[word]}
        elif word in ("pgnrestart", "pgncont"):
            self.numbers = {**self.numbers, "again": word == "pgnrestart"}
        elif word == "pgnstarts" and arg is not None:
            self.numbers = {**self.numbers, "start": arg}
        elif word in PART_PAGE and arg is not None:
            self.part_page[PART_PAGE[word]] = arg
        elif word in self.page and arg is not None:
            self.page[word] = arg
        elif word == "pard" and state["list"]:
            pass  # LibreOffice has it in the number, after the style of the paragraph; it is about the number only
        elif word == "pard":
            self.para = self.new_para()
        elif word == "plain":
            state.update(b=False, i=False, u=False, s=False, sup=False, sub=False, deleted=False, moved=False, hidden=False,
                         **NO_LOOK, **NO_LETTERS)
        elif word == "b":
            state["b"] = on
        elif word == "i":
            state["i"] = on
        elif word in UNDERLINES:
            state.update(u=on, under=UNDERLINES[word])
        elif word == "caps":
            state["caps"] = on
        elif word == "expndtw" and arg is not None:
            state["apart"] = arg / 20
        elif word == "ulnone":
            state["u"] = False
        elif word in ("strike", "striked"):
            state["s"] = on
        elif word == "deleted":  # with Track Changes
            state["deleted"] = on
        elif word == "mvf":  # moved away from here
            state["moved"] = on
        elif word == "v":
            state["hidden"] = on
        elif word == "super":
            state.update(sup=on, sub=False)
        elif word == "sub":
            state.update(sub=on, sup=False)
        elif word in ("up", "dn"):  # by some points: said of pictures only, such as those of formulas
            state["down"] = (6 if arg is None else max(-1000, min(arg, 1000))) / (2 if word == "dn" else -2)
        elif word == "nosupersub":
            state.update(sup=False, sub=False)
        elif word == "f" and arg is not None:
            state["font"] = state["face"] = arg
        elif word == "uc" and arg is not None:
            state["uc"] = max(0, arg)
        elif word == "s" and arg is not None:
            para["style"] = arg
        elif word == "outlinelevel" and arg is not None:
            para["outline"] = arg
        elif word in ("qc", "qr", "qj", "ql"):
            para["align"] = {"qc": "center", "qr": "right", "qj": "", "ql": ""}[word]
            para["left"], para["both"] = word == "ql", word == "qj"
        elif word in ("rtlpar", "ltrpar"):
            para["rtl"] = word == "rtlpar"
        elif word in ("li", "fi", "ri", "sb", "sa", "sl", "slmult") and arg is not None:
            para[word] = arg
        elif word in ("sbauto", "saauto") and arg:
            para[word[:2]] = 280
        elif word in TAB_KINDS:
            kind, leader = para["tab"]
            para["tab"] = (TAB_KINDS[word], leader) if word[1] == "q" else (kind, TAB_KINDS[word])
        elif word == "tx" and arg is not None:
            if len(para["tabs"]) < 40:
                para["tabs"] += (arg / 20, *para["tab"]),
            para["tab"] = "l", ""
        elif word == "dropcapli" and arg:
            para["drop"] = True
        elif word == "contextualspace":
            para["close"] = on
        elif word == "pagebb":
            para["page"] = on
        elif word == "page":
            if self.wanted and self.target is self.blocks and not para["intbl"] and not state["discard"] and not self.left_out():
                self.segments.add("page")
        elif word == "intbl":
            para["intbl"] = True
        elif word == "itap" and arg is not None:
            para["intbl"] = arg > 0
            para["itap"] = max(1, min(arg, extras.MAX_NESTED))
        elif word == "cell":
            self.end_cell()
        elif word == "nestcell" and self.nests():
            self.end_paragraph(whole=True)
            self.at_depth(self.para["itap"])
            table = self.inner[-1]
            table[1].append(table[2])
            table[2] = []
            self.spend()
        elif word == "nestrow":
            if self.inner:
                table = self.inner[-1]
                table[0].append((table[1], self.cells_def.flags()))
                self.spend()
                table[1] = []
        elif word == "nestcell":
            # A cell of a table inside a table cell: FB2 has no tables in tables, so its text becomes
            # a paragraph of the outer cell, in order.
            had = self.para["intbl"]
            self.para["intbl"] = True
            self.end_paragraph()
            self.para["intbl"] = had
        elif word == "row":
            self.end_row()
        elif word == "trowd":
            self.cells_def = RowCells(self)
        elif word == "clmrg":
            self.cell_flags()[0] = True
        elif word == "clvmrg":
            self.cell_flags()[1] = True
        elif word in ("clvertalc", "clvertalb"):
            self.cell_flags()[4] = "center" if word[-1] == "c" else "bottom"
        elif word == "cellx":
            horizontal, vertical, color, lines, place = self.cell_flags()
            self.cells_def.add((horizontal, vertical, arg or 0, color, lines, place))
            self.pending_flags = None
        elif word in ("trqc", "trqr"):
            self.cells_def.row["place"] = "center" if word == "trqc" else "right"
        elif word in ("trrh", "trleft") and arg is not None:
            self.cells_def.row[word] = arg
        elif word == "line":
            self.segments.add("br")
        elif word in SYMBOLS:
            if word == "tab" and state["figures"] and state["dest"] in ("text", "footnote"):
                self.para["figures"] = True  # the page number after the tab will be left out
                self.add_text("\t")
            elif word == "tab" and state["dest"] in ("text", "footnote") and not state["label"] and self.in_code():
                self.add_text(" " * 4)
            elif word == "tab" and self.wanted and state["dest"] in ("text", "footnote") and not state["label"]:
                if not state["discard"] and not self.left_out():
                    self.segments.add("tab", self.text_formats()[0], state["link"])
            else:
                self.add_text(SYMBOLS[word])
        elif word in ("ls", "ilvl") and arg is not None:
            para[word] = arg
        elif word in BORDERS or word.startswith(OTHER_BORDERS):
            self.side_now = BORDERS.get(word, ())
            self.edge_now = ["single", 10, None] if self.side_now else None
            para["borders"] = {**para["borders"], **dict.fromkeys(self.side_now, self.edge_now)}
            if word.startswith(("clbrdr", "trbrdr")) and word[6:] in CELL_SIDES and self.wanted:
                lines = self.cell_flags()[3] if word[0] == "c" else self.cells_def.row["lines"]
                self.edge_now = lines[CELL_SIDES[word[6:]]] = ["none", 10, None]
        elif word in PAGE_BORDERS:
            self.side_now, self.edge_now = (), ["single", 10, None]
            self.part_page["border"] = {**self.part_page.get("border", {}), PAGE_BORDERS[word]: self.edge_now}
        elif word in ("bordersurhdr", "bordersurftr"):
            self.border_round_heads = True
        elif word == "pgbrdropt" and arg is not None:
            self.part_page["around"] = arg
        elif word in ("brdrnone", "brdrnil"):
            para["borders"] = {side: line for side, line in para["borders"].items() if side not in self.side_now}
        elif word == "brdrw" and self.edge_now and arg is not None:
            self.edge_now[1] = arg
        elif word == "brsp" and self.edge_now and arg is not None:
            self.edge_now[3:] = [arg]
        elif word == "brdrcf" and self.edge_now and arg is not None:
            self.edge_now[2] = arg
        elif word.startswith("brdr") and self.edge_now and word not in ("brdrsh", "brdrframe", "brdrtbl", "brdrsp"):
            self.edge_now[0] = LINE_KINDS.get(word, "single")
        elif word == "titlepg":
            self.first_page = True
        elif word == "hyphauto":
            if arg != 0:
                extras.tell(extras.HYPHENS)
        elif word == "facingp":
            self.even_pages = True
        elif word == "cbpat":
            self.para["ground"] = arg
        elif word == "clcbpat":
            self.cell_flags()[2] = arg
        elif word == "fs" and arg is not None:
            state["size"] = arg / 2
        elif word in ("cf", "highlight", "chcbpat"):
            state[{"cf": "fore", "highlight": "marker", "chcbpat": "back"}[word]] = arg
        elif word == "scaps":
            state["small"] = on
        elif word == "ansicpg" and arg:
            self.codepage = codepage(arg)
        elif word == "deff" and arg is not None:
            self.default_font = arg
        elif word == "lang" and arg in LANGUAGES:
            self.lang_counts[LANGUAGES[arg]] = self.lang_counts.get(LANGUAGES[arg], 0) + 1
        elif word == "mac":
            self.codepage = "mac_roman"
        elif word == "pc":
            self.codepage = "cp437"
        elif word == "pca":
            self.codepage = "cp850"

    def cell_flags(self):
        if self.pending_flags is None:
            self.pending_flags = [False, False, None, {}, None]
        return self.pending_flags

    # ---------- what goes beyond FB2 (see book_extras) ----------
    def picture_word(self, word, dest):
        """Read the control word if it belongs to the properties of a picture, each a name and a value."""
        state = self.state
        if dest == "pict" and word == "picprop":
            state.update(dest="picprop", part=None)
        elif dest != "picprop":
            return False
        elif word in ("sn", "sv"):
            state["part"] = word
            if word == "sn":
                state["pict"]["name"] = ""
        return True

    def beyond(self, word, arg, dest):
        """Read the control word if it belongs to what only some results can hold; False if it is an ordinary one."""
        state = self.state
        if dest == "annotation":
            comment = state["comment"]
            if word in ("atnref", "atndate"):
                state["part"] = word
            elif word in ("par", "line"):
                comment["lines"].append(Text())
                self.spend()
            elif word in ("pict", "footnote", "field"):
                state["skip"] = word != "field"
            else:
                return word not in ("fldinst", "uc", "f") and word not in SYMBOLS and word not in SKIPPED
            return True
        if dest == "colortbl":
            if word in ("red", "green", "blue") and arg is not None:
                color = self.color_now or [0, 0, 0]
                color[("red", "green", "blue").index(word)] = max(0, min(arg, 255))
                self.color_now = color
            return True
        if dest not in ("text", "footnote"):
            return False
        if state["in_head"]:
            if word == "chpgn" or word == "fldrslt" and state["field"] is not None and state["field"].page:
                if word == "fldrslt":
                    state["number"] = state["field"]
                elif not self.left_out():
                    self.segments.add("field", ("page",), self.text_formats()[0])
                return True
            if word in ("footnote", "annotation", "atrfstart", "atrfend", "atnauthor") or word in HEADS:
                state["skip"] = True
                return True
            if word in NOT_IN_HEADS or word in PAGE_FORMATS or word in PART_PAGE or word in self.page:
                return True
        if word == "colortbl":
            state["dest"] = "colortbl"
        elif word in HEADS and extras.heads_wanted():
            if HEADS[word] in self.own_heads:
                state["skip"] = True
            else:
                self.own_heads.add(HEADS[word])
                self.begin_head(HEADS[word])
        elif word in ("atrfstart", "atrfend", "atnauthor", "annotation") and extras.holds("comments"):
            if self.left_out() or state["discard"]:
                state["skip"] = True
            elif word == "annotation":
                state["dest"] = "annotation"
                state["part"] = None
                state["comment"] = {"lines": [Text()], "atnref": Text(most=MAX_NAME), "atndate": Text(most=MAX_NAME)}
            elif word == "atnauthor":
                state["dest"] = "atnauthor"
                self.comment_author = Text(most=MAX_NAME)
            else:
                state.update(dest="atrf", at=word.removeprefix("atrf"), ref=Text(most=MAX_NAME))
        elif word in ("listtext", "pntext"):
            state["label"] = state["list"] = True
        elif word == "nesttableprops" and self.nests():
            state["outer_cells"] = self.cells_def
            self.cells_def, self.pending_flags = RowCells(self), None
        elif word == "nonesttables" and self.nests():
            state["skip"] = True
        else:
            return False
        return True

    def end_section(self):
        """A part of the document ends here, and with it a paragraph."""
        self.end_paragraph()
        if self.target is not self.blocks or not self.wanted:
            return
        self.end_table()
        self.spend()
        self.sections.append((dict(self.heads), self.first_page, self.new_page, self.numbers, self.page_shape()))
        self.own_heads = set()
        self.blocks.append(("part", len(self.sections)))

    def page_shape(self):
        """Whether the pages of this part are wider than high, the columns of their text, their extras.Paper and the lines round them."""
        page = {**self.page, **self.part_page}
        page["margl"] += page["gutter"]
        around = page.get("around", 0)
        border = extras.Border.of(
            {side: (extras.edge(kind, size / 20, self.color_of(colour)), (space[0] if space else 0) / 20)
             for side, (kind, size, colour, *space) in page.get("border", {}).items()},
            "page" if around >> 5 & 7 == 1 else "text", {1: "first", 2: "others"}.get(around & 7, "all"))
        paper = extras.Paper.of(*(page.get(name, 720) / 20 for name in (
            "paperw", "paperh", "margl", "margr", "margt", "margb", "headery", "footery")))
        return page["paperw"] > page["paperh"], page.get("cols", 1), paper, border and border.on_page(
            None if self.border_round_heads else paper)

    def read_heads(self):
        """Take the headers and footers of the parts into the book: {number of a part, counted from 0: what stands for
        its beginning}, for those that have others than the part before them."""
        found, marks = extras.Heads(self.pictures.extras), {}
        for n, (heads, first, new_page, numbers, shape) in enumerate([
                *self.sections, (self.heads, self.first_page, self.new_page, self.numbers, self.page_shape())]):
            shown, room = {}, self.text_room(shape)
            for page in ["default"] + ["first"] * first + ["even"] * self.even_pages:
                for kind in ("header", "footer"):
                    head = heads.get((kind, page))
                    if head is not None and room not in head:
                        head[room] = extras.html_lines(copy.deepcopy(head[None]), room, self.base_css())
                    shown[kind, page] = head[room] if head is not None else []
            mark = found.section(shown, new_page, extras.Pages.of(
                numbers["form"], numbers["start"] if numbers["again"] else None, numbers["side"], *shape, extras.note_words(
                    numbers["ends"] if numbers["ends"] != self.end_form else "", self.end_places,
                    self.ends_again if numbers["ends again"] is None else numbers["ends again"]) if self.ends else ""))
            if mark:
                marks[n] = mark
        self.too_many_heads = found.full
        return marks

    def text_room(self, shape):
        """How wide the text is on the pages of a part of the document, in points. shape: what page_shape gave for it."""
        paper = shape[2]
        return paper.width - paper.left - paper.right if paper else (self.page["paperw"] - self.page["margl"] - self.page["margr"]) / 20

    OF_A_HEAD = ("target", "blocks", "segments", "para", "table", "row", "cell", "inner", "cells_def", "pending_flags", "boxes",
                 "beside", "loose", "lines", "drawn", "before", "look_counts")

    def begin_head(self, place):
        """A header or footer begins: it is read as a page of its own. place: (kind, page)."""
        self.state.update(in_head=True, dest="text", field=None, link=None, b=False, i=False, u=False, s=False, sup=False, sub=False,
                          **NO_LOOK, **NO_LETTERS)
        self.outside_head = {name: getattr(self, name) for name in self.OF_A_HEAD}
        self.blocks = self.target = []
        self.heads[place] = {None: self.blocks}
        self.segments, self.para = Segments(self.count_pieces), self.new_para()
        self.table = self.row = self.cell = self.pending_flags = self.before = None
        self.inner, self.cells_def, self.boxes, self.beside, self.loose = [], RowCells(self), [], [], []
        self.lines, self.drawn, self.look_counts = extras.LineFinder(), 0, {}

    def end_head(self):
        self.end_paragraph()
        self.end_table()
        for name, value in self.outside_head.items():
            setattr(self, name, value)

    def end_head_shape(self, shape):
        """A drawing in a header or footer has been read: its pictures and its text join the others."""
        edges = self.edges
        shape.look()
        size = [abs(edges.get(b, 0) - edges.get(a, 0)) / 20 for a, b in (("shpleft", "shpright"), ("shptop", "shpbottom"))]
        boxes, self.boxes[edges["before"]:] = self.boxes[edges["before"]:], []
        if shape.hidden:
            return
        pictures = edges.get("logos", [])
        done = self.draw(shape, size)
        if done is not None:
            pictures, boxes = [("img", *done)], []
        for _, name, look, alt in pictures:
            size = [extras.points(length) for length in re.findall(r"(?:width|height): ([^;]+)", look)]
            if len(size) < 2:
                continue
            place = ()
            a_line = size[0] >= 100 and size[1] <= 10  # one that is drawn above the words, not in their line
            if (not self.in_line or a_line) and all(edge in edges for edge in EDGES):
                page = {**self.page, **self.part_page}
                sheet = [page[name] / 20 for name in ("paperw", "paperh", "margl", "margr", "margt", "margb")]
                over = {"0": "text", "1": "page", "2": "text", "3": "text"}.get(edges.get("posrelh")) or \
                    ("page" if edges.get("from") == "shpbxpage" else "text")
                under = {"0": "text", "1": "page", "2": "par", "3": "par"}.get(edges.get("posrelv")) or \
                    {"shpbypage": "page", "shpbymargin": "text"}.get(edges.get("from down"), "par")
                place = extras.logo_place(
                    sheet, size, (over, {"1": "left", "2": "center", "3": "right", "4": "left", "5": "right"}.get(edges.get("posh"), ""),
                                  edges["shpleft"] / 20),
                    (under, {"1": "top", "2": "center", "3": "bottom"}.get(edges.get("posv"), ""), edges["shptop"] / 20),
                    {1: "line", 2: "square", 4: "square", 5: "square"}.get(edges.get("shpwr"), ""),
                    tuple(abs(edges[b] - edges[a]) / 20 for a, b in (("shpleft", "shpright"), ("shptop", "shpbottom"))) if shape.said else None)
            logo = extras.Logo.of(name, alt, *size, *place)
            if logo is not None:
                gain, black = (shape.props.get(key, "").strip() for key in ("pictureContrast", "pictureBrightness"))
                self.segments.add("logo", logo.paler(self.pictures.paler, *(
                    int(value) / 65536 if re.fullmatch(r"-?\d{1,9}", value) else usual for value, usual in ((gain, 1), (black, 0)))))
        if any("".join(el.itertext()).strip() or next(el.iter("img", extras.FIELD), None) is not None for el in boxes):
            self.boxes += boxes

    def text_beyond(self, text):
        """Take the text of a part that beyond() reads; False if it is ordinary text."""
        state = self.state
        dest = state["dest"]
        if dest == "annotation":
            comment = state["comment"]
            if state["part"]:
                comment[state["part"]].add(text)
            else:
                comment["lines"][-1].add(text)
        elif dest == "atrf":
            state["ref"].add(text)
        elif dest == "atnauthor":
            self.comment_author.add(text)
        elif dest == "colortbl":
            for _ in range(min(text.count(";"), MAX_ENTRIES - len(self.colors))):
                self.colors.append("#%02x%02x%02x" % tuple(self.color_now) if self.color_now else None)
                self.color_now = None
        elif dest == "fonttbl-entry":
            if len(self.font_names.get(self.font_now, "")) < 100:
                self.font_names[self.font_now] = self.font_names.get(self.font_now, "") + text
        elif state["label"] and dest in ("text", "footnote"):
            if not state["discard"] and not self.left_out():
                self.segments.add("label", text)
        else:
            return False
        return True

    def comment_number(self, ref):
        """The number in the book of the comment that the file calls ref. Its text follows later in the file."""
        if ref not in self.comment_numbers:
            if len(self.comment_numbers) >= extras.MAX_COMMENTS:
                return 0
            self.comment_numbers[ref] = self.pictures.extras.comment("", "", [])
        return self.comment_numbers[ref]

    def end_comment(self, comment):
        ref = str(comment["atnref"]).strip() or f"-{len(self.comment_numbers)}"
        number = self.comment_number(ref)
        if not number:
            self.pictures.extras.skipped += 1
        if not number or number in self.filled:
            return
        date, value = "", str(comment["atndate"]).strip()
        if re.fullmatch(r"\d{1,10}", value) and int(value):  # its parts in the bits of one number
            value = int(value)
            date = (f"{1900 + (value >> 20 & 0x1FF)}-{value >> 16 & 15:02d}-{value >> 11 & 31:02d}T"
                    f"{value >> 6 & 31:02d}:{value & 63:02d}:00")
        # The number is there already, for the marks before it.
        self.pictures.extras.set_comment(number, str(self.comment_author).strip(), date,
                                         [str(line).strip() for line in comment["lines"]])
        self.filled.add(number)
        self.segments.add("mark", "here", number)

    def in_code(self):
        """True if the text being read is in a typewriter font, which marks program code; not in headers and footers, and
        not the bullet of a list item (Word's "o" is in Courier New)."""
        state = self.state
        face = state["face"] if state["face"] is not None else self.default_font
        return not state["in_head"] and not state["list"] and extras.is_typewriter(self.font_names.get(face))

    def look(self):
        """The look of the text being read as a style sheet says it, or ""."""
        state = self.state
        found = []
        face = state["face"] if state["face"] is not None else self.default_font
        size = state["size"] or 12
        name = extras.family(self.font_names.get(face, "").strip().rstrip(";"))
        name = None if symbol_fonts.is_one(name) else name
        if name:
            found.append(f"font-family: '{name}'")
        found.append(f"font-size: {size:g}pt")
        fore = self.color_of(state["fore"])
        if fore:
            found.append(f"color: {fore}")
        back = self.color_of(state["marker"]) or self.color_of(state["back"])
        if back:
            found.append(f"background-color: {back}")
        if state["small"]:
            found.append("font-variant: small-caps")
        return "; ".join(found)

    def color_of(self, number):
        return self.colors[number] if number is not None and 0 < number < len(self.colors) else None

    def base_css(self):
        """The font and size of most of the text."""
        if not self.look_counts:
            return ""
        return max(self.look_counts, key=self.look_counts.get)

    def nests(self):
        return self.wanted and self.in_table()

    def at_depth(self, depth):
        """Close the inner tables deeper than depth (1: the table of the text itself) and begin those missing."""
        while len(self.inner) > depth - 1:
            rows, row, cell = self.inner.pop()
            if cell:
                row.append(cell)
            if row:
                rows.append((row, Flags()))
            table = self.table_element(rows)
            if len(table):
                (self.inner[-1][2] if self.inner else self.cell).append(table)
        while len(self.inner) < depth - 1:
            self.inner.append([[], [], []])

    def side(self):
        """The alignment of the paragraph, if it is not the side where its lines start."""
        return "left" if self.para["rtl"] and self.para["left"] else self.para["align"]

    def layout(self, item):
        """The look of the paragraph, as extras.par_look gives it. The places of the item of a list are those of the list."""
        para = self.para
        align = self.side() or para["both"] * "justify" or ("" if para["rtl"] else "left")
        line = abs(para["sl"]) / 20
        line = 1 if not line or not para["slmult"] and 0 < para["sl"] < 280 else line / 12 if para["slmult"] else (line,)
        places = {} if item else {"left": para["li"] / 20, "first": para["fi"] / 20, "tabs": para["tabs"]}
        look = extras.par_look(align, right=para["ri"] / 20, before=para["sb"] / 20, after=para["sa"] / 20, line=line,
                               back=self.color_of(para["ground"]), **places)
        last, own = self.before or (None, {})
        if own.get("style") == para["style"] and extras.holds("space"):  # no room between neighbours of one style
            if para["close"]:
                look = extras.joined(look, "margin-top:0pt")
            if own["close"] and last.get(extras.STYLE):
                last.set(extras.STYLE, extras.joined(last.get(extras.STYLE), "margin-bottom:0pt"))
        return look

    def par_look(self):
        para = self.para
        return "; ".join(part for part in (
            f"text-align: {self.side()}" if self.side() else "",
            f"margin-left: {para['li'] / 20:g}pt" if para["li"] else "",
            f"text-indent: {para['fi'] / 20:g}pt" if para["fi"] else "") if part)

    def list_label(self, segments):
        """Take the bullet or number out of segments: (its text, its place in a list or None)."""
        label = "".join(seg[1] for seg in segments if seg[0] == "label")
        if not label:
            return "", None
        item = extras.from_label(label, self.para["ilvl"] or extras.level_by_name([self.style_of()[0] or ""]), f"r{max(0, self.para['ls'])}")
        return (label.strip() + " " if item else label), item

    def symbol(self, ch):
        if self.state["skip"]:
            return
        if ch in "\\{}":
            self.add_text(ch)
        elif self.state["dest"] == "xe" and ch == ":":  # between an entry of the index and one below it
            self.state["entry"].add(":")
        elif ch == "~":
            self.add_text("\u00a0")
        elif ch == "_":
            self.add_text("\u2011")
        elif ch == "-":
            pass  # a place where a word may be broken
        elif ch == "*":
            self.state["star"] = True
        elif ch in "\r\n":
            self.format("par", None)
        elif ch == "\t":
            self.add_text(" ")

    # ---------- drawings ----------
    def shape(self, word, arg):
        """Read the control word of a drawing: its text and its picture are kept."""
        state = self.state
        if state["dest"] != "shape":
            if state["dest"] not in ("text", "footnote") or self.left_out() or state["discard"]:
                state["skip"] = True
                return
            state.update(dest="shape", shape={"name": "", "part": "", "value": ""}, tree=old_shapes.Shape(), box=False)
            self.in_line = False
            self.edges = {"before": len(self.boxes), "old": word == "do", "head": state["in_head"]}
        elif word in ("shp", "shpgrp"):  # a shape in a group
            group, state["tree"] = state["tree"], old_shapes.Shape(name="part")
            group.inside = group.inside or []
            if len(group.inside) < MAX_IN_GROUP:
                group.inside.append(state["tree"])
        elif word in EDGES and arg is not None:
            self.edges[word] = arg
            if word == "shpbottom":  # what stands on the line goes up from it, and not down beside the text
                self.in_line = arg <= 0
        elif word in ("shpwr", "shpwrk") and arg is not None:
            self.edges[word] = arg
        elif word in ("shpbxpage", "shpbxmargin", "shpbxcolumn"):
            self.edges["from"] = word
        elif word in ("shpbypage", "shpbymargin", "shpbypara"):
            self.edges["from down"] = word
        elif word == "sp":  # one of its properties: a name and a value
            state["shape"] = {"name": "", "part": "", "value": ""}
        elif word in ("sn", "sv"):
            state["shape"]["part"] = word
        elif word == "pict" and state["shape"]["name"] == "pib":  # the picture that it shows
            self.dest_pict(None)
        elif word in ("shptxt", "dptxbxtext"):
            self.around.append((self.target, self.segments, self.para, self.table, self.row, self.cell, self.inner,
                                self.cells_def, self.pending_flags, self.boxes))
            self.apart, self.drawn_apart = extras.LineFinder(), 0
            self.target, self.segments, self.para, self.boxes = [], Segments(self.count_pieces), self.new_para(), []
            self.table = self.row = self.cell = self.pending_flags = None
            self.inner, self.cells_def = [], RowCells(self)
            state.update(dest="footnote", box=True, b=False, i=False, u=False, s=False, sup=False, sub=False, **NO_LOOK, **NO_LETTERS)
        elif word in SKIPPED or word in ("pict", "footnote", "fonttbl", "stylesheet", "info"):
            state["skip"] = True

    def end_box(self):
        """The text of a text box is read: put it aside until the paragraph around the box ends."""
        self.end_paragraph()
        self.end_apart()
        found = self.target
        (self.target, self.segments, self.para, self.table, self.row, self.cell, self.inner, self.cells_def,
         self.pending_flags, self.boxes) = self.around.pop()
        self.boxes += found
        self.state["tree"].text = found

    def end_shape(self, shape):
        """A drawing has been read: the texts and pictures in it are in boxes. If it says more than they do, a picture of
        it takes their place."""
        edges = self.edges
        shape.look()
        own = self.boxes[edges["before"]:] if not self.in_line else []
        size = [abs(edges.get(b, 0) - edges.get(a, 0)) / 20 for a, b in (("shpleft", "shpright"), ("shptop", "shpbottom"))]
        if edges["old"] or self.para["intbl"] and self.state["dest"] == "footnote":
            return
        done = self.draw(shape, size)
        if done is None and shape.said and shape.inside is None and not shape.hidden:
            self.boxes.append(paragraph_element([("text", shape.said, frozenset("b"), None)], budget=self.budget))
            return
        if done is not None:
            self.boxes[edges["before"]:] = []
            self.beside = [one for one in self.beside if one[0] is not edges]
            if self.in_line:
                self.segments.add("img", *done)
                return
            edges["pictures"] = 1
            own = [paragraph_element([("img", *done)], budget=self.budget)]
            self.boxes += own
            if self.wanted and self.target is self.blocks:
                self.beside.append((edges, own[0]))
        if self.in_line or shape.hidden or any(old_shapes.PICTURE in part.props for part in shape.all()):
            return
        shape.place = [edges.get(edge, 0) / 20 for edge in ("shpleft", "shptop", "shpright", "shpbottom")]
        if len(self.loose) < MAX_IN_GROUP:
            self.loose.append((shape, edges, own, len(self.around)))

    def draw(self, shape, size):
        """(name, size, text) of the picture of the shapes in the book, or None."""
        try:
            done = old_shapes.draw(shape, size, lambda number: self.file_data[number - 1] if 0 < number <= len(self.file_data) else None,
                                   self.state["in_head"])
        except DrawingError:
            return None
        name = self.pictures.add(done.data, "drawing", drawn=done) if done else None
        if not name:
            return None
        self.spend()
        return name, f"width: {done.width:g}pt; height: {done.height:g}pt" if self.wanted else "", done.text

    def draw_together(self):
        """Loose shapes of one paragraph that make a scheme, boxes with lines between them, become one picture."""
        loose, self.loose = self.loose, []
        base = [{edges.get("from"), edges.get("from down")} for _, edges, _, _ in loose]
        kinds = [old_shapes.KINDS.get(part.kind, "") for shape, *_ in loose for part in shape.all()]
        if len(loose) < 3 or any(one != base[0] for one in base) or not old_shapes.is_scheme(
                kinds, all(extras.is_rule(place[2] - place[0], place[3] - place[1]) for place in (shape.place for shape, *_ in loose))):
            return
        room = [pick(shape.place[k] for shape, *_ in loose) for k, pick in enumerate((min, min, max, max))]
        size = room[2] - room[0], room[3] - room[1]
        done = self.draw(old_shapes.Shape(inside=[shape for shape, *_ in loose], room=room), size) if max(size) < 1500 else None
        if done is None:
            return
        gone = {id(el) for _, _, own, _ in loose for el in own}
        self.boxes = [el for el in self.boxes if id(el) not in gone] + [paragraph_element([("img", *done)], budget=self.budget)]
        self.beside = [one for one in self.beside if id(one[1]) not in gone]

    def end_apart(self):
        """The text of a note or a text box has come to its end."""
        line = self.apart.paragraph() if self.wanted else None
        if line:
            self.rules += [(el, line) for el in self.target[-1:]]
        self.apart, self.drawn_apart = extras.LineFinder(), 0

    def side_of(self, edges):
        """The side on which the picture of a drawing with these edges stands, if the text flows round it; else None."""
        if edges.get("shpwr") not in (2, 4, 5) or not all(edge in edges for edge in EDGES) or edges.get("pictures") != 1:
            return None
        page = {**self.page, **self.part_page}
        margin = page["margl"]
        room = (page["paperw"] - margin - page["margr"]) / 20 / max(1, min(page.get("cols", 1), 19))
        align = {"1": "left", "2": "center", "3": "right", "4": "inside", "5": "outside"}.get(edges.get("posh"))
        if edges.get("shpwrk") in (1, 2):  # the text stands on this side of it
            align = {1: "right", 2: "left"}[edges["shpwrk"]]
        start = edges["shpleft"] - (margin if edges.get("from") == "shpbxpage" else 0)
        return extras.side_of(align, start / 20, (edges["shpright"] - edges["shpleft"]) / 20, room)

    # ---------- destinations ----------
    def dest_fonttbl(self, arg):
        self.state["dest"] = "fonttbl"

    def dest_stylesheet(self, arg):
        self.state["dest"] = "stylesheet"

    def dest_info(self, arg):
        self.state["dest"] = "info"

    def dest_footnote(self, arg):
        if self.left_out():
            self.state["skip"] = True
            return
        if self.state["dest"] == "footnote":
            self.add_text(" ")
            return  # a note inside a note, which Word does not have: its text stays in the note around it
        self.state["dest"] = "footnote"
        self.state.update(b=False, i=False, u=False, s=False, sup=False, sub=False, **NO_LOOK, **NO_LETTERS)
        number = len(self.notes) + 1
        self.notes.append((number, []))
        self.spend()
        for piece in reversed(self.segments.done if self.segments.run is None else ()):
            if piece[0] != "anchor":
                break
            self.noted[piece[1]] = number
        # A mark typed by hand before the note (such as "*") stands in the place of a number.
        mark = extras.typed_mark(self.segments.drop_mark())
        if mark:
            self.own_marks[number] = mark
        self.segments.add("note", number)
        self.saved_target, self.saved_segments, self.saved_para = self.target, self.segments, self.para
        self.saved_table = [getattr(self, name) for name in self.OF_A_TABLE]
        self.table = self.row = self.cell = self.pending_flags = None
        self.inner, self.cells_def = [], RowCells(self)
        self.target = self.notes[-1][1]
        self.apart, self.drawn_apart = extras.LineFinder(), 0
        self.segments, self.para = Segments(self.count_pieces), self.new_para()

    def dest_pict(self, arg):
        if self.left_out():
            self.state["skip"] = True
            return
        self.state["dest"] = "pict"
        self.state["pict"] = {"kind": None, "hex": Text(), "bin": None, "alt": ""}

    def dest_field(self, arg):
        around, self.state["field"] = self.state["field"], Field()
        self.state["field"].around = around

    def end_field(self, field):
        """The field ends here. One of those that Word works out anew each time gets the text that it shows."""
        instruction = str(field.inst)
        kind = word_fields.name_of(instruction)
        if field.shown or field.word or kind not in word_fields.KINDS or self.state["dest"] not in ("text", "footnote") or \
                self.state["discard"] or self.left_out():
            return
        form = None
        if field.form:
            kind_of_form, chosen, usual, items = field.form
            chosen = usual if chosen in (None, 25) else chosen
            form = word_fields.Form("check", bool(chosen)) if kind_of_form == 1 else \
                word_fields.Form("list", chosen or 0, [str(item) for item in items])
        level = HEADING_STYLE.match(self.style_of()[0] or "") if kind.startswith("AUTONUM") else None
        for piece in field_segments(self.shown_fields.parts(instruction, form, int(level[1]) if level else 0),
                                    self.text_formats()[0], self.state["link"], self.pictures):
            self.segments.text(*piece[1:]) if piece[0] == "text" else self.segments.add(*piece)
        while field is not None:
            field.shown, field = True, field.around

    def index_mark(self, levels):
        """The place that an entry of the index stands for."""
        if levels and self.index is not None and not self.left_out_text():
            if self.index_place is None:
                self.index_place = f"_IndexPlace{self.index.count + 1}"
                self.segments.add("anchor", self.index_place)
            self.index.add(levels, self.index_place)

    def left_out_text(self):
        """True in text that is moved or deleted; an entry of the index is always hidden."""
        return self.state["moved"] or self.state["deleted"] and not fb2_changes.kept()

    def dest_fldinst(self, arg):
        self.state["dest"] = "fldinst"
        if self.state["field"] is None:
            self.state["field"] = Field()

    def dest_fldrslt(self, arg):
        field = self.state["field"]
        if field is None:
            return
        if field.index:
            self.state["index"] = True
        elif field.figures:
            self.state["figures"] = True
        elif field.toc or field.word:
            self.state["discard"] = True
        elif field.link:
            self.state["link"] = field.link

    @staticmethod
    def dest_info_field(word):
        def handler(self, arg):
            if self.state["dest"] == "info" or self.stack and self.stack[-1]["dest"] == "info":
                self.state["dest"] = "info"
                self.state["info"] = word
            else:
                self.state["skip"] = True
        return handler

    def field_instruction(self, field):
        inst = " ".join(str(field.inst).split())
        field.index = self.index is not None and word_index.is_index(inst)
        again = extras.note_reference(inst)
        m = re.match(r'^HYPERLINK\s+(?:\\l\s+)?"?([^"\s]+)"?(.*)$', inst, re.I)
        if m:
            target = m.group(1)
            if re.search(r'\\l\s+"?' + re.escape(target), inst) or not re.match(r"^[a-z][a-z0-9+.-]*:", target, re.I):
                if not re.match(r"^[a-z][a-z0-9+.-]*:", target, re.I):
                    target = "#" + target.lstrip("#")
            sub = re.search(r'\\l\s+"([^"]+)"', m.group(2))
            if sub and not target.startswith("#"):
                target += "#" + sub.group(1)
            field.link = target
        elif extras.reference(inst):
            field.link = None if self.state["link"] else Reference("#" + extras.reference(inst))
        elif extras.numbered(inst):  # the number of a figure or table, which lists made by LibreOffice lead to
            name = extras.numbered(inst)
            if self.state["dest"] in ("text", "footnote") and (name in self.counted or len(self.counted) < MAX_ENTRIES):
                self.counted[name] = self.counted.get(name, -1) + 1
                self.segments.add("anchor", f"{name}!{self.counted[name]}|sequence")
        elif extras.lists_figures(inst) or extras.lists_style(inst, self.style_of()[0]):
            field.figures = True
        elif re.match(r"^TOC\b", inst, re.I):
            field.toc = self.has_contents = True
            extras.tell(extras.CONTENTS)
        elif extras.reading_field(inst):
            field.word = True
            if self.state["dest"] in ("text", "footnote") and not (self.state["skip"] or self.state["discard"] or self.left_out()):
                word, reading = extras.reading_field(inst)
                self.segments.add("ruby", word, reading, self.text_formats()[0], self.state["link"])
        elif again and again[0] in self.noted and (again[1] or self.state["sup"]):
            field.word = True
            if self.state["dest"] in ("text", "footnote") and not (self.state["skip"] or self.state["discard"] or self.left_out()):
                self.segments.add("note", self.noted[again[0]])
        elif self.index is not None and word_index.WORD.match(inst) and self.state["dest"] in ("text", "footnote"):
            self.index_mark(word_index.entry(inst))
        elif extras.page_field(inst):
            field.page = extras.page_field(inst)

    def picture(self, pict):
        if pict is None or self.state["skip"] or self.state["discard"]:
            return
        if pict.get("line"):
            if not self.state["in_head"]:
                self.draw_line()
            return
        if pict["kind"] not in ("pngblip", "jpegblip", "emfblip", "wmetafile", "dibitmap"):
            self.other_pictures += 1
            return
        data = pict["bin"]
        if data is None:
            hexa = re.sub(r"[^0-9a-fA-F]", "", str(pict["hex"]))
            try:
                data = binascii.unhexlify(hexa[:len(hexa) // 2 * 2])
            except (binascii.Error, ValueError):
                return
        if pict["kind"] == "dibitmap":
            data = fb2_pictures.bitmap(data)
        name, size = self.placed(data, pict)
        if name:
            self.spend()
            size = [f"{side}: {length:g}pt" for side, length in zip(("width", "height"), size) if self.wanted and length]
            if len(size) == 2 and self.state.get("down"):
                size.append(f"vertical-align: {-self.state['down']:g}pt")
            piece = "img", name, "; ".join(size), extras.description(pict["alt"])
            if self.state["dest"] == "shape" and self.edges.get("head"):
                self.edges.setdefault("logos", []).append(piece)
            elif self.state["dest"] == "shape" and not self.in_line and not self.para["intbl"]:
                self.boxes.append(paragraph_element([piece], budget=self.budget))
                if self.wanted and self.target is self.blocks:
                    self.edges["pictures"] = self.edges.get("pictures", 0) + 1
                    self.beside.append((self.edges, self.boxes[-1]))
            else:
                self.segments.add(*piece)

    def placed(self, data, pict):
        """(the name of the picture, its size in points) as the document shows it, cut and turned."""
        goals = [pict.get(goal, 0) if 0 < pict.get(goal, 0) < 100000 else 0 for goal in ("picwgoal", "pichgoal")]
        scales = [max(1, min(pict.get(scale, 100), 1000)) / 100 for scale in ("picscalex", "picscaley")]
        if self.state["dest"] != "shape":
            crop = [pict.get(f"piccrop{side}", 0) / (goals[k % 2] or 1) if goals[k % 2] else 0 for k, side in enumerate("ltrb")]
            size = [goal / 20 * (1 - crop[k] - crop[k + 2]) * scales[k] for k, goal in enumerate(goals)]
            return self.pictures.placed(data, "picture", size if min(size) >= 0 else (0, 0), crop if max(map(abs, crop)) < 0.995 else (0, 0, 0, 0))
        shape = self.state["tree"]
        if len(self.file_data) < MAX_ENTRIES:
            self.file_data.append(data)
            shape.props["pib"] = str(len(self.file_data))
        shape.look()
        alone = [abs(self.edges.get(b, 0) - self.edges.get(a, 0)) / 20 for a, b in (("shpleft", "shpright"), ("shptop", "shpbottom"))]
        crop, turn, flip = old_shapes.changes(shape)
        size = [goal / 20 * scale * max(0, 1 - crop[k] - crop[k + 2]) for k, (goal, scale) in enumerate(zip(goals, scales))]
        if (any(crop) or turn) and min(alone) > 0 and shape.name != "part":
            size = alone[::-1] if old_shapes.sideways(shape) else alone
        return self.pictures.placed(data, "picture", size, crop, turn, flip)

    # ---------- formulas ----------
    def formula_word(self, word, arg, dest):
        """Read the control word if it belongs to a formula made in Word; False if it is another one. The formula is
        put together from the elements that a .docx file has for it."""
        state = self.state
        if word == "mmathPict" or word == "result" and state["object"] == "read":  # a picture of the formula
            state["skip"] = True
            return True
        if word == "objdata" and dest in ("text", "footnote") and not state["discard"] and not self.left_out():
            state.update(dest="objdata", object=[])
            return True
        if dest != "math":
            if word not in ("moMath", "moMathPara") or dest not in ("text", "footnote") or state["discard"] or self.left_out():
                return False
            state.update(dest="math", math=self.formula_part(word[1:], None))
            return True
        el, name = state["math"], word[1:] if word[0] == "m" else ""
        kind = fb2_math.local(el)
        if name in FORMULA_PARTS or name in FORMULA_PROPERTIES:
            if kind.endswith("Pr") or kind in FORMULA_SETTINGS:
                state["skip"] = True
            elif sum(1 for _ in el.iterancestors()) < MAX_FORMULA_DEPTH:
                state["math"] = self.formula_part(name, el)
            else:  # too deep: what it holds goes on where it is, its settings are left out
                state["skip"] = name in FORMULA_PROPERTIES
        elif name in FORMULA_SETTINGS and kind.endswith("Pr"):
            state["math"] = self.formula_part(name, el)
            state["math"].set("{%s}val" % fb2_math.M, "" if arg is None else str(arg))
        elif name in ("nor", "sty", "scr") and kind == "r":
            values = FORMULA_STYLES if name == "sty" else FORMULA_LETTERS if name == "scr" else ("on",)
            props = fb2_math.part(el, "rPr")
            if props is None:
                props = self.formula_part("rPr", el)
            self.formula_part(name, props).set("{%s}val" % fb2_math.M, values[arg if arg and 0 < arg < len(values) else 0])
        elif name and kind.endswith("Pr") or name.endswith("Pr"):  # a setting that changes nothing here
            state["skip"] = True
        else:
            return False
        return True

    def formula_part(self, name, parent):
        """A new element of a formula, inside parent if there is one."""
        self.spend()
        name = "{%s}%s" % (fb2_math.M, name)
        return etree.Element(name) if parent is None else etree.SubElement(parent, name)

    def formula_text(self, text):
        el = self.state["math"]
        kind = fb2_math.local(el)
        if kind in FORMULA_SETTINGS:
            value = el.get("{%s}val" % fb2_math.M)
            if len(value) < 20:
                el.set("{%s}val" % fb2_math.M, value + text.strip())
        elif not kind.endswith("Pr") and not self.left_out():
            if kind != "r":
                if not text.strip():
                    return  # between two parts
                last = next(reversed(el), None)
                el = last if last is not None and last.get("loose") else self.formula_part("r", el)
                el.set("loose", "1")
            part = next(reversed(el), None)
            if part is None or fb2_math.local(part) != "t":
                part = self.formula_part("t", el)
                self.formula_texts[part] = Text()
            self.formula_texts[part].add(text)

    def end_formula(self, el):
        while el.getparent() is not None:
            el = el.getparent()
        for part, text in self.formula_texts.items():
            part.text = str(text)
        self.formula_texts = {}
        self.add_formula(el)

    def end_object(self, parts):
        """A formula made with the Equation Editor or MathType is an embedded object; a picture of it follows."""
        parts = "".join(parts)
        if OBJECT_START not in parts[:2000].lower():
            return
        try:
            el = old_formulas.embedded(binascii.unhexlify(parts[:len(parts) // 2 * 2]))
        except (binascii.Error, ValueError):
            return
        if el is not None and self.add_formula(el):
            self.state["object"] = "read"

    def add_formula(self, el):
        """Put a formula of Word into the text; False if it is empty."""
        pieces = fb2_math.formula(el)
        if not fb2_math.plain(pieces).strip():
            return False
        source = office_math.word_to_mathml(el) if extras.holds("math") else ""
        if not source:
            self.pictures.formulas += fb2_math.is_built(el)
        for _ in pieces:
            self.spend()
        self.segments.add("math", pieces, source, self.state["link"])
        return True

    # ---------- text ----------
    def text_formats(self):
        """(formats, look) of the text that is being read now."""
        state = self.state
        key = tuple(state[k] for k in ("b", "i", "u", "s", "sup", "sub", "deleted", *NO_LETTERS)) + (
            self.in_code(), self.look() if self.looks else "")
        fmt = self.formats.get(key)
        if fmt is None:
            if len(self.formats) > 10_000:
                self.formats.clear()
            fmt = frozenset(k for k in ("b", "i", "u", "s", "sup", "sub") if state[k])
            if state["deleted"]:
                fmt |= {"s"}
            if key[-2]:
                fmt |= {"code"}
            if self.looks:
                fmt |= {("look", key[-1])}
            own = extras.text_look(state["u"] and state["under"], caps=state["caps"], apart=state["apart"]) if self.wanted else None
            if own:
                fmt |= {("own", own[1])}
            self.formats[key] = fmt
        return fmt, key[-1]

    def left_out(self):
        """True inside deleted text that is not kept, hidden text, or text moved to another place."""
        return self.state["moved"] or self.state["hidden"] or self.state["deleted"] and not fb2_changes.kept()

    def add_text(self, text):
        state = self.state
        dest = state["dest"]
        if state["skip"]:
            return
        if CONTROL.search(text):  # signs that no text has: they come from damaged files
            text = CONTROL.sub("", text)
        if self.high is not None:  # the first half of a character, never followed by its second half
            self.high = None
            text = "\ufffd" + text
        if (self.wanted or self.state["label"]) and self.text_beyond(text):
            return
        if dest == "math":
            self.formula_text(text)
        elif dest == "objdata":
            if len(state["object"]) * 100 < MAX_OBJECT:
                state["object"] += re.findall("[0-9a-fA-F]{1,100}", text)
        elif dest == "fldinst":
            state["field"].inst.add(text)
        elif dest == "xe":
            state["entry"].add(text.replace(":", "\\:"))
        elif dest == "choice":
            state["form"][3][-1].add(text)
        elif dest == "pict":
            state["pict"]["hex"].add(text)
        elif dest == "picprop":
            pict = state["pict"]
            if state["part"] == "sn" and len(pict["name"]) < 100:
                pict["name"] += text.strip()
            elif state["part"] == "sv" and pict.get("name") == "wzDescription" and len(pict["alt"]) < 2000:
                pict["alt"] += text
            elif state["part"] == "sv" and pict.get("name") == "fHorizRule" and text.strip() == "1":
                pict["line"] = True  # Word's own line across the page, stored as a picture
        elif dest == "info":
            if state.get("info"):
                self.info[state["info"]].add(text)
        elif dest == "shape":
            if state["shape"]["part"] == "sn" and len(state["shape"]["name"]) < 100:
                state["shape"]["name"] += text.strip()
            elif state["shape"]["part"] == "sv" and len(state["shape"]["value"]) < MAX_VALUE:
                state["shape"]["value"] += text
                state["tree"].props[state["shape"]["name"]] = state["shape"]["value"]
            if state["shape"]["part"] == "sv" and state["shape"]["name"] == "shapeType" and text.strip() in ("1", "20") and \
                    all(edge in self.edges for edge in EDGES) and not state["in_head"]:  # a rectangle, if thin, or a straight line
                left, right, top, bottom = (self.edges[edge] / 20 for edge in EDGES)
                self.draw_line(extras.is_rule(abs(right - left), abs(bottom - top)))
            elif state["shape"]["part"] == "sv" and state["shape"]["name"] in ("posh", "posv", "posrelh", "posrelv"):
                self.edges[state["shape"]["name"]] = text.strip()[:9]
        elif dest == "fonttbl-entry":
            if len(self.font_names.get(self.font_now, "")) < 100:
                self.font_names[self.font_now] = self.font_names.get(self.font_now, "") + text
        elif dest == "bookmark":
            state["bookmark"].add(text)
        elif dest == "stylesheet-entry":
            if self.style_now is not None:
                self.style_now["name"].add(text)
        elif dest in ("text", "footnote"):
            if state["discard"] or self.left_out():
                return
            field = state["field"]
            while field is not None and not field.shown and text.strip():
                field.shown, field = True, field.around
            if state["index"]:
                self.index_line = True
            fmt, look = self.text_formats()
            if state["number"]:  # what the field shows gives way to the number of each page
                if state["number"].page:
                    self.segments.add("field", state["number"].page, fmt)
                    state["number"].page = None
                return
            if self.looks:
                base = "; ".join(look.split("; ")[:2 if look.startswith("font-family") else 1])
                if base in self.look_counts or len(self.look_counts) < MAX_ENTRIES:
                    self.look_counts[base] = self.look_counts.get(base, 0) + len(text)
            self.segments.text(text, fmt, state["link"])

    def spend(self):
        if self.budget is not None:
            self.budget.spend()

    def count_pieces(self, new):
        self.pieces += new
        if self.pieces > MAX_PIECES:
            raise TooManyElements(too_many("The document"))

    # ---------- paragraphs, tables ----------
    OF_A_TABLE = ("table", "row", "cell", "inner", "cells_def", "pending_flags")

    def in_table(self):
        """True if the paragraph being read is in a table that is kept: in the text or in a note, not in a text box."""
        return self.para["intbl"] and self.keeps_tables()

    def keeps_tables(self):
        return self.target is self.blocks or self.wanted and bool(self.notes) and self.target is self.notes[-1][1]

    def style_of(self):
        return self.styles.get(self.para["style"], ("", None))

    def end_paragraph(self, whole=False):
        """The paragraph being read ends here. whole: also if it is empty; otherwise there may have been none."""
        if self.para["drop"] and not self.para["intbl"] and not self.state["in_head"] and self.first_letter is None and \
                (self.segments.done or self.segments.run):
            self.first_letter = [self.target, first_letters(self.segments.take()), self.para["page"]]
            self.para = {**self.para, "drop": False}
            return
        if self.loose and self.loose[0][3] == len(self.around):  # not at the end of a paragraph in a box
            self.draw_together()
        boxes, self.boxes = self.boxes, []
        beside = []
        if self.state["in_head"] and boxes and self.target is self.blocks and not self.segments.done and self.segments.run is None:
            whole = False  # only the text box stands there
        if self.target is self.blocks:
            beside, self.beside = self.beside, []
            line = self.line_before()
            if line:
                if not self.para["intbl"]:
                    self.end_table()
                self.blocks.append(("rule", line))
            in_cell = self.para["intbl"]
            self.lines.drawn, self.drawn = 0 if in_cell else self.drawn, self.drawn if in_cell else 0
        elif self.wanted:
            line = self.line_before(self.apart)
            if line:
                self.rules += [(el, line) for el in self.target[-1:]]
            self.apart.drawn, self.drawn_apart = self.drawn_apart, 0
        before = len(self.blocks)
        self.finish_paragraph(whole)
        if beside and self.target is self.blocks and len(self.blocks) > before and self.blocks[-1][0] == "p" and \
                self.blocks[-1][1].get("class") is None:
            for edges, el in beside:
                side = self.side_of(edges)
                if side and el in boxes:
                    img = next(el.iter("img"))
                    img.set(BESIDE, side)
                    img.set("style", "width: {:g}pt; height: {:g}pt".format(
                        *(max(0, edges[b] - edges[a]) / 20 for a, b in (("shpleft", "shpright"), ("shptop", "shpbottom")))))
                    boxes.remove(el)
                    self.blocks.insert(-1, ("p", el))
        for el in boxes:
            if self.in_table():
                self.put_in_cell(el)
            elif self.target is self.blocks:
                self.end_table()
                self.target.append(("p", el))
            else:
                self.target.append(el)

    def draw_line(self, drawn=True):
        """Note a line across the page that is drawn in the paragraph being read."""
        if self.target is not self.blocks:
            self.drawn_apart += drawn
        else:
            self.drawn += drawn and (self.wanted or not self.para["intbl"])

    def line_before(self, lines=None):
        """The line across the page between the paragraph that ends here and the one before it, or None. lines: the
        LineFinder of a text apart from that of the page."""
        lines = lines or self.lines
        if self.para["intbl"]:
            return lines.paragraph()
        return lines.paragraph({} if self.state["in_head"] else self.borders(), self.para["li"], self.is_heading())

    def is_heading(self):
        """True if the paragraph is a heading, a title or a subtitle."""
        name, outline = self.style_of()
        level = self.para["outline"] if self.para["outline"] is not None else outline
        return level is not None and 0 <= level < 9 or any(
            style.match(name or "") for style in (HEADING_STYLE, TITLE_STYLE, SUBTITLE_STYLE))

    def frame(self):
        """The sides on which the paragraph has a line, with these lines, that belongs to its look, not to the page (see line_before)."""
        sides = {side: line for side, line in self.borders().items() if side != "between"} if self.wanted else {}
        in_cell = self.in_table()
        if in_cell and self.target is self.blocks and 0 < self.drawn <= 2:
            sides.setdefault("bottom", "")
        if in_cell and self.target is self.blocks:
            self.drawn = 0
        return sides if in_cell or self.state["in_head"] or "left" in sides or "right" in sides or self.is_heading() else {}

    def borders(self):
        """{side: line as extras.edge gives it} of the paragraph."""
        return {side: extras.edge(kind, size / 20, self.color_of(colour)) for side, (kind, size, colour, *_) in self.para["borders"].items()}

    def put_in_cell(self, el):
        if self.table is None:
            self.table, self.row, self.cell = [], [], []
        if self.wanted:
            self.at_depth(self.para["itap"])
        (self.inner[-1][2] if self.inner else self.cell).append(el)

    def finish_paragraph(self, whole):
        segments, para = self.segments.take(), self.para
        if self.first_letter and self.first_letter[0] is self.target:
            segments = self.first_letter[1] + segments
            para = {**para, "page": para["page"] or self.first_letter[2]}
            self.first_letter = None
        is_index, self.index_line, self.index_place = self.index_line, False, None
        if para.get("figures"):
            segments = without_page_number(segments)
        if self.state["discard"]:
            return
        name, outline = self.style_of()
        if not self.state["in_head"] and TOC_STYLE.match(name or "") and (self.has_contents or re.search(
                r"\s(?:\d{1,4}|[ivxlc]{1,7})\s*$", joined_plain(segments), re.I)):
            return  # without a table of contents, the style may be used for headings
        label, item = self.list_label(segments)
        el = paragraph_element(segments, label, item, self.budget)
        frame = self.frame()
        in_text = self.target is self.blocks and not para["intbl"]
        kept = whole and extras.holds("space")
        if el is None and (frame or kept) and self.in_table():
            el = lxml_html.Element("p")
        paged = in_text and any(seg[0] == "page" for seg in segments)
        if in_text and self.wanted and (el is not None or whole) and para["page"] or el is None and paged:
            self.end_table()
            self.blocks.append(("mark", extras.NEW_PAGE))
        if el is not None and is_index:
            self.index_lines.append((el, name))
        if el is not None and frame:
            el.set(FRAME, extras.frame_text(frame))
        poem = POEM_STYLES.get((name or "").lower()) if self.target is self.blocks and not para["intbl"] else None
        in_poem = self.target is self.blocks and self.blocks and isinstance(self.blocks[-1][0], tuple)
        if el is None:
            if in_poem and not para["intbl"]:
                self.blocks.append((("empty",), lxml_html.Element("p")))  # between two stanzas
            elif in_text and not paged and (kept or whole and self.blocks and is_code(self.blocks[-1][1])):
                self.end_table()
                self.before = lxml_html.Element("p"), para
                self.blocks.append(("mark", (extras.without(extras.framed(self.layout(False), frame if self.state["in_head"] else {}), "tab-stops"),)))
            return
        for a in el.iter("a") if para.get("figures") else ():
            a.set(FIGURE, "1")
        if self.wanted:
            el.set(extras.STYLE, self.layout(item is not None))
            self.before = el, para
            if self.par_look():
                el.set("style", self.par_look())
        if self.in_table():
            self.put_in_cell(el)
            return
        self.end_table()
        if self.state["in_head"]:
            self.target.append(("p", el) if self.target is self.blocks else el)
            return
        if poem and (poem[0] != "textauthor" or in_poem):  # see OdtReader.poem_part
            if poem[0] == "poemtitle":
                etree.strip_tags(el, "strong")  # bold by its look
            elif poem == ("verse", True):
                etree.strip_tags(el, "em")  # in italics by its look
            self.blocks.append((poem, el))
            return
        level = para["outline"] if para["outline"] is not None else outline
        heading = HEADING_STYLE.match(name or "")
        if self.looks and self.target is self.blocks and (level is not None and 0 <= level < 9 or heading or TITLE_STYLE.match(name or "")):
            el.set(extras.STYLE, extras.joined(el.get(extras.STYLE), extras.letters_in(el)))
        if self.target is self.blocks and (level is not None and 0 <= level < 9 or heading):
            el.tag = "h%d" % min(6, (level + 1) if level is not None and 0 <= level < 9 else int(heading.group(1)))
            etree.strip_tags(el, "strong")  # headings are bold by their style
            el.attrib.pop("style", None)
            self.target.append(("h", el))
        elif self.target is self.blocks and TITLE_STYLE.match(name or ""):
            etree.strip_tags(el, "strong")
            el.attrib.pop("style", None)
            self.target.append(("title", el))
        elif self.target is self.blocks and (QUOTE_STYLE.search(name or "") or para["li"] >= 500 and
                not self.wanted and para["fi"] >= 0 and not re.match(r"^\s*([•·\-–—*▪◦]|\d{1,3}[.)])\s", el.text_content())):
            # A quote by its style, or a paragraph set in from the left that is no list entry (which only a result
            # that can hold no indents needs as a quote).
            self.target.append(("quote", el))
        else:
            if SUBTITLE_STYLE.match(name or ""):
                el.set("class", "subtitle")
            if self.side() and not self.wanted:
                el.set("style", f"text-align: {self.side()}")
            self.target.append(("p", el) if self.target is self.blocks else el)

    def end_cell(self):
        if not self.keeps_tables():  # a table inside a text box: its cells become paragraphs
            self.end_paragraph()
            return
        had = self.para["intbl"]
        self.para["intbl"] = True
        self.end_paragraph(whole=True)
        self.para["intbl"] = had
        if self.table is None:
            self.table, self.row, self.cell = [], [], []
        self.at_depth(1)
        if self.budget is not None:
            self.budget.spend()
        self.row.append(self.cell)
        self.cell = []

    def end_row(self):
        if self.table is None:
            return
        if self.cell:
            self.row.append(self.cell)
        if self.budget is not None:
            self.budget.spend()
        self.table.append((self.row, self.cells_def.flags()))
        self.row, self.cell = [], []

    def end_table(self):
        if self.table is None:
            return
        self.at_depth(1)
        if self.cell:  # the last row was not ended
            self.row.append(self.cell)
        if self.row:
            self.table.append((self.row, self.cells_def.flags()))
        if not self.table:
            self.table = None
            return
        table = self.table_element(self.table)
        self.table, self.row, self.cell = None, None, None
        if len(table):
            self.target.append(("table", table) if self.target is self.blocks else table)

    def table_element(self, rows):
        """The HTML table made of rows: [(cells of paragraphs, the flags of each cell)]."""
        table = lxml_html.Element("table")
        # The columns of the whole table: every right edge of a cell in any row. A cell that reaches
        # over several of them is a joined cell.
        edges = sorted({f[2] for flags in {id(flags): flags for _, flags in rows}.values() for f in flags})
        above = {}  # column -> the cell that a vertically joined cell below belongs to
        found = {}  # cell -> [first row, last row, first column, span, its lines, those of the row]
        if edges and self.wanted:
            first = next((flags.row for _, flags in rows if flags), {})
            start = min([flags.row.get("trleft", 0) for _, flags in rows if flags])
            extras.set_columns(table, [(b - a) / 20 for a, b in zip([start, *edges], edges)])
            if first.get("place"):
                table.set(extras.PLACE, first["place"])
        for at, (cells, flags) in enumerate(rows):
            tr = lxml_html.Element("tr")
            if self.wanted:
                extras.set_height(tr, abs(flags.row.get("trrh", 0)) / 20)
            last = None
            column = 0
            for n, paragraphs in enumerate(cells):
                horizontal, vertical, right, color, lines, place = flags[n] if n < len(flags) else (False, False, None, None, {}, None)
                span = 1
                if right is not None and edges:
                    span = max(1, bisect_right(edges, right) - column)
                if horizontal and last is not None:
                    last.set("colspan", str(int(last.get("colspan", "1")) + span))
                    found[last][3] += span
                    found[last][4] = {**found[last][4], "right": lines["right"]} if "right" in lines else found[last][4]
                    column += span
                    continue
                if vertical and column in above:
                    top = above[column]
                    top.set("rowspan", str(int(top.get("rowspan", "1")) + 1))
                    found[top][1] = at
                    if "bottom" in lines:
                        found[top][4] = {**found[top][4], "bottom": lines["bottom"]}
                    column += span
                    continue
                td = lxml_html.Element("td")
                if span > 1:
                    td.set("colspan", str(span))
                if self.color_of(color):
                    td.set("style", "background-color: " + self.color_of(color))
                if place and self.wanted:
                    td.set(extras.VALIGN, place)
                found[td] = [at, at, column, span, lines, flags.row.get("lines", {})]
                for p in paragraphs:
                    td.append(p)
                tr.append(td)
                above[column] = td
                last = td
                column += span
            table.append(tr)  # a row without cells of its own is left out later, and the spans adjusted
        if self.wanted and edges:
            self.set_lines(found, len(rows), len(edges))
        return table

    def set_lines(self, found, rows, columns):
        """Give the cells of a table their lines. found: see table_element."""
        cells = {}
        for td, (first, last, col, span, own, usual) in found.items():
            sides = {}
            for side, edge, inside in (("top", first == 0, "insideH"), ("bottom", last == rows - 1, "insideH"),
                                       ("left", col == 0, "insideV"), ("right", col + span >= columns, "insideV")):
                line = own.get(side) or usual.get(side if edge else inside)
                if line:
                    kind, size, color, *_ = line
                    sides[side] = extras.edge(kind, size / 20, self.color_of(color))
            cells[td] = (first, last, col, span), sides
        extras.share_edges(cells)
        for td, (_, sides) in cells.items():
            extras.set_edges(td, sides)

    # ---------- the result ----------
    def body(self):
        body = lxml_html.Element("body")
        if self.base_css():
            body.set("style", self.base_css())
        marks = self.read_heads() if self.wanted else {}
        for number in [n for n in self.pictures.extras.comments if n not in self.filled]:
            del self.pictures.extras.comments[number]
        quote = poem = None
        titles = []  # of a poem, waiting for its lines

        def flush_titles():
            for el in titles:  # titles with no lines after them stay paragraphs, bold as they were
                el.attrib.pop("class", None)
                bold = lxml_html.Element("strong")
                bold.text, el.text = el.text, None
                bold.extend(list(el))
                el.append(bold)
                body.append(el)
            titles.clear()

        for kind, el in self.blocks:
            if isinstance(kind, tuple):
                poem, quote, done = OdtReader.poem_part(kind, el, poem, titles, body, quote)
                if done or kind == ("empty",):
                    continue
                kind = "p"
            if titles:
                quote = None
            flush_titles()
            poem = None
            if kind == "part":
                if el in marks:
                    quote = None
                    self.parts.append((body[-1] if len(body) else None, marks[el]))
                continue
            if kind == "mark":
                quote = None
                self.parts.append((body[-1] if len(body) else None, el))
                continue
            if kind == "rule":
                quote = None
                add_rule(self.parts, body[-1] if len(body) else None, el)
                continue
            if kind == "quote":
                if quote is None:
                    quote = lxml_html.Element("blockquote")
                    body.append(quote)
                quote.append(el)
                continue
            quote = None
            if kind == "title":
                el.tag = "h1"
                el.set("class", "book-title")
            body.append(el)
        flush_titles()
        line = self.lines.paragraph()
        if line:
            add_rule(self.parts, body[-1] if len(body) else None, line)
        parts = [part[3]["ends"] for part in self.sections] + [self.numbers["ends"]]
        for number, paragraphs in self.notes:
            form = (parts[self.ends[number]] or self.end_form) if number in self.ends else None
            body.append(note_aside("rtfnote", number, paragraphs, form, self.own_marks.get(number, "")))
        return body

    def details(self):
        def text(key):
            return " ".join(str(self.info[key]).split())
        authors = [a.strip() for a in re.split(r"[;,]", text("author")) if a.strip()]
        lang = max(self.lang_counts, key=self.lang_counts.get) if self.lang_counts else ""
        return {"title": text("title"), "authors": authors, "language": lang,
                "description": text("doccomm"),
                "subjects": [k.strip() for k in re.split(r"[;,]", text("keywords")) if k.strip()][:20]}


DESTINATIONS = {
    "fonttbl": Reader.dest_fonttbl,
    "stylesheet": Reader.dest_stylesheet,
    "info": Reader.dest_info,
    "footnote": Reader.dest_footnote,
    "pict": Reader.dest_pict,
    "field": Reader.dest_field,
    "fldinst": Reader.dest_fldinst,
    "fldrslt": Reader.dest_fldrslt,
}
for _word in INFO_FIELDS:
    DESTINATIONS[_word] = Reader.dest_info_field(_word)


def rtf_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the RTF file src."""
    raw = read_document(src, data)
    if not raw.lstrip()[:5] == b"{\\rtf":
        raise DocumentError(f"{src} is not an RTF file.")
    def read():
        pictures = Pictures()
        reader = Reader(raw.decode("latin-1"), pictures, ElementBudget(src))
        reader.run()
        if reader.index is not None:
            word_index.link_lines(reader.index_lines, reader.index, "#{}".format)
        return reader.body(), pictures, reader

    body, pictures, reader = extras.readings(read)
    settle_code(body)
    leave_dead_references(body)
    info = reader.details()
    first = next((el for el in body if isinstance(el.tag, str)), None)
    if not info["title"] and first is not None and first.tag == "p" and "center" in (first.get("style") or "") \
            and len(first) == 1 and first[0].tag == "strong" and not (first.text or "").strip() \
            and not (first[0].tail or "").strip() and len(first.text_content()) <= 150:
        # A title in bold in the middle of the line, with the authors' names under it (as Pandoc writes).
        info["title"] = " ".join(first.text_content().split())
        for el in list(body)[1:]:
            if el.tag != "p" or "center" not in (el.get("style") or "") or \
                    not looks_like_names(" ".join(el.text_content().split())):
                break
            info["authors"] = info["authors"] + split_names(" ".join(el.text_content().split()))
            if not extras.keeping():
                body.remove(el)
        if not extras.keeping():
            body.remove(first)
    # The title paragraph after the cover picture, with the authors' names centred under it (as this
    # program writes them).
    title = next((el for el in body if isinstance(el.tag, str) and
                  (el.text_content().strip() or next(el.iter("img"), None) is None)), None)
    if title is not None and title.tag == "h1" and "book-title" in (title.get("class") or ""):
        nxt = title.getnext()
        if nxt is not None and nxt.tag == "p" and "center" in (nxt.get("style") or "") and \
                looks_like_names(" ".join(nxt.text_content().split())):
            if not info["authors"]:
                info["authors"] = split_names(" ".join(nxt.text_content().split()))
            if not extras.keeping():
                body.remove(nxt)
    tidy(body, info, pictures, Path(src).stem, office=True)
    draw_lines(reader.rules, reader.parts, body)
    for el in body.iter("h1"):
        el.attrib.pop("class", None)
    if not body.text_content().strip() and not pictures.files and not pictures.extras.has_words():
        raise DocumentError(f"{src} has no text to convert.")
    if reader.other_pictures:
        pictures.other += reader.other_pictures
    pictures.office = "sum"
    root, warnings = page_book(src, body, info, pictures, version, labels, "RTF file")
    return root, fb2_encoding.replaced_note(reader.lost) + warnings + [extras.TOO_MANY_HEADS] * reader.too_many_heads
