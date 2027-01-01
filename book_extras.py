"""What the book in memory holds beyond FB2, for results that can show it: real formulas, underlining, centring,
indents, lists, paragraphs and tables in table cells, picture sizes, comments, headers and footers, the small reading
marks over Japanese and Chinese words, and (if the user chooses so) colours, fonts and text sizes.

The book stays an FB2 tree. The additions are elements and attributes with a name space of their own (K). An element
wraps or stands next to the plain FB2 form of the same thing, so a writer that does not know it simply writes the
plain form. The readers make additions only while a conversion says that its result can hold them (see using), so a
book that becomes FB2, TXT or Markdown is read exactly as FB2 allows."""
import base64
import contextvars
import copy
import functools
import re
from collections import namedtuple

import fb2_rules

K = "urn:konvertum:extras"
LOOK = "{%s}look" % K  # text with a look FB2 has no mark for; style="text-decoration:underline"
MATH = "{%s}math" % K  # a formula: its text in one line, and its MathML in the attribute mathml
LABEL = "{%s}label" % K  # the bullet or number at the start of a list item
PAR = "{%s}par" % K  # in a table cell: a new paragraph starts here (holds a space)
TAB = "{%s}tab" % K  # a jump to the next tab stop (holds a space)
TABLE, ROW, CELL = "{%s}table" % K, "{%s}tr" % K, "{%s}td" % K  # a table inside a table cell
RUBY = "{%s}ruby" % K  # a word with a reading mark over it, which the attribute reading holds
PRINTED = "{%s}printed" % K  # here a page of the printed book begins; its number is in the attribute number
COMMENT = "{%s}comment" % K  # the place of a comment; at="start", "end" or "" and the comment's number
STYLE = "{%s}style" % K  # attribute: the look of a paragraph, a cell's first paragraph
FILL = "{%s}fill" % K  # attribute: the background of a table cell
LINES = "{%s}lines" % K  # attribute of a table cell: the lines at its sides, as edges() reads them
VALIGN = "{%s}valign" % K  # attribute of a table cell: "center" or "bottom", where its text stands
COLUMNS = "{%s}columns" % K  # attribute of a table: the widths of its columns in points, "72 100.5 60"
INSET = "{%s}inset" % K  # attribute of a table: the room between the left and right sides of its cells and their text, in points
PLACE = "{%s}place" % K  # attribute of a table: "center", "right" or how far it is set in, see table_indent
LIST = "{%s}list" % K  # attribute: "kind level number sign list", or "more level" for an item's later paragraphs
RULE = "{%s}rule" % K  # attribute of an empty line: a line across the page stands there; "1", or as edge() gives it
WIDTH, HEIGHT = "{%s}width" % K, "{%s}height" % K  # attributes of a picture, in points
FREE = "{%s}free" % K  # attribute of a picture that stands behind the text at its place on the page, "x y": how far from the left edge of
# the text and from the upper edge of the page, in points
FREE_FORM = re.compile(r"^-?\d{1,4}(\.\d{1,2})? -?\d{1,4}(\.\d{1,2})?( text)?$")
SIDE = "{%s}side" % K  # attribute of a picture that the text flows round: "left" or "right", the side it stands on
DOWN = "{%s}down" % K  # attribute of a picture in a line of text: how far it reaches below the line, in points
PART = "{%s}part" % K  # stands between blocks: a part of the document with headers and footers of its own begins,
# or, with the number 0, only a new page
END = "{%s}end" % K  # attribute of the section of a note: it is an endnote; how these are numbered, one of NUMBERS
OWN_MARK = "{%s}mark" % K  # attribute of the section of a note: the mark typed by hand that it has in the place of a number
NAMELESS = "{%s}nameless" % K  # attribute of the root: the document has no title, the name of its file stands for it
TITLE = "{%s}title" % K  # in the root: the title of the book as the document shows it, for heading_letters
PAPER = re.compile(r"^\d{1,4}(\.\d{1,2})?( \d{1,4}(\.\d{1,2})?){7}$")
PAGES = "{%s}pages" % K  # in the root: how a part of the document numbers its pages
COMMENTS, NOTE = "{%s}comments" % K, "{%s}note" % K  # the texts of the comments, in the root of the book
HEAD, LINE, FIELD = "{%s}head" % K, "{%s}line" % K, "{%s}field" % K  # headers and footers, in the root
LOGO = "{%s}image" % K  # a picture in one of their lines
WORDS = "{%s}words" % K  # a text in one of their lines with marks such as "strong emphasis", or a look (style)
FONT, SIZE = "{%s}font" % K, "{%s}size" % K  # attributes of the root: the font and size of ordinary text
DOCUMENT = "{%s}document" % K  # attribute of the root: "office" if the book was made from the file of a word processor, "file" if
# from another document, such as a web page or a text; it is missing for an e-book, which alone gets a title page
CONTENTS = "{%s}contents" % K  # attribute of the root, "1": the document had a table of contents, which was left out
PLACED = "{%s}placed" % K  # attribute of the root, "1": the look of its paragraphs, headings and pictures tells the whole room round them
HYPHENS = "{%s}hyphens" % K  # attribute of the root, "1": the document says that words are divided at the ends of its lines
OWN_TITLE = "data-konvertum-title"  # attribute, in a page made from a document: this heading is the title of the document
LEVEL = "{%s}level" % K  # attribute of the title of a chapter: the level that its heading has in the document

HOLDS = {  # what each kind of result can hold beyond underlining, alignment, lists and the like
    "docx": {"math", "comments", "heads", "space"}, "odt": {"math", "comments", "heads", "space"},
    "rtf": {"math", "comments", "heads", "space"}, "epub": {"math", "pages"}, "kepub": {"math", "pages"}, "html": {"math", "space", "columns"},
    "pdf": {"math", "comments", "heads", "space"}, "libreoffice": {"heads", "space"},
}  # "space": the room between lines and paragraphs, and text that is not justified; an e-reader has its own.
# "pages": where the pages of the printed book begin
WITH_PLACES = ("docx", "odt", "rtf")  # results that can look like the pages of a PDF file, see pdf_look
WITH_READINGS = {"docx", "odt", "epub", "kepub", "azw3", "html", "pdf"}  # results that show reading marks over the words
TOC_TITLES = {"contents", "table of contents", "содержание", "оглавление", "зміст", "змест", "inhalt",
              "inhaltsverzeichnis", "table des matières", "sommaire", "índice", "indice", "spis treści", "obsah",
              "tartalom", "innehåll", "innhold", "indhold", "inhoud", "sisällys", "תוכן העניינים", "المحتويات",
              "فهرست مطالب", "فہرست"}
MAX_LEVEL = 8  # list levels are counted from 0, as in Word
MAX_NESTED = 8  # tables inside each other; deeper ones become text
# (kind of result, keep colours and fonts, show reading marks, the paper is that of the document, a document is read for a
# result other than FB2, that result is Markdown, it is an e-book, the document is the file of a word processor, what the
# user wants to be left out: "heads" (headers, footers and page numbers), "comments")
NOW = contextvars.ContextVar("book_extras", default=(None, False, False, False, False, False, False, False, ()))
FACTS = contextvars.ContextVar("book_facts", default=None)  # what the reader tells about the document; see tell


class using:
    """with using("docx", look=False): ... reads what a result of that kind can hold."""

    def __init__(self, result, look=False, paper=False, document="", without=()):
        """document: what DOCUMENT is to say of the book that is read, "" for an e-book or a result that is an FB2 book.
        without: what the user wants to be left out, "heads" and "comments"."""
        self.value = (result if result in HOLDS else None, bool(look), result in WITH_READINGS, bool(paper), bool(document),
                      result == "md", result in ("epub", "kepub", "azw3"), document == "office", tuple(without))
        self.document, self.facts = document, {}

    def __enter__(self):
        self.token, self.facts_token = NOW.set(self.value), FACTS.set(self.facts)
        return self

    def __exit__(self, *exc):
        NOW.reset(self.token)
        FACTS.reset(self.facts_token)

    def mark(self, root):
        """Write into the book root what kind of document it was made from and what its reader told about it."""
        if self.document:
            root.set(DOCUMENT, self.document)
            for name, value in self.facts.items():
                root.set(name, value)


def tell(name, value="1"):
    """A reader tells something about the whole document: name is CONTENTS, HYPHENS or PLACED."""
    if FACTS.get() is not None:
        FACTS.get()[name] = value


def told(name):
    """What the reader has told about the document under this name, or None."""
    return (FACTS.get() or {}).get(name)


def keeping():
    """True if a document is read that is to come out as it is: no line of its text becomes a mere detail of the book. An FB2
    book has its title and authors in its details, so this is not said for it."""
    return NOW.get()[4]


def keeps_first_picture():
    """True if a picture at the start of a document stays where it is. In an e-book made from the document it is the cover."""
    return NOW.get()[4] and not NOW.get()[6]


def before_title(items, kind):
    """(what stands before the title, the rest) of the items of a document, if it begins with pictures and an item of this kind,
    which may be the title, follows them."""
    at = next((n for n, item in enumerate(items) if item[0] not in ("image", "empty", "part") or item[3:] == ("beside",)), None)
    if not keeps_first_picture() or at is None or items[at][0] != kind or all(item[0] != "image" for item in items[:at]):
        return [], items
    return items[:at], items[at:]


def hyphenates(root):
    """True if words may be divided at the ends of lines: in an e-book, and in a document that does so itself."""
    return not root.get(DOCUMENT) or root.get(HYPHENS) == "1"


TYPEWRITER = re.compile(r"courier|consolas|mono(?!type|ton|makh|gram)|menlo|lucida console", re.I)  # fonts whose letters are all as wide
MANUSCRIPT = contextvars.ContextVar("manuscript", default=False)  # the document is read as one whose own font is a typewriter font


def is_typewriter(font):
    """True if a text in this font is read as program code."""
    return not MANUSCRIPT.get() and TYPEWRITER.search(font or "") is not None


def readings(body_of):
    """The page body that body_of() reads from a file of a word processor. If nearly all of it is in a typewriter font, the
    file is read once more as a manuscript, whose font says nothing: only so do its tabs and spaces come out as those of
    ordinary text."""
    found = body_of()
    if MANUSCRIPT.get() or not only_code(found[0] if isinstance(found, tuple) else found):
        return found
    found = None  # is not needed any more, and may be large
    token = MANUSCRIPT.set(True)
    try:
        return body_of()
    finally:
        MANUSCRIPT.reset(token)


def only_code(body):
    """True if nearly all the text of the page body is in <code>: a typewriter font is then the font of the document, as in a
    manuscript, and says nothing about its text."""
    def letters(el):
        return sum(len("".join(piece.split())) for piece in el.itertext())
    return letters(body) < 10 / 9 * sum(letters(el) for el in body.iter("code", "{*}code"))


def clean_code(text):
    """The text of program code: its spaces stay, a tab is four of them, and a line break of the file is one space."""
    if "\n" in text or "\r" in text:  # line by line: one pattern for it all would try every space of a long row again
        lines = re.split(r"[\r\n][ \t\r\n]*", text)
        text = " ".join([line.rstrip(" \t") for line in lines[:-1]] + lines[-1:])
    return text.replace("\t", "    ")


INLINE = {"a", "abbr", "acronym", "b", "bdi", "bdo", "big", "cite", "del", "dfn", "em", "emphasis", "font", "i", "ins", "label",
          "mark", "nobr", "q", "s", "small", "span", "strike", "strikethrough", "strong", "style", "sub", "sup", "time", "tt", "u",
          "underline", "var", "spacing", "smallcaps"}
# While a book is read, this sign stands for an ordinary space that is to stay (see hard_rows): the spaces that the source
# itself has as non-breaking ones can so be told apart. It is a blank for Python and may stand in XML. No result holds it: see
# show_kept. A source that has the sign gets its twin instead: Unicode calls the two the same, and they look alike.
KEPT, TWIN = "\u2001", "\u2003"
ROW_OF_SPACES = re.compile(f"[ \t\r\n\xa0{KEPT}]{{2,}}|^[ \t]")
PLAIN_SPACES = {"docx", "odt", "rtf", "txt"}  # results in which ordinary spaces in a row can be seen


def hard_rows(pieces):
    """Write KEPT for the ordinary spaces of a paragraph that would be lost: those that follow one another and those at its
    start. Only the last of a row stays an ordinary space, so that a line can end there. pieces: the texts of the
    paragraph as (element, "text" or "tail"), or (element, None) for a part that is not touched. A line
    break in the file, with the spaces around it, only sets the text of the file in order."""
    whole = "".join("\0" if side is None else getattr(el, side) or "" for el, side in pieces)
    if not whole.strip("\0 \t\r\n\xa0" + KEPT):
        return

    def hard(found):
        row = found.group()
        if "\n" in row or "\r" in row or " " not in row and "\t" not in row:
            return row
        row = row.replace("\t", " ")
        last = row.rfind(" ") if found.start() else len(row)
        return row[:last].replace(" ", KEPT) + row[last:].replace(" ", KEPT).replace(KEPT, " ", 1)
    new = ROW_OF_SPACES.sub(hard, whole)
    if new == whole:
        return
    at = 0
    for el, side in pieces:
        size = 1 if side is None else len(getattr(el, side) or "")
        if side is not None and size:
            setattr(el, side, new[at:at + size])
        at += size


def keep_spaces(root, kept=lambda el, above: True):
    """hard_rows for every paragraph of a page that is still to be read. kept(el, above): whether the spaces in el count, if
    above says so of the element that el is in."""
    pieces = []

    def close():
        if pieces and pieces[0][1]:  # a line break of the file at the start, such as after <br>
            el, side = pieces[0]
            setattr(el, side, re.sub(r"^[ \t]*[\r\n][ \t\r\n]*", "", getattr(el, side)))
        hard_rows(pieces)
        pieces.clear()

    def add(el, side, counts):
        if getattr(el, side):
            pieces.append((el, side if counts else None))

    def walk(el, above):
        counts = kept(el, above)
        add(el, "text", counts)
        for child in el:
            name = child.tag.rsplit("}", 1)[-1].lower() if isinstance(child.tag, str) else ""
            if name in INLINE and child.tag != LABEL:
                walk(child, counts)
            elif name in ("img", "code", "kbd", "samp", "math", "image", "ruby", "tab"):
                pieces.append((child, None))
            elif name == "pre":
                close()
            elif name:
                close()
                walk(child, counts)
                close()
            add(child, "tail", counts)
    walk(root, False)
    close()


def change_sign(root, sign, new):
    """Write new for sign in all texts of a book or a page, and in its attributes except addresses."""
    for el in root.iter():
        if el.text and sign in el.text and isinstance(el.tag, str):
            el.text = el.text.replace(sign, new)
        if el.tail and sign in el.tail:
            el.tail = el.tail.replace(sign, new)
        for name, value in el.attrib.items() if isinstance(el.tag, str) else ():
            if sign in value and name.rsplit("}", 1)[-1] not in ("id", "name", "href", "src"):
                el.set(name, value.replace(sign, new))


def free_kept(root):
    """Make sure that every KEPT in a book or a page that is read is one of ours."""
    change_sign(root, KEPT, TWIN)


def show_kept(root, result):
    """Write the spaces that KEPT stands for as the kind of result shows them: as ordinary ones, or as non-breaking ones where
    it would show several ordinary ones as one."""
    change_sign(root, KEPT, " " if result in PLAIN_SPACES else "\xa0")


def trimmed(text):
    """The text of a paragraph without the spaces at its ends; with the setting for all spaces, those that set it in stay."""
    return text.strip(" \t\r\n") if fb2_rules.now().all_spaces else text.strip()


def wanted():
    """True if the result can hold more than FB2."""
    return NOW.get()[0] is not None


def sizes():
    """True if the result has pages of a fixed width, on which a picture is as large as the book shows it."""
    return NOW.get()[0] in ("docx", "odt", "rtf", "pdf", "libreoffice")


def description(text):
    """What a file says of a picture, in one line. Older versions of Word put there where its file was, which says nothing of
    it but may tell who made the document."""
    text = " ".join(clean((text or "")[:2000]).split())
    return "" if re.fullmatch(r"(?i)(?:[a-z]:[\\/]|\\\\|file:)[^<>|*?\"]*\.\w{2,5}", text) else text


def places_wanted():
    """True if the result is to look like the pages of the PDF file that is read."""
    return NOW.get()[0] in WITH_PLACES and look_wanted()


def lists_wanted():
    """True if the result can hold real lists."""
    return wanted() or keeping() and NOW.get()[5]


def holds(what):
    """True if the result can hold "math", "comments", "heads" (headers and footers), "space" or "pages" (see HOLDS). Comments that
    the user wants to be left out are not read."""
    return what in HOLDS.get(NOW.get()[0], ()) and not (what == "comments" and what in NOW.get()[8])


def heads_wanted():
    """True if the result can hold headers and footers, and the user has not chosen to leave them out. holds("heads") says
    whether it has pages at all."""
    return holds("heads") and "heads" not in NOW.get()[8]


def paper_wanted():
    """True if the result has pages, and they are to be as large as those of the document, with its margins."""
    return NOW.get()[3] and holds("heads")


def look_wanted():
    """True if colours, fonts and text sizes are kept."""
    return wanted() and NOW.get()[1]


# ---------- reading marks ----------
CJK = re.compile("[\u2e80-\u303f\u3041-\u30ff\u3105-\u312f\u31a0-\u31ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef"
                 "\U00020000-\U0003ffff]")
DOTS = re.compile(r"^[\s・･·•●○◎◉﹅﹆、﹑,.*△▲\u25e6]+$")  # signs over each letter that only stress the word
MAX_READING = 1000  # characters
# Word keeps older reading marks in a field: EQ \* jc2 \* "Font:MS Mincho" \* hps10 \o\ad(\s\up 9(かんじ),漢字)
READING_FIELD = re.compile(r"^EQ\b[^(]{0,300}\\o\s*(?:\\a[a-z]\s*)?\(\s*\\s\s*\\up\s*\d+\s*\(([^\\()]*)\)\s*[,;]([^\\]*)\)\s*$", re.I)


def shows_readings():
    """True if the result can show reading marks over the words; otherwise they follow the word in brackets."""
    return NOW.get()[2]


def brackets(word):
    """The brackets for a reading that follows word: wide ones after a Chinese character or a Japanese letter."""
    return ("（", "）") if CJK.match(word.rstrip()[-1:]) else (" (", ")")


def joined_readings(readings):
    """The readings of the parts of a word as one: かん and じ are かんじ, but zhōng and guó stay apart."""
    text = ""
    for reading in readings:
        text += (" " if text and not (CJK.match(text[-1]) and CJK.match(reading)) else "") + reading
    return text


def is_plain_word(el):
    """True if the RUBY element el holds only text and its looks, so that a reading can be drawn over it."""
    return all(isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] not in ("a", "image", "math", "comment", "ruby")
               for child in el.iterdescendants()) and bool("".join(el.itertext()).strip())


def reading_field(instruction):
    """(word, reading) of a Word field that shows a reading mark over a word, or None."""
    m = READING_FIELD.match(instruction.strip()) if len(instruction) <= 5000 else None
    return (m.group(2), m.group(1)) if m and m.group(2).strip() else None


# ---------- looks ----------
# Every value comes from a file that may be made to do harm, and ends up in the markup of another. So only values
# of these forms are ever used, when a look is read and again when it is written.
COLOR = re.compile(r"^#[0-9a-f]{6}$")
POINTS = re.compile(r"^-?\d{1,4}(\.\d{1,2})?pt$")
FONT_NAME = re.compile(r"^[^\W_][\w .+-]{0,62}$")
LINE_FORM = r"(?:single|double|dotted|dashed|ridge|groove) \d{1,2}(?:\.\d{1,2})? #[0-9a-f]{6}"
VALUES = {
    "text-decoration": re.compile("^underline( (double|dotted|dashed|wavy))?$"), "font-variant": re.compile("^small-caps$"),
    "font-weight": re.compile("^(normal|bold)$"), "font-style": re.compile("^(normal|italic)$"),  # only of headings
    "text-transform": re.compile("^uppercase$"), "letter-spacing": POINTS,
    "color": COLOR, "background-color": COLOR, "font-size": POINTS, "font-family": FONT_NAME,
    "text-align": re.compile("^(left|center|right|justify)$"), "margin-left": POINTS, "margin-right": POINTS,
    "text-indent": POINTS, "margin-top": POINTS, "margin-bottom": POINTS,
    "line-height": re.compile(r"^\d{1,3}(\.\d{1,3})?(pt)?$"),  # so many times the usual height, or exactly so high
    "tab-stops": re.compile(r"^\d{1,4}(\.\d{1,2})?[lcrd][ ._-]?(,\d{1,4}(\.\d{1,2})?[lcrd][ ._-]?){0,39}$"),  # see tab_stops
    "border": re.compile("^(?=.)(top)?( ?left)?( ?bottom)?( ?right)?$"),  # the sides of a paragraph that have a line
    "border-lines": re.compile(rf"^(top|left|bottom|right) {LINE_FORM}(,(top|left|bottom|right) {LINE_FORM}){{0,3}}$"),
    "line-rule": re.compile("^exact$"),  # the line-height, in points, holds also for letters that are higher
    # points between the text and the lines over it, under it and, if it is not the usual room, at its left
    "border-room": re.compile(r"^\d{1,2}(\.\d)? \d{1,2}(\.\d)?( \d{1,2}(\.\d)?)?$"),
    "begin": re.compile("^column$"),  # the next text column begins here
}  # border-lines: those of them that are not thin and black, "top double 1.50 #ff0000,left ..."
SIDES = ("top", "left", "bottom", "right")
KEPT_ON_REQUEST = ("color", "background-color", "font-size", "font-family", "font-variant")
OF_HEADINGS = ("color", "font-size", "font-family", "font-variant", "text-decoration", "font-weight", "font-style")  # what heading_look says of the
# letters; it stands with the look of the paragraph
UNITS = {"pt": 1, "px": 0.75, "in": 72, "cm": 72 / 2.54, "mm": 72 / 25.4, "pc": 12, "em": 12, "rem": 12, "ex": 6}
MAX_INDENT = 240  # points; more would leave no room for the text
SIZE_WORDS = {"xx-small": 7, "x-small": 7.5, "small": 10, "medium": 12, "large": 13.5, "x-large": 18, "xx-large": 24}
FAMILIES = {"serif", "sans-serif", "monospace", "cursive", "fantasy", "system-ui", "inherit", "initial", "unset"}


def css(props):
    """The look props as text, only with safe values, always in the same order."""
    return ";".join(f"{name}:{props[name]}" for name in VALUES if VALUES[name].match(str(props.get(name) or "")))


def looks(text):
    """The properties in the look text (or None), only with safe values."""
    return dict(looks_of(text)) if text else {}


@functools.lru_cache(maxsize=2000)  # the cells of a table and the words of a page mostly look alike
def looks_of(text):
    found = {}
    for part in text.split(";"):
        name, _, value = part.partition(":")
        if name in VALUES and VALUES[name].match(value):
            found[name] = value
    return tuple(found.items())


def joined(first, second):
    """The look text first with the values of second added or put in their place."""
    return css({**looks(first), **looks(second)})


def points(value, of=12):
    """A length of a style sheet, such as "1.5em" or "20px", in points; None if it is none. of: what em and % are of."""
    value = (value or "").strip().lower()
    m = re.fullmatch(r"([+-]?(?:\d{1,6}(?:\.\d{0,6})?|\.\d{1,6}))\s*([a-z]{2,3}|%)?", value)
    if not m or not m[2] and float(m[1]):
        return None
    if m[2] == "%":
        return float(m[1]) * of / 100
    if m[2] in ("em", "ex"):
        return float(m[1]) * of / (1 if m[2] == "em" else 2)
    return float(m[1]) * UNITS[m[2] or "pt"] if (m[2] or "pt") in UNITS else None


def pt(value):
    return f"{value:.2f}".rstrip("0").rstrip(".") + "pt"


def color(value):
    """A colour of a style sheet as "#rrggbb", or None."""
    value = (value or "").strip().lower()
    if COLOR.match(value):
        return value
    if not value or len(value) > 40 or value in ("inherit", "transparent", "currentcolor", "auto", "initial", "none"):
        return None
    try:
        from PIL import ImageColor
        found = ImageColor.getrgb(value)
    except (ImportError, ValueError, OverflowError):
        return None
    if len(found) > 3 and found[3] < 128 or not all(0 <= part < 256 for part in found[:3]):
        return None
    return "#%02x%02x%02x" % tuple(found[:3])


def family(value):
    """The first real font name in a list of fonts, or None."""
    for name in (value or "").split(","):
        name = name.strip().strip("'\"").strip()
        if name.lower() not in FAMILIES and FONT_NAME.match(name):
            return name
    return None


def text_look(under=False, fore=None, back=None, font=None, size=None, small=False, caps=False, apart=0):
    """The look of a piece of text as an entry for the formats of Inline.text, or None if it is an ordinary one.
    Black text and a white background are the ordinary look of a page. under: True or the kind of the line; caps: shown in
    capital letters; apart: how much farther than usual the letters stand from each other, in points."""
    found = {"text-decoration": "underline" + (f" {under}" if isinstance(under, str) else "")} if under else {}
    if caps:
        found["text-transform"] = "uppercase"
    if apart and abs(apart) >= 0.1 and abs(apart) <= 50:
        found["letter-spacing"] = pt(apart)
    if look_wanted():
        if fore and fore != "#000000":
            found["color"] = fore
        if back and back != "#ffffff":
            found["background-color"] = back
        if size and 2 <= size <= 200:
            found["font-size"] = pt(size)
        if font:
            found["font-family"] = font
        if small:
            found["font-variant"] = "small-caps"
    text = css(found)
    return ("look", text) if text else None


def heading_look(font=None, size=None, fore=None, back=None, small=False, bold=False, slanted=False):
    """The look of the letters of a heading. Unlike that of other text it is told in full, because the headings of every kind
    of result have a look of their own, which differs from ordinary text."""
    look = text_look(fore=fore, back=back, font=font, size=size, small=small)
    return css({"color": "#000000", **looks(look and look[1]), "font-weight": "bold" if bold else "normal",
                "font-style": "italic" if slanted else "normal"})


def letters_in(el, bold=False, slanted=False, base=""):
    """The look, as heading_look gives it, that most of the letters in the element el of a page have, which a reader has made from
    the file of a word processor; "" if colours and fonts are not kept. bold, slanted, base: the marks and the style sheet text
    of the whole element."""
    if not look_wanted():
        return ""
    found = {}

    def walk(el, props, bold, slanted):
        props = {**props, **dict(re.findall(r"([\w-]+):\s*([^;]+)", el.get("style") or ""))}
        bold = (bold or el.tag in ("strong", "b")) and "font-weight: normal" not in (el.get("style") or "")
        slanted = (slanted or el.tag in ("em", "i")) and "font-style: normal" not in (el.get("style") or "")

        def count(text):
            size = len("".join((text or "").split()))
            if size:
                key = tuple(sorted(props.items())), bold, slanted
                found[key] = found.get(key, 0) + size
        count(el.text)
        for child in el:
            if isinstance(child.tag, str):
                walk(child, props, bold, slanted)
            count(child.tail)
    walk(el, dict(re.findall(r"([\w-]+):\s*([^;]+)", base)), bold, slanted)
    if not found:
        return ""
    props, bold, slanted = max(found, key=found.get)
    props = dict(props)
    return heading_look(family(props.get("font-family")), points(props.get("font-size")), color(props.get("color")),
                        color(props.get("background-color")), "small" in props.get("font-variant", ""), bold, slanted)


def heading_letters(title):
    """What heading_look said of the FB2 title, as looks() reads it; {} if the document said nothing, or nobody wants to know."""
    found = next((looks(p.get(STYLE)) for p in title if isinstance(p.tag, str) and p.tag.rsplit("}", 1)[-1] == "p"), {})
    return {name: found[name] for name in (*OF_HEADINGS, "background-color") if name in found} if "color" in found else {}


def keep_title(root, text, look):
    """The document begins with its title text, whose paragraph has this look. It is not in the text of the book root."""
    if text and "font-weight" in looks(look):
        title = root.makeelement(TITLE)
        place = title.makeelement(root.tag.rsplit("}", 1)[0] + "}p", {STYLE: css(looks(look))})
        place.text = clean(text)
        title.append(place)
        root.append(title)


def book_title(root):
    """What keep_title has kept, an element like the title of a chapter, or None."""
    return root.find(TITLE)


def par_look(align="", left=0, first=0, right=0, before=None, after=None, line=None, tabs=(), back=None):
    """The look of a paragraph: its alignment, set in from the left and right, its first line set in. All lengths are in
    points. before, after: the room above and below, None if the document says nothing. line: how high its lines are, a
    number of usual lines, or (points,). tabs: its tab stops, [(place, "l", "c", "r" or "d", leader)]. back: the colour behind it."""
    found = {"background-color": back} if back and back != "#ffffff" and look_wanted() else {}
    align = {"end": "right", "both": "justify", "distribute": "justify", "start": "left"}.get(align, align)
    if align in ("center", "right") or align in ("left", "justify") and holds("space"):
        found["text-align"] = align
    left, first = max(0, min(left or 0, MAX_INDENT)), max(-MAX_INDENT, min(first or 0, MAX_INDENT))
    if left >= 1:
        found["margin-left"] = pt(left)
    if abs(first) >= 1 and left + first >= -1 and align not in ("center", "right"):
        found["text-indent"] = pt(first)
    if right and right >= 1:
        found["margin-right"] = pt(min(right, MAX_INDENT))
    if holds("space"):
        for name, value in (("margin-top", before), ("margin-bottom", after)):
            if value is not None:
                found[name] = pt(max(0, min(value, MAX_SPACE)))
        if isinstance(line, tuple):
            found["line-height"] = pt(max(4, min(line[0], 200)))
        elif line:
            found["line-height"] = f"{max(0.5, min(line, 10)):.3g}"
    stops = [f"{place:.1f}".removesuffix(".0") + kind + leader.strip() for place, kind, leader in sorted(set(tabs))
             if 1 <= place <= 1500 and kind in "lcrd" and leader in ("", " ", ".", "_", "-")]
    if stops:
        found["tab-stops"] = ",".join(stops[:40])
    return css(found)


MAX_SPACE = 400  # points above or below a paragraph
EMPTY_ABOVE = "margin-top:14pt"  # an empty line above a line of a list
STOP = re.compile(r"([\d.]+)([lcrd])([._-]?)")
TAB_EVERY = 36  # points: where the text goes on after a tab if the paragraph has no stops of its own


def tab_stops(look):
    """[(place in points, "l", "c", "r" or "d", leader such as "." or "")] of the look (as looks() gives it)."""
    return [(float(place), kind, leader) for place, kind, leader in STOP.findall(look.get("tab-stops", ""))]


def settle(root):
    """Word adds the room below a paragraph to that above the next one; ODF, web pages and the program's PDF take the larger
    of the two. So where both stand together in the book root, all of it goes to the next one."""
    def meet(one, two):
        if one is None or two is None:
            return
        above, below = looks(two.get(STYLE)), looks(one.get(STYLE))
        if "border" in above or "border" in below or not length(above, "margin-top") or not length(below, "margin-bottom"):
            return
        room = min(length(above, "margin-top") + length(below, "margin-bottom"), MAX_SPACE)
        two.set(STYLE, joined(two.get(STYLE), "margin-top:" + pt(room)))
        one.set(STYLE, joined(one.get(STYLE), "margin-bottom:0pt"))
    if not holds("space"):
        return
    last = None
    for el in root.iter():
        name = el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""
        if name in ("td", "th"):
            place = el
            for mark in el:
                if mark.tag == PAR:
                    meet(place, mark)
                    place = mark
                elif mark.tag == TABLE:
                    place = None
            last = None
        elif name in ("p", "empty-line") and el.get(STYLE):
            meet(last, el)
            last = el
        elif name in BLOCKS:
            last = None


BLOCKS = {"section", "title", "image", "table", "cite", "poem", "epigraph", "subtitle", "body", "p", "empty-line", "part"}


def has_tabs(el):
    return next(el.iter(TAB), None) is not None


def tab_pieces(el):
    """The text of the paragraph el between its tabs: a list of copies of el, or [el] if it has none."""
    if not has_tabs(el):
        return [el]
    return cut_at_tabs(el)


def cut_at_tabs(el):

    def another():
        return el.makeelement(el.tag, {name: value for name, value in el.attrib.items() if name != "id" or not pieces})
    pieces = []
    pieces.append(another())
    pieces[0].text = el.text
    for child in el:
        if child.tag == TAB:
            pieces.append(another())
            pieces[-1].text = child.tail
            continue
        inner = cut_at_tabs(child) if has_tabs(child) else [copy.deepcopy(child)]
        for n, piece in enumerate(inner):
            if n:
                pieces.append(another())
            piece.tail = None
            pieces[-1].append(piece)
        pieces[-1][-1].tail = child.tail
    return pieces


def next_tab(here, left, stops, room):
    """(place, kind, leader) of the tab stop that a tab at the place here leads to. left: where the paragraph begins; stops:
    as tab_stops gives them; room: the width of the text. All places are in points from the margin of the page."""
    place, kind, leader = next(((min(place, room) if kind == "r" else place, kind, leader) for place, kind, leader in stops
                                if place > here + 0.5), (0, "l", ""))
    if here < left - 0.5 and (not place or left < place - 1):  # the end of a hanging first line is a tab stop too
        return left, "l", ""
    return (place, kind, leader) if place else ((here + 0.5) // TAB_EVERY * TAB_EVERY + TAB_EVERY, "l", "")


def tab_places(widths, look, room):
    """Where the pieces of a line with tabs begin: [(place, leader, kind of the tab stop before it)], in points from the
    margin of the page. widths: how wide each piece is; look: the look of the paragraph, as looks() gives it; room: the
    width of the text."""
    left = length(look, "margin-left")
    stops = tab_stops(look)
    here = left + length(look, "text-indent")
    found = [(here, "", "l")]
    here += widths[0]
    for width in widths[1:]:
        place, kind, leader = next_tab(here, left, stops, room)
        here = max(here, place - {"r": width, "d": width, "c": width / 2}.get(kind, 0))
        found.append((here, leader, kind))
        here += width
    return found


def line_height(look, size):
    """How high the lines of a paragraph with the look are if its letters have this size, in points; None if the document
    says nothing."""
    text = look.get("line-height")
    return None if text is None else float(text[:-2]) if text.endswith("pt") else float(text) * size * 1.17


def without(look, *names):
    """The look text without the properties with these names."""
    return css({name: value for name, value in looks(look).items() if name not in names})


def brightness(colour):
    """How bright a colour such as "#ff8000" is, from 0 to 255."""
    red, green, blue = (int(colour[n:n + 2], 16) for n in (1, 3, 5))
    return 0.3 * red + 0.59 * green + 0.11 * blue


def readable(root):
    """Give the words colours in which they can be read: see show_pale and show_on_dark."""
    show_pale(root)
    show_on_dark(root)


def show_on_dark(root):
    """Make words white that have no colour of their own and stand on a dark one. Word processors do so by themselves; e-readers
    and web browsers do not."""
    def dark(colour):
        return bool(colour) and brightness(colour) < 90

    def ground_of(el):
        return looks(el.get(STYLE)).get("background-color") or el.get(FILL)
    if not any(dark(look.get("background-color")) or dark(el.get(FILL)) for el in root.iter() if isinstance(el.tag, str)
               for look in (looks(el.get(STYLE) or el.get("style") if el.get(STYLE) or el.get("style") else ""),)):
        return
    white = "color:#ffffff"
    found = []

    def walk(el, ground, coloured):
        name, outer = el.tag.rsplit("}", 1)[-1], ground
        if el.tag == LOOK:
            look = looks(el.get("style"))
            ground, coloured = look.get("background-color") or ground, coloured or "color" in look
        elif name == "title":
            for p in el:
                look = looks(p.get(STYLE))
                if dark(look.get("background-color")) and look.get("color", "#000000") == "#000000":
                    p.set(STYLE, joined(p.get(STYLE), white))
            return
        else:
            ground = ground_of(el) or ground
        behind = el.get(FILL) or outer  # the look of a cell is that of its first paragraph
        if el.text and el.text.strip() and dark(ground) and not coloured:
            found.append((el, "text"))
        for child in el:
            if isinstance(child.tag, str):
                if child.tag == PAR:  # the paragraph is what follows it
                    ground = ground_of(child) or behind
                elif child.tag not in (MATH, LABEL, COMMENT, TAB) and child.tag.rsplit("}", 1)[-1] not in ("image", "binary", "a"):
                    walk(child, ground, coloured)
            if child.tail and child.tail.strip() and dark(ground) and not coloured:
                found.append((child, "tail"))
    for part in root.iter("{*}body", TITLE):
        walk(part, None, False)
    for el, side in found:
        made = el.makeelement(LOOK, {"style": white})
        made.text = getattr(el, side)
        setattr(el, side, None)
        if side == "text":
            el.insert(0, made)
        else:
            el.addnext(made)


def show_pale(root):
    """Take the colour off white and nearly white words that would stand on white paper, where nobody could read them: what was
    dark behind them, such as a box or the page of an e-book, is not in the result."""
    for el in list(root.iter(LOOK, WORDS, FIELD, "{*}p")):
        name = STYLE if el.get(STYLE) else "style"
        look = looks(el.get(name))
        if not look.get("color") or min(int(look["color"][n:n + 2], 16) for n in (1, 3, 5)) < 0xF0:
            continue
        around = [el, *el.iterancestors()]
        behind = any(part.get(FILL) or "background-color" in looks(part.get(STYLE) or part.get("style")) for part in around)
        head = next((part for part in around if part.tag == HEAD), None)
        title = el.getparent() is not None and el.getparent().tag.rsplit("}", 1)[-1] == "title"
        if not behind and title:
            el.set(name, joined(el.get(name), "color:#000000"))
        elif not behind and (head is None or not any(logo.get("side") and not logo.get("wrap") for logo in head.iter(LOGO))):
            left = without(el.get(name), "color")
            if left:
                el.set(name, left)
            else:
                del el.attrib[name]


def own_size(root):
    """The size of ordinary text of the document in the book root, in points; None if it does not say one."""
    size = root.get(SIZE) or ""
    return max(6, min(72, float(size))) if re.fullmatch(r"\d{1,2}(\.\d{1,2})?", size) else None


def user_letters(root, font=False, scale=1):
    """The user has chosen a font (font) or a text size: take the fonts off the looks in the book root, and make their sizes
    scale times as large, so that larger and smaller text stays so."""
    for el in root.iter():
        for name in (STYLE, "style") if isinstance(el.tag, str) else ():
            look = looks(el.get(name))
            if not ("font-family" in look and font or "font-size" in look and scale != 1):
                continue
            if font:
                look.pop("font-family", None)
            if "font-size" in look:
                look["font-size"] = pt(max(2, min(length(look, "font-size") * scale, 200)))
            if css(look):
                el.set(name, css(look))
            else:
                del el.attrib[name]


def settle_headings(root):
    """Headings in the font of the ordinary text need not name it. And where a paragraph that the document has as a heading has
    become ordinary text of the book, give its letters their look."""
    fonts = {"font-family": root.get(FONT), "font-size": f"{root.get(SIZE)}pt"}
    for el in list(root.iter("{*}p", "{*}subtitle")):
        look = looks(el.get(STYLE))
        if "font-weight" not in look:
            continue
        if el.getparent().tag.rsplit("}", 1)[-1] == "title":
            if look.get("font-family") == fonts["font-family"]:
                el.set(STYLE, without(el.get(STYLE), "font-family"))
            continue
        place = el.tag.rsplit("}", 1)[0] + "}"
        own = {name: look[name] for name in OF_HEADINGS[:5] if name in look and look[name] not in ("#000000", fonts.get(name))}
        el.set(STYLE, without(el.get(STYLE), *OF_HEADINGS))
        for tag, wanted in ((LOOK, css(own)), (place + "strong", look["font-weight"] == "bold"),
                            (place + "emphasis", look.get("font-style") == "italic")):
            if wanted:
                inner = el.makeelement(tag, {"style": wanted} if tag == LOOK else {})
                inner.text, el.text = el.text, None
                inner.extend(list(el))
                el.append(inner)


def cut_lines(look, count):
    """The looks of the lines, count of them, that a paragraph with the look text becomes where it has line breaks: only the
    first is set in and has the room above it, only the last the room below."""
    if count < 2:
        return [look] * count
    found = looks(look)
    said = "margin-top" in found or "margin-bottom" in found
    zero = {"margin-top": "0pt", "margin-bottom": "0pt"} if said else {}
    made = []
    for n in range(count):
        this = dict(found)
        if n:
            this.update({name: value for name, value in zero.items() if name == "margin-top"})
            this.pop("text-indent", None)
        if n < count - 1:
            this.update({name: value for name, value in zero.items() if name == "margin-bottom"})
        made.append(css(this))
    return made


# ---------- the lines of table cells ----------
EDGE = re.compile(r"^(none|single|double|dotted|dashed|ridge|groove) (\d{1,2}(?:\.\d{1,2})?) (#[0-9a-f]{6})$")
NO_EDGE = "none 0 #000000"
EDGE_KINDS = {"dotted": "dotted", "dotDash": "dashed", "dotDotDash": "dashed", "dashed": "dashed", "dashSmallGap": "dashed",
              "double": "double", "triple": "double", "threeDEmboss": "ridge", "threeDEngrave": "groove", "nil": "none",
              "none": "none"}  # Word's names; others are single
OF_THREE = ("double", "ridge", "groove")  # lines three times as thick as they say: two with room between, or three shades


def edge(kind, size, colour=None):
    """The text for a line of this kind ("single", "double", "dotted", "dashed", "ridge", "groove" or "none"), size points thick."""
    if kind == "none" or not size:
        return NO_EDGE
    return f"{kind} {max(0.25, min(size, 20)):.2f} {colour or '#000000'}"


def edges(cell):
    """{side: (kind, thickness in points, colour)} of a table cell for all four SIDES, or None if the document says nothing
    of its lines."""
    parts = (cell.get(LINES) or "").split(",")
    if len(parts) != 4:
        return None
    found = {}
    for side, part in zip(SIDES, parts):
        m = EDGE.match(part)
        if not m:
            return None
        found[side] = m[1], float(m[2]), m[3]
    return found


def set_edges(cell, sides):
    """Write the lines {side: text as edge() gives it} into the element cell; a side that is not there has none."""
    cell.set(LINES, ",".join(sides.get(side, NO_EDGE) for side in SIDES))


def share_edges(cells):
    """Where two cells meet, both get the line that is seen there: the thicker one, or the only one. cells: {cell:
    ((first row, last row, first column, span), {side: line})}; the lines are changed in place."""
    places = {}
    for (first, last, col, span), sides in cells.values():
        for r in range(first, last + 1):
            for c in range(col, col + span):
                places[r, c] = sides

    def weight(line):
        return float(line.split(" ")[1]) if line else -1
    for (first, last, col, span), sides in cells.values():
        for here, there, spots in (("bottom", "top", [(last + 1, c) for c in range(col, col + span)]),
                                   ("right", "left", [(r, col + span) for r in range(first, last + 1)])):
            others = [other for other in {id(places[at]): places[at] for at in spots if at in places}.values()
                      if other is not sides]
            for other in others:
                if weight(sides.get(here)) >= weight(other.get(there)):
                    if sides.get(here):
                        other[there] = sides[here]
                elif len(others) == 1:
                    sides[here] = other[there]


def columns_of(table, count, room):
    """The widths in points of the columns, count of them, of the element table, which has room points of room; None if the
    document does not say them, or says them for fewer columns."""
    try:
        widths = [float(width) for width in (table.get(COLUMNS) or "").split()]
    except ValueError:
        return None
    if not 0 < count <= len(widths) or not all(1 <= width < 5000 for width in widths):
        return None
    widths[count - 1:] = [sum(widths[count - 1:])]  # no cell begins in those after the last
    scale = min(1, room / sum(widths))
    return [width * scale for width in widths]


def set_columns(table, widths):
    if widths and len(widths) <= 200 and all(width and 1 <= width < 5000 for width in widths):
        table.set(COLUMNS, " ".join(pt(width)[:-2] for width in widths))


def is_row(el):
    return isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] == "tr"


def table_place(table):
    place = table.get(PLACE)
    return place if place in ("center", "right") else None


def table_indent(table):
    """How far the text in the first column of a table begins from the left edge of the text of the page, in points, or None."""
    place = table.get(PLACE) or ""
    return float(place[:-2]) if POINTS.match(place) else None


def row_height(row):
    """How high the row of a table is at least, in points, or None."""
    text = row.get(HEIGHT) or ""
    return min(float(text[:-2]), 600) if POINTS.match(text) and float(text[:-2]) > 0 else None


def set_height(row, height):
    if height and 1 <= height <= 2000:
        row.set(HEIGHT, pt(height))


USUAL_EDGE = "single 0.50 #000000"  # of a frame around a paragraph, if the document says nothing else
USUAL_RULE = "single 0.75 #000000"  # and of a line across the page


def is_special(line):
    """True if the line of a paragraph is not the thin black one that is drawn if a document says nothing of it."""
    return bool(EDGE.match(line or "")) and line not in (NO_EDGE, USUAL_EDGE)


def framed(look, sides):
    """The look text with lines on these sides of the paragraph. sides may be {side: line as edge() gives it, or ""}."""
    lines = sides if isinstance(sides, dict) else {}
    sides = [side for side in SIDES if side in sides]
    if not sides:
        return look or ""
    special = ",".join(f"{side} {lines[side]}" for side in sides if is_special(lines.get(side)))
    return joined(without(look, "border-lines"), f"border:{' '.join(sides)};border-lines:{special}")


def frame(text):
    """{side: line as edge() gives it, or "" for the usual one} of the sides of the paragraph with the look text that have
    a line."""
    found = looks(text)
    sides = dict.fromkeys(found.get("border", "").split(), "")
    for part in found.get("border-lines", "").split(",") if sides else ():
        side, _, line = part.partition(" ")
        if side in sides:
            sides[side] = line
    return sides


def frame_text(sides):
    """The sides, as framed() takes them, in one line of text for the attribute of a page."""
    lines = sides if isinstance(sides, dict) else {}
    return ",".join(f"{side} {lines.get(side) or ''}".strip() for side in SIDES if side in sides)


def frame_sides(text):
    """The sides, as framed() takes them, from what frame_text() gave."""
    return {side: line for side, _, line in (part.partition(" ") for part in (text or "").split(",")) if side in SIDES}


def line_parts(line, usual=USUAL_EDGE):
    """(kind, thickness in points, colour) of a line as edge() gives it; those of the usual line for another text."""
    m = EDGE.match(line or "") or EDGE.match(usual)
    return m[1], float(m[2]), m[3]


def css_line(line):
    """A line as edge() gives it for a style sheet, such as "1.5pt solid #ff0000"."""
    kind, size, colour = line_parts(line)
    if kind == "none":
        return "none"
    if kind in ("ridge", "groove"):
        return f"{max(3 * size, 1.5):.3g}pt {kind} {'#c0c0c0' if colour == '#000000' else colour}"  # black has no shades
    return f"{max(size, 1.5 if kind == 'double' else 0.75):.3g}pt {'solid' if kind == 'single' else kind} {colour}"


def frames(parts, place):
    """The parts (paragraphs and others) in groups: [(sides, [parts])]. Neighbours that begin at the same place and have
    lines on the same sides share one frame. place(part): its look text, None for what is no paragraph."""
    found = []
    last = None
    for part in parts:
        look = place(part)
        sides = frame(look)
        this = (sides, looks(look).get("margin-left")) if sides else None  # a frame of other lines is another one
        if found and this == last:
            found[-1][1].append(part)
        else:
            found.append((sides, [part]))
        last = this
    return found


def length(look, name):
    """A length of a look, in points (0 if it has none)."""
    return float(look[name][:-2]) if name in look else 0


class Picture(str):
    """The id of a picture in the book, with what is known about the place that shows it."""

    def __new__(cls, name, alt="", width=None, height=None, side=None, down=0):
        self = super().__new__(cls, name)
        self.details = {}
        alt = description(alt)
        if alt:
            self.details["alt"] = alt
        if wanted():
            for key, value in ((WIDTH, width), (HEIGHT, height)):
                if value and 1 <= value <= 5000:
                    self.details[key] = pt(value)
            if side in ("left", "right") and WIDTH in self.details:
                self.details[SIDE] = side
            elif down and 0.3 < abs(down) < 500 and WIDTH in self.details and HEIGHT in self.details:
                self.details[DOWN] = pt(down)
        return self


def place_pictures(pictures, look=None, lines=()):
    """pictures, those of a paragraph without text. In the file of a word processor each gets the place that the look of the
    paragraph gives it: its side, and how far it is set in ("justify": where the lines start). One that stood at a side of the
    text gets that side. look: None if it is not known. lines: the elements of the paragraph; with tabs or many spaces in them
    nobody can say where the picture stands."""
    placed = told(PLACED)
    if not wanted() or not NOW.get()[7] and not placed:
        return pictures
    found = looks(look)
    place = {name: found[name] for name in ("text-align", "margin-left", "margin-right", *("margin-top", "margin-bottom") * bool(placed)) if name in found}
    if "text-indent" in found:
        left = length(found, "margin-left") + length(found, "text-indent")
        place["margin-left"] = pt(max(0, left))
    if "text-align" not in place and holds("space"):  # par_look says it for all lines but those that run from right to left
        place = {"text-align": "right", "margin-right": place.get("margin-left", "")}
    moved = any(el.tag == TAB for line in lines for el in line.iter()) or "   " in "".join(
        text for line in lines for text in line.itertext())
    for picture in pictures:
        side = picture.details.get(SIDE)
        if side:
            picture.details[STYLE] = css({"text-align": side})
        elif look is not None and not moved:
            picture.details[STYLE] = css({"text-align": "justify", **place})
    return pictures


def picture_place(el, width, room, rtl=False):
    """("left", "center" or "right", how far it is set in from the left, from the right) for the picture el, shown so wide in
    a room so wide, in points. rtl: the book runs from right to left. A picture without a place stands in the middle."""
    found = looks(el.get(STYLE))
    if not found:
        return "center", 0, 0
    align, left, right = found.get("text-align"), length(found, "margin-left"), length(found, "margin-right")
    if align not in ("left", "center", "right"):
        align = "right" if rtl else "left"
        left, right = (right, left) if rtl else (left, right)
    free = max(0, room - width)
    if align == "center":
        return (align, left, right) if left + right <= free else (align, 0, 0)
    return (align, min(left, free), 0) if align == "left" else (align, 0, min(right, free))


def picture_size(el):
    """(width, height) in points that the picture element el is shown with; None for what is not known."""
    return tuple(float(el.get(name)[:-2]) if POINTS.match(el.get(name) or "") else None for name in (WIDTH, HEIGHT))


def reach(el, scale=1):
    """How far the picture el, shown scale times as large as it says, reaches below its line of text, in points."""
    value = el.get(DOWN) or ""
    return float(value[:-2]) * scale if POINTS.match(value) else 0


MOST_BESIDE = 0.65  # of the width of the text: beside a wider picture there is no room for words
USUAL_ROOM = 453  # points: the width of the text on a page of A4 with ordinary margins


def side_of(align, offset, width, room=None):
    """"left" or "right" for a picture that the text flows round; None if it takes the whole width or stands in the
    middle. align: what the document says of its place, or else offset: how far from the left end of the lines it begins.
    All lengths are in points; room is the width of the text."""
    room = room if room and room > 100 else USUAL_ROOM
    if not width or not 0 < width <= room * MOST_BESIDE:
        return None
    if align:
        return {"left": "left", "inside": "left", "right": "right", "outside": "right"}.get(align)
    return "left" if (offset or 0) + width / 2 <= room / 2 else "right"


def beside(el, room):
    """The side on which the picture element el stands beside the paragraph after it, or None if it gets a place of its
    own. room: the width of the text in points."""
    side = el.get(SIDE)
    width, _ = picture_size(el)
    if side not in ("left", "right") or not width or width > room * MOST_BESIDE:
        return None
    after = el.getnext()
    while after is not None and after.tag == el.tag and after.get(SIDE):
        after = after.getnext()
    if after is None or not isinstance(after.tag, str) or after.tag.rsplit("}", 1)[-1] != "p":
        return None
    return side


# ---------- lists ----------
KINDS = ("bullet", "decimal", "lower-alpha", "upper-alpha", "lower-roman", "upper-roman")
NUMBERED = re.compile(r"^(\(?)(\d{1,6}|[a-zA-Z]|[ivxlcdmIVXLCDM]{2,12})([.)]?)$")
BULLET = re.compile(r"^[•·▪◦●○■□➢✓❖–—*§\uf000-\uf0ff-]$")
ROMAN = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100, "d": 500, "m": 1000}


class Item:
    """The place of a paragraph in a list."""

    def __init__(self, kind, level, number=1, sign=".", name="0"):
        self.kind, self.number, self.sign, self.name = kind, number, sign, name
        self.level = max(0, min(level, MAX_LEVEL))

    def __str__(self):
        if self.kind == "more":
            return f"more {self.level}"
        return f"{self.kind} {self.level} {self.number} {self.sign or '_'} {self.name}"


def list_item(text):
    """The Item in the attribute text; its kind is "more" for a later paragraph of an item. None if text is none."""
    parts = (text or "").split(" ")
    if parts[0] == "more" and len(parts) == 2 and re.fullmatch(r"\d", parts[1]):
        return Item("more", int(parts[1]))
    if len(parts) != 5 or parts[0] not in KINDS or not re.fullmatch(r"\d", parts[1]) or \
            not re.fullmatch(r"\d{1,6}", parts[2]) or not re.fullmatch(r"[.)_]", parts[3]) or \
            not re.fullmatch(r"\w{1,20}", parts[4]):
        return None
    return Item(parts[0], int(parts[1]), int(parts[2]), parts[3].strip("_"), parts[4])


def roman(text):
    total = 0
    values = [ROMAN[c] for c in text.lower()]
    for this, after in zip(values, values[1:] + [0]):
        total += -this if this < after else this
    return total


def level_by_name(names):
    """The level of a list that only the name of the style says: "List Bullet 2" is the second one (1)."""
    found = [re.fullmatch(r"list (?:bullet|number) ([2-5])", name.lower()) for name in names]
    return next((int(m[1]) - 1 for m in found if m), 0)


def from_label(label, level, name, kind=None):
    """The Item for a bullet or number as a file shows it, such as "•", "3." or "b)"; None if it is of another form
    (such as "2.1.4" or "Chapter 1:"), which stays text. kind, if known, tells "i." the letter from "i." the number."""
    label = label.strip()
    if BULLET.match(label):
        return Item("bullet", level, name=name)
    m = NUMBERED.match(label)
    if not m or m[1] or not m[3]:
        return None
    text = m[2]
    if text.isdigit():
        return Item("decimal", level, int(text), m[3], name)
    case = "lower" if text.islower() else "upper"
    if kind not in ("alpha", "roman"):
        kind = "alpha" if len(text) == 1 and text.lower() != "i" else "roman"
    if kind == "alpha":
        return Item(case + "-alpha", level, ord(text.lower()) - 96, m[3], name) if len(text) == 1 else None
    if any(c not in ROMAN for c in text.lower()):
        return None
    return Item(case + "-roman", level, roman(text), m[3], name)


def label_text(item):
    """The bullet or number that item shows, such as "•" or "3."."""
    if item.kind == "bullet":
        return "•"
    n = item.number
    if item.kind.endswith("alpha"):
        text = chr(97 + (n - 1) % 26) * min((n - 1) // 26 + 1, 20) if n else "0"
    elif item.kind.endswith("roman"):
        text = ""
        for value, letters in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"),
                               (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            text += letters * min(n // value, 20)
            n %= value
    else:
        text = str(n)
    return (text.upper() if item.kind.startswith("upper") else text) + item.sign


RUSSIAN_LETTERS = "абвгдежзиклмнопрстуфхцчшщэюя"  # the letters that office programs count with


def counted(n, kind):
    """The number n without a sign after it, as kind asks: one of KINDS, "lower-russian", "upper-russian" or "zero"
    (01, 02, ...)."""
    if kind in ("lower-russian", "upper-russian"):
        text = RUSSIAN_LETTERS[(n - 1) % 28] * min((n - 1) // 28 + 1, 20) if n else "0"
        return text.upper() if kind == "upper-russian" else text
    if kind == "zero":
        return f"{n:02d}"
    return "" if kind == "bullet" else label_text(Item(kind, 0, n, ""))


def take_label(p):
    """Take the bullet or number out of the paragraph p, which a real list shows by itself."""
    first = p[0] if len(p) else None
    if first is None or first.tag != LABEL or (p.text or "").strip():
        return
    tail = first.tail
    p.remove(first)
    p.text = (p.text or "").strip() + (tail or "").lstrip(" ")


class Counter:
    """Follows the numbers of lists, to know where one does not simply go on."""

    def __init__(self):
        self.reached = {}

    def goes_on(self, item):
        """True if item has the number that a word processor would give it by itself."""
        counts = self.reached.setdefault(item.name, {})
        for deeper in [level for level in counts if level > item.level]:
            del counts[deeper]
        expected = counts.get(item.level, 0) + 1
        counts[item.level] = item.number
        return item.kind == "bullet" or item.number == expected


# ---------- table cells ----------
def cell_parts(cell):
    """The content of a table cell in pieces: [("p", paragraph element, look, list text) or ("table", element)].
    The paragraphs are copies, so the book itself stays as it is."""
    parts, current = [], None

    def start(look, item):
        nonlocal current
        current = cell.makeelement("p", {})
        parts.append(("p", current, look, item))

    start(cell.get(STYLE), cell.get(LIST))
    current.text = cell.text
    for child in cell:
        if child.tag == PAR:
            start(child.get(STYLE), child.get(LIST))
            current.text = child.tail
        elif child.tag == TABLE:
            parts.append(("table", child))
            start(None, None)
            current.text = child.tail
        else:
            current.append(copy.deepcopy(child))
    for part in parts:  # the spaces between the paragraphs are for writers that make one line of them
        if part[0] == "p":
            part[1].text = (part[1].text or "").lstrip(" ")
            if len(part[1]):
                part[1][-1].tail = (part[1][-1].tail or "").rstrip(" ")
            else:
                part[1].text = part[1].text.rstrip(" ")
    return [part for part in parts if part[0] == "table" or part[1].text or len(part[1]) or frame(part[2])]


def has_parts(cell):
    """True for a table cell with several paragraphs, a table, a list or a look of its own, or in an inner table."""
    return cell.tag == CELL or cell.get(STYLE) is not None or cell.get(LIST) is not None or any(c.tag in (PAR, TABLE) for c in cell)


# ---------- comments, headers and footers ----------
MAX_COMMENTS = 20_000


class Logo(namedtuple("Logo", "kind id alt width height side x base y wrap", defaults=("", 0, "par", 0, ""))):
    """A picture in a header or footer, a piece of one of its lines. kind: "picture". id: its name in the book. width, height
    and all other lengths are in points. side: "" if it stands in the line like a letter, else the edge of the text
    ("left" or "right", or "center" for its middle) from which it is x away, to the right if that is above 0. It stands y
    below its line (base is "par") or the upper edge of the page ("top"), or above the lower edge of the page
    ("bottom"). wrap: "square" if words stand beside it, "line" if none do, "" if it is behind the text."""

    @classmethod
    def of(cls, id, alt, width, height, *place):
        """The same from what a file says; None if it is no picture that can be shown."""
        if not id or not all(size and 1 <= size <= 5000 for size in (width, height)):
            return None
        return cls("picture", str(id), description(alt), round(width, 2), round(height, 2), *place)

    def paler(self, change, gain, black):
        """The same with a paler picture, as many documents have behind their text. change: gives the name of the picture
        with that name after fb2_pictures.paler, or None."""
        name = change(self.id, gain, black) if gain != 1 or black else None
        return self._replace(id=name) if name else self

    def element(self, make):
        """The element for it. make: the function that makes an element."""
        el = make(LOGO)
        for name, value in (("href", "#" + self.id), ("alt", self.alt), (WIDTH, pt(self.width)), (HEIGHT, pt(self.height)),
                            ("side", self.side), *([("x", pt(self.x)), ("base", self.base), ("y", pt(self.y)), ("wrap", self.wrap)]
                                                  if self.side else [])):
            if value:
                el.set(name, value)
        return el

    @classmethod
    def read(cls, el):
        def length(name):
            return float(el.get(name)[:-2]) if POINTS.match(el.get(name) or "") else 0
        place = ()
        if el.get("side") in ("left", "right", "center"):
            place = (el.get("side"), length("x"), el.get("base") if el.get("base") in ("top", "bottom") else "par", length("y"),
                     el.get("wrap") if el.get("wrap") in ("square", "line") else "")
        return cls.of((el.get("href") or "").removeprefix("#"), el.get("alt"), *picture_size(el), *place)


class Words(str):
    """A text in a line of a header or footer that is bold, coloured or the like. marks: names of FB2 marks ("strong",
    "emphasis", "strikethrough", "sup", "sub", "code") and an entry of text_look()."""

    def __new__(cls, text, marks=()):
        self = super().__new__(cls, text)
        self.marks = frozenset(marks)
        return self


class Field(tuple):
    """The number of the page, or of all pages, as Extras.head takes it, with marks as Words has them."""

    def __new__(cls, piece, marks=()):
        self = super().__new__(cls, piece)
        self.marks = frozenset(marks)
        return self


PLAIN_MARKS = ("strong", "emphasis", "strikethrough", "sup", "sub", "code")  # in the order in which they are written


def marks_of(piece):
    """({names of FB2 marks}, look text) of a piece of a header or footer; for its address see link_of."""
    marks = getattr(piece, "marks", ())
    return {mark for mark in marks if mark in PLAIN_MARKS}, next((mark[1] for mark in marks if isinstance(mark, tuple) and mark[0] == "look"), "")


def link_of(piece):
    """The web address to which a piece of a header or footer leads, or ""."""
    return next((mark[1] for mark in getattr(piece, "marks", ()) if isinstance(mark, tuple) and mark[0] == "link"), "")


def marked(piece, marks):
    """The piece, a text or the number of a page, with these marks."""
    marks = [mark for mark in marks if mark in PLAIN_MARKS or isinstance(mark, tuple) and mark[0] in ("look", "link")]
    if not marks:
        return piece
    return Words(piece, marks) if isinstance(piece, str) else Field(piece, marks)


def joined_pieces(pieces):
    """The pieces with neighbouring texts of the same marks joined into one."""
    found, texts = [], []

    def finish():
        if texts:
            found.append(marked("".join(texts), marks))
            texts.clear()
    marks = frozenset()
    for piece in pieces:
        if isinstance(piece, str):
            if getattr(piece, "marks", frozenset()) != marks:
                finish()
                marks = getattr(piece, "marks", frozenset())
            if piece:
                texts.append(piece)
        else:
            finish()
            found.append(piece)
    finish()
    return found


def put_line(parent, align, pieces):
    """Add a line of a header or footer (see Extras.head) to the element parent."""
    from lxml import etree
    line = etree.SubElement(parent, LINE)
    if align in ("center", "right", "end"):
        line.set("align", "center" if align == "center" else "right")
    for piece in pieces:
        names, look = marks_of(piece)
        said = {**({"marks": " ".join(name for name in PLAIN_MARKS if name in names)} if names else {}), **({"style": look} if look else {}), **({"href": link_of(piece)} if link_of(piece) else {})}
        if isinstance(piece, str):
            if said:
                etree.SubElement(line, WORDS, said).text = clean(piece)
            else:
                add_text(line, clean(piece))
        elif piece[0] == "frame":
            line.set(STYLE, css(looks(piece[1])))
            if len(piece) > 2 and piece[2]:
                line.set("room", f"{piece[2]:g}")
        elif piece[0] == "table":
            line.append(piece[1])
        elif isinstance(piece, Logo):
            line.append(piece.element(etree.Element))
        else:
            etree.SubElement(line, FIELD, {**dict(zip(("kind", "format"), piece)), **said})
    return line


def read_line(line):
    """(alignment, [pieces]) of the element LINE, as Extras.head takes it."""
    def text_of(el):
        marks = [name for name in (el.get("marks") or "").split() if name in PLAIN_MARKS]
        look = css(looks(el.get("style")))
        return marks + ([("look", look)] if look else []) + ([("link", el.get("href"))] if el.get("href") else [])
    room = line.get("room") or ""
    room = float(room) if re.fullmatch(r"\d{1,4}(\.\d{1,3})?", room) else 0
    pieces = [("frame", line.get(STYLE), room) if css(looks(line.get(STYLE))) else "", line.text or ""]
    for part in line:
        if part.tag == LOGO:
            pieces.append(Logo.read(part) or "")
        elif part.tag == TABLE:
            pieces.append(("table", part))
        elif part.tag == WORDS:
            pieces.append(marked(part.text or "", text_of(part)))
        else:
            form = (part.get("format"),) if part.get("format") in NUMBERS else ()
            pieces.append(marked(("pages" if part.get("kind") == "pages" else "page", *form), text_of(part)))
        pieces.append(part.tail or "")
    return line.get("align", ""), [piece for piece in pieces if piece]


def pieces_in(lines):
    """All pieces of the lines of a header or footer, with those in its tables."""
    for _, pieces in lines:
        for piece in pieces:
            yield piece
            if isinstance(piece, tuple) and piece[0] == "table":
                yield from pieces_in(map(read_line, piece[1].iter(LINE)))


HEAD_MARK = "{%s}lines" % K + "-at"  # attribute of a paragraph in a table cell: it stands for these lines (see head_table)


def head_table(table, contents):
    """The lines for a table in a header or footer, whose cells keep their places. table: the element of the table; each
    paragraph in its cells with the attribute HEAD_MARK stands for the lines contents[its number]. Pictures that stand by
    themselves come before the table."""
    from lxml import etree
    made = etree.Element(TABLE)
    free, shown, cells = [], False, []

    def copy_said(source, into, *names):
        for name in names:
            if source.get(name):
                into.set(name, source.get(name))
    copy_said(table, made, COLUMNS, PLACE)
    for tr in table.iter():
        if not is_row(tr):
            continue
        row = etree.SubElement(made, ROW)
        copy_said(tr, row, HEIGHT)
        for td in tr:
            cell = etree.SubElement(row, CELL)
            copy_said(td, cell, "colspan", "rowspan", LINES, VALIGN, FILL)
            fill = re.search(r"background-color:\s*(#[0-9a-f]{6})", td.get("style") or "")
            if fill and look_wanted():
                cell.set(FILL, fill[1])
            lines = [line for p in td.iter() if isinstance(p.tag, str) and p.get(HEAD_MARK) for line in contents[int(p.get(HEAD_MARK))]]
            for n, (align, pieces) in enumerate(lines):
                free += [piece for piece in pieces if isinstance(piece, Logo) and piece.side]
                lines[n] = align, [piece for piece in pieces if not (isinstance(piece, Logo) and piece.side)]
            lines = [line for line in lines if line[1]] if any(map(is_shown, lines)) else []
            shown = shown or bool(lines)
            cells.append((cell, lines))
    for row in [row for row in made if not len(row)]:
        made.remove(row)
    above = [("", free)] if free else []
    if not shown:
        return above
    for cell, lines in cells:
        for align, pieces in lines or [("", [])]:
            put_line(cell, align, pieces)
    return above + [("", [("table", made)])]


def at_breaks(pieces):
    """The pieces of a paragraph of a header or footer, divided at its line breaks, which are "\n": the first lines, as many
    as a header or footer can have, and one more."""
    rows = [[]]
    for piece in pieces:
        if piece == "\n":
            if len(rows) > MAX_HEAD_LINES:
                break
            rows.append([])
        else:
            rows[-1].append(piece)
    return rows


HTML_MARKS = {"strong": "strong", "b": "strong", "em": "emphasis", "i": "emphasis", "s": "strikethrough", "sup": "sup", "sub": "sub"}
HEAD_SAID = "data-konvertum-mark"  # what the readers mark with it: a tab, a new page, the label of a list
HEAD_FRAME = "data-konvertum-frame"


def html_lines(blocks, room, base=""):
    """The lines of a header or footer, as Extras.head takes them, that a reader has read as a page of HTML. blocks: its
    paragraphs and tables; ("mark", (look,)) stands for an empty paragraph. In the paragraphs, elements FIELD and LOGO stand
    for the numbers of pages and the pictures. room: how wide the text is; base: the look of ordinary text."""
    base = looks(exact_look(base))
    lines = []

    def line(look, sides, css_text, pieces):
        align = re.search(r"text-align:\s*(center|right)", css_text or "")
        look = head_look(framed(look, sides), room)
        for row in at_breaks(pieces):
            lines.append((align[1] if align else "", look + joined_pieces(row)))

    breaks = [0]  # the line breaks in the paragraph being read

    def walk(el, pieces, marks, look, depth):
        def add(text):
            if text:
                pieces.append(marked(text.replace("\n", " "), [*marks, ("look", look)] if look else marks))
        add(el.text)
        for child in el if depth < 60 else ():
            if breaks[0] > MAX_HEAD_LINES:  # more lines than a header or footer can have
                return
            said, name = child.get(HEAD_SAID) or "", child.tag
            if name == LOGO:
                pieces += [logo for logo in [Logo.read(child)] if logo]
            elif name == FIELD:
                piece = (child.get("kind"), child.get("format")) if child.get("format") in NUMBERS else (child.get("kind"),)
                pieces.append(marked(piece, [*marks, ("look", look)] if look else marks))
            elif said == "tab":
                add("\t")
            elif name == "br":
                pieces.append("\n")
                breaks[0] += 1
            elif name == "img":
                size = [points(length) for length in re.findall(r"(?:width|height): ([^;]+)", child.get("style") or "")[:2]]
                logo = Logo.of(child.get("src"), child.get("alt"), *size) if len(size) == 2 else None
                pieces += [logo] if logo else []
            elif isinstance(name, str) and said.partition(" ")[0] not in ("page", "comment"):
                own = {key: value for key, value in looks(exact_look(child.get("style"))).items() if base.get(key) != value}
                own.update(looks(child.get(STYLE)))
                if name == "u":
                    own.setdefault("text-decoration", "underline")
                walk(child, pieces, marks | ({HTML_MARKS[name]} if name in HTML_MARKS else set()), joined(look, css(own)), depth + 1)
            add(child.tail)
    for block in blocks:
        kind, el = block if isinstance(block, tuple) else ("p", block)
        if kind == "mark":
            if isinstance(el, tuple):
                line(el[0], {}, el[0], [])
        elif kind == "table" or getattr(el, "tag", None) == "table":
            contents = []
            cells = [td for td in el.iter("td") if next(td.iterancestors("table")) is el]
            if len(cells) > MAX_HEAD_CELLS:
                for td in cells:
                    if len(lines) >= MAX_HEAD_LINES:
                        break
                    lines += html_lines(list(td), room, css(base))
                continue
            for td in el.iter("td"):
                if next(td.iterancestors("table")) is el:
                    contents.append(html_lines(list(td), room, css(base)))
                    del td[:]
                    td.append(el.makeelement("p", {HEAD_MARK: str(len(contents) - 1)}))
            lines += head_table(el, contents)
        elif hasattr(el, "tag"):
            pieces, breaks[0] = [], 0
            walk(el, pieces, frozenset(), "", 0)
            line(el.get(STYLE), frame_sides(el.get(HEAD_FRAME)), el.get("style"), pieces)
    return lines


def exact_look(text):
    """What the style sheet text says of the letters, as looks() reads it."""
    found = dict(re.findall(r"([\w-]+):\s*([^;]+)", text or ""))
    size = found.get("font-size", "")
    entry = text_look(
        fore=color(found.get("color")), back=color(found.get("background-color")), font=family(found.get("font-family")),
        size=None if size.endswith("%") else points(size), small="small" in found.get("font-variant", ""))
    return entry[1] if entry else ""


def head_look(look, room, every=False):
    """The piece of a line of a header or footer that says how it looks: the lines around it, its indents and its tab
    stops; [] if there is nothing to say. look: as par_look and framed give it; room: the width of the text on the page.
    The usual stops, in the middle and at the right end, are left out: those of the result do the same. every: with the
    colour behind it and its height too, which a PDF file tells for the whole line."""
    known = ("border", "border-lines", "tab-stops", "margin-left", "margin-right", "text-indent", *(("background-color", "border-room", "line-height", "margin-top") if every else ()))
    found = {name: value for name, value in looks(look).items() if name in known}
    stops = tab_stops(found)
    if [kind for _, kind, _ in stops] == ["c", "r"] and not any(leader for *_, leader in stops) and abs(stops[0][0] - stops[1][0] / 2) < 30:
        found.pop("tab-stops")
    text = css(found)
    return [("frame", text, round(room or 0, 1))] if text else []


def head_stops(piece, room):
    """The tab stops, as tab_stops gives them, of a line of a header or footer whose text is room points wide. piece: what
    head_look gave for it. They keep their place in relation to the width of the text."""
    stops = tab_stops(looks(piece[1]))
    scale = room / piece[2] if len(piece) > 2 and piece[2] > 72 else 1
    return [(min(place * scale, room) if kind == "r" or place * scale > room - 20 else place * scale, kind, leader) for place, kind, leader in stops]


def logo_place(page, size, across, down, wrap, frame=None):
    """The last members of a Logo for a picture of this size that does not stand in a line. page: (width, height, and the
    margins at the left, right, top and bottom) of the page. across, down: (what its place is measured from, how it is
    lined up there or "", how far from its beginning it is): "page", "text" (the page without its margins), one of the
    margins "left", "right", "top" and "bottom", or for down "par", its paragraph. frame: the size that the document gives,
    if the picture is a turned one that reaches beyond it on all sides."""
    if frame is not None:
        across, down = (place if place[1] else (*place[:2], (place[2] or 0) + (frame[n] - size[n]) / 2) for n, place in enumerate((across, down)))
    wide, high, left, right, top, bottom = page

    def at(place, areas, length):
        area, align, offset = place
        start, end = areas.get(area, areas["text"])
        return {"left": start, "top": start, "right": end - length, "bottom": end - length,
                "center": (start + end - length) / 2}.get(align, start + (offset or 0))
    x = at(across, {"page": (0, wide), "text": (left, wide - right), "left": (0, left), "right": (wide - right, wide)}, size[0])
    middle = x + size[0] / 2
    if abs(middle - (left + wide - right) / 2) < 6 or across[1] == "center" and across[0] in ("page", "text"):
        side, x = "center", 0
    elif middle < wide / 2:
        side, x = "left", x - left
    else:
        side, x = "right", x + size[0] - (wide - right)
    if down[0] == "par":
        return side, x, "par", max(-1000, min(down[2] or 0, 1000)), wrap
    y = at(down, {"page": (0, high), "text": (top, high - bottom), "top": (0, top), "bottom": (high - bottom, high)}, size[1])
    if y + size[1] / 2 < high / 2:
        return side, x, "top", y, wrap
    return side, x, "bottom", high - y - size[1], wrap


def logo_room(lines, kind, height, distance):
    """How much of the page, from its nearer edge, the pictures of a header or footer need, in points; those that have a place
    of their own and cover much of the page are left aside. height: of the page. distance: from its edge to the lines."""
    base = "top" if kind == "header" else "bottom"
    room = [piece.y + piece.height for _, pieces in lines for piece in pieces if isinstance(piece, Logo) and piece.side
            and piece.base == base and piece.height < height / 4]
    if kind == "header":
        room += [distance + 15 * n + piece.y + piece.height for n, (_, pieces) in enumerate(lines) for piece in pieces
                 if isinstance(piece, Logo) and piece.side and piece.base == "par" and piece.height < height / 4]
    if any(isinstance(piece, Logo) and not piece.side for piece in pieces_in(lines)):
        room.append(distance + height_of(lines))
    return max([size for size in room if size < height / 3], default=0)


def height_of(lines):
    """About how high the lines of a header or footer will be, in points."""
    high = 0
    for _, pieces in lines:
        table = next((piece[1] for piece in pieces if isinstance(piece, tuple) and piece[0] == "table"), None)
        if table is not None:
            high += sum(max([height_of(list(map(read_line, cell.iterfind(LINE)))) for cell in row], default=0) for row in table)
        else:
            high += max([piece.height + 4 for piece in pieces if isinstance(piece, Logo) and not piece.side], default=0) or 15
    return high


def logo_indents(lines, kind, distance, room):
    """[(left, right)] for the lines of a header or footer: how far their text is from the edges of the text of the page,
    in points, so that it stands beside the pictures there. Not all programs move the text away from these by themselves.
    distance: from the edge of the page to the lines; room: the width of the text."""
    high, found = 15, []  # about the height of a line
    start = distance if kind == "header" else distance + high * len(lines)
    for n in range(len(lines)):
        sides = {"left": 0, "right": 0}
        for k, (_, pieces) in enumerate(lines[:n + 1]):
            for logo in pieces:
                if not isinstance(logo, Logo) or logo.side not in sides or logo.wrap != "square":
                    continue
                if logo.base == "par":
                    top = logo.y + (k - n) * high
                elif (logo.base == "top") == (kind == "header"):
                    top = logo.y - start - n * high if kind == "header" else start - n * high - logo.y - logo.height
                else:
                    continue
                if top < high - 3 and top + logo.height > 3:
                    sides[logo.side] = max(sides[logo.side], logo.width + 6 + (logo.x if logo.side == "left" else -logo.x))
        found.append((sides["left"], sides["right"]) if sum(sides.values()) < room * 0.75 else (0, 0))
    return found


def is_shown(line):
    """True if a line of a header or footer shows more than empty room."""
    return any((piece[0] != "frame" or bool(frame(piece[1]))) if isinstance(piece, tuple) else piece.strip() for piece in line[1])


class Extras:
    """The comments, headers and footers that a reader finds, which attach() puts into the book."""

    def __init__(self):
        self.comments = {}  # number -> (author, date, [lines])
        self.skipped = 0  # comments beyond MAX_COMMENTS
        self.heads = []  # ("header" or "footer", "default", "first" or "even", [(alignment, [pieces])], part)
        self.parts = 1  # how many parts of the document have headers and footers, or page numbers, of their own
        self.pages = {}  # number of a part -> its Pages, unless it goes on counting as usual
        self.renumbered = set()  # the parts that differ from the one before only in their page numbers

    def comment(self, author, date, lines):
        """The number of a new comment."""
        number = len(self.comments) + 1
        self.set_comment(number, author, date, lines)
        return number

    def set_comment(self, number, author, date, lines):
        self.comments[number] = (clean(author)[:200], date if re.match(r"^\d{4}-\d\d-\d\dT\d\d:\d\d", date or "") else "",
                                 [clean(line) for line in lines] or [""])

    def skipped_note(self):
        """The message about the comments beyond MAX_COMMENTS, as a list."""
        return [f"The document has too many comments in the margin. Comments left out: {self.skipped}."] if self.skipped else []

    def head(self, kind, page, lines):
        """A header or footer. The pieces of a line are texts (plain ones or Words), ("page",) or ("pages",) for the number of
        the page and of all pages, with a second member if it is shown in one of the NUMBERS of its own (a Field if it has
        marks), pictures (Logo), what head_look() gives, and tables that head_table() made."""
        if any(map(is_shown, lines)):
            self.heads.append((kind, page, lines, self.parts))
        elif page != "default":  # an empty one keeps the header of the other pages off these
            self.heads.append((kind, page, [], self.parts))

    def has_words(self):
        """Whether a header or footer says more than the number of the page: that is worth keeping even above an empty text."""
        return any(isinstance(piece, str) and re.search(r"\w", piece) or isinstance(piece, tuple) and piece[0] == "table"
                   for *_, lines, _ in self.heads for piece in pieces_in(lines))

    def attach(self, root, files=None):
        """files: {name of a picture: (its data, its kind)}; those in headers and footers go into the book."""
        from lxml import etree
        if self.comments:
            holder = etree.SubElement(root, COMMENTS)
            for number, (author, date, lines) in self.comments.items():
                note = etree.SubElement(holder, NOTE, number=str(number), author=author, date=date)
                for line in lines:
                    etree.SubElement(note, LINE).text = line
        shown = {part for *_, lines, part in self.heads if lines}
        numbered = any(isinstance(piece, tuple) and piece[0] == "page" for *_, lines, _ in self.heads for piece in pieces_in(lines))
        if not numbered:  # then only the page on which a part begins counts
            self.pages = {part: pages._replace(format="", start=None) for part, pages in self.pages.items()
                          if pages.side or pages.turned or pages.columns or pages.border or pages.paper}
        leave_out_parts(root, bool(shown or self.pages), () if numbered else self.renumbered - set(self.pages))
        for part, pages in self.pages.items():
            etree.SubElement(root, PAGES, {name: str(value) for name, value in zip(Pages._fields, pages) if value not in ("", None)},
                             part=str(part))
        for kind, page, lines, part in self.heads if shown else ():
            head = etree.SubElement(root, HEAD, kind=kind, page=page)
            if part > 1:
                head.set("part", str(part))
            for line in copy.deepcopy(lines[:MAX_HEAD_LINES]):  # several parts can share a table
                put_line(head, *line)
        for number, name in enumerate(dict.fromkeys(el.get("href")[1:] for el in root.iter(LOGO)) if files else (), 1):
            if name in files:
                data, kind = files[name]
                id = f"head{number}.{name.rsplit('.', 1)[-1]}"
                el = etree.SubElement(root, root.tag.rsplit("}", 1)[0] + "}binary", {"id": id, "content-type": kind})
                el.text = base64.b64encode(data).decode("ascii")
                for logo in root.iter(LOGO):
                    if logo.get("href") == "#" + name:
                        logo.set("href", "#" + id)


# How page numbers are written: Word's names -> those of the field PAGE
NUMBERS = {"decimal": "Arabic", "lowerRoman": "roman", "upperRoman": "ROMAN", "lowerLetter": "alphabetic",
           "upperLetter": "ALPHABETIC", "numberInDash": "ArabicDash"}
PAGE_FIELD = re.compile(r"\s*(PAGE|NUMPAGES)\b", re.I)
FIELD_FORMAT = re.compile(r"\\\*\s*(roman|alphabetic|arabicdash|arabic)\b", re.I)
MAX_PAGE = 1_000_000  # the largest number that a part may begin with


class Paper(namedtuple("Paper", "width height left right top bottom header footer")):
    """The size of a page, its margins, and how far the header and footer are from its edges, in points."""

    @classmethod
    def of(cls, width, height, left=None, right=None, top=None, bottom=None, header=None, footer=None):
        """The same from what a file says, which may be anything, or None where it says nothing; None if no text fits on it."""
        if not all(size and 100 <= size <= 1584 for size in (width, height)):  # the largest that Word takes
            return None
        left, right, top, bottom = (72 if size is None else min(abs(size), 1584) for size in (left, right, top, bottom))
        header, footer = (36 if size is None else min(max(size, 0), height / 3) for size in (header, footer))
        if width - left - right < 72 or height - top - bottom < 72:
            return None
        return cls(*(round(size, 2) for size in (width, height, left, right, top, bottom, header, footer)))

    def turned(self):
        return self._replace(width=self.height, height=self.width)

    def __str__(self):
        return " ".join(f"{size:g}" for size in self)


def user_paper(root, size=None, margin=None):
    """The user has chosen a paper size (its width and height) or margins, in points: they take the place of those of the
    document in the book root. If they do not fit together, the paper and margins of the Settings are used for that part."""
    for pages in root.iterfind(PAGES):
        paper = Paper.of(*map(float, pages.get("paper").split())) if PAPER.match(pages.get("paper") or "") else None
        if paper is None or not size and margin is None:
            continue
        if size:
            size = sorted(size, reverse=paper.width > paper.height)
            paper = paper._replace(width=size[0], height=size[1])
        if margin is not None:
            paper = Paper(*paper[:2], *[margin] * 4, margin / 2, margin / 2)
        paper = None if size and margin is not None else Paper.of(*paper)
        if paper is None:
            del pages.attrib["paper"]
        else:
            pages.set("paper", str(paper))


def papers(root):
    """{number of a part of the document: its Paper} of the book root, for the parts that say it."""
    found = {}
    for number, pages in pages_of(root).items():
        paper = Paper.of(*map(float, pages.paper.split())) if pages.paper else None
        if paper is not None:
            found[number] = paper
    return found


class Border(namedtuple("Border", "base show room sides")):
    """The lines round the pages. base: "text" (with the header and footer) or "page", from whose edges they are away; show: "all", "first" or "others", the
    pages of the part that have them. room: how far they are away at the left, top, right and bottom, in points. sides: {side:
    line as edge() gives it}."""
    FORM = re.compile(r"(text|page) (all|first|others)((?: \d{1,3}(?:\.\d+)?){4}) ((?:(?:top|left|bottom|right) single"
                      r"|(?:top|left|bottom|right) (?:double|dotted|dashed|ridge|groove)).{1,200})")

    @classmethod
    def of(cls, sides, base="text", show="all"):
        """sides: {side: (line as edge() gives it, how far away in points)}. None if no line is seen."""
        sides = {side: sides[side] for side in SIDES if side in sides and EDGE.match(sides[side][0]) and sides[side][0] != NO_EDGE}
        if not sides:
            return None
        return cls(base, show, tuple(round(max(0, min(sides.get(side, ("", 0))[1], 500)), 1) for side in ("left", "top", "right", "bottom")),
                   {side: line for side, (line, _) in sides.items()})

    @classmethod
    def read(cls, text):
        m = cls.FORM.fullmatch(text or "")
        return m and cls(m[1], m[2], tuple(map(float, m[3].split())), frame_sides(m[4]))

    def __str__(self):
        return f"{self.base} {self.show} {' '.join(f'{room:g}' for room in self.room)} {frame_text(self.sides)}"

    def box(self, paper, heads=()):
        """(left, top, right, bottom) of the lines, how far they are from the edges of a page like this Paper. As in Word, those
        away from the text go round the header and footer too, if they are in heads; and they do not touch the text."""
        inside = (paper.left, min(paper.header, paper.top) if "header" in heads else paper.top, paper.right,
                  min(paper.footer, paper.bottom) if "footer" in heads else paper.bottom)
        wanted = self.room if self.base == "page" else [edge - room for edge, room in zip(inside, self.room)]
        return tuple(max(0, min(room, edge - 1)) for room, edge in zip(wanted, inside))

    def on_page(self, paper):
        """The same, away from the edges of the page: for lines that do not go round the header and footer."""
        return self if self.base == "page" or paper is None else self._replace(base="page", room=self.box(paper))


class Pages(namedtuple("Pages", "format start side turned columns gap notes border paper", defaults=("", None, "", "", "", "", "", "", ""))):
    """The pages of a part of the document. How it numbers them: one of NUMBERS ("" is the usual 1, 2, 3), the number of its
    first page (None goes on from the part before), and "odd" or "even" if it begins on such a page. turned: "1" if they
    are wider than high. columns: "2" to "9" if the text runs in so many columns side by side. gap: points between
    them, if the document tells it. notes: what is
    special in its endnotes, as note_words gives it. border: a Border as text. paper: a Paper as text, if the result has the paper of the document."""

    @classmethod
    def of(cls, form, start, side="", turned=False, columns=1, paper=None, border=None, notes="", gap=""):
        """The same from what a file says, which may be anything. paper: a Paper or None; border: a Border or None."""
        return cls(form if form in NUMBERS and form != "decimal" else "",
                   start if start is not None and 0 <= start <= MAX_PAGE else None, side,
                   "1" if turned else "", str(columns) if columns and 2 <= columns <= 9 else "", str(gap or ""), notes, str(border or ""),
                   str(paper) if paper is not None and paper_wanted() else "")


def page_field(instruction):
    """The piece of a header (see Extras.head) that a field with this instruction shows, or None."""
    m = PAGE_FIELD.match(instruction)
    if not m:
        return None
    kind = "pages" if len(m[1]) > 4 else "page"
    form = FIELD_FORMAT.search(instruction)
    if not form:
        return (kind,)
    word = form[1].lower()  # the case of the first letter is that of the number
    word = word.upper() if form[1][0].isupper() and word in ("roman", "alphabetic") else word
    return kind, next(name for name, said in NUMBERS.items() if word in (said, said.lower()))


def field_of(piece):
    """The instruction of the field for a piece of a header."""
    return ("NUMPAGES" if piece[0] == "pages" else "PAGE") + (rf" \* {NUMBERS[piece[1]]}" if len(piece) > 1 else "")


def page_number(number, form=""):
    """The number of a page as text, in one of NUMBERS. As in Word, letters go on with aa, bb and so on."""
    if form == "numberInDash":
        return f"- {number} -"
    if form in ("lowerLetter", "upperLetter") and 0 < number <= 780:
        text = chr(97 + (number - 1) % 26) * ((number - 1) // 26 + 1)
    elif form in ("lowerRoman", "upperRoman") and 0 < number < 10_000:
        text = ""
        for value, letters in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"),
                               (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            text += letters * (number // value)
            number %= value
    else:
        return str(number)
    return text.upper() if form.startswith("upper") else text


USUAL_END = "lowerRoman"  # how endnotes are numbered if the document says nothing: i, ii, iii


def note_words(form="", at_end=False, again=False):
    """What is special in the endnotes of a part of the document, as Pages.notes has it. form: how they are numbered, one of
    NUMBERS, if that is not said for the whole document. at_end: they stand at the end of the part and not of the document.
    again: they are numbered from 1 again."""
    return " ".join([*[form] * (form in NUMBERS), *["end"] * at_end, *["again"] * again])


def own_mark(section):
    """The mark typed by hand, such as "*", that the note in this section of the book has in the place of a number, or ""."""
    return section.get(OWN_MARK, "") if section is not None else ""


def typed_mark(text):
    """text as the mark of a note typed by hand; "" if it cannot be one."""
    text = "".join(c for c in text if c.isprintable()).strip()
    return text if len(text) <= MAX_MARK else ""


MAX_MARK = 10


def endnote(section):
    """How the note in this section of the book is numbered, one of NUMBERS, if it is an endnote; else None."""
    form = section.get(END)
    return None if form is None else form if form in NUMBERS else USUAL_END


NOTE_PLACES = ("document", "page", "end")  # where the notes stand: as the document has them, or all in one way


def place_notes(root, where):
    """Make all notes of the book root footnotes (where="page") or all of them endnotes at the end of the document
    (where="end"), instead of what the document has. The endnotes are then numbered 1, 2, 3, unless all of them had
    one other way of numbering."""
    if where == "document":
        return
    def named(el, name):
        return isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] == name
    notes = [sec for body in [el for el in root if named(el, "body")][1:] for sec in body.iter() if named(sec, "section") and sec.get("id")]
    forms = {endnote(sec) for sec in notes}
    mixed = None in forms or len(forms) > 1
    for sec in notes:
        if where == "page":
            sec.attrib.pop(END, None)
        elif mixed:
            sec.set(END, "decimal")
    for pages in root.iterfind(PAGES):  # no endnotes at the end of a part any more, numbered from 1 again
        pages.attrib.pop("notes", None)


class Heads:
    """Finds where the headers, footers and page numbers of a document change. A reader gives those of each section in turn."""

    def __init__(self, found):
        """found: the Extras that take them."""
        self.extras = found
        self.last = None  # {(kind, page): lines} of the section before
        self.form = ""  # how its pages are numbered
        self.shape = Pages()[3:]  # the last members of its Pages
        self.letters = 0
        self.full = False  # there were too many

    def section(self, heads, new_page=True, pages=Pages()):
        """Take the headers and footers that a section shows, {(kind, page): lines}. Returns what stands for the
        beginning of this section in the text if they, or its page numbers, are others than before: "2 page", "3 on" and so
        on. If only a new page begins, that is NEW_PAGE, and otherwise None. pages: how it numbers its pages, and their shape."""
        if not holds("heads"):  # an e-book or a web page has pages neither to number nor to turn
            heads, pages = {}, Pages(columns=pages.columns if holds("columns") else "")
        elif not heads_wanted():
            heads, pages = {}, pages._replace(format="", start=None)
        heads = {key: lines for key, lines in heads.items() if key[1] != "default" or words_of(lines)}
        if self.last is None:
            self.last, self.form, self.shape = heads, pages.format, pages[3:]
            self.put(heads, pages)
            return None
        usual = NEW_PAGE if new_page else None
        if not new_page and pages.paper.split()[:2] == self.shape[-1].split()[:2]:
            pages = pages._replace(paper=self.shape[-1])  # its margins begin with a new page
        words = {key: words_of(lines) for key, lines in heads.items()}
        before = {key: words_of(lines) for key, lines in self.last.items()}
        if not any(key[1] == "first" for key in words):  # the first page of the part before is behind us
            before = {key: value for key, value in before.items() if key[1] != "first"}
        same = words == before and not any(key[1] == "first" for key in words) or not any((*words.values(), *before.values()))
        renumbered = pages.start is not None or pages.format != self.form or pages.side
        turned = pages[3:] != self.shape or {"end", "again"} & {*pages.notes.split()}  # the notes of two such parts stay apart
        if same and not renumbered and not turned or self.full:
            return usual
        size = sum(len(line) for lines in words.values() for line in lines)
        if self.extras.parts >= MAX_PARTS or self.letters + size > MAX_HEAD_LETTERS:
            self.full = True
            return usual
        self.letters += size
        self.last, self.form, self.shape = heads, pages.format, pages[3:]
        self.extras.parts += 1
        if same and not turned:
            self.extras.renumbered.add(self.extras.parts)
        self.put(heads, pages)
        return f"{self.extras.parts} {'page' if new_page else 'on'}"

    def put(self, heads, pages):
        if pages != Pages():
            self.extras.pages[self.extras.parts] = pages
        for (kind, page), lines in heads.items():
            self.extras.head(kind, page, lines)


MAX_PARTS = 1000
MAX_HEAD_LINES = 40  # of a header or footer
MAX_HEAD_CELLS = 400  # of a table in one; the cells of a larger table are read as lines, the first of them
MAX_HEAD_LETTERS = 1_000_000
PART_MARK = re.compile(r"^(\d{1,4}) (page|on)$")
NEW_PAGE = "0 page"  # as Heads.section gives it: only a new page begins
TOO_MANY_HEADS = ("The document has too many different headers and footers. The result has those of its first parts, and "
                  "the rest of the pages have the last of these.")


def words_of(lines):
    """What the lines of a header or footer say, line by line; nothing if that is only empty room."""
    def said(piece):
        if isinstance(piece, tuple) and piece[0] == "table":
            from lxml import etree
            return etree.tostring(piece[1], encoding="unicode")
        marks, look = marks_of(piece)
        marks = "\2" + " ".join([*sorted(marks), look]) if marks or look else ""
        return marks + (piece if isinstance(piece, str) else "\0" + " ".join(map(str, piece)))
    words = tuple("".join(map(said, pieces)) + f"\1{align}" for align, pieces in lines)
    return words if any(map(is_shown, lines)) else ()


def part_mark(text, make):
    """An element PART for what Heads.section gave; make: the function that makes an element."""
    m = PART_MARK.match(text)
    el = make(PART)
    el.set("number", m[1])
    if m[2] == "page":
        el.set("page", "1")
    return el


def nameless(root):
    """True if the document had no title, so that the book has the name of its file."""
    return root.get(NAMELESS) == "1"


def adds_title(root, options):
    """True if the title and the authors, which are not in the text of the book root, are to be put at its start: only an
    e-book has a title page."""
    return options.title_page and not root.get(DOCUMENT)


def skips_title(root, options):
    """True if the title at the start of the text is to be left out: that of a document is a part of its text."""
    return not options.title_page and not root.get(DOCUMENT)


FEWEST_HEADINGS = 3  # with fewer of them, an e-book needs no table of contents


def wants_contents(root, options):
    """True if the result is to begin with a table of contents. Unless the user chose otherwise, the file had such a table itself
    or is an e-book with enough headings: a document without one gets none, however long it is. Chosen "always", every file with
    a heading gets one."""
    how = options.contents if options.toc else "never"
    if how == "never" or how == "auto" and root.get(DOCUMENT) and not root.get(CONTENTS):
        return False
    body = next((el for el in root if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] == "body"), None)
    count, listed, waiting = 0, 0, [] if body is None else [(body, 0)]
    while waiting:
        el, depth = waiting.pop()
        for child in el:
            if not isinstance(child.tag, str) or child.tag.rsplit("}", 1)[-1] != "section":
                continue
            waiting.append((child, depth + 1))
            title = next((c for c in child if isinstance(c.tag, str) and c.tag.rsplit("}", 1)[-1] == "title"), None)
            if title is not None and "".join(title.itertext()).strip():
                count += 1
                listed += depth < options.toc_levels
    return listed > 0 if root.get(CONTENTS) or how == "always" else count >= FEWEST_HEADINGS and listed > 1


def own_level(title, depth):
    """The level of a heading in the result: the one it has in the document, or else how deep its chapter is in the book."""
    level = title.get(LEVEL) if hasattr(title, "get") else None
    return int(level) if depth and re.fullmatch("[1-9]", level or "") else depth


def is_new_page(el):
    """True if the element PART is only a new page."""
    return part_of(el)[0] == 0


def part_of(el):
    """(number, True if it begins on a new page) of the element PART."""
    number = el.get("number") or ""
    return int(number) if re.fullmatch(r"\d{1,4}", number) else 1, el.get("page") == "1"


def leave_out_parts(root, wanted, needless=()):
    """Take out the marks PART after which nothing comes before the next one or the end, those of the parts with a number in
    needless, or all if none is wanted. New pages stay."""
    for el in [el for el in root.iter(PART) if part_of(el)[0] in needless]:
        if part_of(el)[1]:
            el.set("number", "0")
        else:
            el.getparent().remove(el)
    marks = list(root.iter(PART))
    if not marks:
        return
    held = None
    for el in list(root.iter()):
        if el.tag == PART:
            if held is not None:
                if is_new_page(el):
                    held.set("page", "1")
                    el.getparent().remove(el)
                    continue
                if held.get("page") == "1":  # the new page of an empty part is not lost
                    el.set("page", "1")
                held.getparent().remove(held)
            held = el
        elif el.tag == "binary" or not isinstance(el.tag, str):
            continue
        elif held is not None and el.get(STYLE) and not len(el) and told(PLACED):  # an empty page
            held = None
        elif held is not None and (el.tag.rsplit("}", 1)[-1] == "image" or (el.text or "").strip() or (el.tail or "").strip()):
            held = None
    if held is not None:
        held.getparent().remove(held)
    for el in () if wanted else marks:
        if el.getparent() is None:
            continue
        if part_of(el)[1]:
            el.set("number", "0")
        else:
            el.getparent().remove(el)


CONTENTS_LINE = re.compile(r"(?:\t|\.{3,}|…)\s*(?:\d{1,4}|[ivxlc]{1,7})\s*$", re.I)


def is_rule(width, height):
    """True if a drawn line of this size, in points, goes across the page: not down it, and not a short one."""
    return width >= 100 and height <= 4.5


class LineFinder:
    """Finds the lines across the page that divide the text of a document: lines drawn between its paragraphs, and the
    borders above and below paragraphs. A frame around a paragraph is no such line, nor is the border of a heading:
    those belong to its look (see framed)."""

    def __init__(self):
        self.last = {}, 0
        self.drawn = 0  # lines drawn in the paragraph given last

    def paragraph(self, borders=(), left=0, heading=False):
        """The line, as the attribute RULE has it, that stands between the paragraph given last and this one, which has
        these borders ("top", "left", "bottom", "right", "between"; {side: line as edge() gives it} if the lines are
        known) and begins this far from the margin; None if there is none. Neighbours that are alike in both share one
        border around them. Without borders: the text has come to a table or to its end."""
        borders = dict(borders) if isinstance(borders, dict) else dict.fromkeys(borders, "")
        this = {} if heading or "left" in borders or "right" in borders else borders, left
        last, self.last = self.last, this
        drawn, self.drawn = 0 < self.drawn <= 2, 0  # more of them are a drawing made of lines
        found = [this[0].get("between")] if last == this else [last[0].get("bottom"), this[0].get("top")]
        lines = [line for line in found if line is not None]
        if not lines:
            return "1" if drawn else None
        return next((line for line in lines if is_special(line)), "1")


def contents_line(text):
    """True if text looks like a line of a table of contents: something, then a page number after a tab or dots."""
    return CONTENTS_LINE.search(text) is not None


# What the page number of a line in a list of figures looks like: "12", "xii", "A-3".
PAGE_NUMBER = re.compile(r"\s*(?:(?:[A-Z]|\d{1,3})[-.–])?(?:\d{1,5}|[ivxlc]{1,8})\s*", re.I)


def lists_figures(instruction):
    """True if the TOC field with this instruction is a list of figures, tables or the like, not a table of contents."""
    switches = re.sub(r'"[^"]*"', "", instruction)
    if re.match(r'\s*INDEX \\f ".*?"\\e "', instruction):  # a list the user made in LibreOffice, saved as a Word or RTF file
        return True
    return re.match(r"\s*TOC\b", switches, re.I) is not None and re.search(r"\\[ac]\b", switches, re.I) is not None \
        and not re.search(r"\\[ou]\b", switches, re.I)


def lists_style(instruction, style):
    """True if the TOC field with this instruction, in a paragraph of the style called style, is a list of figures made
    from the paragraphs of another style, not a table of contents."""
    return (style or "").lower().startswith("table of figures") and re.match(r"\s*TOC\b", instruction, re.I) is not None \
        and not re.search(r"\\[ou]\b", re.sub(r'"[^"]*"', "", instruction), re.I)


def reference(instruction):
    """The name of the bookmark that a cross-reference leads to, for the instruction of a field REF that Word shows as a
    link; or None."""
    m = re.match(r'\s*REF\s+(?:"([^"]+)"|([^\s"\\]+))', instruction, re.I)
    return (m[1] or m[2]) if m and re.search(r"\\h\b", instruction[m.end():], re.I) else None


def note_reference(instruction):
    """(name of a bookmark round the mark of a note, True if it is to look like a mark) for the instruction of a field NOTEREF,
    or None."""
    m = re.match(r'\s*NOTEREF\s+(?:"([^"]+)"|([^\s"\\]+))', instruction, re.I)
    return (m[1] or m[2], re.search(r"\\f\b", instruction[m.end():], re.I) is not None) if m else None


def numbered(instruction):
    """The name of the figures, tables or the like that the field SEQ with this instruction numbers, or None."""
    m = re.match(r'\s*SEQ\s+(?:"([^"]+)"|([^\s"\\]+))', instruction, re.I)
    return (m[1] or m[2]) if m else None


def clean(text):
    return re.sub("[\x00-\x08\x0a-\x1f\ufffe\uffff\ud800-\udfff]", "", text or "")


def add_text(el, text):
    if len(el):
        el[-1].tail = (el[-1].tail or "") + text
    else:
        el.text = (el.text or "") + text


def comments_of(root):
    """{number: (author, date, [lines])} of the book root."""
    found = {}
    for holder in root.iterfind(COMMENTS):
        for note in holder.iterfind(NOTE):
            found[note.get("number")] = (note.get("author", ""), note.get("date", ""),
                                         [line.text or "" for line in note.iterfind(LINE)])
    return found


def heads_of(root):
    """[(part, kind, page, [(alignment, [pieces])])] of the book root, as Extras.head takes them. part: the number of the
    part of the document that has them."""
    found = []
    for head in root.iterfind(HEAD):
        part = head.get("part", "1")
        if not re.fullmatch(r"\d{1,4}", part) or head.get("kind") not in ("header", "footer") \
                or head.get("page") not in ("default", "first", "even"):
            continue
        found.append((int(part), head.get("kind"), head.get("page"), [read_line(line) for line in head.iterfind(LINE)]))
    return found


def pages_of(root):
    """{number of a part of the document: its Pages} of the book root, for the parts that say something about them."""
    found = {}
    for el in root.iterfind(PAGES):
        part, start = el.get("part") or "", el.get("start") or ""
        if re.fullmatch(r"\d{1,4}", part):
            found[int(part)] = Pages.of(el.get("format"), int(start) if re.fullmatch(r"\d{1,7}", start) else None,
                                        el.get("side") if el.get("side") in ("odd", "even") else "", el.get("turned") == "1",
                                        int(el.get("columns")) if re.fullmatch("[2-9]", el.get("columns") or "") else 1
                                        )._replace(gap=el.get("gap") if re.fullmatch(r"\d{1,2}", el.get("gap") or "") else "", notes=el.get("notes", ""), border=str(Border.read(el.get("border")) or ""),
                                                   paper=el.get("paper") if PAPER.match(el.get("paper") or "") else "")
    return found


def drop(root):
    """Take what looks like an addition out of an FB2 file that was just read: only the program's own readers make
    them. Inside the text they are unknown marks, which are read as ordinary text."""
    prefix = "{%s}" % K
    for el in list(root):
        if isinstance(el.tag, str) and el.tag.startswith(prefix):
            root.remove(el)
    for el in root.iter():
        for name in [name for name in el.attrib if name.startswith(prefix)] if el.attrib else ():
            del el.attrib[name]
