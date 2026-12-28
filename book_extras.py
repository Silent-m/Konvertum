"""What the book in memory holds beyond FB2, for results that can show it: real formulas, underlining, centring,
indents, lists, paragraphs and tables in table cells, picture sizes, comments, headers and footers, the small reading
marks over Japanese and Chinese words, and (if the user chooses so) colours, fonts and text sizes.

The book stays an FB2 tree. The additions are elements and attributes with a name space of their own (K). An element
wraps or stands next to the plain FB2 form of the same thing, so a writer that does not know it simply writes the
plain form. The readers make additions only while a conversion says that its result can hold them (see using), so a
book that becomes FB2, TXT or Markdown is read exactly as FB2 allows."""
import contextvars
import re
from collections import namedtuple

K = "urn:konvertum:extras"
LOOK = "{%s}look" % K  # text with a look FB2 has no mark for; style="text-decoration:underline"
MATH = "{%s}math" % K  # a formula: its text in one line, and its MathML in the attribute mathml
LABEL = "{%s}label" % K  # the bullet or number at the start of a list item
PAR = "{%s}par" % K  # in a table cell: a new paragraph starts here (holds a space)
TABLE, ROW, CELL = "{%s}table" % K, "{%s}tr" % K, "{%s}td" % K  # a table inside a table cell
RUBY = "{%s}ruby" % K  # a word with a reading mark over it, which the attribute reading holds
COMMENT = "{%s}comment" % K  # the place of a comment; at="start", "end" or "" and the comment's number
STYLE = "{%s}style" % K  # attribute: the look of a paragraph, a cell's first paragraph
FILL = "{%s}fill" % K  # attribute: the background of a table cell
LIST = "{%s}list" % K  # attribute: "kind level number sign list", or "more level" for an item's later paragraphs
RULE = "{%s}rule" % K  # attribute of an empty line: a line across the page stands there
WIDTH, HEIGHT = "{%s}width" % K, "{%s}height" % K  # attributes of a picture, in points
SIDE = "{%s}side" % K  # attribute of a picture that the text flows round: "left" or "right", the side it stands on
PART = "{%s}part" % K  # stands between blocks: a part of the document with headers and footers of its own begins
PAGES = "{%s}pages" % K  # in the root: how a part of the document numbers its pages
PIXELS = "{%s}pixels" % K  # attribute of a reduced picture's data: "width height" in pixels before that
COMMENTS, NOTE = "{%s}comments" % K, "{%s}note" % K  # the texts of the comments, in the root of the book
HEAD, LINE, FIELD = "{%s}head" % K, "{%s}line" % K, "{%s}field" % K  # headers and footers, in the root
FONT, SIZE = "{%s}font" % K, "{%s}size" % K  # attributes of the root: the font and size of ordinary text

HOLDS = {  # what each kind of result can hold beyond underlining, alignment, lists and the like
    "docx": {"math", "comments", "heads"}, "odt": {"math", "comments", "heads"}, "rtf": {"comments", "heads"},
    "epub": {"math"}, "kepub": {"math"}, "html": {"math"}, "pdf": {"math", "comments", "heads"}, "libreoffice": {"heads"},
}
WITH_READINGS = {"docx", "odt", "epub", "kepub", "azw3", "html", "pdf"}  # results that show reading marks over the words
MAX_LEVEL = 8  # list levels are counted from 0, as in Word
MAX_NESTED = 8  # tables inside each other; deeper ones become text
# (kind of result, keep colours and fonts, show reading marks)
NOW = contextvars.ContextVar("book_extras", default=(None, False, False))


class using:
    """with using("docx", look=False): ... reads what a result of that kind can hold."""

    def __init__(self, result, look=False):
        self.value = (result if result in HOLDS else None, bool(look), result in WITH_READINGS)

    def __enter__(self):
        self.token = NOW.set(self.value)
        return self

    def __exit__(self, *exc):
        NOW.reset(self.token)


def wanted():
    """True if the result can hold more than FB2."""
    return NOW.get()[0] is not None


def holds(what):
    """True if the result can hold "math", "comments" or "heads" (headers and footers)."""
    return what in HOLDS.get(NOW.get()[0], ())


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
VALUES = {
    "text-decoration": re.compile("^underline$"), "font-variant": re.compile("^small-caps$"),
    "color": COLOR, "background-color": COLOR, "font-size": POINTS, "font-family": FONT_NAME,
    "text-align": re.compile("^(center|right)$"), "margin-left": POINTS, "text-indent": POINTS,
    "border": re.compile("^(?=.)(top)?( ?left)?( ?bottom)?( ?right)?$"),  # the sides of a paragraph that have a line
}
SIDES = ("top", "left", "bottom", "right")
KEPT_ON_REQUEST = ("color", "background-color", "font-size", "font-family", "font-variant")
UNITS = {"pt": 1, "px": 0.75, "in": 72, "cm": 72 / 2.54, "mm": 72 / 25.4, "pc": 12, "em": 12, "rem": 12, "ex": 6}
MAX_INDENT = 240  # points; more would leave no room for the text
SIZE_WORDS = {"xx-small": 7, "x-small": 7.5, "small": 10, "medium": 12, "large": 13.5, "x-large": 18, "xx-large": 24}
FAMILIES = {"serif", "sans-serif", "monospace", "cursive", "fantasy", "system-ui", "inherit", "initial", "unset"}


def css(props):
    """The look props as text, only with safe values, always in the same order."""
    return ";".join(f"{name}:{props[name]}" for name in VALUES if VALUES[name].match(str(props.get(name) or "")))


def looks(text):
    """The properties in the look text (or None), only with safe values."""
    found = {}
    for part in (text or "").split(";"):
        name, _, value = part.partition(":")
        if name in VALUES and VALUES[name].match(value):
            found[name] = value
    return found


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


def text_look(under=False, fore=None, back=None, font=None, size=None, small=False):
    """The look of a piece of text as an entry for the formats of Inline.text, or None if it is an ordinary one.
    Black text and a white background are the ordinary look of a page."""
    found = {"text-decoration": "underline"} if under else {}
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


def par_look(align="", left=0, first=0):
    """The look of a paragraph: centred or on the right, set in from the left, its first line set in."""
    found = {}
    align = {"end": "right"}.get(align, align)
    if align in ("center", "right"):
        found["text-align"] = align
    left, first = max(0, min(left or 0, MAX_INDENT)), max(-MAX_INDENT, min(first or 0, MAX_INDENT))
    if left >= 1:
        found["margin-left"] = pt(left)
    if abs(first) >= 1 and left + first >= -1 and align not in ("center", "right"):
        found["text-indent"] = pt(first)
    return css(found)


def framed(look, sides):
    """The look text with lines on these sides of the paragraph."""
    sides = " ".join(side for side in SIDES if side in sides)
    return joined(look, "border:" + sides) if sides else look or ""


def frame(text):
    """The sides of the paragraph with the look text that have a line, such as ("top", "bottom")."""
    return tuple(looks(text).get("border", "").split())


def frames(parts, place):
    """The parts (paragraphs and others) in groups: [(sides, [parts])]. Neighbours that begin at the same place and have
    lines on the same sides share one frame. place(part): its look text, None for what is no paragraph."""
    found = []
    last = None
    for part in parts:
        look = place(part)
        sides = frame(look)
        this = (sides, looks(look).get("margin-left")) if sides else None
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

    def __new__(cls, name, alt="", width=None, height=None, side=None):
        self = super().__new__(cls, name)
        self.details = {}
        alt = " ".join(clean((alt or "")[:2000]).split())
        if alt:
            self.details["alt"] = alt
        if wanted():
            for key, value in ((WIDTH, width), (HEIGHT, height)):
                if value and 1 <= value <= 5000:
                    self.details[key] = pt(value)
            if side in ("left", "right") and WIDTH in self.details:
                self.details[SIDE] = side
        return self


def picture_size(el):
    """(width, height) in points that the picture element el is shown with; None for what is not known."""
    return tuple(float(el.get(name)[:-2]) if POINTS.match(el.get(name) or "") else None for name in (WIDTH, HEIGHT))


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
    import copy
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


class Extras:
    """The comments, headers and footers that a reader finds, which attach() puts into the book."""

    def __init__(self):
        self.comments = {}  # number -> (author, date, [lines])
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

    def head(self, kind, page, lines):
        """A header or footer. The pieces of a line are texts, and ("page",) or ("pages",) for the number of the page
        and of all pages, with a second member if it is shown in one of the NUMBERS of its own."""
        if any(piece if isinstance(piece, str) and piece.strip() or isinstance(piece, tuple) else ""
               for _, pieces in lines for piece in pieces):
            self.heads.append((kind, page, lines, self.parts))
        elif page != "default":  # an empty one keeps the header of the other pages off these
            self.heads.append((kind, page, [], self.parts))

    def attach(self, root):
        from lxml import etree
        if self.comments:
            holder = etree.SubElement(root, COMMENTS)
            for number, (author, date, lines) in self.comments.items():
                note = etree.SubElement(holder, NOTE, number=str(number), author=author, date=date)
                for line in lines:
                    etree.SubElement(note, LINE).text = line
        shown = {part for *_, lines, part in self.heads if lines}
        numbered = any(isinstance(piece, tuple) and piece[0] == "page" for *_, lines, _ in self.heads for _, pieces in lines
                       for piece in pieces)
        if not numbered:  # then only the page on which a part begins counts
            self.pages = {part: Pages(side=pages.side) for part, pages in self.pages.items() if pages.side}
        leave_out_parts(root, bool(shown or self.pages), () if numbered else self.renumbered - set(self.pages))
        for part, pages in self.pages.items():
            etree.SubElement(root, PAGES, {name: str(value) for name, value in zip(Pages._fields, pages) if value not in ("", None)},
                             part=str(part))
        for kind, page, lines, part in self.heads if shown else ():
            head = etree.SubElement(root, HEAD, kind=kind, page=page)
            if part > 1:
                head.set("part", str(part))
            for align, pieces in lines[:20]:
                line = etree.SubElement(head, LINE)
                if align in ("center", "right", "end"):
                    line.set("align", "center" if align == "center" else "right")
                for piece in pieces:
                    etree.SubElement(line, FIELD, dict(zip(("kind", "format"), piece))) if isinstance(piece, tuple) \
                        else add_text(line, clean(piece))


# How page numbers are written: Word's names -> those of the field PAGE
NUMBERS = {"decimal": "Arabic", "lowerRoman": "roman", "upperRoman": "ROMAN", "lowerLetter": "alphabetic",
           "upperLetter": "ALPHABETIC", "numberInDash": "ArabicDash"}
PAGE_FIELD = re.compile(r"\s*(PAGE|NUMPAGES)\b", re.I)
FIELD_FORMAT = re.compile(r"\\\*\s*(roman|alphabetic|arabicdash|arabic)\b", re.I)
MAX_PAGE = 1_000_000  # the largest number that a part may begin with


class Pages(namedtuple("Pages", "format start side", defaults=("", None, ""))):
    """How a part of the document numbers its pages: one of NUMBERS ("" is the usual 1, 2, 3), the number of its first page
    (None goes on from the part before), and "odd" or "even" if it begins on such a page."""

    @classmethod
    def of(cls, form, start, side=""):
        """The same from what a file says, which may be anything."""
        return cls(form if form in NUMBERS and form != "decimal" else "",
                   start if start is not None and 0 <= start <= MAX_PAGE else None, side)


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


class Heads:
    """Finds where the headers, footers and page numbers of a document change. A reader gives those of each section in turn."""

    def __init__(self, found):
        """found: the Extras that take them."""
        self.extras = found
        self.last = None  # {(kind, page): lines} of the section before
        self.form = ""  # how its pages are numbered
        self.letters = 0
        self.full = False  # there were too many

    def section(self, heads, new_page=True, pages=Pages()):
        """Take the headers and footers that a section shows, {(kind, page): lines}. Returns what stands for the
        beginning of this section in the text if they, or its page numbers, are others than before: "2 page", "3 on" and so
        on; else None. pages: how it numbers its pages."""
        heads = {key: lines for key, lines in heads.items() if key[1] != "default" or words_of(lines)}
        if self.last is None:
            self.last, self.form = heads, pages.format
            self.put(heads, pages)
            return None
        words = {key: words_of(lines) for key, lines in heads.items()}
        before = {key: words_of(lines) for key, lines in self.last.items()}
        if not any(key[1] == "first" for key in words):  # the first page of the part before is behind us
            before = {key: value for key, value in before.items() if key[1] != "first"}
        same = words == before and not any(key[1] == "first" for key in words) or not any((*words.values(), *before.values()))
        renumbered = pages.start is not None or pages.format != self.form or pages.side
        if same and not renumbered or self.full:
            return None
        size = sum(len(line) for lines in words.values() for line in lines)
        if self.extras.parts >= MAX_PARTS or self.letters + size > MAX_HEAD_LETTERS:
            self.full = True
            return None
        self.letters += size
        self.last, self.form = heads, pages.format
        self.extras.parts += 1
        if same:
            self.extras.renumbered.add(self.extras.parts)
        self.put(heads, pages)
        return f"{self.extras.parts} {'page' if new_page else 'on'}"

    def put(self, heads, pages):
        if pages != Pages():
            self.extras.pages[self.extras.parts] = pages
        for (kind, page), lines in heads.items():
            self.extras.head(kind, page, lines)


MAX_PARTS = 1000
MAX_HEAD_LETTERS = 1_000_000
PART_MARK = re.compile(r"^(\d{1,4}) (page|on)$")
TOO_MANY_HEADS = ("The document has too many different headers and footers. The result has those of its first parts, and "
                  "the rest of the pages have the last of these.")


def words_of(lines):
    """What the lines of a header or footer say, line by line; nothing if that is only empty room."""
    words = tuple("".join(piece if isinstance(piece, str) else "\0" + " ".join(piece) for piece in pieces) + f"\1{align}"
                  for align, pieces in lines)
    return words if any(isinstance(piece, tuple) or piece.strip() for _, pieces in lines for piece in pieces) else ()


def part_mark(text, make):
    """An element PART for what Heads.section gave; make: the function that makes an element."""
    m = PART_MARK.match(text)
    el = make(PART)
    el.set("number", m[1])
    if m[2] == "page":
        el.set("page", "1")
    return el


def part_of(el):
    """(number, True if it begins on a new page) of the element PART."""
    number = el.get("number") or ""
    return int(number) if re.fullmatch(r"\d{1,4}", number) else 1, el.get("page") == "1"


def leave_out_parts(root, wanted, needless=()):
    """Take out the marks PART after which nothing comes before the next one or the end, those of the parts with a number in
    needless, or all if none is wanted."""
    for el in [el for el in root.iter(PART) if part_of(el)[0] in needless]:
        el.getparent().remove(el)
    marks = list(root.iter(PART))
    if not marks:
        return
    held = None
    for el in list(root.iter()):
        if el.tag == PART:
            if held is not None:
                if held.get("page") == "1":  # the new page of an empty part is not lost
                    el.set("page", "1")
                held.getparent().remove(held)
            held = el
        elif el.tag == "binary" or not isinstance(el.tag, str):
            continue
        elif held is not None and (el.tag.rsplit("}", 1)[-1] == "image" or (el.text or "").strip() or (el.tail or "").strip()):
            held = None
    if held is not None:
        held.getparent().remove(held)
    for el in () if wanted else marks:
        if el.getparent() is not None:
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
        self.last = frozenset(), 0
        self.drawn = 0  # lines drawn in the paragraph given last

    def paragraph(self, borders=(), left=0, heading=False):
        """True if a line stands between the paragraph given last and this one, which has these borders ("top", "left",
        "bottom", "right", "between") and begins this far from the margin. Neighbours that are alike in both share
        one border around them. Without borders: the text has come to a table or to its end."""
        borders = frozenset(borders)
        this = frozenset() if heading or borders & {"left", "right"} else borders, left
        last, self.last = self.last, this
        drawn, self.drawn = 0 < self.drawn <= 2, 0  # more of them are a drawing made of lines
        if last == this:
            return drawn or "between" in this[0]
        return drawn or "bottom" in last[0] or "top" in this[0]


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
        lines = []
        for line in head.iterfind(LINE):
            pieces = [line.text or ""]
            for field in line:
                form = (field.get("format"),) if field.get("format") in NUMBERS else ()
                pieces += [("pages" if field.get("kind") == "pages" else "page", *form), field.tail or ""]
            lines.append((line.get("align", ""), [piece for piece in pieces if piece]))
        found.append((int(part), head.get("kind"), head.get("page"), lines))
    return found


def pages_of(root):
    """{number of a part of the document: its Pages} of the book root, for the parts that say something about them."""
    found = {}
    for el in root.iterfind(PAGES):
        part, start = el.get("part") or "", el.get("start") or ""
        if re.fullmatch(r"\d{1,4}", part):
            found[int(part)] = Pages.of(el.get("format"), int(start) if re.fullmatch(r"\d{1,7}", start) else None,
                                        el.get("side") if el.get("side") in ("odd", "even") else "")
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
