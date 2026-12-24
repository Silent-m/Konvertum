"""Real formulas in PDF files: lays out a MathML formula (as office_math.from_text gives it) and draws it.

Letters, numbers and signs are set in fonts of the computer, so they can be searched and copied. Everything that has
to grow with what it holds (brackets, roots, lines, arrows, accents) is drawn as lines and curves, so that no special
font for formulas is needed. All lengths here are parts of the size of the text around the formula."""
import re
import struct
import unicodedata

import book_extras as extras
import fb2_cancel
from fb2_math import children, local
from office_math import ACCENTS, BRACES, LINES

SIZES = (1, 0.72, 0.56)  # of ordinary letters, of raised and lowered ones, and of those of these
LINE = 0.045  # thickness of the lines of fractions and roots
MAX_PARTS = 30_000  # elements of one formula
MAX_BOOK_PARTS = 300_000  # elements of all formulas of a book, each different one counted once; a manual of 500 pages
# full of formulas has 21,000
MAX_BOOK_SIZE = 10_000_000  # characters of their MathML; that manual has 540,000

BIG = set("∑∏∐⋃⋂⋁⋀⨀⨁⨂⨄⨆")
INTEGRALS = set("∫∬∭∮∯∰")
LIMIT_NAMES = {"lim", "max", "min", "sup", "inf", "limsup", "liminf", "lim sup", "lim inf", "det", "gcd", "Pr"}
OPENING, CLOSING = set("([{⟨⌊⌈〈"), set(")]}⟩⌋⌉〉")
BARS = {"|": "|", "∣": "|", "‖": "‖", "∥": "‖", "||": "‖"}
SHAPES = {"〈": "⟨", "〉": "⟩"}
BINARY = set("+−±∓×÷·⋅∗*∘∙•∪∩⊎⊓⊔∨∧⊕⊖⊗⊘⊙†‡∖⋆⋄≀")
RELATIONS = set("=<>:≔≕∈∉∋∌∝∣∥⊥⊢⊣⊨⊲⊳⋈≺≻≼≽∴∵∼")
PUNCTUATION = set(",;")
SIGNS_AS_NAMES = (BINARY | RELATIONS) - {"|", "∣", "∥"}  # some programs write them as names
NO_RELATION = set("∀∁∂∃∄∅∆∇∎∞√∛∜∟∠∡∢¬%‰°′″‴/\\!?.…⋯⋮⋱")
ARROWS = {"→": (0, 1, 1), "⟶": (0, 1, 1), "←": (1, 0, 1), "⟵": (1, 0, 1), "↔": (1, 1, 1), "⟷": (1, 1, 1),
          "⇒": (0, 1, 2), "⟹": (0, 1, 2), "⇐": (1, 0, 2), "⟸": (1, 0, 2), "⇔": (1, 1, 2), "⟺": (1, 1, 2)}
OVER_ARROWS = {"\u20d7": (0, 1, 1), "→": (0, 1, 1), "\u20d6": (1, 0, 1), "←": (1, 0, 1), "↔": (1, 1, 1),
               "\u20e1": (1, 1, 1)}
OVER = {**ACCENTS, "\u02dc": "\u0303", "∼": "\u0303", "…": "\u20db", "⃛": "\u20db", "¨": "\u0308"}
MARKS = {"\u0302", "\u0303", "\u0307", "\u0308", "\u030c", "\u0301", "\u0300", "\u0306", "\u20db"}
PRIMES = {"′": 1, "'": 1, "’": 1, "″": 2, "‴": 3, "⁗": 4}
SPACES = {" ": 0.25, "\u00a0": 0.25, "\u2002": 0.5, "\u2003": 1, "\u2004": 0.333, "\u2005": 0.25, "\u2006": 0.167,
          "\u2007": 0.5, "\u2008": 0.25, "\u2009": 0.167, "\u200a": 0.1, "\u202f": 0.167, "\u205f": 0.222,
          "\u3000": 1}
NAMED_SPACES = {"veryverythinmathspace": 1 / 18, "verythinmathspace": 2 / 18, "thinmathspace": 3 / 18,
                "mediummathspace": 4 / 18, "thickmathspace": 5 / 18, "verythickmathspace": 6 / 18,
                "veryverythickmathspace": 7 / 18}
DROPPED = re.compile("[\u200b-\u200f\u2060\u2062-\u2064\ufe00-\ufe0f\ufeff\u00ad\x00-\x1f\x7f-\x9f]")
# The letters of formulas that Unicode has as characters of their own: where each alphabet starts, and its gaps.
ALPHABETS = {
    "double-struck": (0x1D538, dict(zip("CHNPQRZ", "ℂℍℕℙℚℝℤ"))),
    "script": (0x1D49C, dict(zip("BEFHILMRego", "ℬℰℱℋℐℒℳℛℯℊℴ"))),
    "fraktur": (0x1D504, dict(zip("CHIRZ", "ℭℌℑℜℨ"))),
}
STYLES = {"bold": "B", "italic": "I", "bold-italic": "BI", "sans-serif-bold-italic": "BI", "bold-sans-serif": "B",
          "sans-serif-italic": "I"}


class Unable(Exception):
    """The formula has something that cannot be drawn, so its text in one line is written instead."""


def plain_letters(text):
    """(text, style) with the letters that Unicode has in bold or italic as ordinary ones; style is None if it has
    none of them. Blackboard, script and Gothic letters stay."""
    style = None
    made = []
    for char in text:
        if "\U0001d400" <= char <= "\U0001d7ff":
            name = unicodedata.name(char, "")
            if not any(word in name for word in ("DOUBLE-STRUCK", "SCRIPT", "FRAKTUR")):
                style = ("B" if "BOLD" in name else "") + ("I" if "ITALIC" in name else "")
                char = unicodedata.normalize("NFKC", char)
        elif char == "ℎ":
            style, char = "I", "h"
        made.append(char)
    return "".join(made), style


def in_alphabet(text, variant):
    """text in the letters of the alphabet variant, such as "double-struck"."""
    start, special = ALPHABETS[variant]
    made = []
    for char in text:
        if char in special:
            char = special[char]
        elif "A" <= char <= "Z":
            char = chr(start + ord(char) - 65)
        elif "a" <= char <= "z":
            char = chr(start + 26 + ord(char) - 97)
        elif "0" <= char <= "9" and variant == "double-struck":
            char = chr(0x1D7D8 + ord(char) - 48)
        made.append(char)
    return "".join(made)


def characters(math):
    """The characters that fonts are needed for beyond those in the text of the formula."""
    found = set()
    for el in math.iter():
        if local(el) not in ("mi", "mn", "mo", "mtext", "ms"):
            continue
        text = "".join(el.itertext())
        if el.get("mathvariant") in ALPHABETS:
            found.update(in_alphabet(text, el.get("mathvariant")))
        found.update(plain_letters(text)[0])
        if local(el) == "mo" and "-" in text:
            found.add("−")
    return found


# ---------- fonts ----------
class Fonts:
    """The fonts that formulas are set in. names: the aliases of fonts registered with ReportLab, the first one the
    font for formulas; more: {character: alias} for characters that these do not have."""

    def __init__(self, names, more):
        self.names, self.more = names, more
        self.parts = 0  # elements of the formulas laid out with these fonts, that is, of the book
        self.boxes = {}

    def of(self, char, style=""):
        """The font that has char, or None."""
        code = ord(char)
        for name in self.names:
            if code in self.known(name):
                return self.styled(name, char, style)
        name = self.more.get(char)
        return self.styled(name, char, style) if name else None

    def known(self, name):
        return self.font(name).face.charToGlyph

    @staticmethod
    def font(name):
        from reportlab.pdfbase import pdfmetrics
        return pdfmetrics.getFont(name)

    def styled(self, name, char, style):
        """The font name in that style, unless the style does not have char."""
        other = f"{name}-{style}" if style else name
        return other if other == name or ord(char) in self.known(other) else name

    def width(self, name, char):
        return self.font(name).stringWidth(char, 1)

    def box(self, name, char):
        """(left, bottom, right, top) of what is drawn for char."""
        key = name, char
        if key not in self.boxes:
            self.boxes[key] = self.read_box(name, char)
        return self.boxes[key]

    def read_box(self, name, char):
        face = self.font(name).face
        glyph = face.charToGlyph.get(ord(char), 0)
        try:
            long = struct.unpack(">h", face.get_table("head")[50:52])[0]
            pos = face.get_table_pos("loca")[0]
            data = face._ttf_data
            start, end = struct.unpack(">2I", data[pos + 4 * glyph:pos + 4 * glyph + 8]) if long else \
                (2 * v for v in struct.unpack(">2H", data[pos + 2 * glyph:pos + 2 * glyph + 4]))
            if start == end:
                return 0, 0, 0, 0
            pos = face.get_table_pos("glyf")[0] + start
            return tuple(v / face.unitsPerEm for v in struct.unpack(">4h", data[pos + 2:pos + 10]))
        except (KeyError, struct.error, AttributeError, TypeError):
            return 0, -0.2, self.width(name, char), 0.7


# ---------- boxes ----------
class Box:
    """A piece of a formula: its width, its height above and depth below the baseline, what is drawn (tuples whose
    first item is the kind) and the boxes in it with their places."""
    __slots__ = ("w", "h", "d", "marks", "inside", "slant", "letter", "size")

    def __init__(self, w=0.0, h=0.0, d=0.0, marks=(), inside=()):
        self.w, self.h, self.d = w, h, d
        self.marks, self.inside = list(marks), list(inside)
        self.slant = 0  # how far the top of a slanted last letter reaches over the end of the box
        self.letter = False  # one letter or number, whose raised parts all stand at the same height

    def put(self, box, x, y):
        """Put box at (x, y) and let this one grow to hold it (to the right, above and below)."""
        self.inside.append((x, y, box))
        self.w = max(self.w, x + box.w)
        self.h = max(self.h, y + box.h)
        self.d = max(self.d, box.d - y)

    def everything(self):
        """All that is to be drawn, as (x, y, mark)."""
        todo = [(0, 0, self)]
        while todo:
            x, y, box = todo.pop()
            for mark in box.marks:
                yield x, y, mark
            todo.extend((x + dx, y + dy, inner) for dx, dy, inner in reversed(box.inside))


def beside(boxes):
    """Boxes in a line, one after the other."""
    made = Box()
    for box in boxes:
        made.put(box, made.w, 0)
    return made


def rule(x, y, w, thick):
    """A line from (x, y), its lower left corner, to the right."""
    return "fill", [("M", x, y), ("L", x + w, y), ("L", x + w, y + thick), ("L", x, y + thick), ("Z",)]


def hidden_text(fonts, char, size, x=0, y=0):
    """A character that is not seen but can be found and copied, for a sign that is drawn as lines."""
    name = fonts.of(char)
    return [("hidden", x, y, name, size, char)] if name else []


# ---------- signs drawn as lines ----------
def bracket(fonts, sign, size, half, axis):
    """The bracket sign, reaching half above and below the axis."""
    sign = SHAPES.get(sign, sign)
    high, low = axis + half, axis - half
    tall = 2 * half
    t = 0.05 * size
    marks = hidden_text(fonts, sign, size)

    def lines(points, width, close=False):
        path = [("M" if n == 0 else "L", *p) for n, p in enumerate(points)]
        return "stroke", path, width
    if sign in "()":
        w = min(0.3 * size + 0.04 * tall, 0.6 * size)
        out, inner = 0.06 * size, min(0.06 * size + 0.012 * tall, 0.13 * size)
        end = w - 0.05 * size
        bulge = 4 / 3 * (end - out)
        bulge2 = 4 / 3 * (end - out - inner)
        curve = [("M", end, high), ("C", end - bulge, high - tall * 0.28, end - bulge, low + tall * 0.28, end, low),
                 ("C", end - bulge2, low + tall * 0.27, end - bulge2, high - tall * 0.27, end, high), ("Z",)]
        marks.append(("fill", curve if sign == "(" else mirrored(curve, w)))
    elif sign in "{}":
        w = min(0.42 * size + 0.02 * tall, 0.6 * size)
        left, end, middle = 0.05 * size, w - 0.05 * size, w / 2
        s = min(t * 1.5, 0.1 * size)  # thickness of the straight parts
        r = min(tall / 4, 0.55 * size)
        a, b = middle - s / 2, middle + s / 2
        curve = [("M", end, high), ("C", a, high, a, high - r * 0.3, a, high - r), ("L", a, axis + r),
                 ("C", a, axis + r * 0.3, a, axis, left, axis), ("C", a, axis, a, axis - r * 0.3, a, axis - r),
                 ("L", a, low + r), ("C", a, low + r * 0.3, a, low, end, low),
                 ("C", b, low + 0.5 * s, b, low + r * 0.4, b, low + r), ("L", b, axis - r),
                 ("C", b, axis - r * 0.35, b, axis - s * 0.3, left + s, axis),
                 ("C", b, axis + s * 0.3, b, axis + r * 0.35, b, axis + r), ("L", b, high - r),
                 ("C", b, high - r * 0.4, b, high - 0.5 * s, end, high), ("Z",)]
        marks.append(("fill", curve if sign == "{" else mirrored(curve, w)))
    elif sign in "[]⌊⌋⌈⌉":
        w = 0.33 * size
        x, end = 0.12 * size, w - 0.04 * size
        points = [(x, high), (x, low)]
        if sign in "[]⌈⌉":
            points.insert(0, (end, high))
        if sign in "[]⌊⌋":
            points.append((end, low))
        if sign in "]⌋⌉":
            points = [(w - px, py) for px, py in points]
        marks.append(lines([(px, py + (t / 2 if py == low else -t / 2)) for px, py in points], t))
    elif sign in "⟨⟩":
        w = min(0.3 * size + 0.05 * tall, 0.6 * size)
        points = [(w - 0.06 * size, high), (0.08 * size, axis), (w - 0.06 * size, low)]
        marks.append(lines(points if sign == "⟨" else [(w - px, py) for px, py in points], t))
    elif sign == "|":
        w = 0.24 * size
        marks.append(lines([(w / 2, high), (w / 2, low)], t))
    elif sign == "‖":
        w = 0.38 * size
        marks += [lines([(x * size, high), (x * size, low)], t) for x in (0.12, 0.26)]
    else:
        raise Unable(sign)
    return Box(w, high, -low, marks)


def mirrored(path, w):
    """path the other way round, as in a mirror, in a box w wide."""
    return [(p[0], *(w - v if n % 2 == 0 else v for n, v in enumerate(p[1:]))) for p in path]


def arrow(w, size, left, right, lines):
    """An arrow w wide, standing on the baseline."""
    t = 0.045 * size
    head, half = min(0.2 * size, w * 0.5), 0.11 * size
    y = half
    marks = []
    gap = 0 if lines == 1 else 0.055 * size
    cut = 0 if lines == 1 else 0.07 * size
    for dy in ((0,) if lines == 1 else (gap, -gap)):
        marks.append(("stroke", [("M", cut * left + t / 2, y + dy), ("L", w - cut * right - t / 2, y + dy)], t))
    half += gap
    for there, tip, back in ((left, t / 2, head), (right, w - t / 2, w - head)):
        if there:
            bend = tip + (back - tip) * 0.35
            marks.append(("stroke", [("M", back, y + half), ("C", bend, y + half * 0.45, tip, y, tip, y),
                                     ("C", tip, y, bend, y - half * 0.45, back, y - half)], t))
    return Box(w, y + half + t / 2, max(0, half - y), marks)


def brace(w, size, sign):
    """A brace, bracket or arc lying above (or below) something w wide."""
    t = 0.05 * size
    top = sign in "⏞⏜⎴︷"
    if sign in "⎴⎵":
        h = 0.18 * size
        path = [("M", t / 2, 0), ("L", t / 2, h - t / 2), ("L", w - t / 2, h - t / 2), ("L", w - t / 2, 0)]
    elif sign in "⏜⏝":
        h = min(0.25 * size, 0.12 * size + 0.05 * w)
        path = [("M", t / 2, 0), ("C", w * 0.25, h * 1.3, w * 0.75, h * 1.3, w - t / 2, 0)]
    else:
        h = 0.42 * size
        y, r = h / 2, min(0.55 * size, w / 4)
        path = [("M", t / 2, 0), ("C", r * 0.15, y * 0.75, r * 0.5, y, r, y), ("L", w / 2 - r, y),
                ("C", w / 2 - r * 0.5, y, w / 2 - r * 0.12, y * 1.2, w / 2, h),
                ("C", w / 2 + r * 0.12, y * 1.2, w / 2 + r * 0.5, y, w / 2 + r, y),
                ("L", w - r, y), ("C", w - r * 0.5, y, w - r * 0.15, y * 0.75, w - t / 2, 0)]
    if not top:
        path = [(p[0], *(h - v if n % 2 else v for n, v in enumerate(p[1:]))) for p in path]
    return Box(w, h, 0, [("stroke", path, t)])


def accent(mark, w, size):
    """The accent mark over something w wide, standing on the baseline."""
    t = 0.05 * size
    if mark in ("\u0302", "\u030c"):
        w = max(0.34 * size, min(w * 0.9, 2.5 * size))
        h = min(0.16 * size + 0.03 * w, 0.24 * size)
        ends, tip = (0, h) if mark == "\u0302" else (h, 0)
        return Box(w, h + t / 2, 0, [("stroke", [("M", t / 2, ends), ("L", w / 2, tip), ("L", w - t / 2, ends)], t)])
    if mark == "\u0303":
        w = max(0.38 * size, min(w * 0.9, 2.5 * size))
        h = min(0.12 * size + 0.02 * w, 0.2 * size)
        return Box(w, h, 0, [("stroke", [("M", t / 2, h * 0.15), ("C", w * 0.25, h * 1.5, w * 0.6, h * -0.4, w * 0.72, h * 0.1),
                                         ("C", w * 0.85, h * 0.3, w * 0.95, h * 0.6, w - t / 2, h * 0.85)], t)])
    if mark in ("\u0307", "\u0308", "\u20db"):
        r = 0.055 * size
        count = {"\u0307": 1, "\u0308": 2, "\u20db": 3}[mark]
        return Box(r * (4 * count - 2), 2 * r, 0, [disc(r + 4 * r * n, r, r) for n in range(count)])
    if mark == "\u0306":
        w, h = 0.34 * size, 0.13 * size
        return Box(w, h, 0, [("stroke", [("M", t / 2, h), ("C", w * 0.2, -h * 0.2, w * 0.8, -h * 0.2, w - t / 2, h)], t)])
    w, h = 0.2 * size, 0.18 * size
    ends = (0, w) if mark == "\u0301" else (w, 0)
    return Box(w, h, 0, [("stroke", [("M", ends[0], 0), ("L", ends[1], h)], t * 1.2)])


def disc(x, y, r):
    k = 0.5523 * r
    return "fill", [("M", x + r, y), ("C", x + r, y + k, x + k, y + r, x, y + r),
                    ("C", x - k, y + r, x - r, y + k, x - r, y), ("C", x - r, y - k, x - k, y - r, x, y - r),
                    ("C", x + k, y - r, x + r, y - k, x + r, y), ("Z",)]


def primes(fonts, count, size):
    """The strokes of f′, f″ and so on, at their place over the baseline."""
    step, w, low, high = 0.15 * size, 0.13 * size, 0.42 * size, 0.76 * size
    made = Box(step * (count - 1) + w + 0.07 * size, high, 0)
    for n in range(count):
        x = 0.05 * size + step * n
        made.marks.append(("fill", [("M", x, low), ("L", x + 0.03 * size, low), ("L", x + w, high - 0.03 * size),
                                    ("L", x + w * 0.55, high), ("Z",)]))
        made.marks += hidden_text(fonts, "′", size, x)
    return made


# ---------- layout ----------
class Atom:
    """A box in a row with what it is there: "ord", "op", "bin", "rel", "open", "close" or "punct"."""
    __slots__ = ("box", "kind", "sign", "left", "right", "el", "gap", "mark")

    def __init__(self, box, kind="ord", el=None, sign=""):
        self.box, self.kind, self.el, self.sign = box, kind, el, sign
        self.left = self.right = None  # space asked for by the formula itself
        self.gap = 0  # space before it
        self.mark = ""  # the arrow or bracket that is to grow


def core(el):
    """The sign that el is, also with raised and lowered parts, or in a group of its own; or None."""
    for _ in range(100):
        name = local(el)
        if name == "mo" or name == "mi" and sign_text(el) in SIGNS_AS_NAMES:
            return el
        parts = children(el)
        if name in ("msub", "msup", "msubsup", "munder", "mover", "munderover", "mmultiscripts") and parts or \
                name in ("mrow", "mstyle", "mpadded") and len(parts) == 1:
            el = parts[0]
        else:
            return None
    return None


def take_number(math):
    """Take the number out of a numbered equation: the label of a table row, or what follows the "#" of Word. Returns
    its text, or "" if the formula has none."""
    table = math
    while len(children(table)) == 1 and local(table) in ("math", "mrow", "mstyle"):
        table = children(table)[0]
    lines = children(table) if local(table) == "mtable" else []
    cells = children(lines[0]) if len(lines) == 1 else []
    if len(cells) > 1 and local(lines[0]) == "mlabeledtr":
        place, number = lines[0], cells[:1]
    elif cells and local(lines[0]) == "mtr":
        place = cells[-1]
        parts = children(place)
        mark = next((n for n, el in enumerate(parts) if n and local(el) == "mo" and sign_text(el) == "#"), len(parts))
        number = parts[mark:]
    else:
        return ""
    text = "".join("".join("".join(el.itertext()).split()) for el in number).lstrip("#")
    if not 0 < len(text) <= 14 or any(local(e) in ("mfrac", "msup", "msub", "msubsup", "msqrt", "mtable") for el in number
                                      for e in el.iter()):
        return ""
    for el in number:
        place.remove(el)
    if local(place) == "mlabeledtr":
        place.tag = place.tag.replace("mlabeledtr", "mtr")
    if len(children(lines[0])) == 1:  # nothing but the formula: no table is needed
        cell = children(lines[0])[0]
        cell.tag = cell.tag.replace("mtd", "mrow")
        table.getparent().replace(table, cell)
    return text


def sign_text(el):
    return DROPPED.sub("", "".join(el.itertext())).strip()


class Layout:
    def __init__(self, fonts):
        self.fonts = fonts
        self.count = 0
        name = fonts.of("−") or fonts.of("+")
        if name:
            box = fonts.box(name, "−" if fonts.of("−") else "+")
            self.axis = (box[1] + box[3]) / 2
        if not name or not 0.15 < self.axis < 0.4:
            self.axis = 0.26

    def formula(self, math, display):
        """The Atoms of the formula, with the spaces before them."""
        items = children(math)
        while len(items) == 1 and local(items[0]) in ("mrow", "mstyle", "mpadded"):
            display = {"true": True, "false": False}.get(items[0].get("displaystyle"), display)
            items = children(items[0])
        atoms = self.atoms(items, 0, display)
        if not atoms:
            raise Unable("empty")
        return atoms

    # ---------- letters ----------
    def text(self, text, size, style="", strict=True):
        """A box with text in the font style ("", "B", "I" or "BI")."""
        made = Box(0, 0, 0)
        run, start, last = "", 0.0, None
        x = 0.0
        for char in text:
            if char in SPACES:
                if run:
                    made.marks.append(("text", start, 0, last, size, run))
                run, last = "", None
                x += SPACES[char] * size
                continue
            name = self.fonts.of(char, style)
            if name is None:
                base, own = plain_letters(char)
                simple = unicodedata.normalize("NFKC", base)
                if simple != char and all(self.fonts.of(c) for c in simple):  # a rare letter as an ordinary one
                    if run:
                        made.marks.append(("text", start, 0, last, size, run))
                        run, last = "", None
                    inner = self.text(simple, size, "B" if char not in "ℓℏ" else "I")
                    made.put(inner, x, 0)
                    x += inner.w
                    continue
                raise Unable(char)
            if name != last:
                if run:
                    made.marks.append(("text", start, 0, last, size, run))
                run, start, last = "", x, name
            run += char
            left, low, right, high = self.fonts.box(name, char)
            made.h, made.d = max(made.h, high * size), max(made.d, -low * size)
            width = self.fonts.width(name, char)
            made.slant = max(0, (right - width)) * size
            x += width * size
        if run:
            made.marks.append(("text", start, 0, last, size, run))
        made.w = x
        made.letter = len(text) == 1
        return made

    def token(self, el, level):
        """A number, a name or a text."""
        size = SIZES[min(level, 2)]
        name = local(el)
        text = "".join(el.itertext())
        text = DROPPED.sub("", re.sub(r"\s+", " ", text))
        if name not in ("mtext", "ms"):
            text = text.strip()
        text, style = plain_letters(unicodedata.normalize("NFC", text))
        variant = el.get("mathvariant")
        if variant in ALPHABETS:
            text, style = in_alphabet(text, variant), ""
        elif variant in STYLES:
            style = STYLES[variant]
        elif variant or style is None:
            style = ""
        if name in ("mi", "mn"):
            base = text.rstrip("".join(PRIMES))
            count = sum(PRIMES[c] for c in text[len(base):])
            letter = base[:1]
            marks = base[1:]
            if not variant and name == "mi" and not style and letter.isalpha() and \
                    (letter < "\u0530" or "\u1e00" <= letter <= "\u1fff") and \
                    (len(base) == 1 or all(unicodedata.combining(c) for c in marks)):
                style = "I"
            if marks and all(c in MARKS or c in OVER_ARROWS or c in LINES for c in marks):
                made = self.text(letter, size, style)
                for c in marks:
                    made = self.over(made, c, size) if c != "\u0332" else self.lined(made, size, False)
            else:
                made = self.text(base, size, style)
            if count >= 20:
                raise Unable("too many strokes")
            return beside([made, primes(self.fonts, count, size)]) if count else made
        return self.text(text, size, style)

    def operator(self, el, level, display, half=None):
        """The sign el; half: how far it is to reach above and below the axis."""
        size = SIZES[min(level, 2)]
        text = sign_text(el)
        if not text:
            return Box()
        axis = self.axis * size
        shape = BARS.get(text, text)
        if half is not None and (shape in OPENING or shape in CLOSING or shape in "|‖"):
            if half > 0.62 * size or shape in "|‖⟨⟩" and half > 0.5 * size:
                return bracket(self.fonts, shape, size, half, axis)
        if text in BIG or text in INTEGRALS:
            return self.big(text, size, display)
        if all(c in PRIMES for c in text):
            return primes(self.fonts, min(sum(PRIMES[c] for c in text), 20), size)
        text, style = plain_letters(text.replace("-", "−") if self.fonts.of("−") else text)
        style = STYLES.get(el.get("mathvariant"), style or "")
        if len(text) == 1 and self.fonts.of(text) is None:
            if text in ARROWS:
                made = arrow(0.95 * size, size, *ARROWS[text])
                return self.on_axis(made, axis)
            if shape in OPENING or shape in CLOSING or shape in "|‖":
                return bracket(self.fonts, shape, size, 0.5 * size, axis)
        return self.text(text, size, style)

    @staticmethod
    def on_axis(box, axis):
        made = Box()
        made.put(box, 0, axis - (box.h - box.d) / 2)
        return made

    def big(self, sign, size, display):
        """A sign such as that of a sum, larger in a formula on a line of its own, with its middle on the axis."""
        name = self.fonts.of(sign)
        if name is None:
            raise Unable(sign)
        left, low, right, high = self.fonts.box(name, sign)
        wanted = (2.0 if display else 1.3) if sign in INTEGRALS else (1.4 if display else 1.0)
        large = size * wanted / max(high - low, 0.3)
        width = max(self.fonts.width(name, sign), right) * large
        y = self.axis * size - (high + low) / 2 * large
        made = Box(width, y + high * large, -(y + low * large), [("text", 0, y, name, large, sign)])
        if sign in INTEGRALS:
            made.slant = 0.12 * wanted * size  # what stands below comes nearer than what stands above
            made.w -= min(left, 0.1) * large
            made.marks = [("text", -min(left, 0.1) * large, y, name, large, sign)]
        return made

    # ---------- rows ----------
    def row(self, items, level, display, operand=False):
        atoms = self.atoms(items, level, display, operand)
        if len(atoms) == 1:
            return atoms[0].box
        made = Box()
        x = 0
        for atom in atoms:
            x += atom.gap
            made.put(atom.box, x, 0)
            x += atom.box.w
        made.w = max(x, 0)
        if atoms:
            made.slant = atoms[-1].box.slant
        return made

    def one(self, el, level, display):
        return self.row([el], level, display)

    def atoms(self, items, level, display, operand=False):
        """The Atoms of elements that stand one after the other. operand: something stands before them, so that a
        sign at the start, as in the second column of equations, is one between two things."""
        size = SIZES[min(level, 2)]
        axis = self.axis * size
        flat = []
        opened = []  # the signs of the brackets that wait for their other half
        for el in items:
            if local(el) == "mo" and "".join(el.itertext()).strip() == "\u2061":
                if flat and flat[-1].kind == "ord":
                    flat[-1].kind = "op"
                continue
            if local(el) in ("mprescripts", "none"):
                continue
            atom = self.classify(el, flat[-1] if flat else None, operand, opened)
            if atom.mark == "open":
                opened.append(BARS.get(atom.sign, atom.sign))
            elif atom.mark == "close" and opened:
                opened.pop()
            flat.append(atom)
        frames = [[None, 0.0, 0.0, [], 0]]  # [the open bracket's atom, height, depth, bars in between, its place]

        def extend(box, frame):
            frame[1], frame[2] = max(frame[1], box.h), max(frame[2], box.d)

        def grow(atom, frame):
            half = max(frame[1] - axis, frame[2] + axis) * 1.02
            fixed = core(atom.el).get("stretchy") == "false"
            atom.box = self.build(atom.el, level, display, None if fixed else half)

        def closed(frame):
            for atom in frame[3]:
                grow(atom, frame)
            for box in [a.box for a in frame[3]]:
                extend(box, frame)

        for n, atom in enumerate(flat):
            if atom.mark == "open":
                frames.append([atom, 0.0, 0.0, [], n])
            elif atom.mark == "close":
                if len(frames) > 1:
                    frame = frames.pop()
                    closed(frame)
                    grow(frame[0], frame)
                    grow(atom, frame)
                    extend(frame[0].box, frame)
                else:
                    frame = frames[0]
                    if self.fenced(atom):
                        grow(atom, frame)
                    else:
                        atom.box = self.build(atom.el, level, display)
                extend(atom.box, frame)
                if frame is not frames[-1]:
                    frames[-1][1], frames[-1][2] = max(frames[-1][1], frame[1]), max(frames[-1][2], frame[2])
            elif atom.mark == "bar":
                frames[-1][3].append(atom)
            else:
                if atom.box is None:
                    atom.box = self.build(atom.el, level, display)
                extend(atom.box, frames[-1])
        while len(frames) > 1:  # brackets that nothing closes, such as the one before several cases
            frame = frames.pop()
            closed(frame)
            place = frame[4]
            before_table = place + 1 < len(flat) and flat[place + 1].el is not None and local(flat[place + 1].el) == "mtable"
            if self.fenced(frame[0]) or before_table:
                grow(frame[0], frame)
            else:
                frame[0].box = self.build(frame[0].el, level, display)
            extend(frame[0].box, frame)
            frames[-1][1], frames[-1][2] = max(frames[-1][1], frame[1]), max(frames[-1][2], frame[2])
        closed(frames[0])
        self.space(flat, size, level, operand)
        return flat

    @staticmethod
    def fenced(atom):
        sign = core(atom.el)
        return sign.get("fence") == "true" or sign.get("stretchy") == "true"

    def classify(self, el, previous, operand, opened):
        """The Atom for el, without its box, which can depend on what comes after it."""
        fb2_cancel.check()
        self.count += 1
        self.fonts.parts += 1
        if self.count > MAX_PARTS or self.fonts.parts > MAX_BOOK_PARTS:
            raise Unable("size")
        atom = Atom(None, "ord", el)
        sign = core(el)
        if sign is None:
            text = sign_text(el) if local(el) == "mi" else ""
            if len(text) > 1 and text.isalpha() or local(el) in ("munder", "msub", "msup", "munderover") and \
                    local(children(el)[0]) == "mi" and len(sign_text(children(el)[0])) > 1 and \
                    sign_text(children(el)[0]).isalpha():
                atom.kind = "op"  # a name, such as sin
            return atom
        text = sign_text(sign)
        atom.sign = text
        if local(el) == "mo":
            for side in ("lspace", "rspace"):
                space = self.length(el.get(side))
                if space is not None:
                    setattr(atom, "left" if side == "lspace" else "right", space)
        shape = BARS.get(text, text)
        form = sign.get("form")
        starts = previous is None and not operand or previous is not None and previous.kind in ("bin", "rel", "open", "punct", "op")
        if shape in OPENING or shape in CLOSING:
            opening = form == "prefix" or form != "postfix" and shape in OPENING
            if not form and shape == "]" and starts and "[" not in opened:  # ]a, b[ is written too
                opening = True
            elif not form and shape == "[" and not starts and opened[-1:] == ["]"]:
                opening = False
            atom.kind = atom.mark = "open" if opening else "close"
        elif shape and shape in "|‖":
            if form == "prefix" or not form and starts:
                atom.kind = atom.mark = "open"
            elif form == "postfix" or opened[-1:] == [shape]:
                atom.kind = atom.mark = "close"
            else:
                atom.kind, atom.mark = "rel" if opened else "close", "bar"
        elif text in BIG or text in INTEGRALS or text in LIMIT_NAMES or len(text) > 1 and text.isalpha():
            atom.kind = "op"
        elif text in BINARY or text == "-":
            atom.kind = "bin"
        elif text in PUNCTUATION:
            atom.kind = "punct"
        elif text in RELATIONS or text and text not in NO_RELATION and unicodedata.category(text[0]) == "Sm" or text in ARROWS:
            atom.kind = "rel"
        elif text == "!":
            atom.kind = "close"
        return atom

    def space(self, atoms, size, level, operand):
        """Set the space before each of the atoms."""
        previous = "ord" if operand else None
        for n, atom in enumerate(atoms):
            if atom.kind == "bin":
                after = atoms[n + 1].kind if n + 1 < len(atoms) else None
                if previous in (None, "bin", "op", "rel", "open", "punct") or after in (None, "rel", "close", "punct"):
                    atom.kind = "ord"
            previous = atom.kind
        thin, medium, thick = 3 / 18 * size, 4 / 18 * size, 5 / 18 * size
        tight = level > 0
        before = Atom(Box(), "ord") if operand else None
        for atom in atoms:
            if before is None:
                atom.gap = 0
            else:
                a, b = before.kind, atom.kind
                gap = 0
                if "rel" in (a, b):
                    gap = 0 if tight or a == b or a == "open" or b in ("close", "punct") else thick
                elif "bin" in (a, b):
                    gap = 0 if tight else medium
                elif a == "punct":
                    gap = thin if not tight else thin / 2
                elif a == "op" and b not in ("open", "close", "punct") or b == "op" and a != "open":
                    gap = thin
                if before.right is not None or atom.left is not None:
                    gap = (before.right if before.right is not None else gap / 2) + \
                          (atom.left if atom.left is not None else gap / 2)
                if before.box.slant and before.kind != "op" and b in ("close", "ord", "punct") and gap < before.box.slant:
                    gap += before.box.slant * (1 if b == "close" else 0.5)
                atom.gap = max(-1, gap)
            before = atom

    @staticmethod
    def length(value):
        """A width written in the formula, as a part of the text size; None if there is none."""
        if not value:
            return None
        if value in NAMED_SPACES:
            return NAMED_SPACES[value]
        found = extras.points(value, 11)
        return None if found is None else max(-2.0, min(found / 11, 20.0))

    # ---------- parts ----------
    def build(self, el, level, display, half=None):
        """The box of the element el."""
        name = local(el)
        parts = children(el)
        size = SIZES[min(level, 2)]
        if name == "mo" or name == "mi" and sign_text(el) in SIGNS_AS_NAMES:
            return self.operator(el, level, display, half)
        if name in ("mi", "mn", "mtext", "ms"):
            return self.token(el, level)
        if name in ("mrow", "merror", "mpadded", "math"):
            if half is not None and len(parts) == 1:
                return self.build(parts[0], level, display, half)
            return self.row(parts, level, display)
        if name == "mstyle":
            display = {"true": True, "false": False}.get(el.get("displaystyle"), display)
            wanted = re.fullmatch(r"([+-]?)(\d)", el.get("scriptlevel", ""))
            if wanted:
                level = int(wanted[2]) if not wanted[1] else max(0, level + int(wanted[0]))
            if half is not None and len(parts) == 1:
                return self.build(parts[0], level, display, half)
            return self.row(parts, level, display)
        if name == "mspace":
            return Box(max(0, self.length(el.get("width")) or 0) * size)
        if name == "mphantom":
            inner = self.row(parts, level, display)
            return Box(inner.w, inner.h, inner.d)
        if name == "mfrac":
            return self.fraction(el, parts, level, display)
        if name == "msqrt":
            return self.root(self.row(parts, level, display), None, size, display)
        if name == "mroot":
            return self.root(self.one(parts[0], level, display), self.one(parts[1], level + 2, False), size, display)
        if name in ("msub", "msup", "msubsup"):
            low = parts[1] if name != "msup" else None
            high = parts[-1] if name != "msub" else None
            if name == "msub" and display and local(parts[0]) in ("mo", "mi") and sign_text(parts[0]) in LIMIT_NAMES:
                return self.limits("munder", parts, level, display, half)  # many programs write lim so
            return self.scripts(self.build_base(parts[0], level, display, half), low, high, level,
                                core(parts[0]) is not None)
        if name in ("munder", "mover", "munderover"):
            return self.limits(name, parts, level, display, half)
        if name == "mmultiscripts":
            return self.multiscripts(parts, level, display, half)
        if name == "mtable":
            return self.table(el, level, display)
        if name == "menclose":
            return self.enclosed(self.row(parts, level, display), el.get("notation", "longdiv").split(), size)
        raise Unable(name)

    def build_base(self, el, level, display, half):
        return self.build(el, level, display, half) if half is not None else self.one(el, level, display)

    def fraction(self, el, parts, level, display):
        size = SIZES[min(level, 2)]
        inner = level if display else level + 1
        over, under = self.one(parts[0], inner, False), self.one(parts[1], inner, False)
        line = not re.match(r"0+(\.0*)?\D*$", el.get("linethickness", ""))
        axis, t = self.axis * size, LINE * size if line else 0
        gap = (0.14 if display else 0.09) * size if line else (0.25 if display else 0.16) * size
        pad = 0.08 * size
        w = max(over.w, under.w) + 2 * pad
        up = max(axis + t / 2 + gap + over.d, (0.66 if display else 0.4) * size)
        down = max(gap + t / 2 - axis + under.h, (0.66 if display else 0.34) * size)
        made = Box(w + 2 * pad)
        made.put(over, pad + (w - over.w) / 2, up)
        if line:
            made.marks.append(rule(pad, axis - t / 2, w, t))
        made.put(under, pad + (w - under.w) / 2, -down)
        return made

    def root(self, inner, degree, size, display):
        t = LINE * size
        gap = (0.13 if display else 0.08) * size
        high = max(inner.h, 0.62 * size) + gap + t
        low = -max(inner.d, 0.04 * size)
        tall = high - low
        w = min(0.52 * size + 0.05 * tall, 0.85 * size)
        tick = low + min(0.5 * tall, 0.6 * size)
        made = Box()
        x = 0
        if degree is not None and (degree.w or degree.h):
            x = max(0, degree.w - w * 0.42)
            made.put(degree, max(0, w * 0.42 - degree.w), tick + 0.12 * size + degree.d)
        a, b, c = (x + 0.05 * w, tick - 0.07 * size), (x + 0.24 * w, tick), (x + 0.55 * w, low + 0.02 * size)
        end = x + w
        top = high - t / 2
        made.marks.append(("stroke", [("M", *a), ("L", *b), ("L", *c), ("L", end, top), ("L", end + inner.w + 0.06 * size, top)], t))
        thick = 0.045 * size
        made.marks.append(("fill", [("M", b[0] - thick / 2, b[1]), ("L", b[0] + thick, b[1] + t / 3), ("L", c[0] + thick / 2, c[1] + t),
                                    ("L", c[0], c[1] - t / 2), ("Z",)]))
        made.marks += hidden_text(self.fonts, "√", size, x)
        made.put(inner, end + 0.03 * size, 0)
        made.w = end + inner.w + 0.1 * size
        made.h, made.d = max(made.h, high), max(made.d, -low)
        return made

    def scripts(self, base, low, high, level, sign=False):
        size, small = SIZES[min(level, 2)], SIZES[min(level + 1, 2)]
        if high is not None and not base.w and not base.h and local(high) != "mo":
            base = Box(0, 0.45 * size, 0)  # nothing before it: a raised sign of what stands before the formula
        made = Box()
        made.put(base, 0, 0)
        text = sign_text(high) if high is not None else ""
        count = sum(PRIMES.get(c, 100) for c in text) if text and local(high) in ("mo", "mi", "mtext") else 100
        if count < 20:  # f′: the strokes stand at their place by themselves
            above = primes(self.fonts, count, size)
            up = max(0, base.h - 0.75 * size) if not base.letter else 0
        else:
            above = self.one(high, level + 1, False) if high is not None else None
            up = 0
            if above is not None:
                up = max(0.36 * size, above.d + 0.13 * size, 0 if base.letter else base.h - 0.32 * small)
        below = self.one(low, level + 1, False) if low is not None else None
        slant = base.slant
        if below is not None:
            down = max((0.24 if above is not None else 0.16) * size, below.h - 0.36 * size,
                       0 if base.letter else base.d + 0.08 * small)
            if above is not None:
                missing = 0.16 * size - ((up - above.d) - (below.h - down))
                if missing > 0:
                    down += missing
            integral = slant if sign else 0
            made.put(below, max(0, base.w - integral) + 0.02 * size, -down)
        if above is not None:
            made.put(above, base.w + (0 if sign else slant) + 0.03 * size, up)
        made.w += 0.04 * size
        return made

    def multiscripts(self, parts, level, display, half):
        if not parts:
            return Box()
        size = SIZES[min(level, 2)]
        names = [local(c) for c in parts]
        cut = names.index("mprescripts") if "mprescripts" in names else len(parts)
        made = self.build_base(parts[0], level, display, half)

        def pairs(items):
            for n in range(0, len(items), 2):
                yield [None if e is None or local(e) == "none" else e for e in (items[n], items[n + 1] if n + 1 < len(items) else None)]
        for low, high in pairs(parts[1:cut]):
            made = self.scripts(made, low, high, level)
        for low, high in pairs(parts[cut + 1:]):
            ghost = Box(0, made.h, made.d)
            ghost.letter = made.letter
            ahead = Box()
            scripts = self.scripts(ghost, low, high, level)
            wide = max((box.w for _, _, box in scripts.inside), default=0)
            for _, y, box in scripts.inside:
                ahead.put(box, wide - box.w, y)  # next to the letter they belong to
            joined = Box()
            joined.put(ahead, 0, 0)
            joined.put(made, wide + 0.05 * size, 0)
            joined.letter = made.letter
            made = joined
        return made

    def limits(self, name, parts, level, display, half):
        """What stands over and under something: limits, accents, lines, braces and arrows."""
        size = SIZES[min(level, 2)]
        low = parts[1] if name != "mover" else None
        high = parts[-1] if name != "munder" else None
        sign = core(parts[0])
        text = sign_text(sign) if sign is not None else ""
        plain = sign_text(parts[0]) if local(parts[0]) in ("mo", "mi", "mtext") else ""
        if sign is not None and not display and sign.get("movablelimits") != "false" and \
                (text in BIG or text in LIMIT_NAMES or sign.get("movablelimits") == "true"):
            return self.scripts(self.one(parts[0], level, display), low, high, level, True)
        if sign is not None and text in ARROWS and plain:
            labels = [self.one(e, level + 1, False) for e in (low, high) if e is not None]
            w = max([0.9 * size] + [box.w + 0.5 * size for box in labels])
            base = self.on_axis(arrow(w, size, *ARROWS[text]), self.axis * size)
        else:
            base = self.build_base(parts[0], level, display, half)
        for el, above in ((low, False), (high, True)):
            if el is None:
                continue
            mark = sign_text(el) if local(el) in ("mo", "mi", "mtext") else ""
            if mark in LINES:
                base = self.lined(base, size, above)
            elif above and (mark in OVER or mark in MARKS) or mark in OVER_ARROWS and local(el) == "mo":
                base = self.over(base, mark, size, above)
            elif mark in BRACES:
                base = self.stacked(base, brace(max(base.w, 0.5 * size), size, mark), above, 0.08 * size)
            else:
                shift = base.slant if text in INTEGRALS else 0
                gap = 0.12 if local(parts[0]) not in ("munder", "mover") else 0.2  # further from the tip of a brace
                base = self.stacked(base, self.one(el, level + 1, False), above, gap * size, shift / 2)
        return base

    def lined(self, base, size, above):
        """base with a line over or under it."""
        t = LINE * size
        gap = 0.09 * size
        made = Box()
        made.put(base, 0, 0)
        made.letter = base.letter
        if above:
            made.marks.append(rule(0.04 * size + base.slant / 2, base.h + gap, max(0.1 * size, base.w - 0.04 * size), t))
            made.h = base.h + gap + t
        else:
            made.marks.append(rule(0, -base.d - gap - t, base.w, t))
            made.d = base.d + gap + t
        return made

    def over(self, base, mark, size, above=True):
        mark = OVER.get(mark, mark)
        if mark == "\u0305":
            return self.lined(base, size, True)
        if mark in OVER_ARROWS:
            w = max(base.w, 0.42 * size)
            made = arrow(w, size * 0.8, *OVER_ARROWS[mark])
        elif mark in MARKS:
            made = accent(mark, base.w, size)
        else:
            raise Unable(mark)
        result = self.stacked(base, made, above, 0.07 * size, base.slant / 2 + (0.05 * size if base.letter else 0))
        result.letter = base.letter
        result.slant = base.slant
        return result

    @staticmethod
    def stacked(base, box, above, gap, shift=0):
        """box in the middle over or under base."""
        w = max(base.w, box.w)
        made = Box(w)
        made.put(base, (w - base.w) / 2, 0)
        x = max(0, (w - box.w) / 2 + (shift if above else -shift))
        made.put(box, x, base.h + gap + box.d if above else -base.d - gap - box.h)
        return made

    def enclosed(self, inner, notation, size):
        t = LINE * size
        pad = 0.15 * size
        box = {"box", "roundedbox", "circle", "actuarial", "longdiv"} & set(notation)
        w, high, low = inner.w + 2 * pad, inner.h + pad, -inner.d - pad
        made = Box()
        made.put(inner, pad, 0)
        made.w, made.h, made.d = w, high, -low
        sides = set(notation)
        if {"box", "roundedbox"} & box:
            sides |= {"left", "right", "top", "bottom"}
        if {"actuarial", "longdiv"} & box:
            sides |= {"top", "right" if "actuarial" in box else "left"}
        if "radical" in sides:
            return self.root(inner, None, size, False)
        if "circle" in box:
            x, y, a, b = w / 2, (high + low) / 2, w * 0.62, (high - low) * 0.62
            k = 0.5523
            made = Box()
            made.put(inner, pad + a - w / 2, 0)
            made.marks.append(("stroke", [("M", 2 * a, y), ("C", 2 * a, y + k * b, a + k * a, y + b, a, y + b),
                                          ("C", a - k * a, y + b, 0, y + k * b, 0, y),
                                          ("C", 0, y - k * b, a - k * a, y - b, a, y - b),
                                          ("C", a + k * a, y - b, 2 * a, y - k * b, 2 * a, y)], t))
            made.w, made.h, made.d = 2 * a, y + b, b - y
            return made
        middle = (high + low) / 2
        for side, a, b in (("left", (0, low), (0, high)), ("right", (w, low), (w, high)), ("top", (0, high), (w, high)),
                           ("bottom", (0, low), (w, low)), ("updiagonalstrike", (0, low), (w, high)),
                           ("downdiagonalstrike", (0, high), (w, low)), ("horizontalstrike", (0, middle), (w, middle)),
                           ("verticalstrike", (w / 2, low), (w / 2, high))):
            if side in sides:
                made.marks.append(("stroke", [("M", *a), ("L", *b)], t))
        return made

    def table(self, el, level, display):
        size = SIZES[min(level, 2)]
        rows = []
        sides_of = el.get("columnalign", "").split()
        equations = el.get("displaystyle") == "true" or {"left", "right"} <= set(sides_of)
        for line in children(el):
            if local(line) not in ("mtr", "mlabeledtr"):
                continue
            cells = [cell for cell in children(line) if local(cell) == "mtd"]
            if local(line) == "mlabeledtr" and len(cells) > 1:
                cells = cells[1:] + cells[:1]  # the number of an equation
            row = []
            for n, cell in enumerate(cells):
                if any(cell.get(name, "1") != "1" for name in ("columnspan", "rowspan")):
                    raise Unable("cells")
                sides = cell.get("columnalign") or (line.get("columnalign", "").split() or sides_of or ["center"])
                side = sides if isinstance(sides, str) else sides[min(n, len(sides) - 1)]
                paired = equations and n % 2 == 1
                row.append((self.row(children(cell), level, display and equations or el.get("displaystyle") == "true",
                                     operand=paired), side))
            rows.append(row)
        rows = [row for row in rows if row]
        if not rows:
            return Box()
        widths = [0.0] * max(map(len, rows))
        for row in rows:
            for n, (box, _) in enumerate(row):
                widths[n] = max(widths[n], box.w)
        edge = 0 if equations else 0.12 * size
        places, x = [], edge
        for n, w in enumerate(widths):
            places.append(x)
            x += w + (0 if equations and n % 2 == 0 else (1.2 if equations else 0.75) * size)
        x = places[-1] + widths[-1] + edge
        gap = (0.3 if equations else 0.24) * size
        made = Box(x)
        y = 0.0
        lines = []
        for row in rows:
            high = max([0.68 * size] + [box.h for box, _ in row])
            deep = max([0.22 * size] + [box.d for box, _ in row])
            y -= high
            lines.append((y, row))
            y -= deep + gap
        total = -(y + gap)
        shift = total / 2 + self.axis * size
        for y, row in lines:
            for n, (box, side) in enumerate(row):
                room = widths[n] - box.w
                made.put(box, places[n] + (0 if side == "left" else room if side == "right" else room / 2), y + shift)
        made.w = x
        made.h, made.d = max(made.h, shift), max(made.d, total - shift)
        return made


# ---------- for the PDF writer ----------
class Formula:
    """A formula ready to be drawn: pieces [(space before, Box)], between which a line can be broken."""

    def __init__(self, atoms, display):
        self.display = display
        self.pieces = []
        depth = 0
        current, lead, x, slant = Box(), 0.0, 0.0, 0.0
        for n, atom in enumerate(atoms):
            fresh = False
            if current.inside and not depth:
                before = atoms[n - 1].kind
                fresh = atom.kind == "rel" if display else before in ("rel", "bin")
                fresh = fresh or display and atom.kind == "bin"
            if atom.kind == "open":
                depth += 1
            elif atom.kind == "close" and atom.mark == "close":
                depth = max(0, depth - 1)
            if fresh:
                current.w = max(x, 0)
                self.pieces.append((lead, current))
                current, lead, x = Box(), atom.gap, 0.0
            else:
                x += atom.gap
            current.put(atom.box, x, 0)
            x += atom.box.w
            slant = atom.box.slant
        current.w = max(x, 0) + slant
        self.pieces.append((lead, current))
        self.width = sum(lead + box.w for lead, box in self.pieces)
        self.widest = max(box.w for _, box in self.pieces)
        self.high = max(box.h for _, box in self.pieces)
        self.deep = max(box.d for _, box in self.pieces)
        if self.width <= 0:
            raise Unable("empty")


def lay_out(math, fonts, display):
    """The Formula for the MathML element math; Unable if it cannot be drawn."""
    layout = Layout(fonts)
    return Formula(layout.formula(math, display), display)


def draw(canvas, text, box, x, y, size, color):
    """Draw box with its baseline at (x, y) into the text object text, between its words, so that the letters of the
    formula come where they belong when the text is copied."""
    code = ["ET q"]
    number = "{:.3f}".format

    def path(steps, dx, dy):
        out = []
        for step in steps:
            values = [number((dx if n % 2 == 0 else dy) + v * size) for n, v in enumerate(step[1:])]
            out.append(" ".join(values + [{"M": "m", "L": "l", "C": "c", "Z": "h"}[step[0]]]))
        return " ".join(out)
    if color is not None:
        fill, line = type(text)(canvas), type(text)(canvas)
        fill._code, line._code = [], []
        fill.setFillColor(color)
        line.setStrokeColor(color)
        code += fill._code + line._code
    code.append("0 Tw 0 Ts 0 J 0 j")
    for dx, dy, mark in box.everything():
        dx, dy = x + dx * size, y + dy * size
        if mark[0] == "fill":
            code.append(path(mark[1], dx, dy) + " f")
        elif mark[0] == "stroke":
            code.append(f"{number(mark[2] * size)} w {path(mark[1], dx, dy)} S")
        else:
            _, mx, my, name, own, letters = mark
            piece = type(text)(canvas, dx + mx * size, dy + my * size)
            piece.setFont(name, own * size)
            piece.textOut(letters)
            code.append(piece.getCode() if mark[0] == "text" else f"q 3 Tr {piece.getCode()} Q")
    code.append("Q BT")
    text._code.append("\n".join(code))
