"""Formulas of the Equation Editor of older Word versions and of MathType, as Word's own formulas (Office Math).

A document keeps such a formula as an embedded object: a small compound file whose stream "Equation Native" describes
the formula in MTEF: records for lines, characters and templates (fractions, roots, sums and so on). Versions 3
(Equation Editor 3.0, MathType 3) and 5 (MathType 5 and later) are read; they number their templates differently."""
import struct

import fb2_cancel
from fb2_math import local
from office_math import o, run

STREAM = "Equation Native"
MAX_SIZE = 1_000_000  # bytes of one formula
MAX_DEPTH = 60  # lines and templates inside each other
MAX_PARTS = 20_000
MAX_MARKS = 10  # accents and the like on one sign

END, LINE, CHAR, TEMPLATE, PILE, MATRIX, ACCENT, RULER = range(8)
SPACES = {0xEB01: "", 0xEB02: "\u2009", 0xEB03: "\u205f", 0xEB04: "\u2005", 0xEB05: "\u2003", 0xEB06: "\u2003\u2003",
          0xEB08: "\u200a", 0xEF00: "", 0xEF01: "", 0xEF02: "\u2009", 0xEF03: "\u205f", 0xEF04: "\u2005",
          0xEF05: "\u2003", 0xEF06: "\u2003\u2003", 0xEF08: "\u200a"}
SIGNS = {0x2212: "−", 0x2329: "⟨", 0x232A: "⟩", 0xFE37: "⏞", 0xFE38: "⏟", 0xE922: "⋚", 0xE92D: "⋛", 0xE932: "≲",
         0xE933: "≳", 0xE93A: "≾", 0xE93B: "≿", 0xE98F: "·", 0xE90B: "⊇", 0xE90C: "⊆", 0xEA06: "≰", 0xEA07: "≱",
         0xEA0B: "⊉", 0xEA0C: "⊈", 0xEA34: "≨", 0xEA35: "≩", 0xEA42: "⊈", 0xEA43: "⊉", 0xEA44: "⊊", 0xEA45: "⊋",
         0xED10: "d", 0xED11: "e", 0xED12: "i", 0xED13: "j", 0xED16: "D"}
LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
SCRIPTS = {0xF000: "fraktur", 0xF080: "double-struck", 0xF100: "script"}  # letters from there on
TEXT, FUNCTION, VARIABLE, SMALL_GREEK, LARGE_GREEK, SYMBOL, VECTOR, NUMBER = range(1, 9)  # kinds of characters
BRACKETS = set("()[]{}")
STYLES = {FUNCTION: "p", LARGE_GREEK: "p", VECTOR: "b"}
ACCENTS = {2: "\u0307", 3: "\u0308", 4: "\u20db", 8: "\u0303", 9: "\u0302", 11: "\u20d7", 12: "\u20d6", 13: "\u20e1",
           14: "\u20d1", 15: "\u20d0", 17: "\u0305", 19: "\u0311", 20: "\u0306", 24: "\u20dc"}  # over the character
UNDER = {25: "\u0323", 26: "\u0324", 27: "\u20e8", 29: "\u0332", 30: "\u0330", 31: "\u032f", 32: "\u032e", 33: "→",
         34: "←", 35: "↔", 36: "⇁", 37: "↽"}
AFTER = {5: "′", 6: "″", 7: "‵", 18: "‴"}
THROUGH = {10: "\u0338", 16: "\u0335", 21: "\u0338", 22: "\u0338", 23: "\u20e5"}

# The templates, as (kind, what else it takes to write them), under their numbers in version 3 and in version 5.
FENCES = [("⟨", "⟩"), ("(", ")"), ("{", "}"), ("[", "]"), ("|", "|"), ("‖", "‖"), ("⌊", "⌋"), ("⌈", "⌉")]
V3 = {**{n: ("fence", *pair) for n, pair in enumerate(FENCES + [("[", "["), ("]", "]"), ("]", "["), ("[", ")"), ("(", "]")])},
      13: ("root",), 14: ("fraction", "bar"), 15: ("scripts",), 16: ("bar", "bot"), 17: ("bar", "top"),
      18: ("arrow", "←"), 19: ("arrow", "→"), 20: ("arrow", "↔"), 21: ("large", "∫", False), 22: ("large", "∬", False),
      23: ("large", "∭", False), 24: ("large", "∫", True), 25: ("large", "∬", True), 26: ("large", "∭", True),
      27: ("brace", "⏞", "top"), 28: ("brace", "⏟", "bot"),
      **{n: ("large", "∑∑∏∏∐∐⋃⋃⋂⋂"[n - 29], n % 2 == 1) for n in range(29, 39)}, 39: ("limit",), 40: ("division",),
      41: ("fraction", "lin"), 42: ("large", "", False), 43: ("large", "", True), 44: ("before",), 45: ("dirac",),
      46: ("vector", "bot"), 47: ("vector", "top"), 48: ("accent", "\u0311")}
V5 = {**{n: ("fence", *pair) for n, pair in enumerate(FENCES + [("⟦", "⟧"), ("(", ")")])},
      10: ("root",), 11: ("fraction", ""), 12: ("bar", "bot"), 13: ("bar", "top"), 14: ("arrow", ""), 15: ("large", "∫", None),
      **{n: ("large", "∑∏∐⋃⋂"[n - 16], None) for n in range(16, 21)}, 21: ("large", "", None), 22: ("large", "", None),
      23: ("limit",), 24: ("brace", "⏞⏟", ""), 25: ("brace", "⎴⎵", ""), 26: ("division",), 27: ("scripts",), 28: ("scripts",),
      29: ("scripts",), 30: ("dirac",), 31: ("vector", ""), 32: ("accent", "\u0303"), 33: ("accent", "\u0302"),
      34: ("accent", "\u0311"), 35: ("plain",), 36: ("plain",), 37: ("plain",)}


class Unreadable(Exception):
    pass


def formula(data):
    """The content of the stream "Equation Native" as a Word formula (oMath); None if it cannot be read."""
    if not data or len(data) > MAX_SIZE:
        return None
    try:
        start = int.from_bytes(data[:2], "little")
        parts = Reader(data[start:]).read()
    except (IndexError, Unreadable):
        return None
    return o("oMath", *parts) if parts else None


def embedded(data):
    """The formula in an embedded object, given as the bytes of the object's compound file (in RTF there is a little
    before it); None if there is none that can be read."""
    from doc_to_fb2 import OLE_SIGNATURE, Compound
    from html_to_fb2 import DocumentError
    start = data.find(OLE_SIGNATURE, 0, 1000)
    if start < 0:
        return None
    try:
        return formula(Compound(data[start:], "").stream(STREAM))
    except (DocumentError, struct.error):
        return None


class Sign:
    """A character: its text and how it looks. Neighbours are joined where they belong together, as in numbers."""

    def __init__(self, text, kind, script=None):
        self.text, self.kind, self.script = text, kind, script

    def elements(self):
        return run(self.text, STYLES.get(self.kind), self.kind == TEXT, self.script)


class Reader:
    def __init__(self, data):
        self.data = data
        self.version = data[0]
        self.at = 5
        self.parts = 0
        if self.version == 5:
            self.name()  # the program that made it
            self.at += 1  # in a line of text or on its own
        elif self.version != 3:
            raise Unreadable

    # ---------- numbers and names ----------
    def byte(self):
        self.at += 1
        return self.data[self.at - 1]

    def skip(self, count):
        self.at += count

    def word(self):
        return self.byte() | self.byte() << 8

    def name(self):
        end = self.data.find(b"\0", self.at)
        if end < 0:
            raise Unreadable
        self.at = end + 1

    def number(self):
        """A number of one byte, or of three if the first is 255."""
        value = self.byte()
        return self.word() if value == 255 else value

    def moved(self, options):
        """Skip by how much something was moved by hand."""
        if options & 8 and [self.byte(), self.byte()] == [128, 128]:
            self.at += 4

    def ruler(self, tag=False):
        if tag:
            self.byte()
        self.skip(3 * self.byte())

    # ---------- records ----------
    def read(self):
        """The whole formula, as a list of elements."""
        lines = [slot for slot in self.records(0, whole=True)[0] if slot]
        if len(lines) > 1:
            return [o("eqArr", *(o("e", *line) for line in lines))]
        return lines[0] if lines else []

    def records(self, depth, whole=False):
        """The records up to the end of the list they are in: the lines and piles in it, and what stands in a line."""
        if depth > MAX_DEPTH:
            raise Unreadable
        lines, items = [], []
        while self.at < len(self.data) or not whole:
            self.parts += 1
            if self.parts > MAX_PARTS:
                raise Unreadable
            if not self.parts % 1000:
                fb2_cancel.check()
            tag = self.byte()
            if self.version == 3:
                tag, options = tag & 15, tag >> 4
            else:
                options = self.byte() if LINE <= tag <= ACCENT else 0
            if tag == END:
                break
            if tag == LINE:
                self.moved(options)
                if options & 4:
                    self.word()
                if options & 2:
                    self.ruler(tag=True)
                lines.append(None if options & 1 else self.line(depth))
                items.append(lines[-1] or [])  # a line may also hold another line
            elif tag == CHAR:
                items.append(self.sign(options))
            elif tag == TEMPLATE:
                self.moved(options)
                items.append(self.template(depth))
            elif tag == PILE:
                self.moved(options)
                self.at += 2
                if options & 2:
                    self.ruler(tag=True)
                inside = [line or [] for line in self.records(depth + 1)[0]]
                found = inside[0] if len(inside) == 1 else [o("eqArr", *(o("e", *line) for line in inside))] if inside else []
                lines.append(found)
                items.append(found)
            elif tag == MATRIX:
                self.moved(options)
                found = [self.matrix(depth)]
                lines.append(found)
                items.append(found)
            else:
                self.setting(tag)
        return lines, items

    def setting(self, tag):
        """Skip a record that says how something looks."""
        if tag == RULER:
            self.ruler()
        elif tag == 8 and self.version == 3:
            self.at += 2
            self.name()
        elif tag == 8:
            self.number()
            self.byte()
        elif tag == 9:
            self.skip({101: 2, 100: 3}.get(self.byte(), 1))
        elif 10 <= tag <= 14:  # the usual sizes of letters
            pass
        elif self.version == 3:
            raise Unreadable
        elif tag == 15:
            self.number()
        elif tag == 16:
            options = self.byte()
            self.at += 8 if options & 1 else 6
            if options & 4:
                self.name()
        elif tag == 17:
            self.number()
            self.name()
        elif tag == 18:
            self.byte()
            for _ in range(2):  # sizes and spaces: a unit and digits of four bits each, up to 15
                left, half = self.byte(), 0
                while left:
                    value = self.byte()
                    for digit in (value >> 4, value & 15):
                        left -= digit == 15 and left > 0
            for _ in range(self.byte()):
                if self.byte():
                    self.byte()
        elif tag == 19:
            self.name()
        elif tag >= 100:
            self.skip(self.number())
        else:
            raise Unreadable

    def line(self, depth):
        return self.joined(self.records(depth + 1)[1])

    def sign(self, options):
        """A character, or the element of one with something over or under it."""
        self.moved(options)
        kind = (self.byte() - 128) & 255
        code = 0
        if self.version == 3:
            code, dressed = self.word(), options & 2
        else:
            if not options & 0x20:
                code = self.word()
            position = self.byte() if options & 4 else self.word() if options & 0x10 else 0
            code, dressed = code or position, options & 1
        script = None
        if code in SPACES:
            text = SPACES[code]
        elif code in SIGNS:
            text, kind = SIGNS[code], NUMBER if code >= 0xED10 else kind
        elif 0xE000 <= code < 0xF900 or 0xD800 <= code < 0xE000 or code < 32 or code >= 0xFFFE:
            start = code & 0xFF80
            place = code - start
            text = ""
            if start in SCRIPTS and place < len(LETTERS):
                text, script = LETTERS[place], SCRIPTS[start]
            elif start == 0xF080 and 64 <= place < 74:
                text, script = str(place - 64), "double-struck"
            elif code:
                text = "\ufffd"
        else:
            text = chr(code)
        if kind == TEXT and text in BRACKETS:
            kind = NUMBER
        found = Sign(text, kind, script)
        if dressed:
            for count in range(MAX_MARKS + 2):
                tag = self.byte()
                if tag == END:
                    break
                if count > MAX_MARKS:
                    raise Unreadable
                marks = tag >> 4 if self.version == 3 else self.byte()
                if tag & 15 != ACCENT:
                    raise Unreadable
                self.moved(marks)
                found = self.dress(found, self.byte())
        return found

    def dress(self, sign, mark):
        if mark in THROUGH and isinstance(sign, Sign):
            sign.text += THROUGH[mark]
            return sign
        inside = self.joined([sign])
        if mark in AFTER:
            return o("sSup", o("e", *inside), o("sup", *run(AFTER[mark])))
        if mark in ACCENTS:
            return o("acc", o("e", *inside), chr=ACCENTS[mark])
        if mark in UNDER:
            return o("limLow", o("e", *inside), o("lim", *run(UNDER[mark])))
        return sign

    def matrix(self, depth):
        self.at += 1
        across = self.byte()
        self.at += 1
        rows, columns = self.byte(), self.byte()
        self.at += (rows * 2 + 9) // 8 + (columns * 2 + 9) // 8
        cells = self.records(depth + 1)[0]
        columns = max(1, columns)
        place = {1: "left", 3: "right"}.get(across, "center")
        props = o("mPr", o("mcs", o("mc", o("mc", count=str(columns), mcJc=place)[0])))
        return o("m", props, *(o("mr", *(o("e", *(cell or [])) for cell in cells[i:i + columns]))
                               for i in range(0, len(cells), columns)))

    # ---------- templates ----------
    def template(self, depth):
        """A template: an element, or a function that makes one from what stands before it or after it."""
        number, variation = self.byte(), self.byte()
        if self.version == 5 and variation & 128:
            variation = variation & 127 | self.byte() << 7
        self.byte()
        lines, items = self.records(depth + 1)
        signs = [item.text for item in items if isinstance(item, Sign)]
        kind, *rest = (V3 if self.version == 3 else V5).get(number, ("plain",))
        slots = [line or [] for line in lines] + [[]] * 4
        return getattr(self, kind)(slots, signs, variation, number, *rest)

    def plain(self, slots, signs, variation, number):
        return [part for slot in slots for part in slot]

    def fence(self, slots, signs, variation, number, left, right):
        if self.version == 3:
            shown = {1: (True, False), 2: (False, True)}.get(variation, (True, True)) if number < 8 else (True, True)
        elif number == 9:
            shown = True, True
            left, right = "()[]"[variation & 3], "()[]"[variation >> 4 & 3]
        else:
            shown = variation & 1, variation & 2
        if len(signs) == 2:  # an empty sign stands for a bracket left out
            shown = shown[0] and signs[0], shown[1] and signs[1]
        return o("d", o("e", *slots[0]), begChr=left if shown[0] else "", endChr=right if shown[1] else "")

    def root(self, slots, signs, variation, number):
        if variation == 1:
            return o("rad", o("deg", *slots[1]), o("e", *slots[0]))
        return o("rad", o("deg"), o("e", *slots[0]), degHide="1")

    def fraction(self, slots, signs, variation, number, line):
        if self.version == 5:
            line = "bar" if not variation & 2 else "lin" if variation & 4 else "skw"
        return o("f", o("num", *slots[0]), o("den", *slots[1]), type=line)

    def scripts(self, slots, signs, variation, number):
        below, above = slots[:2]
        if self.version == 5 and variation & 1:
            return self.before(slots, signs, variation, number)
        return lambda base: (
            o("sSubSup", o("e", *base), o("sub", *below), o("sup", *above)) if below and above else
            o("sSub", o("e", *base), o("sub", *below)) if below else o("sSup", o("e", *base), o("sup", *above)))

    def before(self, slots, signs, variation, number):
        return Before(slots[0], slots[1])

    def bar(self, slots, signs, variation, number, place):
        found = o("bar", o("e", *slots[0]), pos=place)
        return o("bar", o("e", found), pos=place) if variation & 1 else found

    def arrow(self, slots, signs, variation, number, sign):
        above, below = slots[:2]
        if self.version == 3:
            if variation == 1 and not below:
                above, below = below, above
        else:
            way = variation >> 4 & 3
            sign = ("⇄" if way != 1 else "⇆") if variation & 1 else "⇌" if variation & 2 else {1: "←", 2: "→"}.get(way, "↔")
        found = run(sign)
        if below:
            found = [o("limLow", o("e", *found), o("lim", *below))]
        return o("limUpp", o("e", *found), o("lim", *above)) if above else found

    def large(self, slots, signs, variation, number, sign, limits):
        """Sums, integrals and the like. The sign itself comes last, as a character or, if it is one's own, in a line."""
        body, below, above = slots[:3]
        if limits is None:
            limits = bool(variation & 0x40)
        own = slots[3]
        if self.version == 5 and number == 15 and variation & 3:
            loops = {0: "∫∬∭", 4: "∮∯∰", 8: "∲∯∰", 12: "∳∯∰"}[variation & 12]
            own, signs = [], [loops[(variation & 3) - 1]]
        if own and not (len(own) == 1 and local(own[0]) == "r" and len("".join(own[0].itertext())) == 1):
            if below:
                own = [o("limLow" if limits else "sSub", o("e", *own), o("lim" if limits else "sub", *below))]
            if above:
                own = [o("limUpp" if limits else "sSup", o("e", *own), o("lim" if limits else "sup", *above))]
            return own + body
        sign = "".join(own[0].itertext()) if own else signs[-1] if signs and signs[-1] and signs[-1] != "\ufffd" else sign
        hide = {**({} if below else {"subHide": "1"}), **({} if above else {"supHide": "1"})}
        return o("nary", o("sub", *below), o("sup", *above), o("e", *body), chr=sign or "∑",
                 limLoc="undOvr" if limits else "subSup", **hide)

    def limit(self, slots, signs, variation, number):
        body, below, above = slots[:3]
        if below:
            body = [o("limLow", o("e", *body), o("lim", *below))]
        return o("limUpp", o("e", *body), o("lim", *above)) if above else body

    def brace(self, slots, signs, variation, number, sign, place):
        if self.version == 5:
            sign, place = (sign[0], "top") if variation & 1 else (sign[1], "bot")
        found = o("groupChr", o("e", *slots[0]), chr=sign, pos=place, vertJc="bot" if place == "top" else "top")
        if not slots[1]:
            return found
        return o("limUpp" if place == "top" else "limLow", o("e", found), o("lim", *slots[1]))

    def division(self, slots, signs, variation, number):
        inside = o("bar", o("e", *run(")"), *slots[0]), pos="top")
        return o("limUpp", o("e", inside), o("lim", *slots[1])) if slots[1] else inside

    def dirac(self, slots, signs, variation, number):
        left, right = slots[:2]
        if left and right:
            return o("d", o("e", *left), o("e", *right), begChr="⟨", sepChr="|", endChr="⟩")
        if self.version == 3 and variation == 2 or self.version == 5 and variation & 3 == 2 or right:
            return o("d", o("e", *(right or left)), begChr="|", endChr="⟩")
        return o("d", o("e", *left), begChr="⟨", endChr="|")

    def vector(self, slots, signs, variation, number, place):
        if self.version == 3:
            way = {0: 1, 1: 2}.get(variation, 3)
        else:
            place, way = "bot" if variation & 4 else "top", variation & 3 or 2
        if place == "bot":
            return o("groupChr", o("e", *slots[0]), chr={1: "←", 2: "→"}.get(way, "↔"), pos="bot", vertJc="top")
        return o("acc", o("e", *slots[0]), chr={1: "\u20d6", 2: "\u20d7"}.get(way, "\u20e1"))

    def accent(self, slots, signs, variation, number, sign):
        return o("acc", o("e", *slots[0]), chr=sign)

    # ---------- a line ----------
    def joined(self, items):
        """What stands in a line, as elements: letters of one name and digits of one number together, indexes with what
        they belong to."""
        flat = []
        for item in items:
            last = flat[-1] if flat else None
            if callable(item):
                flat.append(item(self.base(flat)))
            elif isinstance(item, list):
                flat += item
            elif isinstance(item, Sign) and isinstance(last, Sign) and item.kind == last.kind and not item.script and \
                    not last.script and item.text and last.text and (
                        item.kind in (TEXT, FUNCTION) or self.digits(item.text) and self.digits(last.text)):
                last.text += item.text
            elif not isinstance(item, Sign) or item.text:
                flat.append(item)
        found, waiting = [], []
        for item in flat:
            if isinstance(item, Before):
                waiting.append(item)
                continue
            made = item.elements() if isinstance(item, Sign) else [item]
            while waiting:
                made = [waiting.pop().around(made)]
            found += made
        while waiting:
            found.append(waiting.pop().around([]))
        return found

    @staticmethod
    def digits(text):
        return text.replace(".", "").replace(",", "").isdigit() or text in (".", ",")

    def base(self, flat):
        """Take what an index belongs to from the end of a line."""
        if not flat or isinstance(flat[-1], Before):
            return []
        last = flat.pop()
        if not isinstance(last, Sign):
            return [last]
        if last.kind == TEXT and " " in last.text.strip():
            words, _, word = last.text.rpartition(" ")
            flat.append(Sign(words + " ", TEXT))
            last = Sign(word, TEXT)
        if last.text in (")", "]", "}") or not last.text:  # the bracket is a character of its own here
            return last.elements()
        return last.elements()


class Before:
    """Indexes that stand before what they belong to."""

    def __init__(self, below, above):
        self.below, self.above = below, above

    def around(self, base):
        return o("sPre", o("sub", *self.below), o("sup", *self.above), o("e", *base))
