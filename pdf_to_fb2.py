"""PDF to FictionBook 2 (.fb2): the pages become the text of one web page, which html_to_fb2 makes into a book.

A PDF file holds no paragraphs, chapters or notes, only letters at places on a page. This reader works
them out again: letters become words and lines, columns are found, lines become paragraphs, words
divided at line ends are joined, page numbers and repeated page headers are left out, footnotes are
linked to their marks, headings are found from the bookmarks or from the size of the letters, tables
drawn with lines become tables, and drawings, formulas on lines of their own and tables that cannot be
read become pictures. PDFium (the PDF part of the Chrome browser) reads the file itself. All of this runs in
a process of its own, see pdf_process.
"""
import base64
import ctypes
import io
import re
import unicodedata
import zlib
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from pathlib import Path
from statistics import median

from lxml import etree

import fb2_cancel
from html_to_fb2 import EPUB_NS, DocumentError, Pictures
from symbol_fonts import sign
from zip_limits import ElementBudget

MAX_PAGES = 5000
MAX_PAGE_LETTERS = 200_000  # letters on one page: a dense newspaper page has about 20,000
MAX_LETTERS = 20_000_000  # letters in the whole file
MAX_PAGE_OBJECTS = 200_000  # lines, pictures and pieces of text on one page
MAX_PICTURE_SIDE = 2400  # pixels of a drawn picture

LIGATURES = {0xFB00: "ff", 0xFB01: "fi", 0xFB02: "fl", 0xFB03: "ffi", 0xFB04: "ffl", 0xFB05: "st", 0xFB06: "st"}
TEX_CODES = {11: "ff", 12: "fi", 13: "fl", 14: "ffi", 15: "ffl", 16: "ı", 25: "ß", 26: "æ", 27: "œ", 28: "ø", 29: "Æ",
             30: "Œ", 31: "Ø", 123: "–", 124: "—", 92: "“", 34: "”"}  # letters of the older TeX fonts
BOLD_NAME = re.compile(r"bold|black|heavy|-medi\b|medi$|cmbx|sfbx|cmssbx|[-,_]bd\b|demi|semibold", re.I)
ITALIC_NAME = re.compile(r"ital|obli|[-,_]it\b|cmti|cmsl|sfti|sfsl|slant|kursiv", re.I)
MATH_NAME = re.compile(r"cmmi|cmsy|cmex|msam|msbm|eufm|rsfs|cambria ?math|mathematicalpi|mt ?extra|mtmi|mtsy|"
                       r"symbolmt|^symbol|math|stix.*(sym|size)|txsy|txex|rmtmi|lmmi|lmsy|lmex|mtex|esint|wasy", re.I)
SYMBOL_FONT = re.compile(r"^(symbol|wingdings|webdings|zapfdingbats)", re.I)
END = tuple(".!?:;…»”\"")
LABEL = re.compile(r"^(?:\[\d{1,3}\]|\(?\d{1,3}[.)]|\(?[a-zа-я][.)]|[•·▪◦●○■□➢✓–])$", re.I)
NOTE_START = re.compile(r"^[\[(]?(\d{1,3}|[*∗†‡§¶]{1,3})[\])]?[.]?")
EQUATION_NUMBER = re.compile(r"^\(\d{1,3}(?:\.\d{1,3})*[a-z]?['′]?\)[.,]?$")
PREFIX = re.compile(r"^(светло|темно|тёмно|бледно|ярко|северо|юго|вице|экс|штабс|обер|унтер|кое)$")
KEEP_HYPHEN = re.compile(r"(?:^(?:кое|по|во|в|из|non|self|multi|semi|demi|celui|celle|ceux|quelques?|peut|au|là|ci)$)", re.I)
HYPHEN_TAIL = re.compile(r"^(?:то|либо|нибудь|таки|ка|де|ci|là|même|mêmes|je|tu|il|elle|ils|elles|on|nous|vous|le|la|les|lui|"
                         r"leur|moi|toi|ce|t|y|en|dire)\b", re.I)
LEADERS = re.compile(r"(?:\.\s?){4,}\s*(?:\d+|\b[ivxlc]+)\s*$|(?:\.\s?){8,}$")  # . . . . . 12, as in a printed table of contents
CONTENTS = re.compile(r"^(contents|table of contents|содержание|оглавление|table des matières|sommaire|inhaltsverzeichnis|inhalt)$", re.I)


class Word:
    __slots__ = ("text", "x0", "x1", "y", "size", "bold", "italic", "math", "space", "link", "raised", "picture", "box")

    def __init__(self, text, x0, x1, y, size, bold, italic, math, space):
        self.text, self.x0, self.x1, self.y, self.size = text, x0, x1, y, size
        self.bold, self.italic, self.math, self.space = bold, italic, math, space
        self.link = None
        self.raised = ""
        self.box = None  # the whole place of that picture on the page
        self.picture = None  # a sign or formula inside a line that is kept as a picture


class Line:
    __slots__ = ("words", "x0", "x1", "y", "size", "column", "page", "left", "right", "text", "pitch", "note", "key", "top_gap", "mono")
    kind = "line"

    def __init__(self, words, page):
        self.words = words
        self.page = page
        self.note = None
        self.settle()

    def settle(self):
        words = self.words
        self.x0 = min(w.x0 for w in words)
        self.x1 = max(w.x1 for w in words)
        by_size = Counter()
        for w in words:
            by_size[round(w.size * 2) / 2] += len(w.text)
        self.size = by_size.most_common(1)[0][0]
        main = [w for w in words if abs(w.size - self.size) < 0.6] or words
        self.y = median([w.y for w in main])
        self.text = line_text(words)

    @property
    def top(self):
        return self.y + 0.75 * self.size

    @property
    def bottom(self):
        return self.y - 0.25 * self.size

    def share(self, name):
        total = sum(len(w.text) for w in self.words) or 1
        return sum(len(w.text) for w in self.words if getattr(w, name)) / total


class Area:
    """A table or a picture on a page."""
    __slots__ = ("kind", "x0", "x1", "bottom", "top", "page", "data", "column", "left", "right", "rows", "number")

    def __init__(self, kind, box, page, data=None):
        self.kind = kind
        self.x0, self.bottom, self.x1, self.top = box
        self.page, self.data = page, data
        self.number = ""

    @property
    def y(self):
        return (self.top + self.bottom) / 2


def line_text(words):
    out = []
    for n, w in enumerate(words):
        if n and gap_between(words[n - 1], w):
            out.append(" ")
        out.append(w.text)
    return "".join(out)


DOTS = re.compile(r"(?<![.\s])\s?\.\s\.\s\.(?!\s?\.)")  # an ellipsis set as three dots with spaces


ACCENTS = {"´": "\u0301", "`": "\u0300", "¨": "\u0308", "ˆ": "\u0302", "˜": "\u0303", "¸": "\u0327", "˘": "\u0306", "ˇ": "\u030c",
           "˚": "\u030a", "˝": "\u030b", "¯": "\u0304", "˙": "\u0307"}
ACCENT = re.compile("([" + "".join(ACCENTS) + r"])([^\W\d_])")


def accents(text):
    """Letters whose accents are printed separately before them, as older TeX files do, become one letter each."""
    if not ACCENT.search(text):
        return text

    def one(m):
        letter = {"ı": "i", "ȷ": "j"}.get(m.group(2), m.group(2))
        whole = unicodedata.normalize("NFC", letter + ACCENTS[m.group(1)])
        return whole if len(whole) == 1 else m.group()
    return ACCENT.sub(one, text)


def gap_between(a, b):
    """True if there is a space between two neighbouring words of a line."""
    if a.space is True:
        return True
    return b.x0 - a.x1 > (a.space or 0.16) * min(max(a.size, b.size), 1.4 * min(a.size, b.size))


def union(a, b):
    return min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])


def touch(a, b, room=0):
    return a[0] - room <= b[2] and b[0] - room <= a[2] and a[1] - room <= b[3] and b[1] - room <= a[3]


def clusters(boxes, room):
    """Boxes that touch each other, joined: [(box, members)]. Sweeps from left to right."""
    order = sorted(range(len(boxes)), key=lambda n: boxes[n][0])
    parent = list(range(len(boxes)))

    def find(n):
        while parent[n] != n:
            parent[n] = parent[parent[n]]
            n = parent[n]
        return n
    active, most = [], 400 if len(boxes) < 20000 else 100
    for count, n in enumerate(order):
        if count % 1000 == 0:
            fb2_cancel.check()
        box = boxes[n]
        active = [m for m in active if boxes[m][2] + room >= box[0]]
        if len(active) > most:  # a dense drawing: compare with one box for each group instead
            groups = {}
            for m in active:
                r = find(m)
                groups[r] = m if r not in groups or boxes[m][2] > boxes[groups[r]][2] else groups[r]
            active = active[-most // 2:] + list(groups.values())[:most // 2]
        for m in active:
            if touch(boxes[m], box, room):
                parent[find(m)] = find(n)
        active.append(n)
    out = {}
    for n, box in enumerate(boxes):
        r = find(n)
        if r in out:
            out[r] = (union(out[r][0], box), out[r][1] + [n])
        else:
            out[r] = (box, [n])
    return list(out.values())


def prose(words):
    """True for lines of a text in one or more columns, unlike the short entries of a table."""
    rows = PdfReader.pieces(words)
    long = sum(1 for p in rows if sum(len(w.text) for w in p) > 26)
    levels = len({round(p[0].y) for p in rows})
    if sum(1 for p in rows if sum(len(w.text) for w in p) > 38) >= 5:
        return True
    return levels >= 6 and long > 0.5 * len(rows) and long / levels > 0.6


class Locked(DocumentError):
    """The file needs a password, or another one."""


# What a page needs to show its text, as the objects of the file name each other.
NEEDED = re.compile(rb"/(?:Contents|Kids|Pages|ToUnicode|FontFile[23]?|DescendantFonts|FontDescriptor|Font)\s*"
                    rb"(\[[\d\sR]*\]|\d+\s+\d+\s+R|<<[^<>]*>>)")
NAMED = re.compile(rb"\b(\d{1,8})\s+\d+\s+R\b")
OBJECT = re.compile(rb"(?<![\d.])(\d{1,8})\s+\d{1,5}\s+obj\b")
MAX_UNPACKED = 512 * 1024 ** 2  # bytes unpacked in looking for damage


def damaged(data):
    """True if the PDF file data has lost something: its end, a part that others name, or some bytes of a packed part.
    PDFium says nothing then and leaves the text out. The parts of a file with a password cannot be looked at."""
    if b"%%EOF" not in data[-2048:]:
        return True
    if b"/Encrypt" in data:
        return False
    there, needed = set(), set()
    at, left = 0, MAX_UNPACKED

    def look(part):
        there.update(map(int, OBJECT.findall(part)))
        for names in NEEDED.findall(part):
            needed.update(map(int, NAMED.findall(names)))
    for start in re.finditer(rb"\bstream\r?\n", data):
        if start.start() < at:
            continue  # inside the part before
        fb2_cancel.check()
        look(data[at:start.start()])
        head = data[max(at, start.start() - 2000):start.start()]
        head = head[max(head.rfind(b" obj"), 0):]
        end = data.find(b"endstream", start.end())
        if end < 0:
            return True
        at = end + 9
        if b"FlateDecode" not in head or re.search(rb"/Image\b|ASCIIHex|LZW|RunLength|Crypt", head) or left <= 0:
            continue
        packed = data[start.end():end]
        listed = b"/ObjStm" in head  # a part that holds other parts
        found = []
        try:
            if b"ASCII85" in head:
                packed = base64.a85decode(packed.strip().removesuffix(b"~>"))
            unpack = zlib.decompressobj()
            while packed and left > 0 and not unpack.eof:
                piece = unpack.decompress(packed, 1 << 20)
                packed = unpack.unconsumed_tail
                left -= len(piece)
                if listed:
                    found.append(piece)
            if left > 0 and (not unpack.eof or len(unpack.unused_data) > 100):
                return True
        except (ValueError, zlib.error):
            return True
        if listed:
            part = b"".join(found)
            first = re.search(rb"/First\s+(\d{1,9})", head)
            first = int(first.group(1)) if first else 0
            there.update(map(int, re.findall(rb"\d{1,9}", part[:first])[::2]))
            look(part[first:])
    look(data[at:])
    return left > 0 and not needed <= there


class PdfReader:
    def __init__(self, src, data, password=None):
        import pypdfium2
        import pypdfium2.raw as raw
        self.pdfium, self.raw = pypdfium2, raw
        self.src = src
        try:
            self.doc = pypdfium2.PdfDocument(data, password=password)
        except pypdfium2.PdfiumError as exc:
            if "password" in str(exc).lower():
                raise Locked(f"{src} is protected with a password, so it cannot be converted." if password is None else
                             f"{src} is protected with a password, and the password given is not right.") from exc
            raise DocumentError(f"{src} is not a valid PDF file or is damaged.") from exc
        if len(self.doc) > MAX_PAGES:
            raise DocumentError(f"{src} has {len(self.doc)} pages, more than can be converted ({MAX_PAGES}).")
        self.locked = not raw.FPDF_GetDocPermissions(self.doc) & 0x10  # the file asks not to copy its text
        self.damaged = damaged(data)
        self.pictures = Pictures()
        self.fonts = {}
        self.pages = []  # for each page: (width, height, items)
        self.letters = 0
        self.unknown = 0  # letters without a known meaning
        self.sideways = 0
        self.scans = 0  # pages that are only a picture
        self.hidden = 0  # pages with invisible text laid over a scan
        self.unread = []  # pages kept as pictures because their letters have no meaning
        self.table_pictures = self.formula_pictures = 0
        self.notes_messages = []
        self.gutters = Counter()

    # ---------- reading a page ----------
    def font(self, textpage, n):
        raw = self.raw
        flags = ctypes.c_int()
        size = raw.FPDFText_GetFontInfo(textpage, n, None, 0, flags)
        name = ""
        if 0 < size < 1000:
            buf = ctypes.create_string_buffer(size)
            raw.FPDFText_GetFontInfo(textpage, n, buf, size, flags)
            name = buf.value.decode("utf-8", "replace")
        weight = raw.FPDFText_GetFontWeight(textpage, n)
        key = (name, flags.value, weight)
        if key not in self.fonts:
            plain = name.split("+", 1)[-1]
            told = 650 <= weight < 1000 and not re.match(r"(cm|sf|lm|ec|eu|ms|tex)[a-z]*\d*", plain, re.I)
            self.fonts[key] = SimpleFont(plain, bool(BOLD_NAME.search(plain)) or told,
                                         bool(ITALIC_NAME.search(plain) or flags.value & 64),
                                         bool(MATH_NAME.search(plain)), bool(SYMBOL_FONT.match(plain)))
        return self.fonts[key]

    def read_words(self, page, textpage, turn):
        """The words of a page: letters next to each other on one line, in the order of the file."""
        raw = self.raw
        count = raw.FPDFText_CountChars(textpage)
        if count > MAX_PAGE_LETTERS:
            raise DocumentError(f"{self.src} has a page with {count} letters, too many to convert.")
        self.letters += max(count, 0)
        if self.letters > MAX_LETTERS:
            raise DocumentError(f"{self.src} has too much text to convert.")
        box = raw.FS_RECTF()
        ox, oy = ctypes.c_double(), ctypes.c_double()
        matrix = raw.FS_MATRIX()
        objects, drawn_fonts, heights = {}, {}, defaultdict(float)
        runs, run = [], []
        last = None
        seen = {}
        bad = 0
        unicode_of, origin, loose = raw.FPDFText_GetUnicode, raw.FPDFText_GetCharOrigin, raw.FPDFText_GetLooseCharBox
        generated, object_of = raw.FPDFText_IsGenerated, raw.FPDFText_GetTextObject
        for n in range(count):
            if n % 5000 == 0:
                fb2_cancel.check()
            if generated(textpage, n):
                continue
            obj = object_of(textpage, n)
            key = ctypes.cast(obj, ctypes.c_void_p).value if obj else None
            known = objects.get(key) if key else None
            if known is None:
                raw.FPDFText_GetMatrix(textpage, n, matrix)
                scale = (matrix.c ** 2 + matrix.d ** 2) ** 0.5 or 1
                size = raw.FPDFText_GetFontSize(textpage, n) * scale
                angle = (round(raw.FPDFText_GetCharAngle(textpage, n) * 57.29578) + turn) % 360
                hidden = bool(obj) and raw.FPDFTextObj_GetTextRenderMode(obj) == 3
                font = self.font(textpage, n)
                if abs(size) < 2 and obj:  # a font of drawn letters, whose size is known only from the letters
                    font = drawn_fonts.setdefault(ctypes.cast(raw.FPDFTextObj_GetFont(obj), ctypes.c_void_p).value,
                                                  SimpleFont(font.name, font.bold, font.italic, font.math, font.symbol))
                known = (font, abs(size), 3 < angle < 357, hidden)
                if key:
                    objects[key] = known
            font, size, sideways, hidden = known
            code = unicode_of(textpage, n)
            if code > 32 and code != 160:  # a sign without meaning may be reported as a space
                self.seen_objects.add(key)
            if not origin(textpage, n, ox, oy) or not loose(textpage, n, box):
                continue
            if sideways:
                self.sideways += code > 32
                continue
            x, y = ox.value, oy.value
            x0, x1 = min(box.left, box.right), max(box.left, box.right)
            if turn:
                x, y, x0, x1 = self.turned(turn, x, y, box)
            if code in (0x02, 0xAD, 0x2010):
                char = "-"
            elif code in LIGATURES:
                char = LIGATURES[code]
            elif font.symbol and 0xF000 <= code <= 0xF0FF:
                char = sign(re.sub(r"(MT|-Regular|,.*)$", "", font.name), code) or chr(code)
            else:
                char = chr(code) if 0 < code < 0x110000 and not 0xD800 <= code < 0xE000 else ""
            odd = raw.FPDFText_HasUnicodeMapError(textpage, n) == 1
            if odd and code in TEX_CODES and (not font.name or font.name.lower().startswith(("cm", "sf", "ec"))):
                char = TEX_CODES[code]
                bad += not font.name
            elif not char or code < 32 and (odd or code not in (2, 9, 10, 13)) or code == 0xFFFD or \
                    0xE000 <= code <= 0xF8FF and char == chr(code):
                if not font.math:
                    bad += 1
                char = "\ufffd"
            elif odd and not font.name and code > 32:
                bad += 1  # drawn letters without a name or a table of their meaning: often wrong
            if hidden:
                self.page_hidden += 1
            place = (char, round(x * 2), round(y * 2))
            if char.strip() and n - seen.get(place, n) > 3:
                continue  # a letter printed twice at one place to look bold ("ff" of a ligature stands there too)
            seen[place] = n
            if size < 2:
                heights[id(font)] = max(heights[id(font)], abs(box.top - box.bottom))
                size = 9
            if last is None or abs(y - last[1]) > 0.08 * size or abs(size - last[2]) > 0.3 or font is not last[3] or \
                    not -0.6 * size < x0 - last[0] < 3 * size:
                run = []
                runs.append((run, font, size))
            run.append((char, x0, x1, y))
            last = (x1, y, size, font)
        runs = [(run, font, heights[id(font)] / 0.93 if heights.get(id(font)) else size) for run, font, size in runs]
        letters = [c for run, _, _ in runs for c in run if c[0].isalpha()]
        if len(letters) > 40 and sum(1 for c in letters if "\xc0" <= c[0] <= "\xff") > 0.6 * len(letters):
            # Russian letters under the numbers of Windows-1251, which the file does not tell.
            for run, _, _ in runs:
                run[:] = [(c[0].encode("latin-1").decode("cp1251", "replace"), *c[1:]) if "\xa0" <= c[0] <= "\xff" else c
                          for c in run]
            bad = sum(1 for run, _, _ in runs for c in run if c[0] == "\ufffd")
        self.unknown += bad
        self.page_bad = bad
        self.page_letters = sum(1 for run, _, _ in runs for c in run if c[0].strip())
        words = []
        for run, font, size in runs:
            words += self.split_run(run, font, size)
        return words

    def turned(self, turn, x, y, box):
        """Coordinates of a page that is shown turned."""
        w, h = self.raw_size
        corners = [(box.left, box.bottom), (box.right, box.top)]

        def go(px, py):
            if turn == 90:
                return py, w - px
            if turn == 180:
                return w - px, h - py
            return h - py, px
        points = [go(*c) for c in corners]
        nx, ny = go(x, y)
        return nx, ny, min(p[0] for p in points), max(p[0] for p in points)

    @staticmethod
    def split_run(run, font, size):
        gaps = [b[1] - a[2] for a, b in zip(run, run[1:]) if a[0].strip() and b[0].strip()]
        spread = 0
        if len(gaps) >= 4:
            spread = max(0, sorted(gaps)[len(gaps) // 4])  # letters set apart: the usual gap is no space
        limit = 0.16 * size + spread * 1.3
        wide = [g for g in gaps if g > limit]
        if wide:
            limit = min(limit, max(0.09 * size + spread * 1.3, 0.5 * median(wide)))
        narrow = limit / size * 0.98 if limit < 0.16 * size else False
        out, letters = [], []

        def close(space):
            if letters:
                word = Word(accents("".join(c[0] for c in letters)), letters[0][1], max(c[2] for c in letters), letters[0][3],
                            size, font.bold, font.italic, font.math, space)
                out.append(word)
                letters.clear()
            elif out and space is True:
                out[-1].space = True
        for char in run:
            if not char[0].strip():
                close(True)
                continue
            if letters and char[1] - letters[-1][2] > limit:
                close(narrow)  # what stands in the gap can be a letter of another font
            letters.append(char)
        close(False)
        return out

    def read_objects(self, page):
        """(horizontal lines, upright lines, drawings, pictures) of a page, as boxes."""
        raw = self.raw
        across, down, drawn, images = [], [], [], []
        left = [MAX_PAGE_OBJECTS]
        a, b, c, d = (ctypes.c_float() for _ in range(4))
        m = raw.FS_MATRIX()

        def walk(count, get, holder, matrices, depth):
            for n in range(count):
                left[0] -= 1
                if left[0] < 0:
                    return
                if n % 2000 == 0:
                    fb2_cancel.check()
                obj = get(holder, n)
                kind = raw.FPDFPageObj_GetType(obj)
                silent = kind == raw.FPDF_PAGEOBJ_TEXT  # letters that PDFium cannot tell are not in its text
                if silent and ctypes.cast(obj, ctypes.c_void_p).value in self.seen_objects:
                    continue
                if kind == raw.FPDF_PAGEOBJ_FORM:
                    if depth < 6 and raw.FPDFPageObj_GetMatrix(obj, m):
                        walk(raw.FPDFFormObj_CountObjects(obj), raw.FPDFFormObj_GetObject, obj,
                             [(m.a, m.b, m.c, m.d, m.e, m.f)] + matrices, depth + 1)
                    continue
                if not raw.FPDFPageObj_GetBounds(obj, a, b, c, d):
                    continue
                box = (a.value, b.value, c.value, d.value)
                for ma, mb, mc, md, me, mf in matrices:
                    xs = [ma * x + mc * y + me for x in (box[0], box[2]) for y in (box[1], box[3])]
                    ys = [mb * x + md * y + mf for x in (box[0], box[2]) for y in (box[1], box[3])]
                    box = min(xs), min(ys), max(xs), max(ys)
                if self.turn:
                    w, h = self.raw_size
                    x0, y0, x1, y1 = box
                    box = {90: (y0, w - x1, y1, w - x0), 180: (w - x1, h - y1, w - x0, h - y0),
                           270: (h - y1, x0, h - y0, x1)}[self.turn]
                box = max(box[0], 0), max(box[1], 0), min(box[2], self.width), min(box[3], self.height)
                w, h = box[2] - box[0], box[3] - box[1]
                if silent:
                    if w > 0.7 and h > 0.3 and raw.FPDFTextObj_GetTextRenderMode(obj) != 3:
                        self.silent.append(box)
                    continue
                if w < 0 or h < 0 or w * h > 0.8 * self.width * self.height and kind != raw.FPDF_PAGEOBJ_IMAGE:
                    continue
                if kind == raw.FPDF_PAGEOBJ_IMAGE:
                    if w > 6 and h > 6:
                        images.append((box, obj))
                    elif h < 2 < w:
                        across.append(box)
                    continue
                fill, stroke = ctypes.c_int(), ctypes.c_int()
                if kind == raw.FPDF_PAGEOBJ_PATH:
                    raw.FPDFPath_GetDrawMode(obj, fill, stroke)
                    if not fill.value and not stroke.value:
                        continue
                    if not stroke.value and h > 2 and w > 2:
                        r, g, bl, al = (ctypes.c_uint() for _ in range(4))
                        raw.FPDFPageObj_GetFillColor(obj, r, g, bl, al)
                        if min(r.value, g.value, bl.value) > 250 or al.value == 0:
                            continue  # white on white
                if h < 2.5 and w > 6:
                    across.append(box)
                elif w < 2.5 and h > 6:
                    down.append(box)
                else:
                    segments = raw.FPDFPath_CountSegments(obj) if kind == raw.FPDF_PAGEOBJ_PATH else 50
                    if segments in (4, 5) and stroke.value and not fill.value and w > 8 and h > 8:
                        x0, y0, x1, y1 = box
                        across.extend([(x0, y0, x1, y0 + .5), (x0, y1 - .5, x1, y1)])
                        down.extend([(x0, y0, x0 + .5, y1), (x1 - .5, y0, x1, y1)])
                    else:
                        drawn.append((box, segments))
        walk(raw.FPDFPage_CountObjects(page), raw.FPDFPage_GetObject, page, [], 0)
        return across, down, drawn, images

    # ---------- pictures ----------
    def render(self, page, box, scale=None):
        """The part of the page inside box as a picture of the book; its name or None."""
        room = 1.5
        x0, y0, x1, y1 = max(0, box[0] - room), max(0, box[1] - room), min(self.width, box[2] + room), \
            min(self.height, box[3] + room)
        if x1 - x0 < 2 or y1 - y0 < 2:
            return None
        scale = min(scale or 3, MAX_PICTURE_SIDE / max(x1 - x0, y1 - y0))
        bitmap = page.render(scale=scale, crop=(x0, y0, self.width - x1, self.height - y1), may_draw_forms=False)
        image = bitmap.to_pil().convert("RGB")
        out = io.BytesIO()
        colors = image.getcolors(4096)
        if colors is None:
            image.save(out, "JPEG", quality=88, dpi=(72 * scale, 72 * scale))
        else:
            if max(abs(c[0] - c[1]) + abs(c[1] - c[2]) for _, c in colors) < 8:
                image = image.convert("L")
            image.save(out, "PNG", dpi=(72 * scale, 72 * scale))
        return self.pictures.add(out.getvalue(), "picture")

    def image(self, page, box, obj):
        """The picture of an image object: its own JPEG file where that is all there is to it."""
        raw = self.raw
        if raw.FPDFImageObj_GetImageFilterCount(obj) == 1 and not self.turn:
            buf = ctypes.create_string_buffer(40)
            raw.FPDFImageObj_GetImageFilter(obj, 0, buf, 40)
            meta = raw.FPDF_IMAGEOBJ_METADATA()
            m = raw.FS_MATRIX()
            raw.FPDFPageObj_GetMatrix(obj, m)
            if buf.value == b"DCTDecode" and raw.FPDFImageObj_GetImageMetadata(obj, page, meta) and \
                    meta.colorspace in (1, 2, 4, 5, 7) and m.a > 0 and m.d > 0 and abs(m.b) + abs(m.c) < .01 and \
                    not raw.FPDFPageObj_HasTransparency(obj):
                size = raw.FPDFImageObj_GetImageDataRaw(obj, None, 0)
                if 0 < size < 64 * 1024 * 1024:
                    data = ctypes.create_string_buffer(size)
                    raw.FPDFImageObj_GetImageDataRaw(obj, data, size)
                    if data.raw[:2] == b"\xff\xd8":
                        return self.pictures.add(data.raw, "picture")
        w, h = ctypes.c_uint(), ctypes.c_uint()
        scale = 3
        if raw.FPDFImageObj_GetImagePixelSize(obj, w, h) and box[2] > box[0]:
            scale = min(max(w.value / (box[2] - box[0]), 1), 6)
        return self.render(page, box, scale)

    # ---------- one page ----------
    def read_page(self, number):
        raw = self.raw
        page = self.doc[number]
        self.turn = page.get_rotation()
        self.width, self.height = page.get_size()
        self.raw_size = (self.height, self.width) if self.turn in (90, 270) else (self.width, self.height)
        # Positions are counted from the corner of the visible part of the page.
        self.page_hidden = 0
        self.seen_objects, self.silent = set(), []
        textpage = page.get_textpage()
        words = self.read_words(page, textpage, self.turn)
        across, down, drawn, images = self.read_objects(page)
        crop = page.get_cropbox()
        if (abs(crop[0]) > 1 or abs(crop[1]) > 1) and not self.turn:
            dx, dy = crop[0], crop[1]
            for w in words:
                w.x0, w.x1, w.y = w.x0 - dx, w.x1 - dx, w.y - dy

            def move(b):
                return b[0] - dx, b[1] - dy, b[2] - dx, b[3] - dy
            across, down = [move(b) for b in across], [move(b) for b in down]
            drawn, images = [(move(b), s) for b, s in drawn], [(move(b), o) for b, o in images]
            self.silent = [move(b) for b in self.silent]
        words = [w for w in words if -2 < w.x1 and w.x0 < self.width + 2 and -2 < w.y < self.height + 2]
        self.page_letters = sum(len(w.text) for w in words)
        self.read_links(page, words)
        area = self.width * self.height
        full = [i for i in images if (i[0][2] - i[0][0]) * (i[0][3] - i[0][1]) > 0.75 * area]
        items = []
        if self.page_letters and self.page_bad > 0.12 * self.page_letters and self.page_letters > 20:
            self.unread.append(number + 1)
            name = self.render(page, (0, 0, self.width, self.height), 2)
            if name:
                items.append(Area("picture", (0, 0, self.width, self.height), number, name))
            return self.finish_page(page, textpage, items, [])
        if full and self.page_letters < 30:
            self.scans += 1
        if full and self.page_hidden > 0.5 * max(1, self.page_letters):
            self.hidden += 1
            images = []
        elif full and self.page_letters > 200:
            images = [i for i in images if i not in full]  # a background under the text
        words = self.keep_silent(page, words)
        words = self.fractions(page, words, across)
        rules = self.join_rules(across)
        tables = self.find_tables(page, words, rules, down, number)
        areas = list(tables)
        areas += self.find_pictures(page, words, across, down, drawn, images, areas, number)
        words = [w for w in words if not any(inside(w, a) for a in areas)]
        items = self.layout(page, words, areas, number)
        return self.finish_page(page, textpage, items, rules)

    def keep_silent(self, page, words):
        """Signs that have no meaning in the file, as formulas made in Word often have, become small pictures
        in the line where they stand."""
        if not self.silent or len(self.silent) > 5000:
            self.unknown += len(self.silent)
            return words
        out, gone = [], set()
        usual = median([w.size for w in words]) if words else 10
        wide = [(b[0] - 5, b[1] - 1.5, b[2] + 5, b[3] + 1.5) for b in self.silent]
        parts = [(b[0] + 5, b[1] + 1.5, b[2] - 5, b[3] - 1.5) for b, _ in clusters(wide, 0)]
        for _ in range(3):  # parts beside each other without a word between them are one formula
            parts.sort()
            joined = []
            for b in parts:
                for k, a in enumerate(joined):
                    shared = min(a[3], b[3]) - max(a[1], b[1])
                    if shared > 0.4 * min(a[3] - a[1], b[3] - b[1]) and b[0] - a[2] < 22 and a[0] - b[2] < 22 and not any(
                            a[2] - 1 < (w.x0 + w.x1) / 2 < b[0] + 1 and max(a[1], b[1]) - 2 < w.y + 2 < min(a[3], b[3]) + 2
                            and len(w.text) > 1 for w in words):
                        joined[k] = union(a, b)
                        break
                else:
                    joined.append(b)
            parts = joined
        for box in parts:
            if box[2] - box[0] > 0.9 * self.width and box[3] - box[1] > 0.5 * self.height:
                continue
            for _ in range(2):
                for w in words:
                    if id(w) not in gone and box[0] - 2 <= (w.x0 + w.x1) / 2 <= box[2] + 2 and \
                            box[1] - 1 <= w.y + 0.3 * w.size <= box[3] + 1 and \
                            (len(w.text) < 4 or w.math or w.x0 > box[0] - 1 and w.x1 < box[2] + 1):
                        gone.add(id(w))
                        box = union(box, (w.x0, w.y - 0.2 * w.size, w.x1, w.y + 0.75 * w.size))
            name = self.render(page, box, 4)
            if not name:
                self.unknown += 1
                continue
            near = [w for w in words if id(w) not in gone and box[1] - 2 <= w.y <= box[3] and
                    (abs(w.x0 - box[2]) < 40 or abs(box[0] - w.x1) < 40)]
            level = min(near, key=lambda w: abs(w.y - (box[1] + 0.25 * usual))) if near else None
            word = Word("\ufffc", box[0], box[2], level.y if level else box[1] + 0.25 * usual, level.size if level else usual,
                        False, False, False, True)
            word.picture, word.box = name, box
            self.formula_pictures += 1
            out.append(word)
        return [w for w in words if id(w) not in gone] + out

    def fractions(self, page, words, across):
        """Fractions and roots inside a line, found by their bars, become small pictures in that line."""
        bars = [b for b in across if 2 < b[2] - b[0] < 0.25 * self.width]
        if not bars or len(bars) > 3000 or not any(w.math for w in words):
            return words
        rows = sorted(words, key=lambda w: w.y)
        heights = [w.y for w in rows]
        found, roots = [], set()
        for x0, y0, x1, y1 in bars:
            y = (y0 + y1) / 2
            near = rows[bisect_left(heights, y - 16):bisect_right(heights, y + 12)]
            over = [w for w in near if w.x0 < x1 - 0.5 and w.x1 > x0 + 0.5]
            root = [w for w in near if "√" in w.text and abs(w.x1 - x0) < 2.5 and -4 < w.y - y < 14]
            over = [w for w in over if w not in root]
            above = [w for w in over if 0 <= w.y - y < 0.75 * w.size]
            below = [w for w in over if 0 < y - w.y < 1.15 * w.size and w not in above]
            if root and any(w.x0 < x0 - 2.5 or w.x1 > x1 + 2.5 or not w.math for w in above):
                above = []  # the line above
            if not all(w.x0 > x0 - 2.5 and w.x1 < x1 + 2.5 for w in above + below):
                continue
            if not below or not (above or root) or sum(len(w.text) for w in above + below) > 40:
                continue
            if not any(w.math for w in above + below + root) and not all(re.match(r"^[\d.,+−-]+$", w.text) for w in above + below):
                continue
            parts = above + below + root
            box = (min([x0] + [w.x0 for w in parts]), min(w.y - 0.25 * w.size for w in below),
                   max([x1] + [w.x1 for w in parts]), max([y + 1] + [w.y + 0.75 * w.size for w in above]))
            found.append(box)
            roots.update(map(id, root))
        gone, out = set(), []
        for box, _ in clusters(found, 0.5):
            inner = [w for w in words if id(w) not in gone and box[0] - 1 <= (w.x0 + w.x1) / 2 <= box[2] + 1 and
                     box[1] - 1 <= w.y + (0 if id(w) in roots else 0.25 * w.size) <= box[3] + 1]
            name = self.render(page, box, 4)
            if not inner or not name:
                continue
            gone.update(map(id, inner))
            near = [w for w in words if id(w) not in gone and box[1] - 1 <= w.y <= box[3] and
                    (abs(w.x0 - box[2]) < 60 or abs(box[0] - w.x1) < 60)]
            size = max([w.size for w in near] or [w.size for w in inner])
            near = [w for w in near if w.size > 0.95 * size]
            level = min(near, key=lambda w: min(abs(w.x0 - box[2]), abs(box[0] - w.x1))).y if near else (box[1] + box[3]) / 2 - 0.25 * size
            word = Word("\ufffc", box[0], box[2], level, size, False, False, True, False)
            word.picture, word.box = name, box
            self.formula_pictures += 1
            out.append(word)
        return [w for w in words if id(w) not in gone] + out

    def finish_page(self, page, textpage, items, rules):
        self.pages.append(SimplePage(self.width, self.height, items, rules))
        textpage.close()
        page.close()

    def read_links(self, page, words):
        raw = self.raw
        pos, link = ctypes.c_int(0), raw.FPDF_LINK()
        rect = raw.FS_RECTF()
        found = []
        while raw.FPDFLink_Enumerate(page, pos, link) and len(found) < 5000:
            action = raw.FPDFLink_GetAction(link)
            if not action or raw.FPDFAction_GetType(action) != raw.PDFACTION_URI:
                continue
            size = raw.FPDFAction_GetURIPath(self.doc, action, None, 0)
            if not 1 < size < 4000 or not raw.FPDFLink_GetAnnotRect(link, rect):
                continue
            buf = ctypes.create_string_buffer(size)
            raw.FPDFAction_GetURIPath(self.doc, action, buf, size)
            address = buf.value.decode("utf-8", "replace")
            if re.match(r"^(https?|ftp|mailto):", address, re.I):
                found.append((rect.left, min(rect.bottom, rect.top), rect.right, max(rect.bottom, rect.top), address))
        for x0, y0, x1, y1, address in found:
            for w in words:
                if y0 - 2 <= w.y + 0.2 * w.size <= y1 + 1 and x0 - 1 <= (w.x0 + w.x1) / 2 <= x1 + 1:
                    w.link = address

    @staticmethod
    def join_rules(across):
        """Horizontal lines, with the pieces of one line joined: [(x0, y, x1)]."""
        out = []
        for x0, y0, x1, y1 in sorted(across, key=lambda b: (round((b[1] + b[3]) / 4), b[0])):
            y = (y0 + y1) / 2
            if out and abs(out[-1][1] - y) < 1.5 and x0 <= out[-1][2] + 3:
                out[-1][2] = max(out[-1][2], x1)
            else:
                out.append([x0, y, x1])
        return [tuple(r) for r in out if r[2] - r[0] > 20]

    # ---------- tables ----------
    def find_tables(self, page, words, rules, down, number):
        out = []
        rest = sorted((r for r in rules if r[2] - r[0] > 8), key=lambda r: -r[1])
        if len(rest) > 2000:  # a drawing, not a table
            return []
        groups = []
        for rule in rest:
            for group in groups:
                last = group[-1]
                if abs(last[0] - rule[0]) < 6 and abs(last[2] - rule[2]) < 6 and rule[2] - rule[0] > 60:
                    group.append(rule)
                    break
            else:
                groups.append([rule])
        for group in groups:
            if len(group) < 2:
                continue
            for part in self.table_parts(group, words):
                x0, x1 = min(r[0] for r in part), max(r[2] for r in part)
                top, bottom = part[0][1], part[-1][1]
                box = (x0, bottom, x1, top)
                if any(touch(box, (t.x0, t.bottom, t.x1, t.top)) for t in out) or top - bottom < 12:
                    continue
                inner = [w for w in words if x0 - 3 <= (w.x0 + w.x1) / 2 <= x1 + 3 and bottom < w.y + 0.2 * w.size < top]
                table = self.table(page, inner, part, down, box, number)
                if table:
                    out.append(table)
        return out

    @staticmethod
    def table_parts(group, words):
        """A set of equally wide lines divided where a caption or body text stands between two tables."""
        parts, part = [], [group[0]]
        for a, b in zip(group, group[1:]):
            between = [w for w in words if b[1] < w.y < a[1] and a[0] - 3 <= w.x0 <= a[2]]
            rows = Counter(round(w.y) for w in between)
            text = " ".join(w.text for w in sorted(between, key=lambda w: (-round(w.y), w.x0))[:3])
            dense = 0
            for y in list(rows)[:200]:
                row = sorted((w for w in between if abs(w.y - y) < 2), key=lambda w: w.x0)
                if row and row[-1].x1 - row[0].x0 > 0.85 * (a[2] - a[0]) and \
                        max([q.x0 - p.x1 for p, q in zip(row, row[1:])] or [0]) < 1.0 * row[0].size:
                    dense += 1
            if prose(between) or (rows and dense > 0.5 * len(rows)) or re.match(r"^(table|таблица|табл|tableau|tabelle)\b", text, re.I) or not between and \
                    a[1] - b[1] > 40:
                parts.append(part)
                part = [b]
            else:
                part.append(b)
        parts.append(part)
        return [p for p in parts if len(p) >= 2]

    def table(self, page, words, rules, down, box, number):
        if len(words) < 4 or len(words) > 5000:
            return None
        x0, bottom, x1, top = box
        rows = []
        for w in sorted(words, key=lambda w: -w.y):  # lines of the table
            if rows and rows[-1][0].y - w.y < 0.45 * max(w.size, rows[-1][0].size):
                rows[-1].append(w)
            else:
                rows.append([w])
        lines = []
        for row in rows:
            row.sort(key=lambda w: w.x0)
            pieces = [[row[0]]]
            for w in row[1:]:
                if w.x0 - pieces[-1][-1].x1 > 0.75 * w.size:
                    pieces.append([w])
                else:
                    pieces[-1].append(w)
            lines.append(pieces)
        uprights = sorted({round(d[0]) for d in down if x0 - 3 <= d[0] <= x1 + 3 and d[1] < top and d[3] > bottom and
                           d[3] - d[1] > 6})
        total = sum(d[3] - d[1] for d in down if x0 - 3 <= d[0] <= x1 + 3 and d[1] >= bottom - 3 and d[3] <= top + 3)
        edges = []
        for u in uprights:
            if not edges or u - edges[-1] > 5:
                edges.append(u)
        inner = [e for e in edges if x0 + 5 < e < x1 - 5]
        if inner and total > 0.5 * (top - bottom):
            cuts = inner
        else:
            most = Counter(len(p) for p in lines if len(p) > 1).most_common()
            if not most:
                return None
            cuts = self.white_strips(lines, x0, x1)
        if not cuts:
            return None
        limits = [x0 - 5] + cuts + [x1 + 5]
        length = sum(len(w.text) for w in words)
        pieces = sum(len(p) for p in lines)
        if length / max(pieces, 1) > 60 and len(cuts) == 1 and not inner:
            return None  # two columns of text between the line under the page header and one at the foot
        broken = 0
        # Rows: between lines drawn across the whole table if there are enough of them, otherwise each line of text.
        ruled = len(rules) - 1 >= 0.45 * len(lines) or len(rules) > 4 and len(rules) - 1 >= 0.3 * len(lines)
        out, place = [], None
        ys = [r[1] for r in rules]
        single = all(len(line) == 1 and not inner for line in lines)
        if single:
            return None
        pitch = [median(w.y for w in a[0]) - median(w.y for w in b[0]) for a, b in zip(lines, lines[1:])]
        for n, line in enumerate(lines):
            cells = {}
            for piece in line:
                a, b = piece[0].x0, piece[-1].x1
                first = next((k for k in range(len(limits) - 1) if (min(a + 2, b) < limits[k + 1])), len(limits) - 2)
                last = first
                while last < len(limits) - 2 and b - 2 > limits[last + 1]:
                    last += 1
                if last > first and len(line) > 1 and n > 1:
                    broken += 1
                if first in cells:
                    cells[first][1].extend(piece)
                else:
                    cells[first] = [last - first + 1, list(piece)]
            y = line[0][0].y
            band = sum(1 for r in ys if r > y)
            joins = out and (ruled and band == place or not ruled and band == place and n and 0 not in cells and
                             pitch[n - 1] < 1.35 * line[0][0].size and len(cells) < len(out[-1]))
            if joins:
                for k, (span, piece) in cells.items():
                    if k in out[-1]:
                        out[-1][k][1].append(None)
                        out[-1][k][1].extend(piece)
                        out[-1][k][0] = max(out[-1][k][0], span)
                    else:
                        out[-1][k] = [span, piece]
            else:
                out.append(cells)
            place = band
        if len(out) < 2 and len(limits) < 4:
            return None
        area = Area("table", box, number)
        if broken > 0.2 * pieces or len(cuts) > 40:
            name = self.render(page, box)
            if not name:
                return None
            self.table_pictures += 1
            area.kind, area.data = "picture", name
            return area
        area.rows = (len(limits) - 1, out)
        return area

    @staticmethod
    def white_strips(lines, x0, x1):
        """Places between the columns of a table without upright lines."""
        full = [p for p in lines if len(p) > 1]
        size = median([p[0][0].size for p in full])
        cover = defaultdict(int)
        for line in full:
            for piece in line:
                for x in range(int(piece[0].x0), int(piece[-1].x1) + 1):
                    cover[x] += 1
        limit = max(0, int(0.12 * len(full)))
        cuts, start = [], None
        first, last = min(p[0][0].x0 for p in full), max(p[-1][-1].x1 for p in full)
        for x in range(int(first), int(last) + 2):
            if cover[x] <= limit:
                start = x if start is None else start
            elif start is not None:
                if x - start >= 0.45 * size:
                    cuts.append((start + x) / 2)
                start = None
        return [c for c in cuts if first + 2 < c < last - 2]

    # ---------- drawings and pictures ----------
    def find_pictures(self, page, words, across, down, drawn, images, areas, number):
        taken = [(a.x0, a.bottom, a.x1, a.top) for a in areas]

        def free(b):
            return not any(touch(b, t, -1) for t in taken)
        boxes, weight, objects = [], [], []
        for box, segments in drawn:
            if free(box):
                boxes.append(box), weight.append(1 if segments <= 5 else 3), objects.append(None)
        for box in across + down:
            if free(box):
                boxes.append(box), weight.append(0.25), objects.append(None)
        for box, obj in images:
            if free(box):
                boxes.append(box), weight.append(100), objects.append(obj)
        out = []
        for box, members in clusters(boxes, 4):
            w, h = box[2] - box[0], box[3] - box[1]
            heavy = sum(weight[m] for m in members)
            pictures = [m for m in members if objects[m] is not None]
            if len(pictures) == 1 and (len(members) == 1 or heavy < 103):
                box = boxes[pictures[0]]
                if min(w, h) < 8 or w * h < 150:
                    continue
                over = [t for t in words if inside_box(t, box)]
                if sum(len(t.text) for t in over) > 400 or not over:
                    name = self.image(page, box, objects[pictures[0]])
                else:
                    name = self.render(page, box, 3)
                if name:
                    area = Area("picture", box, number, name)
                    if sum(len(t.text) for t in over) > 400:  # text printed over a picture stays text
                        area.top = area.bottom = box[3]
                    out.append(area)
                continue
            if not pictures and (heavy < 6 or w < 30 or h < 25):
                continue
            if w * h > 0.85 * self.width * self.height and not pictures and heavy < 200:
                continue
            within = [t for t in words if inside_box(t, box)]
            text = sum(len(t.text) for t in within)
            if text > 300 and self.is_prose(within, w):
                continue  # a frame or shade behind text
            # The labels at the edges belong to the drawing too.
            wide = (box[0] - 14, box[1] - 12, box[2] + 14, box[3] + 6)
            for t in words:
                if inside_box(t, wide) and not inside_box(t, box) and len(t.text) <= 12 and \
                        self.is_label(t, words):
                    box = union(box, (t.x0, t.y - 0.25 * t.size, t.x1, t.y + 0.8 * t.size))
            name = self.render(page, box, 3)
            if name:
                out.append(Area("picture", box, number, name))
        return out

    @staticmethod
    def is_label(word, words):
        """True if a word stands on a line of few letters, unlike a word of a paragraph."""
        near = [w for w in words if abs(w.y - word.y) < 1 and -60 < w.x0 - word.x0 < 60 and w is not word]
        close = [w for w in near if 0 <= w.x0 - word.x1 < 0.5 * word.size or 0 <= word.x0 - w.x1 < 0.5 * word.size]
        return len(close) == 0

    @staticmethod
    def is_prose(words, width):
        rows = defaultdict(list)
        for w in words:
            rows[round(w.y)].append(w)
        long = 0
        for row in rows.values():
            if sum(len(w.text) for w in row) > 30:
                long += 1
        return long >= 4 and long > 0.5 * len(rows)

    # ---------- columns and lines ----------
    def layout(self, page, words, areas, number):
        pieces = self.pieces(words)
        gutter = self.gutter(pieces, 0, self.width)
        if gutter:
            self.gutters[round(gutter / 6)] += 1
        elif len(pieces) > 6 and self.gutters:
            place, times = self.gutters.most_common(1)[0]
            if times >= 1:
                gutter = self.gutter(pieces, 0, self.width, hint=place * 6)
        items = []
        self.columns = 0
        self.arrange(pieces, areas, gutter, 0, self.width, items, number, 0)
        out = []
        for part in items:
            out += self.formulas(page, part, number) if part and not isinstance(part, Area) else [part] if part else []
        return out

    @staticmethod
    def pieces(words):
        """Parts of lines: words on one line without a wide gap between them."""
        out = []
        order = sorted(words, key=lambda w: (-w.y, w.x0))
        rows = []
        for w in order:
            for row in rows[-3:]:
                if abs(row[0].y - w.y) < 0.12 * max(w.size, 6):
                    row.append(w)
                    break
            else:
                rows.append([w])
        for row in rows:
            row.sort(key=lambda w: w.x0)
            piece = [row[0]]
            for w in row[1:]:
                if w.x0 - max(p.x1 for p in piece[-3:]) > 1.0 * max(w.size, piece[-1].size):
                    out.append(piece)
                    piece = []
                piece.append(w)
            out.append(piece)
        return out

    @staticmethod
    def gutter(pieces, x0, x1, hint=None):
        """The place of the empty strip between two columns of text, or None."""
        width = x1 - x0
        spans = [(p[0].x0, max(w.x1 for w in p), p[0].size, sum(len(w.text) for w in p)) for p in pieces]
        spans = [s for s in spans if s[3] > 2 and s[0] >= x0 - 1 and s[1] <= x1 + 1]
        if len(spans) < 8:
            return None
        best = None
        lefts, rights = sorted(s[1] for s in spans), sorted(s[0] for s in spans)
        places = range(int(x0 + 0.25 * width), int(x0 + 0.75 * width), 2) if hint is None else \
            range(hint - 14, hint + 16, 2)
        for x in places:
            left, right = bisect_right(lefts, x), len(rights) - bisect_left(rights, x)
            cross = len(spans) - left - right
            if min(left, right) < (6 if hint is None else 2):
                continue
            score = min(left, right) - cross
            if best is None or score > best[0]:
                best = (score, x, cross, x)
            elif score == best[0]:
                best = best[:3] + (x,)
        if best is None:
            return None
        x = (best[1] + best[3]) / 2
        left = [s for s in spans if s[1] <= x]
        right = [s for s in spans if s[0] >= x]
        if not left or not right or best[2] > (2.0 if hint else 1.2) * min(len(left), len(right)) + (6 if hint else 0):
            return None
        for side in (left, right):
            a, b = min(s[0] for s in side), max(s[1] for s in side)
            lengths = sorted(s[1] - s[0] for s in side)
            if hint is None and lengths[int(len(lengths) * 0.6)] < 0.6 * (b - a) or \
                    hint is not None and lengths[-1] < 0.25 * width:
                return None
            if sum(s[3] for s in side) < 12 * len(side):
                return None
        return x

    def arrange(self, pieces, areas, gutter, x0, x1, out, number, depth):
        """Put the parts of a page in reading order. What runs across both columns divides them."""
        if not gutter:
            self.column(pieces, areas, out, number)
            return
        across, left, right = [], [], []
        for p in pieces:
            a, b = p[0].x0, max(w.x1 for w in p)
            if b <= gutter + 2:
                left.append((p, p[0].y))
            elif a >= gutter - 2:
                right.append((p, p[0].y))
            else:
                across.append((p, p[0].y))
        for area in areas:
            if area.x1 <= gutter + 6:
                left.append((area, area.y))
            elif area.x0 >= gutter - 6:
                right.append((area, area.y))
            else:
                across.append((area, area.y))
        # Short pieces in the middle of a line that runs across both columns (after a wide gap) go with it.
        levels = [(y, p[0].size) for p, y in across if not isinstance(p, Area)]
        for side in (left, right):
            for item in list(side):
                if not isinstance(item[0], Area) and any(
                        abs(item[1] - y) < 1 or item[0][0].size < 0.87 * size and -0.3 * size < item[1] - y < 0.7 * size
                        for y, size in levels):
                    side.remove(item)
                    across.append(item)
        across.sort(key=lambda i: -(i[0].top if isinstance(i[0], Area) else i[1]))
        bands, band = [], []
        for item in across:  # neighbours without column text between them are one band
            if band:
                high = min((i[0].bottom if isinstance(i[0], Area) else i[1]) for i in band)
                low = item[0].top if isinstance(item[0], Area) else item[1]
                if any(low < y < high for _, y in left + right):
                    bands.append(band)
                    band = []
            band.append(item)
        if band:
            bands.append(band)
        top = float("inf")

        def side_part(side, high, low):
            chosen = [i for i in side if low <= i[1] < high]
            self.column([i[0] for i in chosen if not isinstance(i[0], Area)],
                        [i[0] for i in chosen if isinstance(i[0], Area)], out, number)
        for band in bands:
            y = max(i[1] for i in band)
            side_part(left, top, y)
            side_part(right, top, y)
            self.column([i[0] for i in band if not isinstance(i[0], Area)],
                        [i[0] for i in band if isinstance(i[0], Area)], out, number)
            top = y
        side_part(left, top, -float("inf"))
        side_part(right, top, -float("inf"))

    def column(self, pieces, areas, out, number):
        """The lines of one column, from the top down."""
        words = [w for p in pieces for w in p]
        if not words and not areas:
            return
        lines = self.lines(words, number)
        self.columns += 1
        if lines:
            body = Counter()
            for line in lines:
                body[line.size] += len(line.text)
            size = body.most_common(1)[0][0]
            same = [n for n in lines if abs(n.size - size) < 0.6] or lines
            left = Counter(round(n.x0) for n in same)
            starts = sorted(n.x0 for n in same)
            edge = starts[0]
            for x in sorted(left):  # the first left edge that several lines share
                if sum(left[k] for k in (x - 1, x, x + 1)) >= max(2, 0.15 * len(same)):
                    edge = x - 0.5
                    break
            ends = sorted(n.x1 for n in same)
            right = ends[min(len(ends) - 1, int(0.92 * len(ends)))]
            gaps = [a.y - b.y for a, b in zip(same, same[1:]) if 0.8 * size < a.y - b.y < 2.6 * size]
            pitch = sorted(gaps)[int(0.4 * len(gaps))] if gaps else 1.25 * size
            for line in lines:
                line.left, line.right, line.pitch = edge, right, pitch
            # Captions and other parts in smaller letters have edges of their own.
            n = 0
            while n < len(lines):
                m = n
                while m + 1 < len(lines) and abs(lines[m + 1].size - lines[n].size) < 0.3 and \
                        lines[m].y - lines[m + 1].y < 2 * lines[n].size:
                    m += 1
                part = lines[n:m + 1]
                if abs(lines[n].size - size) > 0.4 and len(part) > 1:
                    own = [a.y - b.y for a, b in zip(part, part[1:])]
                    for line in part:
                        line.left, line.right = min(q.x0 for q in part), max(q.x1 for q in part)
                        line.pitch = min(own)
                n = m + 1
        items = lines + list(areas)
        for item in areas:
            item.left = item.right = 0
        for item in items:
            item.column = (number, self.columns)
        items.sort(key=lambda i: (-(round(i.top / 15) * 15 if isinstance(i, Area) else i.y), i.x0))
        for area in areas:  # lines beside a picture have a shorter measure
            beside = [n for n in lines if area.bottom - 0.5 * n.size < n.y < area.top + 0.3 * n.size]
            for side in ([n for n in beside if n.x1 <= area.x0 + 3], [n for n in beside if n.x0 >= area.x1 - 3]):
                if len(side) > 1:
                    for line in side:
                        line.left, line.right = min(n.x0 for n in side), max(n.x1 for n in side)
        # A picture beside or between lines of a paragraph is put after the paragraph later on.
        out.append(items)

    @staticmethod
    def lines(words, number):
        """Words of one column joined into lines, with raised and lowered letters and large first letters."""
        rows = []
        if not words:
            return []
        usual = Counter(round(w.size * 2) / 2 for w in words for _ in w.text).most_common(1)[0][0]
        order = sorted(words, key=lambda w: (-w.size, -w.y))
        tries = Counter()
        for w in order:  # small letters that touch nothing yet are put at the end of the list and tried again
            # Large words first; smaller ones are attached to the line that they touch.
            best = None
            for row in rows:
                y, size, a, b = row[1], row[2], row[3], row[4]
                if abs(w.y - y) < 0.12 * max(size, w.size) + 0.3:
                    if best is None or abs(w.y - y) < best[0]:
                        best = (abs(w.y - y), row)
            if best is None and w.text.strip():
                for row in rows:
                    y, size, a, b = row[1], row[2], row[3], row[4]
                    if w.size < 0.87 * size and y - 0.45 * size < w.y < y + 0.75 * size and size < 2.2 * w.size and \
                            any(-0.4 * size < w.x0 - o.x1 < 0.45 * size or -0.4 * size < o.x0 - w.x1 < 0.35 * size
                                for o in row[0] if o.size > w.size * 1.1 or abs(o.y - w.y) < 0.5):
                        distance = abs(w.y - y)
                        if best is None or distance < best[0]:
                            best = (distance, row)
                if best:
                    y, size = best[1][1], best[1][2]
                    w.raised = "sup" if w.y > y + 0.12 * size else "sub" if w.y < y - 0.06 * size else ""
            elif w.size < 0.8 * best[1][2]:
                w.raised = "sup" if w.y > best[1][1] + 0.08 * best[1][2] else "sub" if w.y < best[1][1] - 0.04 * best[1][2] else ""
            if best is None and w.size < 0.87 * usual and tries[id(w)] < 2 and len(rows) > 1:
                tries[id(w)] += 1
                order.append(w)
                continue
            if best is None:
                rows.append([[w], w.y, w.size, w.x0, w.x1])
            else:
                row = best[1]
                row[0].append(w)
                row[3], row[4] = min(row[3], w.x0), max(row[4], w.x1)
        out = []
        for row in rows:
            row[0].sort(key=lambda w: w.x0)
            out.append(Line(row[0], number))
        out.sort(key=lambda n: (-n.y, n.x0))
        # A large first letter that reaches over two or more lines belongs to the first of them.
        for n, line in enumerate(list(out)):
            if len(line.text) <= 2 and line.text.strip("«“\"—").isalpha():
                beside = [m for m in out if m is not line and line.y - 2 <= m.y <= line.y + line.size and
                          0 <= m.x0 - line.x1 < 1.2 * m.size and line.size > 1.7 * m.size]
                if len(beside) >= 1:
                    first = max(beside, key=lambda m: m.y)
                    size = first.size
                    letter = line.words[0]
                    letter.size, letter.y = size, first.y
                    letter.x1 = first.x0 if not letter.space else first.x0 - size
                    first.words.insert(0, letter)
                    first.settle()
                    for m in beside:
                        if m is not first:
                            m.x0 = line.x0
                    out.remove(line)
        return out

    # ---------- formulas on lines of their own ----------
    def formulas(self, page, items, number):
        """Turn displayed formulas into pictures."""
        lines = [i for i in items if isinstance(i, Line)]
        if not lines or not any(w.math for line in lines for w in line.words):
            return items
        marks = {}
        for line in lines:
            marks[id(line)] = self.is_formula(line)
        out, n = [], 0
        while n < len(items):
            item = items[n]
            if not isinstance(item, Line) or marks[id(item)] < 2:
                out.append(item)
                n += 1
                continue
            first = n
            while first > 0 and isinstance(items[first - 1], Line) and marks[id(items[first - 1])] == 1 and \
                    items[first - 1].y - items[first].y < 1.6 * item.pitch and out and out[-1] is items[first - 1]:
                first -= 1
                out.pop()
            last = n
            while last + 1 < len(items) and isinstance(items[last + 1], Line) and marks[id(items[last + 1])] >= 1 and \
                    items[last].y - items[last + 1].y < 1.9 * item.pitch:
                last += 1
            group = items[first:last + 1]
            words = [w for line in group for w in line.words]
            numbers = [w for w in words if EQUATION_NUMBER.match(w.text) and w.x1 > item.right - 30]
            words = [w for w in words if w not in numbers]
            alone = [w for w in numbers if any(abs(w.y - v.y) < 2.5 * w.size for v in words)]
            if len(alone) == len(numbers):  # the number stays in the picture, at its place
                words += numbers
                numbers = []
            if not words:
                out += group
                n = last + 1
                continue
            box = (min(w.x0 for w in words), min(w.y - (0.35 if not w.math or w.box else 0.9) * w.size for w in words),
                   max(w.x1 for w in words), max(w.y + 0.95 * w.size for w in words))
            for w in words:
                if w.box:
                    box = union(box, w.box)
            above = [i for i in items[:first] if isinstance(i, Line)]
            below = [i for i in items[last + 1:] if isinstance(i, Line)]
            if above:
                box = (box[0], box[1], box[2], min(box[3], above[-1].y - 0.28 * above[-1].size))
            if below:
                box = (box[0], max(box[1], below[0].y + 0.78 * below[0].size), box[2], box[3])
            name = self.render(page, box, 4) if box[3] - box[1] > 4 else None
            if not name:
                out += group
            else:
                area = Area("formula", box, number, name)
                area.number = " ".join(w.text for w in sorted(numbers, key=lambda w: -w.y))
                area.column, area.left, area.right = item.column, item.left, item.right
                area.rows = " ".join(line.text for line in group)
                self.formula_pictures += 1
                out.append(area)
            n = last + 1
        return out

    @staticmethod
    def is_formula(line):
        """2 for a line that is a formula, 1 for one that can be a part of a formula beside it, 0 for text."""
        letters = sum(len(w.text) for w in line.words)
        math = sum(len(w.text) for w in line.words if w.math)
        real = [w for w in line.words if not w.math and not w.italic and re.match(r"^[^\W\d_]{4,}[,.;:]?$", w.text)]
        real += [w for w in line.words if w.italic and re.match(r"^[^\W\d_]{5,}[,.;:]?$", w.text)]
        off = line.x0 > line.left + 0.9 * line.size
        if len(real) > 2 or len(real) > 0 and sum(len(w.text) for w in real) > 0.4 * letters:
            return 0
        if off and math >= 0.2 * letters and (letters > 2) and \
                (re.search(r"[=<>≤≥≈∼≡→∈⊂×±+−∑∫∏√]", line.text) or math > 0.4 * letters):
            return 2
        if letters <= 12 and off or math > 0.4 * letters or EQUATION_NUMBER.match(line.text):
            return 1
        return 0

    # ---------- the whole book ----------
    def measure(self):
        """The usual size of letters, and whether whole text is in bold or italic type."""
        sizes, bold, italic, total = Counter(), 0, 0, 0
        for page in self.pages:
            for item in page.items:
                if isinstance(item, Line):
                    count = len(item.text)
                    sizes[item.size] += count
                    total += count
                    bold += count * item.share("bold")
                    italic += count * item.share("italic")
        self.size = sizes.most_common(1)[0][0] if sizes else 10
        self.all_bold = total and bold > 0.6 * total
        self.all_italic = total and italic > 0.6 * total
        self.total = total

    def drop_headers(self):
        """Leave out page numbers and the lines repeated at the top or foot of the pages."""
        self.dropped = 0
        edges = []  # (page, end, line, text without numbers)
        for number, page in enumerate(self.pages):
            lines = [i for i in page.items if isinstance(i, Line)]
            if not lines:
                continue
            levels = []  # what stands on one level is one header, also when it was read as two columns
            for line in sorted(lines, key=lambda n: -n.y):
                if levels and abs(levels[-1][0].y - line.y) < 1.5:
                    levels[-1].append(line)
                else:
                    levels.append([line])
            for end in (0, 1):
                for rank, level in enumerate(levels[::-1][:3] if end else levels[:3]):
                    y = level[0].y
                    if y < 0.17 * page.height if end else y > 0.83 * page.height:
                        level.sort(key=lambda n: n.x0)
                        whole = Level(level)
                        edges.append((number, end, rank, whole, re.sub(r"\d+", "#", whole.text).strip().lower()))
        same = defaultdict(set)
        spots, exact = defaultdict(set), defaultdict(set)
        for number, end, rank, line, key in edges:
            same[(end, key)].add(number)
            exact[line.text].add(number)
            spots[(end, round(line.y / 3))].add(number)
        numbers = {}  # page number printed minus the place of the page -> pages
        printed = defaultdict(set)
        for number, end, rank, line, key in edges:
            for value in page_numbers(line.text):
                printed[(end, value - number)].add(number)
        count = len(self.pages)
        gone = set()
        notes = [self.notes_top(page) for page in self.pages]
        for number, end, rank, line, key in edges:
            bare = re.fullmatch(r"\W*(?:(?:page|стр\.?|p\.|seite)\s*)?(#|[ivxlcdm]{1,7})\W*(?:(?:of|из|/|sur|von)\s*#)?\W*", key)
            numbered = any(len(printed[(end, value - number)]) >= min(3, max(2, count - 1)) for value in page_numbers(line.text))
            repeated = len(same[(end, key)]) >= (2 if count < 6 else 3) and len(key) > 1 and len(key) < 200
            steady = len(spots[(end, round(line.y / 3))] | spots[(end, round(line.y / 3) + 1)] |
                         spots[(end, round(line.y / 3) - 1)]) >= 0.3 * count
            wide = any(b.x0 - a.x1 > 1.8 * line.size for a, b in zip(line.words, line.words[1:]))
            head = len(line.text) < 130 and steady and (wide or len(same[(end, key)]) > 1 or
                                                        not end and page_numbers(line.text))
            if end and line.y < notes[number] and not (bare and rank == 0) and len(exact[line.text]) < 0.5 * count + 1:
                continue  # a footnote, even if many are alike ("Ibid., p. 12")
            if rank <= 2 and (numbered and (bare or head or repeated) or
                              bare and steady and count > 2 or
                              repeated and (steady or len(same[(end, key)]) > 0.25 * count or numbered or rank == 0 and "#" in key)):
                gone.update(map(id, line.lines))
        for page in self.pages:
            kept = [i for i in page.items if id(i) not in gone]
            self.dropped += len(page.items) - len(kept)
            page.items = kept

    @staticmethod
    def notes_top(page):
        """The height of the short line above the footnotes of a page; 0 if there is none."""
        lines = sorted((i for i in page.items if isinstance(i, Line)), key=lambda n: -n.y)
        for x0, y, x1 in sorted((r[:3] for r in page.rules), key=lambda n: n[1]):
            below = next((line for line in lines if line.y < y), None)
            if below and y < 0.6 * page.height and x1 - x0 < 0.75 * (below.right - below.left) and abs(x0 - below.left) < 25 \
                    and NOTE_START.match(below.text):
                return y
        return 0

    def find_notes(self):
        """Take the footnotes from the foot of the columns and link them to their marks."""
        self.notes = {}  # id -> list of lines
        self.refs = {}  # id of a word -> note
        last_note = None
        for number, page in enumerate(self.pages):
            columns = defaultdict(list)
            for item in page.items:
                if isinstance(item, Line):
                    columns[item.column].append(item)
            taken = {}
            for column in columns.values():
                column.sort(key=lambda n: -n.y)
                foot = None  # a page number that drop_headers could not know, as in a file of one page
                if len(column) > 1 and re.fullmatch(r"\d{1,4}", column[-1].text.strip()) and \
                        column[-2].y - column[-1].y > 1.5 * column[-1].size:
                    foot = column.pop()
                start = len(column)
                while start > 0 and column[start - 1].size <= 0.93 * self.size and \
                        (start == len(column) or column[start - 1].y - column[start].y < 2.2 * column[start].size):
                    start -= 1
                rule = [r for r in page.rules if r[2] - r[0] < 0.75 * (column[0].right - column[0].left) + 5 and
                        abs(r[0] - column[0].left) < 25 and r[1] < 0.6 * page.height]
                if start == len(column) and rule:  # notes in letters of the usual size, under a line
                    y = min(r[1] for r in rule)
                    below = [n for n, line in enumerate(column) if line.y < y]
                    if below and NOTE_START.match(column[below[0]].text):
                        start = below[0]
                block = column[start:]
                if not block or start == 0 and last_note is None:
                    continue
                if start and column[start - 1].y - block[0].y < 1.02 * column[start - 1].size:
                    continue
                note = None
                found = []
                for line in block:
                    label = self.note_label(line)
                    if label:
                        note = (label, [line])
                        found.append(note)
                    elif note:
                        note[1].append(line)
                    elif last_note and line is block[0] and rule:
                        note = (None, [line])
                        found.append(note)
                    else:
                        break
                marks = self.marks(page, set(map(id, block)))
                if foot is not None and found:
                    taken[id(foot)] = True
                for label, lines in found:
                    if label is None:
                        self.notes[last_note] += lines
                        for line in lines:
                            taken[id(line)] = True
                        continue
                    word = next((w for w in marks.get(label, []) if id(w) not in self.refs), None)
                    if word is None and number:  # a note that did not fit on the page of its mark
                        before = self.marks(self.pages[number - 1], set())
                        word = next((w for w in before.get(label, []) if id(w) not in self.refs), None)
                    if word is None or not any(line.text.strip(" .)]") != label for line in lines):  # no text of its own
                        continue
                    key = f"note-{number + 1}-{len(self.notes) + 1}"
                    self.notes[key] = lines
                    self.refs[id(word)] = key
                    last_note = key
                    for line in lines:
                        taken[id(line)] = True
            page.items = [i for i in page.items if id(i) not in taken]

    @staticmethod
    def note_label(line):
        first = line.words[0]
        m = NOTE_START.match(line.text)
        if not m:
            return None
        if first.raised == "sup" or first.size < 0.87 * line.size or re.match(r"^\W*\d{1,3}\W?$", first.text) or \
                not m.group(1).isdigit():
            return m.group(1)
        m = re.match(r"^(\d{1,3})(?=[^\W\d])", first.text)  # the number stands close to the first word
        return m.group(1) if m else None

    @staticmethod
    def marks(page, skip):
        out = defaultdict(list)
        for item in page.items:
            if not isinstance(item, Line) or id(item) in skip:
                continue
            for w in item.words:
                m = re.fullmatch(r"[\[(]?(\d{1,3}|[*∗†‡§¶]{1,3})[\])]?[.,;:]?", w.text)
                if m and (w.raised == "sup" or w.text[0] in "[("):
                    out[m.group(1)].append(w)
                else:
                    m = re.search(r"[^\W\d]([*∗†‡]{1,3})$", w.text)
                    if m:
                        out[m.group(1)].append(w)
        return out

    def outline(self):
        """The bookmarks: {page: [(level, title without spaces, title)]}."""
        out = defaultdict(list)
        count = 0
        try:
            for mark in self.doc.get_toc(max_depth=8):
                count += 1
                if count > 20000:
                    break
                dest = mark.get_dest()
                title = " ".join(mark.get_title()[:1000].split())
                page = dest.get_index() if dest else None
                if plain(title) and page is not None:
                    out[page].append((mark.level + 1, plain(title), title))
        except (self.pdfium.PdfiumError, ValueError):
            pass
        return out

    def find_headings(self):
        """{id of a line: (level, group)} for lines that are headings."""
        self.heads = {}
        toc = self.outline()
        group = 0
        matched = 0
        for number, marks in toc.items():
            if not 0 <= number < len(self.pages):
                continue
            for level, key, title in marks:
                done = False
                for at in (number, number + 1):
                    if done or at >= len(self.pages):
                        break
                    lines = [i for i in self.pages[at].items if isinstance(i, Line) and id(i) not in self.heads]
                    for n, line in enumerate(lines):
                        text = plain(line.text)
                        if not text or len(text) < 2 and len(key) > 2 or LEADERS.search(line.text):  # ... 12: a printed contents line
                            continue
                        bare = re.sub(r"^[\divxlc.]+", "", text) or text
                        if not (key.startswith(text) or key.startswith(bare) and len(bare) > 3 or text.endswith(key) and
                                len(text) < len(key) + 9):
                            continue
                        size, used, joined = line.size, [line], text
                        for more in lines[n + 1:n + 6]:
                            if joined.endswith(key) or abs(more.size - size) > 4 or used[-1].y - more.y > 3 * size:
                                break
                            if not key.endswith(joined + plain(more.text)) and joined + plain(more.text) not in key:
                                break
                            used.append(more)
                            joined += plain(more.text)
                        if len(joined) < 0.6 * len(key) and line.size <= self.size * 1.05 and line.share("bold") < 0.6:
                            continue
                        group += 1
                        matched += 1
                        for u in used:
                            self.heads[id(u)] = (min(level, 6), group)
                        done = True
                        break
        self.bookmarks = sum(len(v) for v in toc.values())
        deepest = max([v[0] for v in self.heads.values()] or [0])
        # By the look: larger letters, or a short line in bold that stands alone.
        candidates = []
        for page in self.pages:
            lines = [i for i in page.items if isinstance(i, Line)]
            for n, line in enumerate(lines):
                if id(line) in self.heads or len(line.text) > 160 or not re.search(r"[^\W\d_]|\d", line.text):
                    continue
                before = lines[n - 1] if n else None
                gap = before is None or before.column != line.column or before.y - line.y > 1.25 * line.pitch or \
                    id(before) in self.heads or before.size > line.size + 0.6
                large = line.size > 1.12 * self.size and (re.search(r"[^\W\d_]", line.text) or line.size > 1.3 * self.size)
                bold = line.share("bold") > 0.9 and not self.all_bold and line.size >= 0.95 * self.size
                width = line.right - line.left
                short = line.x1 - line.x0 < 0.8 * width or line.x1 < line.right - 3 * line.size
                caps = line.text.isupper() and len(re.findall(r"[^\W\d_]", line.text)) > 3 and short and line.size >= 0.98 * self.size
                if line.share("math") > 0.3 or re.match(r"^(fig|figure|table|рис|таблица|табл|tableau)\b", line.text, re.I):
                    continue
                if large:
                    candidates.append((line, round(line.size), True, before))
                elif (bold or caps) and gap and not line.text.rstrip().endswith((",", ";")) and len(line.text) < 120:
                    after = lines[n + 1] if n + 1 < len(lines) else None
                    inline = after is not None and after.column == line.column and after.size == line.size and \
                        not short and after.share("bold") < 0.5 and line.y - after.y < 1.2 * line.pitch
                    if not inline and short or line.text[:1].isdigit() and not inline:
                        candidates.append((line, 0, False, before))
        # A book whose text is mostly in "large" letters has no such headings.
        weights = Counter()
        for line, size, large, _ in candidates:
            weights[size] += len(line.text)
        sizes = sorted((s for s in weights if s and weights[s] < 0.12 * max(self.total, 1500)), reverse=True)
        chapter = [s for s in sizes if sum(1 for c in candidates if c[1] == s) > 1] or sizes
        levels = {}
        for s in sizes:
            levels[s] = 1 if s >= chapter[0] else min(1 + chapter.index(s) if s in chapter else 2, 4)
        base = 0 if not matched else min(deepest, 3)
        lowest = max(list(levels.values()) or [0])
        previous = None
        for line, size, large, before in candidates:
            if size and size not in levels:
                continue
            level = levels[size] if size else lowest + 1
            level = min(level + base if matched >= 3 and line.page > 0 else level, 6)
            if previous is not None and previous[0] is before and previous[1] == size and before is not None and \
                    before.column == line.column and before.y - line.y < 1.7 * max(line.size, 1) * 1.2:
                pass  # the next line of the same heading
            else:
                group += 1
            self.heads[id(line)] = (level, group)
            previous = (line, size)

    # ---------- paragraphs ----------
    def is_break(self, a, b, para):
        """True if line b starts a new paragraph after line a."""
        if LEADERS.search(a.text):  # an entry of a printed table of contents ends here
            return True
        if abs(a.size - b.size) > 0.08 * max(a.size, b.size) + 0.3:
            return True
        size = b.size
        same = a.column == b.column
        first = para[0]
        if same:
            pitch = min(max(b.pitch, 0.95 * size), 1.12 * self.pitches.get(b.size, 99))
            if a.y - b.y > 1.25 * pitch or a.y - b.y < 0.3 * size:
                return True
            shift = b.x0 - b.left
            back = a.x0 - a.left
            label = LABEL.match(first.words[0].text)
            if label and len(para) >= 1 and b.x0 > first.x0 + 0.5 * size and (len(para) == 1 or abs(b.x0 - a.x0) < 0.6 * size):
                return False
            if len(para) > 1 and b.x0 < a.x0 - 0.8 * size and (label or a.x0 > first.x0 + 0.5 * size):
                return True  # back to the edge after an indented rest
            if LABEL.match(b.words[0].text) and (label or b.words[0].text in "•▪●■➢✓") and abs(b.x0 - first.x0) < 1.5 * size:
                return True
            if shift > 0.6 * size and b.x0 > a.x0 + 0.5 * size:
                centred = abs((b.x0 + b.x1) - (a.x0 + a.x1)) < 1.2 * size and back > 0.6 * size
                hanging = len(para) == 1 and back < 0.3 * size and self.hangs(b)
                return not centred and not hanging
            if shift > 0.6 * size and back > 0.6 * size and len(para) == 1 and abs(b.x0 - a.x0) < 0.5 * size and \
                    self.indents.get(b.column):
                return True  # one paragraph of a single full line after another
        # A line that had room for the next word was the last one of its paragraph.
        word = b.words[0]
        room = a.right - a.x1 - 0.3 * size
        if room > word.x1 - word.x0 + 0.3 * size and not a.text.endswith("-") and not (
                b.text[:1].islower() and not a.text.endswith(END) and a.x1 - a.x0 > 0.45 * (a.right - a.left)):
            return True
        if not same:
            shift = b.x0 - b.left
            if shift > 0.6 * size and self.indents.get(b.column, True):
                return True
            if a.text.endswith(END) and not self.indents.get(b.column) and room > 0.3 * size and not b.text[:1].islower():
                return True
        return False

    def hangs(self, line):
        """True in a column where most lines stand further to the right than the first line of each item."""
        return self.hanging.get(line.column, False)

    def column_styles(self):
        self.indents, self.hanging = {}, {}
        groups = defaultdict(list)
        gaps = defaultdict(Counter)  # size of the letters -> how far apart the lines of a paragraph are
        for page in self.pages:
            for item in page.items:
                if isinstance(item, Line) and id(item) not in self.heads:
                    groups[item.column].append(item)
        for lines in groups.values():
            for a, b in zip(lines, lines[1:]):
                if a.size == b.size and a.x1 > a.right - 2 * a.size and b.x0 - b.left < 0.5 * b.size and \
                        0.8 * a.size < a.y - b.y < 2.6 * a.size:
                    gaps[a.size][round((a.y - b.y) * 2) / 2] += 1
        self.pitches = {size: found.most_common(1)[0][0] for size, found in gaps.items() if sum(found.values()) > 2}
        counts = [sum(1 for n in lines if n.x0 - n.left > 0.6 * n.size) for lines in groups.values()]
        usual = 0.04 * sum(map(len, groups.values())) < sum(counts) <= 0.6 * sum(map(len, groups.values()))
        for key, lines in groups.items():
            inside = [n for n in lines if n.x0 - n.left > 0.6 * n.size]
            self.indents[key] = 0 < len(inside) <= 0.6 * len(lines) or usual
            starts = [b for a, b in zip(lines, lines[1:]) if b.x0 > a.x0 + 0.6 * b.size and a.x1 > a.right - 1.5 * a.size]
            self.hanging[key] = len(inside) > 0.4 * len(lines) and len(starts) > 1

    def flow(self):
        """The parts of the book in order: ("head", level, lines), ("text", lines), ("table"/"picture"/"formula", area)."""
        out = []
        last = None  # the last paragraph, while it can go on
        main = None  # the last paragraph in letters of the usual size: it can go on after a picture and its caption
        group = None
        for page in self.pages:
            for item in page.items:
                if isinstance(item, Area):
                    if item.kind == "formula":
                        out.append((item.kind, item))
                        last = None
                    else:
                        out.append((item.kind, item))
                    group = None
                    continue
                head = self.heads.get(id(item))
                if head:
                    if group == head[1]:
                        out[-1][2].append(item)
                    else:
                        out.append(("head", head[0], [item]))
                    group, last, main = head[1], None, None
                    continue
                group = None
                usual = abs(item.size - self.size) < 0.4
                if usual and main is not None and main is not last and main[-1].column != item.column and \
                        not main[-1].text.endswith(END) and item.x0 - item.left < 0.6 * item.size and \
                        not self.is_break(main[-1], item, main):
                    last = main
                    last.append(item)
                elif last is not None and not self.is_break(last[-1], item, last):
                    last.append(item)
                else:
                    last = [item]
                    out.append(("text", last))
                    if usual:
                        main = last
        return out

    # ---------- words divided at line ends ----------
    def learn_words(self):
        self.vocabulary = Counter()
        for page in self.pages:
            for item in page.items:
                if isinstance(item, Line):
                    words = item.text.split()
                    for w in words[:-1] if item.text.endswith("-") else words:
                        self.vocabulary[w.strip(".,;:!?()[]«»“”\"'’").lower()] += 1

    def joined(self, left, right):
        """How the parts of a word divided at a line end belong together: "" or "-"."""
        a = re.split(r"[\s(\[«“\"’']", left)[-1].rstrip("-").lower()
        b = re.match(r"[\w\-’']*", right).group().lower()
        if not a or not b or a[-1:].isdigit() or right[:1].isdigit():
            return "-"
        whole, divided = self.vocabulary[a + b], self.vocabulary[a + "-" + b]
        if whole or divided:
            return "" if whole >= divided else "-"
        if right[:1].isupper():
            return "" if left.rstrip("-")[-1:].isupper() and right[:2].isupper() else "-"
        if re.match(r"(of|to|the|in|and|by|on|or|up|off|de|du|la|le|на|под)-", b):  # figure-of-eight
            return "-"
        if a == b or PREFIX.match(a) or a == "по" and re.search(r"(ски|цки|ому|ему|ьи)$", b):
            return "-"
        if KEEP_HYPHEN.match(a) and len(a) > 2 or HYPHEN_TAIL.match(b) and self.vocabulary[a]:
            return "-"
        return ""

    # ---------- writing the page ----------
    def runs(self, lines, plain_text=False):
        """[(text, format)] of the lines of a paragraph; format is a tuple (link or note, sup/sub, bold, italic)."""
        out = []

        def add(text, form):
            if out and out[-1][1] == form:
                out[-1][0].append(text)
            else:
                out.append(([text], form))
        for n, line in enumerate(lines):
            if n:
                before = "".join(out[-1][0][-3:]) if out else ""
                if before.endswith("-") and len(before) > 1 and before[-2:-1].isalpha() and line.text[:1].isalnum():
                    whole = lines[n - 1].text
                    if self.joined(whole, line.text) == "":
                        out[-1][0][-1] = out[-1][0][-1][:-1]
                elif before.endswith(("—", "–")) and before[-2:-1].isalnum() and line.text[:1].isalnum():
                    pass
                elif out:
                    add(" ", out[-1][1] if out[-1][1][0] is None and not out[-1][1][1] else NO_FORM)
            for k, w in enumerate(line.words):
                form = (self.refs.get(id(w)) and "#" + self.refs[id(w)] or w.link, w.raised,
                        w.bold and not self.all_bold and not plain_text,
                        w.italic and not self.all_italic and not plain_text)
                if form[0] and form[0].startswith("#note-"):
                    form = (form[0], "", False, False)
                if w.picture:
                    form = ("img:" + w.picture, "", False, False)
                if k and gap_between(line.words[k - 1], w):
                    before = out[-1][1] if out else NO_FORM
                    add(" ", before if before == form or not before[0] and not before[1] else NO_FORM)
                add(w.text, form)
        return [(re.sub(r"(?<=…) (?=[»”),;:!?])", "", DOTS.sub("…", "".join(parts))), form) for parts, form in out]

    def write(self, parent, lines, plain_text=False):
        self.budget.spend()
        for text, (link, raised, bold, italic) in self.runs(lines, plain_text):
            text = clean(text)
            if not text.strip():
                add_text(parent, text)
                continue
            el = parent
            if link and link.startswith("img:"):
                etree.SubElement(parent, "img", src=link[4:])
                continue
            if link and link.startswith("#note-"):
                m = re.match(r"^(.*?)([\[(]?(?:\d{1,3}|[*∗†‡§¶]{1,3})[\])]?)([.,;:]?)$", text)
                before, mark, after = m.groups() if m else ("", text, "")
                add_text(parent, before)
                a = etree.SubElement(parent, "a", href=link)
                a.set(f"{{{EPUB_NS}}}type", "noteref")
                a.text = mark.strip("[]()")
                add_text(parent, after)
                continue
            if link:
                el = etree.SubElement(el, "a", href=link)
            if bold:
                el = etree.SubElement(el, "b")
            if italic:
                el = etree.SubElement(el, "i")
            if raised:
                el = etree.SubElement(el, raised)
            add_text(el, text)

    def drop_contents(self, flow):
        """A printed table of contents: its page numbers mean nothing in the new file, which gets its own."""
        out, skipping, listed = [], False, set()
        self.contents = 0
        titles = {plain("".join(line.text for line in part[2])) for part in flow if part[0] == "head"}
        for n, part in enumerate(flow):
            text = " ".join(line.text for line in (part[2] if part[0] == "head" else part[1])) if part[0] in ("head", "text") else ""
            if CONTENTS.match(text.strip(" :.")):
                following = [p for p in flow[n + 1:n + 9] if p[0] in ("text", "head")]
                known = sum(1 for p in following if plain("".join(x.text for x in (p[2] if p[0] == "head" else p[1]))) in titles)
                if following and known >= 0.6 * len(following) or sum(1 for p in following if re.search(r"\d\s*$", (p[2] if p[0] == "head" else p[1])[-1].text)) >= 0.5 * len(following) > 0:
                    skipping = True
                    continue
            if skipping and part[0] == "head" and plain(text) in listed and not LEADERS.search(text):
                skipping = False  # the first chapter itself, already seen in the list
            entry = text and (LEADERS.search(text) or skipping and re.search(r"(\d|\b[ivxlc]+)\s*$", text) and len(text) < 1500 or
                              skipping and plain(text) in titles and plain(text) not in listed)
            if entry and (skipping or LEADERS.search(text)):
                listed.add(plain(re.sub(r"[\s.…]*(\d+|\b[ivxlc]+)\s*$", "", text)))
                self.contents += 1
                continue
            if skipping and len(text) > 300 or part[0] == "head" and self.contents:
                skipping = False
            out.append(part)
        if self.contents < 3 or not titles:
            self.contents = 0
            return flow
        return out

    def body(self):
        body = etree.Element("body", nsmap={"epub": EPUB_NS})
        self.budget = ElementBudget(self.src)
        flow = self.drop_contents(self.flow())
        for part in flow:
            fb2_cancel.check()
            if part[0] == "head":
                el = etree.SubElement(body, f"h{min(max(part[1], 1), 6)}")
                self.write(el, part[2], plain_text=True)
            elif part[0] == "text":
                self.write(etree.SubElement(body, "p"), part[1])
            elif part[0] == "table":
                self.write_table(body, part[1])
            else:
                area = part[1]
                p = etree.SubElement(body, "p")
                img = etree.SubElement(p, "img", src=area.data)
                img.set("alt", area.rows if part[0] == "formula" else "")
                if area.number:
                    img.tail = " " + area.number
        for key, lines in self.notes.items():
            aside = etree.SubElement(body, "aside", id=key)
            aside.set(f"{{{EPUB_NS}}}type", "footnote")
            first = lines[0]
            m = NOTE_START.match(first.words[0].text)
            rest = first.words[0].text[m.end():] if m else first.words[0].text
            if rest:
                first.words[0].text = rest
                first.words[0].raised = ""
            else:
                first.words = first.words[1:]
            if first.words:
                first.settle()
            lines = [n for n in lines if n.words]
            if lines:
                self.write(etree.SubElement(aside, "p"), lines)
        return body

    def write_table(self, body, area):
        count, rows = area.rows
        table = etree.SubElement(body, "table")
        for row in rows:
            tr = etree.SubElement(table, "tr")
            at = 0
            while at < count:
                td = etree.SubElement(tr, "td")
                if at not in row:
                    at += 1
                    continue
                span, words = row[at]
                span = max(1, min(span, min([k for k in row if k > at] or [count]) - at))
                if span > 1:
                    td.set("colspan", str(span))
                lines, line = [], []
                for w in words + [None]:
                    if w is None:
                        if line:
                            lines += self.lines(line, area.page)
                        line = []
                    else:
                        line.append(w)
                self.write(td, lines)
                at += span

    def details(self):
        meta = self.doc.get_metadata_dict()
        title = " ".join((meta.get("Title") or "")[:1000].split())
        if re.search(r"\.(docx?|indd|qxd|tex|dvi|pdf|rtf|pmd|p65)$|^(microsoft word|untitled|title|slide \d)", title, re.I) or \
                len(title) < 3 or not re.search(r"[^\W\d_]{2}", title):
            title = ""
        author = " ".join((meta.get("Author") or "").split())
        authors = [a.strip() for a in re.split(r";|\band\b|,(?=\s*\w+\s+\w)", author) if a.strip()] if len(author) < 300 else []
        if not re.search(r"\s", author):
            authors = []
        return {"title": title, "authors": authors, "language": self.language(),
                "date": re.sub(r"^D:(\d{4}).*", r"\1", meta.get("CreationDate") or "")[:4]}

    def language(self):
        """The language told from its commonest words, or "" if unsure."""
        common = {"en": "the of and to in that is was", "fr": "le la les de des et un une que est", "de": "der die das und ist nicht ein",
                  "ru": "и в не на что с как это он", "es": "el los las que y del una por", "it": "il che di per una della non"}
        total = sum(self.vocabulary.values()) or 1
        scores = {k: sum(self.vocabulary[w] for w in v.split()) / total for k, v in common.items()}
        best = max(scores, key=scores.get)
        return best if scores[best] > 0.05 else ""

    def read(self):
        """(text as an HTML body, details of the book, Pictures, warnings)."""
        count = len(self.doc)
        for number in range(count):
            fb2_cancel.check()
            try:
                self.read_page(number)
            except self.pdfium.PdfiumError:
                self.pages.append(SimplePage(1, 1, [], []))
                self.notes_messages.append(number + 1)
        if self.damaged and not self.letters and not self.scans:
            raise DocumentError(f"{self.src} is not a valid PDF file or is damaged.")
        if self.scans and self.scans >= 0.9 * count or not self.letters and not self.pictures.files:
            raise DocumentError(f"{self.src} holds only pictures of its pages (a scan) and no text, so there is nothing "
                                f"to convert. Reading such pages needs text recognition (OCR), which Konvertum does not do.")
        self.measure()
        self.drop_headers()
        self.find_notes()
        self.measure()
        self.find_headings()
        self.column_styles()
        self.learn_words()
        info = self.details()
        body = self.body()
        warnings = self.warnings()
        self.doc.close()
        return body, info, self.pictures, warnings

    def warnings(self):
        out = ["The PDF file is damaged: some of its text or pictures may be missing."] if self.damaged or self.notes_messages else []
        out += ["Paragraphs, headings and notes are worked out from the look of the pages, because a PDF file does not "
               "hold them: please look the result through."]
        if self.dropped:
            out.append("Page numbers and repeated page headers were left out.")
        if self.locked:
            out.append("The makers of this PDF file marked it as not to be copied: use the result only as they allow.")
        if self.contents:
            out.append("The printed table of contents was left out.")
        if self.unread:
            out.append(f"The letters of {len(self.unread)} page(s) have no meaning in the file, so these pages are "
                       f"kept as pictures: {', '.join(map(str, self.unread[:10]))}{' …' if len(self.unread) > 10 else ''}.")
        elif self.unknown > 10:
            out.append(f"{self.unknown} letter(s) have no meaning in the file and are shown as \ufffd.")
        if self.scans:
            out.append(f"{self.scans} page(s) are only pictures (scans) and are kept as pictures.")
        if self.hidden:
            out.append(f"{self.hidden} page(s) are scans with a recognised text laid over them: the text can hold mistakes.")
        if self.table_pictures:
            out.append(f"{self.table_pictures} table(s) could not be read and are kept as pictures.")
        if self.formula_pictures:
            out.append(f"{self.formula_pictures} formula(s) are kept as pictures.")
        if self.sideways > 5:
            out.append(f"{self.sideways} letter(s) of text written sideways were left out.")
        if self.notes_messages:
            out.append(f"Damaged page(s) could not be read: {', '.join(map(str, self.notes_messages[:10]))}.")
        return out


class SimpleFont:
    __slots__ = ("name", "bold", "italic", "math", "symbol")

    def __init__(self, name, bold, italic, math, symbol):
        self.name, self.bold, self.italic, self.math, self.symbol = name, bold, italic, math, symbol


class SimplePage:
    __slots__ = ("width", "height", "items", "rules")

    def __init__(self, width, height, items, rules):
        self.width, self.height, self.items, self.rules = width, height, items, rules


ROMAN = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100}


def page_numbers(text):
    """The numbers, also Roman ones, at the start and at the end of a line."""
    out = []
    for found in re.findall(r"^\W*(\d{1,4}(?!\d)|[ivxlc]{1,8}\b)|\b(\d{1,4}|[ivxlc]{1,8})\W*$", text):
        value = found[0] or found[1]
        if value.isdigit():
            out.append(int(value))
        else:
            parts = [ROMAN[c] for c in value]
            out.append(10000 + sum(-a if a < b else a for a, b in zip(parts, parts[1:] + [0])))
    return out


class Level:
    """The lines that stand on one level of a page."""

    def __init__(self, lines):
        self.lines = lines
        self.words = [w for line in lines for w in line.words]
        self.y, self.size = lines[0].y, lines[0].size
        self.text = " ".join(line.text for line in lines)


NO_FORM = (None, "", False, False)


def plain(text):
    return re.sub(r"[\W_]+", "", text).lower()


def clean(text):
    return re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", text)


def add_text(el, text):
    if not text:
        return
    if len(el):
        el[-1].tail = (el[-1].tail or "") + text
    else:
        el.text = (el.text or "") + text


def inside_box(w, box):
    return box[0] <= (w.x0 + w.x1) / 2 <= box[2] and box[1] <= w.y + 0.25 * w.size <= box[3]


def inside(w, area):
    return area.top > area.bottom and inside_box(w, (area.x0 - 3, area.bottom, area.x1 + 3, area.top))
