"""The look of the pages of a PDF file, for results that can show it (DOCX, ODT, RTF): fonts, text sizes, colours, the place of
paragraphs and pictures, backgrounds, the lines and shades of tables, text columns, paper and new pages.

PdfReader finds the paragraphs, headings, tables and pictures; here their places on the page become the measures of a word
processor: indents, room above, alignment, the widths of columns. Nothing is pinned to a place on the page, so the text can be edited."""
import copy
import ctypes
import io
import re
import sys
from collections import Counter, defaultdict
from statistics import median

import book_extras as extras
import pdf_ledger
import pdf_sideways
import pdf_annots
from epub_to_fb2 import MARK

LOW = 0.21  # how far the letters of a line reach under it, in parts of their size
FRAME_ROOM = 4  # points between the side of a frame and its text, as docx_extras has it
CELL_ROOM = 5.4  # points between the side of a cell and its text, as Word has it
LARGEST_PAPER = 1584  # points: 22 inches, the most that Word takes
MOST_STRIPS = 200  # pages with pictures in the margin
MOST_SIDEWAYS = 400  # letters on a page that are printed sideways in its margins
MOST_FRAMES = 60  # on a page with more of them, they are a drawing or the cells of a table
MOST_DRAWN, MOST_IN_ALL = 20_000, 1_500_000  # lines and areas that are noted, on a page and in the whole file, which takes about 300 MB
NARROW, MONO, SERIF = re.compile(r"cond|narrow|compress", re.I), 1, 2
STYLE_WORDS = re.compile(r"(?<=[a-z\d])(?:PSMT|PS|MT|Std|Pro|LT|ITC|BT|OT)?[-, ]*(?:(?:Semi|Demi|Extra|Ultra)?(?:Bold|Italic|Oblique|Regular|Roman|Medium|"
                         r"Light|Black|Heavy|Book|Cond(?:ensed)?|Ital?|Bd|BoldMT|ItalicMT|MT|PSMT|PS|Std|Pro|LT|OT))*$")
DOTTED = re.compile(r"(?:\.\s?){4,}\s*(?:\d+|\b[ivxlc]+)?\s*$|…[….\s]+(?:\d+|\b[ivxlc]+)?\s*$")  # . . . . . 12, as in a printed table of contents
KNOWN = {  # fonts that Windows and Office have, by their names without spaces
    name.replace(" ", "").lower(): name for name in (
        "Arial", "Arial Black", "Arial Narrow", "Arial Unicode MS", "Bahnschrift", "Book Antiqua", "Bookman Old Style", "Calibri", "Calibri Light", "Cambria",
        "Cambria Math", "Candara", "Century", "Century Gothic", "Century Schoolbook", "Comic Sans MS", "Consolas", "Constantia", "Corbel",
        "Courier New", "Franklin Gothic Medium", "Gabriola", "Garamond", "Georgia", "Gill Sans MT", "Impact", "Lucida Console",
        "Lucida Sans Unicode", "Microsoft Sans Serif", "Monotype Corsiva", "Palatino Linotype", "Segoe Print", "Segoe Script", "Segoe UI", "Sylfaen", "Tahoma",
        "Times New Roman", "Trebuchet MS", "Tw Cen MT", "Verdana", "Aptos", "Open Sans", "Roboto", "Liberation Sans", "Liberation Serif",
        "DejaVu Sans", "DejaVu Serif")}
ALIKE = (  # other fonts: what their names contain, and the known font that comes nearest
    (r"courier|consol|ocr-?[ab]\b|ocr-?[ab][-_ ]|mono(?!type)|typewriter|cmtt|lmtt|letter ?gothic", "Courier New"), (r"narrow|cond", "Arial Narrow"),
    (r"helvetica|arial|univers|swiss|nimbussan|frutiger|myriad|sans|gothic|futura|avenir|din\b|roboto|lato|gill|cmss|lmss|tahoma|verdana|omega|optima", "Arial"),
    (r"garamond", "Garamond"), (r"palatin|pagella|palladio", "Palatino Linotype"), (r"bookman", "Bookman Old Style"),
    (r"times|nimbusrom|roman|serif|minion|caslon|baskerv|charter|cm[a-z]*\d|lmr|sfrm|newton|petersburg|school", "Times New Roman"))


def family(name, flags=0):
    """A font that a word processor knows, for the name of a font in a PDF file."""
    name = name.split("+", 1)[-1].split(",")[0].strip()
    if not name:
        return None
    for some in (name, STYLE_WORDS.sub("", name), re.split(r"[-,]", name)[0], re.sub(r"(PS)?MT$", "", re.split(r"[-,]", name)[0])):
        known = KNOWN.get(re.sub(r"[\s_-]", "", some).lower())
        if known:
            return known
    if re.search(r"wingdings|webdings|dingbats|^symbol", name, re.I):
        return None  # signs: they stand in the font of the text around them
    for pattern, near in ALIKE:
        if re.search(pattern, name, re.I):
            return near
    return "Courier New" if flags & MONO else "Times New Roman" if flags & SERIF else "Arial"


def common(values, near):
    """The value round which most of the values lie (each with a weight), or None."""
    best = None
    for value, _ in values:
        weight = sum(w for v, w in values if abs(v - value) <= near)
        if best is None or weight > best[0]:
            best = weight, value
    if best is None:
        return None
    return median([v for v, _ in values if abs(v - best[1]) <= near])


SIGNS = re.compile(r"^(?:[•·▪◦●○■□➢✓❖–—*§\uf000-\uf0ff-]|\(?(?:\d{1,3}|[a-zA-Z]|[ivxIVX]{1,5})[.)°])$")  # what stands before the entries of a list


class Sign:
    """A word of which only the text is asked."""
    __slots__ = ("text",)

    def __init__(self, text):
        self.text = text


class Levels(list):
    """The heights of the lines between the rows of a table, None where nobody knows. near: the same, with the middle between the
    texts of two rows that no line parts."""
    near = ()


class Frame:
    """Where the text stands on a page: its edges, the place between two text columns, and the paper; also the place of a group of blocks."""
    __slots__ = ("kind", "page", "column", "x0", "x1", "left", "right", "top", "bottom", "cut", "gap", "own", "paper")


def shrunk(item):
    """(foot, top) of a line or an area without its edges, which can reach a little into those of its neighbours."""
    if item.kind == "line":
        return item.y, item.y + 0.5 * item.size
    edge = min(5, 0.2 * (item.top - item.bottom))
    return item.bottom + edge, item.top - edge


def split_line(line):
    """The parts of a line that stand very far apart."""
    from pdf_to_fb2 import Line
    groups = [[line.words[0]]]
    for a, b in zip(line.words, line.words[1:]):
        if b.x0 - a.x1 > max(5 * line.size, 36):
            groups.append([])
        groups[-1].append(b)
    if len(groups) < 2:
        return [line]
    out = []
    for words in groups:
        part = Line(words, line.page)
        part.column, part.left, part.right, part.pitch = line.column, line.left, line.right, min(line.pitch, 1.25 * part.size)
        part.y = median([w.y for w in words])
        out.append(part)
    return out


def joined_again(items, whole):
    """items with the lines whose parts are all among them instead of these parts."""
    held, total = Counter(id(whole[id(i)]) for i in items if id(i) in whole), Counter(map(id, whole.values()))
    out, done = [], set()
    for item in items:
        line = whole.get(id(item))
        if line is None or held[id(line)] < total[id(line)]:
            out.append(item)
        elif id(line) not in done:
            done.add(id(line))
            out.append(line)
    return out


def has_columns(lines):
    """True if text runs in columns side by side, which the reader has already put in order."""
    columns = defaultdict(list)
    for line in lines:
        columns[line.column].append(line)
    boxes = [(min(i.x0 for i in c), min(i.y for i in c), max(i.x1 for i in c), max(i.y for i in c)) for c in columns.values() if len(c) >= 10]
    return any((a[2] < b[0] or b[2] < a[0]) and min(a[3], b[3]) - max(a[1], b[1]) > 15 for n, a in enumerate(boxes) for b in boxes[:n])


def free_gap(items, framed=()):
    """(left, right) of the widest upright gap between items without a table among them, or None. framed: ids of tables that stand in a
    frame with other text."""
    if any(i.kind != "line" and i.kind != "picture" and id(i) not in framed for i in items):
        return None
    best, reach = None, None
    for item in sorted(items, key=lambda i: i.x0):
        if reach is not None and item.x0 - reach > 14 and (best is None or item.x0 - reach > best[1] - best[0]):
            best = reach, item.x0
        reach = item.x1 if reach is None else max(reach, item.x1)
    return best


def fits_paper(doc):
    """False if most pages, as those of a poster, are larger than the paper that word processors know: their letters would be far too
    large on any other."""
    sizes = [max(doc.get_page_size(n)) for n in range(len(doc))]
    return 2 * sum(1 for size in sizes if size > LARGEST_PAPER) <= len(sizes)


def strip_of(place):
    """The number of the strip, 12 points wide, in which a height or a place from the left lies. Far outside the page all is one strip."""
    return int(max(-20, min(place // 12, 1500)))


def inside_of(inner, outer, room):
    return inner[0] > outer[0] - room and inner[1] > outer[1] - room and inner[2] < outer[2] + room and inner[3] < outer[3] + room


def together(found, place, at, room):
    """Those of the lines [(box, colour, size)] that lie up to room away from place, with the others that lie right beside them.
    at: where the place of a line stands in its box."""
    def middle(line):
        return (line[0][at] + line[0][at + 2]) / 2
    found = sorted(found, key=middle)
    near = [n for n, line in enumerate(found) if abs(middle(line) - place) < room]
    if not near:
        return []
    first, last = near[0], near[-1]
    while first and middle(found[first]) - middle(found[first - 1]) < 1.6:
        first -= 1
    while last < len(found) - 1 and middle(found[last + 1]) - middle(found[last]) < 1.6:
        last += 1
    return found[first:last + 1]


def joined_line(near, upright):
    """One line, as extras.edge gives it, for the thin ones that lie side by side: [(box, colour, size)]. Three from light to dark
    are the raised frames of word processors, and two apart a double line."""
    levels = {}
    for box, colour, size in near:
        levels[round((box[0] + box[2] if upright else box[1] + box[3]) / 2, 1)] = colour, size
    at = sorted(levels, reverse=not upright)  # from the left, from the top
    if len(at) < 2:
        return extras.edge("single", near[-1][2], near[-1][1])
    size = median(levels[x][1] for x in at)
    shades = [sum(int(levels[x][0][k:k + 2], 16) for k in (1, 3, 5)) for x in at]
    for n in range(len(at) - 2):  # beside them can be the edge of a coloured ground
        a, b, c = shades[n:n + 3]
        if abs(at[n] - at[n + 2]) < 3.5 * size and abs(a - c) > 150 and (a > b > c or a < b < c):
            return extras.edge("ridge" if a > c else "groove", size)
    if any(min(box[2] - box[0], box[3] - box[1]) < 0.01 for box, _, _ in near):  # the frames of two cells side by side
        return extras.edge("single", near[-1][2], near[-1][1])
    dark = levels[at[shades.index(min(shades))]][0]
    if len(at) == 2 and abs(at[1] - at[0]) > 1.6 * size and max(shades) == min(shades):
        return extras.edge("double", size, dark)
    return extras.edge("single", min(abs(at[-1] - at[0]) + size, 4), dark)


def are_blocks(left, right):
    """False for the page numbers of a printed table of contents, and for the parts or the number of a formula."""
    left, right = ([" ".join(w.text for w in i.words) if i.kind == "line" else "text" for i in side] for side in (left, right))
    if all(re.fullmatch(r"[\d\s]{1,4}|[ivxlc\s]+|\(\d[\d.]*\)", text.strip(" .")) for text in right):
        return False
    return any(re.search(r"[^\W\d_]{3}", text) for text in left + right)


class Look:
    def __init__(self, reader):
        self.reader, self.raw = reader, reader.raw
        self.fills = defaultdict(list)  # page -> [(box, colour)] in the order in which they are painted
        self.rules = defaultdict(list)  # page -> [(box, colour)] of thin lines
        self.boxes = defaultdict(list)  # page -> [(box, colour, size of its line)] of the frames drawn in one piece
        self.moved_tables = defaultdict(list)  # page -> its tables that were joined to one that begins on a page before
        self.tabs = set()  # ids of the words before which a tab stands
        self.bars = {}  # id of a line -> what bar() found
        self.grounds = {}  # id of a line -> the colour behind its words
        self.names = {}
        self.kinds = {}  # name of a font -> what the file says about it: MONO, SERIF
        self.pairs = {}  # text column of a block -> that of the block at its right side
        self.inked = set()  # ids of the words on coloured cells
        self.papers = {}  # page -> the colour of its paper
        self.strips = {}  # page -> the pictures that stand beside its text, in the margin
        self.strips_of = {}  # see index()
        self.cell_frames = set()  # (page, box) of the frames that become those of cells
        self.rest = {}  # page -> [(box, alternative text, kind)] of what is drawn there and would be lost, see find_rest()
        self.noted = 0  # how much of what is drawn is kept
        self.leads = {}  # id of a page number in a table of contents -> where it ends

    # ---------- while a page is read ----------
    def paint(self, textpage, n):
        r, g, b, a = (ctypes.c_uint() for _ in range(4))
        if not self.raw.FPDFText_GetFillColor(textpage, n, r, g, b, a) or not a.value:
            return None
        return "#%02x%02x%02x" % (r.value, g.value, b.value)

    @staticmethod
    def colour_of(obj, get):
        """The colour of an object, as get tells it, on white paper."""
        r, g, b, a = (ctypes.c_uint() for _ in range(4))
        if not get(obj, r, g, b, a):
            return "#000000"
        share = a.value / 255
        return sys.intern("#%02x%02x%02x" % tuple(round(255 - (255 - part.value) * share) for part in (r, g, b)))

    def rounded(self, obj, box, count):
        """[box] if the drawing is a rectangle with round corners, whose points all lie near them; else None."""
        raw, found, x, y = self.raw, [], ctypes.c_float(), ctypes.c_float()
        if not 8 < count < 24 or box[2] - box[0] < 40 or box[3] - box[1] < 12:
            return None
        for n in range(count):
            segment = raw.FPDFPath_GetPathSegment(obj, n)
            if n and segment and raw.FPDFPathSegment_GetType(segment) == raw.FPDF_SEGMENT_MOVETO and n < count - 1:
                return None
            if segment and raw.FPDFPathSegment_GetPoint(segment, x, y):
                found.append((x.value, y.value))
        sides = [(min(p[k] for p in found), max(p[k] for p in found)) for k in (0, 1)]
        near = min(0.3 * (sides[0][1] - sides[0][0]), 0.5 * (sides[1][1] - sides[1][0]) + 0.1)
        return [box] if all(min(p[k] - sides[k][0], sides[k][1] - p[k]) <= near for p in found for k in (0, 1)) else None

    def paper(self, obj):
        """Take note of the colour of a drawing as large as the page."""
        fill, stroke = ctypes.c_int(), ctypes.c_int()
        if self.raw.FPDFPath_GetDrawMode(obj, fill, stroke) and fill.value and self.raw.FPDFPath_CountSegments(obj) < 9:
            self.papers[self.reader.page_number] = self.colour_of(obj, self.raw.FPDFPageObj_GetFillColor)

    def drawing(self, obj, box, matrices):
        """Take note of a rectangle or a line."""
        raw, number = self.raw, self.reader.page_number
        if len(self.fills[number]) + len(self.rules[number]) > MOST_DRAWN or self.noted > MOST_IN_ALL:
            return
        fill, stroke = ctypes.c_int(), ctypes.c_int()
        raw.FPDFPath_GetDrawMode(obj, fill, stroke)
        count = raw.FPDFPath_CountSegments(obj)
        if count > 60 or not (fill.value or stroke.value):
            return
        boxes = [box] if count <= 5 else self.reader.frames(obj, matrices) or self.rounded(obj, box, count)

        def colour(get):
            return self.colour_of(obj, get)
        width, m = ctypes.c_float(), raw.FS_MATRIX()
        raw.FPDFPageObj_GetStrokeWidth(obj, width)
        if raw.FPDFPageObj_GetMatrix(obj, m):  # the drawing can be made larger or smaller, with its lines
            for a, b, c, d in [(m.a, m.b, m.c, m.d), *(matrix[:4] for matrix in matrices)]:
                width.value *= abs(a * d - b * c) ** 0.5
        if count == 2 and stroke.value:  # PDFium gives too much room to a slender line, and a line can also be a bar
            x, y, ends = ctypes.c_float(), ctypes.c_float(), []
            for n in range(2):
                if raw.FPDFPathSegment_GetPoint(raw.FPDFPath_GetPathSegment(obj, n), x, y):
                    ends.append(self.reader.placed((x.value, y.value, x.value, y.value), [(m.a, m.b, m.c, m.d, m.e, m.f)] + matrices))
            if len(ends) == 2:
                (x0, y0, *_), (x1, y1, *_), half = *ends, width.value / 2
                across = abs(y0 - y1) < abs(x0 - x1)
                if min(abs(x0 - x1), abs(y0 - y1)) < max(0.5, 0.005 * max(abs(x0 - x1), abs(y0 - y1))):  # drawn by hand, it may lean a little
                    if across:
                        y0 = y1 = (y0 + y1) / 2
                    else:
                        x0 = x1 = (x0 + x1) / 2
                    if width.value <= 4:
                        boxes = [(min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))]
                    else:
                        boxes = []
                        self.fills[number].append(((min(x0, x1) - half * (not across), min(y0, y1) - half * across, max(x0, x1) + half * (not across),
                                                    max(y0, y1) + half * across), colour(raw.FPDFPageObj_GetStrokeColor)))
        for x0, y0, x1, y1 in boxes or ():
            thin = min(x1 - x0, y1 - y0) < 2.5
            if fill.value and not thin:
                self.fills[number].append(((x0, y0, x1, y1), colour(raw.FPDFPageObj_GetFillColor)))
            if fill.value and thin and not stroke.value:
                self.rules[number].append(((x0, y0, x1, y1), colour(raw.FPDFPageObj_GetFillColor), min(x1 - x0, y1 - y0)))
            elif stroke.value:
                paint, size = colour(raw.FPDFPageObj_GetStrokeColor), max(width.value, 0.25)
                sides = [(x0, y0, x1, y1)] if thin else [(x0, y0, x1, y0), (x0, y1, x1, y1), (x0, y0, x0, y1), (x1, y0, x1, y1)]
                self.rules[number] += [(side, paint, size) for side in sides if count != 2 or thin]
                if not thin and count != 2:
                    self.boxes[number].append(((x0, y0, x1, y1), paint, size))

    def picture_line(self, obj, box):
        """Take note of a picture that is as flat as a line."""
        raw, number = self.raw, self.reader.page_number
        if len(self.rules[number]) > MOST_DRAWN:
            return
        bitmap = raw.FPDFImageObj_GetBitmap(obj)
        if not bitmap:
            return
        try:
            count = {raw.FPDFBitmap_Gray: 1, raw.FPDFBitmap_BGR: 3, raw.FPDFBitmap_BGRx: 4, raw.FPDFBitmap_BGRA: 4}.get(raw.FPDFBitmap_GetFormat(bitmap))
            wide, high, step = (get(bitmap) for get in (raw.FPDFBitmap_GetWidth, raw.FPDFBitmap_GetHeight, raw.FPDFBitmap_GetStride))
            if not count or not wide or not high:
                return
            data = ctypes.string_at(raw.FPDFBitmap_GetBuffer(bitmap), step * high)
        finally:
            raw.FPDFBitmap_Destroy(bitmap)
        dots = Counter(data[y * step + x * count:y * step + x * count + min(count, 3)] for y in range(0, high, max(1, high // 20)) for x in range(0, wide, max(1, wide // 200)))
        found = dots.most_common(1)[0][0]
        blue, green, red = found if len(found) == 3 else found * 3
        self.rules[number].append((box, sys.intern("#%02x%02x%02x" % (red, green, blue)), max(0.25, min(box[2] - box[0], box[3] - box[1]))))

    def drawn(self, number, move=None):
        """All of a page is drawn: keep each line and area once, as the cells of a table share their lines. move: to its place."""
        for kind in (self.fills, self.rules, self.boxes):
            if number in kind:
                found = [(move(one[0]), *one[1:]) for one in kind[number]] if move else kind[number]
                kind[number] = list(dict.fromkeys(reversed(found)))[::-1]  # the last one lies over the others
                self.noted += len(kind[number])

    def at_height(self, page, kind, y, room=0):
        """Those of what is drawn on the page that can reach the height y, or come as near to it as room, in the order in which they
        are painted. kind: "fills", "rules" or "boxes"."""
        return self.index(page, kind, "level", y, y + 0.001, room)

    def index(self, page, kind, way, low, high, room):
        """What is drawn on the page between low and high, looked up in strips: a page can have thousands of cells. way: "level" for
        heights, "across" for places from the left. What lies a little outside can be among it."""
        drawn = getattr(self, kind).get(page, ())
        if len(drawn) < 40:
            return drawn
        strips = self.strips_of.get((page, kind, way))
        if strips is None:
            if len(self.strips_of) > 30:
                self.strips_of.clear()
            strips = self.strips_of[page, kind, way] = defaultdict(list)
            at = 1 if way == "level" else 0
            for n, one in enumerate(drawn):
                for strip in range(strip_of(one[0][at]), strip_of(one[0][at + 2]) + 1):
                    strips[strip].append(n)
        first, last = strip_of(low - room), strip_of(high + room)
        if first == last:
            return [drawn[n] for n in strips.get(first, ())]
        return [drawn[n] for n in sorted({n for strip in range(first, last + 1) for n in strips.get(strip, ())})]

    @staticmethod
    def linked(words):
        """An underlined web address leads there, also where the PDF file holds no link."""
        for w in words:
            if w.link is None and w.look & pdf_annots.UNDER and re.match(r"https?://\w[^\s<>]*[\w/]$", w.text):
                w.link = w.text

    def edge_boxes(self, number, drawn, across, down, words):
        """The frames and coloured boxes at the top or the foot of a page that stand by themselves, as those of headers do."""
        reader, out = self.reader, []
        whole = [b for b, n in drawn if n in (4, 5) and min(b[2] - b[0], b[3] - b[1]) > 2.5]
        if len(whole) > 2000:
            return []
        for box in whole:
            if not (box[2] - box[0] > 0.5 * reader.width and 10 < box[3] - box[1] < 0.16 * reader.height and (
                    box[1] > 0.8 * reader.height or box[3] < 0.2 * reader.height)) or any(inside_of(box, b, 2) for b in out):
                continue
            near = [b for b in whole if not inside_of(b, box, 2) and not inside_of(box, b, 2)]
            if any(b[0] < box[2] + 3.5 and b[2] > box[0] - 3.5 and b[1] < box[3] + 3.5 and b[3] > box[1] - 3.5 for b in near):
                continue
            if any(box[0] - 3.5 < (r[0] + r[2]) / 2 < box[2] + 3.5 and r[1] < box[3] + 3.5 and r[3] > box[1] - 3.5 and (
                    not box[1] - 2.5 < r[1] < r[3] < box[3] + 2.5 or box[0] + 6 < r[0] < box[2] - 6) for r in down):
                continue  # the cells of a table
            if any(r[2] - r[0] > 0.9 * (box[2] - box[0]) and box[1] + 4 < (r[1] + r[3]) / 2 < box[3] - 4 for r in across):
                continue
            if 0 < sum(1 for w in words if inside_of((w.x0, w.y, w.x1, w.y + 0.5 * w.size), box, 1)) < 60 and self.repeated(number, box):
                out.append((box[0] - 2, box[1] - 2, box[2] + 2, box[3] + 2))
        return out

    def repeated(self, number, box):
        """True if a page near this one has the same words in this box, whatever the numbers among them."""
        reader, (dx, dy) = self.reader, self.reader.frame[2:]

        def words(n):
            page = reader.doc[n].get_textpage()
            try:
                return re.sub(r"[\W\d_]+", "", page.get_text_bounded(box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy))
            finally:
                page.close()
        here = words(number)
        return len(here) > 2 and any(words(n) == here for n in (number + 1, number - 1, number + 2, number - 2) if 0 <= n < len(reader.doc))

    # ---------- lines that stand by themselves ----------
    def merged(self, page, upright=False):
        """[(box, colour, size)] of the level (or upright) lines on a page that lie in none of its tables and pictures, each in one
        piece; [] if there are too many, as in a drawing."""
        a, b = (1, 0) if upright else (0, 1)
        areas = [(i.x0 - 4, i.bottom - 6, i.x1 + 4, i.top + 6) for i in self.reader.pages[page].items + self.moved_tables[page] if i.kind in ("table", "picture", "formula")]
        found = []
        every = list(self.rules.get(page, ()))
        if len(every) > 3000:
            return []
        every += [(box, colour, box[b + 2] - box[b]) for box, colour in self.fills.get(page, ()) if  # a thick line
                  box[b + 2] - box[b] < 5 and box[a + 2] - box[a] > max(20, 7 * (box[b + 2] - box[b]))]
        for box, colour, size in every:
            if box[b + 2] - box[b] < max(2.5, size + 0.1) and box[a + 2] - box[a] > 2.5 and colour != "#ffffff" and not any(inside_of(box, area, 0) for area in areas):
                found.append([(box[b] + box[b + 2]) / 2, box[a], box[a + 2], colour, size])
        found.sort(key=lambda line: line[:3])
        out = []
        for line in found:
            last = next((o for o in reversed(out[-20:]) if abs(o[0] - line[0]) < 0.8 and o[3] == line[3] and line[1] < o[2] + 3 and line[2] > o[1] - 3), None)
            if last:
                last[1], last[2], last[4] = min(last[1], line[1]), max(last[2], line[2]), max(last[4], line[4])
            else:
                out.append(line)
        return [((at, low, at, high) if upright else (low, at, high, at), colour, size) for at, low, high, colour, size in out if high - low > 8]

    def join_frames(self):
        """Find the frames that are drawn as four lines."""
        for page in sorted(self.rules.keys() | self.fills.keys()):
            if page >= len(self.reader.pages):
                continue
            level, upright = self.merged(page), self.merged(page, True)
            if not upright or not 1 < len(level) < 100 or len(upright) > 100:
                continue
            level.sort(key=lambda line: -line[0][1])
            known = [box for box, *_ in self.boxes.get(page, ())]
            for n, (top, colour, size) in enumerate(level):
                for low, *_ in level[n + 1:]:
                    box = top[0], low[1], top[2], top[1]
                    if abs(top[0] - low[0]) > 2.5 or abs(top[2] - low[2]) > 2.5 or box[3] - box[1] < 8 or any(inside_of(box, b, 2) and inside_of(b, box, 2) for b in known):
                        continue
                    if all(any(abs(line[0] - x) < 2.5 and line[1] < box[1] + 2.5 and line[3] > box[3] - 2.5 for line, *_ in upright) for x in (box[0], box[2])):
                        self.boxes[page].append((box, colour, size))
                        known.append(box)
                        break

    def widen_tables(self):
        """A table is as wide as the level lines between its rows, which can go on behind its last words."""
        for number, page in enumerate(self.reader.pages):
            for table in [i for i in page.items if i.kind == "table"]:
                lines = [b for b, *_ in self.rules.get(number, ())[:1000] if b[3] - b[1] < 2.5 and table.bottom < b[1] and b[3] < table.top]
                end, limit = table.x1, min([i.x0 for i in page.items if i.x0 > table.x1 - 1 and (i.y if i.kind == "line" else i.bottom) < table.top and (
                    i.y + i.size if i.kind == "line" else i.top) > table.bottom], default=page.width)
                for x0, y, x1, _ in sorted(lines):
                    if any(abs(y - b[1]) < 1 and b[0] < table.x0 + 6 for b in lines) and x0 < end + 3 and end < x1 < limit:
                        end = x1
                if end > table.x1 and table.limits and abs(table.limits[-1] - table.x1) < 12:
                    table.limits = [*table.limits[:-1], max(end, table.limits[-1])]
                table.x1 = end

    def find_lines(self, flow):
        """Find the level lines on the pages that belong to no table, frame, word or coloured ground."""
        self.free, self.head_rules = {}, {}
        parts = defaultdict(list)
        for part in flow:
            lines = self.lines_of(part)
            if lines:
                parts[lines[0].page] += lines
        for page in self.rules.keys() | self.fills.keys():
            if page >= len(self.reader.pages) or not parts[page]:
                continue
            boxes = [box for box, *_ in self.boxes.get(page, ())]
            words = [w for line in parts[page] for w in line.words if w.look & (pdf_annots.UNDER | pdf_annots.STRUCK)]
            running = [line for levels in (self.reader.running or {}).get(page, ()) for line in levels]
            out = []
            for line in self.merged(page):
                (x0, y, x1, _), colour, size = line
                if x1 - x0 < 18 or any(b[0] - 2 < x0 and x1 < b[2] + 2 and min(abs(b[1] - y), abs(b[3] - y)) < 2 for b in boxes):
                    continue
                if any(w.x0 < x1 and w.x1 > x0 and -0.3 * w.size < y - w.y < 0.5 * w.size for w in words):
                    continue
                if any(b[0] - 2 < x0 and x1 < b[2] + 2 and min(abs(b[1] - y), abs(b[3] - y)) < 1.5 and b[3] - b[1] > 5 for b, _ in self.at_height(page, "fills", y, 2)):
                    continue  # the edge of a coloured ground
                out.append(line)
            for n in range(len(out) - 1, 0, -1):  # what stands over two columns of numbers goes on
                one, two = sorted((other for other in out[n - 1:n + 1]), key=lambda line: line[0][0])
                if abs(one[0][1] - two[0][1]) < 1 and one[1] == two[1] and two[0][0] - one[0][2] < 12:
                    out[n - 1:n + 1] = [((one[0][0], one[0][1], two[0][2], one[0][3]), one[1], max(one[2], two[2]))]
            if len(out) > 40:
                continue
            notes = [line.y for lines in self.reader.notes.values() for line in lines if line.page == page]
            lowest = min(line.y for line in parts[page])
            # the result has a line of its own over its footnotes
            out = [line for line in out if not (notes and max(notes) < line[0][1] < lowest)]
            for line in out:
                y = line[0][1]
                over = [n for n in running if any(w.x0 < line[0][2] and w.x1 > line[0][0] for w in n.words) or line[0][2] - line[0][0] > 0.3 * self.reader.pages[page].width]
                near = min(over, key=lambda n: abs(n.y + 0.3 * n.size - y), default=None)
                if near and all(abs(near.y - y) <= abs(n.y - y) for n in parts[page]) and abs(near.y - y) < 40 and (
                        near.y > y) == (near.y > parts[page][0].y):
                    self.head_rules.setdefault(id(near), {})["bottom" if near.y > y else "top"] = line
                elif not near or not any((near.y < n.y) == (near.y > y) for n in parts[page][:1]):
                    self.free.setdefault(page, []).append(line)
            self.lines_of_strips(page)
        self.lines_of_heads(parts)

    def lines_of_strips(self, page):
        """Lines in the margin that stand among the pictures there, as in an index at the edge of the paper, become one picture with them."""
        from pdf_to_fb2 import Area
        sheet, colour = self.reader.pages[page], page in self.paper_colours
        strips, free = self.strips.get(page, [])[colour:], self.free.get(page, [])
        text = [i for i in sheet.items if i.kind in ("line", "table")]
        if not text or not free:
            return
        first, last = min(i.x0 for i in text), max(i.x1 for i in text)
        found = [line for line in free if line[2] and (line[0][2] < min(first, 0.15 * sheet.width) or line[0][0] > max(last, 0.85 * sheet.width))]
        if len({line[0][0] < first for line in found} | {s.x0 < first for s in strips}) > 1:
            return  # on both sides
        if not found or any(sheet.frame[2:]) or sheet.frame[0]:
            return
        self.free[page] = [line for line in free if not any(line is f for f in found)]
        boxes = [line[0] for line in found] + [(s.x0, s.bottom, s.x1, s.top) for s in strips]
        box = min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes)
        text = self.reader.doc[page].get_textpage()
        made = None if text.get_text_bounded(*box).strip() else self.reader.render_alone(page, box, False, False)
        text.close()
        if made:
            self.strips.setdefault(page, [])[colour:] = [Area("picture", made[1], page, made[0])]

    def lines_of_heads(self, parts):
        """Lines that stand at one place over or under the text of many pages belong to their headers and footers."""
        from pdf_to_fb2 import Line, Word
        places = defaultdict(list)  # (is it under the text, its place) -> [(page, line)]
        for page, lines in self.free.items():
            own = [line.y for line in parts[page]]
            for line in lines:
                (x0, y, x1, _), colour, size = line
                if size and own and (y > max(own) or y < min(own)) and x1 - x0 > 0.3 * self.reader.pages[page].width:
                    places[y < min(own), round(x0 / 3), round(y / 3), round(x1 / 3)].append((page, line))
        running = self.reader.running
        for (end, *_), found in places.items():
            if running is None or len(found) < max(3, 0.25 * len(self.free)):
                continue
            for page, line in found:
                self.free[page].remove(line)
                (x0, y, x1, _), colour, size = line
                ends = [*running.get(page, ((), ()))]
                near = min(ends[end], key=lambda n: abs(n.y - y), default=None)
                side = "bottom" if near and near.y > y else "top"
                if not near:
                    near = Line([Word("\xa0", x0, x1, y, 4, False, False, False, False)], page)
                    ends[end], side = [near], "bottom"
                    running[page] = tuple(ends)
                self.head_rules.setdefault(id(near), {})[side] = line

    def with_lines(self, flow):
        """The parts of the text with the lines that stand by themselves, as parts of the kind "rule", among them."""
        from pdf_to_fb2 import Area
        if not self.free:
            return flow
        where = defaultdict(list)  # page -> [(number of the part, its place)]
        for n, part in enumerate(flow):
            items = part[-1] if isinstance(part[-1], list) else [part[-1]]
            for page in {i.page for i in items}:
                own = [i for i in items if i.page == page]
                where[page].append((n, min(i.x0 for i in own), min(i.y if i.kind == "line" else i.bottom for i in own), max(i.x1 for i in own),
                                    max(i.y if i.kind == "line" else i.top for i in own), own[0]))
        put = defaultdict(list)  # number of a part -> the lines before it
        for page, lines in self.free.items():
            for (x0, y, x1, _), colour, size in sorted(lines, key=lambda line: -line[0][1]):  # colour: for an empty frame, its area
                near = [p for p in where[page] if p[1] < x1 + 5 and p[3] > x0 - 5] or where[page]
                if any(p[2] < y < p[4] for p in near):
                    continue
                above, below = min((p for p in near if p[2] >= y), key=lambda p: (p[2], -p[0]), default=None), max((p for p in near if p[4] <= y), key=lambda p: p[4], default=None)
                if above and below and below[0] != above[0] + 1 and y - below[4] < above[2] - y:
                    above = None
                blocks = [p and (getattr(p[5], "column", None) or (0, 0))[1] >= 1000 for p in (above, below)]
                if blocks == [False, True]:  # it stands at the top of a block that has others beside it
                    above = None
                if not (above or below):
                    continue
                area = Area("rule", (x0, y, x1, y + 1), page, extras.edge("single", min(size, 6), colour)) if size else colour
                area.column = getattr((above or below)[5], "column", None)
                put[above[0] + 1 if above else below[0]].append((area.kind, area))
        out = []
        for n, part in enumerate(flow):
            out += put.get(n, []) + [part]
        return out + put.get(len(flow), [])

    def bar_frame(self, lines, left, right):
        """The same as framed() for one line on a coloured bar without a frame, whose edge is farther from the line than usual."""
        bar = self.bar(lines[0]) if len(lines) == 1 and not self.in_table else None
        if not bar or bar[2] - bar[0] < 0.6 * (right - left) and bar[3] - bar[1] < 2.2 * lines[0].size:
            return None
        return bar[:4], dict.fromkeys(extras.SIDES, extras.edge("single", 0.5, bar[4])), bar[4]

    def frame_look(self, lines, box, sides, inside=0):
        """What the style of a paragraph says of the frame round it. inside: how far its text begins from the usual place."""
        high = self.height(lines)
        top, low = lines[0].y - LOW * lines[0].size + high, lines[-1].y - LOW * lines[-1].size
        rooms = [max(0, min(room, 31)) for room in (box[3] - top, low - box[1])]
        return {**extras.looks(extras.framed("", sides)), "border-room": f"{rooms[0]:.0f} {rooms[1]:.0f}" + (
            f" {min(31, FRAME_ROOM + inside):.0f}" if inside > 1 else "")}

    def framed_part(self, lines, left, right, under):
        """The style, as a dict, that gives a paragraph between left and right the frame that stands round it alone; {} if there is none.
        under: how far what stands above it reaches."""
        boxed = self.framed(lines[0].page, lines) or self.bar_frame(lines, left, right)
        if not boxed or (lines[0].page, boxed[0]) in self.cell_frames:
            return {}
        box, sides, ground = boxed
        inner = box[0] + FRAME_ROOM, box[2] - FRAME_ROOM
        align, inside, start, _ = self.align(lines, *inner)
        look = {"text-align": align, "margin-left": extras.pt(inner[0] + inside - left), "margin-right": extras.pt(right - inner[1]), "text-indent": extras.pt(start),
                **self.frame_look(lines, box, sides)}
        look["margin-top"] = extras.pt(max(0, under - box[3]))
        return {**look, "background-color": ground} if ground else look

    def line(self, part, above, left=None, right=None):
        """The style of a paragraph without text that shows a line. above: the part before it, or, for a line between left and right in
        a cell, the height at which that ends."""
        area = part[1]
        if left is None:
            (left, right), room = self.box(area), self.room_above(part, above)
        else:
            room = max(0, min(above - area.top, 400))
        look = {"margin-top": extras.pt(room), "margin-bottom": "0pt", "line-height": "1pt", "margin-left": extras.pt(area.x0 - left),
                "margin-right": extras.pt(right - area.x1)}
        return extras.framed(extras.css(look), {"bottom": area.data})

    def ground_in(self, page, box):
        """The colour of the cells that fill a frame together, if they have the same one, or None."""
        found = {b: c for b, c in self.at_height(page, "fills", (box[1] + box[3]) / 2) if inside_of(b, box, 3)}
        size = sum((b[2] - b[0]) * (b[3] - b[1]) for b in found)
        return next(iter(found.values())) if len(set(found.values())) == 1 and size > 0.85 * (box[2] - box[0]) * (box[3] - box[1]) else None

    def framed(self, page, lines):
        """(box, {side: line}, colour behind) of the smallest frame round these lines and few others, or None."""
        if page is None or not lines:
            return None
        words = [w for n in lines for w in n.words]
        place = (min(w.x0 for w in words), min(n.y for n in lines), max(w.x1 for w in words), max(n.y + 0.6 * n.size for n in lines))
        found = [b for b in self.at_height(page, "boxes", place[1], 1) if inside_of(place, b[0], 1) and b[0][3] - b[0][1] < 0.5 * self.reader.pages[page].height]
        if not found:
            return None
        box, colour, size = min(found, key=lambda b: (b[0][2] - b[0][0]) * (b[0][3] - b[0][1]))
        ground = next((c for b, c in reversed(self.at_height(page, "fills", place[1], 1)) if inside_of(place, b, 1) and inside_of(b, box, 3)), None)
        ground = ground or self.ground_in(page, box)
        return box, dict.fromkeys(extras.SIDES, extras.edge("single", size, colour)), ground if ground != "#ffffff" else None

    def head_bar(self, number, line, wide):
        """(x0, y0, x1, y1, colour) of the coloured bar, wider than wide, behind a line of a header or footer, or None."""
        first, last = min(w.x0 for w in line.words), max(w.x1 for w in line.words)
        for (x0, y0, x1, y1), colour in reversed(self.at_height(number, "fills", line.y + 0.3 * line.size)):
            if y0 < line.y + 0.3 * line.size < y1 and x0 - 2 < first and last < x1 + 2 and y1 - y0 < 90 and x1 - x0 > wide:
                return (x0, y0, x1, y1, colour) if colour != "#ffffff" else None
        return None

    def head_lines(self, number, lines):
        """The look of each line of a header or footer, as extras.head_look makes it."""
        out, frame, height = [], self.frames[number], self.reader.pages[number].height
        for n, line in enumerate(lines):
            high, above = 1.2 * line.size, 0
            if n:
                step = lines[n - 1].y - line.y
                high, above = (step, 0) if 0.8 * line.size < step < 1.7 * line.size else (high, max(0, min(step - high, 0.3 * height)))
            look = {"margin-top": extras.pt(above), "line-height": extras.pt(max(4, high))}
            text, found, bar = "", self.framed(number, [line]), self.head_bar(number, line, 0.6 * (frame.right - frame.left))
            if bar and not found:  # lines on one bar have the same look, so that they are shown on one
                inside = [other for other in lines if self.head_bar(number, other, 0.6 * (frame.right - frame.left)) == bar]
                box, sides, ground = bar[:4], dict.fromkeys(extras.SIDES, extras.edge("single", 0.5, bar[4])), bar[4]
                room = min(31, max(1, min(w.x0 for other in inside for w in other.words) - box[0]))
                top, low = inside[0].y - LOW * inside[0].size + 1.2 * inside[0].size, inside[-1].y - LOW * inside[-1].size
                look["border-room"] = f"{max(0, min(31, box[3] - top)):.0f} {max(0, min(31, low - box[1])):.0f} {room:.0f}"
                look["margin-left"] = extras.pt(box[0] + room - frame.left)
                look["margin-right"] = extras.pt(frame.right - box[2] + FRAME_ROOM)
            elif found:
                box, sides, ground = found
                look["margin-left"] = extras.pt(box[0] + FRAME_ROOM - frame.left)
                look["margin-right"] = extras.pt(frame.right - box[2] + FRAME_ROOM)
            else:
                sides, ground = None, self.behind([line], frame.left, frame.right, number)
                end, begin = max(w.x1 for w in line.words), min(w.x0 for w in line.words)
                if end > frame.right + 3 and begin > self.reader.pages[number].width / 2:  # a page number further out than the text
                    look["margin-right"] = extras.pt(frame.right - end)
                for side, ((x0, _, x1, _), colour, size) in self.head_rules.get(id(line), {}).items():
                    sides = {**(sides or {}), side: extras.edge("single", size, colour)}
                    look["margin-left"], look["margin-right"] = extras.pt(x0 - frame.left), extras.pt(frame.right - x1)
            if ground:
                look["background-color"] = ground
            text = extras.css(look)
            out.append(extras.head_look(extras.framed(text, sides) if sides else text, frame.right - frame.left, True))
        return out

    def head_marks(self, w):
        """The marks, as extras.marked takes them, of a word in a header or footer."""
        look = self.letters(w, {})
        if w.look & pdf_annots.UNDER:
            look = extras.joined(look, "text-decoration:underline")
        links = [link for *_, link in w.link] if isinstance(w.link, list) else [w.link]
        link = next((to for to in links if isinstance(to, str) and to), None)
        return frozenset([name for name, on in (("strong", w.bold), ("emphasis", w.italic), ("strikethrough", w.look & pdf_annots.STRUCK),
                                                (w.raised, w.raised in ("sup", "sub"))) if on] + [("look", look)] * bool(look) + [("link", link)] * bool(link))

    # ---------- letters ----------
    def family(self, w):
        if w.face not in self.names:
            self.names[w.face] = family(w.face, self.kinds.get(w.face, 0)) if w.face else None
        return self.names[w.face]

    @staticmethod
    def larger(w):
        """How much larger the letters of a typewriter must be to be as wide as those of a font without a name, see PdfReader.even_fonts()."""
        m = re.match(r"Mono (0\.\d+)$", w.face or "")
        return min(1.5, float(m[1]) / 0.6) if m else 1

    def begin(self, flow):
        """Look at the whole text: its usual font, size and colour, and where it stands on the pages."""
        fonts, sizes = Counter(), Counter()
        for page in self.reader.pages:
            for item in page.items:
                for w in item.words if item.kind == "line" else [w for row in item.rows[1] for c in row.values() for w in c[1] if w] \
                        if item.kind == "table" and item.rows else ():
                    fonts[self.family(w)] += len(w.text)
                    sizes[round(w.size * 2) / 2] += len(w.text)
        unnamed = fonts.pop(None, 0)
        if unnamed > fonts["Courier New"]:  # only the typewriter was known among fonts without names: the text itself is in another one
            del fonts["Courier New"]
        self.font = max(fonts, key=fonts.get, default="Arial")
        self.size = max(sizes, key=sizes.get, default=11)
        self.find_lines(flow)
        self.free_strips()
        self.measure()
        self.find_places(flow)
        self.find_rest(flow)
        for part in flow:
            lines = self.lines_of(part)
            if lines and DOTTED.search(lines[-1].text):
                self.set_leader(lines[-1])

    def set_leader(self, line):
        """In a line of a table of contents, the dots before the page number become a tab stop."""
        words = line.words
        dots = [n for n, w in enumerate(words) if re.search(r"\.\s?\.|…|\.$", w.text) and DOTTED.search("".join(x.text for x in words[n:]))]
        # the first dot can belong to the word before, as in "(2014). . . . 12"
        first = next((n for n in dots if re.search(r"\.\s?\.|…|^\.$", words[n].text)), dots[-1] if dots else None)
        if first is None:
            return
        last = max(n for n, w in enumerate(words) if re.search(r"\.|…", w.text))
        w, ends = words[first], words[last]
        m, number = re.match(r"(.*?)[.…][.…\s]*(\w*)$", w.text), re.search(r"\w*$", ends.text)[0]
        kept = words[:first]
        link = w.link[0][2] if isinstance(w.link, list) and w.link else w.link
        end = max(x.x1 for x in words)
        if m and m[1].strip():
            w.text, w.space, w.link, w.edges = m[1].rstrip(), False, link, None
            kept.append(w)
        elif kept:
            kept[-1].space = False
        rest = words[last + 1:]
        if number:
            made = copy.copy(ends)
            made.text, made.edges, made.link, made.marks = number, None, link, None
            made.x0 = made.x1 - 0.55 * made.size * len(number)
            rest = [made, *rest]
        if kept and rest:
            self.leads[id(rest[0])] = end
            self.tabs.add(id(rest[0]))
            line.words = kept + rest

    def body_style(self):
        return f"font-family:{self.font};font-size:{extras.pt(self.size)}"

    def usual(self, lines):
        """What the words of these lines are set beside: the colour behind the line of each of them."""
        if self.in_table:
            return {}
        out = {}
        for line in lines:
            whole = self.ground(line)
            out.update(dict.fromkeys(map(id, line.words), whole) if whole else self.word_grounds(line))
        return out

    def word_grounds(self, line):
        """{id of a word: the colour behind it} for the words of a line that stand on a coloured ground of their own."""
        out, middle = {}, line.y + 0.3 * line.size
        for (x0, y0, x1, y1), colour in self.at_height(line.page, "fills", middle):
            if not (y0 < middle < y1 and y1 - y0 < 2.2 * line.size):
                continue
            on = [w for w in line.words if x0 - 2 < w.x0 and w.x1 < x1 + 2]
            if on and on[0].x0 - x0 < 1.2 * line.size and x1 - on[-1].x1 < 1.2 * line.size:
                out.update(dict.fromkeys(map(id, on), colour if colour != "#ffffff" else None))
        return out

    in_table = False

    def ground(self, line):
        """The colour of a bar that lies just behind the words of a line, or None."""
        if id(line) not in self.grounds:
            found, middle = None, line.y + 0.3 * line.size
            for (x0, y0, x1, y1), colour in self.at_height(line.page, "fills", middle):
                if y0 < middle < y1 and y1 - y0 < 2.2 * line.size and x0 - 2 < line.x0 and line.x1 < x1 + 2:
                    found = colour if line.x0 - x0 < 1.2 * line.size and x1 - line.x1 < 1.2 * line.size else None
            self.grounds[id(line)] = found if found != "#ffffff" else None
        return self.grounds[id(line)]

    def letters(self, w, usual):
        """The style of a word, as far as it is not that of the whole text."""
        found = {}
        font, size = self.family(w), round(w.size * self.larger(w) * 2) / 2
        if font and font != self.font:
            found["font-family"] = font
        if size != self.size and not w.raised and 2 <= size <= 200:
            found["font-size"] = extras.pt(size)
        if w.paint and w.paint != "#000000":
            found["color"] = w.paint
        elif id(w) in self.inked:
            found["color"] = "#010101"  # told in full, as word processors else choose white where they think it is better
        if (usual or {}).get(id(w)):
            found["background-color"] = usual[id(w)]
            found.setdefault("color", w.paint or "#000000")  # word processors choose white where they think it is better
        return extras.css(found)

    def heading(self, lines):
        """The style of the letters of a heading, told in full, and the coloured bar on which it stands."""
        words = [w for line in lines for w in line.words]
        total = sum(len(w.text) for w in words) or 1

        def most(values):
            found = Counter()
            for w, value in zip(words, values):
                found[value] += len(w.text)
            return found.most_common(1)[0][0]
        font, size, paint = most(map(self.family, words)), most([round(w.size * self.larger(w) * 2) / 2 for w in words]), most([w.paint for w in words])
        look = {"color": paint or "#000000", "font-family": font or self.font, "font-size": extras.pt(size),
                "font-weight": "bold" if sum(len(w.text) for w in words if w.bold) > total / 2 else "normal",
                "font-style": "italic" if sum(len(w.text) for w in words if w.italic) > total / 2 else "normal"}
        if all(w.look & pdf_annots.UNDER for w in words):
            look["text-decoration"] = "underline"
        ground = self.ground(lines[0])
        if ground:
            look["background-color"] = ground
        left, right = self.box(lines[0])
        if not ground and (self.framed(lines[0].page, lines) or self.bar_frame(lines, left, right)):
            return extras.css(look)  # paragraph() tells the rest
        bar = self.bar(lines[0]) if len(lines) == 1 and not ground else None
        if not bar or bar[2] - bar[0] < 0.6 * (right - left) and bar[3] - bar[1] < 2.2 * lines[0].size:
            paper = self.paper_colours.get(lines[0].page)
            return extras.css({**look, "background-color": paper} if paper and not ground else look)
        room = (bar[3] - bar[1] - 1.2 * lines[0].size) / 2
        line = extras.edge("single", max(0.5, min(room, 12)), bar[4])
        return extras.framed(extras.css({**look, "background-color": bar[4]}), {"top": line, "bottom": line})

    # ---------- the pages ----------
    @staticmethod
    def lines_of(part):
        return part[2] if part[0] == "head" else part[1] if part[0] == "text" else []

    def measure(self):
        """Find the edges of the text on each page, and its columns."""
        reader, self.frames, self.short_of = self.reader, {}, {}
        sizes = defaultdict(list)
        emptied = {part.page for part in self.last_parts.values()}  # pages whose tables were joined to one that begins before
        for n, page in enumerate(reader.pages):
            if page.items or n in emptied:
                sizes[round(page.width), round(page.height)].append(n)
        for (width, height), numbers in sizes.items():
            edges = {}
            for n in numbers:
                text = [i for i in reader.pages[n].items if i.kind in ("line", "table")]
                if text:
                    drawn = self.drawn_edges(n, text)
                    edges[n] = (min(i.x0 for i in text), max(i.x1 for i in text), max([i.top for i in text] + [y for y in drawn if y > text[0].bottom]),
                                min([i.bottom for i in text] + [y for y in drawn if y < text[-1].top]),
                                sum(len(i.text) if i.kind == "line" else 300 for i in text))
            if edges:
                left, right = (common([(e[k], e[4]) for e in edges.values()], 3) for k in (0, 1))
                right = max([right] + [e[1] for e in edges.values() if e[1] < right + 20])
                top = max(e[2] for e in edges.values())
                bottom = min(e[3] for e in edges.values())
            else:
                left, right, top, bottom = 56, width - 56, height - 56, 56
            if right < 0.6 * width:  # only short lines
                right = max(right, width - max(left, 36))
            header, footer = self.running_places(numbers, height)
            if header:
                top = min(top, height - header - self.head_room)
            room = max(footer + self.foot_room if footer else 18, min(bottom - 1.5 * self.size, 0.12 * height))
            if not footer and bottom < 30:  # the text goes on almost to the edge of the paper: its last lines must stay on the page
                room = 8
            for n in numbers:
                frame = self.frames[n] = Frame()
                page, own = reader.pages[n], edges.get(n)
                frame.left, frame.right, frame.top, frame.bottom = left, right, top, min(bottom, room + 1.5 * self.size)
                if own and abs(own[0] - left) > 3 and own[4] > 800 and own[1] - own[0] > 0.8 * (right - left):
                    frame.left, frame.right = own[0], own[0] + right - left  # left and right pages
                outer = [i for i in page.items if i.x0 < frame.left - 6 or i.top > top + 6]
                frame.own = False
                margins = [left, max(width - right, 12), height - top, room]
                if outer:
                    frame.own = True
                    frame.left = max(0, min(frame.left, min(i.x0 for i in page.items)))
                    frame.top = min(height, max([i.top for i in page.items] + self.drawn_edges(n, page.items)))
                    frame.bottom = min(frame.bottom, min(i.bottom for i in page.items))
                    margins = [frame.left, max(width - right, 12), max(0, height - frame.top - 2), max(min(room, 12), min(room, frame.bottom - 12))]
                ends = (reader.running or {}).get(n, ((), ())) if frame.own else (True, True)
                frame.paper = [width, height, *margins, ends[0] and header or min(margins[2], 36) / 2,
                               ends[1] and footer or min(margins[3], 36) / 2]
                self.short_of[n] = 24 - min((i.bottom for i in page.items), default=99) + max(margins[3], 18 if own else 0)
                self.short_of[n] += 0.35 * sum(len(i.rows[1]) for i in page.items if i.kind == "table" and i.rows)  # their lines take room
                frame.cut, frame.gap = self.find_cut(page.items, frame), None
        known = [f.cut for f in self.frames.values() if f.cut]
        for n, frame in self.frames.items():  # a page whose second column is empty
            near = [self.frames[m].cut for m in (n - 1, n + 1) if m in self.frames and self.frames[m].cut]
            if known and near and not frame.cut and all(i.x1 < near[0] + 2 for i in reader.pages[n].items):
                frame.cut = near[0]
        usual = median(known) if len(known) > 2 and max(known) - min(known) < 20 else None
        for n, frame in self.frames.items() if usual else ():  # one with few lines and large tables beside each other
            items = [i for i in reader.pages[n].items if i.kind in ("line", "table")]
            over = sum(1 for i in items if i.x0 < usual - 6 and i.x1 > usual + 6)
            sides = [[i for i in items if i.x1 < usual + 2], [i for i in items if i.x0 > usual - 2]]
            if over <= 0.1 * len(items) and min(map(len, sides)) > 2 and len(sides[0]) + len(sides[1]) + over == len(items) and \
                    min(max(i.x1 - i.x0 for i in side) for side in sides) > 0.3 * (frame.right - frame.left):
                frame.cut = usual
        gaps = {n: self.gap_of(reader.pages[n].items, frame) for n, frame in self.frames.items() if frame.cut}
        usual = median(gaps.values()) if gaps else 0
        for n, gap in gaps.items():
            self.frames[n].gap = round(usual if abs(gap - usual) < 4 else gap)

    def drawn_edges(self, n, items):
        """The heights of the lines on a page that stand by themselves, and of the frames round some of its items."""
        out = [line[0][1] for line in self.free.get(n, ())]
        for box, *_ in self.boxes.get(n, ())[:MOST_FRAMES]:
            if any(inside_of((i.x0, i.bottom + 3, i.x1, i.top - 3), box, 2) for i in items):
                out += [box[1], box[3]]
        return out

    def give_back(self):
        """Words at the top or foot of a page that stand beside something of the text, as on a cover, belong to the page."""
        for n, ends in (self.reader.running or {}).items():
            items = self.reader.pages[n].items
            kept = []
            for end, levels in enumerate(ends):
                beside = [v for v in levels if re.search(r"[^\W\d_]{3}", v.text) and
                          any(i.bottom < v.y + 0.3 * v.size < i.top or (i.bottom < v.y if end else i.top > v.y + v.size) for i in items)]
                for level in beside:
                    at = next((k for k, i in enumerate(items) if i.top < level.y), len(items))
                    items[at:at] = level.lines
                kept.append([v for v in levels if not any(v is b for b in beside)])
            self.reader.running[n] = tuple(kept)

    def take_strips(self):
        """Narrow pictures in the left or right margin decorate the page: no words belong to them, and they take no room from the text."""
        for n, page in enumerate(self.reader.pages):
            text = [i for i in page.items if i.kind in ("line", "table")]
            if not text:
                continue
            left, right = min(i.x0 for i in text), max(i.x1 for i in text)
            found = [i for i in page.items if i.kind == "picture" and i.data and i.x1 - i.x0 < 0.12 * page.width and
                     (i.x1 < left + 2 or i.x0 > right - 2) and not getattr(i, "before", None) and not getattr(i, "after", None)]
            if found:
                self.strips[n] = found
        if len(self.strips) > MOST_STRIPS:
            self.strips = {}
        for n in self.strips:
            self.reader.pages[n].items = [i for i in self.reader.pages[n].items if not any(i is f for f in self.strips[n])]
        self.colour_sheets()

    page_marks = {}  # page -> the same as floats, for what stands in its margin

    def free_strips(self):
        """If the margins change on most pages, as with an index on the right ones, their pictures hang in the text, as a header for
        each page would tear the text apart."""
        count, self.page_marks = len(self.reader.pages), {}
        places = [tuple((round(s.x0), round(s.bottom)) for s in self.strips.get(n, ())[n in self.paper_colours:]) for n in range(count)]
        if sum(1 for a, b in zip(places, places[1:]) if a != b) > max(10, 0.2 * count):
            for n in list(self.strips):
                colour, sheet = n in self.paper_colours, self.reader.pages[n]
                self.page_marks[n] = [(s.data, "", s.x1 - s.x0, s.top - s.bottom, s.x0, sheet.height - s.top) for s in self.strips[n][colour:]]
                self.strips[n] = self.strips[n][:colour]

    paper_colours = {}  # page -> its colour, if it is not white

    def colour_sheets(self):
        """Pages whose whole paper has a colour show it as a picture behind the text, which hangs in their header; so do lines and
        coloured bands from the top of a page to its end."""
        from PIL import Image

        from pdf_to_fb2 import Area
        self.paper_colours = {}
        for n, page in enumerate(self.reader.pages):
            if self.papers.get(n, "#ffffff") != "#ffffff" and any(i.kind in ("line", "table") for i in page.items):
                self.paper_colours[n] = self.papers[n]
        if len(self.strips.keys() | self.paper_colours.keys()) > MOST_STRIPS:
            self.paper_colours = {}
        for n, page in enumerate(self.reader.pages):
            found = [(box, colour) for box, colour in self.fills.get(n, ()) if colour != "#ffffff" and box[2] - box[0] < 0.25 * page.width]
            if len(self.rules.get(n, ())) < 300 and not any(i.kind == "table" and i.top - i.bottom > 0.7 * page.height for i in page.items):
                sides = [x for box, *_ in self.boxes.get(n, ()) for x in (box[0], box[2])]  # frames one under another make no line
                found += [((x - max(size, 1.02) / 2, low, x + max(size, 1.02) / 2, high), colour) for (x, low, _, high), colour, size in self.merged(n, True)
                          if not any(abs(x - side) < 2 for side in sides)]
            found = [(box, colour) for box, colour in found if min(box[3], page.height) - max(box[1], 0) > 0.85 * page.height]
            if n in self.paper_colours:
                found.append(((0, 0, page.width, page.height), self.paper_colours[n]))
            if len(found) > 4 or not any(i.kind in ("line", "table") for i in page.items) or n not in self.strips and len(self.strips) >= MOST_STRIPS:
                continue
            for (x0, y0, x1, y1), colour in found:
                out = io.BytesIO()
                Image.new("RGB", (4, 4), colour).save(out, "PNG")
                box = x0, max(y0, 0), x1, min(y1, page.height)
                self.strips[n] = [Area("picture", box, n, self.reader.pictures.add(out.getvalue(), "picture")), *self.strips.get(n, ())]

    def part_blocks(self):
        """Put the blocks of a page that stand side by side, as the sender and the address of a letter, in order: one after the other."""
        every = [[i for i in page.items if i.kind == "line"] for page in self.reader.pages]
        if sum(1 for lines in every if has_columns(lines)) > 1:  # a brochure, no letter
            return
        for n, page in enumerate(self.reader.pages):
            lines = every[n]
            if not 3 < len(lines) < 80 or has_columns(lines) or any(getattr(i, "before", None) or getattr(i, "after", None) for i in page.items):
                continue
            framed = self.tables_in_frames(n)
            whole = {}  # id of a part of a line -> the line, which may hold words of two blocks
            pieces = []
            for item in page.items:
                parts = split_line(item) if item.kind == "line" else [item]
                whole.update({id(part): item for part in parts} if len(parts) > 1 else {})
                pieces += parts
            bands = []
            for item in sorted(pieces, key=lambda i: -shrunk(i)[1]):
                low, high = shrunk(item)
                if bands and high > bands[-1][0]:
                    bands[-1][0] = min(low, bands[-1][0])
                    bands[-1][1].append(item)
                else:
                    bands.append([low, [item]])
            order, k, parted = [], 0, False
            alone = []  # bands right above, which are in order already
            place = {id(i): m for m, i in enumerate(pieces)}
            while k < len(bands):
                group, last, gap = [*bands[k][1]], k, free_gap(bands[k][1], framed)
                m = k + 1
                while gap and m < min(len(bands), k + 60):
                    wider = group + [i for band in bands[last + 1:m + 1] for i in band[1]]
                    both = free_gap(wider, framed)
                    if not both or len(wider) > 60 or bands[m - 1][0] - max(shrunk(i)[1] for i in bands[m][1]) > 36:
                        break
                    if free_gap(bands[m][1], framed):
                        group, last, gap = wider, m, both
                    m += 1
                while gap and last > k and last + 1 < len(bands) and bands[last][0] - max(shrunk(i)[1] for i in bands[last + 1][1]) < 10:
                    wider = group + bands[last + 1][1]  # the last lines of the longer block
                    both = free_gap(wider, framed)
                    if not both or len(wider) > 60:
                        break
                    group, last, gap = wider, last + 1, both
                top = k
                while gap and last > k and alone and bands[alone[-1]][0] - max(shrunk(i)[1] for i in bands[top][1]) < 10:
                    wider = group + bands[alone[-1]][1]  # the first lines of the block that begins higher
                    both = free_gap(wider, framed)
                    if not both or len(wider) > 60:
                        break
                    group, gap, top = wider, both, alone.pop()
                    gone = set(map(id, joined_again([*bands[top][1]], whole)))
                    order = [i for i in order if id(i) not in gone]
                alone = [*alone, k] if last == k and not gap else []
                group.sort(key=lambda i: place[id(i)])
                if gap and len(group) > 2:
                    middle = sum(gap) / 2
                    sides = [[i for i in group if i.x1 < middle], [i for i in group if i.x0 > middle]]
                    following = next((i for band in bands[last + 1:last + 2] for i in sorted(band[1], key=lambda i: place[id(i)])), None)
                    if ([*sides[0], *sides[1]] != group or last > k) and are_blocks(*sides):
                        parted = True
                        for side in sides:
                            side[:] = joined_again(side, whole)
                            self.block(side, n)
                            order += side
                            self.reader.starts.update(i for i in side[:1] if i.kind == "line")
                        if following and following.kind == "line":
                            self.reader.starts.add(whole.get(id(following), following))
                        self.pairs[n, 999 + self.blocks_made] = n, 1000 + self.blocks_made
                    else:
                        order += joined_again(group, whole)
                else:
                    order += joined_again(group, whole)
                k = last + 1
            if parted:
                page.items = order

    def tables_in_frames(self, n):
        """The ids of the tables on a page that stand in a frame with some lines of text."""
        items, out = self.reader.pages[n].items, set()
        for box, *_ in self.boxes.get(n, ())[:MOST_FRAMES]:
            if any(i.kind == "line" and inside_of((i.x0, i.y, i.x1, i.y), box, 1) for i in items):
                out.update(id(i) for i in items if i.kind == "table" and inside_of((i.x0 + 2, i.bottom + 2, i.x1 - 2, i.top - 2), box, 2.5))
        return out

    def block(self, side, n):
        """Let the lines of a block know that it is a text column of its own."""
        side.sort(key=lambda i: -(i.top if i.kind != "line" else i.y))
        for k in range(len(side) - 1, 0, -1):  # one line whose halves stand far apart
            a, b = sorted(side[k - 1:k + 1], key=lambda i: i.x0)
            if a.kind == b.kind == "line" and abs(a.y - b.y) < 0.5 and a.x1 < b.x0 and abs(a.size - b.size) < 0.6:
                a.words += b.words
                a.settle()
                side[k - 1:k + 1] = [a]
        self.blocks_made += 1
        left, right = min(i.x0 for i in side), max(i.x1 for i in side)
        for item in side:
            item.column = n, 1000 + self.blocks_made
            if item.kind == "line":
                item.left, item.right = left, right

        ends = [line.x1 for line in side if line.kind == "line"]
        if len(ends) > 1 and sum(1 for x in ends if x > right - 0.08 * (right - left)) < 0.6 * len(ends):  # separate lines, no paragraph
            self.reader.starts.update(line for line in side if line.kind == "line")

    blocks_made = 0

    def with_strips(self, parts):
        """The parts of pdf_heads.parts_of(), divided so that each page shows the pictures in its margin, which stand in its header."""
        if not self.strips:
            return parts
        plain = {"at": 0, "new_page": True, "form": "", "start": None, "heads": [("header", "default", []), ("footer", "default", [])]}
        parts = [dict(part) for part in parts] or [plain]
        out, shown = [], ()
        for n, page in enumerate(self.reader.pages):
            own = next((part for part in reversed(parts) if part["at"] == n), None)
            logos = []
            for area in self.strips.get(n, ()):
                size, paper = (area.x1 - area.x0, area.top - area.bottom), self.frames[n].paper
                logos.append(extras.Logo.of(area.data, "", *size, *extras.logo_place(
                    paper[:6], size, ("page", "", area.x0), ("page", "", page.height - area.top), "")))
            logos = [logo for logo in logos if logo]
            key = tuple((round(logo.width), round(logo.height), logo.side, round(logo.x), round(logo.y), logo.id if len(logos) < 3 else "") for logo in logos)
            if not own and key == shown:
                continue
            shown = key
            part = own or next((part for part in reversed(parts) if part["at"] < n), plain)
            heads = [(kind, which, [*lines]) for kind, which, lines in part["heads"] if own or which != "first"]
            if not heads:
                heads = [(kind, which, [*lines]) for kind, which, lines in plain["heads"]]
            for kind, which, lines in heads:
                if kind == "header" and logos:
                    lines[:1] = [(lines[0][0], (*logos, *lines[0][1]))] if lines else [("", tuple(logos))]
            out.append({**part, "at": n, "heads": heads} if own else {**part, "at": n, "heads": heads, "start": None, "new_page": True})
        return out

    def running_places(self, numbers, height):
        """How far the headers and footers are from the edges of the page, or None."""
        running = self.reader.running or {}
        heads, feet = [], []
        for n in numbers:
            above, below = running.get(n, ((), ()))
            bars = [[self.head_bar(n, line, 0.5 * self.reader.pages[n].width) if line.words else None for line in lines] for lines in (above, below)]
            heads += [height - (bar[3] + 0.5 if bar else line.y + 0.75 * line.size) for line, bar in zip(above, bars[0])]
            feet += [bar[1] - 0.5 if bar else line.y - 0.25 * line.size for line, bar in zip(below, bars[1])]
        sizes = [line.size for n in numbers for line in running.get(n, ((), ()))[0]]
        rooms = [sorted(lines[0].y - lines[-1].y + 6 * any(self.framed(n, [line]) is not None for line in lines)
                        for n in numbers for lines in running.get(n, ((), ()))[end:end + 1] if lines) for end in (0, 1)]
        # A single page with a higher header makes room for it by itself.
        self.head_room, self.foot_room = (room[int(0.9 * (len(room) - 1))] if room else 0 for room in rooms)
        self.head_room += min(12, 1.25 * max(sizes, default=10) + 1)
        if any(w.text.strip() for n in numbers for line in running.get(n, ((), ()))[1] for w in line.words):
            self.foot_room += 12
        elif feet:  # A line that stands alone at the foot, see lines_of_heads(). It goes down a little: pages that need more lines than
            self.foot_room, feet = 4, [max(18, 0.5 * min(feet))]  # in the PDF file would else go on over a page that stays almost empty.
        return max(min(heads), 2) if heads else None, max(min(feet), 5) if feet else None

    def gap_of(self, items, frame):
        """Points between the two text columns of a page."""
        halves = [[i for i in items if i.kind in ("line", "table") and not self.crosses(i, frame) and (i.x0 < frame.cut) == left] for left in (True, False)]
        if not all(halves):
            return 35
        return max(8, min(min(i.x0 for i in halves[1]) - max(i.x1 for i in halves[0]), 72))

    def find_cut(self, items, frame):
        """The middle of the gap between two text columns on a page, or None."""
        lines = [i for i in items if i.kind in ("line", "table")]
        middle = (frame.left + frame.right) / 2
        wide = frame.right - frame.left
        some = sorted({round(i.x0) for i in lines if middle - 0.1 * wide < i.x0 < middle + 0.15 * wide})
        for x in some:
            left = [i for i in lines if i.x1 <= x - 4]
            right = [i for i in lines if i.x0 >= x - 1]
            if len(left) < 5 or len(right) < 4 or len(left) + len(right) < 0.6 * len(lines):
                continue
            sides = [(min(i.bottom for i in side), max(i.top for i in side)) for side in (left, right)]
            shared = min(sides[0][1], sides[1][1]) - max(sides[0][0], sides[1][0])
            full = [sum(1 for i in side if i.x1 - i.x0 > 0.6 * 0.47 * wide) / len(side) for side in (left, right)]
            if shared > 0.5 * min(b - a for a, b in sides) and min(full) > 0.5:
                return (max(i.x1 for i in left) + x) / 2
        return None

    def shape(self, item):
        """(paper of the page of item, number of its text columns, points between them or "")."""
        frame = self.frames[item.page]
        two = frame.cut and not self.crosses(item, frame)
        return tuple(frame.paper), 2 if two else 1, frame.gap if two else ""

    def crosses(self, item, frame):
        """True if item stands over both columns, or on a coloured bar that does."""
        x0, x1 = item.x0, item.x1
        bar = self.bar(item) if item.kind == "line" else None
        if bar:
            x0, x1 = min(x0, bar[0]), max(x1, bar[2])
        return x0 < frame.cut - 6 and x1 > frame.cut + 6

    def bar(self, line):
        """(x0, y0, x1, y1, colour) of a coloured bar with only this line on it that is much wider than the line, or None."""
        if id(line) not in self.bars:
            found, middle = None, line.y + 0.3 * line.size
            for (x0, y0, x1, y1), colour in self.at_height(line.page, "fills", middle):
                if y0 < middle < y1 and y1 - y0 < 5 * line.size and x0 - 2 < line.x0 and line.x1 < x1 + 2 and \
                        x1 - x0 > line.x1 - line.x0 + 2.4 * line.size and colour != "#ffffff":
                    found = x0, y0, x1, y1, colour
            self.bars[id(line)] = found
        return self.bars[id(line)]

    def box(self, item):
        """(left, right) of the column of the page in which item stands."""
        frame = self.frames[item.page]
        if not frame.cut or self.crosses(item, frame):
            return frame.left, frame.right
        half = [i for i in self.reader.pages[item.page].items if i.kind == "line" and not self.crosses(i, frame) and
                (i.x0 < frame.cut) == (item.x0 < frame.cut)]
        wide = (frame.right - frame.left - frame.gap) / 2  # as Word divides the page
        if abs(frame.left + wide + frame.gap / 2 - frame.cut) < frame.gap / 2:
            return (frame.left, frame.left + wide) if item.x0 < frame.cut else (frame.right - wide, frame.right)
        gap = 17.5
        if item.x0 < frame.cut:
            return min(frame.left, min((i.x0 for i in half), default=frame.left)), frame.cut - min(gap, frame.cut - max((i.x1 for i in half), default=frame.cut - gap))
        return common([(i.x0, len(i.text)) for i in half], 2) or frame.cut + gap, frame.right

    # ---------- paragraphs ----------
    def height(self, lines):
        """How high a line of the paragraph is."""
        size = lines[0].size
        gaps = [a.y - b.y for a, b in zip(lines, lines[1:]) if getattr(a, "column", 0) == getattr(b, "column", 0) and 0.8 * size < a.y - b.y < 3 * size]
        return median(gaps) if gaps else 1.2 * size

    def edges(self, part):
        """(top, bottom) of a part of the text: at its first and its last item."""
        lines = self.lines_of(part)
        if not lines:
            return part[-1].top, part[-1].bottom
        return lines[0].y - LOW * lines[0].size + self.height(lines), lines[-1].y - LOW * lines[-1].size

    def align(self, lines, left, right):
        """(alignment, indent from the left, of the first line, from the right) of the lines between left and right."""
        x0, x1 = [line.x0 for line in lines], [line.x1 for line in lines]
        middle, size = (left + right) / 2, lines[0].size
        if len(lines) == 1:
            if x0[0] - left > 0.8 * size and abs((x0[0] + x1[0]) / 2 - middle) < 2.5:
                return "center", 0, 0, 0
            if x0[0] - left > 0.25 * (right - left) and abs(x1[0] - right) < 3 or x0[0] - left > 20 and abs(x1[0] - right) < 1.5:
                return "right", 0, 0, 0
            return "left", x0[0] - left, 0, 0
        inner, body = x0[1:], x1[:-1]
        if max(x0) - min(x0) > 3 and max(abs((a + b) / 2 - middle) for a, b in zip(x0, x1)) < 4:
            return "center", 0, 0, 0
        centres = [(a + b) / 2 for a, b in zip(x0, x1)]
        if max(x0) - min(x0) > 3 and max(centres) - min(centres) < 2.5 and len(lines) > 2:
            return "center", max(0, min(x0) - left), 0, max(0, right - max(x1))
        if max(x1) - min(x1) < 2 and max(x0) - min(x0) > 6 and min(x0) - left > 0.1 * (right - left):
            return "right", max(0, min(x0) - left - 3) if right - max(x1) < 0.2 * (right - left) else 0, 0, max(0, right - max(x1))
        if max(x1) - min(x1) < 2 and len(inner) > 1 and max(inner) - min(inner) > 6 and right - max(x1) < 0.2 * (right - left):
            return "right", max(0, min(x0) - left - 3), 0, max(0, right - max(x1))
        edge = common([(x, 1) for x in inner], 1.5) if len(inner) > 2 else min(inner)
        even = len(body) > 1 and max(body) - min(body) < 2.5 or len(body) == 1 and abs(body[0] - right) < 1.5 and self.evenly
        last = right - max(x1)
        return "justify" if even else "left", edge - left, x0[0] - edge, last if last > 1.5 * size and even else 0

    evenly = True

    def paragraph(self, part, above):
        """The style of a paragraph or heading. above: the part before it in the same column of the same page, or None."""
        lines = self.lines_of(part)
        first = lines[0]
        here = [line for line in lines if line.column == first.column]
        left, right = whole = self.box(first)
        boxed = self.framed(first.page, here) or self.bar_frame(here, left, right)
        if boxed:
            left, right = boxed[0][0] + FRAME_ROOM, boxed[0][2] - FRAME_ROOM
        align, inside, start, short = self.align(here, left, right)
        look = {"text-align": align, "margin-top": extras.pt(self.room_above(part, above)), "margin-bottom": "0pt",
                "line-height": extras.pt(max(4, min(self.height(here), 200)))}
        if align == "left" and short == 0:
            short = self.short_by(here, right)
        for name, value in (("margin-left", inside), ("text-indent", start), ("margin-right", short)):
            if abs(value) >= 1:
                look[name] = extras.pt(value)
        look.update(self.ground_of(here, left, right))
        if boxed and boxed[2]:
            look["background-color"] = boxed[2]
        stops = self.stops(here, left)
        if boxed:
            for name, more in (("margin-left", left - whole[0]), ("margin-right", whole[1] - right)):
                look[name] = extras.pt(extras.length(look, name) + more)
            look.update(self.frame_look(here, boxed[0], boxed[1], inside if align in ("left", "justify") else 0))
            look["margin-top"] = extras.pt(max(0, extras.length(look, "margin-top") - float(look["border-room"].split()[0])))
            stops = ()
        if stops:
            look["tab-stops"] = ",".join(stops)
            if look["text-align"] == "justify" and any(stop.endswith(".") for stop in stops):
                look["text-align"] = "left"
            if len(here) == 1:
                look["text-align"] = "left"
                look["margin-left"] = extras.pt(here[0].x0 - left)
        return look

    def ground_of(self, lines, left, right):
        """What the coloured ground behind a whole paragraph between left and right adds to its look."""
        bar = self.bar(lines[0]) if len(lines) == 1 else None
        if bar and (bar[0] > left + 6 or bar[2] < right - 6):
            return self.on_bar(lines[0], bar, left, right)
        ground = bar[4] if bar else self.behind(lines, left, right)
        return {"background-color": ground} if ground else {}

    @staticmethod
    def on_bar(line, bar, left, right):
        """The look of a paragraph of one line, between left and right, on a coloured bar that is shorter than the text column."""
        middle = abs(line.x0 + line.x1 - bar[0] - bar[2]) < 5
        inside = line.x0 - bar[0]
        return {"background-color": bar[4], "margin-left": extras.pt(max(0, bar[0] - left)), "margin-right": extras.pt(max(0, right - bar[2])),
                "text-align": "center" if middle else "left", "text-indent": extras.pt(0 if middle or inside < 1 else inside)}

    @staticmethod
    def short_by(lines, right):
        """How much earlier than usual the lines of a paragraph end: where the next word had room on its line."""
        if len(lines) < 2:
            return 0
        most = max(line.x1 for line in lines)
        need = min(line.words[0].x1 - line.words[0].x0 for line in lines[1:])
        return right - most - max(2, min(0.45 * need, 12)) if right - most > need + 6 else 0  # other letters can be a little wider

    def behind(self, lines, left, right, page=None):
        """The colour behind a whole paragraph."""
        found, words = None, [w for n in lines for w in n.words]
        first, last = min(w.x0 for w in words), max(w.x1 for w in words)
        for (x0, y0, x1, y1), colour in self.at_height(lines[0].page if page is None else page, "fills", lines[0].y + 0.3 * lines[0].size):
            if x0 - 2 < first and last < x1 + 2 and all(
                    y0 < n.y + 0.3 * n.size < y1 for n in lines) and x1 - x0 > 0.6 * (right - left):
                found = colour
        found = found or page is None and self.paper_colours.get(lines[0].page) or None
        return found if found != "#ffffff" and (page is not None or not self.ground(lines[0])) else None

    def foot(self, part):
        """The same as the second of edges(), with the lower line of a frame round the paragraph or the edge of its bar."""
        lines, low = self.lines_of(part), self.edges(part)[1]
        if part[0] not in ("text", "head") or not lines:
            return low
        here = [line for line in lines if line.column == lines[0].column]
        boxed = self.framed(here[0].page, here) or self.bar_frame(here, *self.box(here[0]))
        return min(low, boxed[0][1]) if boxed and low - boxed[0][1] < 31 and here[-1] is lines[-1] else low

    def room_above(self, part, above):
        """Points between the paragraph and what stands above it."""
        first = part[-1][0] if isinstance(part[-1], list) else part[-1]
        top = self.edges(part)[0]
        if above is None:
            return max(0, min(self.frames[first.page].top - top, 400)) if self.at_top else 0
        end = self.end_of(above)
        room = min((self.foot(above) if end is above[-1] or isinstance(above[-1], list) else end.bottom) - top, 400)
        need = self.short_of.get(first.page, 0) + max(0, min(-room, 24)) * (end.page == first.page)
        self.short_of[first.page] = need  # what stands a little beside and above the end of the last part comes under it here
        room = max(0, room)
        if need > 0 and room > 8:  # the letters of Word can be a little higher, and nothing may go over to the next page
            less = min(need, 0.4 * room)
            self.short_of[first.page] = need - less
            room -= less
        return room

    last_parts = {}  # id of a table that goes on over several pages: its last part

    def end_of(self, part):
        """The line or area with which a part of the text ends."""
        end = part[-1][-1] if isinstance(part[-1], list) else part[-1]
        return self.last_parts.get(id(end), end)

    at_top = False

    def ends_here(self, line, after):
        """True if the next line of a heading begins a line of its own: its first word had room on the line before."""
        left, right = self.box(line)
        word = after.words[0]
        return right - left - (line.x1 - line.x0) > 1.5 * (word.x1 - word.x0) + 2 * line.size

    def find_places(self, flow):
        """Find the words that begin at the same place on neighbouring lines, as after the colons of opening hours: there stand tabs."""
        self.placed = set()
        rows = defaultdict(list)  # (page, text column) -> lines that are a paragraph of their own
        for part in flow:
            lines = self.lines_of(part)
            if part[0] == "text" and len(lines) == 1:
                rows[lines[0].page, getattr(lines[0], "column", None)].append(lines[0])
        for lines in rows.values():
            lines.sort(key=lambda line: -line.y)
            wide = [[(a, b) for a, b in zip(line.words, line.words[1:]) if b.x0 - a.x1 > 0.7 * line.size] for line in lines]
            for n, line in enumerate(lines):
                for _, b in wide[n]:
                    near = [(c, d) for m in range(max(0, n - 4), min(len(lines), n + 5)) if m != n and abs(lines[m].y - line.y) < 2 * line.size * abs(m - n) and
                            abs(lines[m].size - line.size) < 1 for c, d in wide[m] if abs(d.x0 - b.x0) < 0.7]
                    if len(near) > 1 or near and len(wide[n]) == 1:
                        self.placed.add(id(b))

    def spaces(self, lines, line, k):
        """How many spaces stand before the word number k of a line: several where it is further away than the others."""
        a, b = line.words[k - 1:k + 1]
        gap, size = b.x0 - a.x1, min(a.size, b.size)
        if gap < 0.5 * size or size <= 0 or id(b) in self.leads:
            return 1
        gaps = sorted(d.x0 - c.x1 for c, d in zip(line.words, line.words[1:]))
        if self.family(b) == "Courier New":  # the spaces of a typewriter are as wide as its letters
            return max(1, min(round(gap / (0.6 * size * self.larger(b))), 30))
        usual = min(0.3 * size, max(gaps[len(gaps) // 2], 0.2 * size)) if len(gaps) > 2 else 0.28 * size
        if len(lines) > 1 and len(gaps) > 2 and gaps[len(gaps) // 2] > 0.36 * size:  # the spaces of the line are stretched
            return 1
        return max(1, min(round(gap / max(usual, 0.2 * size)), 30))

    def stops(self, lines, left):
        """The tab stops of a line with words that stand far apart; the tabs are noted for PdfReader.runs()."""
        out = []
        for line in lines:
            for a, b in zip(line.words, line.words[1:]):
                if id(b) in self.leads:
                    out.append(f"{max(1, self.leads[id(b)] - left):.1f}r.")
                    continue
                sign = line is lines[0] and a is line.words[0] and SIGNS.match(a.text) and b.x0 - a.x1 > 0.45 * line.size
                sign = sign or line is lines[0] and a is line.words[0] and a.text[:1].isdigit() and b.x0 - a.x1 > 0.9 * line.size
                if (sign or id(b) in self.placed or b.x0 - a.x1 > 2.2 * line.size and line is lines[-1]) and len(out) < 20:
                    self.tabs.add(id(b))
                    stop = f"{max(1, b.x0 - left):.1f}l"
                    if stop not in out:
                        out.append(stop)
        return out

    # ---------- tables ----------
    def table(self, area):
        """[(part of the table that had the row, [y of the rows of this part, None where nobody knows], number of the row in it)] for
        all rows of a table, which can go on over several pages or columns."""
        found, held = [], []
        for row in area.rows[1]:
            part = self.parts_of_rows.get(id(row), held[-1][0] if held else area)
            if not held or held[-1][0] is not part:
                held.append((part, []))
            held[-1][1].append(row)
        for number, (part, rows) in enumerate(held):
            ys = self.levels(part, rows)
            if number and ys[0] is None:  # a row that the end of a page cut has the height of its text
                ys.near[0] = None
            if number + 1 < len(held) and ys[-1] is None:
                ys.near[-1] = None
            for n, row in enumerate(rows):
                if self.words_in(row) != self.words_of_rows.get(id(row), self.words_in(row)):
                    ys.near[n] = ys.near[n + 1] = None
            found += [(part, ys, n) for n in range(len(rows))]
        return found

    words_of_rows = {}  # id of a row: how many words it had before the rest of it from the next page was added

    @staticmethod
    def words_in(row):
        return sum(len(cell[1]) for cell in row.values())

    parts_of_rows = {}  # id of a row of a table that goes on: the part to which it belongs

    def levels(self, area, rows):
        """[y of the rows, None where nobody knows] of a part of a table."""
        box = area.x0 - 3, area.bottom - 3, area.x1 + 3, area.top + 3
        levels = [(b[1] + b[3]) / 2 for b, _, _ in self.rules.get(area.page, ()) if b[3] - b[1] < 2.5 < b[2] - b[0] and
                  b[0] < box[2] and b[2] > box[0] and box[1] < b[1] < box[3]]
        for (x0, y0, x1, y1), _ in self.fills.get(area.page, ()):
            if x0 < box[2] and x1 > box[0] and x1 - x0 > 0.15 * (area.x1 - area.x0):
                levels += [y for y in (y0, y1) if box[1] < y < box[3]]
        levels.sort()
        ys, last = [None] * (len(rows) + 1), None
        held = [[w for cell in row.values() if len(cell) < 3 or cell[2] < 2 for w in cell[1] if w] for row in rows]
        middles = [(max(w.y + 0.3 * w.size for w in words), min(w.y + 0.3 * w.size for w in words)) if words else None for words in held]
        for n, words in enumerate(held):
            if not words:
                continue
            top, low = max(w.y + 0.6 * w.size for w in words), min(w.y - 0.05 * w.size for w in words)
            up, down = min((y for y in levels if y > top), default=None), max((y for y in levels if y < low), default=None)
            over = next((m for m in reversed(middles[:n]) if m), None)
            under = next((m for m in middles[n + 1:] if m), None)
            if up is not None and over and up > over[1]:  # no line parts this row from the one above
                up = None
            if down is not None and under and down < under[0]:
                down = None
            if up is not None and (last is None or up <= last + 1):
                ys[n] = up
            if down is not None:
                ys[n + 1] = last = down
        for n in range(1, len(rows)):  # the same line, found from both sides
            if ys[n] is not None and ys[n - 1] is not None and ys[n] >= ys[n - 1]:
                ys[n] = None
        ys = Levels(ys)
        reach = [(max(w.y + 0.75 * w.size for w in words), min(w.y - 0.2 * w.size for w in words)) if words else None for words in held]
        ys.near = [*ys]
        for n, y in enumerate(ys):
            above, under = reach[n - 1] if n else (None, area.top + 1), reach[n] if n < len(rows) else (area.bottom - 1, None)
            if y is None and above and under:
                ys.near[n] = (above[1] + under[0]) / 2
        return ys

    in_ledger = False  # the table that is written has the entries of a statement

    @staticmethod
    def pitches(rows, heights, places):
        """The heights of the rows of a table without lines: as far as each stands from the next. places: as table() gives them."""
        parts = [id(ys) for _, ys, _ in places]
        levels = [ys[n] if ys[n] is not None else max((w.y + (1.2 - LOW) * w.size for cell in row.values() for w in cell[1] if w), default=None)
                  for row, (_, ys, n) in zip(rows, places)]
        return [high or (a - b if None not in (a, b) and 2 < a - b < 200 and here == there else None) for high, a, b, here, there in
                zip(heights, levels, [*levels[1:], None], parts, [*parts[1:], None])]

    @staticmethod
    def heights(levels):
        out = []
        for _, ys, n in levels:
            a, b = ys[n:n + 2]
            if (a is None) != (b is None) and None not in ys.near[n:n + 2] and ys.near[n] - ys.near[n + 1] > 30:
                a, b = ys.near[n:n + 2]  # an empty stretch over or under the text
            out.append(a - b if a is not None and b is not None and 2 < a - b < 600 else None)
        return out

    around_box = None  # the frame in which the table stands that is being written

    def of_box(self, line):
        """True if a line is a side of the frame round the table, which the table does not need again."""
        box = self.around_box
        if not box:
            return False
        x, y, upright = (line[0] + line[2]) / 2, (line[1] + line[3]) / 2, line[2] - line[0] < line[3] - line[1]
        return min(abs(x - box[0]), abs(x - box[2])) < 1.5 if upright else min(abs(y - box[1]), abs(y - box[3])) < 1.5

    def cell(self, whole, levels, number, high, x0, x1, lines):
        """(background, lines at its sides, place of the text) of a cell."""
        area, ys, row = levels[number]
        x0, x1 = x0 + area.x0 - whole.x0, x1 + area.x0 - whole.x0
        top, low = ys[row], ys[min(row + high, len(ys) - 1)]
        text = (max(n.top for n in lines), min(n.bottom for n in lines)) if lines else None
        if top is None and text:
            top = text[0] + 1
        if low is None and text:
            low = text[1] - 1
        if not text:
            top, low = (near if exact is None else exact for exact, near in ((top, ys.near[row]), (low, ys.near[min(row + high, len(ys) - 1)])))
        if top is None or low is None or top <= low:
            return None, {}, None
        x, y, ground = (x0 + x1) / 2, (top + low) / 2, None
        for (a, b, c, d), colour in self.at_height(area.page, "fills", y):
            if a < x < c and b < y < d and min(c, x1) - max(a, x0) > 0.5 * (x1 - x0) and min(d, top) - max(b, low) > 0.5 * (top - low):
                ground = colour
        sides, near = {}, defaultdict(list)
        for side, place in (("top", top), ("bottom", low)):
            for (a, b, c, d), colour, size in self.at_height(area.page, "rules", place, 8):
                if d - b < 2.5 < c - a and min(c, x1) - max(a, x0) > 0.6 * (x1 - x0):
                    if abs((b + d) / 2 - place) < 6 and not self.of_box((a, b, c, d)):
                        near[side].append(((a, b, c, d), colour, size))
        for side, place in (("top", top), ("bottom", low)):
            outer = row == 0 if side == "top" else row + high >= len(ys) - 1  # where a line can be only that of the table
            if found := together(near[side], place, 1, 5 if outer else 2.5):
                sides[side] = joined_line(found, False)
        for side, place in (("left", x0), ("right", x1)):
            parts = together([((a, max(b, low), c, min(d, top)), colour, size) for (a, b, c, d), colour, size in self.index(area.page, "rules", "across", place, place, 8)
                              if c - a < 2.5 < d - b and abs((a + c) / 2 - place) < 6 and min(d, top) > max(b, low) and not self.of_box((a, b, c, d))], place, 0, 3.5)
            if sum(box[3] - box[1] for box, _, _ in parts) > 0.6 * (top - low):
                sides[side] = joined_line([part for part in parts if part[0][3] - part[0][1] > 2.5] or parts[:1], True)
        place = None
        if text and ys[row] is not None and ys[min(row + high, len(ys) - 1)] is not None:
            above, below = top - text[0], text[1] - low
            place = None if above < 0.4 * lines[0].size < below - 4 else "center" if abs(above - below) < 0.5 * lines[0].size + 0.1 * (top - low) else "bottom" if above > below else None
        return ground if ground != "#ffffff" else None, sides, place

    row_top = None  # the height of the line over the row that is being written if no line is known under it

    row_step = None  # how far it is from the row that is being written to the next one, if no line parts them

    def cell_paragraph(self, lines, above, left, right):
        """The style of a paragraph in a cell between left and right."""
        align, inside, start, short = self.align(lines, left + self.cell_room, right - self.cell_room)
        if align == "left" and len(lines) == 1 and inside > 5 and right - self.cell_room - lines[0].x1 < 1.5:
            align, inside = "right", 0
        high, after = self.height(lines), 0
        if above and len(lines) == 1 and abs(above[-1].size - lines[0].size) < 0.1 and lines[0].size < above[-1].y - lines[0].y < high:
            high = above[-1].y - lines[0].y
        if align == "right" and len(lines) > 1:
            after = short
        if self.in_ledger and len(lines) == 1 and pdf_ledger.AMOUNT.fullmatch(lines[0].text):
            align, inside, start, after = "right", 0, 0, max(0, right - self.cell_room - lines[0].x1)
        look = {"text-align": align, "margin-top": "0pt", "margin-bottom": "0pt", "line-height": extras.pt(max(4, min(high, 200)))}
        if not above and len(lines) == 1 and self.row_step and lines[0].size <= self.row_step < high and not any(w.picture or w.raised for w in lines[0].words):
            look["line-height"], look["line-rule"] = extras.pt(self.row_step), "exact"  # rows that stand close
        if not above and self.row_top is not None:
            look["margin-top"] = extras.pt(max(0, min(self.row_top - (lines[0].y - LOW * lines[0].size + high), 200)))
        if above:
            gap = above[-1].y - LOW * above[-1].size - (lines[0].y - LOW * lines[0].size + high)
            look["margin-top"] = extras.pt(max(0, min(gap, 200)))
        for name, value in (("margin-left", inside), ("text-indent", start), ("margin-right", after)):
            if abs(value) >= 1.5 and (name != "margin-left" or value > 0):
                look[name] = extras.pt(value)
        stops = self.stops(lines, left + self.cell_room) if not after else ()
        if stops and len(lines) > 1 or stops and align != "center":
            look["tab-stops"] = ",".join(stops)
        return look

    def dress(self, td, area, levels, row, high, x0, x1, lines):
        """Give the cell td its background, lines and the place of its text."""
        ground, sides, place = self.cell(area, levels, row, high, x0, x1, lines)
        if ground:
            td.set("style", "background-color:" + ground)
            self.inked.update(id(w) for line in lines for w in line.words)
        extras.set_edges(td, sides)
        if place:
            td.set(extras.VALIGN, place)

    def limits(self, area):
        """The borders of the columns of a table that has only rows so far, or None."""
        count, rows = area.rows
        ends, starts = [area.x0] * (count + 1), [area.x1] * (count + 1)  # how far the text before and after a border reaches
        for row in rows:
            for at, cell in row.items():
                words = [w for w in cell[1] if w]
                if words and at + cell[0] <= count:
                    ends[at + cell[0]] = max(ends[at + cell[0]], max(w.x1 for w in words)) if cell[0] == 1 else ends[at + cell[0]]
                    starts[at] = min(starts[at], min(w.x0 for w in words))
        lines = [(b[0] + b[2]) / 2 for b, _, _ in self.rules.get(area.page, ()) if b[2] - b[0] < 2.5 < b[3] - b[1] and
                 area.bottom - 3 < (b[1] + b[3]) / 2 < area.top + 3]
        out = [area.x0]
        for n in range(1, count):
            middle = (min(ends[n], starts[n]) + starts[n]) / 2
            near = [x for x in lines if ends[n] - 3 < x < starts[n] + 3]
            out.append(min(near, key=lambda x: abs(x - middle)) if near else middle)
        out.append(area.x1)
        return out if all(b - a > 3 for a, b in zip(out, out[1:])) else None

    def inset(self, table, area, nested=False):
        """Say how much room there is between the sides of the cells and their text."""
        room = CELL_ROOM
        for row in area.rows[1]:
            for at, cell in row.items():
                words = [w for w in cell[1] if w]
                if words and at + cell[0] < len(area.limits):
                    room = min(room, min(w.x0 for w in words) - area.limits[at], area.limits[at + cell[0]] - max(w.x1 for w in words))
        self.cell_room = max(1, round(room, 1)) if not nested else 1
        table.set(extras.INSET, extras.pt(self.cell_room))

    cell_room = CELL_ROOM

    # ---------- blocks side by side ----------
    @staticmethod
    def first_of(part):
        return part[-1][0] if isinstance(part[-1], list) else part[-1]

    def place_of(self, part):
        """(left, bottom, right, top) of a part."""
        lines = self.lines_of(part)
        top, low = self.edges(part)
        if lines:
            return min(n.x0 for n in lines), low, max(n.x1 for n in lines), top
        return part[1].x0, low, part[1].x1, top

    def around(self, parts, frames=()):
        """An Area-like thing with the place of all these parts and the frames round them."""
        boxes, first = [self.place_of(part) for part in parts] + [frame[0] for frame in frames if frame], self.first_of(parts[0])
        found = Frame()
        found.kind, found.page, found.column = "beside", first.page, first.column
        found.x0, found.bottom, found.x1, found.top = (f(b[n] for b in boxes) for n, f in enumerate((min, min, max, max)))
        return found

    def side_by_side(self, flow):
        """{id of a part: (top, [x of the columns], [[part]]) for the first part of a group of blocks that stand side by side, None
        for the others}."""
        out, n = {}, 0
        while n < len(flow):
            group, first = [], self.first_of(flow[n])
            frame = self.frames.get(first.page)
            other = self.pairs.get(getattr(first, "column", None)) if frame and not frame.cut else None
            m = n
            while other and m < len(flow) and getattr(self.first_of(flow[m]), "column", None) in (first.column, other):
                m += 1
            found = [(part, self.place_of(part)) for part in flow[n:m] if part[0] not in ("table", "formula")]
            for part in flow[n:n + 40] if len(found) < m - n or len(self.across(found)) < 2 else ():
                if part is not flow[n] and getattr(self.first_of(part), "column", None) in self.pairs:
                    break
                items = part[-1] if isinstance(part[-1], list) else [part[-1]]
                if part[0] in ("table", "formula") or frame is None or frame.cut or any(i.page != first.page for i in items) or \
                        len(items) > 30 or getattr(items[0], "before", None) or getattr(items[0], "after", None):
                    break
                box = self.place_of(part)
                if group:
                    low, high = min(b[1] for _, b in group), max(b[3] for _, b in group)
                    beside = [b for _, b in group if (b[2] < box[0] + 1 or b[0] > box[2] - 1) and min(b[3], box[3]) - max(b[1], box[1]) > 2]
                    if not beside and not (len(group) > 1 and low + 2 < box[3] <= high + 2 and box[1] > low - 2 and len(self.across(group)) > 1):
                        break
                group.append((part, box))
            group = group or found
            columns = self.across(group) if len(group) > 1 else ()
            if len(columns) < 2 and group:
                group = self.blocks(flow[n:n + 80])
                columns = self.across(group)
            # two blocks that only touch at a corner are no neighbours
            if len(columns) > 1 and len(columns) < 5:
                starts = [min(b[0] for _, b in column) for column in columns]
                left, right = self.box(self.first_of(columns[0][0][0]))
                limits = [min(left, starts[0]) - CELL_ROOM]
                for column, start in zip(columns, starts[1:]):
                    limits.append(max((max(b[2] for _, b in column) + start) / 2, start - 20))
                limits.append(max(right, max(b[2] for _, b in columns[-1])) + CELL_ROOM)
                out.update({id(part): None for part, _ in group})
                out[id(flow[n])] = self.with_frames(max(b[3] for _, b in group), limits, [[part for part, _ in column] for column in columns])
                n += len(group)
            else:
                n += 1
        return out

    def with_frames(self, top, limits, columns):
        """What side_by_side() says of these columns, with the frames round them: (top, limits, columns, [frame or None])."""
        frames = [parts[0][1].rows[1] if len(parts) == 1 and parts[0][0] == "box" else None for parts in columns]
        out, places, shown = [], [], []  # a column without words parts a frame from what stands beside it
        for n, (parts, frame) in enumerate(zip(columns, frames)):
            left, right = (frame[0][0], frame[0][2]) if frame else (limits[n], limits[n + 1])
            if out and frame and left > places[-1] + 1 and shown[-1]:
                out.append([]), shown.append(None), places.append(left)
            elif out and frame:
                places[-1] = max(left, places[-2] + 1)
            elif not out:
                places.append(left)
            out.append(parts[0][1].rows[0] if frame else parts), shown.append(frame), places.append(right)
        return max([top] + [frame[0][3] for frame in frames if frame]), places, out, shown

    # ---------- frames round several paragraphs ----------
    @staticmethod
    def lone_box(part):
        """A part of the kind "box" as side_by_side() gives a group of blocks."""
        parts, frame = part[1].rows
        return frame[0][3], [frame[0][0], frame[0][2]], [parts], [frame]

    def all_boxes(self):
        """(page, [(box, colour, size)]) of the frames on the pages and of the coloured boxes without a line, whose size is 0."""
        for page in sorted(self.boxes.keys() | self.fills.keys()):
            if page < len(self.reader.pages):
                plain = [(box, None, 0) for box, colour in self.fills.get(page, ()) if
                         colour != "#ffffff" and box[3] - box[1] > 24 and box[2] - box[0] > 0.2 * self.reader.pages[page].width]
                boxes = [*self.boxes.get(page, ()), *(plain if len(plain) < 30 else ())]
                if 0 < len(boxes) <= MOST_FRAMES:
                    yield page, boxes

    def part_frames(self):
        """Tell the reader that a paragraph ends where a frame begins or ends."""
        for page, boxes in self.all_boxes():
            lines = [i for i in self.reader.pages[page].items if i.kind == "line"]
            for box, *_ in boxes:
                inside = [inside_of((n.x0, n.y, n.x1, n.y + 0.5 * n.size), box, 1) for n in lines]
                self.reader.starts.update(line for line, one, other in zip(lines, inside, [False, *inside]) if one != other)
        for number, page in enumerate(self.reader.pages):  # each line of a program listing on a coloured ground stands for itself
            self.reader.code.update(line for line in page.items if line.kind == "line" and line.words and
                                      all(self.family(w) == "Courier New" for w in line.words) and any(
                                          colour != "#ffffff" and b[0] - 1 < line.x0 and line.x1 < b[2] + 3 and b[1] < line.y + 0.3 * line.size < b[3]
                                          for b, colour in self.at_height(number, "fills", line.y + 0.3 * line.size)))

    def boxed(self, flow):
        """The parts of the text, where those that stand together in a frame are one part: ("box", area). area.rows is ([parts],
        frame as framed() gives it)."""
        from pdf_to_fb2 import Area
        for page, boxes in self.all_boxes():
            paper = self.reader.pages[page]
            tables = [i for i in paper.items + self.moved_tables[page] if i.kind == "table"]
            done, empty = [], 0
            for box, colour, size in sorted(boxes, key=lambda b: (b[0][2] - b[0][0]) * (b[0][3] - b[0][1]) + 4 * (not b[2])):
                if box[3] - box[1] > 0.6 * paper.height or colour == "#ffffff" or any(inside_of(box, b, 2) and inside_of(b, box, 2) for b in done) or \
                        any(inside_of(box, (t.x0, t.bottom, t.x1, t.top), 4) for t in tables):
                    continue
                inner, crossed = [], False
                for n, part in enumerate(flow):
                    items = part[-1] if isinstance(part[-1], list) else [part[-1]]
                    if not any(i.page == page for i in items):
                        continue
                    x0, y0, x1, y1 = self.core_of(part)
                    if all(i.page == page for i in items) and inside_of((x0, y0, x1, y1), box, 2.5):
                        inner.append(n)
                    elif part[0] != "rule" and x0 < box[2] - 3 and x1 > box[0] + 3 and y0 < box[3] - 2 and y1 > box[1] + 2 and any(
                            i.x0 < box[2] - 3 and i.x1 > box[0] + 3 and i.bottom + 1 < box[3] and i.top - 1 > box[1] for i in items if i.page == page):
                        crossed = True
                if crossed:
                    continue
                kinds = {flow[n][0] for n in inner}
                if len(inner) == 1:
                    x0, y0, x1, y1 = self.core_of(flow[inner[0]])
                    lines = self.lines_of(flow[inner[0]])
                    if kinds != {"text"} or box[3] - box[1] - (y1 - y0) < 2.4 * lines[0].size:
                        continue  # the paragraph has lines of its own
                elif not inner:
                    heads = [w for levels in (self.reader.running or {}).get(page, ()) for level in levels for w in level.words]
                    if not size or any(inside_of((w.x0, w.y, w.x1, w.y + 1), box, 1) for w in heads):
                        continue
                    empty += 1
                    if empty > 12 or box[2] - box[0] < 30 or box[3] - box[1] < 12 or len(tables) + len(flow) < 1 or any(
                            inside_of((w.x0, w.y, w.x1, w.y + 1), box, 1) for i in paper.items if i.kind == "line" for w in i.words) or any(
                            i.x0 < box[2] - 2 and i.x1 > box[0] + 2 and i.bottom < box[3] - 2 and i.top > box[1] + 2 for i in paper.items):
                        continue
                elif kinds == {"rule"}:
                    continue
                ground = next((c for b, c in reversed(self.at_height(page, "fills", (box[1] + box[3]) / 2)) if inside_of(box, b, 3) and inside_of(b, box, 3)), None)
                ground = ground or self.ground_in(page, box)
                area = Area("box", box, page)
                self.cell_frames.add((page, box))
                area.rows = [flow[n] for n in inner] or [("blank", area)], (
                    box, dict.fromkeys(extras.SIDES, extras.edge("single", size, colour)) if size else {}, ground if ground != "#ffffff" else None)
                done.append(box)
                if inner:
                    area.column = getattr(self.first_of(flow[inner[0]]), "column", None)
                    gone = set(inner[1:])
                    flow = [("box", area) if n == inner[0] else part for n, part in enumerate(flow) if n not in gone]
                else:
                    self.free.setdefault(page, []).append(((box[0], box[3], box[2], box[3]), area, 0))
        return flow

    def core_of(self, part):
        """(left, bottom, right, top) of a part on the page, as far as its letters reach for sure."""
        lines = self.lines_of(part)
        if lines:
            return min(n.x0 for n in lines), min(n.y for n in lines), max(n.x1 for n in lines), max(n.y + 0.5 * n.size for n in lines)
        area = part[1]
        edge = 2 if part[0] in ("table", "picture") else 0
        return area.x0 + edge, area.bottom + edge, area.x1 - edge, area.top - edge

    def blocks(self, parts):
        """The first parts, with their places, if they are blocks that stand side by side, each block read from its top to its end."""
        found, size = [], 0
        page = self.first_of(parts[0]).page
        for part in parts:
            items = part[-1] if isinstance(part[-1], list) else [part[-1]]
            size += sum(len(i.text) for i in items if i.kind == "line")
            if part[0] in ("table", "formula") or any(i.page != page or getattr(i, "column", 0) != getattr(items[0], "column", 0) for i in items) or size > 5000:
                break
            found.append((part, self.place_of(part)))
        first = found[0][1] if found else None
        beside = [n for n, (_, b) in enumerate(found) if (b[2] < first[0] or b[0] > first[2]) and min(b[3], first[3]) - max(b[1], first[1]) > 2]
        for count in range(len(found), beside[0] if beside else len(found), -1):
            group, columns = found[:count], self.across(found[:count])
            if not 1 < len(columns) < 5:
                continue
            low = min(b[1] for _, b in group)
            after = parts[count] if count < len(parts) and self.first_of(parts[count]).page == page else None
            if after and self.place_of(after)[3] > low + 2:
                continue
            ranges = [(min(b[1] for _, b in column), max(b[3] for _, b in column)) for column in columns]
            if all(any(min(a[1], b[1]) - max(a[0], b[0]) > 2 for k, b in enumerate(ranges) if k != n) for n, a in enumerate(ranges)):
                return group
        return []

    @staticmethod
    def across(group):
        """The parts of a group in columns from left to right, each from the top down."""
        columns = []
        for part, box in sorted(group, key=lambda g: g[1][0]):
            if columns and box[0] < max(b[2] for _, b in columns[-1]) + 1:
                columns[-1].append((part, box))
            else:
                columns.append([(part, box)])
        return [sorted(column, key=lambda g: -g[1][3]) for column in columns]

    begins = ends = ()  # where the lines of the cell that is being written begin and end

    def beside(self, part, under, left, right):
        """The style of a part in one of the columns of a group, between left and right, with what ends at under over it."""
        top = self.edges(part)[0]
        above = {"margin-top": extras.pt(max(0, min(under - top, 400))), "margin-bottom": "0pt"}
        lines = self.lines_of(part)
        if lines:
            self.cell_room = CELL_ROOM
            look, edges = {**self.cell_paragraph(lines, None, left, right), **above}, (left + CELL_ROOM, right - CELL_ROOM)
            if look["text-align"] in ("center", "right") and sum(1 for x in self.begins if abs(x - lines[0].x0) < 1) > 2 * len(lines):
                look.update({"text-align": "left", "margin-left": extras.pt(lines[0].x0 - edges[0]), "margin-right": "0pt"})  # only by chance
                stops = self.stops(lines, edges[0])
                look.update({"tab-stops": ",".join(stops)} if stops else {})
            elif look["text-align"] == "left" and len(lines) == 1 and sum(1 for x in self.ends if abs(x - lines[0].x1) < 0.7) > 2 and \
                    sum(1 for x in self.begins if abs(x - lines[0].x0) < 1) < 2:  # it ends where the others end
                look.update({"text-align": "right", "margin-left": "0pt", "margin-right": extras.pt(max(0, edges[1] - lines[0].x1)), "text-indent": "0pt"})
            look.update(self.ground_of(lines, *edges))
            look.update(self.framed_part(lines, *edges, under))
            return extras.css(look)
        area, inner = part[1], (left + CELL_ROOM, right - CELL_ROOM)
        at_end = abs(area.x1 - inner[1]) < 3 and area.x0 > inner[0] + 3
        return extras.css({**above, "text-align": "right" if at_end else "left", **({} if at_end else {"margin-left": extras.pt(max(0, area.x0 - inner[0]))})})

    # ---------- what would be lost ----------
    def keep_rest(self, number, drawn, images, areas, ground):
        """Take note of small drawings and pictures on a page that are in none of its areas. ground: a picture as large as the page lies
        under its text."""
        reader = self.reader
        if reader.turn or reader.mirrored or reader.beside_text or reader.skew is not None:
            return
        held, out = [(a.x0 - 3, a.bottom - 3, a.x1 + 3, a.top + 3) for a in areas], []
        for box, kind in [(box, "drawing") for box, segments in drawn if segments > 5] + [(box, "picture") for box, _ in images]:
            if max(box[2] - box[0], box[3] - box[1]) > 12 and min(box[2] - box[0], box[3] - box[1]) > 3 and not any(
                    h[0] < (box[0] + box[2]) / 2 < h[2] and h[1] < (box[1] + box[3]) / 2 < h[3] for h in held):
                out.append((box, "", kind))
        for run in pdf_sideways.runs_of(reader.turned_letters, []) if 0 < len(reader.turned_letters) < MOST_SIDEWAYS else ():
            box = run.x0, run.bottom, run.x1, run.top
            # a coloured strip in the margin does not hold the letters printed over it
            if not any(h[2] - h[0] > 26 and h[0] < run.middle < h[2] and h[1] < (run.bottom + run.top) / 2 < h[3] for h in held):
                text = " ".join(w.text for w in run.words(lambda text, *_: Sign(text), 0, 0))
                out.append((box, text, "text"))
                reader.sideways -= len(text.replace(" ", ""))
        if ground:
            out.append(((0, 0, reader.width, reader.height), "", "ground"))
        if 0 < len(out) < 200:
            self.rest[number] = out

    def find_rest(self, flow):
        """Make pictures of what would be lost: {page: [(name, alternative text, width, height, x, y)]}, x from the left edge of the text, y from
        the top of the page."""
        from pdf_to_fb2 import clusters
        reader, self.floats = self.reader, {}
        words = defaultdict(list)
        for part in flow:
            for line in self.lines_of(part):
                words[line.page] += [(w.x0, w.y, w.x1, w.y + 0.5 * w.size) for w in line.words]
        for page in self.rules.keys() | self.rest.keys():
            if page >= len(reader.pages) or page not in self.frames or len(self.floats) >= MOST_STRIPS or any(reader.pages[page].frame[2:]) or reader.pages[page].frame[0]:
                continue
            sheet = reader.pages[page]
            sides = [x for box, *_ in self.boxes.get(page, ()) for x in (box[0], box[2])]
            upright = [line[0] for line in self.merged(page, True)]
            upright = [(x - 1, y0, x + 1, y1) for x, y0, _, y1 in upright if y1 - y0 > 20 and not any(abs(x - side) < 2 for side in sides)]
            alone = [box for box in upright if not any(b[0] - 2 < box[0] < b[2] + 2 and b[1] < box[3] and b[3] > box[1] for b, _ in self.fills.get(page, ()))]
            found = [(box, "", "drawing") for box in alone] if len(alone) < 7 else []
            found += [one for one in self.rest.get(page, ()) if one[2] in ("text", "ground") or not any(inside_of(w, one[0], 0) for w in words[page])]
            drawings = [box for box, _, kind in found if kind in ("drawing", "picture")]
            parts = [(box, "", False) for box, _ in clusters(drawings, 4)] if len(drawings) < 200 else []
            if len(parts) > 12:  # the page has a pattern
                parts = []
            parts += [(box, text, True) for box, text, kind in found if kind == "text"][:12]
            parts += [(box, None, False) for box, _, kind in found if kind == "ground"]
            out = []
            for box, text, letters in parts:
                made = reader.render_alone(page, box, letters, text is None)
                if made:
                    name, (x0, y0, x1, y1) = made
                    out.append((name, text or "", x1 - x0, y1 - y0, x0 - self.frames[page].paper[2], sheet.height - y1))
            if out:
                self.floats[page] = out

    def put_floats(self, body, page, under=None, top=None):
        """Write the pictures that stand behind the text of a page. They hang on a paragraph of their own, which takes no room. under: only
        those that begin above this height; top: the height where this paragraph stands, from which their place is counted."""
        high = self.reader.pages[page].height
        found = self.floats.pop(page, ())
        if under is not None and any(high - one[5] <= under for one in found):
            self.floats[page] = [one for one in found if high - one[5] <= under]
            found = [one for one in found if high - one[5] > under]
        self.write_floats(body, found, high, top)

    def put_marks(self, body, page):
        """Write what stands in the margin of a page, when its first part is written."""
        left = self.frames[page].paper[2]
        self.write_floats(body, [(*one[:4], one[4] - left, one[5]) for one in self.page_marks.pop(page, ())])

    @staticmethod
    def write_floats(body, found, high=0, top=None):
        from lxml import etree

        from pdf_to_fb2 import sized
        for name, text, width, height, x, y in found:
            p = etree.SubElement(body, "p", {extras.STYLE: "margin-top:0pt;margin-bottom:0pt"})
            img = etree.SubElement(p, "img", {"src": name, "alt": text, extras.FREE: f"{x:.1f} {max(y, 0):.1f}" if top is None else f"{x:.1f} {y - high + top:.1f} text"})
            sized(img, width, height)

    floats = {}

    def is_ground(self, page):
        """True if one of the pictures behind the text is as large as the page, which the text must then begin."""
        sheet = self.reader.pages[page]
        return any(width > 0.8 * sheet.width and height > 0.6 * sheet.height for _, _, width, height, *_ in self.floats.get(page, ()))

    # ---------- pictures ----------
    def picture(self, part, above):
        """The style of the paragraph with a picture."""
        area = part[1]
        left, right = self.box(area)
        look = {"margin-top": extras.pt(self.room_above(part, above)), "margin-bottom": "0pt"}
        if abs((area.x0 + area.x1 - left - right) / 2) < 3:
            look["text-align"] = "center"
        elif abs(area.x1 - right) < 3 and area.x0 > left + 3:
            look["text-align"] = "right"
        else:
            look["text-align"] = "left"
            look["margin-left"] = extras.pt(max(0, area.x0 - left))
        return extras.css(look)


class Sheets:
    """Divides the text into parts with their paper, text columns, headers and footers while it is written."""

    def __init__(self, look, heads):
        self.look, self.heads = look, list(heads)
        self.parts = []
        self.above = None  # the part of the text before, if it stands over the next one in the same column
        self.last = self.shape = self.head = None

    def before(self, body, part):
        """Called before part is written: begin a new page or a new part of the document where the PDF file does."""
        from lxml import etree

        import pdf_process
        look, first = self.look, part[-1][0] if isinstance(part[-1], list) else part[-1]
        shape, head = look.shape(first), None
        for n, one in enumerate(self.heads):
            if one["at"] <= first.page:
                head = n
        ended = self.last and look.end_of(self.last)
        if shape[1] == 2:
            frame = look.frames[first.page]
            if self.shape and self.shape[1] == 2 and ended.page == first.page and ended.x0 > frame.cut - 3 and first.x1 < frame.cut + 3:
                under = [i for i in look.reader.pages[first.page].items if (i.y if i.kind == "line" else i.bottom) < (first.y if first.kind == "line" else first.top)]
                low = max((i.y if i.kind == "line" else i.bottom for i in under if i is not first and i.x0 < frame.cut - 3 and i.x1 > frame.cut + 3), default=0)
                right = [i for i in under if i.x0 > frame.cut - 3 and (i.y if i.kind == "line" else i.bottom) > low]
                if first.kind == "table" and not right:  # word processors would divide it between the columns
                    shape = shape[0], 1, ""
                self.nudge = 1 - self.nudge  # text goes on under both columns: a new pair of them, which one point less between them tells
            shape = (*shape[:2], shape[2] - self.nudge) if shape[1] == 2 else shape
        new_page = not self.last or ended.page < first.page and (look.is_ground(first.page) or part[0] == "head" and part[1] == 1 or self.ends_early(ended, first, part[0] == "head") or shape[0] != self.shape[0])
        look.at_top = new_page
        if ended and ended.page in look.floats and ended.page < first.page:  # what stands under the text
            look.put_floats(body, ended.page, top=look.edges(self.last)[1])
        changed = self.last is None or shape != self.shape or head != self.head
        if changed:
            said = self.heads[head] if head is not None else {"form": "", "start": None, "heads": []}
            fresh = head != self.head
            paged = new_page or fresh and said.get("new_page", True) and ended.page < first.page
            self.parts.append({**said, "at": first.page, "new_page": bool(paged), "paper": shape[0], "columns": shape[1], "gap": shape[2],
                               "start": said["start"] if fresh else None,
                               "heads": said["heads"] if fresh else [h for h in said["heads"] if h[1] != "first"]})
            look.at_top = paged
            if len(self.parts) > 1:
                self.skip(body, ended, first)
                etree.SubElement(body, "hr", {pdf_process.PART: str(len(self.parts) - 1)})
        elif new_page:
            self.skip(body, ended, first)
            etree.SubElement(body, "hr", {pdf_process.PART: pdf_process.NEW_PAGE})
        if look.at_top:
            look.put_floats(body, first.page)
        if self.last is None or ended.page != first.page or ended.column != first.column and not self.is_over(ended, first):
            self.above = None
        self.band, self.lowest = (some if some is not None and look.end_of(some).page == first.page else None for some in (self.band, self.lowest))
        if changed and ended and ended.page == first.page and self.lowest is not None:
            self.above = self.lowest  # the longer one of the text columns over it
        if changed or ended.page != first.page:
            self.lowest = None
            self.band = self.last if ended and ended.page == first.page else None
        elif self.parts[-1]["columns"] == 2 and ended.page == first.page and self.begins_column(ended, first):
            etree.SubElement(body, "hr", {MARK: "space", extras.STYLE: "line-height:1pt;begin:column"})
            self.above, look.at_top = self.band, True
        look.put_marks(body, first.page)
        if first.page in look.floats:  # the page goes on without a new beginning: each hangs on the text beside it
            low = first.y if first.kind == "line" else first.bottom
            look.put_floats(body, first.page, low, look.edges(self.above)[1] if self.above is not None else look.frames[first.page].top)
        self.shape, self.head = shape, head

    def finish(self, body):
        """Called after the last part is written."""
        ended = self.last and self.look.end_of(self.last)
        if ended and ended.page in self.look.floats:
            self.look.put_floats(body, ended.page, top=self.look.edges(self.last)[1])

    @staticmethod
    def skip(body, ended, first):
        """Keep the empty pages between two pages."""
        from lxml import etree

        import pdf_process
        for _ in range(min(first.page - ended.page - 1, 20)):
            etree.SubElement(body, "hr", {pdf_process.PART: pdf_process.NEW_PAGE})
            etree.SubElement(body, "hr", {MARK: "space", extras.STYLE: "line-height:12pt"})

    nudge = 0
    lowest = None  # the part that ends lowest since the text columns became others
    band = None  # the part over the two text columns, if they do not begin with the page

    def begins_column(self, ended, first):
        """True if the second text column begins with first, and the first one is not full, so that the text would not go on there by itself."""
        frame = self.look.frames[first.page]
        return bool(frame.cut) and ended.x0 < frame.cut <= first.x0 + 3 and not self.look.crosses(ended, frame) and not self.look.crosses(first, frame) and \
            (ended.y if ended.kind == "line" else ended.bottom) - frame.bottom > 2.5 * self.look.size

    def is_over(self, ended, first):
        """True if the two stand on one page, the first above the second, with no other text column between them."""
        frame = self.look.frames[first.page]
        return ended.bottom > first.bottom and (not frame.cut or self.look.crosses(ended, frame) or self.look.crosses(first, frame) or
                                                (ended.x0 < frame.cut) == (first.x0 < frame.cut))

    def ends_early(self, ended, first, head=False):
        """True if there was room left on the page for what stands on the next one."""
        look, frame = self.look, self.look.frames[ended.page]
        if first.page > ended.page + 1:
            return True
        if frame.cut and not look.crosses(ended, frame) and ended.x0 < frame.cut:
            return True
        need = max(2.5 * look.size, 0.08 * (frame.top - frame.bottom) if first.kind == "line" and not head else 0) + (
            0 if first.kind == "line" else min(first.top - first.bottom, 5 * look.size if first.kind == "table" else 999))
        return ended.bottom - frame.bottom > need

    def after(self, part):
        self.above = part
        if self.lowest is None or self.look.edges(part)[1] < self.look.edges(self.lowest)[1]:
            self.lowest = part
        # a line at the foot of a page is not where its text ends, but one at the top begins the page
        if part[0] != "rule" or self.last is None or self.look.end_of(self.last).page < part[1].page:
            self.last = part

    def room(self, body, part):
        """Before a table: the room above it, which it cannot have itself."""
        from lxml import etree
        room = self.look.room_above(part, self.above)
        last = body[-1] if len(body) else None
        if last is not None and last.tag in ("p", "h1", "h2", "h3", "h4", "h5", "h6") and self.above is not None and self.above[0] != "table":
            if room >= 1:
                last.set(extras.STYLE, extras.joined(last.get(extras.STYLE), "margin-bottom:" + extras.pt(room)))
        elif room > 3 or last is not None and last.tag == "table":
            etree.SubElement(body, "hr", {MARK: "space", extras.STYLE: f"line-height:{extras.pt(max(2, min(room, 200)))}"})
