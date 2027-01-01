"""Finds text that a PDF file holds only as drawn shapes.

Drawing programs and some printers' tools turn letters into curves before they save a page, so that no font is needed. Such a
page looks like any other, but the file holds no letters that could be read. What is drawn like lines of text is found here,
so that it is kept as a picture and not taken for small ornaments."""
import ctypes
from collections import Counter, defaultdict
from statistics import median

LOWEST, HIGHEST = 1.5, 60  # points: how high a drawn letter can be
LEAST = 5  # letters in a row that are taken for text
KINDS = 3  # different shapes among them: the marks of a diagram or the dots of a pattern are all alike
MAX_SEGMENTS = 60_000  # parts of outlines looked at on one page
MAX_SHAPES = 40_000  # on one page


class Shapes:
    """The drawn shapes of one page that may be letters."""

    def __init__(self, raw, placed):
        """placed(box, matrices): a box of an object as a place on the page."""
        self.raw, self.placed = raw, placed
        self.found = []  # (box, number of segments)
        self.left = MAX_SEGMENTS

    def add(self, obj, box, matrices, inside):
        """Take the filled path obj, which covers this box of the page. inside(box): the part of it that is shown, or None."""
        count = self.raw.FPDFPath_CountSegments(obj)
        w, h = box[2] - box[0], box[3] - box[1]
        if count < 4 or len(self.found) >= MAX_SHAPES:
            return
        if LOWEST < h < HIGHEST and 0.3 < w < 2.5 * h:
            self.found.append((box, count))
        elif count > 30 and w > 4 and h > LOWEST and count <= self.left:  # a word, a line or a page in one piece
            self.left -= count
            for part, size in self.outlines(obj, count, matrices):
                part = inside(part)
                if part and LOWEST < part[3] - part[1] < HIGHEST and 0.3 < part[2] - part[0] < 2.5 * (part[3] - part[1]):
                    self.found.append((part, size))

    def outlines(self, obj, count, matrices):
        """(box, number of segments) of each closed line of a path."""
        raw = self.raw
        m, x, y = raw.FS_MATRIX(), ctypes.c_float(), ctypes.c_float()
        if not raw.FPDFPageObj_GetMatrix(obj, m):
            return
        across, up = [], []
        for n in range(count + 1):
            segment = raw.FPDFPath_GetPathSegment(obj, n) if n < count else None
            if across and (not segment or raw.FPDFPathSegment_GetType(segment) == raw.FPDF_SEGMENT_MOVETO):
                if len(across) > 3:
                    yield self.placed((min(across), min(up), max(across), max(up)), [(1, 0, 0, 1, 0, 0)] + matrices), len(across)
                across, up = [], []
            if segment and raw.FPDFPathSegment_GetPoint(segment, x, y):
                across.append(m.a * x.value + m.c * y.value + m.e)
                up.append(m.b * x.value + m.d * y.value + m.f)

    def rows(self):
        """[(box, number of letters)] of what is drawn like a line of text, level or upright, as at the side of a chart."""
        level, used = self.level_rows(self.found)
        rest = [((y0, x0, y1, x1), size) for (x0, y0, x1, y1), size in self.found if (x0, y0, x1, y1) not in used]
        return level + [((x0, y0, x1, y1), count) for (y0, x0, y1, x1), count in self.level_rows(rest)[0]]

    def level_rows(self, shapes):
        """([(box, number of letters)], the boxes of these letters): different shapes on one level, close together."""
        levels, level = [], []
        for shape in sorted(shapes, key=lambda s: s[0][1]):
            if level and shape[0][1] - level[0][0][1] > 0.12 * max(4, level[0][0][3] - level[0][0][1]):
                levels.append(level)
                level = []
            level.append(shape)
        out, used = [], set()
        for level in [*levels, level]:
            if len(level) < LEAST:
                continue
            level.sort(key=lambda s: s[0][0])
            usual = median(s[0][3] - s[0][1] for s in level)
            run = []
            for shape in [*level, None]:
                if shape and (not run or shape[0][0] - max(s[0][2] for s in run[-3:]) < 2.5 * usual):
                    run.append(shape)
                    continue
                row = self.row(run)
                if row:
                    out.append(row)
                    used.update(box for box, _ in run)
                run = [shape]
        return out, used

    @staticmethod
    def row(run):
        height = median(s[0][3] - s[0][1] for s in run)
        letters = [s for s in run if 0.45 * height < s[0][3] - s[0][1] < 2.2 * height]
        if len(letters) < LEAST or len({size for _, size in letters}) < KINDS:
            return None
        boxes = [box for box, _ in letters]
        box = min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes)
        # Letters stand side by side: those of a drawing often lie over each other or far apart.
        filled = sum(b[2] - b[0] for b in boxes) / max(box[2] - box[0], 0.1)
        return (box, len(letters)) if 0.3 < filled < 1.6 else None


def list_signs(dots, words, known):
    """[(sign, box, word behind it)] for the small squares and dots that are drawn in front of the entries of a list.

    dots: [(box, look, square)] of what is drawn and small; known: the looks of such signs on earlier pages, which grows."""
    found, levels = [], defaultdict(list)  # the words in strips, 12 points high, of the page
    for t in words if dots else ():
        for strip in range(int((t.y - 0.25 * t.size) // 12), int((t.y + 0.8 * t.size) // 12) + 1):
            levels[strip].append(t)
    for box, look, square in dots:
        w, h = box[2] - box[0], box[3] - box[1]
        middle = (box[1] + box[3]) / 2
        beside = [t for t in levels.get(int(middle // 12), ()) if t.y - 0.25 * t.size < middle < t.y + 0.8 * t.size]
        behind = min((t for t in beside if t.x0 > box[2] - 0.5), key=lambda t: t.x0, default=None)
        if behind is None or not behind.text[:1].isalnum() or not 0.2 * behind.size < max(w, h) < 0.8 * behind.size or \
                not 0.15 * behind.size < behind.x0 - box[2] < 2.5 * behind.size or \
                any(-0.5 < box[0] - t.x1 < 4 * t.size for t in beside if t is not behind):
            continue
        found.append(("▪" if square else "•", box, behind, look))
    every, signs = Counter(look for _, look, _ in dots), Counter(f[3] for f in found)
    found = [f for f in found if signs[f[3]] > 0.3 * every[f[3]] and  # the others are points of a chart beside the text
             not any(g[2] is f[2] and abs(g[1][0] - f[1][0]) > 1 for g in found)]
    out = []
    for sign, box, behind, look in found:
        column = [f for f in found if abs(f[1][0] - box[0]) < 1]
        if len({f[3] for f in column}) > 1:
            continue  # the key of a chart has a colour for each of its entries
        if len(column) > 1:
            known.add(look)
        out.append((sign, box, behind, look))
    return [(sign, box, behind) for sign, box, behind, look in out if look in known]


def is_plain(picture):
    """True for a picture that only colours the page: one colour, a flow of colours, or bands along its whole width or height."""
    picture = picture.convert("L")
    picture.thumbnail((200, 200))
    w, h = picture.size
    dots = picture.tobytes()
    edges = [(x, y) for y in range(h) for x in range(w) if x and abs(dots[y * w + x] - dots[y * w + x - 1]) > 12 or
             y and abs(dots[y * w + x] - dots[y * w + x - w]) > 12]
    across, down = Counter(y for _, y in edges), Counter(x for x, _ in edges)
    return len(edges) < 0.05 * w * h and sum(1 for x, y in edges if across[y] < 0.9 * w and down[x] < 0.9 * h) < 0.0005 * w * h
