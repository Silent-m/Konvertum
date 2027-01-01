"""Finds text that a PDF file holds only as drawn shapes.

Drawing programs and some printers' tools turn letters into curves before they save a page, so that no font is needed. Such a
page looks like any other, but the file holds no letters that could be read. What is drawn like lines of text is found here,
so that it is kept as a picture and not taken for small ornaments."""
import ctypes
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
