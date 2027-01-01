"""Scanned pages of a PDF file that hold recognised text: the photographs and drawings on them, and the type of the text.

On such a page the whole sheet is one picture, and the recognised text lies over it unseen. The text goes into the book,
so the pictures have to be looked for on the sheet itself: dark areas, and drawings with long upright strokes, which
letters do not have.
"""
import re
from difflib import SequenceMatcher
from statistics import median

from PIL import Image, ImageChops  # not ImageDraw: it needs the letters of Pillow, which are left out of the built program

CELL = 6  # points: the sheet is looked at in squares of this size
ROOM = 2  # squares without ink that may lie between the parts of one picture
EDGE = 0.05  # of the sheet: the shadows at its edges are no pictures
LARGE = 13  # points: words of this size are titles, which are no part of a drawing
STROKE = 18  # points: no usual letter has an upright stroke of this length
LEAST_WIDTH, LEAST_HEIGHT = 50, 40  # points
CAPTION = re.compile(r"^\W*(fig(ure|\.)?|plate|photo|chart|diagram|abb(ildung|\.)?|planche|рис(унок|\.)?|илл?\.|фото|схема|tab(le|leau|elle|\.)?|табл(ица|\.)?)\b", re.I)
NUMBER = re.compile(r"^[-−–+$£(]*\d[\d.,:/%)*-]*$")

PAGE_NUMBER = re.compile(r"^\W*(?:\d{1,4}|[ivxlcdmu1/|]{1,7})\W*(?:\s|$)|(?:^|\s)\W*(?:\d{1,4}|[ivxlcdmu1/|]{1,7})\W*$", re.I)


def rows_of(words):
    """The words as lines: lists of words at one height, from left to right, also if the sheet leans a little."""
    rows = []
    for w in sorted(words, key=lambda w: (-round(w.y), w.x0)):
        for row in rows[-4:]:
            if abs(row[-1].y - w.y) < 0.4 * w.size:
                row.append(w)
                break
        else:
            rows.append([w])
    for row in rows:
        row.sort(key=lambda w: w.x0)
    return rows


def sentences(row):
    """The parts of a line that are written text: several words with ordinary spaces between them, or a caption."""
    parts = [[row[0]]]
    for a, b in zip(row, row[1:]):
        if b.x0 - a.x1 > 1.6 * max(a.size, b.size):
            parts.append([])
        parts[-1].append(b)
    return [part for part in parts if CAPTION.match(part[0].text) and len(part) > 1 or
            len([w for w in part if sum(map(str.isalpha, w.text)) > 1]) > (0 if part[0].size > LARGE else 4)]


def strokes(ink, length):
    """Where the picture ink has upright strokes of at least that length."""
    wide = ImageChops.lighter(ImageChops.lighter(ink, ImageChops.offset(ink, 1, 0)), ImageChops.offset(ink, -1, 0))  # they may lean a little
    done = 1
    while done < length:
        step = min(done, length - done)
        wide = ImageChops.darker(wide, ImageChops.offset(wide, 0, step))
        done += step
    return wide


def squares(image):
    small = image.resize((max(1, image.width // CELL), max(1, image.height // CELL)), Image.BOX)
    return small.size, small.tobytes()


def pictures(sheet, words, height, scale=1):
    """The boxes of the photographs and drawings on a sheet. sheet: its picture with scale dots for each point (fewer than one
    for very large sheets); words: those recognised on it; height: that of the page. Returns [(x0, y0, x1, y1)] in points from below."""
    sheet = sheet.convert("L")
    width, tall = sheet.size
    counts = sheet.histogram()
    ground = max(range(128, 256), key=counts.__getitem__) if sum(counts[128:]) > 0.3 * width * tall else 255
    ink = sheet.point([min(255, max(0, ground - v - 24) * 2) for v in range(256)])

    def clear(x0, y0, x1, y1):
        x0, y0, x1, y1 = max(0, int(x0)), max(0, int(y0)), min(width, int(x1) + 1), min(tall, int(y1) + 1)
        if x0 < x1 and y0 < y1:
            ink.paste(0, (x0, y0, x1, y1))

    rows = [part for row in rows_of(words) for part in sentences(row)] if words else []
    for part in rows:
        low, high = min(w.y - 0.35 * w.size for w in part), max(w.y + 0.85 * w.size for w in part)
        clear((part[0].x0 - 3) * scale, (height - high) * scale, (part[-1].x1 + 3) * scale, (height - low) * scale)
    side, end = round(EDGE * width), round(EDGE * tall)
    for box in ((0, 0, side, tall), (width - side, 0, width, tall), (0, 0, width, end), (0, tall - end, width, tall)):
        clear(*box)
    (across, down), grey = squares(ink)
    _, upright = squares(strokes(ink.point([0] * 90 + [255] * 166), STROKE))
    seen, found = bytearray(across * down), []
    for start in range(across * down):
        if grey[start] <= 18 or seen[start]:
            continue
        seen[start] = 1
        todo, cells = [start], []
        while todo:
            at = todo.pop()
            cells.append(at)
            x, y = at % across, at // across
            for b in range(max(0, y - ROOM), min(down, y + ROOM + 1)):
                for a in range(max(0, x - ROOM), min(across, x + ROOM + 1)):
                    if grey[b * across + a] > 18 and not seen[b * across + a]:
                        seen[b * across + a] = 1
                        todo.append(b * across + a)
        xs, ys = [c % across for c in cells], [c // across for c in cells]
        x0, x1, y0, y1 = min(xs), max(xs) + 1, min(ys), max(ys) + 1
        if (x1 - x0) * CELL < LEAST_WIDTH or (y1 - y0) * CELL < LEAST_HEIGHT:
            continue
        full = len(cells) / ((x1 - x0) * (y1 - y0))
        dark = sum(grey[c] for c in cells) / len(cells)
        high = len({c % across for c in cells if upright[c] > 12})
        if full > 0.6 and dark > 90 or high > 1 and (x1 - x0) * CELL > 1.5 * STROKE:
            found.append((x0 * CELL / scale, height - y1 * CELL / scale, x1 * CELL / scale, height - y0 * CELL / scale))
    joined = []
    for box in found:  # boxes that lie over each other are one picture
        again = True
        while again:
            again = False
            for other in joined:
                if box[0] < other[2] and other[0] < box[2] and box[1] < other[3] and other[1] < box[3]:
                    box = min(box[0], other[0]), min(box[1], other[1]), max(box[2], other[2]), max(box[3], other[3])
                    joined.remove(other)
                    again = True
                    break
        joined.append(box)
    return [box for box in joined if not is_text(box, words, rows)]


def is_text(box, words, rows):
    """True for a part of the sheet that holds a table or whole lines of text: these stay text."""
    def within(w):
        return box[0] < (w.x0 + w.x1) / 2 < box[2] and box[1] < w.y + 0.3 * w.size < box[3]
    written = sum(w.size * 1.2 * (w.x1 - w.x0) for part in rows for w in part if within(w))
    if written > 0.25 * (box[2] - box[0]) * (box[3] - box[1]):
        return True
    figures = [row for row in rows_of([w for w in words if within(w)]) if sum(1 for w in row if NUMBER.match(w.text)) > 1]
    return len(figures) > 2


def even_type(words):
    """Text recognition takes some words of an ordinary line for bold ones: if many lines are such a mixture, no word is bold."""
    lines = [row for row in rows_of(words) if len(row) > 3]
    mixed = [row for row in lines if 0 < sum(1 for w in row if w.bold) < len(row)]
    if len(mixed) > 2 and len(mixed) > 0.3 * len(lines):
        for w in words:
            w.bold = False


def headers(pages, size):
    """The lines that are headers, footers and page numbers of scanned pages: {(page, end): lines}, end 0 for the top.

    There the recognised words differ from page to page, and so does their height, because no two pages lie alike. But a header
    stands apart from the text, at about one height, and mostly has the page number beside it or nearly the same words as others.
    pages: {page: (height, its lines from the top down)}; size: the size of the letters of the text."""
    found = {}
    for end in (0, 1):
        likely, keys = {}, {}
        for number, (height, lines) in pages.items():
            lines = lines[::-1] if end else lines
            first = [n for n in lines[:5] if abs(n.y - lines[0].y) < 0.75 * max(n.size, lines[0].size)]
            rest = [n for n in lines if not any(n is m for m in first)]
            far = abs(rest[0].y - first[-1].y) if rest else height
            text = " ".join(n.text for n in sorted(first, key=lambda n: n.x0))
            place = first[0].y / height
            most = (1.6 if PAGE_NUMBER.fullmatch(text) else 1.3) * size
            if (place > 0.17 if end else place < 0.83) or far < 1.5 * first[0].size or first[0].size > most or len(text) > 90:
                continue
            likely[number] = first, place, text
            keys[number] = re.sub(r"[\W\d_]", "", text).lower()
        groups = []  # [words, number of pages] of those that are nearly the same
        for key in keys.values():
            if len(key) > 4 and len(groups) < 60:
                group = next((g for g in groups if same_words(g[0], key)), None)
                if group:
                    group[1] += 1
                else:
                    groups.append([key, 1])
        often = [g[0] for g in groups if g[1] > 2]
        sure = [place for number, (_, place, text) in likely.items()
                if PAGE_NUMBER.search(text) or any(same_words(key, keys[number]) for key in often)]
        found.update({(number, end): first for number, (first, _, text) in likely.items() if PAGE_NUMBER.fullmatch(text)})
        if len(sure) < max(3, 0.3 * len(pages)):
            continue
        middle = median(sure)
        found.update({(number, end): first for number, (first, place, _) in likely.items() if abs(place - middle) < 0.035})
    return found


def same_words(one, other):
    """True if two texts of letters differ only by what was recognised wrongly or by a few more letters."""
    if not one or not other or min(len(one), len(other)) < 0.6 * max(len(one), len(other)):
        return False
    alike = SequenceMatcher(None, one, other, autojunk=False)
    return alike.quick_ratio() > 0.75 and alike.ratio() > 0.75
