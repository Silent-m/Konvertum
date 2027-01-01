"""Tables of a PDF file with lines around all their cells: the lines alone tell the rows, the columns and the joined cells."""
import re
from collections import Counter, defaultdict
from statistics import median

NEAR = 4.2  # points between two lines that are drawn as one, and between the ends of lines that meet
MAX_LINES = 20_000  # on one page; more are a drawing
FIGURE = re.compile(r"^[(\[<>≤≥~±+−–-]*\s?\d[\d\s.,:/%-]*\s?[^\W\d_]{0,3}[%€$£₽°)\]]*$|^[-–—]$")


class Grid:
    """A net of lines: xs and ys are its borders from left to right and from top to bottom, cells its parts as (row, column, rows
    taken, columns taken)."""

    def __init__(self, xs, ys, cells):
        self.xs, self.ys, self.cells = xs, ys, cells
        self.open = False  # no lines at its left and right ends
        self.box = xs[0], ys[-1], xs[-1], ys[0]

    def place(self, cell):
        """(left, bottom, right, top) of a cell."""
        row, column, down, across = cell
        return self.xs[column], self.ys[row + down], self.xs[column + across], self.ys[row]


def strokes(boxes, at, start):
    """The lines that lie on each other or go on in one another, as [place, [(from, to)]], sorted by their place. at, start: where
    in a box its place and its beginning stand."""
    out = []
    for box in sorted(boxes, key=lambda b: b[at] + b[at + 2]):
        place = (box[at] + box[at + 2]) / 2
        if out and place - out[-1][0] / out[-1][2] < NEAR and place - out[-1][3] < 2 * NEAR:
            out[-1][0] += place
            out[-1][1].append((box[start], box[start + 2]))
            out[-1][2] += 1
        else:
            out.append([place, [(box[start], box[start + 2])], 1, place])
    found = []
    for total, parts, count, _ in out:
        joined = []
        for a, b in sorted(parts):
            if joined and a <= joined[-1][1] + NEAR:
                joined[-1][1] = max(joined[-1][1], b)
            else:
                joined.append([a, b])
        found.append((total / count, joined))
    return found


def find(across, down, shades=()):
    """The grids of a page, whose lines are the boxes across and down. shades: the boxes of colour on it."""
    if not across or len(down) < 3 or len(across) + len(down) > MAX_LINES:
        return []
    level = [(y, a, b) for y, parts in strokes(across, 1, 0) for a, b in parts if b - a > NEAR]
    upright = [(x, a, b) for x, parts in strokes(down, 0, 1) for a, b in parts if b - a > NEAR]
    if len(level) * len(upright) > 4_000_000:
        return []
    owner = list(range(len(level) + len(upright)))

    def first(n):
        while owner[n] != n:
            owner[n] = owner[owner[n]]
            n = owner[n]
        return n
    for n, (x, low, high) in enumerate(upright):
        for m, (y, left, right) in enumerate(level):
            if left - NEAR <= x <= right + NEAR and low - NEAR <= y <= high + NEAR:
                owner[first(len(level) + n)] = first(m)
    groups = defaultdict(lambda: ([], []))
    for m, line in enumerate(level):
        groups[first(m)][0].append(line)
    for n, line in enumerate(upright):
        groups[first(len(level) + n)][1].append(line)
    out, used = [], set()
    for group in join_open(join_stacked(list(groups.values())), shades):
        grid = build_open(*close_ends(*group))
        if grid:
            out.append(grid)
            used.update(group[0])
    for group in groups.values():  # those that make no table together with what stands close to them
        if not used.intersection(group[0]):
            grid = build_open(*close_ends(*group))
            if grid:
                out.append(grid)
    return out


def join_stacked(groups):
    """Put together two parts of a table that stand right under each other with a narrow gap between them, such as rows over the
    whole width above the rows with columns: both have lines at the same left and right ends."""
    def ends(group):
        level, upright = group
        if not level or len(upright) < 2:
            return None
        left, right = min(line[0] for line in upright), max(line[0] for line in upright)
        low, high = min(line[0] for line in level), max(line[0] for line in level)
        if abs(min(line[1] for line in level) - left) > NEAR or abs(max(line[2] for line in level) - right) > NEAR:
            return None
        return left, right, low, high
    found = sorted(((ends(group), group) for group in groups if ends(group)), key=lambda f: -f[0][3])
    out = [group for group in groups if not ends(group)]
    while found:
        (left, right, low, high), (level, upright) = found.pop(0)
        for n, ((a, b, under, top), (more_level, more_upright)) in enumerate(found):
            if abs(a - left) <= NEAR and abs(b - right) <= NEAR and NEAR < low - top <= 3 * NEAR:
                # The lower part begins at the last line of the upper one.
                level = level + [line for line in more_level if abs(line[0] - top) > NEAR]
                upright = upright + [(x, y0, low if abs(y1 - top) <= NEAR else y1) for x, y0, y1 in more_upright]
                found[n] = ((left, right, under, high), (level, upright))
                break
        else:
            out.append((level, upright))
    return out


def join_open(groups, shades):
    """Put the parts of a table without lines at its sides together: a row with one cell over the whole width, such as the name of
    a part, has no lines down and parts them."""
    whole, out = [], []
    for level, upright in groups:
        ends = level and (min(line[1] for line in level), max(line[2] for line in level))
        if ends and all(ends[0] + 3 * NEAR < line[0] < ends[1] - 3 * NEAR for line in upright):
            whole.append((ends, min(line[1] for line in upright + [(0, line[0], line[0]) for line in level]),
                          max(line[2] for line in upright + [(0, line[0], line[0]) for line in level]), level, upright))
        else:
            out.append((level, upright))
    last = None
    for part in sorted(whole, key=lambda p: (round(p[0][0] / 9), -p[2])):
        ends, low, high, level, upright = part
        if last and all(abs(a - b) <= NEAR for a, b in zip(ends, last[0])) and high <= last[1] + NEAR and (
                last[1] - high < 32 or any(b[0] < ends[0] + NEAR and b[2] > ends[1] - NEAR and b[1] < high + NEAR and b[3] > last[1] - NEAR
                                           for b in shades)):
            last = ends, low, last[2], last[3] + level, last[4] + upright
            out[-1] = last[3:]
        else:
            last = part
            out.append(part[3:])
    return out


def close_ends(level, upright):
    """Add the line that is missing on top of a table or under it, where its lines down go further than its last line across."""
    if len(level) < 2 or not upright:
        return level, upright
    left, right = min(line[1] for line in level), max(line[2] for line in level)
    if not all(left + 3 * NEAR < line[0] < right - 3 * NEAR for line in upright):
        return level, upright
    level = list(level)
    low, high = min(line[1] for line in upright), max(line[2] for line in upright)
    if low < min(line[0] for line in level) - 2 * NEAR:
        level.append((low, left, right))
    if high > max(line[0] for line in level) + 2 * NEAR:
        level.append((high, left, right))
    return level, upright


def build_open(level, upright):
    """The grid of these lines, also where the table has no lines at its left and right ends."""
    if not level or not upright:
        return None
    ends = []
    for side, outer in ((1, min(line[0] for line in upright)), (2, max(line[0] for line in upright))):
        reach = (min if side == 1 else max)(line[side] for line in level)
        if abs(reach - outer) > 3 * NEAR:
            heights = [line[0] for line in level if abs(line[side] - reach) <= NEAR]
            outer_ones = {max(line[0] for line in level), min(line[0] for line in level)}
            if not outer_ones <= set(heights) or len(heights) < 0.6 * len({line[0] for line in level}):
                return None  # some lines end before the others
            ends.append((reach, min(heights), max(heights)))
    grid = build(level, upright + ends)
    wide = max(line[2] for line in level) - min(line[1] for line in level)
    for way in (1, -1):  # a tab with the title on top of the table is no part of it
        rest = sorted(level, key=lambda line: -way * line[0])
        while not grid and len(rest) > 2 and sum(b - a for y, a, b in rest if abs(y - rest[0][0]) <= NEAR) < 0.8 * wide:
            rest = [line for line in rest if abs(line[0] - rest[0][0]) > NEAR]
            grid = len(rest) > 1 and build(rest, [line for line in upright + ends if min(line[2], max(r[0] for r in rest)) -
                                                  max(line[1], min(r[0] for r in rest)) > NEAR])
    if grid:
        grid.open = bool(ends)
    return grid or None


def frames(across, down):
    """The rectangles that four lines make, as boxes."""
    if len(across) + len(down) > MAX_LINES // 10:
        return []
    level = [(y, a, b) for y, parts in strokes(across, 1, 0) for a, b in parts if b - a > 3 * NEAR]
    upright = [(x, a, b) for x, parts in strokes(down, 0, 1) for a, b in parts if b - a > 2 * NEAR]
    out = []
    for n, (x0, low, high) in enumerate(upright):
        for x1, a, b in upright[n + 1:]:
            if x1 - x0 > 3 * NEAR and abs(a - low) < NEAR and abs(b - high) < NEAR and drawn(level, low, x0, x1) and drawn(level, high, x0, x1):
                out.append((x0, low, x1, high))
                break
    return out


def places(lines):
    out = []
    for place in sorted(line[0] for line in lines):
        if not out or place - out[-1] > NEAR:
            out.append(place)
    return out


def drawn(lines, place, a, b):
    """True if a line at this place goes from a to b."""
    covered = sum(max(0, min(high, b) - max(low, a)) for at, low, high in lines if abs(at - place) <= NEAR)
    return covered > 0.8 * (b - a) - 2


def build(level, upright):
    """The grid that these lines make, or None if they leave a cell open or make other shapes."""
    xs, ys = places(upright), places(level)[::-1]
    if len(xs) < 3 or len(ys) < 2 or len(xs) > 60 or len(xs) * len(ys) > 20_000:
        return None
    rows, columns = len(ys) - 1, len(xs) - 1
    if not all(drawn(upright, x, ys[r + 1], ys[r]) for x in (xs[0], xs[-1]) for r in range(rows)) or \
            not all(drawn(level, y, xs[c], xs[c + 1]) for y in (ys[0], ys[-1]) for c in range(columns)):
        return None
    right = [[drawn(upright, xs[c + 1], ys[r + 1], ys[r]) for c in range(columns)] for r in range(rows)]
    under = [[drawn(level, ys[r + 1], xs[c], xs[c + 1]) for c in range(columns)] for r in range(rows)]
    empty = [r for r in range(rows - 1) if not any(under[r])], [c for c in range(columns - 1) if not any(row[c] for row in right)]
    if any(empty):  # lines that part no cells, such as those under the words of a link
        return build([line for line in level if not any(abs(line[0] - ys[r + 1]) <= NEAR for r in empty[0])],
                     [line for line in upright if not any(abs(line[0] - xs[c + 1]) <= NEAR for c in empty[1])])
    taken, cells = set(), []
    for r in range(rows):
        for c in range(columns):
            if (r, c) in taken:
                continue
            wide = high = 1
            while not right[r][c + wide - 1]:
                wide += 1
            while not under[r + high - 1][c]:
                high += 1
            inside = [(m, n) for m in range(r, r + high) for n in range(c, c + wide)]
            if any(at in taken for at in inside) or any(
                    right[m][n] != (n == c + wide - 1) or under[m][n] != (m == r + high - 1) for m, n in inside):
                return None
            taken.update(inside)
            cells.append((r, c, high, wide))
    return Grid(xs, ys, cells) if len(cells) > 1 else None


def share(grid, words):
    """{cell: the words in it}; None if words reach over the lines."""
    held, over = {cell: [] for cell in grid.cells}, 0
    at = {(m, n): cell for cell in grid.cells for m in range(cell[0], cell[0] + cell[2]) for n in range(cell[1], cell[1] + cell[3])}
    for w in words:
        x, y = (w.x0 + w.x1) / 2, w.y + 0.3 * w.size
        column = next((n for n, b in enumerate(grid.xs[1:]) if x < b), len(grid.xs) - 2)
        row = next((n for n, b in enumerate(grid.ys[1:]) if y > b), len(grid.ys) - 2)
        cell = at[row, column]
        x0, _, x1, _ = grid.place(cell)
        over += w.x0 < x0 - 0.3 * w.size or w.x1 > x1 + 0.3 * w.size
        held[cell].append(w)
    return held if over <= 0.03 * len(words) else None


def table_rows(grid, held, lines_of, sideways=()):
    """The rows of the table as pdf_to_fb2.Area has them: [{column: [columns taken, words, rows taken]}]. lines_of(words): the
    lines that the words make. sideways: (x, y) of the letters printed sideways; a row that holds only such is left out, as they
    bring their own."""
    rows = [{} for _ in grid.ys[1:]]
    for cell, words in held.items():
        r, c, high, wide = cell
        if words or high > 1 or wide > 1:
            rows[r][c] = [wide, words, high]
    joined = {m for r, _, high, _ in grid.cells for m in range(r, r + high) if high > 1}
    out = []
    for n, row in enumerate(rows):
        if not row and any(grid.ys[n + 1] < y < grid.ys[n] and grid.xs[0] < x < grid.xs[-1] for x, y in sideways):
            continue
        parts = None if n in joined else records(row, lines_of)
        out += parts or [row]
    return out


def is_loose(grid, held, lines_of):
    """True if lines part only blocks of rows, so that the words have to tell the rows."""
    for row in range(len(grid.ys) - 1):
        found = [lines_of(words) for cell, words in held.items() if cell[0] == row and words]
        if len(found) > 1:
            common = [line for line in found[0] if all(any(abs(line.y - o.y) < 0.3 * line.size for o in other) for other in found[1:])]
            if len(common) > 2 and len(common) > 0.5 * max(map(len, found)):
                return True
    return False


def records(row, lines_of):
    """The rows that stand between two lines of a table without lines between them, such as the sums of a bill; None if the
    row is one."""
    lines = {column: lines_of(cell[1]) for column, cell in row.items() if cell[1]}
    counts = {column: len(found) for column, found in lines.items()}
    first = min(lines, default=0)
    figures = [column for column, found in lines.items() if column != first and len(found) > 2 and
               sum(1 for line in found if FIGURE.match(line.text)) >= 0.8 * len(found)]
    if not figures or counts[first] < 3:
        return None
    size = median(line.size for line in lines[first])
    heights = [line.y for line in lines[first]]
    for column, found in lines.items():
        near = Counter(next((n for n, y in enumerate(heights) if abs(y - line.y) < 0.3 * size), None) for line in found)
        if None in near or max(near.values()) > 1:
            return None
    if max(counts[column] for column in figures) < 0.5 * len(heights):
        return None
    out = [{} for _ in heights]
    for column, found in lines.items():
        for line in found:
            n = min(range(len(heights)), key=lambda k: abs(heights[k] - line.y))
            out[n][column] = [row[column][0], list(line.words), 1]
    return out


def paragraphs(lines, left, right):
    """The lines of a cell between left and right, in groups: a line that had room for the first word of the next one ends its
    paragraph."""
    if len(lines) < 2:
        return [lines] if lines else []
    before, after = [line.words[0].x0 - left for line in lines], [right - line.words[-1].x1 for line in lines]
    edge = min(6, max(1, min(before)))
    centred = max(before) - min(before) > 3 and all(abs(a - b) < 4 for a, b in zip(before, after))
    out = [[lines[0]]]
    for n, (line, below) in enumerate(zip(lines, lines[1:])):
        word = last = below.words[0]
        for w in below.words[1:]:  # some words come in several pieces
            if last.space is True or w.x0 - last.x1 > 0.16 * w.size:
                break
            last = w
        need = last.x1 - word.x0 + 0.25 * word.size
        room = after[n] + (before[n] - edge if centred else 0) - edge
        if need < room - 1 or line.y - below.y > 1.9 * line.size:
            out.append([])
        out[-1].append(below)
    return out
