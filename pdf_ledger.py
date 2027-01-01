"""Statements and bills in PDF files: rows of a date or a name, some words and an amount, without lines between them.

Each entry must keep its amounts in their own columns (paid out or paid in), also where a column is empty on a whole page. The names
over the columns tell where they are; short lists of amounts without such names are told by their equal parts.
"""
import re
from statistics import median

AMOUNT = re.compile(r"[-+\u2212–]?\s?(?:[€$£]\s?)?\d{1,3}(?:[ .,'’\xa0\u202f]?\d{3})*[.,]\d{2}\s?(?:[€$£%*]|EUR|[-+\u2212]|CR|DR|[CD])?")
NAME = re.compile(r"[^\W\d_]{2}")


def find(words, free):
    """[(box, borders of the columns, rows)] of the tables among the words of a page, a row as pdf_to_fb2.Area has it.
    free: whether a box touches no other table."""
    levels = levels_of([w for w in words if w.text.strip("\ufffd")])
    lines = [groups_of(level, 0.9) for level in levels]
    out, n = [], 0
    while n < len(lines):
        found = named(levels, lines, n) or bare(levels, n)
        if found and free(found[0]):
            out.append(found[:3])
            n = found[3]
        else:
            n += 1
    return out


def levels_of(words):
    """The words of a page line by line, each line from left to right. An amount can stand a little lower than its text."""
    levels = []
    for w in sorted(words, key=lambda w: -w.y):
        if levels and levels[-1][0].y - w.y < 0.4 * max(w.size, 5):
            levels[-1].append(w)
        else:
            levels.append([w])
    return [sorted(level, key=lambda w: w.x0) for level in levels]


def groups_of(level, room):
    """The words of a line in groups with more than this room, in parts of their size, between them."""
    groups = [[level[0]]]
    for w in level[1:]:
        if w.x0 - groups[-1][-1].x1 > room * w.size:
            groups.append([])
        groups[-1].append(w)
    return groups


def text_of(group):
    return " ".join(w.text for w in group)


def named(levels, lines, n):
    """A table whose columns have names, which stand in line n."""
    head = lines[n]
    if not 3 <= len(head) <= 12 or any(len(g) > 6 or len(text_of(g)) > 45 or not NAME.search(text_of(g)) or AMOUNT.search(text_of(g)) for g in head):
        return None
    size = median(w.size for w in levels[n])
    left, right = head[0][0].x0 - 3, head[-1][-1].x1 + 8
    gaps = [(a[-1].x1, b[0].x0) for a, b in zip(head, head[1:])]  # between two names
    if n and levels[n - 1][0].y - levels[n][0].y < 1.6 * size and sum(1 for g in lines[n - 1] if any(
            g[0].x0 < h[-1].x1 and g[-1].x1 > h[0].x0 for h in head)) > 1:
        return None  # names of several lines: this one alone does not tell the columns
    held, k, outside = [], n + 1, 0
    while k < len(levels):
        inner = [w for w in levels[k] if w.x1 > left and w.x0 < right]
        if inner:
            above = (held[-1] if held else levels[n])[0].y
            if inner[0].x0 < left or inner[-1].x1 > right or above - inner[0].y > 7 * size:
                break
            less = [narrowed(gap, inner, head, m) for m, gap in enumerate(gaps)]
            if any(b - a < 2 for a, b in less):
                break
            gaps = less
            held.append(inner)
            outside += levels[k][0].x1 <= left
        k += 1
    if len(held) < 3 or outside > 0.5 * len(held):  # or the names of the rows stand before the first column
        return None
    columns = [[] for _ in head]

    def place(w):
        return sum(1 for a, b in gaps if (w.x0 + w.x1) / 2 > (a + b) / 2)
    for level in [levels[n], *held]:
        for w in level:
            columns[place(w)].append(w)
    figures = [0] * len(head)
    entries = double = 0
    for level in held:
        said = {}
        for w in level:
            said.setdefault(place(w), []).append(w)
        entries += 0 in said
        for m, group in said.items():
            figures[m] += m > 0 and bool(AMOUNT.fullmatch(text_of(group)))
            double += sum(1 for w in group if AMOUNT.fullmatch(w.text) and len(w.text) > 3) > 1
    if double > 0.1 * entries:  # two columns would become one
        return None
    if entries < 3 or sum(figures) < 0.6 * entries:
        return None
    borders = [left - 2]
    for m, (a, b) in enumerate(gaps):
        borders.append(min(a + 3, (a + b) / 2) if figures[m] else max(a + 1, min(b - 3, a + 30)) if m + 1 < len(figures) and figures[m + 1] else max(b - 3, (a + b) / 2))
    borders.append(max([right - 5] + [w.x1 + 3 for w in columns[-1]]))
    rows = [row_of([levels[n]], place)]
    row, last = [], None
    for level in held:
        told = {place(w) for w in level}
        with_figure = any(figures[m] for m in told)
        if row and not (0 in told or last[0].y - level[0].y > 1.6 * size or with_figure and any(figures[place(w)] for one in row for w in one)):
            row.append(level)
        else:
            if row:
                rows.append(row_of(row, place))
            row = [level]
        last = level
    rows.append(row_of(row, place))
    return box_of([levels[n], *held]), borders, rows, k


def narrowed(gap, level, head, m):
    """What is left of the gap between the names m and m + 1 over these words."""
    a, b = gap
    middle = (head[m][-1].x1 + head[m + 1][0].x0) / 2
    for group in groups_of(level, 0.6):
        x0, x1 = group[0].x0, group[-1].x1
        if x1 <= a or x0 >= b:
            continue
        # to which of the two columns does it belong? An amount ends where its column ends.
        ends = x0 > head[m][0].x0 - 3 and x1 < b or x1 < middle
        begins = x0 > a and x0 > head[m + 1][0].x0 - 60 and x1 > head[m + 1][0].x0
        if begins and not x0 < head[m][-1].x1:
            b = min(b, x0)
        elif ends or x0 <= head[m][0].x0 + 3 or x0 < head[m][-1].x1:
            a = max(a, x1)
        elif abs(x1 - head[m + 1][-1].x1) < abs(x0 - head[m][0].x0):
            b = min(b, x0)
        else:
            a = max(a, x1)
    return a, b


def bare(levels, n):
    """Lines with the same number of parts, the last of them an amount and all amounts under each other."""
    def parts(level):
        groups = groups_of(level, 1.2)
        begins = starts(levels, n)
        while len(groups) > 3 and begins is not None and groups[0][-1].x1 < begins - 3:  # a word beside the list
            groups.pop(0)
        return groups if 3 <= len(groups) <= 8 and AMOUNT.fullmatch(text_of(groups[-1])) and NAME.search(text_of(groups[0])) else None
    first = parts(levels[n])
    if not first:
        return None
    held, k = [first], n + 1
    size = first[0][0].size
    while k < len(levels):
        level = parts(levels[k])
        if not level or len(level) != len(first) or abs(level[0][0].x0 - first[0][0].x0) > 2 or abs(level[-1][-1].x1 - first[-1][-1].x1) > 4 or \
                held[-1][0][0].y - level[0][0].y > 3 * size:
            break
        held.append(level)
        k += 1
    if len(held) < 3:
        return None
    borders = [min(line[0][0].x0 for line in held) - 3]
    for m in range(len(first) - 1):
        end, start = max(line[m][-1].x1 for line in held), min(line[m + 1][0].x0 for line in held)
        if start < min(line[m][-1].x1 for line in held):
            return None
        borders.append(max(end + 3, start - 3))
    borders.append(max(line[-1][-1].x1 for line in held) + 3)
    if any(b - a < 8 for a, b in zip(borders, borders[1:])):
        return None
    rows = [{m: [1, list(group)] for m, group in enumerate(line)} for line in held]
    return box_of([[w for group in line for w in group] for line in held]), borders, rows, k


def starts(levels, n):
    """Where most of the lines from line n on begin."""
    lefts = [round(level[0].x0 / 3) for level in levels[n:n + 4]]
    best = max(set(lefts), key=lefts.count)
    return min(level[0].x0 for level in levels[n:n + 4] if round(level[0].x0 / 3) == best) if lefts.count(best) > 1 else None


def row_of(levels, place):
    row = {}
    for level in levels:
        said = {}
        for w in level:
            said.setdefault(place(w), []).append(w)
        for m, group in said.items():
            row[m] = [1, [*row[m][1], None, *group]] if m in row else [1, group]
    return row


def box_of(levels):
    words = [w for level in levels for w in level]
    return (min(w.x0 for w in words) - 1, min(w.y - 0.3 * w.size for w in words), max(w.x1 for w in words) + 1,
            max(w.y + 0.8 * w.size for w in words))
