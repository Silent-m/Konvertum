"""Printed tables of contents in which the page numbers stand in front of the names, in one or more columns."""
import re
from collections import defaultdict

NUMBER = re.compile(r"\d{1,4}|[ivxlc]{1,7}|[IVXLC]{1,7}")
LEAST = 8  # entries


def rows_of(words):
    """The words in rows from the top down, each from left to right."""
    rows = []
    for w in sorted(words, key=lambda w: (-w.y, w.x0)):
        if rows and abs(rows[-1][0].y - w.y) < 0.35 * w.size:
            rows[-1].append(w)
        else:
            rows.append([w])
    for row in rows:
        row.sort(key=lambda w: w.x0)
    return rows


def number_columns(words):
    """[the numbers of each column of entries], from left to right; [] if the page has no such entries."""
    places = defaultdict(list)
    for row in rows_of(words):
        for n, w in enumerate(row[:-1]):
            if NUMBER.fullmatch(w.text) and row[n + 1].x0 - w.x1 > 0.8 * w.size and (not n or w.x0 - row[n - 1].x1 > 0.8 * w.size):
                at = next((x for x in places if abs(x - w.x0) < 2), w.x0)
                places[at].append(w)
    found = [places[x] for x in sorted(places) if len(places[x]) > 3]
    if sum(map(len, found)) < LEAST:
        return []
    values = [[int(w.text) for w in column if w.text.isdigit()] for column in found]
    rising = sum(a <= b for column in values for a, b in zip(column, column[1:]))
    return found if rising >= 0.8 * sum(max(len(column) - 1, 0) for column in values) else []


def entries(words):
    """(the lines of the list, each as its words, from the first column to the last, the words that stand over them, those under
    them); None if the page has no such list. An entry ends with its page number, after dots as in other tables of contents."""
    found = number_columns(words)
    if not found:
        return None
    starts = [min(w.x0 for w in column) - 2 for column in found]
    top = max(w.y + w.size for column in found for w in column)
    last = min(w.y for column in found for w in column)
    numbers = {id(w) for column in found for w in column}
    left = {k: min((w.x0 for w in words if id(w) not in numbers and start < w.x0 < (starts + [1e9])[k + 1] and last - 1 < w.y < top), default=0)
            for k, start in enumerate(starts)}
    if any(w.x0 < starts[0] and last - 1 < w.y < top for w in words):
        return None  # the numbers stand behind the names
    out, low = [], last
    for k, start in enumerate(starts):
        end = (starts + [1e9])[k + 1]
        rows = rows_of([w for w in words if start <= w.x0 < end and w.y < top])
        entry = None
        for n, row in enumerate(rows):
            number = row[0] if id(row[0]) in numbers else None
            names = row[1:] if number else row
            if entry and not number and abs(names[0].size - entry[0].size) < 1 and names[0].x0 > left[k] - 2 and \
                    rows[n - 1][0].y - row[0].y < 1.45 * names[0].size:
                entry[-1].space = True
                entry += names
                low = min(low, names[0].y)
                continue
            if row[0].y < last - 1:
                break  # the foot of the page
            entry = names if number else None
            out.append((names, number))
    lines = []
    for names, number in out:
        if number:
            names[-1].space = number.space = True
            number.text = ". . . . . " + number.text
            number.x0 = number.x1 = names[-1].x1
            number.y, number.size = names[0].y, names[0].size
            names = [*names, number]
        lines.append(names)
    return lines, [w for w in words if w.y >= top], [w for w in words if w.y < low - 1]
