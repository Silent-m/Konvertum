"""Hebrew, Arabic and other text written from right to left in PDF files.

A PDF file holds each letter at its place on the page. The reader pdf_to_fb2 takes text from left to right; for a page
written from right to left it works on the mirrored page, so that lines, paragraphs, columns and tables begin where it
expects them. This module gives each letter its place on that page: words of the other direction, such as an English
name or a number in a Hebrew line, are laid out in the order in which they are read.
"""
import ctypes
import re
import unicodedata
from statistics import median

import fb2_bidi

LETTERS_OF_A_LINE = 25  # a line with so many letters belongs to a paragraph in its own language
NOT_RTL = re.compile("[^\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]+")
MATHS = re.compile("[=+<>;\u00b1\u00d7\u00f7\u2190-\u21ff\u2200-\u22ff]")
BRACKETS = "()[]{}"
ALEFS = "\u0622\u0623\u0625\u0627"


class Sign:
    __slots__ = ("number", "char", "x0", "x1", "y", "size", "marks")

    def __init__(self, number, char, x0, x1, y, size):
        self.number, self.char, self.x0, self.x1, self.y, self.size = number, char, x0, x1, y, size
        self.marks = []


def is_mirrored(words):
    """None if the words of a page hold no text from right to left, else whether most of it is."""
    text = " ".join(w.text for w in words)
    return fb2_bidi.book_is_rtl([text]) if fb2_bidi.RTL_LETTERS.search(text) else None


def places(raw, textpage, axis, turned):
    """{number of a letter: (letter, left edge, right edge, height of its line)} for a page, in the order of reading.
    axis: the page is mirrored, x becomes axis - x; None for a page that runs from left to right. turned: a function
    that gives the coordinates of a page that is shown turned, or None."""
    signs, marks = read_signs(raw, textpage, axis, turned)
    lines = rows(signs, axis is not None)
    for mark in marks:
        put_mark(mark, lines)
    parts = [part for line in lines for part in cut(line)]
    settle(parts, axis is not None)
    out = {}
    for part in parts:
        brackets(part, axis is not None)
        for a, b in zip(part, part[1:]):  # slanted letters reach over their neighbours
            if b.x0 < a.x1:
                b.x0 = min(a.x1, (b.x0 + b.x1) / 2)
        for sign in part:
            out[sign.number] = sign.char, sign.x0, sign.x1, sign.y
            for mark in sign.marks:
                out[mark.number] = mark.char, sign.x1, sign.x1, sign.y
    return out


def read_signs(raw, textpage, axis, turned):
    """([Sign], [the marks over and under letters])."""
    x, y, box, matrix = ctypes.c_double(), ctypes.c_double(), raw.FS_RECTF(), raw.FS_MATRIX()
    a, b, c, d = (ctypes.c_double() for _ in range(4))
    signs, marks, groups = [], [], {}
    for n in range(raw.FPDFText_CountChars(textpage)):
        code = raw.FPDFText_GetUnicode(textpage, n)
        if raw.FPDFText_IsGenerated(textpage, n) or code < 32 and code != 2 or not raw.FPDFText_GetCharOrigin(textpage, n, x, y) or \
                not raw.FPDFText_GetLooseCharBox(textpage, n, box):
            continue
        raw.FPDFText_GetMatrix(textpage, n, matrix)
        size = raw.FPDFText_GetFontSize(textpage, n) * ((matrix.c ** 2 + matrix.d ** 2) ** 0.5 or 1)
        size = size if size > 2 else 9
        char = chr(code) if not 0xD800 <= code < 0xE000 else "\ufffd"
        high = y.value
        x0, x1 = min(box.left, box.right), max(box.left, box.right)
        if turned:
            _, high, x0, x1 = turned(x.value, high, box)
        elif not fb2_bidi.RTL.match(char) and x0 < x.value < x0 + 0.3 * size and x.value < x1:
            x0 = x.value  # the tail of j and of a slanted f
        if fb2_bidi.INVISIBLE.match(char):
            continue
        is_mark = unicodedata.combining(char) and fb2_bidi.RTL.match(char)
        if is_mark and not turned and raw.FPDFText_GetCharBox(textpage, n, a, b, c, d):
            x0, x1 = a.value, b.value
        sign = Sign(n, char, x0, x1, high, size)
        (marks if is_mark else signs).append(sign)
        if char == " " or fb2_bidi.RTL.match(char):
            groups.setdefault((round(x.value, 1), round(y.value, 1)), []).append(sign)
    left_out = set()
    for group in groups.values():
        if len(group) > 1:
            left_out.update(share(group, signs))
    letters = {}  # a space without any width that stands inside a letter comes from the marks set over and under it
    for s in signs:
        if s.char != " ":
            letters.setdefault(round(s.y), []).append((s.x0, s.x1))
    beside = {mark.number + step for mark in marks for step in (-1, 1)}
    left_out.update(s.number for s in signs if s.char == " " and s.number in beside and s.x1 - s.x0 < 0.01 and
                    any(a < s.x0 < b for a, b in letters.get(round(s.y), ())))
    signs = [s for s in signs if s.number not in left_out]
    marks = [m for m in marks if m.number not in left_out]
    if axis is not None:
        for sign in signs + marks:
            sign.x0, sign.x1 = axis - sign.x1, axis - sign.x0
    return signs, marks


def share(group, signs):
    """Letters and marks that a file tells for one place: letters drawn as one sign, or a letter with its marks. Give each
    letter its part of the place, from right to left, and its marks; the numbers of the signs that are settled by this."""
    letters = [s for s in group if fb2_bidi.RTL_LETTERS.match(s.char) and not unicodedata.combining(s.char)]
    if not letters:
        return []
    out = [s.number for s in group if s.char == " " and s.x1 - s.x0 < 0.05 * s.size]
    marks = [s for s in group if unicodedata.combining(s.char)]
    low, high = min(s.x0 for s in letters + marks), max(s.x1 for s in letters + marks)
    if len(letters) > 1 and max(s.x0 for s in letters) - min(s.x0 for s in letters) < 0.01:  # nothing tells their order
        if len(letters) == 2 and any(s.char in ALEFS for s in letters) and any(s.char == "\u0644" for s in letters):
            letters.sort(key=lambda s: s.char in ALEFS)
        elif backwards(letters, signs):
            letters.reverse()
    else:
        letters.sort(key=lambda s: -s.x0 - s.x1)
    for mark in sorted(marks, key=lambda s: -s.x0 - s.x1):
        before = [s for s in letters if s.x0 + s.x1 > mark.x0 + mark.x1]
        (before or letters[:1])[-1].marks.append(mark)
        out.append(mark.number)
    if len(letters) == 1 and marks and any(letters[0].x0 < (m.x0 + m.x1) / 2 < letters[0].x1 for m in marks):
        return out  # the file gives the letter the whole place already
    wide = (high - low) / len(letters)
    for n, sign in enumerate(letters):
        sign.x0, sign.x1 = high - (n + 1) * wide, high - n * wide
    return out


def backwards(letters, signs):
    """True if the file names the letters around these from left to right."""
    first, last = min(s.number for s in letters), max(s.number for s in letters)
    for sign in signs:
        if (sign.number == first - 1 or sign.number == last + 1) and abs(sign.y - letters[0].y) < 0.1 * sign.size and sign.char != " ":
            return (sign.x0 < letters[0].x0) == (sign.number < first)
    return False


def rows(signs, mirrored):
    """The signs in lines. A letter with marks may be told at the height of the mark. Letters that are drawn as one, such
    as "ffi", have one place: on a mirrored page the last of them comes first, like the letters around them."""
    lines = []
    for sign in sorted((s for s in signs if not s.marks), key=lambda s: -s.y):
        if lines and abs(lines[-1][-1].y - sign.y) < 0.12 * sign.size and abs(lines[-1][0].y - sign.y) < 0.3 * sign.size:
            lines[-1].append(sign)
        else:
            lines.append([sign])
    for sign in sorted((s for s in signs if s.marks), key=lambda s: -s.y):
        line = min(lines, key=lambda one: abs(one[0].y - sign.y), default=None)
        if line and abs(line[0].y - sign.y) < 0.4 * sign.size:
            sign.y = line[0].y
            line.append(sign)
        else:
            lines.append([sign])
    lines.sort(key=lambda line: -line[0].y)
    for line in lines:
        line.sort(key=lambda s: (s.x0 + s.x1, -s.number if mirrored and not fb2_bidi.RTL.match(s.char) else s.number))
        for a, b in zip(line, line[1:]):  # a letter with marks may be told narrower than its place
            if 0 < b.x0 - a.x1 < 0.36 * b.size and (a.marks or b.marks):
                if b.marks:
                    b.x0 = a.x1
                else:
                    a.x1 = b.x0
    return lines


def put_mark(mark, lines):
    """Give a mark to the letter that it stands over, under or in."""
    middle, best = (mark.x0 + mark.x1) / 2, None
    for line in lines:
        if abs(line[0].y - mark.y) > mark.size:
            continue
        for sign in line:
            if fb2_bidi.RTL_LETTERS.match(sign.char):
                far = max(sign.x0 - middle, middle - sign.x1, 0) + abs(sign.y - mark.y) * 0.3 + \
                    abs(sign.x0 + sign.x1 - 2 * middle) * 0.05
                if best is None or far < best[0]:
                    best = far, sign
    if best and best[0] < mark.size:
        best[1].marks.append(mark)


def cut(line):
    """The parts of a line that stand far from each other, as in columns and cells."""
    parts = [[line[0]]]
    for a, b in zip(line, line[1:]):
        if b.x0 - a.x1 > 1.2 * max(a.size, b.size):
            parts.append([])
        parts[-1].append(b)
    return parts


def settle(parts, mirrored):
    """Put the signs of each part in the order of reading, and lay them out from left to right."""
    stretches = []  # of the other direction, inside a line
    block = []  # lines of a paragraph that runs the other way

    def close():
        if block:
            low, high = min(p[0].x0 for p in block), max(p[-1].x1 for p in block)
            for part in block:
                shift = (high - part[-1].x1) - (part[0].x0 - low)
                for sign in part:
                    sign.x0, sign.x1 = sign.x0 + shift, sign.x1 + shift
            block.clear()
    inserted = foreign_sentences(parts) if mirrored else ()
    for number, part in enumerate(parts):
        text = "".join(s.char for s in part)
        rtl, other = fb2_bidi.counts(text)
        foreign = not rtl and other > 0 or number in inserted if mirrored else rtl > other
        if foreign and mirrored and not rtl and number and re.search(r"^[^.,:;!?].*[.,:;!?]$", text.strip()) and \
                near(parts[number - 1], part) and fb2_bidi.counts("".join(s.char for s in parts[number - 1]))[0]:
            foreign = False  # the full stop at the left end: the last words of a paragraph from right to left
        if foreign and not mirrored and rtl < 3 * other:  # a line of a mixed paragraph
            text += "".join(s.char for p in parts[max(0, number - 1):number + 2] if p is not part and
                            (near(p, part) or near(part, p)) for s in p)
            foreign = fb2_bidi.book_is_rtl([text])
        if foreign:
            turn_round(part, 0, len(part))
            if not mirrored:
                inner(part)
            elif rtl:
                inner_words(part)
            if rtl + other > LETTERS_OF_A_LINE or block and near(block[-1], part):
                if block and not near(block[-1], part):
                    close()
                block.append(part)
                continue
        elif rtl or mirrored:
            kinds = fb2_bidi.resolved(text, mirrored)
            if mirrored:
                names_with_numbers(text, kinds)
            for start, end in formulas(text) if mirrored else ():
                kinds[start:end] = "L" * (end - start)
            start = 0
            while start < len(part):
                end = start
                turned = kinds[start] in ("L", "EN", "AN") if mirrored else kinds[start] == "R"
                while end < len(part) and turned and (kinds[end] == kinds[start] or kinds[end] in (("L", "EN") if mirrored else ("EN", "AN"))):
                    end += 1
                if end - start > 1:
                    turn_round(part, start, end)
                    if not mirrored:
                        inner(part, start, end)
                if end > start and mirrored:
                    stretches.append(part[start:end])
                start = max(end, start + 1)
        close()
    close()
    small = [run for part in parts for run in runs(part)]
    for stretch in stretches:
        raised(stretch, small)


def names_with_numbers(text, kinds):
    """In a line from right to left, "F-16" looks like "16-F" does. It is taken for a name with its number. text: the
    line as on the mirrored page. Changes the kinds of the signs."""
    for m in re.finditer(r"\d+[-\u2013][A-Za-z]*[A-Z](?![A-Za-z])", text):
        kinds[m.start():m.end()] = ["L"] * (m.end() - m.start())


def foreign_sentences(parts):
    """The numbers of the lines on a mirrored page that belong to a paragraph from left to right with a few words from
    right to left in it. Its last line shows that: it has the full stop at its right end, where no line of the other
    direction has one. So does a line of the same paragraph without any letter from right to left, when the last line
    is on the next page. The lines next to such a line with mostly letters from left to right belong to it."""
    likely = {}
    for number, part in enumerate(parts):
        text = "".join(s.char for s in part).strip()
        rtl, other = fb2_bidi.counts(text)
        if (other > max(3 * rtl, LETTERS_OF_A_LINE) or other and not rtl) and text[-1] not in ".,:;!?":
            likely[number] = text, rtl
    # a line that starts with a word from right to left shows it at its left end: it can only join a paragraph
    found = {number for number, (text, rtl) in likely.items()
             if not fb2_bidi.RTL.match(text[-1]) and (text[0] in ".!?" and text[-1].isalpha() or not rtl)}
    for number in sorted(found):
        for step in (-1, 1):
            at = number
            while at + step in likely and at + step not in found and near(parts[min(at, at + step)],
                                                                             parts[max(at, at + step)]):
                at += step
                found.add(at)
    return found


def inner_words(part):
    """The words from right to left inside a line from left to right that turn_round has laid out."""
    kinds = fb2_bidi.resolved("".join(s.char for s in part), False)
    at = 0
    while at < len(kinds):
        stop = at
        while stop < len(kinds) and kinds[at] == "R" and kinds[stop] in ("R", "EN", "AN"):
            stop += 1
        if stop - at > 1:
            turn_round(part, at, stop)
            inner(part, at, stop)
        at = max(stop, at + 1)


def runs(part):
    """The parts of a line without a gap."""
    out = [[]]
    for sign in part:
        if not sign.char.strip() or out[-1] and sign.x0 - out[-1][-1].x1 > 0.3 * sign.size:
            out.append([])
        if sign.char.strip():
            out[-1].append(sign)
    return [run for run in out if run]


def raised(stretch, small):
    """Bring the small numbers and letters above and below the line, as in a formula, along with their stretch of it."""
    size, level = stretch[0].size, stretch[0].y
    low, high = min(s.x0 for s in stretch), max(s.x1 for s in stretch)
    first, found = low, []
    for run in sorted(small, key=lambda r: -r[-1].x1):
        inside = len(run) < 3 and run[0].x0 > low and run[-1].x1 < high and abs(run[0].y - level) < 0.35 * size
        if (run[0].size < 0.85 * size or inside) and 0.05 * size < abs(run[0].y - level) < 0.8 * size and \
                run[0].x0 < high - 0.05 * size and first - 0.12 * size < run[-1].x1 < high + 0.12 * size and \
                not any(fb2_bidi.RTL_LETTERS.match(s.char) for s in run):
            found.append(run)
            first = min(first, run[0].x0)
    if not found:
        return
    for sign in stretch:
        sign.x0, sign.x1 = sign.x0 + first - low, sign.x1 + first - low
    for run in found:
        shift = first + high - run[-1].x1 - run[0].x0
        for sign in run:
            sign.x0, sign.x1 = sign.x0 + shift, sign.x1 + shift


def formulas(text):
    """[(start, end)] of the formulas in a line that is held as on the mirrored page. A formula runs from left to right, but
    its signs and numbers would take the direction of the text around them."""
    out = []
    for m in NOT_RTL.finditer(text):
        start, end = m.span()
        if not (MATHS.search(m.group()) and re.search(r"[A-Za-z\u0370-\u03ff=\u221e]", m.group()) or
                re.search(r"[A-Za-z0-9][()][A-Za-z0-9]", m.group())):
            continue
        while start < end and (text[start] in " .,:" or text[start] in BRACKETS and lonely(text[start:end], 0)):
            start += 1
        while start < end and (text[end - 1] in " .,:" or text[end - 1] in BRACKETS and lonely(text[start:end], -1)):
            end -= 1
        if end - start > 2:
            out.append((start, end))
    return out


def lonely(text, at):
    """True if the bracket at the end of the text has no partner in it; files differ in which one they name."""
    pair = {text[at], fb2_bidi.MIRRORED[text[at]]}
    return sum(c in pair for c in text) % 2 == 1


def near(above, below):
    """True if a line follows another one in the same paragraph."""
    size = below[0].size
    return 0 < above[0].y - below[0].y < 2 * size and abs(above[0].size - size) < 0.1 * size and \
        min(above[-1].x1, below[-1].x1) > max(above[0].x0, below[0].x0)


def inner(part, start=0, end=None):
    """The numbers and foreign words inside a stretch from right to left that turn_round has laid out."""
    end = len(part) if end is None else end
    kinds = fb2_bidi.resolved("".join(s.char for s in part[start:end]), True)
    at = 0
    while at < len(kinds):
        stop = at
        while stop < len(kinds) and kinds[at] in ("L", "EN", "AN") and kinds[stop] == kinds[at]:
            stop += 1
        if stop - at > 1:
            turn_round(part, start + at, start + stop)
        at = max(stop, at + 1)


def turn_round(part, start, end):
    """Turn a stretch of signs round in the place that it has."""
    low, high = part[start].x0, max(s.x1 for s in part[start:end])
    part[start:end] = part[start:end][::-1]
    for sign in part[start:end]:
        sign.x0, sign.x1 = low + high - sign.x1, low + high - sign.x0


def brackets(part, mirrored):
    """Tell opening brackets from closing ones. Files differ in which of the two they name in text from right to left."""
    if not any(fb2_bidi.RTL_LETTERS.match(s.char) for s in part) and not mirrored:
        return
    usual = median([s.size for s in part])
    opened = {}
    for n, sign in enumerate(part):
        if sign.char not in "()[]{}\u00ab\u00bb":
            continue
        free = [n == 0 or not part[n - 1].char.strip() or sign.x0 - part[n - 1].x1 > 0.15 * usual,
                n + 1 == len(part) or not part[n + 1].char.strip() or part[n + 1].x0 - sign.x1 > 0.15 * usual or
                part[n + 1].char in ".,;:!?\u060c\u061b\u061f"]
        pair = sign.char if sign.char in "([{\u00ab" else fb2_bidi.MIRRORED[sign.char]
        opens = free[0] if free[0] != free[1] else not opened.get(pair)
        opened[pair] = opens
        sign.char = pair if opens else fb2_bidi.MIRRORED[pair]
