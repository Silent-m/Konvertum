"""The numbered lists at the end of a book, an article or a chapter in a PDF file: literature and notes.

A list of literature stays a list, and the numbers in the text lead to its entries. Notes that are collected at the end
become notes, as if they stood at the foot of the pages."""
import re
from collections import defaultdict

import fb2_cancel

LITERATURE = re.compile(
    r"(?:[\divxlc]+[.)]?\s*)?(?:(?:cited |selected |main )?references(?: and (?:recommended reading|links|further reading|notes))?(?: cited)?|"
    r"(?:selected )?bibliography|literature(?: cited)?|works cited|reference list|"
    r"(?:использованная |цитируемая |цитированная )?литература|список (?:использованной |цитируемой |использованных )?(?:литературы|источников)"
    r"(?: и литературы)?|библиография|библиографический список|источники|"
    r"références(?: bibliographiques)?|bibliographie|ouvrages cités|literatur(?:verzeichnis)?|quellen(?:verzeichnis)?|"
    r"referencias(?: bibliográficas)?|bibliografía|bibliografia|riferimenti bibliografici|literatura|piśmiennictwo)\W*", re.I)
NOTES = re.compile(
    r"(?:[\divxlc]+[.)]?\s*)?(?:(?:end ?|foot)?notes(?: and references| to (?:the )?\w+(?: \w+)?)?|примечания|сноски|"
    r"notes (?:de fin|du chapitre \w+|et références)|(?:end|fuß|fuss)noten|anmerkungen|notas|przypisy|note al testo)\W*", re.I)
YEAR = re.compile(r"(?<!\d)(?:1[6-9]|20)\d\d(?!\d)")
NUMBERS = r"\d{1,3}(?:\s?[,;–—−-]\s?\d{1,3})*"
STYLES = {"[": re.compile(r"\[(" + NUMBERS + r")\]"), "(": re.compile(r"\((" + NUMBERS + r")\)")}
RAISED = re.compile(r"[\[(]?(" + NUMBERS + r"),?[\])]?[.,;:]?")


class Entry:
    __slots__ = ("number", "at", "end", "line")

    def __init__(self, number, at, line):
        self.number, self.at, self.line = number, at, line
        self.end = at + 1


def kind_of_label(line):
    """How the number of an entry is written, so that entries of one list are alike."""
    first = line.words[0]
    return "sup" if first.raised == "sup" else (first.text[:1] if first.text[:1] in "[(" else "") + (
        "." if re.match(r"\W*\d+[.)]", first.text) else "")


def size_of_text(lines, at):
    """The size of the letters of an entry, whose number can stand alone in a small line of its own."""
    alone = len(lines[at].text.strip()) < 5 and at + 1 < len(lines)
    return max(lines[at].size, lines[at + 1].size) if alone else lines[at].size


def chains(lines, label_of):
    """[[Entry]]: numbers 1, 2, 3... at the beginnings of lines that follow each other with nothing but the text of
    the entries between them."""
    found, active = [], None
    size = kind = letters = None
    foreign = 0  # letters of other sizes since the last entry
    for at, line in enumerate(lines):
        if at % 2000 == 0:
            fb2_cancel.check()
        label = label_of(line)
        number = int(label) if label and label.isdigit() else None
        # Text can stand over the list in both columns of a page; it is read between two entries then.
        reach = 120 if active and kind[:1] == "[" and len(active) > 2 else 40
        if active and number and 0 < number - active[-1].number <= 2 and kind_of_label(line) == kind and abs(line.size - size) < 0.6 and \
                at - active[-1].at <= reach and foreign <= 50 * reach - 1800:
            active.append(Entry(number, at, line))
            foreign = 0
        elif number == 1:
            if active:
                found.append(active)
            active, size, kind, foreign = [Entry(1, at, line)], line.size, kind_of_label(line), 0
            letters = size_of_text(lines, at)
        elif active:
            foreign += len(line.text) if line.size > letters + 0.6 else 0
            if at - active[-1].at > reach or foreign > 50 * reach - 1800:
                found.append(active)
                active = None
    if active:
        found.append(active)
    return found


def finish(chain, lines):
    """Give the entries the lines that belong to them."""
    for a, b in zip(chain, chain[1:]):
        a.end = next((n for n in range(a.at + 1, b.at) if lines[n].size > size_of_text(lines, a.at) + 0.6), b.at)
    last = chain[-1]
    usual = max(3, sorted(e.end - e.at for e in chain[:-1])[-1] + 2) if len(chain) > 1 else 6
    while last.end < len(lines) and last.end - last.at < usual:
        a, b = lines[last.end - 1], lines[last.end]
        if abs(a.size - b.size) > 0.5 or b.share("bold") > 0.9 and a.share("bold") < 0.5 or b.column == a.column and not 0 < a.y - b.y < 1.45 * max(a.pitch, a.size):
            break
        last.end += 1


def expand(text):
    """The numbers of "3, 5-7", or [] if they make no sense."""
    out = []
    for part in re.split(r"\s?[,;]\s?", text):
        ends = [int(n) for n in re.split(r"\s?[–—−-]\s?", part) if n]
        if len(ends) == 2 and ends[0] < ends[1] <= ends[0] + 60:
            out += range(ends[0], ends[1] + 1)
        elif len(ends) == 1:
            out.append(ends[0])
        else:
            return []
    return out


def marks_in(lines, skip):
    """{style: [(numbers, at, line, first letter, end)]} for the numbers in brackets and the raised ones in the text."""
    out = defaultdict(list)
    for at, line in enumerate(lines):
        if at in skip:
            continue
        for style, pattern in STYLES.items():
            if style in line.text:
                for m in pattern.finditer(line.text):
                    out[style].append((expand(m.group(1)), at, line, *m.span(1)))
        place = 0
        before = None
        for w in line.words:
            place = line.text.find(w.text, place)
            if w.raised == "sup":
                m = RAISED.fullmatch(w.text)
                power = before is not None and (before.raised == "sub" or before.math or len(before.text) == 1 and before.italic or
                                                before.text[-1:].isdigit() and w.text.isdigit()) or before is None
                if m and not power:
                    out["sup"].append((expand(m.group(1)), at, line, place + m.start(1), place + m.end(1)))
            before = w
            place += len(w.text)
    return out


def words_at(line, first, end):
    """[(word, first letter, end)] of a part of the text of a line."""
    out, place = [], 0
    for w in line.words:
        place = line.text.find(w.text, place)
        a, b = max(first, place), min(end, place + len(w.text))
        if a < b:
            out.append((w, a - place, b - place))
        place += len(w.text)
    return out


def heading_before(lines, at):
    """"literature", "notes" or "" by the line above the list."""
    for line in lines[max(0, at - 3):at][::-1]:
        text = line.text.strip()
        if LITERATURE.fullmatch(text):
            return "literature"
        if NOTES.fullmatch(text):
            return "notes"
    return ""


class Lists:
    """What has been found in one file: taken (ids of the lines that are no footnotes of their page), entries (the lines
    that begin an entry), notes [(entry lines, word of the mark)], gone (ids of headings that have nothing left under
    them) and links [(entry line, number, line, first letter, end)]."""

    def __init__(self):
        self.taken, self.entries, self.gone = set(), set(), set()
        self.notes, self.links = [], []


def find_lists(lines, label_of):
    """The lists of literature and notes among all lines of a file in reading order."""
    out = Lists()
    found = []
    for chain in chains(lines, label_of):
        head = heading_before(lines, chain[0].at)
        if not head and found and 0 < chain[0].at - found[-1][0][-1].end <= 4:
            head = found[-1][1]  # the notes to the next chapter
        if len(chain) >= (3 if head else 6):
            finish(chain, lines)
            found.append((chain, head))
    if not found:
        return out
    skip = {at for chain, _ in found for at in range(chain[0].at, chain[-1].end)}
    marks = marks_in(lines, skip)
    pages = defaultdict(set)  # where each number is marked
    for style in marks.values():
        for numbers, _, line, _, _ in style:
            for n in numbers:
                pages[n].add(line.page)
    found = [(chain, head) for chain, head in found if head or
             sum(1 for e in chain if e.line.page in pages[e.number]) < 0.5 * len(chain)]  # else notes at the foot of a page
    left = []  # lists whose marks are not in the chapter before them
    begin = 0
    for chain, head in found:
        text = [" ".join(n.text for n in lines[e.at:e.end]) for e in chain]
        dated = sum(1 for t in text if YEAR.search(t)) >= 0.6 * len(text)
        place = (begin, chain[0].at) if len(found) > 1 else (0, len(lines))
        begin = chain[-1].end
        if not settle(out, chain, head, dated, {s: [m for m in some if place[0] <= m[1] < place[1]] for s, some in marks.items()}, lines):
            left.append((chain, head, dated))
    if left and len(found) > 1:
        share_out(out, left, marks, lines)
    return out


def share_out(out, left, marks, lines):
    """Notes of all chapters collected at the end of the book: the numbers in the text begin again in each chapter."""
    first = left[0][0][0].at
    for style in ("sup", "[", "("):
        runs = []
        for mark in marks.get(style, ()):
            if mark[1] >= first or len(mark[0]) != 1:
                continue
            if not runs or mark[0][0] == 1 and runs[-1][-1][0][0] > 1:
                runs.append([])
            runs[-1].append(mark)
        place = done = 0
        for chain, head, dated in left:
            for n in range(place, len(runs)):
                if len({m[0][0] for m in runs[n]} & {e.number for e in chain}) >= 0.6 * max(len(chain), len({m[0][0] for m in runs[n]})):
                    done += settle(out, chain, head, dated, {style: runs[n]}, lines)
                    place = n + 1
                    break
        if done:
            return


def settle(out, chain, head, dated, marks, lines):
    """Decide what a list is, by its heading and the marks that belong to it. False if no marks belong to it."""
    numbers = {e.number for e in chain}
    best, covered = None, set()
    for style, some in marks.items():
        hit = {n for m in some for n in m[0]} & numbers
        wrong = sum(1 for m in some for n in m[0] if n > chain[-1].number)
        if len(hit) > len(covered) and (style != "(" or len(hit) >= 0.7 * len(chain)) and wrong <= 0.2 * len(some):
            best, covered = style, hit
    if len(covered) < 0.5 * len(chain):
        if head == "literature" or dated and len(chain) > 5:
            keep(out, chain, lines)
            return True
        return False
    some = marks[best]
    single = [m[0][0] for m in some if len(m[0]) == 1]
    steady = sum(1 for a, b in zip(single, single[1:]) if b > a) >= 0.9 * (len(single) - 1)
    once = len(set(single) & numbers) >= 0.7 * len(chain) and len(some) <= 1.2 * len(chain) and steady
    if not head and not dated and not (once and best != "(" and len(chain) > 7 and len(covered) >= 0.9 * len(chain) and
                                       len(some) <= 1.05 * len(chain)):
        return False  # steps or parts that only happen to be numbered
    if once and (head == "notes" or not head and best == "sup" and not dated):
        first = {}
        for m in some:
            words = words_at(m[2], m[3], m[4])
            if len(m[0]) == 1 and len(words) == 1:
                first.setdefault(m[0][0], words[0][0])
        whole = True
        for e in chain:
            if e.number in first:
                out.notes.append((lines[e.at:e.end], first[e.number]))
                out.taken.update(map(id, lines[e.at:e.end]))
            else:
                whole = False
                out.entries.add(id(e.line))
        if whole:
            out.gone.update(map(id, title_of(lines, chain[0])))
        return True
    keep(out, chain, lines)
    places = {e.number: e.line for e in chain}
    for _, _, line, a, b in some:
        for m in re.finditer(r"\d{1,3}", line.text[a:b]):
            if int(m.group()) in places:
                out.links.append((places[int(m.group())], int(m.group()), line, a + m.start(), a + m.end()))
    return True


def title_of(lines, first):
    """The heading "Notes" before the first entry, and the number or name of a chapter between them."""
    before = lines[max(0, first.at - 3):first.at]
    for n, line in enumerate(before):
        if NOTES.fullmatch(line.text.strip()):
            rest = before[n:]
            return rest if all(len(r.text) < 80 and not r.text.rstrip().endswith((".", ",")) for r in rest) else []
    return []


def keep(out, chain, lines):
    """The entries stay where they are, each a paragraph of its own."""
    for e in chain:
        out.entries.add(id(e.line))
        out.taken.update(map(id, lines[e.at:e.end]))
