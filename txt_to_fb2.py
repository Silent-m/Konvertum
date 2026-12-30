"""Plain text (.txt) to FictionBook 2 (.fb2).

The encoding is found by itself: UTF-8, UTF-16, Windows-1251, KOI8-R, DOS (866) or Western
(Windows-1252). Paragraphs are found in the three usual ways of writing a book as plain text:
one line per paragraph, paragraphs separated by empty lines, or lines broken at a fixed width with
an indent at the start of each paragraph. Chapters are found from lines such as "Chapter 1",
"Глава 1", "Часть первая", "Prologue" or a lone Roman number, and from short lines set apart by
empty lines, as this program's own text files write headings. The title and authors are taken
from the first lines, and notes written as [1] with a "Notes" list at the end become real notes.
"""
import bisect
import itertools
import re
from collections import Counter
from pathlib import Path

from lxml import html as lxml_html

import book_extras as extras
import fb2_cancel
import fb2_encoding
import fb2_rules
from html_to_fb2 import (
    EPUB_NS, NOTE_TITLES, TOC_TITLES, DocumentError, Pictures, decode_text, looks_like_names, page_book, read_document,
    split_names)
from zip_limits import ElementBudget

WORDS_1 = r"(?:часть|книга|том|раздел|part|book|volume|частина|кніга)"
WORDS_2 = r"(?:глава|chapter|розділ|раздзел)"
WORDS_ALONE = (r"(?:пролог|эпилог|предисловие|послесловие|введение|заключение|вступление|от автора|интерлюдия|"
               r"приложение|prologue|epilogue|preface|foreword|introduction|afterword|conclusion|interlude|"
               r"appendix|пролог|епілог|передмова|післямова)")
NUMBER = (r"(?:\d{1,4}|[IVXLCDM]{1,8}|первая|вторая|третья|четвертая|четвёртая|пятая|шестая|седьмая|восьмая|"
          r"девятая|десятая|первый|второй|третий|one|two|three|four|five|six|seven|eight|nine|ten|eleven|"
          r"twelve|first|second|third|fourth|fifth|[a-zа-я]+(?:ая|ый|ой|ий))")
HEADING_1 = re.compile(rf"^{WORDS_1}\s+{NUMBER}\b.*$", re.I)
HEADING_2 = re.compile(rf"^{WORDS_2}\s+{NUMBER}\b.*$", re.I)
HEADING_ALONE = re.compile(rf"^{WORDS_ALONE}\b[^.!?]*[.!?]?$", re.I)
# Chapter titles in other languages, and acts and scenes of plays. They count only between empty lines.
FOREIGN_1 = r"(?:livre|partie|tome|libro|parte|tomo|livro|buch|teil|band|bok|del|część|księga|díl|kniha|rész)"
FOREIGN_2 = (r"(?:chapitre|chant|cap[ií]tulo|capitolo|canto|kapitel|kapitlet|gesang|kapittel|hoofdstuk|rozdział|kapitola|"
             r"fejezet|luku|runo|act|acte|acto|atto|ato|akt|aufzug|scene|scène|escena|scena|auftritt|stave|akten|scenen|"
             r"песнь|акт|действие|явление|выход|сцена|картина)")
ORDINAL = (r"(?:premi(?:er|ère)|second[eo]?|[^\W\d_]+ième|dernier|dernière|primer[oa]?|segund[oa]|tercer[oa]?|cuart[oa]|"
           r"quint[oa]|sext[oa]|s[eé][pt]?tim[oa]|decim[oa]|o[ci]tav[oa]|ottav[oa]|noven[oa]|non[oa]|décim[oa]|"
           r"primeir[oa]|terceir[oa]|quart[oa]|prim[oa]|"
           r"terz[oa]|(?:erst|zweit|dritt|viert|fünft|sechst|siebent|siebt|acht|neunt|zehnt)e[rs]?|første|första|"
           r"anden|andet|annen|andre|andra|tred[ij]e|fj[eä]rde|fj[aä]rde|femte|sjette|sjätte|"
           r"last|fourth|fifth|sixth|seventh|eighth|ninth|tenth)")
OWN_NAMES = r"(?:kapitel|kapitlet|kapittel|hoofdstuk|rozdział|kapitola|fejezet|luku|runo|aufzug|auftritt|akten|scenen)"
OTHER = {level: re.compile(
    rf"^(?:{names}\s+(?:{NUMBER}|{ORDINAL})(?:\s*[.:—–-].*)?|(?:{ORDINAL}|\d{{1,3}}\.|[IVXLC]+\.)\s+{names}[.:]?"
    rf"|[^\W\d_]+\s+{OWN_NAMES}[.:]?)$", re.I) for level, names in ((1, FOREIGN_1), (2, FOREIGN_2))}
ROMAN_OR_NUMBER = re.compile(r"^(?:[IVXLCDM]{1,8}|\d{1,3})\.?$")
SEPARATOR = re.compile(r"^(?:[*⁂~#=•·-]\s*){3,}$|^⁂$")
NOTE_LINE = re.compile(r"^\[(\d{1,4})\]\s*(.*)$")
NOTE_MARK = re.compile(r"\[(\d{1,4})\]")
SPEECH = re.compile(r"^[—–-]\s|[.!?…][\"'»”’)]*$")  # a short sentence or line of speech after "* * *" is no title
MAX_HEADING = 100
NUMBERED = re.compile(r"^(\d{1,2}(?:\.\d{1,3}){0,4})\.?\s+([^\W\d_a-zа-яё].*)$")  # "2.1. Scope", as in reports
LEADERS = re.compile(r"\.{4}|(?:\. ){3}|\s\d+$")  # a line of a table of contents
MARKER = re.compile(r"^\*{3}\s*START OF (?:THE|THIS) PROJECT GUTENBERG .*\*{3}$", re.I)
BY = re.compile(r"^(?:by|por|par|von|di|av|af|door|автор:?)\s+(.+)$", re.I)
OF_NAMES = re.compile(r"\s(?:de|da|do|dos|du|von|van|der|del|della|di|af|av)\s")
DETAIL = re.compile(r"^(Title|Author|Language|Translator):\s*(\S.*)$")  # as Project Gutenberg begins its texts
LANGUAGES = {"english": "en", "french": "fr", "german": "de", "italian": "it", "spanish": "es", "portuguese": "pt",
             "dutch": "nl", "swedish": "sv", "danish": "da", "norwegian": "no", "finnish": "fi", "hungarian": "hu",
             "polish": "pl", "czech": "cs", "russian": "ru", "chinese": "zh", "japanese": "ja", "greek": "el",
             "latin": "la", "esperanto": "eo", "catalan": "ca", "hebrew": "he", "arabic": "ar", "persian": "fa",
             "farsi": "fa", "urdu": "ur", "bulgarian": "bg", "icelandic": "is"}


KANJI = re.compile("[々〆〇ヶ㐀-䶿一-鿿豈-﫿𠀀-𲎯]")
READING = re.compile(r"｜([^｜《》\n]{1,40})《([^《》\n]{1,40})》|"
                     r"(?<=[々〆〇ヶ㐀-䶿一-鿿豈-﫿𠀀-𲎯A-Za-zＡ-Ｚａ-ｚ］])《([ぁ-ゖァ-ヺー・ゝゞヽヾ　 ]{1,40})》")
LATIN_WORD = re.compile(r"[A-Za-zＡ-Ｚａ-ｚ]+$")
MAX_WORD = 100  # signs before a reading that can belong to its word
SPACE_OR_MARK = re.compile(r"[\s\x14\x15]")
READING_KEY = re.compile(r"^-{10,}\s*$.*?^-{10,}\s*$", re.M | re.S)  # the lines that explain the signs in the text


def same_words(text, names):
    """True if the names hold every word of the text except "and" and its like."""
    held = {word for name in names for word in re.findall(r"\w+", name.lower())}
    return set(re.findall(r"\w+", text.lower())) <= held | {"and", "und", "et", "y", "e", "и"}


class Line:
    __slots__ = ("text", "start", "indent", "blank_before", "blank_after", "marked")

    def __init__(self, text, start, marked=False):
        self.text = text
        self.start = start  # the spaces before it
        self.marked = marked  # the file itself marks the line as a heading
        self.indent = len(start)
        self.blank_before = 0
        self.blank_after = 0


def without_page_lines(text):
    """text without the line at the top and at the foot of each page, such as "Report 12  May 1998" and "[Page 7]",
    in a text typed page by page with form feeds between the pages. A paragraph that goes on over a page stays one."""
    pages = [page.split("\n") for page in text.replace("\r\n", "\n").replace("\r", "\n").split("\f")]
    if len(pages) < 3 or len(pages) > 20000:
        return text

    def edge(page, last):
        order = range(len(page) - 1, -1, -1) if last else range(len(page))
        return next((n for n in order if page[n].strip()), None)

    def same(last):
        """{page number: line number} for the lines at one edge of the pages that repeat."""
        kinds = {}
        for number, page in enumerate(pages):
            n = edge(page, last)
            line = " ".join(page[n].split()) if n is not None else ""
            if not line or len(line) > 120 or HEADING_1.match(line) or HEADING_2.match(line):
                continue
            digits = re.findall(r"\d+", line)
            # The last number on the line counts the pages, or the whole line is always the same.
            kinds.setdefault(line, set()).add((number, n))
            if digits and len(digits[-1]) < 6:
                before, _, after = line.rpartition(digits[-1])
                kinds.setdefault((before, after, int(digits[-1]) - number), set()).add((number, n))
        best = max(kinds.values(), key=len, default=())
        return dict(best) if len(best) >= max(2, 0.6 * (len(pages) - 1)) else {}
    heads, feet = same(False), same(True)
    if not feet and not heads:
        return text
    for places in (heads, feet):
        for number, n in places.items():
            pages[number][n] = ""
    whole = []
    for number, page in enumerate(pages):
        while page and not page[-1].strip():
            page.pop()
        if number and whole:
            while page and not page[0].strip():
                page.pop(0)
            goes_on = page and page[0].strip()[:1].islower() and not re.search(r"[.!?:]$", whole[-1])
            if not goes_on:
                whole.append("")
        whole += page
    return "\n".join(whole)


def without_readings(text):
    """(text, places) of a Japanese text in which some libraries put the reading of a word after it, 吾輩《わがはい》,
    and a ｜ before a word whose beginning is not clear. The text comes back with the words alone, and places says where
    the readings belong: [(place of the word, its length, its reading)], counted in signs other than spaces. 《》 also
    stands for quotation marks, so nothing changes unless nearly all of these signs hold a reading. The lines at the
    start that explain the signs stay as they are."""
    if text.count("《") < 3:
        return text, []
    head = READING_KEY.search(text, 0, 5000)
    start = head.end() if head and "《》" in head.group() else 0
    parts, places, at = [text[:start]], [], start
    size = letters(parts[0])
    for m in READING.finditer(text, start):
        before = text[at:m.start()]
        word = m.group(1) or word_before(before)
        parts += [before, m.group(1) or ""]
        size += letters(before) + letters(m.group(1) or "")
        length = letters(word)
        if length:
            places.append((size - length, length, m.group(2) or m.group(3)))
        at = m.end()
    readings = len(places)
    if readings < 3 or readings < 0.9 * text.count("《", start):
        return text, []
    return "".join(parts) + text[at:], places


def letters(text):
    """The number of signs in text other than spaces and the marks that some libraries put around headings."""
    return len(SPACE_OR_MARK.sub("", text))


def word_before(text):
    """The word at the end of text that a reading after it belongs to: Chinese characters, with the notes that describe
    those that a file cannot hold (※［＃...］), or Latin letters."""
    text = text[-MAX_WORD:]
    m = LATIN_WORD.search(text)
    if m:
        return m.group()
    end = len(text)
    while end:
        if text[end - 1] == "］":
            opening = text.rfind("［", 0, end)
            if opening < 0:
                break
            end = opening - (text[opening - 1:opening] == "※")
        elif KANJI.match(text[end - 1]):
            end -= 1
        else:
            break
    return text[end:]


SAME = 16  # so many equal signs say that two texts go on together
MOST_CHANGES = 60  # signs that differ at one place, before a whole part is taken as missing


def equal_length(one, two, i, j):
    """How many signs are equal in the texts one from i on and two from j on."""
    if one[i:i + 1] != two[j:j + 1]:
        return 0
    size, step = 0, 16
    while True:
        first, second = one[i + size:i + size + step], two[j + size:j + size + step]
        if first == second and first:
            size, step = size + len(first), step * 2
        elif step > 1:
            step //= 2
        else:
            return size


def small_changes(one, two, i, j):
    """The equal parts [(place in one, place in two, length)] behind i and j up to the first long one, with as few signs
    left out between them as possible. If there is no long one, as with notes that follow one another closely, those of
    the way that leads furthest; None if the texts have too little in common."""
    ends, steps = {}, []  # ends: how much further one is than two: how far it is; steps: the same at each step
    for changes in range(MOST_CHANGES + 1):
        fb2_cancel.check()
        steps.append(dict(ends))
        for ahead in range(-changes, changes + 1, 2):
            x = way_to(ends, changes, ahead)[0]
            y = x - ahead
            size = equal_length(one, two, i + x, j + y) if y >= 0 and i + x <= len(one) and j + y <= len(two) else 0
            ends[ahead] = x + size
            if size and (size >= SAME or j + y + size == len(two)):
                return way_back(steps, changes, ahead, x + size, i, j)
    ahead = max(range(-changes, changes + 1, 2), key=lambda ahead: 2 * ends[ahead] - ahead)
    parts = way_back(steps, changes, ahead, ends[ahead], i, j)
    if sum(part[2] for part in parts) < changes // 4 or parts[-1][0] + parts[-1][2] > len(one) or \
            parts[-1][1] + parts[-1][2] > len(two):
        return None
    return parts


def way_to(ends, changes, ahead):
    """(how far one is, where it came from) after one more change on the way that ends ahead signs further in one."""
    if not changes:
        return 0, 0
    if ahead == -changes or ahead != changes and ends[ahead - 1] < ends[ahead + 1]:
        return ends[ahead + 1], ahead + 1
    return ends[ahead - 1] + 1, ahead - 1


def way_back(steps, changes, ahead, end, i, j):
    """The equal parts on the way that small_changes found."""
    parts = []
    for step in range(changes, -1, -1):
        x, before = way_to(steps[step], step, ahead)
        parts.append((i + x, j + x - ahead, end - x))
        if step:
            ahead, end = before, steps[step][before]
    return parts[::-1]


def equal_parts(whole, page):
    """[(place in whole, place in page, length)]: where page holds the signs of whole, in the same order. They are
    compared from the end, as what page lacks stands mostly at the start: the title and the author."""
    one, two = whole[::-1], page[::-1]
    parts, i, j, looked = [], 0, 0, 0
    while i < len(one) and j < len(two):
        fb2_cancel.check()
        size = equal_length(one, two, i, j)
        if size:
            parts.append((i, j, size))
            i, j = i + size, j + size
            continue
        more = small_changes(one, two, i, j)
        if more is None:  # a longer part is missing in one of them
            for skip in range(0, 50 * SAME, SAME):  # the signs right here can be in neither
                looked += 1
                missing, added = one.find(two[j + skip:j + skip + SAME], i), two.find(one[i + skip:i + skip + SAME], j)
                if missing >= 0 or added >= 0 or looked > 2000:
                    break
            if missing < 0 and added < 0 or looked > 2000:
                break
            if added < 0 or 0 <= missing - i <= added - j:
                i, j = missing, j + skip
            else:
                i, j = i + skip, added
            continue
        parts += more
        i, j = more[-1][0] + more[-1][2], more[-1][1] + more[-1][2]
    return [(len(one) - i - size, len(two) - j - size, size) for i, j, size in reversed(parts) if size]


def put_readings(body, text, places):
    """Give the words in the page body, made of text, their readings back (see without_readings) as <ruby> elements.
    The page holds the signs of the text in the same order, but a title, a line that names the author, the signs around
    the number of a note and the like can be missing."""
    whole = SPACE_OR_MARK.sub("", text)
    pieces, ends, size = [], [], 0  # (element, "text" or "tail"), and where its text ends
    for el in body.iter():
        for side in ("text", "tail"):
            value = getattr(el, side)
            if value and el is not body:
                pieces.append((el, side))
                size += len(SPACE_OR_MARK.sub("", value))
                ends.append(size)
    page = "".join(SPACE_OR_MARK.sub("", getattr(el, side)) for el, side in pieces)
    parts = equal_parts(whole, page)
    starts = [part[0] for part in parts]
    found = {}  # piece: [(start in it, length, reading)]
    for place, length, reading in places:
        k = bisect.bisect_right(starts, place) - 1
        if k < 0 or place + length > parts[k][0] + parts[k][2]:
            continue
        at = place - parts[k][0] + parts[k][1]
        n = bisect.bisect_right(ends, at)
        if n < len(ends) and at + length <= ends[n]:
            found.setdefault(n, []).append((at - (ends[n - 1] if n else 0), length, reading))
    for n, words in found.items():
        el, side = pieces[n]
        value = getattr(el, side)
        signs = [i for i, char in enumerate(value) if not SPACE_OR_MARK.match(char)]
        new, last, at = [], None, 0
        for start, length, reading in sorted(words):
            first, end = signs[start], signs[start + length - 1] + 1
            if first < at:
                continue
            ruby = lxml_html.Element("ruby")
            ruby.text = value[first:end]
            ruby.append(lxml_html.Element("rt"))
            ruby[0].text = reading
            if last is None:
                setattr(el, side, value[at:first])
            else:
                last.tail = value[at:first]
            new.append(ruby)
            last, at = ruby, end
        last.tail = value[at:]
        if side == "text":
            el[:0] = new
        else:
            parent = el.getparent()
            place = parent.index(el) + 1
            parent[place:place] = new


def read_lines(text, budget=None):
    """The non-empty lines with their indent and the count of empty lines around them. Each line becomes
    at most one paragraph, so budget (an ElementBudget) is charged one element for each, and the reading
    stops as soon as the book would have too many. Runs of empty lines are skipped without being split
    into a list, so a file of nothing but line breaks costs no memory."""
    text = without_page_lines(text).replace("\r\n", "\n").replace("\r", "\n")
    lines, blanks, end = [], 0, None
    for found in re.finditer(r"[^\n]+", text):
        if end is not None:
            blanks += text.count("\n", end, found.start()) - 1  # the empty lines in between
        end = found.end()
        raw = found.group().replace("\t", "    ").replace("\f", "").rstrip()
        if not raw.strip():
            blanks += 1
            continue
        marked = raw.strip()[0] == "\x14" and raw[-1] == "\x15"  # some libraries mark their headings so
        raw = raw.replace("\x14", "").replace("\x15", "").rstrip()
        if not raw:
            continue
        line = Line(raw.strip(), raw[:len(raw) - len(raw.lstrip())], marked)
        line.blank_before = blanks if lines else 9
        if lines:
            lines[-1].blank_after = blanks
        lines.append(line)
        if budget is not None:
            budget.spend()
        blanks = 0
    if lines:
        lines[-1].blank_after = 9
    return lines


def is_verse(lines):
    """True if nearly every line begins with a capital letter, also those that go on with a sentence. A line that is
    set in after one without room for the next word is the rest of it."""
    after = [line.text.lstrip("\"'«„“”‘’([-–— .…") for before, line in zip(lines, lines[1:]) if before.blank_after == 0]
    return len(after) >= 5 and sum(1 for text in after if text[:1].isupper() and not text.isupper()) > 0.7 * len(after)


def ends_early(line, following, reach):
    """True if the next word had room on a line, so that it is one of a list or an example."""
    return line.indent + len(line.text) + 1 + len(following.split()[0]) < 0.75 * reach


def reach_of(lines):
    """Where the long lines end."""
    reach = sorted(line.indent + len(line.text) for line in lines) or [70]
    return reach[int(len(reach) * 0.98)]


def layout(lines):
    """How paragraphs are written: "line" (one line each), "blank" (separated by empty lines), "set in" (the same, and
    all text begins some spaces from the edge) or "indent" (an indent starts each one)."""
    if not lines:
        return "line"
    long = sum(1 for line in lines if len(line.text) > 110)
    if long >= 0.2 * len(lines):
        return "line"
    width = sorted(len(line.text) for line in lines)[int(len(lines) * 0.9)]
    together = sum(1 for line in lines if line.blank_before == 0)
    if together < 0.3 * len(lines) or width < 45:
        return "line"  # short lines, each set apart: dialogue, verse or one paragraph per line
    if is_verse(lines):
        return "line"
    # Lines broken at a fixed width: the lines inside a paragraph are nearly as long as the widest.
    inner = [line for n, line in enumerate(lines[:-1]) if line.blank_after == 0 and
             lines[n + 1].indent < 2 and not heading_kind(line, 0)]
    full = sum(1 for line in inner if 0.7 * width <= len(line.text) <= width + 8)
    base, many = Counter(line.indent for line in lines).most_common(1)[0]
    if base > 1 and many > 0.5 * len(lines):  # the whole text is set in, as in many reports
        inner = [line for n, line in enumerate(lines[:-1]) if line.blank_after == 0 and line.indent == base == lines[n + 1].indent]
        full = sum(1 for line in inner if 0.7 * width <= len(line.text) <= width + 8)
        if len(inner) > 0.3 * len(lines) and full >= 0.7 * len(inner):
            return "set in"
        return "line"
    if len(inner) < 3 or full < 0.7 * len(inner):
        return "line"
    indented = sum(1 for line in lines if line.indent >= 2)
    if 0.05 * len(lines) <= indented <= 0.8 * len(lines):
        return "indent"
    return "blank"


def heading_kind(line, lines_count):
    """1 or 2 for a chapter heading, 0 for a scene break ("* * *"), None for text."""
    text = line.text
    if len(text) > MAX_HEADING:
        return None
    if SEPARATOR.match(text):
        return 0
    if HEADING_1.match(text) and not text.endswith((",", ";")):
        return 1
    if HEADING_2.match(text) and not text.endswith((",", ";")):
        return 2
    if line.blank_before and text[:1] == text[:1].upper():
        for level, title in OTHER.items():
            if title.match(text) and (line.blank_after or len(text) > 45 and re.match(r"\S+ \S+(?:[.:]| ?[—–-])", text)):
                return level
    if line.marked or HEADING_ALONE.match(text) and len(text) <= 40:
        return 2
    if ROMAN_OR_NUMBER.match(text) and (line.blank_before or line.blank_after):
        return 2
    return None


class TextBook:
    def __init__(self, text, stem, label=None):
        self.lines = read_lines(text, ElementBudget(label or stem))
        self.stem = stem
        self.info = {}
        self.title_ends = 0  # so many of the lines at the start are the title, those after them name the authors
        self.notes = {}  # number -> list of paragraphs
        self.rules = fb2_rules.now()  # what the user has set by hand
        self.marks = fb2_rules.ChapterLines(self.rules)

    def kind(self, line):
        """heading_kind of a line. If the user has typed how parts and chapters begin, only such lines are headings."""
        if not self.marks:
            return heading_kind(line, 0)
        level = self.marks.level(line.text) if len(line.text) <= MAX_HEADING else None
        return level or (0 if SEPARATOR.match(line.text) else None)

    def details(self):
        """The title, author and language that lines such as "Title: ..." at the start name. These lines are taken out
        of the text, as the book's details hold them now, and so is the line that says where the book begins."""
        found, places, marker = {}, {}, None
        for n, line in enumerate(self.lines[:60]):
            m = DETAIL.match(line.text)
            if m:
                value, end = m.group(2), n + 1
                for more in self.lines[n + 1:n + 4]:  # a long title goes on, set in
                    if more.blank_before or more.indent < 2 or DETAIL.match(more.text):
                        break
                    several = m.group(1) == "Author" and not re.search(r"(?:,|\band|&)$", value)  # one author in a line
                    value += ("; " if several else " ") + more.text
                    end += 1
                if m.group(1) not in found:
                    found[m.group(1)], places[m.group(1)] = value, range(n, end)
            elif MARKER.match(line.text):
                marker = n
                break
        if "Title" not in found or "Author" not in found and "Language" not in found:
            return
        kept = ["Title"]  # what the details of the book hold in full
        self.info["title"] = found["Title"]
        if found.get("Author", "Various").lower() not in ("various", "anonymous", "unknown"):
            self.info["authors"] = split_names(found["Author"])
            if same_words(found["Author"], self.info["authors"]):
                kept.append("Author")
        language = LANGUAGES.get(found.get("Language", "").lower())
        if language:
            self.info["language"] = language
            kept.append("Language")
        if extras.keeping():
            return
        gone = {n for name in kept for n in places[name]}
        if marker is not None:
            gone.add(marker)
        elif gone != set(range(sum(map(len, places.values())))):
            return  # not a head of its own at the very start: other lines stand between, or not all of it is held
        self.take_out(gone, marker)

    def take_out(self, gone, marker):
        """Take the lines with these numbers out; the empty lines around them stay between their neighbours."""
        left, blanks = [], 0
        for n, line in enumerate(self.lines):
            if n in gone:
                blanks = 9 if n == marker else max(blanks, line.blank_before, line.blank_after)
                continue
            if blanks:
                line.blank_before = max(line.blank_before, blanks)
                if left:
                    left[-1].blank_after = line.blank_before
                blanks = 0
            left.append(line)
        if left:
            left[0].blank_before = left[-1].blank_after = 9
            self.lines = left

    def title_and_by(self):
        """How many lines a title with "by" and its author takes at the start, None if the text does not begin so. If
        more stands between the two, nothing of it is taken out of the text."""
        for n, line in enumerate(self.lines[:8]):
            if len(line.text) > 80 or n > 1 and self.kind(line) or line.text.endswith((",", ";", ":")):
                return None
            by = BY.match(line.text.rstrip("."))
            if by and n and line.blank_after and looks_like_names(by.group(1)):
                title = [self.lines[0].text]
                while not self.lines[len(title) - 1].blank_after and len(title) < n:
                    title.append(self.lines[len(title)].text)
                if 1 < len(title) < n and looks_like_names(title[-1]) and \
                        split_names(title[-1]) == split_names(by.group(1)):
                    return None  # title and author already stand together above
                self.info["title"] = re.sub(r"(?<=\w\w)\.$", "", " ".join(title))
                self.info["authors"] = split_names(by.group(1))
                self.title_ends = n
                return n + 1 if len(title) == n else 0
        return None

    def title_lines(self):
        """The title and authors at the start: up to three short lines before a gap of empty lines, or a title and,
        after an empty line, "by" and the author."""
        self.details()
        if self.info.get("title"):
            return 0
        if self.lines and MARKER.match(self.lines[0].text) and not extras.keeping():
            del self.lines[0]  # it only says where the book begins
            if self.lines and self.lines[0].text == "[Illustration]":
                del self.lines[0]
            if self.lines:
                self.lines[0].blank_before = 9
        count = self.title_and_by()
        if count is not None:
            return count
        head = []
        for line in self.lines[:4]:
            if len(line.text) > 80 or self.kind(line) and (head or not line.marked):
                break
            head.append(line)
            if line.blank_after:
                break
        if not head or len(head) > 3 or head[-1].blank_after < 1 or len(self.lines) <= len(head) + 2:
            return 0
        texts = [line.text for line in head]
        if any(t.endswith((".", ",", ";", ":")) and not t.endswith("..") for t in texts):
            return 0
        if len(texts) == 1:
            following = self.lines[1] if len(self.lines) > 1 else None
            if head[0].blank_after < 2 and not head[0].marked and not texts[0].lower() == self.stem.lower() and not (
                    following is not None and self.kind(following)):
                return 0
            self.info["title"] = texts[0]
            self.title_ends = 1
        elif looks_like_names(texts[0]) and (
                not looks_like_names(texts[1]) or OF_NAMES.search(texts[0]) and not OF_NAMES.search(texts[1])):
            self.info["authors"] = split_names(texts[0])
            self.info["title"] = " ".join(texts[1:])
            self.title_ends = len(texts)
        else:
            self.info["title"] = texts[0]
            self.title_ends = 1
            names = [t for t in texts[1:] if looks_like_names(t)]
            if names:
                self.info["authors"] = [n for t in names for n in split_names(t)]
            rest = [t for t in texts[1:] if not looks_like_names(t)]
            if rest:
                self.info["title"] += ". " + " ".join(rest)
        return len(head)

    def find_notes(self):
        """Take the notes off the end: a "Notes" heading followed by lines starting with [1], [2]..."""
        for i in range(len(self.lines) - 1, -1, -1):
            line = self.lines[i]
            if line.text.lower().strip(":") in NOTE_TITLES and line.blank_before:
                rest = self.lines[i + 1:]
                if rest and NOTE_LINE.match(rest[0].text):
                    self.read_notes(rest, indents=True)
                    del self.lines[i:]
                return
        # Notes at the very end without a heading, as [1] ..., [2] ...: only if the text refers to them.
        first = None
        for i in range(len(self.lines) - 1, -1, -1):
            m = NOTE_LINE.match(self.lines[i].text)
            if m and m.group(1) == "1" and self.lines[i].blank_before:
                first = i
                break
            if self.lines[i].blank_before >= 2:
                break
        if first is None or first < 3:
            return
        numbers = [m.group(1) for m in (NOTE_LINE.match(line.text) for line in self.lines[first:]) if m]
        if numbers != [str(n) for n in range(1, len(numbers) + 1)]:
            return
        marks = {number for line in self.lines[:first] for number in NOTE_MARK.findall(line.text)}
        if not marks.issuperset(numbers):
            return
        self.read_notes(self.lines[first:])
        del self.lines[first:]

    def read_notes(self, lines, indents=False):
        """Fill self.notes from lines, of which the first starts a note. A new paragraph in a note follows an empty
        line or, with indents, is set in."""
        notes, current = {}, None  # number -> paragraphs, each a list of lines
        for line in lines:
            fb2_cancel.check()
            m = NOTE_LINE.match(line.text)
            if m:
                current = notes.setdefault(m.group(1), [])
                current.append([m.group(2)])
            elif line.blank_before or indents and line.indent >= 2:
                current.append([line.text])
            else:
                current[-1].append(line.text)
        self.notes = {number: [" ".join(p) for p in paragraphs] for number, paragraphs in notes.items()}

    def own_headings(self):
        """Headings as this program's own text files write them: two empty lines before and one after."""
        found = [i for i, line in enumerate(self.lines)
                 if line.blank_before >= 2 and len(line.text) <= MAX_HEADING and line.blank_after >= 1
                 and not line.text.startswith("***")
                 and (not line.text.endswith((".", ",", ";", ":", "!", "?", "…", "»", '"'))
                      or heading_kind(line, 0))]
        return set(found) if len(found) >= 2 else set()

    def listed_headings(self, start):
        """{line number: level} for the lines that a table of contents at the start names, where they stand alone."""
        def letters(text):
            return "".join(c for c in LEADERS.sub("", text).lower() if c.isalnum())
        first = next((i for i, line in enumerate(self.lines[:300])
                      if line.text.lower().strip("*+=-: ") in TOC_TITLES), None)
        if first is None:
            return {}
        listed, last = set(), first
        for i, line in enumerate(self.lines[first + 1:first + 400], first + 1):
            if line.blank_before > 2 and i > first + 1 or len(line.text) > MAX_HEADING:
                break
            if letters(line.text) in listed:
                break  # the first chapter
            listed.add(letters(line.text))
            last = i
        listed.discard("")
        found, seen = {}, set()
        for i, line in enumerate(self.lines[last + 1:], last + 1):
            if line.blank_before and line.blank_after and len(line.text) <= MAX_HEADING and i >= start:
                name = letters(line.text)
                if name in listed and name not in seen:
                    seen.add(name)
                    found[i] = 1
        return found if len(seen) >= 5 and len(seen) >= 0.6 * len(listed) else {}

    def numbered_headings(self, start):
        """{line number: level} for headings such as "2.1. Scope", if the text has a row of them."""
        found = {}
        for i, line in enumerate(self.lines[start:], start):
            alone = line.blank_before and line.blank_after and len(line.text) <= MAX_HEADING
            m = NUMBERED.match(line.text) if alone else None
            if m and not LEADERS.search(line.text) and not line.text.endswith((".", ",", ";", ":")):
                found[i] = tuple(int(n) for n in m.group(1).split("."))
        numbers = list(found.values())
        rising = sum(1 for a, b in zip(numbers, numbers[1:]) if a < b)
        if len(numbers) < 5 or sum(1 for n in numbers if len(n) > 1) < 3 or rising < 0.8 * (len(numbers) - 1):
            return {}
        return {i: min(len(number), 5) for i, number in found.items()}

    def paragraph_start(self, style, start):
        """A function that tells whether a line begins a paragraph, when the user has chosen what begins one."""
        lines = self.lines[start:]
        if style == "line":
            return lambda line: True
        if style == "blank":
            return lambda line: line.blank_before > 0
        gaps = Counter(line.blank_before for line in lines[1:])
        gap, many = gaps.most_common(1)[0] if gaps else (0, 0)
        gap = gap if many > 0.6 * len(lines) else 0  # empty lines between all lines, not between paragraphs
        indents = Counter(line.indent for line in lines)
        edge = min((indent for indent, count in indents.items() if count >= 0.1 * len(lines)), default=0)
        set_in = sum(count for indent, count in indents.items() if indent >= edge + 2)
        least = edge + (2 if set_in >= 0.02 * len(lines) else 1)
        return lambda line: line.indent >= least or line.blank_before > gap

    def stands_alone(self, i, start, reach):
        """False for a line that begins like a chapter but goes on with the sentence of the line before it."""
        line = self.lines[i]
        if line.blank_before or i == start:
            return True
        before = self.lines[i - 1]
        return before.indent + len(before.text) < 0.7 * reach or bool(re.search(r"[.!?:…][»”\"')]*$", before.text))

    def leave_out_contents(self, kinds):
        """Take the lines of a table of contents out of kinds: four or more lines that begin like chapters, with no text
        between them, of which the first comes again as the first chapter."""
        def name(i):  # without the page number after a row of dots
            return "".join(char for char in re.sub(r"[.\s]{3,}\d+$", "", self.lines[i].text).lower() if char.isalnum())
        for is_heading, group in itertools.groupby(range(len(kinds)), key=lambda i: bool(kinds[i])):
            group = list(group) if is_heading else []
            if len(group) < 4 or group[0] > 400:
                continue
            again = next((i for i in range(group[1], len(kinds)) if kinds[i] and name(i) == name(group[0])), None)
            for i in group:
                if again is not None and i < again:
                    kinds[i] = None
                    extras.tell(extras.CONTENTS)

    def marked_heading(self, i):
        """(number of the next line, the lines of the heading) for the line i, which begins a chapter as the user has
        typed. A title may stand on the next line: "Day 1", then "The storm". Signs such as "* * *" are not shown in the
        heading if such a title follows them."""
        line = self.lines[i]
        signs = not any(char.isalnum() for char in line.text)
        after = self.lines[i + 1] if i + 1 < len(self.lines) else None
        if after is not None and (signs or not line.blank_after) and after.blank_after and len(after.text) <= 60 and \
                self.kind(after) is None and not after.text.endswith((".", ",", ";", ":")) and \
                not (signs and SPEECH.search(after.text)):
            return i + 2, [after.text] if signs else [line.text, after.text]
        return i + 1, [line.text]

    def paragraphs(self, start):
        """Items: ("h", level, [lines]), ("p", text), ("quote", text), ("sep",)."""
        by_hand = {"line": "line", "empty-line": "blank", "indent": "indent"}.get(self.rules.paragraphs)
        style = by_hand or layout(self.lines[start:])
        begins = self.paragraph_start(by_hand, start) if by_hand else None
        lengths = sorted(len(line.text) for line in self.lines[start:]) or [70]
        width = lengths[int(len(lengths) * 0.9)]
        verse = style == "line" and not by_hand and is_verse(self.lines[start:])
        reach = reach_of(self.lines[start:])
        own = set() if self.marks else self.own_headings()
        kinds = [self.kind(line) for line in self.lines]
        if self.marks:
            self.leave_out_contents(kinds)
        for i, line in enumerate(self.lines[:-1]):  # a list of acts or parts, one in each line, is no heading
            if kinds[i] and not self.marks and not line.blank_after and all(
                    any(title.match(self.lines[n].text) for title in OTHER.values()) for n in (i, i + 1)):
                kinds[i] = None
        numbered = {} if self.marks else self.numbered_headings(start) or self.listed_headings(start)
        stanzas = [i for i, line in enumerate(self.lines)
                   if kinds[i] == 2 and line.text.strip(".").isdigit() and not line.blank_after]
        if verse and len(stanzas) > 100 and not self.marks:  # a poem that numbers its stanzas, not its parts
            for i in stanzas:
                kinds[i] = None
        has_parts = any(k == 1 for k in kinds[start:])

        def level_of(kind):
            return 2 if kind == 2 and has_parts else 1

        def whole_title(first):
            """How many lines a long title takes that goes on over the end of the line, 0 if this is none."""
            for n in range(first, min(first + 4, len(self.lines))):
                line = self.lines[n]
                if line.blank_after:
                    return n - first + 1 if n > first and len(line.text) < 0.9 * width else 0
                if len(line.text) < 0.7 * width:
                    return 0
            return 0

        items = []  # the text of "p" and "quote" as a list of pieces until the end
        current = None
        quote_indent = 4 if style == "line" and not by_hand else 99
        first_indent = 0  # of the line of verse being written
        keep = self.rules.all_spaces
        if keep:
            quote_indent = 99  # the spaces that set a line in stay, and say the same
        edge = Counter(line.indent for line in self.lines[start:]).most_common(1)[0][0] if style == "set in" else 0

        def first(line):
            """A line that begins a paragraph, with the spaces that set it in if they are to stay."""
            return line.start[edge:] + line.text if keep else line.text
        i = start
        while i < len(self.lines):
            fb2_cancel.check()
            line = self.lines[i]
            kind = kinds[i]
            if self.marks and kind and self.stands_alone(i, start, reach):
                i, block = self.marked_heading(i)
                items.append(("h", kind, block))
                current = None
                continue
            if self.marks and kind:
                kind = None
            if i in numbered and not (kind and i not in own):
                items.append(("h", numbered[i], [line.text.strip("*+= ") or line.text]))
                current = None
                i += 1
                continue
            if i in own and line.blank_before >= 2:
                block = [line.text]
                while i + 1 < len(self.lines) and self.lines[i].blank_after == 0 and len(block) < 4 \
                        and len(self.lines[i + 1].text) <= MAX_HEADING:
                    i += 1
                    block.append(self.lines[i].text)
                if self.lines[i].blank_after >= 1:
                    level = level_of(kinds[i - len(block) + 1])
                    items.append(("h", level, block))
                    current = None
                    i += 1
                    continue
                i -= len(block) - 1
                line = self.lines[i]
            # "book three of the" at the start of a line inside a paragraph is no heading.
            apart = line.blank_before or line.blank_after or line.marked
            long_title = whole_title(i) if kind and line.blank_before and not line.blank_after and style != "line" else 0
            if kind and not line.blank_after and not long_title and len(line.text) > 45 and style != "line" and \
                    not HEADING_1.match(line.text) and not HEADING_2.match(line.text):
                kind = None  # a paragraph that begins so
            if kind is not None and (apart or (style == "line" if kind else style != "line")):
                if kind == 0:
                    items.append(("sep",))
                else:
                    level = level_of(kind)
                    block = [line.text]
                    # A heading title on the next line: "Глава 1" then "Начало".
                    nxt = self.lines[i + 1] if i + 1 < len(self.lines) else None
                    if nxt is not None and line.blank_after == 0 and nxt.blank_after >= 1 and \
                            len(nxt.text) <= 60 and heading_kind(nxt, 0) is None and \
                            not nxt.text.endswith((".", ",", ";", ":")) and len(line.text) <= 20:
                        block.append(nxt.text)
                        i += 1
                    elif long_title:
                        block = [" ".join(more.text for more in self.lines[i:i + long_title])]
                        i += long_title - 1
                    items.append(("h", level, block))
                current = None
                i += 1
                continue
            starts = (style == "line" or line.blank_before > 0 or current is None
                      or style == "indent" and line.indent >= 2)
            if by_hand and current is not None:
                starts = begins(line)
            if style == "indent" and not by_hand and not starts and current is not None and current[0] != "quote":
                if len(self.lines[i - 1].text) < 0.6 * width:  # a short line ends its paragraph
                    starts = True
            if style == "set in" and not starts and ends_early(self.lines[i - 1], line.text, reach):
                starts = True
            if verse and current is not None and line.blank_before == 0 and line.indent >= 2:
                before = self.lines[i - 1]
                if line.indent > first_indent + 1 and (line.text[:1].islower() and len(before.text) > 0.6 * reach or
                        before.indent + len(before.text) + 1 + len(line.text.split()[0]) > 0.9 * reach):
                    current[1].append(" " + line.text)  # the rest of a long line of verse
                    i += 1
                    continue
            if verse and line.blank_before == 0 and current is not None and current[0] == "p":
                items.append(("p", [first(line)]))  # a line of verse that is set in is no quote
                current, first_indent = items[-1], line.indent
                i += 1
                continue
            first_indent = line.indent
            if style == "line" and line.indent >= quote_indent:
                if current is not None and current[0] == "quote" and line.blank_before == 0:
                    current[1].append("\n" + line.text)
                else:
                    items.append(("quote", [line.text]))
                current = items[-1]
                i += 1
                continue
            if starts:
                items.append(("p", [first(line)]))
            else:
                pieces = items[-1][1]
                if pieces[-1].endswith("-") and not pieces[-1].endswith(" -") and line.text[:1].islower():
                    pieces[-1] = pieces[-1][:-1]  # a word broken at the line end
                    pieces.append(line.text)
                else:
                    pieces.append(" " + line.text)
            current = items[-1]
            i += 1
        return [(item[0], "".join(item[1])) if item[0] in ("p", "quote") else item for item in items]

    def body(self):
        start = self.title_lines()
        self.find_notes()
        head = self.lines[:start]
        items = self.paragraphs(start)
        if extras.keeping() and start:  # these lines stay in the text, the names above the title as a part of it
            items = [("h", 1, [line.text for line in head[:self.title_ends]]),
                     *(("p", line.text) for line in head[self.title_ends:]), *items]
        body = lxml_html.Element("body")
        used = set()

        def add_text(el, text):
            """Text with note marks such as [1] turned into note links."""
            pos, last = 0, None
            el.text = ""
            for m in NOTE_MARK.finditer(text):
                if m.group(1) not in self.notes:
                    continue
                chunk = text[pos:m.start()]
                if last is None:
                    el.text += chunk
                else:
                    last.tail = (last.tail or "") + chunk
                last = lxml_html.Element("a", href=f"#note{m.group(1)}")
                last.set(f"{{{EPUB_NS}}}type", "noteref")
                last.text = m.group(1)
                el.append(last)
                used.add(m.group(1))
                pos = m.end()
            if last is None:
                el.text += text[pos:]
            else:
                last.tail = (last.tail or "") + text[pos:]

        for n, item in enumerate(items):
            if item[0] == "h":
                h = lxml_html.Element(f"h{item[1]}")
                h.text = item[2][0]
                for more in item[2][1:]:
                    br = lxml_html.Element("br")
                    br.tail = more
                    h.append(br)
                if n == 0 and extras.keeping() and start:
                    h.set(extras.OWN_TITLE, "1")
                body.append(h)
            elif item[0] == "sep":
                p = lxml_html.Element("p", style="text-align: center")
                p.text = "* * *"
                body.append(p)
            elif item[0] == "quote":
                q = lxml_html.Element("blockquote")
                for text in item[1].split("\n"):
                    p = lxml_html.Element("p")
                    add_text(p, text)
                    q.append(p)
                body.append(q)
            else:
                p = lxml_html.Element("p")
                add_text(p, item[1])
                body.append(p)
        for number, texts in self.notes.items():
            aside = lxml_html.Element("aside", id=f"note{number}")
            aside.set(f"{{{EPUB_NS}}}type", "footnote")
            for text in texts:
                p = lxml_html.Element("p")
                p.text = text
                aside.append(p)
            body.append(aside)
        return body


def txt_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the plain text file src."""
    text, codec, notes = decode_text(read_document(src, data), fb2_encoding.chosen(), marks=True)
    if not text.strip():
        raise DocumentError(f"{src} has no text to convert.")
    text, readings = without_readings(text)
    book = TextBook(text, Path(src).stem, src)
    body = book.body()
    if readings:
        put_readings(body, text, readings)
    root, warnings = page_book(src, body, book.info, Pictures(), version, labels, "text file")
    return root, notes + warnings
