"""Plain text (.txt) to FictionBook 2 (.fb2).

The encoding is found by itself: UTF-8, UTF-16, Windows-1251, KOI8-R, DOS (866) or Western
(Windows-1252). Paragraphs are found in the three usual ways of writing a book as plain text:
one line per paragraph, paragraphs separated by empty lines, or lines broken at a fixed width with
an indent at the start of each paragraph. Chapters are found from lines such as "Chapter 1",
"Глава 1", "Часть первая", "Prologue" or a lone Roman number, and from short lines set apart by
empty lines, as this program's own text files write headings. The title and authors are taken
from the first lines, and notes written as [1] with a "Notes" list at the end become real notes.
"""
import re
from pathlib import Path

from lxml import html as lxml_html

import fb2_cancel
import fb2_encoding
from html_to_fb2 import (
    EPUB_NS, NOTE_TITLES, DocumentError, Pictures, decode_text, looks_like_names, page_book, read_document,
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
ROMAN_OR_NUMBER = re.compile(r"^(?:[IVXLCDM]{1,8}|\d{1,3})\.?$")
SEPARATOR = re.compile(r"^(?:[*⁂~#=•·-]\s*){3,}$|^⁂$")
NOTE_LINE = re.compile(r"^\[(\d{1,4})\]\s*(.*)$")
NOTE_MARK = re.compile(r"\[(\d{1,4})\]")
MAX_HEADING = 100


class Line:
    __slots__ = ("text", "indent", "blank_before", "blank_after", "marked")

    def __init__(self, text, indent, marked=False):
        self.text = text
        self.marked = marked  # the file itself marks the line as a heading
        self.indent = indent
        self.blank_before = 0
        self.blank_after = 0


def read_lines(text, budget=None):
    """The non-empty lines with their indent and the count of empty lines around them. Each line becomes
    at most one paragraph, so budget (an ElementBudget) is charged one element for each, and the reading
    stops as soon as the book would have too many. Runs of empty lines are skipped without being split
    into a list, so a file of nothing but line breaks costs no memory."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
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
        line = Line(raw.strip(), len(raw) - len(raw.lstrip()), marked)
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


def layout(lines):
    """How paragraphs are written: "line" (one line each), "blank" (separated by empty lines) or
    "indent" (an indent starts each one)."""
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
        self.notes = {}  # number -> list of paragraphs

    def title_lines(self):
        """The title and authors at the start: up to three short lines before a gap of empty lines."""
        head = []
        for line in self.lines[:4]:
            if len(line.text) > 80 or heading_kind(line, 0) and (head or not line.marked):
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
                    following is not None and heading_kind(following, 0)):
                return 0
            self.info["title"] = texts[0]
        elif looks_like_names(texts[0]) and not looks_like_names(texts[1]):
            self.info["authors"] = split_names(texts[0])
            self.info["title"] = " ".join(texts[1:])
        else:
            self.info["title"] = texts[0]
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
                 and (not line.text.endswith((".", ",", ";", ":", "!", "?", "…", "»", '"'))
                      or heading_kind(line, 0))]
        return set(found) if len(found) >= 2 else set()

    def paragraphs(self, start):
        """Items: ("h", level, [lines]), ("p", text), ("quote", text), ("sep",)."""
        style = layout(self.lines[start:])
        lengths = sorted(len(line.text) for line in self.lines[start:]) or [70]
        width = lengths[int(len(lengths) * 0.9)]
        verse = style == "line" and is_verse(self.lines[start:])
        reach = sorted(line.indent + len(line.text) for line in self.lines[start:]) or [70]
        reach = reach[int(len(reach) * 0.98)]
        own = self.own_headings()
        kinds = [heading_kind(line, len(self.lines)) for line in self.lines]
        has_parts = any(k == 1 for k in kinds[start:])

        def level_of(kind):
            return 2 if kind == 2 and has_parts else 1

        items = []  # the text of "p" and "quote" as a list of pieces until the end
        current = None
        quote_indent = 4 if style == "line" else 99
        first_indent = 0  # of the line of verse being written
        i = start
        while i < len(self.lines):
            fb2_cancel.check()
            line = self.lines[i]
            kind = kinds[i]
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
            if kind is not None and (line.blank_before or line.blank_after or style != "line" or kind):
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
                    items.append(("h", level, block))
                current = None
                i += 1
                continue
            starts = (style == "line" or line.blank_before > 0 or current is None
                      or style == "indent" and line.indent >= 2)
            if style == "indent" and not starts and current is not None and current[0] != "quote":
                if len(self.lines[i - 1].text) < 0.6 * width:  # a short line ends its paragraph
                    starts = True
            if verse and current is not None and line.blank_before == 0 and line.indent >= 2:
                before = self.lines[i - 1]
                if line.indent > first_indent + 1 and (line.text[:1].islower() and len(before.text) > 0.6 * reach or
                        before.indent + len(before.text) + 1 + len(line.text.split()[0]) > 0.9 * reach):
                    current[1].append(" " + line.text)  # the rest of a long line of verse
                    i += 1
                    continue
            if verse and line.blank_before == 0 and current is not None and current[0] == "p":
                items.append(("p", [line.text]))  # a line of verse that is set in is no quote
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
                items.append(("p", [line.text]))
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
        items = self.paragraphs(start)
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

        for item in items:
            if item[0] == "h":
                h = lxml_html.Element(f"h{item[1]}")
                h.text = item[2][0]
                for more in item[2][1:]:
                    br = lxml_html.Element("br")
                    br.tail = more
                    h.append(br)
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
    book = TextBook(text, Path(src).stem, src)
    body = book.body()
    root, warnings = page_book(src, body, book.info, Pictures(), version, labels, "text file")
    return root, notes + warnings
