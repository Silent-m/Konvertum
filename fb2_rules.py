"""What the user has set by hand for the files being read: where paragraphs and chapters begin in a text file, the
language of the book, and replacements in its text (see fb2_replace). Without such rules everything is found
automatically, as usual."""
import contextvars
import re
from dataclasses import dataclass

from fb2_lang import XML_LANG

PARAGRAPHS = ("auto", "line", "empty-line", "indent")  # what begins a paragraph in a text file
MAX_MARKS = 300  # beginnings of chapter lines
MARK_LENGTH = 300  # letters of one of them
LANGUAGE = re.compile(r"[A-Za-z]{2,3}(?:-[A-Za-z0-9]{2,8})*")
BEFORE_LANG = ("genre", "author", "book-title", "annotation", "keywords", "date", "coverpage")


@dataclass(frozen=True)
class Rules:
    paragraphs: str = "auto"
    parts: tuple = ()  # how the lines that begin a part look, such as "Part 1"
    chapters: tuple = ()  # the same for chapters
    language: str = ""  # a code such as "fr"; "" is what the file states or what its words tell
    replacements: tuple = ()  # (find, replace with), in the order in which they are made
    ignore_case: bool = False
    whole_words: bool = False
    patterns: bool = False  # the texts to find are regular expressions
    all_spaces: bool = False  # spaces in a row, and those at the start of a paragraph, stay (see book_extras.keep_spaces)


NOW = contextvars.ContextVar("reading_rules", default=Rules())  # for the conversion that runs now


def now():
    return NOW.get()


class using:
    """with using(rules): ... reads files by these rules (None: by none)."""

    def __init__(self, rules):
        self.rules = rules or Rules()

    def __enter__(self):
        self.token = NOW.set(self.rules)
        return self

    def __exit__(self, *exc):
        NOW.reset(self.token)


# ---------- lines that begin a chapter ----------
ROMAN = re.compile(r"[IVXLCDM]+")


def marks_in(text):
    """The beginnings typed in one line, such as "Day 1; Epilogue", as a tuple."""
    return tuple(dict.fromkeys(" ".join(mark.split()) for mark in text.split(";") if mark.strip()))


def mark_pattern(mark):
    """A pattern for the lines that begin like mark. A number in it stands for any number, also a Roman one: "Day 1"
    finds "Day 2" and "Day 15. The storm". Signs such as "* * *" are found with and without spaces between them. A mark
    that is only a number, "1" or "I", finds lines that hold nothing else."""
    words = mark.split()
    if not any(char.isalnum() for char in mark):
        return re.compile(r"\s*".join(re.escape(char) for char in "".join(words)))
    parts, only_number = [], len(words) == 1
    for word in words:
        core = word.rstrip(".,:)")
        if ROMAN.fullmatch(core) and (len(parts) or len(words) == 1):
            parts.append("[IVXLCDM]+" + re.escape(word[len(core):]))
        else:
            only_number = only_number and core.isdigit()
            parts.append("".join(r"\d+" if piece.isdigit() else re.escape(piece)
                                 for piece in re.findall(r"\d+|\D+", word)))
    pattern = r"\s+".join(parts)
    if words[-1][-1].isalnum():
        pattern += r"\.?$" if only_number else r"(?!\w)"
    return re.compile(pattern, re.I)


class ChapterLines:
    """Tells which lines of a text file begin a part or a chapter, by the marks that the user has typed."""

    def __init__(self, rules):
        both = bool(rules.parts)
        self.marks = [(1, mark, mark_pattern(mark)) for mark in rules.parts]
        self.marks += [(2 if both else 1, mark, mark_pattern(mark)) for mark in rules.chapters]

    def __bool__(self):
        return bool(self.marks)

    def level(self, text):
        """1 or 2 for a line that begins a part or a chapter, otherwise None."""
        for level, mark, pattern in self.marks:
            # "day after day" does not begin like "Day", but "DAY 2" does.
            if pattern.match(text) and not (mark[0].isupper() and text[0].islower()):
                return level
        return None


# ---------- the language ----------
def set_language(root):
    """Write the language chosen by the user into the book, and take out its marks of the wrong one."""
    chosen = NOW.get().language
    if not chosen or not isinstance(root.tag, str):
        return

    def named(parent, name):
        return next((el for el in parent if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] == name), None)

    space = root.tag[:root.tag.index("}") + 1] if root.tag.startswith("{") else ""
    description = named(root, "description")
    if description is None:
        description = root.makeelement(space + "description", {})
        root.insert(0, description)
    info = named(description, "title-info")
    if info is None:
        info = description.makeelement(space + "title-info", {})
        description.insert(0, info)
    lang = named(info, "lang")
    if lang is None:
        lang = info.makeelement(space + "lang", {})
        before = [n for n, el in enumerate(info) if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] in BEFORE_LANG]
        info.insert(before[-1] + 1 if before else 0, lang)
    wrong = code_of(lang.text)
    lang.text = chosen
    if wrong and wrong != code_of(chosen):
        for el in root.iter():
            if isinstance(el.tag, str) and code_of(el.get(XML_LANG)) == wrong:
                del el.attrib[XML_LANG]


def code_of(language):
    return re.split("[-_]", (language or "").strip().lower())[0]
