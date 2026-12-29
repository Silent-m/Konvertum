"""The index of a Word document. Word keeps it as lines such as "Whales, 7, 12" and marks the places that they stand for
in the text. The pages of the result are others, so the numbers give way to links to these places: a line with one place
becomes a link itself, one with several gets them as (1, 2, 3)."""
import re

from lxml import etree

WORD = re.compile(r'\s*XE\s+(?:"((?:\\.|[^"\\])*)"|[“„«]([^”“»]*)[”“»]|(\S+))', re.I | re.S)
PAGE = r"(?:(?:[A-Z]|\d{1,4})[-.:–])?(?:\d{1,5}|[ivxlcdm]{1,8}|[IVXLCDM]{1,8})(?![^\W_])"  # no letter or figure follows
RANGE = PAGE + r"(?:\s?[-–—]\s?" + PAGE + ")?"
PAGES = re.compile(rf"(?P<before>[\s,.:;·…_-]*?)(?P<gap>[\s,.:;·…_-]){RANGE}(?:\s*(?:[,;]\s*)?{RANGE})*(?=$|\s*[.,;]?\s+\D)")
MAX_PLACES = 100_000
MAX_LINKS = 200  # of one line
MAX_LINE = 2000  # letters
LEVEL = re.compile(r"^(?:index|указатель|indice|índice|indeks)\s*([1-9])$", re.I)  # the styles of its lines


def plain(text):
    return " ".join(re.sub(r"\\(.)", r"\1", text).split()).casefold()


def is_index(instruction):
    return re.match(r"\s*INDEX\b", instruction, re.I) is not None


def levels_of(text):
    """The text of an entry, such as "Whales:blue", as a tuple of its levels; None if it has none."""
    levels = [plain(part.partition(";")[0]) for part in re.split(r"(?<!\\):", text)]  # after ";": how it is sorted
    while levels and not levels[-1]:
        levels.pop()
    return tuple(levels) if levels and all(levels) else None


def entry(instruction):
    """The words of the entry that a field XE marks, as levels_of gives them; None if it is no such field, or one that only
    leads to another entry ("see ...")."""
    found = WORD.match(instruction)
    if not found or re.search(r"\\t\b", instruction[found.end():]):
        return None
    return levels_of(found[1] or found[2] or found[3] or "")


class Index:
    def __init__(self):
        self.places = {}  # levels of an entry -> the names of its places, in the order of the text
        self.count = 0
        self.above = []  # the words of the lines above the one being read, one for each level

    def add(self, levels, name):
        if self.count < MAX_PLACES:
            self.count += 1
            self.places.setdefault(levels, []).append(name)

    def line(self, text, level):
        """What to do with a line of the index: (where its page numbers begin, where they end, [names of its places]), or
        None if it stays as it is. level: from 1 on."""
        level = max(1, min(level, len(self.above) + 1))
        self.above = self.above[:level - 1]
        shown = text.strip()
        found = PAGES.search(text) if len(text) <= MAX_LINE else None
        while found:
            words = plain(text[:found.start("gap")]).rstrip(" ,.:;·…_-")
            for whole in (words, plain(text[:found.start("gap")]).strip()):
                places = self.places.get((*self.above, whole))
                if places:
                    self.above.append(whole)
                    start = found.start()
                    return start, found.end(), list(dict.fromkeys(places))[:MAX_LINKS]
            found = PAGES.search(text, found.start("gap") + 1)
        self.above.append(plain(shown).rstrip(" ,.:;·…_-"))
        return None


def lengths_of(names):
    """The texts and links that take the place of the page numbers of a line with several places."""
    parts = [(" (", None)]
    for n, name in enumerate(names, 1):
        parts += [(", ", None)] * (n > 1) + [(str(n), name)]
    return parts + [(")", None)]


def cut(texts, start, end):
    """Leave out the letters from start to end of a line. texts: [(text, function that sets it)] of its pieces."""
    at = 0
    for text, put in texts:
        size = len(text)
        a, b = max(start - at, 0), min(end - at, size)
        if a < b:
            put(text[:a] + text[b:])
        at += size


# ---------- lines as the readers of RTF, .doc and ODT files make them ----------
def link_line(p, found, address):
    """Put the links of found, as Index.line gives it, into the paragraph p of a web page. address: a function for the
    address of a place."""
    from epub_to_fb2 import FIGURE  # marks a link that is no mark of a note, though it may be a number
    start, end, names = found
    pieces, at, place = [], 0, None
    for event, node in etree.iterwalk(p, events=("start", "end")):
        if event == "end" and node is p:
            break
        kind = "text" if event == "start" else "tail"
        text = getattr(node, kind) or ""
        pieces.append((node, kind, text))
        if at <= start <= at + len(text):  # the last such place: after the end of italics
            place = node, kind, start - at
        at += len(text)
    rest = "".join(text for *_, text in pieces)[end:].strip()
    cut([(text, lambda value, node=node, kind=kind: setattr(node, kind, value)) for node, kind, text in pieces], start, end)
    if len(names) == 1 and not rest:
        a = p.makeelement("a", {"href": address(names[0]), FIGURE: "1"})
        a.text, p.text = p.text, None
        a.extend(list(p))
        p.append(a)
        return
    node, kind, offset = place
    parent, before = (node, 0) if kind == "text" else (node.getparent(), node.getparent().index(node) + 1)
    text = getattr(node, kind) or ""
    setattr(node, kind, text[:offset])
    last = None
    for shown, name in lengths_of(names):
        if name:
            last = p.makeelement("a", {"href": address(name), FIGURE: "1"})
            last.text = shown
            parent.insert(before, last)
            before += 1
        elif last is not None:
            last.tail = shown
        else:
            setattr(node, kind, (getattr(node, kind) or "") + shown)
    last.tail += text[offset:]


def link_lines(lines, index, address):
    """Make links of the page numbers in the lines of an index: [(paragraph of a web page, name of its style)]."""
    for p, style in lines:
        level = LEVEL.match(style or "")
        found = index.line("".join(p.itertext()), int(level[1]) if level else 1)
        if found and next(p.iter("a", "ruby"), None) is None:
            link_line(p, found, address)
