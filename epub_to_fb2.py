"""EPUB to FictionBook 2 (.fb2).

Chapters and their headings become nested sections, footnotes and endnotes become FB2 notes,
and pictures, tables, links, quotes, lists and bold, italic, struck-out, raised and lowered text
are kept. The title, authors, language, annotation, series and publisher come from the book's
details. Copy-protected (DRM) books cannot be read.
"""
import base64
import binascii
import datetime
import itertools
import posixpath
import re
import uuid
import zipfile
from bisect import bisect_left, bisect_right
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import quote, unquote, unquote_to_bytes, urlsplit

from lxml import etree, html as lxml_html

import book_extras as extras
import drawing
import epub_hidden
import fb2_bidi
import fb2_cancel
from fb2_genres import genre_codes
import fb2_math
import fb2_pictures
import fb2_rules
import page_pictures
from fb2_lang import LONG_CODES, book_language
from zip_limits import AttributeCount, TooManyElements, ZipTooLarge, check_elements, is_number, open_zip
from html_to_fb2 import NOTE_TITLES
from office_math import from_text
from docx_to_fb2 import (
    FB, HREF, KEPT_PICTURES, NOTES_TITLES, XLINK, Book, Inline, fb, fix_section, has_content, local, set_text_after,
    strip_unused_ids)

MAX_STYLES = 4 * 1024 * 1024  # bytes of the book's style sheets that are read, all together
MAX_EPUB_SIZE = 512 * 1024 * 1024  # all files of the book together, unpacked
CONVERTIBLE_PICTURES = {"gif", "bmp", "tiff", "webp"}
FONT_OBFUSCATION = ("http://www.idpf.org/2008/embedding", "http://ns.adobe.com/pdf/enc#RC")
EPUB_NS = "http://www.idpf.org/2007/ops"
HEADINGS = {"h1": 1, "h2": 2, "h3": 3, "h4": 4, "h5": 5, "h6": 6}
BLOCKS = {"p", "div", "section", "article", "main", "aside", "header", "footer", "nav", "blockquote",
          "ul", "ol", "li", "dl", "dt", "dd", "table", "figure", "figcaption", "pre", "hr", "address",
          "center", "body", "hgroup", "details", "summary", "form", "fieldset", "caption"} | set(HEADINGS)
WRAPPERS = {"span", "font", "a", "b", "strong", "i", "em", "u", "big", "small", "s", "del", "ins"}  # see find_wrappers
WRAPPED = set(HEADINGS) | {"table", "ul", "ol", "pre"}
SKIPPED = {"script", "style", "head", "title", "meta", "link", "noscript", "template", "rt", "rp",
           "object", "embed", "iframe", "video", "audio", "math", "button", "input", "select", "textarea"}
RUBY_TAGS = {"ruby", "rb", "rt", "rp", "rbc", "rtc"}  # a word with a reading mark, and its parts
TABLE_TAGS = {"tr", "td", "th", "tbody", "thead", "tfoot"}
MAX_READING = 200  # letters of the reading of one word; a longer one is text after a mark that was not closed
LETTERS = re.compile(r"[^\W_]")
TERMS = ("cite", "var", "dfn")  # italic unless a style sheet says not; em and the like mean stress in any look
STYLED_TAGS = {"html", "body", "p", "code", "tt", "kbd", "samp", *TERMS}  # elements whose style sheet rules are read
BOLD = ("bold", "bolder", "600", "700", "800", "900")  # values of font-weight
OWN_LOOK = {"subtitle", "subheading", "subhead", "cite", "quote", "blockquote", "epigraph", "poem", "stanza", "verse",
            "author", "signature", "text-author", "date", "sign"}  # classes of parts that have a look of their own
# Attribute: the place of a comment, a line across the page and the like, in pages that the readers of ODT, RTF and
# old Word files make.
FRAME = "data-konvertum-frame"  # the lines at the sides of a paragraph, as extras.frame_text gives them
BESIDE = "data-konvertum-beside"  # the side on which a picture stands beside the paragraph after it
PLAIN_FRAMES = {"p", "div", "figure", "span", "a", "center", "picture"}  # round a picture, they say how it stands
KEEPS_PICTURES = {"td", "th", "li", "dd", "dt", "pre", "figure", "aside", "h1", "h2", "h3", "h4", "h5", "h6"}  # pictures stay in these
SMALL_PICTURE = 40  # points: a lower one, such as the first letter of a chapter, stays in its line
MARK = "data-konvertum-mark"
ENDNOTE = "data-konvertum-endnote"  # attribute: this is an endnote; how these are numbered, one of extras.NUMBERS
NOTE_MARK = "data-konvertum-note-mark"  # attribute: the mark typed by hand that a note has in the place of a number
SHOWN = "data-konvertum-label"  # attribute: the number of a list item as the file shows it
BACKGROUND = re.compile(r"[;{\s]background(?:-image)?\s*:[^;{}]*?\burl\(\s*(?:\"([^\"]*)\"|'([^']*)'|([^)\"']*))\s*\)", re.I)
CONTROLS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
CONTROL_BYTES = re.compile(rb"[\x01-\x08\x0b\x0c\x10-\x1a\x1c-\x1f]")  # without those that some Asian encodings use
MAX_BACKGROUNDS = 1000  # pictures behind the text in one book
MOST_OVER_PICTURE = 60  # letters on a page that is mainly the picture behind them
SMALLEST_BACKGROUND = 200  # pixels: a lower or narrower one is a pattern
FIGURE = "data-konvertum-figure"  # attribute: a link in a list of figures or a cross-reference: to no chapter and no note
ITEM = "data-konvertum-item"  # attribute: the place of a paragraph in a list, in pages of the same kind
OF_LETTERS = ("text-decoration", "text-transform", "letter-spacing")  # what a word processor's text has beside its font
FONT_SIZES = {"1": 7.5, "2": 10, "3": 12, "4": 13.5, "5": 18, "6": 24, "7": 36}  # <font size="4">
WHITESPACE = re.compile(r"[ \t\r\n\f]+")  # not \s, which would also swallow non-breaking spaces
NOTE_LABEL = re.compile(r"^\s*[\[({]?(\d{1,4}|[*†‡]{1,3}|[a-z])[\])}]?\s*$", re.I)
ROMAN_LABEL = re.compile(r"^\s*[\[({]?(?=[ivxl])(?:x{0,3}|xl|l)(?:ix|iv|v?i{0,3})[\])}]?\s*$", re.I)  # ii, (iv), [xii]
SHORT_LABEL = re.compile(r"^\s*[\[({]?[^\W\d_]{1,3}[ .]?\d{1,4}[\])}]?\s*$")  # n9, k87, [A12]: scholarly books
BACK_LABEL = re.compile(r"^\s*[\[({]?\s*[←↑]\s*\d{1,4}\s*[\])}]?\s*$")  # [←12], which Calibre writes before a note
NOTE_CLASS = re.compile(r"foot-?note|end-?note|\bnote\b|\bfn\d*\b", re.I)
BACK_CLASS = re.compile(r"(?:^|[-_])back(?:[-_]?(?:ref|link))?$", re.I)  # such as "footnote-backref", which Markdown writes
BULLETS = ("•", "◦", "▪", "‣", "●", "■", "–", "—", "·")
# Names of places that a number can link to although they are no notes: where a printed page begins, a picture, ...
PLACE_ID = re.compile(r"^(?:page|pg|p|seite|стр)[-_.]?(?:\d+|[ivxlc]+)$|"
                      r"^(?:fig|ill|im|img|image|plate|table|tab|eq|рис|илл|табл)[a-zа-я]*[-_.]?\d+[a-z]?$", re.I)
PICTURE_CLASS = re.compile(r"^(?:fig|illus|image|caption)", re.I)
CAPTION = re.compile(r"^\s*(?:fig|figure|ill|plate|table|рис|илл|табл)\b[.\s]*\d", re.I)
NOTE_WORDS = re.compile(r"\s*((?!(?:note|footnote|fn|прим|примечание|сноска)(?![^\W\d_]))(?=(?:[\W\d_]*[^\W\d_]){3}).*?)"
                        r"(?:[\[{]\d{1,4}[\]}]|\d{1,4}|[*†‡]+)?\s*$", re.S | re.I)
LIST_TITLE = re.compile(r"(?:(?:list|liste|table) (?:of|des) )?(?:illustrations?|figures|maps|cartes|gravures|tables|tableaux"
                        r"|abbildungen)$|(?:список )?(?:иллюстраци[ий]|рисунк(?:и|ов)|таблиц[ы]?|карт[ы]?)$", re.I)
EXTERNAL = re.compile(r"^(https?|ftp|mailto|tel):", re.I)
SERIES_SUBJECT = re.compile(r"^(.+), (?:book|книга|кніга) (\S+)$")
ISBN = re.compile(r"(?:urn:)?isbn:?\s*([0-9Xx-]{10,17})$", re.I)


CODE_TAGS = {"code", "samp", "kbd", "tt"}
NAMED_CODE = re.compile(rb"&([A-Za-z][A-Za-z0-9]{1,31});")
XML_NAMES = {b"amp", b"lt", b"gt", b"quot", b"apos"}


def add_rule(parts, el, line="1"):
    """Note among the parts for draw_lines that a line across the page stands after the element el; not at the beginning.
    line: what LineFinder gave."""
    if el is not None and not (parts and parts[-1][0] is el and is_line(parts[-1][1])):
        parts.append((el, "rule " + line))


def is_line(mark):
    return isinstance(mark, str) and mark.startswith("rule")


def is_code(el):
    """True if the paragraph el of a page is a line of program code and nothing else."""
    if el is None or el.tag != "p" or not len(el) or (el.text or "").strip():
        return False
    return all(tag(child) in CODE_TAGS and not (child.tail or "").strip() for child in el) and bool("".join(el.itertext()).strip())


def draw_lines(places, parts=(), body=None):
    """Put a line across the page after each of these elements. The readers of office files do so after tidy(): the
    title and the authors are found without them. parts: [(element or None, what Heads.section gave)], the parts of the
    document that begin after these elements of the body, or at its beginning; (look,) stands for an empty line there, and
    "rule" with what LineFinder gave for a line across the page. places: [(element, what LineFinder gave)]"""
    for el, mark in reversed(parts):
        if isinstance(mark, tuple) and not extras.holds("space") and not (is_code(el) and is_code(el.getnext())):
            continue  # only an empty line inside program code matters here
        if isinstance(mark, tuple):  # an empty line, with its look
            new = lxml_html.Element("hr", {MARK: "space", extras.STYLE: mark[0]})
        else:
            new = lxml_html.Element("hr", {MARK: mark if is_line(mark) else "part " + mark})
        if el is None or el.getparent() is None:
            body.insert(0, new)
        else:
            el.addnext(new)
    for el, line in dict(places).items():
        if el.getparent() is not None:
            el.addnext(lxml_html.Element("hr", {MARK: "rule " + line}))


def web_codes(data):
    """data with the character codes of web pages, such as &nbsp;, written as numbers (&#160;), which
    XML understands; data itself if it has none."""
    import html.entities

    def number(m):
        name = m.group(1)
        if name in XML_NAMES:
            return m.group(0)
        char = html.entities.html5.get(name.decode("ascii") + ";")
        return "".join(f"&#{ord(c)};" for c in char).encode("ascii") if char else m.group(0)
    if b"&" not in data:
        return data
    fixed = NAMED_CODE.sub(number, data)
    return data if fixed == data else fixed


def keep_codes(root):
    """Put the characters of codes that the parser left as they are, such as &rsquo; in a page saved as UTF-16, into
    the text; an unknown code stays as it is written."""
    import html
    for parent in {code.getparent(): None for code in root.iter(etree.Entity)}:  # each parent once, however many it holds
        last, pieces = None, [parent.text or ""]
        for child in list(parent):
            if child.tag is etree.Entity:
                pieces += [html.unescape(child.text), child.tail or ""]
                child.tail = None
                parent.remove(child)
                continue
            set_text_after(parent, last, pieces)
            last, pieces = child, [child.tail or ""]
        set_text_after(parent, last, pieces)
    return root


VOID_TAGS = rb"(?:area|br|col|hr|img|input|link|meta)"  # these never hold text
VOID_START = re.compile(rb"<(" + VOID_TAGS + rb"(?=[\s/>])(?:[^<>\"']|\"[^\"<]*\"|'[^'<]*')*)>", re.I)
VOID_END = re.compile(rb"</" + VOID_TAGS + rb"\s*>", re.I)


def as_web_page(data):
    """The text of an XHTML page for the reader of web pages, which does not know <a/> for an empty element."""
    from html_to_fb2 import decode_html
    declared = re.match(rb"""\s*<\?xml[^>]*encoding\s*=\s*["']([\w.-]+)""", data)
    text = None
    if declared:
        try:
            text = data.decode(declared.group(1).decode("ascii"))
        except (LookupError, UnicodeDecodeError):
            pass
    if text is None:
        text = decode_html(data)
    return re.sub(r"<(?!(?:area|br|col|hr|img|input|link|meta)\b)(\w[\w:.-]*)((?:[^<>\"']|\"[^\"<]*\"|'[^'<]*')*)/>",
                  r"<\1\2></\1>", text)


def is_plain_html(data):
    """True for a page written as an ordinary web page rather than as XHTML: no XML declaration and no
    XHTML namespace at its start. Such a page is read by the web page reader, with its own encoding."""
    start = data[:4096].lstrip(b"\xef\xbb\xbf \t\r\n")
    return (start[:5].lower() == b"<html" or start[:9].lower() == b"<!doctype") \
        and not start.startswith(b"<?xml") and b"http://www.w3.org/1999/xhtml" not in start


MAX_FORMULA = 200  # characters of the description of a picture that can take its place in a sentence
MAX_LIST_HEADING = 60  # letters of the line above a table of contents that is its heading, such as "In this book"
MAX_CELL = 3000  # characters of a table cell with headings from which on it is a part of the book
MAX_TITLE = 300  # characters of a paragraph that can be the title of a chapter


def plain_title(out):
    """Take the bold letters off the lines of a title that are bold as a whole: headings are bold by their look."""
    for line in out.line_els:
        if len(line) == 1 and local(line[0].tag) == "strong" and not (line.text or "").strip() \
                and not (line[0].tail or "").strip():
            etree.strip_tags(line, fb("strong"))


def words_with_readings(ruby):
    """[([texts and elements of a word], its reading)] of a <ruby> element. A page may give each letter its reading
    (<ruby>漢<rt>かん</rt>字<rt>じ</rt></ruby>), all letters first and then all readings (<rb>漢</rb><rb>字</rb>
    <rt>かん</rt><rt>じ</rt>), or a word of several parts with one reading."""
    found = []  # ("word", [texts and elements], stands in a <rb>) and ("reading", text), in the order of the page

    def text(value):
        value = value or ""
        if "\n" in value[:len(value) - len(value.lstrip())]:  # not the line breaks between the marks
            value = value.lstrip()
        if "\n" in value[len(value.rstrip()):]:
            value = value.rstrip()
        if value:
            if found and found[-1][0] == "word" and not found[-1][2]:
                found[-1][1].append(value)
            else:
                found.append(("word", [value], False))

    def reading(el):
        """The text of el without the brackets that stand there for programs that do not know such marks."""
        return (el.text or "") + "".join(("" if tag(c) in ("rp", "rt") else reading(c)) + (
            "" if tag(c) == "rt" else c.tail or "") for c in el if isinstance(c.tag, str))

    def walk(el):
        for child in el:
            name = tag(child)
            if name in ("rt", "rp"):
                if name == "rt":
                    found.append(("reading", reading(child)))
                walk_marks(child)  # a page may leave out the end of a mark, so that the next one stands in it
            elif name == "rb" and not any(tag(c) == "rt" for c in child.iter()):
                found.append(("word", ([child.text] if child.text else []) + [
                    part for c in child for part in (c, c.tail) if part is not None], True))
            elif name in ("rtc", "rbc", "rb") or name and name != "ruby" and any(tag(c) == "rt" for c in child.iter()) and \
                    next(child.iter("{*}ruby"), None) is None:
                if name == "rtc" and (child.text or "").strip():
                    found.append(("reading", child.text))
                elif name != "rtc":
                    text(child.text)
                walk(child)
            elif name:
                if found and found[-1][0] == "word" and not found[-1][2]:
                    found[-1][1].append(child)
                else:
                    found.append(("word", [child], False))
            text(child.tail if name != "rtc" else None)

    def walk_marks(el):
        for child in el:
            if tag(child) == "rt":
                found.append(("reading", reading(child)))
            walk_marks(child)
    text(ruby.text)
    walk(ruby)
    words = []
    for is_word, group in itertools.groupby(found, lambda part: part[0] == "word"):
        group = list(group)
        if is_word:
            words += [[parts, "", single] for _, parts, single in group]
            size = len(list(itertools.takewhile(lambda part: part[2], reversed(group)))) or 1
            continue
        readings = [text for _, text in group]
        if not words:
            words, size = [[[], "", False]], 1
        last = words[-size:]
        if size > 1 and len(readings) % size == 0 and all(single for _, _, single in last):
            for n, word in enumerate(last):
                word[1] = " ".join(filter(None, (" ".join(text.split()) for text in readings[n::size])))
        else:
            words[-size:] = [[[part for word in last for part in word[0]], extras.joined_readings(
                list(filter(None, (" ".join(text.split()) for text in readings)))), False]]
    return [(parts, reading) for parts, reading, _ in words]


def free_false_readings(root):
    """Make ordinary text of the reading marks of a page that would hide some of its text: those that stand outside a
    word, and those that were never closed, so that the text of the page after them is inside them."""
    def letters(texts):
        return sum(len(LETTERS.findall(text)) for text in texts)

    def shown(el):
        """The texts of el, a part of a word, without marks that stand in it: those are not read."""
        yield el.text or ""
        for child in el:
            if tag(child) not in ("rt", "rp"):
                yield from shown(child)
            yield child.tail or ""

    def free(el):
        el.tag = el.tag[:-len(tag(el))] + "span"

    marked = [el for el in root.iter() if tag(el) in RUBY_TAGS]
    for ruby in reversed(marked):  # a word inside another one first
        if tag(ruby) != "ruby":
            continue
        fb2_cancel.check()
        good = ruby is not root and tag(ruby.getparent()) not in ("ul", "ol") and not any(  # a word in no item of its list
            tag(el) == "ruby" or tag(el) in BLOCKS or tag(el) in TABLE_TAGS for el in ruby.iterdescendants())
        if good:
            found = words_with_readings(ruby)
            kept = [text for parts, reading in found for part in [reading, *parts]
                    for text in ([part] if isinstance(part, str) else () if tag(part) in ("rt", "rp") else shown(part))]
            good = letters(kept) == letters(ruby.itertext()) and all(len(reading) <= MAX_READING for _, reading in found)
        if not good:
            free(ruby)
    for el in marked:
        if tag(el) in RUBY_TAGS and tag(el) != "ruby" and not any(tag(above) == "ruby" for above in el.iterancestors()):
            free(el)


class EpubError(Exception):
    """The file is not an EPUB book this converter can read."""


def attr(el, name):
    """An attribute that may carry the epub: prefix, such as epub:type."""
    for key in (name, "{%s}%s" % (EPUB_NS, name), "epub:" + name):
        if el.get(key) is not None:
            return el.get(key)
    return ""


def tag(el):
    return local(el.tag).lower() if isinstance(el.tag, str) else ""


def words(value):
    return set((value or "").lower().split())


# What a class name says a part of a page is, as publishing tools name them: "poem", "poem1",
# "stih", "verse-line", "epigraph2", "citation", "subtitle1", "text-author"... (\b and digits allowed).
ROLES = (
    ("poem", re.compile(r"^(poem|poema|poetry|verses?|stihi?|stikhi?|stix|stihotvorenie)([-_]?\d+)?$")),
    ("stanza", re.compile(r"^(stanza|strofa|strophe)([-_]?\d+)?$")),
    ("v", re.compile(r"^(v|verse[-_]?line|poem[-_]?line|line[-_]?of[-_]?verse|stih[-_]?line|stroka)([-_]?\d+)?$")),
    ("epigraph", re.compile(r"^(epigraph|epigraf|epigraphe)([-_]?\w+)?$")),
    ("cite", re.compile(r"^(cite|citation|citata|quote|quotation|blockquote|zitat)([-_]?\d+)?$")),
    ("subtitle", re.compile(r"^(subtitle|sub[-_]?title|subhead(ing)?|podzagolovok)([-_]?\d+)?$")),
    ("text-author", re.compile(r"^(text[-_]?author|signature|epigraph[-_]?author|poem[-_]?author|cite[-_]?author)"
                               r"([-_]?\d+)?$")),
)


# Poems as the structure vocabulary of EPUB 3 (from DAISY) names them in epub:type.
DAISY_POEMS = {"z3998:poem", "z3998:verse", "z3998:song", "z3998:hymn", "z3998:lyrics"}


def roles(value):
    """The parts that the class names in value stand for (see ROLES)."""
    found = set()
    for name in words(value):
        for role, pattern in ROLES:
            if pattern.match(name):
                found.add(role)
    return found


PRINTED = "printed "  # begins the MARK of the place where a page of the printed book begins; its number follows
MAX_PAGE_NAME = 20  # letters of such a number


def page_name(text):
    """The number of a printed page, as a book gives it: "xii", "175", "Page 175"."""
    text = " ".join((text or "").split())
    text = re.sub(r"^(?:page|pg?\.|seite|стр(?:аница|\.)|с\.)\s*(?=[\divxlc])", "", text, flags=re.I)
    return text if len(text) <= MAX_PAGE_NAME else ""


def mark_printed(root, places):
    """Mark in the page root where the pages of the printed book begin: places holds (element, number) in the order of
    the text. A mark between two paragraphs moves to the beginning of the next one. Returns the numbers after which nothing follows."""
    if not places:
        return []
    def block_of(el):
        while el is not None and tag(el) not in BLOCKS:
            el = el.getparent()
        return el
    order, holders = {}, set()  # holders: the blocks that have words of their own
    for n, el in enumerate(root.iter()):
        order[el] = n
        if tag(el) in BLOCKS:
            here = el
        elif not tag(el) or tag(el) in SKIPPED or not (el.text or "").strip():
            here = None
        else:
            here = block_of(el)
        if here is not None and (here is not el or (el.text or "").strip()):
            holders.add(here)
        if (el.tail or "").strip():
            holders.add(block_of(el.getparent()))
    holders.discard(None)
    blocks = sorted(holders, key=order.get)
    starts = [order[el] for el in blocks]
    left = []
    ends = {}  # block -> how many marks stand at its beginning already
    for el, number in places:
        new = lxml_html.Element("span", {MARK: PRINTED + number})
        if block_of(el.getparent()) in holders:
            new.tail = None
            el.addprevious(new)
            continue
        at = bisect_left(starts, order[el])
        if at == len(blocks):
            left.append(number)
            continue
        block = blocks[at]
        count = ends.get(block, 0)
        ends[block] = count + 1
        if count:
            new.tail, block[count - 1].tail = block[count - 1].tail, None
        else:
            new.tail, block.text = block.text, None
        block.insert(count, new)
    return left


def drop_page_numbers(root):
    """Leave out the page numbers of the printed book that a page marks as such (epub:type="pagebreak",
    role="doc-pagebreak"): they would otherwise stand in the text, often in the middle of a sentence.
    The mark itself stays, empty, so that a link to the page still finds its place. Returns [(mark, number)]."""
    found = []
    for el in list(root.iter()):
        if isinstance(el.tag, str) and (words(attr(el, "type")) | words(el.get("role"))) & {"pagebreak", "doc-pagebreak"}:
            found.append((el, page_name(el.get("title") or el.get("aria-label") or "".join(el.itertext()))))
            el.text = None
            for child in list(el):
                el.remove(child)
            before = el.getprevious().tail if el.getprevious() is not None else \
                el.getparent().text if el.getparent() is not None else None
            if el.tail and el.tail[:1].isspace() and (before or "")[-1:].isspace():
                el.tail = el.tail.lstrip()  # "comply 175 with" becomes "comply with", not "comply  with"
    return found


def style_value(el, prop, lower=True):
    m = re.search(r"(?:^|;)\s*%s\s*:\s*([^;]+)" % prop, el.get("style") or "", re.I)
    return (m.group(1).strip().lower() if lower else m.group(1).strip()) if m else ""


def is_note_block(el):
    kinds = words(attr(el, "type")) | words(el.get("role")) | {w.replace("doc-", "") for w in words(el.get("role"))}
    return bool(kinds & {"footnote", "endnote", "rearnote", "note"})


def drop_controls(root):
    """Take out the control characters that a page with errors may hold: no XML file, and so no result, can."""
    for el in root.iter():
        for place in ("text", "tail"):
            text = getattr(el, place)
            if text and CONTROLS.search(text):
                setattr(el, place, CONTROLS.sub("", text))
        for name, value in el.attrib.items() if isinstance(el.tag, str) else ():
            if CONTROLS.search(value):
                el.set(name, CONTROLS.sub("", value))


def is_label(text):
    """True if text is nothing but the mark of a note, such as "[1]", "*" or "iv"."""
    return bool(NOTE_LABEL.match(text) or ROMAN_LABEL.match(text) or BACK_LABEL.match(text))


def holds_blocks(el):
    """True if el is an inline element, such as <span>, with paragraphs in it: some programs put a chapter or a note
    into one that has the id."""
    return tag(el) in ("span", "a", "font") and not el.get("href") and any(tag(c) in BLOCKS for c in el)


def first_text(el):
    """The text of the first paragraph in el that has any."""
    for block in el.iter():
        if tag(block) in BLOCKS and not any(tag(c) in BLOCKS for c in block):
            text = "".join(block.itertext()).strip()
            if text:
                return text
    return ""


def rstrip_line(el):
    """Remove trailing spaces at the end of a line element."""
    last = el
    while len(last) and not (last[-1].tail or "").strip():
        if last[-1].tail:
            last[-1].tail = ""
        if local(last[-1].tag) == "image" or (last[-1].text or "").strip() or len(last[-1]):
            last = last[-1]
            continue
        break
    if last is not el and (last.tail or "").strip():
        last.tail = last.tail.rstrip()
    elif not len(last) and last.text:
        last.text = last.text.rstrip()


class Epub:
    """Reads one EPUB file and builds the FB2 tree. version names this program in the
    book's details; labels are the labels of fb2_to_docx's book information page."""

    def __init__(self, src, version="", labels=None, data=None):  # data: the file's bytes, if not on disk
        self.src = Path(src)
        self.version = version
        self.labels = labels or {}
        self.warnings = []
        self.built_formulas = 0  # formulas with fractions, roots and the like, written in one line
        self.office = False  # made from the file of a word processor
        self.marked = False  # its pages may hold extras.KEPT already
        self.document = False  # made from a document or a web page (see epub_book)
        self.true_levels = False  # the levels of its headings are those of the document, not found by the program
        self.own_title = None  # the heading with extras.OWN_TITLE
        self.nested = 0  # tables inside the cells of tables
        self.lists = 0  # the lists met so far
        self.base_font, self.base_size, self.found_size = None, 11, False  # of ordinary text, in points
        self.marks = 0  # markup signs in the parts read so far, for check_elements
        self.attributes = AttributeCount(src)  # of the pages read as web pages
        try:
            self.zip = open_zip(self.src if data is None else data, self.src)
            infos = self.zip.infolist()
        except ZipTooLarge as exc:
            raise EpubError(str(exc)) from exc
        except (OSError, zipfile.BadZipFile) as exc:
            raise EpubError(f"{src} is not a valid EPUB book: {exc}") from exc
        if sum(i.file_size for i in infos) > MAX_EPUB_SIZE:
            raise EpubError(f"{src} is too large to convert")
        # Names inside the book, with "/" between folders also where a careless maker wrote "\\"; and the
        # same in small letters, for books whose lists differ from their files in capital letters only
        # (Windows does not tell them apart, so such books are made there unnoticed).
        self.real = {}
        for info in infos:
            self.real.setdefault(info.filename.replace("\\", "/"), info.filename)
        self.names = set(self.real)
        self.styles = ""  # the text of the style sheets, for the drawings inside the pages
        self.sheets = {}  # the text of each style sheet
        self.by_lower = {}
        for name in sorted(self.names):
            self.by_lower.setdefault(name.lower(), name)
        self.check_protection()
        try:
            container = self.xml("META-INF/container.xml")
            rootfile = next((el.get("full-path") for el in container.iter() if tag(el) == "rootfile"), None)
            if not rootfile:
                raise KeyError("no package file")
            self.opf_path = self.found(unquote(rootfile).replace("\\", "/"))
            self.opf = self.xml(self.opf_path)
        except (KeyError, etree.XMLSyntaxError, ValueError) as exc:
            raise EpubError(f"{src} is not a valid EPUB book: {exc}") from exc
        self.media = set()  # (page, number) of its sounds and videos
        self.printed = {}  # see read_printed
        self.printed_before = []  # see mark_pages
        self.read_package()
        self.binaries = {}  # file name in the book -> (binary id, content type, bytes)
        self.refused = set()  # pictures that cannot be shown
        self.inside = {}  # name -> the SVG file data of a drawing that stands inside a page
        self.drawings = {}  # name of an SVG, EMF or WMF picture -> its drawing.Drawn
        self.larger = {}  # the same name -> [(Drawn, binary id)] of those made of it for places where it is larger
        self.memory = drawing.Memory()
        self.sources = {}  # name of a picture that another reader made of a drawing -> (Drawn, function that draws it in a size)
        self.pixels = {}  # name of any other picture -> (width, height) in pixels, which is how large a page shows it
        self.ids = {}  # (file, id) -> FB2 id
        self.notes = []  # (number, element)
        self.note_labels = []  # what is shown for each of them: its number, or a mark typed by hand
        self.unnumbered = 0  # those with such a mark
        self.note_numbers = {}  # note element -> number
        self.consumed = set()  # note elements, which are left out of the text
        self.other_names = {}  # an anchor that shares its place with another one -> that one
        self.pending_anchors = []
        self.wrappers = set()  # see find_wrappers
        self.around_blocks = set()  # the elements that wrap() has met
        self.chapters = {}  # see find_chapters
        self.block_styles = {}  # element -> what block_style() found
        self.in_note = False

    # ---------- reading the package ----------
    def check_protection(self):
        if "META-INF/encryption.xml" not in self.names:
            return
        try:
            enc = self.xml("META-INF/encryption.xml")
        except (etree.XMLSyntaxError, KeyError, ValueError):
            enc = None
        protected = enc is None
        for data in (enc.iter() if enc is not None else []):
            if tag(data) != "encrypteddata":
                continue
            method = next((m.get("Algorithm", "") for m in data.iter() if tag(m) == "encryptionmethod"), "")
            uri = next((m.get("URI", "") for m in data.iter() if tag(m) == "cipherreference"), "")
            font = re.search(r"\.(otf|ttf|woff2?)$", uri, re.I) or method in FONT_OBFUSCATION
            if not font:
                protected = True
        if protected:
            raise EpubError(f"{self.src} is copy-protected (DRM), so it cannot be read. "
                            f"Only EPUB books without copy protection can be converted.")

    @staticmethod
    def parser(recover=False):
        return etree.XMLParser(resolve_entities=False, no_network=True, recover=recover, huge_tree=False)

    def found(self, name):
        """The name of the file in the book for name, also if it differs in capital letters only."""
        return name if name in self.names else self.by_lower.get(name.lower(), name)

    def read(self, name):
        name = self.found(name)
        return self.zip.read(self.real.get(name, name))

    def xml(self, name):
        data = self.read(name)
        self.marks = check_elements(data, self.src, self.marks)
        return keep_codes(etree.fromstring(web_codes(data), self.parser()))

    def page(self, name):
        """The XHTML page name, parsed leniently: broken pages are read as far as possible. Tags nested
        more than MAX_DEPTH levels deep are taken away, their text kept."""
        from html_to_fb2 import flatten_deep, free_table_text
        data = self.read(name)
        self.marks = check_elements(data, self.src, self.marks)  # all pages of the book together
        before = len(self.warnings)
        root = self.parsed_page(name, data)
        if len(self.warnings) > before or is_plain_html(data):
            drop_controls(root)
        flatten_deep(root)
        free_table_text(root)
        free_false_readings(root)
        self.page_drawings(root, name)
        self.built_formulas += fb2_math.write_out(root)
        self.count_media(root, name)
        printed = drop_page_numbers(root)
        if extras.holds("pages"):
            self.mark_pages(root, name, printed)
        return root

    def count_media(self, root, name):
        """Note the sounds and videos of the page name, which no result can hold."""
        for n, el in enumerate(el for el in root.iter() if tag(el) in ("audio", "video", "object", "embed")):
            kind = (el.get("type") or "").lower()
            if tag(el) in ("audio", "video") or kind.startswith(("audio/", "video/")):
                if not any(tag(up) in ("audio", "video", "object") for up in el.iterancestors()):
                    self.media.add((name, n))

    def media_note(self):
        """The messages about them, as a list."""
        spoken = any(media == "application/smil+xml" for _, media, _ in self.manifest.values())
        return ([f"Sound and video were left out: {len(self.media)}."] if self.media else []) + (
            ["The recording of the book being read aloud was left out."] if spoken else [])

    def mark_pages(self, root, name, printed):
        """Mark where the pages of the printed book begin in the page name: at the marks printed, and at the places that
        the book's list of printed pages names."""
        listed = self.printed.get(name, {})
        if not listed and not printed and not self.printed_before:
            return
        known = {el: number or page_name(listed.get(el.get("id"), "")) for el, number in printed}
        found = {number for number in known.values()}
        for el in root.iter():
            if el not in known and tag(el) and (el.get("id") or el.get("name")) in listed:
                number = page_name(listed[el.get("id") or el.get("name")])
                if number not in found:
                    known[el] = number
            elif tag(el) == "body" and "" in listed and page_name(listed[""]) not in found:
                known[el] = page_name(listed[""])
        before = [(root, number) for number in self.printed_before]  # at the end of the page of the file before this one
        self.printed_before = mark_printed(root, before + [(el, known[el]) for el in root.iter() if known.get(el)])

    def page_drawings(self, root, page):
        """Turn the drawings and other special pictures of the page into plain ones."""
        def keep(data):
            name = f"konvertum-drawing-{len(self.inside) + 1}.svg"
            self.inside[name] = data
            return name
        own = "\n".join(el.text or "" for el in root.iter("{*}style") if tag(el.getparent()) == "head")
        page_pictures.prepare(root, keep, lambda name: self.resolve(page, name)[0], self.styles + own)

    def parsed_page(self, name, data):
        from html_to_fb2 import MOST_LEVELS, cut_short, decode_html, deeper_than, parse_html
        if is_plain_html(data):  # an old web page: unclosed tags, its encoding only in a <meta> tag
            notes = []
            root = parse_html(decode_html(data), notes, self.src, self.attributes)
            self.warnings += [f'Page "{posixpath.basename(name)}": {note}' for note in notes]
            return root
        # Codes such as &nbsp; or &rsquo;, which only web pages know, first: in a page that names its document type
        # they are no error for the parser, but no text either.
        data = web_codes(data)
        for huge in (False, True):  # huge: deeper than 256 levels, or a paragraph over 10 MB (size checked above)
            try:
                root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=huge))
            except etree.XMLSyntaxError:
                continue
            if not deeper_than(root, MOST_LEVELS):
                return keep_codes(root)
        # What follows an open <br> would be inside it.
        data = VOID_END.sub(b"", VOID_START.sub(lambda m: b"<" + m.group(1).rstrip(b"/ \t\r\n") + b"/>", data))
        if b"\0" not in data:  # not UTF-16. In an attribute, some versions of the parser would take its end for text.
            data = CONTROL_BYTES.sub(b"", data)
        root = None
        parser = etree.XMLParser(resolve_entities=False, no_network=True, recover=True, huge_tree=True)
        try:
            root = etree.fromstring(data, parser)
        except etree.XMLSyntaxError:
            pass
        if cut_short(parser) or root is not None and deeper_than(root, MOST_LEVELS):
            # Some versions of the parser drop the text after more than 2,048 levels: read as a web page.
            notes = []
            root = parse_html(as_web_page(data), notes, self.src, self.attributes)
            self.warnings += [f'Page "{posixpath.basename(name)}": {note}' for note in notes]
            return root
        if root is not None:
            root = keep_codes(root)
        if root is None or not any(tag(el) == "body" for el in root.iter()):
            root = parse_html(as_web_page(data), None, self.src, self.attributes)
        else:
            body = next((el for el in root if tag(el) == "body"), None)
            if body is not None:  # text that a broken tag left outside the body is put back into it
                ahead = 0  # elements before the body go to its start, in order; those after it, to its end
                after = False
                for el in list(root):
                    if el is body:
                        after = True
                    elif isinstance(el.tag, str) and tag(el) != "head":
                        if after:
                            body.append(el)
                        else:
                            body.insert(ahead, el)
                            ahead += 1
        self.warnings.append(f'Page "{posixpath.basename(name)}" has errors; it was read as far as possible.')
        return root

    def resolve(self, base, href):
        """The file name in the book and the fragment for a link href in the file base."""
        parts = urlsplit(href)
        path = unquote(parts.path)
        path = path.replace("\\", "/")
        name = posixpath.normpath(posixpath.join(posixpath.dirname(base), path)) if path else base
        return self.found(name.lstrip("/")), unquote(parts.fragment)

    def read_package(self):
        meta = next((el for el in self.opf if tag(el) == "metadata"), None)
        self.meta = meta if meta is not None else etree.Element("metadata")
        self.manifest = {}  # id -> (file name, media type, properties)
        self.by_name = {}
        for el in self.opf.iter():
            if tag(el) == "item" and el.get("href") is not None:
                name = self.resolve(self.opf_path, el.get("href"))[0]
                item = (name, (el.get("media-type") or "").lower(), words(el.get("properties")))
                self.manifest[el.get("id")] = item
                self.by_name[name] = item
        self.spine = []
        absent = []  # pages that the book lists, but does not hold
        ncx = None
        for el in self.opf.iter():
            if tag(el) == "spine":
                ncx = el.get("toc")
            elif tag(el) == "itemref" and el.get("idref") in self.manifest:
                name, media, _ = self.manifest[el.get("idref")]
                if "html" in media or name.lower().endswith((".xhtml", ".html", ".htm")):
                    pages = self.spine if name in self.names else absent
                    if name not in pages:
                        pages.append(name)
        if not self.spine:
            raise EpubError(f"{self.src} is not a valid EPUB book: it has no pages")
        self.nav_name = next((n for n, m, p in self.manifest.values() if "nav" in p), None)
        self.ncx_name = self.manifest[ncx][0] if ncx in self.manifest else next(
            (n for n, m, p in self.manifest.values() if m == "application/x-dtbncx+xml"), None)
        absent = [posixpath.basename(name) for name in absent if name != self.nav_name]
        if absent:
            self.warnings.append(f"{len(absent)} page(s) are not stored in the book, so their text is missing: "
                                 f"{', '.join(absent[:10])}{' …' if len(absent) > 10 else ''}.")
        self.toc = self.read_toc()  # [(file, fragment, title, depth)]
        if extras.holds("pages"):
            self.read_printed()

    def read_printed(self):
        """The book's own list of the pages of the printed book: self.printed is {file: {fragment: number}}."""
        entries = []  # (base, address, number)
        try:
            if self.nav_name in self.names:
                for nav in self.page(self.nav_name).iter():
                    if tag(nav) == "nav" and "page-list" in words(attr(nav, "type")) | words(nav.get("role")):
                        entries += [(self.nav_name, a.get("href"), "".join(a.itertext())) for a in nav.iter()
                                    if tag(a) == "a" and a.get("href")]
            if not entries and self.ncx_name in self.names:
                for point in self.xml(self.ncx_name).iter():
                    if tag(point) == "pagetarget":
                        label = next((t for t in point.iter() if tag(t) == "text"), None)
                        content = next((c for c in point if tag(c) == "content"), None)
                        if content is not None and content.get("src"):
                            entries.append((self.ncx_name, content.get("src"), point.get("value") or "" if label is None
                                            else "".join(label.itertext())))
        except (KeyError, etree.XMLSyntaxError, ValueError):
            return
        for base, href, number in entries:
            name, fragment = self.resolve(base, href)
            self.printed.setdefault(name, {}).setdefault(fragment, number)

    def read_toc(self):
        entries = []
        try:
            if self.nav_name and self.nav_name in self.names:
                nav_page = self.page(self.nav_name)
                nav = next((el for el in nav_page.iter() if tag(el) == "nav" and "toc" in words(attr(el, "type"))),
                           None)
                if nav is not None:
                    def walk(ol, depth):
                        for li in ol:
                            if tag(li) != "li":
                                continue
                            a = next((c for c in li if tag(c) in ("a", "span")), None)
                            if a is not None and a.get("href"):
                                name, frag = self.resolve(self.nav_name, a.get("href"))
                                entries.append((name, frag, " ".join("".join(a.itertext()).split()), depth))
                            for sub in li:
                                if tag(sub) == "ol":
                                    walk(sub, depth + 1)
                    for ol in nav:
                        if tag(ol) == "ol":
                            walk(ol, 1)
            if not entries and self.ncx_name and self.ncx_name in self.names:
                ncx = self.xml(self.ncx_name)

                def walk_ncx(parent, depth):
                    for point in parent:
                        if tag(point) != "navpoint":
                            continue
                        label = next((t for t in point.iter() if tag(t) == "text"), None)
                        content = next((c for c in point if tag(c) == "content"), None)
                        if content is not None and content.get("src"):
                            name, frag = self.resolve(self.ncx_name, content.get("src"))
                            text = " ".join("".join(label.itertext()).split()) if label is not None else ""
                            entries.append((name, frag, text, depth))
                        walk_ncx(point, depth + 1)
                for nav_map in ncx.iter():
                    if tag(nav_map) == "navmap":
                        walk_ncx(nav_map, 1)
        except (KeyError, etree.XMLSyntaxError, ValueError):
            pass
        return entries

    # ---------- details of the book ----------
    def details(self):
        dc = {}
        refines = {}  # id -> {property: value}
        named = {}
        roles_of = {}  # id of a person: all their roles
        for el in self.meta.iter():
            name = tag(el)
            if name == "meta":
                if el.get("refines"):
                    found = refines.setdefault(el.get("refines").lstrip("#"), {})
                    found[el.get("property", "")] = (el.text or "").strip()
                    if el.get("property") == "role":  # a person may have several roles, such as author and editor
                        roles_of.setdefault(el.get("refines").lstrip("#"), set()).add((el.text or "").strip().lower())
                elif el.get("name"):
                    named[el.get("name")] = el.get("content", "")
                elif el.get("property"):
                    named.setdefault(el.get("property"), (el.text or "").strip())
                    if el.get("property") == "belongs-to-collection":
                        dc.setdefault("collections", []).append(el)
            elif isinstance(el.tag, str) and el.tag.startswith("{http://purl.org/dc/elements/1.1/}"):
                dc.setdefault(name, []).append(el)

        def role(el):
            if el.get("id") in roles_of:
                found = roles_of[el.get("id")]
                return "aut" if "aut" in found else "trl" if "trl" in found else sorted(found)[0]
            value = el.get("{http://www.idpf.org/2007/opf}role") or el.get("role") or ""
            return value.lower()

        def text(el):
            return " ".join("".join(el.itertext()).split())

        authors = [text(el) for el in dc.get("creator", []) if role(el) in ("", "aut") and text(el)]
        translators = [text(el) for el in dc.get("creator", []) + dc.get("contributor", [])
                       if role(el) == "trl" and text(el)]
        # Details that FB2 has no place of its own for, kept under these names.
        people = dc.get("creator", []) + dc.get("contributor", [])
        extra = [("subtitle", text(t)) for t in dc.get("title", [])
                 if refines.get(t.get("id"), {}).get("title-type") == "subtitle"]
        extra += [("editor", text(el)) for el in people if role(el) == "edt"]
        extra += [("illustrator", text(el)) for el in people if role(el) == "ill"]
        extra += [("rights", text(el)) for el in dc.get("rights", [])]
        titles = dc.get("title", [])
        main = next((t for t in titles if refines.get(t.get("id"), {}).get("title-type") == "main"), None)
        title = text(main if main is not None else titles[0]) if titles else ""
        series = []
        for el in dc.get("collections", []):
            ref = refines.get(el.get("id"), {})
            if ref.get("collection-type", "series") == "series" and (el.text or "").strip():
                series.append(((el.text or "").strip(), ref.get("group-position", "")))
        if not series and named.get("calibre:series"):
            series.append((named["calibre:series"], named.get("calibre:series_index", "")))
        series = [(name, number[:-2] if number.endswith(".0") else number) for name, number in series]
        isbn = ""
        for el in dc.get("identifier", []):
            value = text(el)
            scheme = (el.get("{http://www.idpf.org/2007/opf}scheme") or el.get("scheme") or "").lower()
            m = ISBN.match(value)
            digits = re.sub(r"[\s-]", "", m.group(1) if m else value)
            if m or scheme == "isbn" or re.fullmatch(r"97[89]\d{10}|\d{9}[\dXx]", digits):
                isbn = m.group(1) if m else value
                break
        date = next((text(el) for el in dc.get("date", []) if re.match(r"\d{4}", text(el))), "")
        description = ""
        if dc.get("description"):
            description = self.description_text("".join(dc["description"][0].itertext()))
        return {
            "title": title,
            "authors": authors,
            "translators": translators,
            "language": next((text(el) for el in dc.get("language", []) if text(el)), ""),
            "description": description,
            "subjects": [text(el) for el in dc.get("subject", []) if text(el)],
            "publisher": next((text(el) for el in dc.get("publisher", []) if text(el)), ""),
            "year": date[:4],
            "isbn": isbn,
            "series": series,
            "cover": named.get("cover", ""),
            "date": date,
            "extra": [(name, value) for name, value in extra if value],
        }

    @staticmethod
    def description_text(value):
        """Plain lines from a description, which may hold HTML."""
        if "<" in value:
            try:
                from html_to_fb2 import parse_html
                root = parse_html(f"<html><body><div>{value}</div></body></html>", None, "The description")
                frag = root.find("body")
                if frag is None:
                    frag = root
                lines = []
                for el in frag.iter():
                    if el.tag in ("p", "div", "li") or el is frag:
                        own = (el.text or "") + "".join(
                            "".join(c.itertext()) + (c.tail or "") for c in el if c.tag not in ("p", "div", "li"))
                        if own.strip():
                            lines.append(" ".join(own.split()))
                return "\n".join(lines)
            except (etree.ParserError, ValueError, TooManyElements):
                value = re.sub(r"<[^>]+>", " ", value)
        return "\n".join(" ".join(line.split()) for line in value.splitlines() if line.strip())

    # ---------- style sheets ----------
    def read_css(self):
        """Text styles given to classes in the book's style sheets, such as .italic { font-style: italic }."""
        self.code_spaces = False  # inside program code whose style keeps the spaces
        self.css = {}
        self.tag_css = {}  # the styles of whole kinds of elements, such as body
        known = ("white-space", "font-style", "font-weight", "text-align", "vertical-align", "text-decoration", "text-decoration-line")
        if extras.wanted():
            known += ("margin", "margin-left", "text-indent", "width", "height", "float")
        if extras.look_wanted():
            known += ("color", "background", "background-color", "font-family", "font-size", "font-variant")
        room = MAX_STYLES
        for name, media, _ in self.manifest.values():
            if media != "text/css" or name not in self.names:
                continue
            try:
                found = self.found(name)
                if self.zip.getinfo(self.real.get(found, found)).file_size > room:  # before it is unpacked
                    break  # the text is read all the same, without the looks given further on
                data = self.read(name)
                room -= len(data)
                text = data.decode("utf-8", "replace")
            except (KeyError, ZipTooLarge):
                continue
            self.styles += text + "\n"
            self.sheets[name] = text
            text = re.sub(r"/\*.*?(?:\*/|\Z)", "", text, flags=re.S)  # an unclosed comment goes on to the end
            for rule in text.split("}")[:-1]:
                head, brace, body = rule.rpartition("{")
                if not brace:
                    continue
                fb2_cancel.check()
                selectors = re.split("[{@]", head)[-1]
                if not selectors:
                    continue
                decls = {}
                for decl in body.split(";"):
                    prop, _, value = decl.partition(":")
                    prop = prop.strip().lower()
                    if prop in known:
                        value = value.strip() if prop == "font-family" else value.strip().lower()
                        decls[prop.replace("-line", "")] = value.replace("!important", "").strip()
                if not decls:
                    continue
                for selector in selectors.split(","):
                    m = re.fullmatch(r"\s*(?:[a-z0-9]+)?\.([\w-]+)\s*", selector, re.I)
                    if m:
                        self.css.setdefault(m.group(1), {}).update(decls)
                    elif selector.strip().lower() in STYLED_TAGS:
                        self.tag_css.setdefault(selector.strip().lower(), {}).update(decls)

    def backgrounds(self, sheet, base):
        """{(kind of element or "", ".class", "#id" or ""): the picture behind such elements} as the style sheet says.
        base: the file in which it stands."""
        found = {}
        for rule in re.sub(r"/\*.*?(?:\*/|\Z)", "", sheet, flags=re.S).split("}")[:-1]:
            m = BACKGROUND.search(rule)
            if not m:
                continue
            head = re.split("[{@]", rule[:m.start() + 1].rpartition("{")[0])[-1]
            picture = self.background(m, base)
            for selector in head.split(",") if picture else ():
                m = re.fullmatch(r"\s*([a-z0-9]*)([.#][\w-]+)?\s*", selector, re.I)
                if m and (m[1] or m[2]):
                    found[m[1].lower(), m[2] or ""] = picture
        return found

    def background(self, m, base):
        """The picture that BACKGROUND has found in the file base: its name in the book, or an address that holds it."""
        address = (m[1] or m[2] or m[3] or "").strip()
        return address if address.startswith("data:") else self.resolve(base, address)[0]

    def show_backgrounds(self, pages):
        """Put the picture behind a page with hardly any text into the page: such a page shows nothing else. One that also stands
        behind pages with text only adorns them, and so does a small one."""
        sheets = {}
        for name, media, _ in self.manifest.values():
            if media == "text/css" and "background" in self.styles and name in self.names:
                try:
                    if self.zip.getinfo(self.real.get(self.found(name), self.found(name))).file_size > MAX_STYLES:
                        continue
                    text = self.read(name).decode("utf-8", "replace")
                except (KeyError, ZipTooLarge):
                    continue
                if len(sheets) < MAX_BACKGROUNDS:
                    sheets.update(self.backgrounds(text, name))
        places, adorning = [], set()
        for page, root in pages.items():
            fb2_cancel.check()
            own = dict(sheets)
            for el in root.iter("{*}style"):
                own.update(self.backgrounds(el.text or "", page))
            body = next((el for el in root.iter() if tag(el) == "body"), root)
            empty = len("".join("".join(body.itertext()).split())) <= MOST_OVER_PICTURE and not any(
                tag(el) in ("img", "image", "svg", "video", "table") for el in body.iter())
            for el in [root, *body.iter()] if own or empty else ():
                if not isinstance(el.tag, str):
                    continue
                m = BACKGROUND.search("; " + (el.get("style") or ""))
                name, marks = tag(el), ["." + cls for cls in (el.get("class") or "").split()] + ["#" + (el.get("id") or "")]
                picture = self.background(m, page) if m else next((own[key] for key in [
                    *((kind, mark) for mark in marks for kind in (name, "")), (name, "")] if key in own), None)
                if picture and empty:
                    places.append((page, body if el in (root, body) else el, picture))
                elif picture:
                    adorning.add(picture)
        for page, el, picture in places[:MAX_BACKGROUNDS]:
            if picture in adorning or not picture.startswith("data:") and picture not in self.names:
                continue
            try:
                size = fb2_pictures.size_of(self.picture_data(picture))
            except (KeyError, ZipTooLarge, ValueError, OSError):
                continue
            if size is None or min(size) < SMALLEST_BACKGROUND:
                continue
            img = el.makeelement(re.sub(r"[^}]*$", "", el.tag) + "img")
            here = picture.startswith("data:")
            img.set("src", picture if here else quote(posixpath.relpath(picture, posixpath.dirname(page) or ".")))
            img.tail, el.text = el.text, None
            if tag(el) == "body":
                holder = el.makeelement(re.sub(r"[^}]*$", "", el.tag) + "p")
                holder.tail, img.tail = img.tail, None
                holder.append(img)
                img = holder
            el.insert(0, img)

    def style(self, el, prop):
        """The value of a text style of el, from its style attribute or its classes."""
        value = style_value(el, prop)
        if value:
            return value
        for cls in (el.get("class") or "").split():
            if prop in self.css.get(cls, {}):
                value = self.css[cls][prop]
        return value

    def shows_spaces(self, el, above):
        """True if a browser shows every space in el, because its style says so. above: the same for what el is in."""
        value = self.style(el, "white-space") or self.tag_css.get(tag(el), {}).get("white-space", "")
        return value in ("pre", "pre-wrap", "break-spaces") if value and value != "inherit" else above

    # ---------- pictures ----------
    def picture(self, name, size=None):
        """The binary id for the picture file name in the book, or None, with one warning however often it is shown.
        size: how large the page shows it, in points, if it says so."""
        if name in self.binaries:
            return self.sharp(name, size) if name in self.drawings or name in self.sources else self.binaries[name][0]
        if name in self.refused:
            return None
        found = self.load_picture(name, size)
        if found is None:
            self.refused.add(name)
        return found

    def sharp(self, name, size):
        """The binary id of the picture of a drawing that has pixels enough for this size. If there is none, one is made."""
        first = self.drawings.get(name) or self.sources[name][0]
        made = [(first, self.binaries[name][0]), *self.larger.get(name, ())]
        found = next((bid for done, bid in made if done.is_sharp(size)), None)
        if found is None:
            done = self.drawn_again(name, size)
            if done is None:  # what there is must do
                return made[-1][1]
            ctype = fb2_pictures.kind_of(done.data)
            found = f"drawing{len(self.binaries) + 1}.{KEPT_PICTURES[ctype]}"
            self.binaries[f"{name} {len(made) + 1}"] = found, ctype, done.data
            self.larger.setdefault(name, []).append((done, found))
        return found

    def drawn_again(self, name, size):
        try:
            return self.sources[name][1](size) if name in self.sources else self.drawn(name, self.picture_data(name), size)
        except (drawing.DrawingError, ZipTooLarge):
            return None

    def picture_data(self, name):
        """The file data of the picture name: a file in the book, a drawing inside a page, or an address that holds it."""
        if name in self.inside:
            return self.inside[name]
        if name.startswith("data:"):
            head, _, text = name.partition(",")
            try:
                return base64.b64decode(unquote(text), validate=False) if ";base64" in head.lower() else unquote_to_bytes(text)
            except (binascii.Error, ValueError):
                return b""
        return self.read(name)

    def drawn(self, name, data, size):
        """The drawing.Drawn of the SVG, EMF or WMF picture data."""
        base = "" if name in self.inside or name.startswith("data:") else name

        def load(other):
            other = self.resolve(base, other)[0] if base else other
            return self.read(other) if other in self.names else None
        return self.memory.draw(data, size, load, posixpath.dirname(base))

    def load_picture(self, name, size=None):
        from fb2_to_docx import too_many_pixels
        shown = posixpath.basename(name) if not name.startswith("data:") else "picture inside the page"
        if name not in self.names and name not in self.inside and not name.startswith("data:"):
            self.warnings.append(f'Picture "{shown}" is not stored in the book, so it was left out.')
            return None
        try:
            data = self.picture_data(name)
        except ZipTooLarge:
            self.warnings.append(f'Picture "{shown}" unpacks to far more than its size, so it was left out for safety.')
            return None
        if data.startswith((b"\xff\xd8", b"\x89PNG")) and too_many_pixels(data):  # header only, nothing unpacked
            self.warnings.append(f'Picture "{shown}" is far too large (more than 80 million pixels), '
                                 f'so it was left out for safety.')
            return None
        if data.startswith(b"\xff\xd8"):
            ctype = "image/jpeg"
        elif data.startswith(b"\x89PNG"):
            ctype = "image/png"
        elif drawing.kind_of(data):
            try:
                done = self.drawn(name, data, size)
            except (drawing.DrawingError, ZipTooLarge) as exc:
                reason = exc if isinstance(exc, drawing.DrawingError) else drawing.TOO_MUCH
                self.warnings.append(f'Picture "{shown}" {reason}')
                return None
            self.drawings[name] = done
            data, ctype = done.data, fb2_pictures.kind_of(done.data)
        else:
            try:
                from fb2_to_docx import open_image
                with open_image(data) as img:  # refuses decompression bombs, as for FB2 books
                    if (img.format or "").lower() not in CONVERTIBLE_PICTURES:
                        raise ValueError(img.format)
                    img.seek(0)
                    img.load()
                    data = fb2_pictures.pack(img, data)
                ctype = fb2_pictures.kind_of(data)
            except Exception as exc:  # Pillow missing, or the picture is damaged or far too large
                if type(exc).__name__ == "DecompressionBombError":
                    self.warnings.append(f'Picture "{shown}" is far too large (more than 80 million pixels), '
                                         f'so it was left out for safety.')
                    return None
                self.warnings.append(f'Picture "{shown}" is damaged or in an unknown format, so it was left out.')
                return None
        if name in self.sources and not self.sources[name][0].is_sharp(size):
            done = self.drawn_again(name, size)
            if done is not None:
                self.sources[name] = done, self.sources[name][1]
                data, ctype = done.data, fb2_pictures.kind_of(done.data)
        if name not in self.drawings and extras.wanted():
            try:
                self.pixels[name] = fb2_pictures.size_of(data)
            except Exception:  # damaged: that is said when the result is written
                pass
        kind = "drawing" if name in self.drawings or posixpath.basename(name).startswith("drawing-") else "img"
        bid = f"{kind}{len(self.binaries) + 1}.{KEPT_PICTURES[ctype]}"
        self.binaries[name] = (bid, ctype, data)
        return bid

    def image_name(self, el, base):
        """The file name of the picture an <img> or SVG <image> element shows, or None."""
        href = el.get("src") if tag(el) == "img" else (el.get(HREF) or el.get("href"))
        if not href:
            return None
        if href.startswith("data:") or href in self.inside:
            return href
        return self.resolve(base, href)[0]

    # ---------- notes and links ----------
    def fb2_id(self, key):
        if key not in self.ids:
            self.ids[key] = f"b{len(self.ids) + 1}"
        return self.ids[key]

    def leave_out_hidden(self, pages):
        """Take out the text that the style sheet of the book hides, if that is sure to be right."""
        targets = {(name, place) for name, place, *_ in self.toc if place}
        for name, root in pages.items():
            for a in root.iter():
                if tag(a) == "a" and a.get("href") and not EXTERNAL.match(a.get("href")):
                    try:
                        targets.add(self.resolve(name, a.get("href")))
                    except ValueError:  # not an address
                        pass
        sheets = {}  # what hides text in one page or in some readers only does not count for the other ones
        for name, root in pages.items():
            sheets[name] = []
            for link in root.iter():
                if tag(link) == "link" and (link.get("rel") or "").strip().lower() == "stylesheet" and epub_hidden.for_all(link):
                    try:
                        sheets[name].append(self.sheets.get(self.resolve(name, link.get("href") or "")[0], ""))
                    except ValueError:
                        pass
        epub_hidden.leave_out(pages, sheets, targets, is_note_block)

    def find_wrappers(self, pages):
        """Note the inline elements, such as <span>, that hold headings, tables, lists or poems: they are read as
        blocks, so that a heading in them stays a heading."""
        for root in pages.values():
            for el in root.iter():
                name = tag(el)
                if name in WRAPPED or name in BLOCKS and "poem" in roles(el.get("class")):
                    self.wrap(el)
                elif el.get("id") and holds_blocks(el):
                    self.wrap(next(c for c in el if tag(c) in BLOCKS))

    def wrap(self, el):
        """Have the inline elements around el read as blocks."""
        around = el.getparent()
        while around is not None and around not in self.around_blocks:
            if tag(around) == "a" and around.get("href") or tag(around) == "table":
                break
            self.around_blocks.add(around)
            if tag(around) in WRAPPERS:
                self.wrappers.add(around)
            around = around.getparent()

    def is_block(self, el):
        return tag(el) in BLOCKS or el in self.wrappers

    def find_notes(self, pages):
        """Decide which links are note references, and which elements hold the notes."""
        by_id = {}
        for name, root in pages.items():
            for el in root.iter():
                if tag(el) == "a" and el.get("name") and not el.get("id"):
                    el.set("id", el.get("name"))  # as old pages, and those that Word saves, name a place
                if isinstance(el.tag, str) and el.get("id"):
                    by_id.setdefault((name, el.get("id")), el)
        self.by_id = by_id
        self.note_of_link = {}  # <a> element -> note element
        self.targets = set()
        self.text_lengths = {}  # element -> what lengths() found
        self.backlinks = set()
        candidates = []
        for name, root in pages.items():
            for a in root.iter():
                if tag(a) != "a" or not a.get("href") or EXTERNAL.match(a.get("href")):
                    continue
                target = self.resolve(name, a.get("href"))
                candidates.append((name, a, target, self.note_target(a, by_id.get(target))))
        self.ways_back = set()  # <a> elements in notes
        self.settle_pairs(candidates)
        self.part_same_places(candidates)
        # A link from a note back to its reference is no note itself.
        refs = set()
        for name, a, target, note in candidates:
            node = a
            while note is not None and node is not None and tag(node) not in BLOCKS:
                if node.get("id"):
                    refs.add((name, node.get("id")))
                node = node.getparent()
        for name, a, target, note in candidates:
            if a in self.ways_back:
                continue
            if target in refs:
                self.backlinks.add(target)
                continue
            if note is not None:
                self.note_of_link[a] = note
            else:
                self.targets.add(target)

    @staticmethod
    def marked_as_way_back(a):
        """True if the class or role of the link a says that it leads from a note back to the text."""
        return bool({"backlink", "doc-backlink"} & (words(a.get("role")) | words(attr(a, "type")))) or \
            any(BACK_CLASS.search(c) for c in words(a.get("class")))

    @staticmethod
    def begins_block(a):
        """True if no text stands before the link a in its paragraph, except a bracket around the link."""
        def is_text(text):
            return bool((text or "").strip(" \t\r\n\f\xa0[({" + extras.KEPT))

        while a is not None and tag(a) not in BLOCKS:
            before = a.getprevious()
            while before is not None:
                if is_text(before.tail) or isinstance(before.tag, str) and is_text("".join(before.itertext())):
                    return False
                before = before.getprevious()
            a = a.getparent()
            if a is not None and is_text(a.text):
                return False
        return True

    def is_answered(self, a, label, target):
        """True if the link a, whose text is label, leads to a link with the same text at the start of a paragraph,
        which leads back to it: the mark of a note, however it is written."""
        label = label.strip()
        if not SHORT_LABEL.match(label) or self.begins_block(a):
            return False
        back = target if tag(target) == "a" else next((el for el in target.iter() if tag(el) == "a"), None)
        if back is None or not (back.get("href") or "").count("#") or "".join(back.itertext()).strip() != label or \
                not self.begins_block(back):
            return False
        place = back.get("href").rpartition("#")[2]
        around = a
        while around is not None and tag(around) not in BLOCKS:
            if place in (around.get("id"), around.get("name")):
                return True
            around = around.getparent()
        return False

    def settle_pairs(self, candidates):
        """Two numbers that link to each other's paragraphs can both look like links to a note: a number in the text
        and the one at the start of its note. Only one of the two is: the one with text before it, else the one that
        comes first. The other one is a way back. A link that the book itself marks as a way back is no note link."""
        for k, (name, a, target, note) in enumerate(candidates):
            if note is not None and self.marked_as_way_back(a):
                candidates[k] = (name, a, target, None)
                self.ways_back.add(a)

        def around(a):
            found = []
            while a is not None and len(found) < 12:
                found.append(a)
                a = a.getparent()
            return found

        def holder(note):
            return note[0] if isinstance(note, tuple) else note
        links = [(k, a, holder(note), around(a)) for k, (name, a, target, note) in enumerate(candidates)
                 if note is not None]
        pairs = {}  # (a note, an element around a link to it) -> the first such link
        for k, a, note, parents in links:
            for el in parents:
                pairs.setdefault((note, el), (k, a))
        for k, a, note, parents in links:
            other = next((pairs[el, note] for el in parents if (el, note) in pairs), None)
            if other is None or other[0] == k:
                continue
            first, other_first = self.begins_block(a), self.begins_block(other[1])
            if first and not other_first or first == other_first and other[0] < k:
                candidates[k] = (*candidates[k][:3], None)
                self.ways_back.add(a)

    def part_same_places(self, candidates):
        """Some books put together from parts start their notes again in each part and use the same places for them,
        so that every "9" leads to the first note 9. If there are as many notes 9 leading back to one place as there
        are marks leading to one note, they belong together in the order in which they stand."""
        marks, notes = {}, {}  # (a note, label) -> candidates; (a place, label) -> links that begin a note
        for k, (name, a, target, note) in enumerate(candidates):
            label = "".join(a.itertext()).strip(" \n[](){}.")
            if not label.isdigit():
                continue
            if note is not None and not isinstance(note, tuple) and not self.begins_block(a):
                marks.setdefault((note, label), []).append(k)
            elif self.begins_block(a):
                notes.setdefault((target, label), []).append((k, a))
        places = {(self.block_of(a), label): found for (_, label), found in notes.items() for _, a in found}
        for (note, label), those in marks.items():
            answers = places.get((note, label), ())
            if len(those) < 2 or len(answers) != len(those):
                continue
            for k, (_, back) in zip(those, answers):
                name, a, target, _ = candidates[k]
                own = self.note_target(a, back)
                candidates[k] = (name, a, target, note if own is None else own)
            self.ways_back.update(back for _, back in answers)

    @staticmethod
    def block_of(el):
        while el is not None and tag(el) not in BLOCKS:
            el = el.getparent()
        return el

    def lengths(self, el):
        """(characters of el's text, the same with its spaces joined), counted once for each element: a page can
        have thousands of links into one long paragraph."""
        if el not in self.text_lengths:
            text = "".join(el.itertext())
            self.text_lengths[el] = (len(text), len(" ".join(text.split())))
        return self.text_lengths[el]

    def note_target(self, a, target):
        """The element holding the note that the link a points to, or None if a is no note link."""
        if target is None or a.get(FIGURE):
            return None
        flags = words(attr(a, "type")) | words(a.get("role")) | words(a.get("class"))
        label = "".join(a.itertext())
        explicit = bool(flags & {"noteref", "doc-noteref", "footnote-ref", "noteref"}) or \
            any(NOTE_CLASS.search(c) for c in flags)
        if holds_blocks(target):
            return target if explicit or self.is_whole_note(a, label, target) else None
        block = target
        while block is not None and tag(block) not in BLOCKS:
            block = block.getparent()
        if block is None or tag(block) in HEADINGS or tag(block) == "body":
            return None
        holder = block
        node = block
        while node is not None:
            if is_note_block(node):
                holder = node
                explicit = True
                break
            node = node.getparent()
        if not explicit:
            if not NOTE_LABEL.match(label) and not self.is_roman_mark(a, label) and \
                    not self.is_answered(a, label, target) or self.lengths(holder)[0] < 2:
                return None
            if self.begins_block(a) and any(tag(el) in HEADINGS for el in holder.iter()):
                return None  # a number that begins a line of a table of contents and leads to a chapter
            if PLACE_ID.match(target.get("id") or "") or target is not block and not self.begins_block(target) or \
                    CAPTION.match("".join(holder.itertext())[:100]) or \
                    any(PICTURE_CLASS.match(c) for c in words(holder.get("class"))):
                return None  # such as the number of a page in a table of contents or an index
            cell = a.getparent()
            while cell is not None and tag(cell) not in BLOCKS and tag(cell) not in ("td", "th"):
                cell = cell.getparent()
            if cell is not None and tag(cell) in ("td", "th") and "".join(cell.itertext()).strip() == label.strip():
                return None  # a cell with nothing but the number
            if tag(holder) in ("section", "body", "article", "main"):
                return None
        if tag(holder) in ("section", "body") and not is_note_block(holder):
            return None
        alone = bool(BACK_LABEL.match("".join(holder.itertext())[:20]))
        if tag(holder) == "p" and (tag(target) != "p" or alone) and not is_note_block(holder):
            # A note label in its own paragraph, followed by the note's text: take both.
            following = holder.getnext()
            if following is not None and self.lengths(holder)[1] <= 6 and \
                    (tag(following) == "p" or tag(following) == "blockquote" and alone) and \
                    following.get("id") is None:
                holder = (holder, following)
        return holder

    @staticmethod
    def is_roman_mark(a, label):
        """True if the label of the link a is a Roman number written as the mark of a note: in brackets or raised. A
        bare one can as well lead to a chapter."""
        return bool(ROMAN_LABEL.match(label)) and (
            label.strip()[0] in "[({" or tag(a.getparent()) == "sup" or any(tag(el) == "sup" for el in a.iter()))

    def is_whole_note(self, a, label, target):
        """True if the inline element target, which has paragraphs in it, is the note for the link a with the text
        label, and not a chapter or a part of one."""
        if not NOTE_LABEL.match(label) or PLACE_ID.match(target.get("id") or ""):
            return False
        label = label.strip()
        if label[0] in "[({*†‡" and not self.begins_block(a):
            return True
        # A bare number, or one that begins a line, can lead to a chapter: only a numbered part among others will do.
        return first_text(target).strip("[](){}.") == label.strip("[](){}.") and \
            a.getroottree().getroot() is not target.getroottree().getroot() and \
            sum(1 for c in target.getparent() if c.get("id") and holds_blocks(c)) > 1

    def note_number(self, note):
        if note not in self.note_numbers:
            self.note_numbers[note] = len(self.notes) + 1
            self.notes.append((self.note_numbers[note], note))
            mark = extras.typed_mark(note.get(NOTE_MARK) or "") if not isinstance(note, tuple) else ""
            self.unnumbered += bool(mark)
            self.note_labels.append(mark or str(len(self.notes) - self.unnumbered))
            for el in (note if isinstance(note, tuple) else (note,)):
                self.consumed.add(el)
        return self.note_numbers[note]

    def is_backlink(self, a, page):
        if a in self.ways_back or "backlink" in words(a.get("role")) | words(attr(a, "type")) or "footnote-back" in words(a.get("class")):
            return True
        if not a.get("href") or EXTERNAL.match(a.get("href")):
            return False
        return self.resolve(page, a.get("href")) in self.backlinks

    # ---------- inline content ----------
    def inline(self, el, out, page, fmt=frozenset(), skip_text=False):
        """Write the content of el (not its tail) into out."""
        if not skip_text:
            out.text(self.clean(el.text), fmt)
        for child in el:
            self.inline_child(child, out, page, fmt)
            out.text(self.clean(child.tail), fmt)

    def clean(self, text):
        if self.code_spaces and text:
            return extras.clean_code(text)
        return WHITESPACE.sub(" ", text) if text else ""

    def inline_child(self, el, out, page, fmt):
        name = tag(el)
        if not name or name in SKIPPED:
            return
        cell = out.cell
        if el.get("id") and (page, el.get("id")) in self.targets:
            out.anchors.append(self.fb2_id((page, el.get("id"))))
        if el.get(fb2_math.FORMULA) and extras.holds("math"):
            made = from_text(el.get(fb2_math.FORMULA))
            if made is not None and out.in_formula is None:
                out.open_formula(etree.tostring(made, encoding="unicode"))
                self.inline(el, out, page, fmt)
                out.close_formula()
                return
        if el.get(MARK) == "label" and extras.lists_wanted() or el.get(MARK) and extras.wanted():
            # what the readers of ODT and RTF files put into their pages
            if el.get(MARK).startswith(PRINTED):
                out.printed(el.get(MARK).removeprefix(PRINTED))
                return
            m = re.match(r"^comment (\d{1,6}) (start|end|here)$", el.get(MARK))
            if m:
                out.comment(m.group(1), m.group(2).removeprefix("here"))
                return
            if el.get(MARK) == "label":
                out.label(el.text or "", out.item)
                return
            if el.get(MARK) == "tab":
                out.tab(fmt)
                return
            if el.get(MARK) == "page":
                out.new_page()
                return
        if name == "a":
            if el in self.note_of_link:
                words_before = NOTE_WORDS.match("".join(el.itertext()))
                if words_before:  # the link is on words of the text, not only on a mark
                    out.text(self.clean(words_before.group(1)), fmt)
                number = self.note_number(self.note_of_link[el])
                out.note(number, self.note_labels[number - 1])
                return
            if self.is_backlink(el, page):
                return
            if self.in_note and is_label("".join(el.itertext())) and not EXTERNAL.match(el.get("href") or ""):
                return  # the note's own number, linking back to the text
            href = el.get("href") or ""
            if href and EXTERNAL.match(href):
                out.open_link(href)
                self.inline(el, out, page, fmt)
                out.close_link()
                return
            if href:
                target = self.resolve(page, href)
                if target[0] in self.spine:
                    out.open_link("#" + self.fb2_id(target))
                    self.inline(el, out, page, fmt)
                    out.close_link()
                    return
            self.inline(el, out, page, fmt)
            return
        if name == "br":
            out.line_break()
            return
        if name in ("img", "image"):
            picture = self.image_name(el, page)
            size = self.picture_size(el)
            bid = self.picture(picture, size) if picture else None
            if bid:
                alt = el.get("alt") or ""
                if picture in self.drawings:
                    done = self.drawings[picture]
                    alt = alt.strip() or done.text
                    if extras.wanted():
                        size = done.size(*size)
                elif picture in self.pixels and (extras.sizes() or el.get(BESIDE)):
                    size = drawing.shown_size(*(side * 0.75 for side in self.pixels[picture]), *size, True)
                down = self.style(el, "vertical-align") if extras.wanted() else ""
                down = size[1] / 2 - 3 if down == "middle" and size[1] > 14 else -(extras.points(down) or 0) if down[-1:] != "%" else 0
                shown = extras.Picture(bid, alt, *size, el.get(BESIDE), down)
                if extras.wanted() and extras.FREE_FORM.match(el.get(extras.FREE) or ""):
                    shown.details[extras.FREE] = el.get(extras.FREE)
                out.image(shown)
            elif picture and out.has_text() and len(el.get("alt") or "") <= MAX_FORMULA:
                out.text(self.clean(el.get("alt")), fmt)  # such as a formula drawn as SVG in the middle of a sentence
            return
        if name == "svg":
            for img in el.iter():
                if tag(img) == "image":
                    self.inline_child(img, out, page, fmt)
            return
        if name == "ruby":
            for parts, reading in words_with_readings(el):
                def write(fmt, parts=parts):
                    for part in parts:
                        if isinstance(part, str):
                            out.text(self.clean(part), fmt)
                        else:
                            self.inline_child(part, out, page, fmt)
                out.ruby("".join(part if isinstance(part, str) else "".join(part.itertext()) or "\ufffc" for part in parts),
                         write, reading, fmt)
            return
        if name == "pre":
            self.pre_lines(el, out, fmt)
            return
        new = self.styled(el, fmt)
        if name in ("s", "strike", "del") or "line-through" in self.style(el, "text-decoration"):
            new.add("strikethrough")
        if name == "sup" or self.style(el, "vertical-align") == "super":
            new.add("sup")
        if name == "sub" or self.style(el, "vertical-align") == "sub":
            new.add("sub")
        if name in ("code", "tt", "kbd", "samp"):
            new.add("code")
            space = self.style(el, "white-space") or self.tag_css.get(name, {}).get("white-space", "")
            if not self.code_spaces and space in ("pre", "pre-wrap", "break-spaces"):
                self.code_spaces = True
                try:
                    return self.inline_child(el, out, page, fmt)
                finally:
                    self.code_spaces = False
        if extras.wanted():
            if cell and name == "table" and self.nested < extras.MAX_NESTED:
                self.nested += 1
                table = self.table(el, page)
                self.nested -= 1
                if table is not None:
                    if out.has_text():
                        out.text(" ")
                    out.nested_table(table)
                return
            if cell and name in ("ul", "ol"):
                self.cell_list(el, out, page, frozenset(new))
                return
            if out.link is None and not out.heading:
                look = self.text_look(el, new)
                new = {f for f in new if not isinstance(f, tuple)} | ({look} if look else set())
        if cell and name in BLOCKS and extras.wanted():
            if not any(tag(c) in BLOCKS for c in el):
                out.look = self.par_look(el, page)
                item = extras.list_item(el.get(ITEM))
                if out.begun() or out.first_seen:
                    out.cell_paragraph(item)
                else:
                    out.first_in_cell(item)
                    out.first_seen = el.get(extras.STYLE) is not None  # it stays, even if it is empty
            self.inline(el, out, page, frozenset(new))
            return
        if name in BLOCKS and name not in ("span",):
            if out.has_text():
                out.line_break()
        self.inline(el, out, page, frozenset(new))
        if name in BLOCKS and name in ("p", "div", "li"):
            out.line_break()

    # ---------- looks (see book_extras) ----------
    def text_look(self, el, fmt):
        """The look of the text in el, inside text with the formats fmt, as an entry for Inline.text, or None."""
        found = extras.looks(next((f[1] for f in fmt if isinstance(f, tuple)), ""))
        name = tag(el)
        if name in ("u", "ins") or "underline" in self.style(el, "text-decoration"):
            found["text-decoration"] = "underline"
        if name == "span" and el.get(extras.STYLE):
            found.update({key: value for key, value in extras.looks(el.get(extras.STYLE)).items() if key in OF_LETTERS})
        if extras.look_wanted():
            back = extras.color(self.style(el, "background-color") or self.style(el, "background")
                                or ("#ffff00" if name == "mark" else ""))
            fore = extras.color(self.style(el, "color") or el.get("color") or "")
            font = extras.family(self.font_name(el))
            size = self.font_size(el, extras.length(found, "font-size") or self.base_size)
            for prop, value, usual in (
                    ("background-color", back, "#ffffff"), ("color", fore, "#000000"), ("font-family", font, self.base_font),
                    ("font-size", extras.pt(size) if size and 2 <= size <= 200 else None, extras.pt(self.base_size))):
                if value == usual and not (prop == "color" and "background-color" in found):  # there a word processor would choose the colour
                    found.pop(prop, None)
                elif value:
                    found[prop] = value
            if "small-caps" in self.style(el, "font-variant"):
                found["font-variant"] = "small-caps"
        text = extras.css(found)
        return ("look", text) if text else None

    def font_size(self, el, around):
        """The size of the text in el in points, if el sets one; around is the size of the text around it."""
        value = self.style(el, "font-size")
        if not value and tag(el) == "font" and el.get("size") in FONT_SIZES:
            return FONT_SIZES[el.get("size")]
        if value in extras.SIZE_WORDS:
            return extras.SIZE_WORDS[value]
        if value in ("smaller", "larger"):
            return around * (1.2 if value == "larger" else 1 / 1.2)
        return extras.points(value, around)

    def font_name(self, el):
        value = style_value(el, "font-family", lower=False) or el.get("face") or ""
        for cls in (el.get("class") or "").split() if not value else ():
            value = self.css.get(cls, {}).get("font-family", value)
        return value

    def read_base(self):
        """Find the font and size that the book gives to all of its text."""
        if not extras.look_wanted():
            return
        body = next((el for root in self.pages.values() for el in root.iter() if tag(el) == "body"), None)
        rules = {**self.tag_css.get("html", {}), **self.tag_css.get("body", {}), **self.tag_css.get("p", {})}
        name = (self.font_name(body) if body is not None else "") or rules.get("font-family", "")
        self.base_font = extras.family(name)
        size = (self.style(body, "font-size") if body is not None else "") or rules.get("font-size", "")
        if re.search(r"pt|px|cm|mm|in$", size) and 6 <= (extras.points(size) or 0) <= 72:
            self.base_size, self.found_size = extras.points(size), True

    def styled(self, el, fmt):
        """fmt with the bold and italic letters that el turns on or off for the text in it."""
        cls = words(el.get("class"))
        name = tag(el)
        weight, slant = self.style(el, "font-weight"), self.style(el, "font-style")
        if name in TERMS:
            slant = slant or self.tag_css.get(name, {}).get("font-style", "italic")
        fmt = set(fmt)
        if name in ("b", "strong") or weight in BOLD or cls & {"bold", "strong"}:
            fmt.add("strong")
        elif weight in ("normal", "400"):
            fmt.discard("strong")
        if name in ("i", "em") or slant in ("italic", "oblique") \
                or cls & {"italic", "emphasis", "italics"}:
            fmt.add("emphasis")
        elif slant == "normal":
            fmt.discard("emphasis")
        return fmt

    def block_style(self, el):
        """The bold and italic letters that el and what is around it on the page give all of its text. Those of a
        quote, a subtitle and the like are left out: these have a look of their own in every format."""
        if el in self.block_styles:
            return self.block_styles[el]
        chain = []
        node = el
        while node is not None and tag(node) not in ("body", "html", "") and node not in self.block_styles:
            chain.append(node)
            node = node.getparent()
        fmt = self.block_styles.get(node, frozenset())
        for node in reversed(chain):
            cls = words(node.get("class"))
            if not (roles(node.get("class")) or cls & OWN_LOOK or tag(node) in HEADINGS or tag(node) == "th"):
                fmt = frozenset(self.styled(node, fmt))
            self.block_styles[node] = fmt
        return fmt

    def block_format(self, el):
        """The formats that the paragraph el and the blocks around it give all of its text."""
        style = self.block_style(el)
        if not extras.wanted():
            return style
        chain = [el]
        if extras.look_wanted():
            while chain[-1].getparent() is not None and tag(chain[-1].getparent()) not in ("html", ""):
                chain.append(chain[-1].getparent())
        fmt = set()
        for block in reversed(chain):
            look = self.text_look(block, fmt)
            fmt = {look} if look else set()
        return style | fmt

    def par_look(self, el, page):
        """The look of the paragraph el: its alignment, and how far it is set in."""
        if el.get(extras.STYLE) is not None:  # from the file of a word processor
            return extras.framed(extras.css(extras.looks(el.get(extras.STYLE))), extras.frame_sides(el.get(FRAME)))
        align = self.alignment(el) or self.outer_alignment(el)
        left = self.indent(el)
        if tag(el) in ("p", "div") and not left:  # a block around several paragraphs may set them in
            around = el.getparent()
            if around is not None and tag(around) in ("div", "section") and self.indent(around):
                body = next((a for a in around.iterancestors() if tag(a) == "body"), None)
                # A block that holds most of the page is the page itself, whose margin says nothing.
                if body is not None and self.lengths(around)[0] < 0.5 * self.lengths(body)[0]:
                    left = self.indent(around)
        first = extras.points(self.style(el, "text-indent")) if self.document else 0
        return extras.framed(extras.par_look(align, left, first), extras.frame_sides(el.get(FRAME)))

    def outer_alignment(self, el):
        """The alignment that the blocks around el give it."""
        for around in el.iterancestors():
            align = (around.get("align") or self.style(around, "text-align") or
                     ("center" if tag(around) == "center" else "")).lower()
            if align or tag(around) == "body":
                return align
        return ""

    def indent(self, el):
        value = self.style(el, "margin-left") or self.margin(self.style(el, "margin"))
        return extras.points(value) or 0 if not value.endswith("%") else 0

    @staticmethod
    def margin(value):
        """The left margin in the short form of all four, such as "0 0 0 2em"."""
        sides = value.split()
        return (sides + sides[:1] * 4)[0] if len(sides) == 1 else sides[1] if len(sides) in (2, 3) else \
            sides[3] if len(sides) == 4 else ""

    def picture_size(self, el):
        """(width, height) in points that a page shows the picture el with; 0 for what it does not say."""
        if not extras.wanted():
            return 0, 0
        found = []
        for side in ("width", "height"):
            value = self.style(el, side) or el.get(side) or ""
            value += "px" if is_number(value) else ""  # an attribute counts in pixels
            if value.endswith("%"):
                found.append(self.part_of_width(el, value) if side == "width" else 0)
            else:
                found.append(extras.points(value) or 0)
        return found

    def stand_beside(self, body):
        """Mark the pictures that the text of the page flows round. One at the side of a paragraph that it stands in gets
        a place of its own before it."""
        for img in [el for el in body.iter() if tag(el) == "img" and not el.get(BESIDE)]:
            node, side = img, None
            while True:
                side = side or {"left": "left", "right": "right"}.get(self.style(node, "float") or (node.get("align") or "").strip().lower()
                                                                      if node is img or tag(node) != "p" else self.style(node, "float"))
                around = node.getparent()
                if around is None or around is body or len(around) != 1 or (around.text or "").strip() or (node.tail or "").strip() \
                        or tag(around) not in PLAIN_FRAMES or around.get("id"):
                    break
                node = around
            height = self.picture_size(img)[1]
            if not side or 0 < height < SMALL_PICTURE or node is body:
                continue
            around = node.getparent()  # the last one, whatever it is: the picture is not alone in it
            if any(tag(el) in KEEPS_PICTURES for el in node.iterancestors()):
                continue
            img.set(BESIDE, side)
            if tag(node) not in ("img", "a", "span", "picture"):  # a block already
                continue
            line = next((el for el in node.iterancestors() if tag(el) == "p"), None)
            own = etree.Element(img.tag[:-3] + "p")
            if line is None:
                own.tail, node.tail = node.tail, None
                node.addprevious(own)
            else:
                before = node.getprevious()
                if before is not None:
                    before.tail = (before.tail or "") + (node.tail or "")
                else:
                    around.text = (around.text or "") + (node.tail or "")
                node.tail = None
                line.addprevious(own)
            own.append(node)

    def part_of_width(self, el, value):
        """A width in % in points, for a page of the usual width; 0 if it says nothing: in a table, a column is as wide
        as what is in it."""
        part = 1
        while el is not None and tag(el) not in ("body", "html"):
            if tag(el) in ("td", "th"):
                return 0
            m = re.fullmatch(r"(\d{1,3}(?:\.\d+)?)%", value.strip())
            part *= min(float(m[1]), 100) / 100 if m else 1
            el = el.getparent()
            value = self.style(el, "width") or el.get("width") or "" if el is not None else ""
        return extras.USUAL_ROOM * part if part > 0.02 else 0

    def cell_list(self, el, out, page, fmt, level=0):
        """Write a list inside a table cell."""
        self.lists += 1
        name, number = f"c{self.lists}", 1
        for li in el:
            if tag(li) != "li" or li in self.consumed:
                continue
            label = "•" if tag(el) == "ul" else self.list_label(number, el.get("type") or "")
            item = extras.from_label(label, level, name, {"i": "roman", "a": "alpha"}.get((el.get("type") or "").lower()))
            number += 1
            out.look = ""
            if out.begun():
                out.cell_paragraph(item)
            else:
                out.first_in_cell(item)
            out.label(label + " ")
            if li.text:
                out.text(self.clean(li.text), fmt)
            for child in li:
                if tag(child) in ("ul", "ol") and level < extras.MAX_LEVEL:
                    self.cell_list(child, out, page, fmt, level + 1)
                elif tag(child) in BLOCKS and tag(child) != "table":
                    self.inline(child, out, page, fmt)
                else:
                    self.inline_child(child, out, page, fmt)
                out.text(self.clean(child.tail), fmt)

    def pre_lines(self, el, out, fmt):
        text = el if isinstance(el, str) else "".join(el.itertext()).strip("\n")
        for i, line in enumerate(text.split("\n")):
            if i:
                out.line_break()
            out.text(line.replace("\t", "    "), set(fmt) | {"code"})

    def new_inline(self, target=None):
        out = Inline(self, target)
        if self.pending_anchors and target is None:
            out.anchors.extend(self.pending_anchors)
            self.pending_anchors = []
        return out

    def finish(self, out):
        for line in out.line_els:
            rstrip_line(line)
        self.share_anchors(out.anchors)
        return out

    def share_anchors(self, anchors):
        """An element has room for one name only: links to the other names of its place will lead to that one."""
        for other in anchors[1:]:
            if other != anchors[0]:
                self.other_names[other] = anchors[0]

    def join_anchors(self, root):
        """Have the links to anchors that share a place all lead to the one that is written there."""
        for a in root.iter(fb("a")) if self.other_names else ():
            name = a.get(HREF, "")[1:]
            for _ in range(20):
                if name not in self.other_names or not a.get(HREF).startswith("#"):
                    break
                name = self.other_names[name]
                a.set(HREF, "#" + name)

    def only_pictures(self, out, known=False):
        """The item for a paragraph without text; its anchors go with the picture, or else on to the next paragraph. known: the
        file of a word processor says where the paragraph stands."""
        if out.images:
            self.share_anchors(out.anchors)
            return [("image", extras.place_pictures(out.images, out.look if known else None, out.line_els), out.anchors[:1])]
        self.pending_anchors += out.anchors
        return []

    # ---------- blocks ----------
    def blocks(self, el, page, ctx=None):
        """Block items of the content of el: ("heading", level, Inline), ("p"/"cite", Inline,
        alignment), ("table", element), ("image", ids, anchors), ("empty",) or ("empty", line) for a line across the page."""
        ctx = ctx or {}
        name_of_el = tag(el)
        items = []
        run = None  # loose text and inline elements between blocks

        def flush():
            nonlocal run
            if run is not None:
                if extras.wanted():
                    align = (el.get("align") or self.style(el, "text-align")).lower() or \
                        ("center" if name_of_el == "center" else self.outer_alignment(el))
                    run.look = extras.par_look(align)
                items.extend(self.paragraph_item(run, ctx, ""))
                run = None

        fmt = self.block_style(el)
        if (el.text or "").strip():
            run = self.new_inline()
            run.text(self.clean(el.text), fmt)
        verses = self.verse_runs(el, bool(ctx.get("cite")))
        for child in el:
            name = tag(child)
            if child in self.consumed:
                pass
            elif child in verses:  # the first of lines of verse that are not inside a poem
                flush()
                poem = self.poem(verses[child], page)
                if poem is not None:
                    items.append(("poem", poem, bool(ctx.get("cite"))))
                self.consumed.update(verses[child])
            elif self.is_block(child) or name in ("img", "svg") and self.standalone(child):
                flush()
                items += self.block(child, page, ctx)
            elif name and name not in SKIPPED:
                if run is None:
                    run = self.new_inline()
                self.inline_child(child, run, page, fmt)
            if (child.tail or "").strip():
                if run is None:
                    run = self.new_inline()
                run.text(self.clean(child.tail), fmt)
        flush()
        return items

    def verse_runs(self, el, quoted=False):
        """Lines of verse that a page gives one by one, each a paragraph marked as a line of verse
        (class "v" and the like), not inside a block marked as a poem: {first line: [lines]}. Lines
        come together as one poem; an empty paragraph or one marked as a stanza between them starts a
        new stanza. Blocks marked as stanzas that hold nothing but such lines come together in the same way; in a
        quote only these do."""
        def is_line(block):
            return tag(block) in ("p", "div") and ("v" in roles(block.get("class")) or "verse" in words(
                block.get("class")) and not any(self.is_block(c) or tag(c) == "br" for c in block))

        def is_stanza(block):
            parts = [c for c in block if isinstance(c.tag, str)]
            return tag(block) in ("div", "section") and "stanza" in roles(block.get("class")) and \
                any(is_line(c) for c in parts) and not (block.text or "").strip() and \
                all((is_line(c) or not "".join(c.itertext()).strip()) and not (c.tail or "").strip() for c in parts)

        runs, current, stanzas = {}, None, set()
        for child in el:
            if not isinstance(child.tag, str):
                continue
            stanza = is_stanza(child)
            if stanza or not quoted and is_line(child):
                if stanza:
                    stanzas.add(child)
                if current is None:
                    current = [child]
                    runs[child] = current
                else:
                    current.append(child)
            elif tag(child) in ("p", "div", "br") and current is not None and not "".join(child.itertext()).strip():
                current.append(child)  # an empty line between stanzas
            else:
                current = None
            if (child.tail or "").strip():
                current = None
        return {first: lines for first, lines in runs.items()
                if any(line in stanzas for line in lines) or sum(1 for line in lines if is_line(line)) >= 2}

    def standalone(self, el):
        parent = el.getparent()
        return parent is not None and tag(parent) in ("body", "div", "section", "figure", "article", "main")

    def only_notes(self, el):
        """True if el holds notes and nothing else but headings and rules: no other text and no picture."""
        consumed = self.consumed
        if not any(e in consumed for e in el.iter()):
            return False

        def rest(node):
            if node in consumed or tag(node) in HEADINGS or tag(node) in SKIPPED or \
                    tag(node) in ("p", "div") and node.getparent() is el and \
                    "".join(node.itertext()).strip().lower().strip(":") in NOTE_TITLES:
                return ""
            if tag(node) in ("img", "image") and tag(node.getparent()) != "a":
                return "picture"
            text = node.text or "" if tag(node) != "a" or not self.is_backlink(node, "") else ""
            return text + "".join(rest(c) + (c.tail or "") for c in node if isinstance(c.tag, str))
        return not rest(el).strip()

    def alignment(self, el):
        align = (el.get("align") or self.style(el, "text-align")).lower()
        cls = words(el.get("class")) | roles(el.get("class"))
        if align in ("left", "right") and fb2_bidi.RTL.search(next(filter(str.strip, el.itertext()), "")):
            align = "right" if align == "left" else ""  # its lines start at the right
        if align in ("right", "end") or cls & {"right", "text-author", "author", "signature", "align-right", "sign"}:
            return "right"
        return align

    def block(self, el, page, ctx):
        name = tag(el)
        if el in self.chapters:
            return self.chapter(el, page)
        if el.get("id") and (page, el.get("id")) in self.targets:
            self.pending_anchors.append(self.fb2_id((page, el.get("id"))))
        if el in self.wrappers:
            return self.blocks(el, page, ctx)
        cls = words(el.get("class")) | words(attr(el, "type")) | roles(el.get("class"))
        if words(attr(el, "type")) & DAISY_POEMS:
            cls.add("poem")  # epub:type="z3998:poem" and the like, as Standard Ebooks and others mark poems
        if name in ("nav",) and ({"toc", "landmarks", "page-list"} & words(attr(el, "type"))):
            return []
        if name in HEADINGS:
            out = self.new_inline()
            out.heading = True
            out.look = "" if not extras.wanted() else self.par_look(el, page) if el.get(extras.STYLE) is not None else \
                extras.framed("", extras.frame_sides(el.get(FRAME)))
            self.inline(el, out, page)
            self.finish(out)
            if not out.has_text():
                return self.only_pictures(out, el.get(extras.STYLE) is not None)
            before, after = out.page_marks()
            if ctx.get("cite"):
                return [*before, ("cite", out, ""), *after]
            if el.get(extras.OWN_TITLE):
                self.own_title = out
            elif self.true_levels:
                out.level = HEADINGS[name]
            return [*before, ("heading", HEADINGS[name], out), *after]
        if name == "hr" and (el.get(MARK) or "").startswith("part ") and extras.wanted():
            mark = el.get(MARK)[5:]
            return [("part", mark)] if extras.PART_MARK.match(mark) else []
        if name == "hr":
            if el.get(MARK) == "space" and extras.wanted():
                self.office = True
                return [("empty", False, self.par_look(el, page))]
            line = (el.get(MARK) or "").removeprefix("rule ") if is_line(el.get(MARK)) and extras.wanted() else None
            return [("empty", line if line is None or extras.EDGE.match(line) else "1")]
        if name in ("img", "svg"):
            out = self.new_inline()
            self.inline_child(el, out, page, frozenset())
            return self.only_pictures(out)
        if name == "table" and self.holds_chapters(el):
            items = []
            for cell in el.iter():
                if tag(cell) in ("td", "th", "caption") and self.owner_table(cell) is el:
                    items += self.blocks(cell, page, ctx)
            return items
        if name == "table":
            above = [item for c in el if tag(c) == "caption" for item in self.block(c, page, ctx)]
            waiting, self.pending_anchors = self.pending_anchors, []
            table = self.table(el, page)
            waiting += self.pending_anchors  # links to a place in a cell lead to the table
            self.pending_anchors = []
            if waiting and table is not None:
                table.set("id", waiting[0])
                self.share_anchors(waiting)
            else:
                self.pending_anchors = waiting
            return [item for item in above if item[0] != "empty"] + [("table", table)]
        if name == "pre":
            items = []
            text = "".join(el.itertext()).strip("\n")
            for n, piece in enumerate(re.split(r"\n((?:[ \t]*\n)+)", text)):
                if n % 2:  # empty lines, which belong to the text as much as the others
                    apart = bool(ctx.get("level")) and extras.lists_wanted()  # an empty paragraph would end the list
                    if not apart:
                        items.append(("empty",))
                    continue
                out = self.new_inline()
                self.pre_lines(piece, out, frozenset())
                if n and apart:
                    out.line_els[0].set(extras.STYLE, "1")  # room above it (see Inline.lines)
                self.share_anchors(out.anchors)
                items.append(("cite" if ctx.get("cite") else "p", out, ""))
            return items
        if name in ("ul", "ol"):
            return self.list_items(el, page, ctx)
        if name in ("section", "article") and (cls & {"poem", "verse", "poetry"} or ctx.get("poem")):
            heads = [c for c in el if tag(c) in HEADINGS or tag(c) == "hgroup"]
            if heads:
                # A poem that is a chapter of its own: its heading stays a chapter title (and so in the
                # table of contents), the poem is the chapter's text. Its parts with headings of their
                # own (I, II, III) are chapters in the same way.
                items = []
                for child in heads:
                    items += self.block(child, page, ctx)
                if any(tag(c) in ("section", "article") for c in el):
                    for child in el:
                        if child not in heads:
                            items += self.block(child, page, {**ctx, "poem": True})
                    return items
                poem = self.poem(el, page, skip=heads)
                if poem is not None:
                    return items + [("poem", poem)]
        if cls & {"poem", "verse", "poetry"} and name in ("div", "section", "blockquote", "aside", "article"):
            poem = self.poem(el, page)
            if poem is not None:
                return [("poem", poem, bool(ctx.get("cite")))]  # a poem in a quote stays in the quote
        if name in ("blockquote",) or cls & {"epigraph", "cite", "quote", "blockquote", "poem", "stanza", "verse"}:
            if name in ("p",) and not any(self.is_block(c) for c in el):
                out = self.new_inline()
                self.inline(el, out, page, self.block_format(el))
                return self.paragraph_item(out, {**ctx, "cite": True}, self.alignment(el))
            return self.blocks(el, page, {**ctx, "cite": True})
        if name in ("section", "article", "main", "body", "div", "aside", "header", "footer", "nav", "figure",
                    "li", "dd", "dt", "center", "address", "details", "summary", "hgroup", "fieldset", "form",
                    "dl", "figcaption", "caption", "p") and any(self.is_block(c) or tag(c) == "svg" for c in el):
            if self.only_notes(el):
                return []
            return self.blocks(el, page, ctx)
        out = self.new_inline()
        if el.get(ITEM) and extras.lists_wanted():
            out.item = extras.list_item(el.get(ITEM))
        self.inline(el, out, page, self.block_format(el))
        if extras.wanted():
            out.look = self.par_look(el, page) if out.item is None or el.get(extras.STYLE) is not None else \
                extras.framed("", extras.frame_sides(el.get(FRAME)))
        if cls & {"subtitle", "subheading", "subhead"} or re.fullmatch(r"\s*(\*\s*){3}|\s*⁂\s*", out.plain()) or (
                (cls & {"centered", "center"} or (self.style(el, "text-align") or "").strip() == "center")
                and re.fullmatch(r"[*\s⁂•~-]+", out.plain() or "x")):
            ctx = {**ctx, "subtitle": True}
        before, after = out.page_marks()
        return [*before, *self.paragraph_item(out, ctx, self.alignment(el), el.get(extras.STYLE) is not None), *after]

    def poem(self, el, page, skip=()):
        """An FB2 <poem> from a block marked as a poem, or None if it has no lines. The children in skip, if
        given, are left out."""
        title, stanzas, authors, date = [], [], [], None
        loose = None
        blocks = {c for c in el if tag(c) and self.is_block(c)}
        single = isinstance(el, list)  # lines that a page gives one by one: what stands between them is not theirs
        # Lines that stand in the block itself, each ended by <br/> or by a block. Without either, every inline
        # element is a line of its own.
        own_lines = not single and (bool((el.text or "").strip()) or any(
            (c.tail or "").strip() or tag(c) == "br" for c in el))
        run = None

        def write():
            """End the lines that stand in the block itself; an empty one begins a new stanza."""
            nonlocal run, loose
            if run is None:
                return
            self.finish(run)
            if len(run.line_els) > 1 or has_content(run.line_els[0]):
                loose = None
            if not run.lines(verse=True):
                self.pending_anchors = run.anchors + self.pending_anchors
            stanza = None
            for line in list(run.line_els):
                if not has_content(line):
                    stanza = None
                    continue
                if stanza is None:
                    stanza = etree.Element(fb("stanza"))
                    stanzas.append(stanza)
                line.tag = fb("v")
                stanza.append(line)
            run = None

        def lines_of(node):
            out = self.new_inline()
            if self.is_block(node):
                self.inline(node, out, page)
            else:
                self.inline_child(node, out, page, frozenset())  # with its own italics and the like
            self.finish(out)
            return out.lines(verse=True)

        def add_lines(stanza, node):
            for line in lines_of(node):
                line.tag = fb("v")
                stanza.append(line)

        at_end = set()  # what stands on the right after the last line: the author
        for child in reversed(el):
            if not single and (child.tail or "").strip() or "".join(child.itertext()).strip() and self.alignment(child) != "right":
                break
            at_end.add(child)
        if own_lines:
            run = self.new_inline()
            run.text(self.clean(el.text))
        before = None
        for child in el:
            amid = own_lines and ((child.tail or "").strip() or before is not None and (before.tail or "").strip()
                                  or before is None and (el.text or "").strip())  # words of a line, not a line
            if own_lines and before is not None and (before.tail or "").strip():
                run = run or self.new_inline()
                run.text(self.clean(before.tail))
            before = child
            name = tag(child)
            cls = words(child.get("class")) | roles(child.get("class"))
            if not name or name in SKIPPED or child in skip:
                continue
            marked = cls & {"poem-title", "title", "text-author", "author", "signature", "date"} or \
                any("title" in c for c in cls)
            if own_lines and child not in blocks and (amid or not marked):
                run = run or self.new_inline()
                self.inline_child(child, run, page, frozenset())
                continue
            write()
            if name in HEADINGS or cls & {"poem-title", "title"} or any("title" in c for c in cls):
                title += lines_of(child)
                loose = None
            elif cls & {"text-author", "author", "signature"} or self.alignment(child) == "right" and child in at_end:
                authors += lines_of(child)
            elif cls & {"date"}:
                date = " ".join("".join(child.itertext()).split())
            elif name in ("div", "section", "blockquote") or cls & {"stanza"}:
                stanza = etree.Element(fb("stanza"))
                if not (child.text or "").strip() and not any((sub.tail or "").strip() for sub in child):
                    for sub in child:
                        if tag(sub) and tag(sub) not in SKIPPED:
                            add_lines(stanza, sub)
                if not len(stanza):
                    add_lines(stanza, child)
                if len(stanza):
                    stanzas.append(stanza)
                loose = None
            elif any(tag(c) == "br" for c in child):
                stanza = etree.Element(fb("stanza"))
                add_lines(stanza, child)
                if len(stanza):
                    stanzas.append(stanza)
                loose = None
            elif not "".join(child.itertext()).strip():
                loose = None
            else:
                if loose is None:
                    loose = etree.Element(fb("stanza"))
                    stanzas.append(loose)
                add_lines(loose, child)
        if own_lines and before is not None and (before.tail or "").strip():
            run = run or self.new_inline()
            run.text(self.clean(before.tail))
        write()
        stanzas = [s for s in stanzas if len(s)]
        if not stanzas:
            return None
        poem = etree.Element(fb("poem"))
        if title:
            head = etree.SubElement(poem, fb("title"))
            for line in title:
                line.tag = fb("p")
                if len(line) == 1 and local(line[0].tag) == "strong" and not (line.text or "").strip() \
                        and not (line[0].tail or "").strip():
                    etree.strip_tags(line, fb("strong"))  # a title is bold by its look
                head.append(line)
        poem.extend(stanzas)
        for line in authors:
            line.tag = fb("text-author")
            poem.append(line)
        if date:
            etree.SubElement(poem, fb("date")).text = date
        return poem

    def paragraph_item(self, out, ctx, align, known=False):
        self.finish(out)
        if not out.has_text():
            return self.only_pictures(out, known) or [("empty",)]
        if ctx.get("cite") or ctx.get("subtitle"):  # these have a look of their own in every format
            out.look = extras.framed(extras.par_look("center" if align == "center" and ctx.get("cite") else ""),
                                     extras.frame(out.look))
        if ctx.get("subtitle") and not ctx.get("cite"):
            return [("subtitle", out, align)]
        return [("cite" if ctx.get("cite") else "p", out, align)]

    def list_items(self, el, page, ctx):
        items = []
        self.lists += 1
        level, name = ctx.get("level", 0), f"h{self.lists}"
        inside = {**ctx, "level": level + 1}
        number = int(el.get("start")) if is_number((el.get("start") or "").removeprefix("-")) else 1
        kind = el.get("type") or ""
        if (el.text or "").strip():
            items += self.list_text(el.text, ctx)
        for before, li in zip((None, *el), el):
            if before is not None and (before.tail or "").strip():
                items += self.list_text(before.tail, ctx)
            if tag(li) != "li":
                if tag(li) in ("ul", "ol"):
                    items += self.list_items(li, page, inside)
                elif tag(li) and tag(li) not in SKIPPED and li not in self.consumed:  # it should be in an item
                    items += self.block(li, page, inside)
                continue
            if li in self.consumed:
                continue
            if is_number(li.get("value")):
                number = int(li.get("value"))
            prefix = "• " if tag(el) == "ul" else f"{self.list_label(number, kind)} "
            item = extras.from_label(prefix, level, name, {"i": "roman", "a": "alpha"}.get(kind.lower()))
            if prefix == "• " and "".join(li.itertext()).lstrip()[:1] in BULLETS:
                prefix, item = "", None  # it brings its own
            if li.get(ITEM) and extras.lists_wanted() and extras.list_item(li.get(ITEM)):
                item = extras.list_item(li.get(ITEM))
                prefix = extras.label_text(item) + " "
            if li.get(SHOWN) is not None:  # from an ODT file
                prefix = li.get(SHOWN) + " " if li.get(SHOWN) else ""
                item = item if li.get(ITEM) else None
            number += 1
            if li.get("id") and (page, li.get("id")) in self.targets:
                self.pending_anchors.append(self.fb2_id((page, li.get("id"))))
            if any(self.is_block(c) for c in li):
                sub = self.blocks(li, page, inside)
                labelled = False
                for block in sub:
                    if block[0] not in ("p", "cite"):
                        continue
                    if not labelled:
                        first = block[1].line_els[0]
                        if item is not None and extras.lists_wanted():
                            mark = first.makeelement(extras.LABEL)
                            mark.text, mark.tail, first.text = prefix, first.text, None
                            first.insert(0, mark)
                            block[1].item = item
                        else:
                            first.text = prefix + (first.text or "")
                        labelled = True
                    elif item is not None and extras.lists_wanted() and block[1].item is None:
                        block[1].item = extras.Item("more", level)
                    if block[1].item is not None:
                        block[1].look = ""  # its place in the list says how far it is set in
                items += sub
            else:
                out = self.new_inline()
                out.label(prefix, item)
                if li.get(extras.STYLE) and extras.wanted():
                    out.look = self.par_look(li, page)
                self.inline(li, out, page, self.block_format(li))
                items += self.paragraph_item(out, ctx, "")
        if len(el) and (el[-1].tail or "").strip():
            items += self.list_text(el[-1].tail, ctx)
        return items

    def list_text(self, text, ctx):
        """Text of a list that is in none of its items, as a paragraph."""
        out = self.new_inline()
        out.text(self.clean(text))
        return self.paragraph_item(out, ctx, "")

    @staticmethod
    def list_label(number, kind):
        if kind in ("a", "A") and 1 <= number <= 26:
            label = chr(ord("a") + number - 1)
            return (label.upper() if kind == "A" else label) + ")"
        if kind in ("i", "I") and 1 <= number < 40:
            romans = [(10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
            label, n = "", number
            for value, letters in romans:
                while n >= value:
                    label, n = label + letters, n - value
            return (label.upper() if kind == "I" else label) + "."
        return f"{number}."

    def table(self, el, page):
        table = etree.Element(fb("table"))
        self.copy_own(el, table)
        rows = [tr for tr in el.iter() if tag(tr) == "tr" and self.owner_table(tr) is el]
        for tr in rows:
            row = etree.SubElement(table, fb("tr"))
            self.copy_own(tr, row)
            for td in tr:
                if tag(td) not in ("td", "th"):
                    continue
                if td.get("id") and (page, td.get("id")) in self.targets:
                    self.pending_anchors.append(self.fb2_id((page, td.get("id"))))
                cell = etree.SubElement(row, fb(tag(td)))
                look = self.cell_look(td, cell)
                self.copy_own(td, cell)
                for key in ("colspan", "rowspan"):
                    if is_number(td.get(key)) and int(td.get(key)) > 1:
                        cell.set(key, td.get(key))
                align = self.alignment(td)
                if align in ("left", "right", "center"):
                    cell.set("align", align)
                out = Inline(self, cell)
                self.inline(td, out, page, look | self.block_style(td))
                out.finish_cell()
                self.pending_anchors += out.anchors
                rstrip_line(cell)
        drop_empty_rows(table)
        return table if len(table) else None

    @staticmethod
    def copy_own(el, made):
        """Take over what the reader of an office file found out about a table or a part of it."""
        for name in (extras.COLUMNS, extras.PLACE, extras.INSET, extras.HEIGHT, extras.LINES, extras.VALIGN) if extras.wanted() else ():
            if el.get(name):
                made.set(name, el.get(name))

    def holds_chapters(self, table):
        """True for a table that only lays out the page, with chapters in a cell: a book in two columns, or in one."""
        return not self.document and any(
            sum(1 for el in td.iter() if tag(el) in HEADINGS) > 1 and self.lengths(td)[1] > MAX_CELL
            for td in table.iter() if tag(td) == "td" and self.owner_table(td) is table)

    def cell_look(self, td, cell):
        """Give the new cell the look of the page's cell td; return the formats of its text."""
        if not extras.wanted():
            return frozenset()
        align = extras.par_look(self.alignment(td))
        if align:
            cell.set(extras.STYLE, align)
        if extras.look_wanted():
            for el in (td, td.getparent()):
                fill = extras.color(self.style(el, "background-color") or self.style(el, "background")
                                    or el.get("bgcolor") or "")
                if fill:
                    cell.set(extras.FILL, fill)
                    break
        look = self.text_look(td, ())
        kept = extras.looks(look[1]) if look else {}
        kept.pop("background-color", None)  # it is the cell's
        text = extras.css(kept)
        return frozenset({("look", text)} if text else ())

    @staticmethod
    def owner_table(tr):
        node = tr.getparent()
        while node is not None and tag(node) != "table":
            node = node.getparent()
        return node

    # ---------- pages ----------
    def is_toc_page(self, root, name):
        """True for a page that only lists links to other pages, as a table of contents does."""
        body = next((el for el in root.iter() if tag(el) == "body"), root)
        links = [a for a in body.iter() if tag(a) == "a" and a.get("href")]
        inside = [a for a in links if self.resolve(name, a.get("href"))[0] in self.spine
                  and self.resolve(name, a.get("href"))[0] != name]
        if len({self.resolve(name, a.get("href")) for a in inside}) < 3 or LIST_TITLE.match(next((" ".join("".join(el.itertext()).split()) for el in body.iter()
                                                      if tag(el) in HEADINGS or tag(el) == "p" and "".join(el.itertext()).strip()),
                                                     "")):
            return False
        # A table of contents names the pages in the order of the book; a list of names or of first lines, whose links lead
        # to and fro, is text of the book.
        order = {page: n for n, page in reversed(list(enumerate(self.spine)))}
        places = [order[self.resolve(name, a.get("href"))[0]] for a in inside]
        if sum(1 for one, two in zip(places, places[1:]) if two < one) > max(2, 0.2 * (len(places) - 1)):
            return False
        total = len(" ".join("".join(body.itertext()).split()))
        linked = sum(len(" ".join("".join(a.itertext()).split())) for a in inside)
        return linked >= 0.6 * total

    def around_links(self, root, name, info):
        """The blocks with text before the first and after the last link on a page with a table of contents, such as
        the name of the printer: they are no part of it. Its heading, the last block before the links, is left out."""
        links = [a for a in root.iter() if tag(a) == "a" and a.get("href") and not EXTERNAL.match(a.get("href"))
                 and self.resolve(name, a.get("href"))[0] in self.spine]  # not an address on the internet

        def beside(el, before):
            found = []
            while el is not None and tag(el) != "body":
                around = el.getparent()
                if around is None or tag(around) in ("body", "div", "section", "article", "main"):
                    found += [b for b in el.itersiblings(preceding=before)
                              if self.is_block(b) and " ".join("".join(b.itertext()).split())]
                el = around
            return found
        if not links:
            return []
        before = beside(links[0], True)
        if before and (tag(before[0]) in HEADINGS or self.lengths(before[0])[1] <= MAX_LIST_HEADING):
            before = before[1:]
        before = before[::-1]
        if all(tag(b) in HEADINGS or " ".join("".join(b.itertext()).lower().split()) == info["title"].lower()
               for b in before):
            before = []  # the title of the book once more
        return before + beside(links[-1], False)

    def is_title_page(self, root, info):
        """True for a title page that only repeats the book's details: title, authors, publisher."""
        known = {info["title"], info["publisher"], info["date"], info["year"], info["isbn"]}
        known |= set(info["authors"]) | set(info["translators"]) | {s[0] for s in info["series"]}
        known = {" ".join(k.lower().split()) for k in known if k}
        body = next((el for el in root.iter() if tag(el) == "body"), root)
        lines = []
        for el in body.iter():
            if tag(el) in BLOCKS and not any(tag(c) in BLOCKS for c in el):
                text = " ".join("".join(el.itertext()).lower().split())
                if text:
                    lines.append(text)

        def is_known(line):  # also several authors on one line, as "Anna Ivanova, Boris Petrov"
            return line in known or all(part in known for part in re.split(r"\s*,\s*|\s+(?:and|и|et|und)\s+", line))
        if sum(len("".join(line.split())) for line in lines) < len("".join("".join(body.itertext()).split())):
            return False  # there is text beside these lines, in no block of its own
        return bool(lines) and info["title"].lower() in " ".join(lines) and all(is_known(line) for line in lines)

    def cover_page(self, root, name, cover):
        """The picture of a page that only shows the cover, or None."""
        body = next((el for el in root.iter() if tag(el) == "body"), root)
        if extras.keeps_first_picture() or "".join(t for t in body.itertext() if t).strip():
            return None
        pictures = [self.image_name(el, name) for el in body.iter() if tag(el) in ("img", "image")]
        pictures = [p for p in pictures if p]
        if len(pictures) != 1:
            return None
        if cover and pictures[0] != cover:
            return None
        return pictures[0]

    # ---------- chapters that only the table of contents names ----------
    def find_chapters(self, pages, toc_titles):
        """Find the paragraphs that the book's table of contents names as chapters, where the page itself has no
        heading: {paragraph: (heading level, all paragraphs of the title)} in self.chapters. An entry that points to
        the start of a page without headings goes to toc_titles, like one that points to the page as a whole."""
        found, levels = [], {}
        leaves, places, order = {}, {}, {}
        for name, frag, title, depth in self.toc:
            fb2_cancel.check()
            if name not in pages or not title:
                continue
            if name not in leaves:
                leaves[name], places[name], order[name] = self.leaves(pages[name])
            target = self.by_id.get((name, frag)) if frag else pages[name]
            if target is None:
                continue
            at = bisect_left(places[name], order[name].get(target, 0))
            around = target
            while around is not None and tag(around) not in BLOCKS:
                around = around.getparent()
            if at and leaves[name][at - 1] is around:  # a mark inside a paragraph
                at -= 1
            leaf = leaves[name][at] if at < len(leaves[name]) else None
            if leaf is None:
                continue
            heading = next((HEADINGS[tag(a)] for a in (leaf, *leaf.iterancestors()) if tag(a) in HEADINGS), None)
            if heading:
                levels.setdefault(depth, []).append(heading)
                continue
            found.append((name, at, title, depth))
        usual = {depth: max(set(those), key=those.count) for depth, those in levels.items()}

        def level(depth):
            """The heading level for an entry at this depth, in step with the headings that the pages have."""
            if not usual:
                return depth
            near = min(usual, key=lambda d: (abs(d - depth), d))
            return max(1, usual[near] + depth - near)

        def letters(text):
            return "".join(c for c in text.lower() if c.isalnum())
        for name, at, title, depth in found:
            wanted, text, parts = letters(title), "", []
            for leaf in leaves[name][at:at + 4]:
                if not self.may_be_title(leaf):
                    break
                parts.append(leaf)
                text += letters("".join(leaf.itertext()))
                if text == wanted or not wanted.startswith(text):
                    break
            if wanted and text == wanted:
                if parts[0] not in self.chapters:
                    self.chapters[parts[0]] = (level(depth), parts)
                    for part in parts:
                        self.wrap(part)
            elif at == 0 and not levels:
                toc_titles.setdefault(name, (title, depth))

    def linked_titles(self, pages):
        """A table of contents, in the form of self.toc, made from the links of a book that has neither one nor
        headings: links in a row, each with the text of the paragraph that it leads to."""
        if sum(1 for root in pages.values() for el in root.iter() if tag(el) in HEADINGS) > 1:
            return []

        def letters(text):
            return "".join(c for c in text.lower() if c.isalnum())
        found, leaves = [], {}
        for name, root in pages.items():
            for a in root.iter():
                text = " ".join("".join(a.itertext()).split()) if tag(a) == "a" and a.get("href") else ""
                if not text or len(text) > MAX_TITLE or a in self.note_of_link or a in self.ways_back or \
                        a.get(FIGURE) or EXTERNAL.match(a.get("href")):
                    continue
                target = self.resolve(name, a.get("href"))
                place = self.by_id.get(target)
                if place is None or not letters(text):
                    continue
                if target[0] not in leaves:
                    leaves[target[0]] = self.leaves(pages[target[0]])
                paragraphs, places, order = leaves[target[0]]
                at = bisect_left(places, order.get(place, 0))
                around = self.block_of(place)
                if at and paragraphs[at - 1] is around:
                    at -= 1
                start = "".join(letters("".join(p.itertext())) for p in paragraphs[at:at + 3])
                if start.startswith(letters(text)) and paragraphs[at:at + 1] and self.block_of(a) is not paragraphs[at]:
                    found.append((*target, text, 1))
        return found if len(found) >= 3 else []

    @staticmethod
    def leaves(root):
        """(the paragraphs of the page root that have text, their places, {element: its place})."""
        found, places, order = [], [], {}
        parents = set()  # everything around a block
        for el in root.iter():
            around = el.getparent() if tag(el) in BLOCKS else None
            while around is not None and around not in parents:
                parents.add(around)
                around = around.getparent()
        for n, el in enumerate(root.iter()):
            order[el] = n
            if tag(el) in BLOCKS and el not in parents and "".join(el.itertext()).strip():
                found.append(el)
                places.append(n)
        return found, places, order

    def may_be_title(self, el):
        """True if the paragraph el can become a heading: it is short, and in no table, list, quote or note."""
        if tag(el) not in ("p", "div", "center") or self.lengths(el)[0] > MAX_TITLE:
            return False
        for around in (el, *el.iterancestors()):
            if around in self.consumed or tag(around) in ("table", "ul", "ol", "dl", "blockquote") or \
                    is_note_block(around) or roles(around.get("class")) & {"poem", "stanza", "v", "epigraph", "cite"}:
                return False
        return True

    def chapter(self, el, page):
        """The heading made from the paragraph el and those that go on with its title."""
        level, parts = self.chapters[el]
        out = self.new_inline()
        out.heading = True
        if el.get(extras.STYLE) is not None:  # from the file of a word processor
            out.look = extras.letters_in(el)
        for n, part in enumerate(parts):
            for inner in part.iter():
                if isinstance(inner.tag, str) and inner.get("id") and (page, inner.get("id")) in self.targets \
                        and (inner is part or tag(inner) in BLOCKS):
                    out.anchors.append(self.fb2_id((page, inner.get("id"))))
            if n:
                out.line_break()
            self.inline(part, out, page)
        self.finish(out)
        plain_title(out)
        self.consumed.update(parts[1:])
        return [("heading", level, out)]

    # ---------- the book ----------
    def build(self):
        info = self.details()
        self.read_css()
        cover_name = None
        if info["cover"] in self.manifest:
            cover_name = self.manifest[info["cover"]][0]
        cover_name = next((n for n, m, p in self.manifest.values() if "cover-image" in p), cover_name)
        pages = self.pages = {}
        for name in self.spine:
            fb2_cancel.check()
            if name == self.nav_name and len(self.spine) > 1:
                continue
            try:
                pages[name] = self.page(name)
            except ZipTooLarge:
                self.warnings.append(f'Page "{posixpath.basename(name)}" unpacks to far more than its size, '
                                     f'so it was left out for safety.')
            except (KeyError, ValueError, etree.ParserError) as exc:
                self.warnings.append(f'Page "{posixpath.basename(name)}" could not be read ({exc}), '
                                     f'so it was left out.')
        self.show_backgrounds(pages)
        if fb2_rules.now().all_spaces:
            for root in pages.values():
                if not self.marked:
                    extras.free_kept(root)
                extras.keep_spaces(root, self.shows_spaces)
        if not self.document:
            self.leave_out_hidden(pages)
        self.find_wrappers(pages)
        self.find_notes(pages)
        self.read_base()
        toc_titles = {}
        for name, frag, title, depth in self.toc:
            if not frag and name not in toc_titles and title:
                toc_titles[name] = (title, depth)
        if len(self.toc) < 2:
            self.toc += self.linked_titles(pages)
        self.find_chapters(pages, toc_titles)
        headed = {name for name, root in pages.items() if any(tag(el) in HEADINGS for el in root.iter())}

        items = []
        cover = None
        first = True
        title_page = None  # the heading of a title page, which becomes the book's own title
        for position, (name, root) in enumerate(pages.items()):
            if first and cover is None:
                picture = self.cover_page(root, name, cover_name)
                if picture:
                    cover = self.picture(picture)
                    first = False
                    continue
            first = False
            if cover_name and self.cover_page(root, name, cover_name):
                continue
            if self.is_toc_page(root, name):
                extras.tell(extras.CONTENTS)
                for el in self.around_links(root, name, info):
                    items += self.block(el, name, {})
                self.pending_anchors = []
                continue
            if position < 3 and not extras.keeping() and self.is_title_page(root, info) and not (
                    len(pages) == 1 and any(tag(el) in ("img", "image") for el in root.iter())):
                heading = next((el for el in root.iter() if tag(el) in HEADINGS), None)
                if heading is not None and title_page is None:
                    title_page = self.finish(self.new_inline())
                    self.inline(heading, title_page, name)
                    self.finish(title_page)
                continue
            body = next((el for el in root.iter() if tag(el) == "body"), root)
            if self.only_notes(body):
                continue
            if (name, "") in self.targets:
                self.pending_anchors.append(self.fb2_id((name, "")))
            if extras.wanted():
                self.stand_beside(body)
            page_items = self.blocks(body, name)
            if name not in headed and name in toc_titles and any(i[0] != "empty" for i in page_items):
                title, depth = toc_titles[name]
                first = next((n for n, i in enumerate(page_items) if i[0] != "empty"), None)
                if page_items[first][0] == "heading":
                    pass  # made from the entry of the table of contents
                elif page_items[first][0] in ("p", "subtitle") and \
                        " ".join(page_items[first][1].plain().split()) == title:
                    page_items[first] = ("heading", depth, page_items[first][1])  # the title, styled by hand
                else:
                    out = self.new_inline()
                    out.text(title)
                    page_items.insert(0, ("heading", depth, out))
            if self.pending_anchors:  # a link to a page without text
                self.pending_anchors = []
            items += page_items
        if cover is None and cover_name:
            cover = self.picture(cover_name)

        # Heading levels as used, without gaps: h1, h3 become 1, 2.
        levels = sorted({i[1] for i in items if i[0] == "heading"})
        rank = {level: n + 1 for n, level in enumerate(levels)}
        items = [("heading", rank[i[1]], i[2]) if i[0] == "heading" else i for i in items]
        parts = []  # what stands for new parts of the document before the title
        while items and items[0][0] in ("empty", "part"):
            parts += [items[0]] if items[0][0] == "part" else []
            items.pop(0)

        # The book information page that the program's own EPUB maker writes.
        found = {}
        start = next((n for n, i in enumerate(items[:40]) if i[0] == "heading"), None)
        fake_core = SimpleNamespace(author="", comments=info["description"])
        if start and Book.info_lines(SimpleNamespace(labels=self.labels), items[:start], fake_core, found):
            if not extras.keeping():
                parts += [item for item in items[:start] if item[0] == "part"]
                del items[:start]
        else:
            found = {}
        # A first heading that names the book, followed only by quotes, is the book's own title.
        body_title = None
        title = info["title"] or self.src.stem
        front, items = extras.before_title(items, "heading")
        if items and items[0][0] == "heading":
            text = items[0][2].plain().lower()
            following = next((n for n, i in enumerate(items[1:], 1) if i[0] not in ("cite", "empty", "image", "part")), None)
            named = re.search(rf"(?<!\w){re.escape(title.lower())}(?!\w)", text)  # as whole words
            if self.own_title is not None or extras.keeping() and self.true_levels:  # then its reader knows
                named = items[0][2] is self.own_title
                following = 0
            elif extras.keeping() and (text.strip() == title.lower().strip() or self.heads_paper(items)):
                named = True
                following = next((n for n, i in enumerate(items[1:], 1) if i[0] == "heading"), None)  # after the authors
            if named and following is not None and items[following][0] == "heading":
                body_title = items.pop(0)[2]
        if body_title is None:
            front, items = [], front + items
        if body_title is None and title_page is not None and title_page.has_text():
            body_title = title_page
        lang = self.language(info["language"], items)

        root = etree.Element(fb("FictionBook"), nsmap={None: FB, "l": XLINK})
        for name, value in ((extras.FONT, self.base_font), (extras.SIZE, self.found_size and self.base_size)):
            if value:
                root.set(name, str(value))
        desc = etree.SubElement(root, fb("description"))
        title_info = etree.SubElement(desc, fb("title-info"))
        for code in genre_codes(info["subjects"]) or ["unrecognised"]:
            etree.SubElement(title_info, fb("genre")).text = code
        for name in info["authors"] or ["Unknown"]:
            self.person(title_info, "author", name)
        etree.SubElement(title_info, fb("book-title")).text = title
        if info["description"]:
            annotation = etree.SubElement(title_info, fb("annotation"))
            for line in info["description"].splitlines():
                etree.SubElement(annotation, fb("p")).text = line
        if info["subjects"]:
            etree.SubElement(title_info, fb("keywords")).text = ", ".join(info["subjects"])
        if cover:
            page = etree.SubElement(title_info, fb("coverpage"))
            etree.SubElement(page, fb("image"), {HREF: "#" + cover})
        etree.SubElement(title_info, fb("lang")).text = lang
        for name in info["translators"] or found.get("translator", []):
            self.person(title_info, "translator", name)
        for name, number in info["series"] or found.get("series", []):
            seq = etree.SubElement(title_info, fb("sequence"), name=name)
            if is_number(number):
                seq.set("number", number)
        doc_info = etree.SubElement(desc, fb("document-info"))
        etree.SubElement(etree.SubElement(doc_info, fb("author")), fb("nickname")).text = "Konvertum"
        etree.SubElement(doc_info, fb("program-used")).text = f"Konvertum {self.version}".strip()
        today = datetime.date.today()
        etree.SubElement(doc_info, fb("date"), value=today.isoformat()).text = today.isoformat()
        etree.SubElement(doc_info, fb("id")).text = str(uuid.uuid4())
        etree.SubElement(doc_info, fb("version")).text = "1.0"
        publish = {"publisher": info["publisher"], "city": "", "year": info["year"], "isbn": info["isbn"]}
        if found.get("publisher"):
            publish.update({k: found[k] for k in ("publisher", "city", "year") if found.get(k)})
        if found.get("isbn"):
            publish["isbn"] = found["isbn"]
        if publish["publisher"] or publish["isbn"]:
            pub = etree.SubElement(desc, fb("publish-info"))
            for key in ("publisher", "city", "year", "isbn"):
                if publish[key]:
                    etree.SubElement(pub, fb(key)).text = publish[key]
        for name, value in info["extra"]:
            etree.SubElement(desc, fb("custom-info")).text = value
            desc[-1].set("info-type", name)

        body = etree.SubElement(root, fb("body"))
        for item in parts:
            body.append(extras.part_mark(item[1], etree.Element))
        self.sections_content(body, front)
        if body_title is not None:
            body_title.into_title(etree.SubElement(body, fb("title")))
        self.sections(body, items)
        if self.notes:
            notes = etree.SubElement(root, fb("body"), name="notes")
            head = etree.SubElement(notes, fb("title"))
            etree.SubElement(head, fb("p")).text = NOTES_TITLES.get(lang, "Notes")
            i = 0
            while i < len(self.notes):
                number, note = self.notes[i]
                i += 1
                sec = etree.SubElement(notes, fb("section"), id=f"n{number}")
                etree.SubElement(etree.SubElement(sec, fb("title")), fb("p")).text = self.note_labels[number - 1]
                note_items = []
                if extras.wanted() and not isinstance(note, tuple) and note.get(ENDNOTE) in extras.NUMBERS:
                    sec.set(extras.END, note.get(ENDNOTE))
                if extras.wanted() and not self.note_labels[number - 1].isdigit():
                    sec.set(extras.OWN_MARK, self.note_labels[number - 1])
                for el in (note if isinstance(note, tuple) else (note,)):
                    page = self.page_of(el)
                    self.consumed.discard(el)
                    self.in_note = True
                    note_items += self.block(el, page, {})
                    self.in_note = False
                    self.consumed.add(el)
                if self.note_labels[number - 1].isdigit():
                    note_items = self.strip_label(note_items, int(self.note_labels[number - 1]))
                if all(item[0] in ("cite", "empty") for item in note_items):  # a note that is set in as a whole
                    note_items = [("p", *item[1:]) if item[0] == "cite" else item for item in note_items]
                self.sections_content(sec, [("p", n[2], "") if n[0] == "heading" else n for n in note_items])
                fix_section(sec)
        for name in list(self.binaries):
            bid, ctype, data = self.binaries[name]
            self.binaries[name] = (bid, ctype, None)  # each picture's bytes let go once it is written in
            el = etree.SubElement(root, fb("binary"), id=bid)
            el.set("content-type", ctype)
            el.text = base64.b64encode(data).decode("ascii")
            del data
        self.join_anchors(root)
        return root

    @staticmethod
    def heads_paper(items):
        """True if the first heading is the title of a paper: only its authors or the like stand between it and the next one."""
        places = [n for n, item in enumerate(items) if item[0] == "heading"]
        if len(places) < 4 or re.match(r"\W*(?:\d|[ivxlc]+\b)|(?:chapter|part|глава|часть)\b", items[0][2].plain(), re.I):
            return False
        between = items[1:places[1]]
        return 0 < sum(len(item[1].plain()) for item in between if item[0] == "p") <= 200 and \
            all(item[0] in ("p", "empty", "part") for item in between)

    def page_of(self, el):
        top = el.getroottree().getroot()
        return next((name for name, root in self.pages.items() if root is top), "")

    @staticmethod
    def strip_label(items, number):
        """Leave out a note's own number at its start, such as "1" or "[1]"."""
        while items and items[0][0] in ("p", "heading", "cite"):
            out = items[0][2] if items[0][0] == "heading" else items[0][1]
            text = out.plain()
            if is_label(text) or re.fullmatch(r"\s*(?:\[\s*\]|\(\s*\))\s*", text):  # brackets without their number
                items.pop(0)
                continue
            m = re.match(r"^\s*(?:(?:[\[({]?%d[\])}]?[.)]?|[.):])\s+|(?:\[\s*\]|\(\s*\))[.:]?\s*)" % number, text)
            if m:
                first = out.line_els[0]
                strip_start(first, m.end())
            break
        while items and items[0][0] == "empty":
            items.pop(0)
        return items

    def language(self, lang, items):
        lang = (lang or "").split("-")[0].lower()
        lang = LONG_CODES.get(lang, lang)
        sample = " ".join((i[2] if i[0] == "heading" else i[1]).plain()
                          for i in items[:200] if i[0] in ("p", "heading", "cite"))
        cyrillic = len(re.findall("[а-яё]", sample, re.I))
        latin = len(re.findall("[a-z]", sample, re.I))
        if not re.fullmatch(r"[a-z]{2,3}", lang):
            lang = "ru" if cyrillic > latin else book_language(sample)
        return lang

    # The section building is the same as for Word files.
    def keeps_room(self):
        """True if empty lines are to stay as they are: those of a word processor's file, which are marked."""
        return self.office and extras.holds("space")

    person = Book.person
    sections = Book.sections
    sections_content = Book.sections_content


def strip_start(el, count):
    """Remove the first count characters of text from the line el."""
    def walk(node):
        nonlocal count
        if count <= 0:
            return
        text = node.text or ""
        cut = min(count, len(text))
        node.text = text[cut:]
        count -= cut
        for child in list(node):
            if count <= 0:
                return
            walk(child)
            tail = child.tail or ""
            cut = min(count, len(tail))
            child.tail = tail[cut:]
            count -= cut
    walk(el)
    if el.text:
        el.text = el.text.lstrip()


def note_aside(name, number, paragraphs, form=None, mark=""):
    """The HTML element for a note of a word processor's file. name: the beginning of its id. form: how it is numbered, one of
    extras.NUMBERS, if it is an endnote. mark: the one typed by hand that it has in the place of a number, which is taken off
    its beginning."""
    aside = lxml_html.Element("aside", id=f"{name}{number}")
    aside.set("{http://www.idpf.org/2007/ops}type", "footnote")
    if form:
        aside.set(ENDNOTE, form)
    for el in paragraphs:
        aside.append(el)
    if mark:
        aside.set(NOTE_MARK, mark)
        first = "".join(aside[0].itertext()) if len(aside) else ""
        there = re.match(rf"\s*(?:{re.escape(mark)})+", first)  # LibreOffice writes it twice into RTF
        if there and tag(aside[0]) == "p":
            strip_start(aside[0], there.end())
    if not len(aside):
        aside.append(lxml_html.Element("p"))
        aside[0].text = " "
    return aside


def epub_book(src, version="", labels=None, data=None, document=False, sources=None, marked=False, true_levels=False):
    """(FB2 root, warnings) for the EPUB file src; raises EpubError if it cannot be read.
    data, if given, is a file object with the book (for a book inside a zip archive). document says that the book
    was made from a document or a web page, whose first lines are set in on purpose, not as in every novel.
    sources: see Epub.sources; marked: see Epub.marked; true_levels: see Epub.true_levels."""
    book = Epub(src, version, labels, data)
    book.document, book.marked, book.true_levels = document, marked, true_levels
    book.sources = sources or {}
    try:
        root = book.build()
    except RecursionError as exc:
        raise EpubError(f"{src} is nested too deeply to convert.") from exc
    except (KeyError, zipfile.BadZipFile, etree.XMLSyntaxError) as exc:
        raise EpubError(f"{src} is not a valid EPUB book: {exc}") from exc
    strip_unused_ids(root)
    return root, book.warnings + book.media_note() + fb2_math.formula_note(book.built_formulas)


def drop_empty_rows(table):
    """Remove the rows of an FB2 table that have no cells of their own (FB2 has no empty rows),
    such as a row whose cells all continue the cells above it; those cells then span one row less."""
    rows = list(table)
    empty = [i for i, row in enumerate(rows) if not len(row)]
    if not empty:
        return
    for i, row in enumerate(rows):
        for cell in row:
            span = cell.get("rowspan", "1")
            span = int(span) if is_number(span) else 1
            gone = bisect_left(empty, i + span) - bisect_right(empty, i)
            if gone:
                if span - gone > 1:
                    cell.set("rowspan", str(span - gone))
                else:
                    cell.attrib.pop("rowspan", None)
    for i in empty:
        table.remove(rows[i])
