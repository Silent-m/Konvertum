"""HTML and Markdown to FictionBook 2 (.fb2), and the common ground of the text readers.

A web page (.html, .htm, also a page saved from a browser with its "_files" folder) or a Markdown
text (.md) is read into one page of a small EPUB book that is built in memory, and that book is read
by epub_to_fb2, as EPUB books are. So headings become chapters, footnotes become FB2 notes, and
pictures, tables, links, quotes, lists, bold and italic text are kept. Menus, scripts, forms and
other parts of a web page that are not text are left out.

The program's own HTML and Markdown files are read back with their title, authors and cover;
their table of contents is left out, because the converted book makes its own.

txt_to_fb2 and rtf_to_fb2 build their page in the same way and use page_book() from here.
"""
import base64
import binascii
import copy
import posixpath
import re
from collections import Counter
from difflib import SequenceMatcher
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import unquote, urlsplit

from lxml import etree
from lxml import html as lxml_html

import fb2_cancel
import fb2_encoding
import fb2_math
import fb2_rules
import md_blocks
import tex_math
import page_pictures
import zip_limits
import book_extras as extras_names
from book_extras import OWN_TITLE, TOC_TITLES, Extras, wanted
from docx_to_fb2 import comments_note
from fb2_lang import book_language
from zip_limits import TooManyElements, ZipTooLarge, check_attributes, check_elements, open_zip, too_many

XHTML = "http://www.w3.org/1999/xhtml"
EPUB_NS = "http://www.idpf.org/2007/ops"
MAX_DOCUMENT_SIZE = 256 * 1024 * 1024  # an HTML, Markdown, text or RTF file
MAX_STYLES = 1024 * 1024  # characters of style sheets inside a web page
MAX_LOOK = 50_000  # characters of one style or class attribute: each is searched again for every tag inside
MAX_PICTURE_SIZE = 64 * 1024 * 1024  # one picture next to a web page or inside it
MAX_PICTURES_TOTAL = 512 * 1024 * 1024
MAX_SOURCES = 64 * 1024 * 1024  # bytes of the drawings that are kept to be drawn anew where they are shown larger
NAME = re.compile(r"^[a-z][a-z0-9]*$")
KEPT_ATTRIBUTES = {"id", "href", "src", "alt", "title", "class", "style", "colspan", "rowspan", "align", "role",
                   "lang", "start", "type", "value", "data-konvertum-label",
                   "data-konvertum-figure", "data-konvertum-note-mark"}
LIST_ATTRIBUTES = {"data-konvertum-mark", "data-konvertum-item"}  # for results with real lists
LOOK_ATTRIBUTES = {"width", "height", "color", "face", "size", "bgcolor",
                   fb2_math.FORMULA, "data-konvertum-mark", "data-konvertum-item", "data-konvertum-frame",
                   "data-konvertum-beside", "data-konvertum-endnote"}  # for results that can show them
# The tags of web pages. Some sites make up their own, such as <v> for a line of verse: see own_tags.
HTML_TAGS = set("""
a abbr acronym address applet area article aside audio b base basefont bdi bdo bgsound big blink blockquote body br
button canvas caption center cite code col colgroup command content data datalist dd del details dfn dialog dir div
dl dt element em embed fieldset figcaption figure font footer form frame frameset h1 h2 h3 h4 h5 h6 head header
hgroup hr html i iframe image img input ins isindex kbd keygen label legend li link listing main map mark marquee
math menu menuitem meta meter multicol nav nextid nobr noembed noframes noscript object ol optgroup option output p
param picture plaintext portal pre progress q rb rp rt rtc ruby s samp script search section select shadow slot
small source spacer span strike strong style sub summary sup svg table tbody td template textarea tfoot th thead
time title tr track tt u ul var video wbr xmp
""".split())
MATH_TAGS = {"annotation", "semantics", "none"}  # these, and all that begin with "m", are not made up inside a formula
BLOCK_TAGS = {"p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "table", "ul", "ol", "dl", "blockquote", "pre", "section",
              "article", "hr", "figure", "center"}
VERSE_TAGS = {"v", "l", "line", "verse"}  # made-up tags that hold one line of a poem
DROPPED = {"script", "style", "noscript", "template", "iframe", "frame", "frameset", "button", "input",
           "select", "textarea", "option", "svg", "canvas", "object", "embed", "video", "audio", "map", "head",
           "link", "meta", "title", "dialog", "source", "track"}
MIN_TYPED = 200  # words from which on a page inside <pre> is read as a typed book
FORM_TEXT = 200  # letters of a form that holds text to read, not only names of its fields
PASSAGE = 60  # letters from which on a paragraph is running text, not an entry of a menu
BESIDE = 0.5  # letters of running text beside the article of a web page, for each letter of it, that are left out
FEW = 200  # letters of running text beside the article that are left out in any case
TOLD = 800  # letters of running text left out of a web page from which on a note says so: more than a footer's
PART_ONLY = "Only the main text of the page was converted; other text around it was left out."
HEADINGS = ("h1", "h2", "h3", "h4", "h5", "h6")
NOTE_TITLES = {"notes", "footnotes", "endnotes", "примечания", "сноски", "комментарии", "примітки", "заўвагі",
               "anmerkungen", "fußnoten", "remarques"}
PERSON = re.compile(r"^[A-ZА-ЯЁІЇЄЎ][\w'’.-]*(?:(?:\s+(?:de|da|do|dos|du|von|van|der|del|della|di|af|av|la|le)){0,2}"
                    r"\s+[A-ZА-ЯЁІЇЄЎ][\w'’.-]*){0,3}$")


class DocumentError(Exception):
    """The file cannot be read as a book."""


def tag(el):
    if not isinstance(el.tag, str):
        return ""
    return el.tag.rsplit("}", 1)[-1].lower()


def text_of(el):
    return " ".join("".join(el.itertext()).split())


def words(value):
    return set((value or "").lower().split())


def looks_like_names(line):
    """True for a line of one or more person names, such as "Лев Толстой" or "Ivan Ivanov, Pyotr Petrov"."""
    parts = [p.strip() for p in re.split(r",|;| и | and ", line) if p.strip()]
    return bool(parts) and len(line) <= 120 and all(PERSON.match(p) and len(p.split()) >= 2 for p in parts)


def split_names(line):
    return [p.strip() for p in re.split(r",|;", line) if p.strip()]


# ---------- reading text in the right encoding ----------
RUSSIAN_COMMON = set("оеаинтсрвлкмдпуяыьгзбч")


def guess_encoding(raw):
    """The encoding of text bytes without a mark: UTF-8 if they are valid UTF-8, otherwise the Russian
    or Western single-byte encoding whose letters look most like real words."""
    return guess(raw)[0]


def guess(raw):
    """(encoding, sure) for text bytes; sure is False when two Russian encodings fit almost as well, or when
    a few letters are valid UTF-8 but read as rare signs."""
    if raw.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig", True
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16", True
    sample = raw[:200000]
    if sample.count(b"\x00") > len(sample) // 4:
        even = sample[0::2].count(b"\x00")
        odd = sample[1::2].count(b"\x00")
        return ("utf-16-be" if even > odd else "utf-16-le"), True
    wide = utf16_without_mark(sample)
    if wide:
        return wide, True
    try:
        return "utf-8", fb2_encoding.looks_like_utf8(sample.decode("utf-8"))
    except UnicodeDecodeError as exc:
        if exc.start >= len(sample) - 4 and len(sample) < len(raw):
            return "utf-8", True  # the sample merely ends inside a letter
    high = sum(1 for b in sample if b >= 0x80) or 1
    eastern = eastern_encoding(sample, len(sample) < len(raw))
    if eastern:
        return eastern, True
    scores = []
    for codec in ("cp1251", "koi8_r", "cp866"):
        decoded = sample.decode(codec, errors="replace")
        scores.append((sum(1 for ch in decoded if ch in RUSSIAN_COMMON), codec, decoded))
    scores.sort(key=lambda s: s[0], reverse=True)
    score, best, text = scores[0]
    if score < 0.4 * high:
        return western_encoding(sample), True
    # Western text read as Russian gives words of mixed letters, such as "Cafй".
    words = re.findall(r"[^\W\d_]+", text)
    mixed = sum(1 for w in words if re.search(r"[a-zA-Z]", w) and re.search(r"[а-яА-ЯёЁ]", w))
    russian = sum(1 for w in words if re.fullmatch(r"[а-яА-ЯёЁ]+", w))
    if mixed > russian:
        return western_encoding(sample), True
    return best, scores[1][0] < 0.8 * score and high >= 20


def western_encoding(sample):
    """The one-byte encoding of a text in Latin letters: Central European for Hungarian, Polish and Czech."""
    if book_language(sample.decode("cp1252", errors="replace")) not in ("hu", "pl", "cs"):
        return "cp1252"
    # The two encodings of these languages keep some letters at other places: here those of ISO 8859-2 alone.
    own = sum(sample.count(bytes([b])) for b in (0xA1, 0xA6, 0xA9, 0xAB, 0xAE, 0xB1, 0xB6, 0xB9, 0xBB, 0xBC, 0xBE))
    windows = sum(sample.count(bytes([b])) for b in range(0x80, 0xA0)) + sample.count(b"\xb9")
    return "iso8859_2" if own > 0 and not windows else "cp1250"


# Signs that every longer text in the language has in plenty.
EASTERN = (("cp932", re.compile("[\u3041-\u3096]"), 0.2), ("euc_jp", re.compile("[\u3041-\u3096]"), 0.2),
           ("cp949", re.compile("[이다는을의에가고도한그나지]"), 0.15),
           ("gb18030", re.compile("[的一是不了在人有我他这来说着就道你那上子]"), 0.08),
           ("cp950", re.compile("[的一是不了在人有我他這來說著就道你那上子]"), 0.08))


def eastern_encoding(sample, cut=False):
    """The encoding of Japanese, Korean or Chinese text without a mark, or None. Two bytes stand for a sign there, and
    the bytes of a text in another encoding hardly ever give the usual signs of these languages."""
    if sum(1 for b in sample if b >= 0x80) < 0.25 * len(sample):
        return None
    for codec, usual, share in EASTERN:
        try:
            text = sample.decode(codec)
        except UnicodeDecodeError as exc:
            if not cut or exc.start < len(sample) - 4:
                continue
            text = sample[:exc.start].decode(codec)
        signs = sum(1 for ch in text if ch >= "\u0400")
        if signs >= 20 and len(usual.findall(text)) >= share * signs:
            return codec
    return None


UNUSUAL_CONTROLS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def utf16_without_mark(sample):
    """"utf-16-le" or "utf-16-be" for UTF-16 text without a byte order mark whose letters come from the
    first pages of Unicode (Cyrillic, Greek, Latin with accents...), None otherwise. Russian text in UTF-16
    can be valid UTF-8 too, but then every other byte is 0x04 (the Cyrillic page) or 0x00."""
    n = len(sample) // 2 * 2
    if n < 8:
        return None
    for codec, high in (("utf-16-le", sample[1:n:2]), ("utf-16-be", sample[0:n:2])):
        low_pages = sum(high.count(bytes([b])) for b in range(6))  # Latin to Cyrillic
        if low_pages >= 0.5 * len(high) and low_pages + high.count(b"\x20") >= 0.9 * len(high):
            try:
                text = sample[:n].decode(codec)
            except UnicodeDecodeError:
                continue
            if not UNUSUAL_CONTROLS.search(text):
                return codec
    return None


# Control characters that old programs left in texts, such as the end sign of DOS. \x14 and \x15 stay for the caller:
# some libraries put them around the headings of a plain text.
CONTROL = re.compile("[\x01-\x08\x0b\x0e-\x13\x16-\x1f\x7f\ufffe\uffff]")


def decode_text(raw, chosen="", marks=False):
    """(text, encoding, notes) of a text file: read by its byte order mark, in the encoding chosen in the
    settings, or in the one that is guessed. notes tell of letters that could not be read, and of a guess
    that may be wrong. Control characters are left out, except \x14 and \x15 if marks is set."""
    notes = []
    if chosen and not raw.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff")):
        codec = chosen
    else:
        codec, sure = guess(raw)
        if not sure:
            notes.append(f"The file was read as {fb2_encoding.name(codec)}, but this is not certain. If the letters "
                         f"look wrong, choose the file's encoding in Settings, on the Text files tab.")
    text, lost = fb2_encoding.decode(raw, codec)
    notes += fb2_encoding.replaced_note(lost, codec)
    if "\x00" not in text:  # a file with these is no text, and is refused as such
        text = CONTROL.sub("", text)
        if not marks:
            text = text.replace("\x14", "").replace("\x15", "")
    return text.lstrip("\ufeff"), codec, notes


# ---------- pictures ----------
def media_type(data):
    if data.startswith(b"\x89PNG"):
        return "image/png", "png"
    if data.startswith(b"\xff\xd8"):
        return "image/jpeg", "jpg"
    if data.startswith((b"GIF87a", b"GIF89a")):
        return "image/gif", "gif"
    if data.startswith(b"BM"):
        return "image/bmp", "bmp"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "image/webp", "webp"
    if data.startswith((b"II*\x00", b"MM\x00*")):
        return "image/tiff", "tif"
    return None, None


class Pictures:
    """The pictures of the page: kept as files of the EPUB book built in memory."""

    def __init__(self, base=None):
        self.base = Path(base).resolve() if base else None  # the folder of the HTML or Markdown file
        self.files = {}  # name in the book -> (bytes, media type)
        self.paled = {}  # (name in the book, gain, black) -> the name of that picture after paler(), or None
        self.by_source = {}
        self.total = 0
        self.web = 0  # pictures on the internet, which are not fetched
        self.missing = []
        self.outside = []  # pictures that a document links to outside itself, which are not read
        self.formulas = 0  # formulas with fractions, roots and the like, written in one line
        self.comments = 0  # comments in the margin, which are left out
        self.extras = Extras()  # comments, headers and footers that the result can hold
        self.office = ""  # "sum" or "larger" for a file of a word processor: the room between two paragraphs is the sum of
        # that below the first and that above the second, or the larger of the two
        self.css = ""  # the style sheets inside a web page
        self.notes = []  # other things to tell about the document
        self.other = 0
        self.damaged = 0  # drawings that cannot be drawn
        self.drawn = {}  # name in the book -> the drawing.Drawn of an SVG, EMF or WMF picture
        self.sources = {}  # name in the book -> (its Drawn, a function that draws it anew in another size)
        self.room = MAX_SOURCES
        self.memory = None

    def draw(self, data, size=None, load=None, folder=""):
        """The drawing.Drawn of an SVG, EMF or WMF picture; None for anything else, or if it cannot be drawn. size: how
        large the document shows it, in points. load, folder: see drawing.Memory."""
        import drawing
        if len(data) > MAX_PICTURE_SIZE or drawing.kind_of(data) is None:
            return None
        try:
            self.memory = self.memory or drawing.Memory()
            return self.memory.draw(data, size, load, folder)
        except drawing.DrawingError:
            self.damaged += 1
            return None

    def placed(self, data, label="", size=(None, None), crop=(0, 0, 0, 0), turn=0, flip=(False, False)):
        """(the name of the picture data in the book or None, its size on the page) as a document shows it: size: in points,
        of the cut picture before it is turned; crop, turn, flip: see fb2_pictures.changed."""
        import drawing
        import fb2_pictures
        plain = not any(crop) and not turn and not any(flip)
        if plain or len(data) > MAX_PICTURE_SIZE:
            return self.add(data, label, size), size
        if drawing.kind_of(data):
            whole = [side / max(0.01, 1 - crop[k] - crop[k + 2]) if side else 0 for k, side in enumerate(size)]
            drawn = self.draw(data, whole)
            if drawn is None:
                return None, size
        else:
            drawn = None
        try:
            changed, size = fb2_pictures.changed(drawn.data if drawn else data, crop, turn, flip, size)
        except Exception:  # damaged: it is kept as it is, and looked at again when the result is written
            return self.add(data, label, size), size
        return self.add(changed, label, drawn=drawn), size

    def paler(self, name, gain, black):
        """The name of the picture called name after fb2_pictures.paler, or None if it stays as it is."""
        import fb2_pictures
        key = name, gain, black  # the same one may stand in the header of every part
        if key not in self.paled:
            data = fb2_pictures.paler(self.files[name][0], gain, black) if name in self.files else None
            self.paled[key] = self.add(data, "picture") if data else None
        return self.paled[key]

    def is_sharp(self, name, size, crop=(0, 0, 0, 0)):
        """False for a drawing with too few pixels for this size of what is left of it when it is cut."""
        drawn = self.drawn.get(name)
        return drawn is None or drawn.is_sharp([side / max(0.01, 1 - crop[k] - crop[k + 2]) if side else 0 for k, side in enumerate(size)])

    def add(self, data, label="", size=None, load=None, drawn=None, folder=""):
        """The name of the picture data in the book, or None if it is no picture the reader knows. size, load, folder: see draw;
        drawn: the drawing that data is made from."""
        mtype, ext = media_type(data)
        source = None
        if mtype is None:
            before = self.damaged
            drawn = self.draw(data, size, load, folder)
            if drawn is not None:
                source = data
                data = drawn.data
                mtype, ext = media_type(data)
            elif self.damaged > before:
                return None
        if mtype is None:
            self.other += 1
            return None
        if len(data) > MAX_PICTURE_SIZE or self.total + len(data) > MAX_PICTURES_TOTAL:
            self.missing.append(label or "?")
            return None
        if len(self.files) >= zip_limits.MAX_ZIP_ENTRIES:  # the book is built as an EPUB file, which could not be read then
            raise ZipTooLarge(f"The document lists too many files inside ({len(self.files) + 1:,}; at most "
                              f"{zip_limits.MAX_ZIP_ENTRIES:,} can be read), so it was not opened, for safety")
        name = f"images/{'drawing-' if drawn else ''}{len(self.files) + 1:04d}.{ext}"
        self.files[name] = (data, mtype)
        self.total += len(data)
        if drawn:
            self.drawn[name] = drawn
        if source is not None and wanted() and len(source) <= self.room:
            self.room -= len(source)
            self.sources[name] = drawn, lambda size: self.memory.draw(source, size, load, folder)
        return name

    def beside(self, folder):
        """A function that reads the picture files that an SVG file in the folder shows, or None without a folder."""
        def load(name):
            path = self.local(posixpath.join(folder, name) if folder else name)
            try:
                return path.read_bytes() if path is not None and path.stat().st_size <= MAX_PICTURE_SIZE else None
            except OSError:
                return None
        return load if self.base is not None else None

    def load(self, src):
        """The name in the book for an <img> source: a data: address or a file next to the page."""
        if src in self.by_source:
            return self.by_source[src]
        if src in self.files:  # already a picture of the book (an RTF file's)
            return src
        name = None
        if src.startswith("data:"):
            head, _, payload = src.partition(",")
            base64_text = ";base64" in head.lower()
            # The text of a picture is at least as long as the picture (in base64, 4/3 as long), so a
            # text longer than that is refused before it is unpacked.
            if len(payload) > (MAX_PICTURE_SIZE * 4 // 3 + 4 if base64_text else MAX_PICTURE_SIZE * 3):
                self.missing.append("picture inside the page")
            else:
                try:
                    data = base64.b64decode(payload, validate=False) if base64_text \
                        else unquote(payload).encode("latin-1", "replace")
                except (binascii.Error, ValueError):
                    data = b""
                name = self.add(data, "picture inside the page")
        elif re.match(r"^[a-z][a-z0-9+.-]*:", src, re.I) and not re.match(r"^file:", src, re.I) \
                and not re.match(r"^[a-z]:[\\/]", src, re.I):
            self.web += 1
        else:
            path = self.local(src)
            if path is None:
                self.missing.append(posixpath.basename(unquote(urlsplit(src).path)) or src)
            else:
                try:
                    if path.stat().st_size > MAX_PICTURE_SIZE:
                        raise OSError("too large")
                    folder = posixpath.dirname(unquote(urlsplit(src).path))
                    name = self.add(path.read_bytes(), path.name, load=self.beside(folder), folder=folder)
                except OSError:
                    self.missing.append(path.name)
        self.by_source[src] = name
        return name

    def local(self, src):
        """The picture file for a relative address: only files in the page's own folder or below it."""
        if self.base is None:
            return None
        path = unquote(urlsplit(src).path).replace("\\", "/")
        if not path or path.startswith("/") or re.match(r"^[a-z]:", path, re.I):
            return None
        try:
            full = (self.base / path).resolve()
            full.relative_to(self.base)
        except (ValueError, OSError):
            return None
        return full if full.is_file() else None

    def warnings(self):
        out = list(self.notes)
        if self.web:
            out.append(f"{self.web} picture(s) are on the internet, not on this computer, so they were left out.")
        if self.missing:
            shown = ", ".join(f'"{m}"' for m in self.missing[:5]) + (" …" if len(self.missing) > 5 else "")
            out.append(f"{len(self.missing)} picture(s) were not found next to the file, so they were left out: "
                       f"{shown}.")
        if self.outside:
            shown = ", ".join(f'"{m}"' for m in self.outside[:5]) + (" …" if len(self.outside) > 5 else "")
            out.append(f"{len(self.outside)} picture(s) are only linked to, outside the file, so they were left "
                       f"out: {shown}.")
        if self.other:
            out.append(f"{self.other} picture(s) are in a format that cannot be converted, so they were left out.")
        if self.damaged:
            out.append(f"{self.damaged} drawing(s) are damaged, empty or have far too many parts, so they were left out.")
        return out + comments_note(self.comments) + self.extras.skipped_note() + fb2_math.formula_note(self.formulas)


# ---------- the page and the book ----------
OWN = "{%s}" % extras_names.K


def xhtml_copy(el, parent=None):
    """A clean XHTML copy of the HTML element el: only known tags and attributes, so the page is always
    well-formed. Unknown tags are left out, their text kept."""
    def clean(value):
        return re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", value or "") or None

    def copy(src, dst):
        if src.text:
            add_text(dst, clean(src.text))
        for child in src:
            fb2_cancel.check()
            name = tag(child)
            if name and NAME.match(name):
                new = etree.SubElement(dst, f"{{{XHTML}}}{name}")
                for key, value in child.attrib.items():
                    local = key.rsplit("}", 1)[-1].lower()
                    if key == OWN_TITLE or key in LIST_ATTRIBUTES and extras_names.lists_wanted():
                        new.set(key, value)
                        continue
                    if key.startswith(OWN) and wanted():  # what the readers of office files know of its look
                        new.set(key, value)
                        continue
                    if key.endswith("}type") or key.lower() == "epub:type":
                        new.set(f"{{{EPUB_NS}}}type", clean(value) or "")
                    elif (local in KEPT_ATTRIBUTES or wanted() and local in LOOK_ATTRIBUTES) and "}" not in key and ":" not in key:
                        new.set(local, clean(value) or "")
                if name == "a" and clean(child.get("name")) and new.get("id") is None:
                    new.set("id", clean(child.get("name")))  # as old pages, and those that Word saves, name a place
                copy(child, new)
                if child.tail:
                    new.tail = clean(child.tail)
            elif name:  # an odd tag: keep what it holds
                copy(child, dst)
                if child.tail:
                    add_tail(dst, clean(child.tail))
            elif child.tail:  # a comment
                add_tail(dst, clean(child.tail))

    def add_text(dst, value):
        if value:
            last = next(reversed(dst), None)  # not len(dst): lxml counts the children one by one
            if last is not None:
                last.tail = (last.tail or "") + value
            else:
                dst.text = (dst.text or "") + value

    add_tail = add_text
    body = etree.Element(f"{{{XHTML}}}body", nsmap={None: XHTML, "epub": EPUB_NS})
    if wanted() and clean(el.get("style")):  # the look of the whole page
        body.set("style", clean(el.get("style")))
    copy(el, body)
    return body


def page_book(src, body, info, pictures, version="", labels=None, kind="file"):
    """(FB2 root, warnings) for a book whose text is the HTML element body: it is written as one page of
    an EPUB book in memory, and that book is read by epub_to_fb2. info holds the title, authors,
    language and other details; pictures is a Pictures with the files the page shows."""
    from epub_to_fb2 import EpubError, epub_book
    from mobi_to_fb2 import Package

    page = xhtml_copy(body)
    if fb2_rules.now().all_spaces:
        extras_names.free_kept(page)
        if kind not in ("web page", "PDF file"):  # several spaces there show as one
            extras_names.keep_spaces(page)
    for img in page.iter(f"{{{XHTML}}}img") if pictures.drawn else ():
        drawn = pictures.drawn.get(img.get("src"))
        if drawn is None:
            continue
        if wanted():
            page_pictures.sized(img, drawn.width, drawn.height)
        if drawn.text and not (img.get("alt") or "").strip():
            img.set("alt", drawn.text)
    html = etree.Element(f"{{{XHTML}}}html", nsmap={None: XHTML, "epub": EPUB_NS})
    head = etree.SubElement(html, f"{{{XHTML}}}head")
    etree.SubElement(head, f"{{{XHTML}}}title").text = info.get("title") or ""
    html.append(page)
    package = Package()
    package.pages.append(("text.xhtml", etree.tostring(html, xml_declaration=True, encoding="utf-8")))
    package.files.update(pictures.files)
    if pictures.css:
        package.files["styles/page.css"] = (pictures.css.encode("utf-8"), "text/css")
    details = {"title": "", "authors": [], "language": "", "publisher": "", "description": "", "date": "",
               "isbn": "", "subjects": []}
    details.update({k: v for k, v in info.items() if v})
    if not details["title"]:
        details["title"] = Path(src).stem
    try:
        root, warnings = epub_book(src, version, labels, data=package.epub(details, info.get("cover")),
                                   document=True, sources=pictures.sources, marked=True,
                                   true_levels=kind not in ("text file", "PDF file"))
    except EpubError as exc:
        raise DocumentError(str(exc).replace("valid EPUB book", f"valid {kind}").replace("EPUB book", kind)) from exc
    if pictures.office and wanted():
        if not info.get("title"):
            root.set(extras_names.NAMELESS, "1")
        if pictures.office == "sum":
            extras_names.settle(root)
        if not extras_names.keeping():
            extras_names.keep_title(root, info.get("title"), info.get("title_look"))
    pictures.extras.attach(root, pictures.files)
    return root, pictures.warnings() + warnings


def read_document(src, data=None):
    """The bytes of src, from data (a file object, for a file inside a zip archive) if given."""
    if data is not None:
        raw = data.read(MAX_DOCUMENT_SIZE + 1)
    else:
        if Path(src).stat().st_size > MAX_DOCUMENT_SIZE:
            raise DocumentError(f"{src} is too large to convert")
        raw = Path(src).read_bytes()
    if len(raw) > MAX_DOCUMENT_SIZE:
        raise DocumentError(f"{src} is too large to convert")
    return raw


# ---------- HTML ----------
def decode_html(raw, chosen="", notes=None):
    """The text of an HTML file: by its byte order mark, the encoding chosen in the settings, its
    <meta charset>, or a guess. Notes about the reading are added to the list notes, if given."""
    if notes is None:
        notes = []
    if chosen or raw.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff")):
        text, _, more = decode_text(raw, chosen)
        notes += more
        return text
    text, _ = by_own_encoding(raw)
    if text is None:
        text, _, more = decode_text(raw)
        notes += more
    return text


def by_own_encoding(raw):
    """(text, encoding) of an HTML file by its <meta charset>; (None, None) if it names none or a wrong one."""
    m = re.search(rb"""<meta[^>]+charset\s*=\s*["']?\s*([\w-]+)""", raw[:8192], re.I)
    if m:
        codec = m.group(1).decode("ascii").lower()
        if codec in ("windows-1252", "iso-8859-1", "latin1", "us-ascii", "ascii"):
            codec = "cp1252"  # what browsers do
        try:
            if fb2_encoding.is_for_books(codec):
                return raw.decode(codec), codec
        except (LookupError, UnicodeDecodeError):
            pass
    return None, None


# Pages may open a tag on every line and never close it, so that thousands stand one inside the other. The parser
# builds at most 2,048 levels (256 without huge_tree) and drops the text after that. Such a page is built by LevelTree
# instead, which leaves out tags beyond MAX_DEPTH and keeps all text. The size of the page is limited before it is
# parsed (MAX_DOCUMENT_SIZE, check_elements).
MAX_DEPTH = 100  # levels of tags kept
MOST_LEVELS = 2048  # a deeper tree is not used: see deeper_than
UNREAD = "A part of the page is too large to be read, so some of its text may be missing."
BLOCKS = {"address", "article", "aside", "blockquote", "caption", "center", "dd", "details", "div", "dl", "dt", "fieldset",
          "figcaption", "figure", "footer", "form", "h1", "h2", "h3", "h4", "h5", "h6", "header", "li", "main", "nav",
          "ol", "p", "pre", "section", "summary", "table", "tbody", "td", "tfoot", "th", "thead", "tr", "ul"}
INNER_BLOCKS = {"caption", "dd", "dt", "li", "tbody", "td", "tfoot", "th", "thead", "tr"}  # only inside a list or table
HOLDERS = {"colgroup", "dl", "ol", "select", "table", "tbody", "tfoot", "thead", "tr", "ul"}  # hold no text themselves
NOT_TEXT = re.compile("[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ud800-\udfff]")
PLAIN_NAME = re.compile(r"[A-Za-z_][\w.-]*$")


class LevelTree:
    """Builds a tree from start, end and data events, as the target of a parser, with at most limit levels (one more
    for pictures and links). All text stays, in its order. A block (paragraph, division, table and so on) deeper than
    that goes to a higher level, so that it stays a paragraph of its own; other tags, such as italics, are left out:
    those further up still hold their text."""

    def __init__(self, limit=MAX_DEPTH, root=None):
        self.limit = limit
        self.root = root  # an empty element to build in, instead of a new one
        self.open = []  # [element that takes what is inside this tag, its level, its last child], for each open tag
        self.base = self.closed = 0  # the tags from base to closed, both excluded, take nothing any more: a block
        # that belongs to them went to base, and what follows it must come after it
        self.place = None  # (element, its last child or None) where the texts in waiting go
        self.waiting = []
        self.left_out = 0

    def top(self):
        last = len(self.open) - 1
        return self.open[self.base] if self.base < last < self.closed else self.open[last]

    def write(self):
        if self.waiting:
            parent, last = self.place
            if last is None:
                parent.text = (parent.text or "") + "".join(self.waiting)
            else:
                last.tail = (last.tail or "") + "".join(self.waiting)
            self.waiting = []

    def add(self, holder, name, attributes, names, level):
        """A new element in that of holder, an entry of self.open; the entry for it, on that level."""
        self.write()
        parent = holder[0]
        try:
            new = etree.SubElement(parent, name, attributes, names)
        except ValueError:  # a name that XML does not allow
            new = etree.SubElement(parent, name if PLAIN_NAME.match(name) else "span",
                                   {k: NOT_TEXT.sub("", v) for k, v in attributes.items() if PLAIN_NAME.match(k)})
        holder[2] = new
        return [new, level, None]

    def start(self, name, attributes, names=None):
        if not self.open:
            if self.root is None:
                self.root = lxml_html.html_parser.makeelement(name)
                self.root.attrib.update({k: NOT_TEXT.sub("", v) for k, v in attributes.items() if PLAIN_NAME.match(k)})
            self.open.append([self.root, 0, None])
            return
        holder = self.top()
        parent, level, _ = holder
        short = name.rsplit("}", 1)[-1].lower()
        if level < self.limit:
            entry = self.add(holder, name, attributes, names, level + 1)
        elif short in BLOCKS:
            base = self.limit * 7 // 10  # up to here each open tag has its own level
            while base > 0 and self.open[base][0].tag.rsplit("}", 1)[-1].lower() in HOLDERS:
                base -= 1
            if short in INNER_BLOCKS:
                name = name[:-len(short)] + "div"
            self.base, self.closed = base, len(self.open)
            entry = self.add(self.open[base], name, attributes, names, self.open[base][1] + 1)
        elif short in ("br", "hr", "img", "image") or short == "a" and parent.tag.rsplit("}", 1)[-1].lower() != "a":
            entry = self.add(holder, name, attributes, names, level)
        else:
            self.left_out += 1
            entry = holder  # what is inside goes to the tag around it
        self.closed = min(self.closed, len(self.open))
        self.open.append(entry)

    def end(self, name=None):
        if len(self.open) > 1:
            self.open.pop()

    def data(self, text):
        if not self.open:
            return
        parent, _, last = self.top()
        if self.place is None or self.place[0] is not parent or self.place[1] is not last:
            self.write()
            self.place = parent, last
        self.waiting.append(NOT_TEXT.sub("", text))

    def keep(self, node):
        """Take in a comment or the like as it is."""
        self.write()
        node.tail = None
        holder = self.top()
        holder[0].append(node)
        holder[2] = node

    def close(self):
        self.write()
        return self.root


# The next <dd> or <dt> ends the one before it, as in browsers. The parser would nest them, one inside the other,
# in old pages that start every paragraph with <dd>.
DD_PARTS = re.compile(r"<!--.*?(?:-->|$)|<(script|style|textarea|title)\b.*?(?:</\1\s*>|$)"
                      r"|<(/?)(dd|dt|dl|ul|ol|li|table|tr|td|th|blockquote|center|section|article|i|b|em|strong)"
                      r"(?=[\s/>])[^<>]*>", re.I | re.S)


def end_descriptions(text):
    """The HTML text with the </dd> and </dt> that were left out before the next <dd> or <dt>. Italic and bold that
    are still open there go on in the next one."""
    if not re.search(r"<d[dt][\s>]", text, re.I):
        return text
    parts, at = [], 0
    stack = [("", [])]  # the open tags that hold others, each with the italic and bold opened in it
    count = Counter()  # how many of each name are in stack
    for found in DD_PARTS.finditer(text):
        if not found.group(3):
            continue
        name, closing, looks = found.group(3).lower(), found.group(2), stack[-1][1]
        if name in ("i", "b", "em", "strong"):
            if closing and name in looks:
                looks.remove(name)
            elif not closing and name not in looks:
                looks.append(name)
        elif closing:
            while count[name]:
                last = stack.pop()[0]
                count[last] -= 1
                if last == name:
                    break
        else:
            go_on = []
            if name in ("dd", "dt") and stack[-1][0] in ("dd", "dt"):
                last, go_on = stack.pop()
                count[last] -= 1
                parts += [text[at:found.start()], *(f"</{look}>" for look in reversed(go_on)), f"</{last}>",
                          found.group(), *(f"<{look}>" for look in go_on)]
                at = found.end()
            stack.append((name, go_on))
            count[name] += 1
    return "".join(parts) + text[at:]


def parse_html(text, notes=None, label="The page", counter=None):
    """The HTML text, parsed leniently. Problems that lose text are added to the list notes, if given. counter: see
    check_attributes."""
    text = re.sub(r"^\s*<\?xml[^>]*\?>", "", text)  # lxml refuses a declaration in a str
    check_attributes(text, label, counter)
    text = end_descriptions(text)
    parser = lxml_html.HTMLParser(remove_comments=True, remove_pis=True, huge_tree=True)
    try:
        root = lxml_html.document_fromstring(text or "<p></p>", parser=parser)
    except (etree.ParserError, ValueError):
        root = lxml_html.document_fromstring("<p></p>")
    if cut_short(parser) or deeper_than(root, MOST_LEVELS):
        parser = etree.HTMLParser(target=LevelTree(), huge_tree=True)
        root = etree.fromstring(text, parser)
        if notes is not None and cut_short(parser):
            notes.append(UNREAD)
    flatten_deep(root)
    free_table_text(root)
    return root


def cut_short(parser):
    """True if the parser stopped at one of its limits, so that text is missing."""
    return any(e.type_name == "ERR_RESOURCE_LIMIT" or "depth" in e.message.lower() for e in parser.error_log)


def deeper_than(root, limit):
    """True if the tree has more than limit levels below its root. Looks no further than that: some versions of the
    parser build a tree of any depth, and going through one of 300,000 levels element by element takes hours."""
    level = 0
    for event, _ in etree.iterwalk(root, events=("start", "end")):
        level += 1 if event == "start" else -1
        if level - 1 > limit:
            return True
    return False


def shorten_looks(root):
    """Cut style and class attributes of a senseless length."""
    for el in root.iter(etree.Element):
        for name in ("style", "class"):
            value = el.get(name)
            if value and len(value) > MAX_LOOK:
                el.set(name, value[:MAX_LOOK])


def flatten_deep(root, limit=MAX_DEPTH):
    """Build the tree again with at most limit levels if it has more (see LevelTree): the reading and writing of a book
    go down level by level, and books are never that deep on purpose. Returns the number of tags left out."""
    shorten_looks(root)
    if not deeper_than(root, limit):
        return 0
    tree = LevelTree(limit, root)
    children, text = list(root), root.text
    del root[:]
    root.text = None
    tree.start(root.tag, {})
    if text:
        tree.data(text)
    for child in children:
        tail = child.tail  # iterwalk does not give it for the element it starts with
        if isinstance(child.tag, str):
            for event, el in etree.iterwalk(child, events=("start", "end", "comment", "pi")):
                if event == "start":
                    tree.start(el.tag, dict(el.attrib), el.nsmap)
                    if el.text:
                        tree.data(el.text)
                    continue
                if event == "end":
                    tree.end()
                else:
                    tree.keep(copy.copy(el))
                if el is not child and el.tail:
                    tree.data(el.tail)
        else:
            tree.keep(child)
        if tail:
            tree.data(tail)
    tree.close()
    return tree.left_out


def unwrap(el):
    """Take away the tag el; its text, children and tail stay in its place."""
    parent, tail = el.getparent(), el.tail or ""
    el.tail = None

    def add(text, last):
        if last is not None:
            last.tail = (last.tail or "") + text
        else:
            parent.text = (parent.text or "") + text
    add(el.text or "", el.getprevious())
    for child in list(el):
        end, child.tail = child.tail, None
        el.addprevious(child)
        child.tail = end
    add(tail, el.getprevious())
    parent.remove(el)


TABLE_PARTS = {"table": {"caption", "colgroup", "col", "thead", "tbody", "tfoot", "tr", "td", "th"},
               "tr": {"td", "th"}, **dict.fromkeys(("thead", "tbody", "tfoot"), {"tr", "td", "th"})}


def free_table_text(root):
    """Text that stands in a table but in none of its cells goes before the table, and cells without a row get one, as
    browsers show them."""
    def name(el):
        return el.tag.rsplit("}", 1)[-1].lower() if isinstance(el.tag, str) else ""

    def has_content(el):
        return any(text.strip() for text in el.itertext()) or any(name(e) == "img" for e in el.iter())

    cells = ("tr", "td", "th")
    for el in list(root.iter()):  # a <form> or <font> around rows: the rows stay, the tag goes
        parent = el.getparent()
        if parent is not None and name(parent) in TABLE_PARTS and name(el) not in ("", "table", *TABLE_PARTS, *cells) \
                and any(name(e) in cells for e in el.iter()):
            unwrap(el)
    for table in [el for el in root.iter() if name(el) == "table"]:
        if table.getparent() is None or not has_content(table):
            continue
        aside = None  # the element before the table that takes the text

        def move(text=None, el=None):
            nonlocal aside
            if el is not None and name(el) == "table":  # one inside the other without a cell
                el.tail = None
                table.addprevious(el)
                aside = None
                return
            if aside is None:
                aside = table.makeelement(table.tag[:-len("table")] + "div")
                table.addprevious(aside)
            if el is not None:
                el.tail = None
                aside.append(el)
            elif len(aside):
                aside[-1].tail = (aside[-1].tail or "") + text
            else:
                aside.text = (aside.text or "") + text

        def look(part):
            if part.text and part.text.strip():
                move(part.text)
                part.text = None
            row = None  # for cells without one
            for child in list(part):
                tail, short = child.tail, name(child)
                if short in ("td", "th") and name(part) != "tr":
                    if row is None:
                        row = part.makeelement(part.tag[:-len(name(part))] + "tr")
                        child.addprevious(row)
                    child.tail = None
                    row.append(child)
                elif short:
                    row = None
                if short in TABLE_PARTS and short != "table":
                    look(child)
                elif short == "table" or short and short not in TABLE_PARTS[name(part)] | {"script", "style"} and has_content(child):
                    move(el=child)
                elif tail and tail.strip():
                    child.tail = None
                if tail and tail.strip():
                    move(tail)
        look(table)


def meta(root, *names):
    for el in root.iter("meta"):
        if (el.get("name") or el.get("property") or "").lower() in names and (el.get("content") or "").strip():
            return " ".join(el.get("content").split())
    return ""


def hidden(el):
    style = (el.get("style") or "").replace(" ", "").lower()
    return el.get("hidden") is not None or "display:none" in style or "visibility:hidden" in style or \
        el.get("aria-hidden") == "true" and not text_of(el)


def is_only_fields(form):
    """True for a form to fill in, such as a search line. Some pages stand in a form as a whole."""
    return len(text_of(form)) < FORM_TEXT and next(form.iter("p", *HEADINGS), None) is None


def remove(el):
    """Take el out of the tree, keeping its tail text."""
    parent = el.getparent()
    if parent is None:
        return
    if el.tail:
        prev = el.getprevious()
        if prev is not None:
            prev.tail = (prev.tail or "") + el.tail
        else:
            parent.text = (parent.text or "") + el.tail
    parent.remove(el)


def running_text(root, without=None, everywhere=False):
    """How many letters of running text root holds: passages of some length that are not mostly links, as opposed
    to the short lines and links of menus. The element without is not counted, nor, unless everywhere is set, is
    what stands in a header, footer or side column inside root."""
    total = 0
    passages = [[0, 0]]  # for each open block: its letters, and those of them in links
    links = skipped = 0

    def add(text):
        if text and not skipped:
            letters = len("".join(text.split()))
            passages[-1][0] += letters
            if links:
                passages[-1][1] += letters

    def close():
        letters, linked = passages.pop()
        return letters if letters >= PASSAGE and linked < 0.4 * letters else 0

    for event, el in etree.iterwalk(root, events=("start", "end", "comment", "pi")):
        name = tag(el) if isinstance(el.tag, str) else ""
        aside = el is not root and (el is without or not everywhere and name in ("header", "footer", "aside"))
        if event == "start":
            skipped += aside
            links += name == "a"
            if name in BLOCKS:
                passages.append([0, 0])
            add(el.text)
            continue
        if event == "end":
            if name in BLOCKS:
                total += close()
            links -= name == "a"
            skipped -= aside
        if el is not root:
            add(el.tail)
    return total + close()


def is_most(inside, beside):
    """True if a part of a page with inside letters is most of it, with beside letters of running text around it."""
    return beside <= max(FEW, BESIDE * inside)


def main_part(body):
    """The article of a web page, when the page marks it as such and it holds most of the text."""
    total = len(text_of(body)) or 1
    candidates = [[el for el in body.iter(name) if not any(tag(a) == name for a in el.iterancestors())]
                  for name in ("article", "main")]
    candidates.append([el for el in body.iter() if isinstance(el.tag, str) and el.get("role") == "main"])
    for found in candidates:
        inside = len(text_of(found[0])) if len(found) == 1 else 0
        if inside >= 0.3 * total and inside and is_most(inside, running_text(body, found[0])):
            return found[0]
    return None


def leave_out_menus(body):
    """Take the menus out of a web page. One that holds much of the page's text is no menu, or was never closed.
    Returns how many letters of running text went with them."""
    menus = [el for el in body.iter("nav") if not any(tag(a) == "nav" for a in el.iterancestors())]
    if not menus:
        return 0
    lost = 0
    letters = len(text_of(body))
    for el in menus:
        inside, running = len(text_of(el)), running_text(el)
        if inside > 0.8 * letters or not is_most(letters - inside, running):
            for part in [el, *el.iter("nav")]:
                part.tag = "div"
        else:
            lost += running
            if any(is_toc_list(child) for child in el.iter("ul", "ol")):
                extras_names.tell(extras_names.CONTENTS)
            remove(el)
    return lost


def is_toc_list(el):
    """True for a list whose entries are only links within the book: a table of contents."""
    if tag(el) not in ("ul", "ol"):
        return False
    links = [a for a in el.iter("a") if (a.get("href") or "").startswith("#")]
    if len(links) < 2:
        return False
    def letters(e):  # spaces left out, so that the room between short entries ("I", "II") does not count
        return len("".join(text_of(e).split()))
    linked = sum(letters(a) for a in links)
    return linked >= 0.9 * letters(el)


def listed_titles(body, contents):
    """Make headings of the paragraphs that the list contents, a table of contents, names, where they are none."""
    places = {}
    for el in body.iter():
        for name in (el.get("id"), el.get("name") if tag(el) == "a" else None) if isinstance(el.tag, str) else ():
            if name:
                places.setdefault(name, el)

    def letters(text):
        return "".join(c for c in text.lower() if c.isalnum())

    def alike(one, other):  # "Tredie akt" in the list can be "TREDJE AKT." over the text
        return one == other or len(other) > 5 and SequenceMatcher(None, one, other, autojunk=False).ratio() > 0.8

    def inner(el):  # has other paragraphs in it
        return any(tag(c) in ("p", "div", "section", "table", "ul", "ol", "blockquote", *HEADINGS)
                   for c in el.iterdescendants() if isinstance(c.tag, str))

    for a in contents.iter("a"):
        el = places.get((a.get("href") or "").removeprefix("#"))
        if el is None or not letters(text_of(a)):
            continue
        while el is not None and tag(el) not in ("p", "div", "section", *HEADINGS):
            el = el.getparent()
        if el is not None and tag(el) in ("div", "section") and inner(el):  # the whole chapter: take its first line
            el = next((c for c in el.iterdescendants()
                       if tag(c) in ("p", "div", *HEADINGS) and not inner(c) and text_of(c)), None)
        if el is None or tag(el) not in ("p", "div") or inner(el) or len(text_of(el)) > 200 or \
                not alike(letters(text_of(el)), letters(text_of(a))) or \
                any(tag(b) in (*HEADINGS, "table", "li", "blockquote") for b in el.iterancestors()):
            continue
        depth = sum(1 for b in a.iterancestors()
                    if tag(b) in ("ul", "ol") and (b is contents or contents in b.iterancestors()))
        el.tag = HEADINGS[min(depth, 6) - 1]


def is_name_line(el):
    """A paragraph in bold only (the authors under the title in the program's own Markdown files)."""
    if tag(el) != "p" or len(el) != 1 or tag(el[0]) not in ("strong", "b"):
        return False
    return not (el.text or "").strip() and not (el[0].tail or "").strip() and 0 < len(text_of(el)) <= 200


def heads_a_list(el):
    """Whether el, which follows a line in bold, is a list or a table that the line is the heading of ("New", "Fixed") and
    not the names of the authors. A table of contents is no such list."""
    if tag(el) == "table":
        return True
    return tag(el) in ("ul", "ol") and not any((a.get("href") or "").startswith("#") for a in el.iter("a"))


def heading_lines(el):
    """The lines of a heading, split at its line breaks."""
    lines, current = [], [el.text or ""]
    for child in el:
        if tag(child) == "br":
            lines.append("".join(current))
            current = [child.tail or ""]
        else:
            current.append("".join(child.itertext()) + (child.tail or ""))
    lines.append("".join(current))
    return [" ".join(line.split()) for line in lines if line.strip()]


def leading_picture(body):
    """The first element of the body if it is nothing but a picture (a cover)."""
    for el in body:
        if not isinstance(el.tag, str):
            continue
        if text_of(el):
            return None
        imgs = [i for i in el.iter("img")] if tag(el) != "img" else [el]
        return el if len(imgs) == 1 and not imgs[0].get("data-konvertum-beside") else None  # that one stands beside the text
    return None


def settle_code(body):
    """Mark the program code in a file of a word processor, known by its typewriter font, so that its spaces stay."""
    if extras_names.only_code(body):
        etree.strip_tags(body, "code")
    for el in body.iter("code"):
        el.set("style", "white-space: pre-wrap")


def leave_out_contents_heading(body):
    """The lines of a table of contents were left out by the reader of the document: its heading goes with them. Gives
    what followed the heading (True if nothing did), or None if there was none."""
    lone = next((el for el in body if tag(el) in HEADINGS + ("p",) and text_of(el).lower().strip(" :") in TOC_TITLES), None) \
        if extras_names.told(extras_names.CONTENTS) else None
    if lone is None or lone.find(".//img") is not None:
        return None
    following = lone.getnext()
    remove(lone)
    return True if following is None else following


def tidy(body, info, pictures, stem="", office=False):
    """Prepare the body of a web page or Markdown text: leave out what is not text, find the title,
    authors and cover, and fetch the pictures. office: it was made from the file of a word processor, which says itself
    what its title is."""
    keeping = extras_names.keeping()  # then the title and the authors stay in the text
    pictures.formulas += fb2_math.write_out(body)
    # First what is left out by its kind alone, all at once: taking many thousands of scripts out
    # one by one takes time that grows with the square of their number.
    etree.strip_elements(body, *DROPPED, with_tail=False)
    for el in body.iter():  # the texts around what was taken out become one text, which is read much more quickly
        if el.text:
            el.text = el.text
        if el.tail:
            el.tail = el.tail
    for el in list(body.iter()):
        fb2_cancel.check()
        if not isinstance(el.tag, str):
            if el.getparent() is not None:
                remove(el)
            continue
        if el.getparent() is None:
            continue
        if tag(el) in DROPPED or hidden(el) or tag(el) == "form" and is_only_fields(el):
            remove(el)
        elif tag(el) in ("menu", "dir"):
            el.tag = "ul"
    lost = leave_out_menus(body)
    part = main_part(body)
    if part is not None:
        lost += running_text(body, part, everywhere=True)
    if lost >= TOLD:
        pictures.notes.append(PART_ONLY)
    if part is not None:
        for el in list(body):
            if el is not part:
                body.remove(el)  # with the text behind it
        if part.getparent() is not body:
            body.append(part)
        part.tail = None
        body.text = part.text  # the article's content takes the place of the page's
        for child in list(part):
            part.addprevious(child)
        body.remove(part)

    headless = leave_out_contents_heading(body) if office else None  # else it could be taken for the name of the author
    # The program's own pages: <div class="cover">, <h1 class="book-title">, <p class="authors">.
    for div in list(body.iter("div")) if not extras_names.keeps_first_picture() else ():
        if "cover" in words(div.get("class")) and div.find(".//img") is not None and not text_of(div):
            info["cover_src"] = div.find(".//img").get("src")
            remove(div)
            break
    for h in body.iter(*HEADINGS):  # headings are bold anyway
        etree.strip_tags(h, "strong", "b")
    top = [el for el in body if isinstance(el.tag, str)]
    if top and tag(top[0]) == "header" and top[0].find(".//h1") is not None:
        # A title block, as Pandoc writes it: <h1 class="title">, <p class="author">, an abstract.
        block = top[0]
        info["title"] = text_of(block.find(".//h1"))
        if keeping:
            block.find(".//h1").set(OWN_TITLE, "1")
        names = [text_of(p) for p in block.iter() if "author" in words(p.get("class"))]
        if names:
            info["authors"] = [n for line in names for n in split_names(line)]
        abstract = next((d for d in block.iter() if "abstract" in words(d.get("class"))), None)
        if abstract is not None and not info.get("description"):
            names = [d for d in abstract.iter() if "abstract-title" in words(d.get("class"))]
            if keeping:
                info["description"] = text_of(abstract).removeprefix(" ".join(map(text_of, names))).strip()
            else:
                for t in names:
                    remove(t)
                info["description"] = text_of(abstract)
        if not keeping:
            remove(block)
        top = [] if keeping else top[1:]
    cover = leading_picture(body)
    start = 1 if cover is not None else 0
    first = top[start] if len(top) > start else None
    second = top[start + 1] if len(top) > start + 1 else None
    if first is not None and tag(first) == "h1":
        lines = heading_lines(first)
        known = {k.lower() for k in (info.get("title"), stem) if k}
        if len(lines) == 1:  # "Author Name Title" in one line, as word processors join a title page
            for k in known:
                low = lines[0].lower()
                if low != k and (low.endswith(" " + k) or low.startswith(k + " ")):
                    rest = lines[0][:len(low) - len(k)] if low.endswith(" " + k) else lines[0][len(k):]
                    if looks_like_names(rest.strip()):
                        title = lines[0][len(rest):] if low.endswith(" " + k) else lines[0][:len(k)]
                        lines = [rest.strip(), title.strip()] if low.endswith(" " + k) else [title.strip(), rest.strip()]
                        break
        third = top[start + 2] if len(top) > start + 2 else None
        named = second is not None and is_name_line(second) and not heads_a_list(third) and second is not headless
        h1s = list(body.iter("h1"))
        empty = second is not None and (tag(second) == "h1" or is_toc_list(second))
        if (empty or "book-title" in words(first.get("class")) or named or len(h1s) == 1 and next(body.iter("h2", "h3"), None) is not None
                or len(lines) > 1 and any(line.lower() in known for line in lines)
                or len(lines) > 1 and looks_like_names(lines[0]) and not looks_like_names(lines[-1])
                and not any(tag(el) == "h1" for el in top[start + 1:start + 2])):
            # A title heading of its own: the program's own title, an h1 with the authors under it or
            # with nothing under it, the only h1 above h2 chapters, or a heading of the authors' names
            # and the title.
            title = next((line for line in lines if line.lower() in known), None)
            if title is None:
                title = " ".join(line for line in lines if not looks_like_names(line)) or " ".join(lines)
            authors = [n for line in lines if line != title and looks_like_names(line) for n in split_names(line)]
            if named or second is not None and "authors" in words(second.get("class")):
                authors += split_names(text_of(second))
                if not keeping:
                    remove(second)
            info["title"] = title
            if authors and not info.get("authors"):
                info["authors"] = authors
            info["title_look"] = first.get(extras_names.STYLE)
            if not keeping:
                remove(first)
            elif not office or "book-title" in words(first.get("class")):
                first.set(OWN_TITLE, "1")
            if cover is not None and not extras_names.keeps_first_picture():
                img = cover if tag(cover) == "img" else cover.find(".//img")
                info["cover_src"] = img.get("src")
                remove(cover)

    # Links back from a note to its place in the text: arrows only.
    for a in list(body.iter("a")):
        if (a.get("href") or "").startswith("#") and text_of(a) in ("↩", "↩︎", "↑", "^", "⤴", "[↑]", "⮌"):
            remove(a)

    # Tables of contents (lists of links within the page), with their heading.
    for el in list(body.iter("ul", "ol")):
        if el.getparent() is None or not is_toc_list(el):
            continue
        prev = el.getprevious()
        if prev is not None and tag(prev) in HEADINGS and text_of(prev).lower().strip(":") in TOC_TITLES:
            remove(prev)
        if not any(tag(a) in ("ul", "ol") and is_toc_list(a) for a in el.iterancestors()):
            listed_titles(body, el)
            extras_names.tell(extras_names.CONTENTS)
            remove(el)

    if office and headless is None:
        leave_out_contents_heading(body)

    # A "Notes" heading over nothing but the notes: the notes are found by their links.
    for h in list(body.iter(*HEADINGS)):
        if text_of(h).lower() in NOTE_TITLES:
            rest = []
            sib = h.getnext()
            while sib is not None and tag(sib) not in HEADINGS:
                rest.append(sib)
                sib = sib.getnext()
            if rest and all(tag(r) in ("aside", "div", "ol", "hr", "section") and
                            (r.get("id") or r.find(".//*[@id]") is not None or tag(r) == "hr") for r in rest):
                remove(h)

    # Pictures.
    for img in list(body.iter("img")):
        src = (img.get("src") or "").strip()
        name = pictures.load(src) if src else None
        if name is None:
            remove(img)
        else:
            img.set("src", name)
    if info.get("cover_src"):
        info["cover"] = pictures.load(info.pop("cover_src").strip())
    return body


def own_tags(body):
    """Read the tags that a site has made up, such as <z> for a paragraph and <v> for a line of verse, by the way they
    are used: one that stands on lines of its own in the page's source holds a paragraph, one that stands in the middle
    of a sentence is a part of it. Without this, a whole chapter becomes one paragraph."""
    found = {}  # tag -> its elements with text
    for el in body.iter():
        name = tag(el)
        if name and NAME.match(name) and name not in HTML_TAGS and name not in MATH_TAGS:
            if any(tag(a) == "math" for a in el.iterancestors()):
                continue
            found.setdefault(name, []).append(el)

    def empty(el):
        return not isinstance(el.tag, str) or \
            len(el) == 0 and not (el.text or "").strip() and tag(el) not in ("br", "img", "hr")

    def alone(el):
        """True if nothing but a new line, the edge of the parent or another tag stands before and behind el."""
        after = el.tail or ""
        following = el.getnext()
        while following is not None and not after.strip() and empty(following):
            after += following.tail or ""
            following = following.getnext()
        before = ""
        previous = el.getprevious()
        while previous is not None and empty(previous):
            before = (previous.tail or "") + before
            previous = previous.getprevious()
        before = (previous.tail if previous is not None else el.getparent().text) or before
        if after.strip() and "\n" not in after[:len(after) - len(after.lstrip())]:
            return False
        return not before.strip() or "\n" in before[len(before.rstrip()):]

    blocks = set()
    for name, elements in found.items():
        full = [el for el in elements if text_of(el)]
        standing = sum(1 for el in full if alone(el) and tag(el.getparent()) not in (*HEADINGS, "p", "li", "td", "a"))
        if full and standing >= 0.8 * len(full):
            blocks.update(full)
    if not blocks:
        return
    holders = set()  # the elements around a block
    for el in body.iter():
        if el in blocks or tag(el) in BLOCK_TAGS:
            around = el.getparent()
            while around is not None and around not in holders:
                holders.add(around)
                around = around.getparent()
    own = {el for elements in found.values() for el in elements}
    for el in list(body.iter()):
        if el in blocks and el not in holders:
            if tag(el) in VERSE_TAGS:
                el.set("class", "v")
            el.tag = "p"
        elif el in holders and (el in own or tag(el) == "span"):
            verse = [c for c in el if not empty(c)]
            if verse and all(c in blocks and tag(c) in VERSE_TAGS for c in verse) and not (el.text or "").strip():
                el.set("class", "stanza")
            el.tag = "div"


def typed_pages(body, text, label):
    """Make paragraphs of a page that is a plain text inside <pre>, as old libraries on the internet keep their books:
    every line was one of the typed page, so that a book would become a few paragraphs of thousands of lines."""
    import txt_to_fb2

    opened = len(re.findall(r"<pre\b", text, re.I))
    if not opened:
        return
    # A <pre> that is not closed goes on to the end of the page, also where the parser ends it at the next block.
    left_open = opened > len(re.findall(r"</pre\b", text, re.I))
    pages = [el for el in body if tag(el) == "pre"]
    paged = len(pages) > 2 and not left_open and all(tag(el) in ("pre", "hr", "br", *DROPPED) for el in body)  # typed page by page
    if not left_open and not paged and not all(tag(el) in ("pre", *DROPPED) for el in body):
        return
    own = [el for el in [body, *body.iter("pre", "ul", "div", "center")]
           if el is body or tag(el) != "ul" or el.find("li") is None]
    pieces = []  # (element, "text" or "tail") of the texts that stand in no block of their own
    for el in own:
        pieces += [(el, "text")] + [(child, "tail") for child in el]
    loose = "".join(getattr(el, side) or "" for el, side in pieces)
    if len(loose.split()) < MIN_TYPED or len(loose) < 0.6 * len(text_of(body)):
        return
    if paged:
        loose = "\f".join("".join(el.itertext()) for el in pages)
    lines = txt_to_fb2.read_lines(loose, zip_limits.ElementBudget(label))
    style = txt_to_fb2.layout(lines)
    if style == "line" and not left_open:
        return  # a listing or the like, whose lines stay as they are
    headings = sum(1 for _ in body.iter(*HEADINGS)) > 2  # the page has its own
    for el in own:
        split_typed(el, style, headings, paged, txt_to_fb2.reach_of(lines))
    if paged:
        join_pages(pages, Counter(plain(line) for line in loose.replace("\f", "\n").split("\n")) - Counter(plain(x.text) for x in lines))
    if headings or sum(1 for _ in body.iter(*HEADINGS)) > 2:
        return
    typed = SimpleNamespace(lines=lines)
    numbered = txt_to_fb2.TextBook.numbered_headings(typed, 0) or txt_to_fb2.TextBook.listed_headings(typed, 0)
    named = {plain(lines[n].text): level for n, level in numbered.items()}  # "2.1 Scope", as in old reports
    for p in list(body.iter("p")) if named else ():
        level = named.pop(plain("".join(p.itertext())), None)
        if level:
            p.tag = f"h{level}"


def plain(text):
    return " ".join(text.split())


def join_pages(pages, gone):
    """Take the lines at the top and foot of each typed page away, such as "Report 12  May 1998", and join the paragraphs
    that go on over a page. gone: how often each line that belongs to the pages occurs."""
    last = None  # the paragraph at the foot of the page before
    for page in pages:
        for order in (list(page), list(page)[::-1]):
            for p in order:
                line = plain("".join(p.itertext()))
                if line:
                    if tag(p) == "p" and gone.get(line, 0) > 0:
                        gone[line] -= 1
                        marks = [el for el in p.iter() if el.get("id") or el.get("name")]
                        if marks:  # links can lead here
                            p.text = None
                            for el in list(p):
                                p.remove(el)
                            etree.SubElement(p, "span", id=marks[0].get("id") or marks[0].get("name"))
                        else:
                            page.remove(p)
                    break
        full = [p for p in page if text_of(p)]
        if last is not None and full and tag(last) == tag(full[0]) == "p" and text_of(full[0])[:1].islower() and \
                not text_of(last).endswith((".", "!", "?", ":")):
            first = full[0]
            words_of = (first.text or "").lstrip()
            if not words_of or not join_broken(last, words_of):
                words_of = " " + words_of
            if len(last):
                last[-1].tail = (last[-1].tail or "") + words_of
            else:
                last.text = (last.text or "") + words_of
            for el in list(first):
                last.append(el)
            page.remove(first)
            full = full[1:] or [last]
        last = full[-1] if full else last


def join_broken(par, following):
    """Take away the hyphen of a word broken at the end of the line, if the line after it goes on with a small letter."""
    last = par[-1] if len(par) else None
    text = (par.text if last is None else last.tail) or ""
    if not following[0].islower() or not re.search(r"[^\W\d_]-$", text.rstrip()):
        return False
    text = text.rstrip()[:-1]
    if last is None:
        par.text = text
    else:
        last.tail = text
    return True


def split_typed(el, style, headings, paged, reach):
    """Put the lines of text in el, with what stands in them, into paragraphs. paged: the page is a report typed page by
    page; reach: where its long lines end."""
    import txt_to_fb2
    from epub_to_fb2 import BLOCKS

    children = list(el)
    content = [el.text or ""]
    for child in children:
        content += [child, child.tail or ""]
        child.tail = None
        el.remove(child)
    el.text = None
    if tag(el) == "pre":
        el.tag = "div"
    last = None  # the last whole line
    par, blank = None, True  # the paragraph being written; whether an empty line came before

    def add(text):
        last = par[-1] if len(par) else None
        if last is None:
            par.text = (par.text or "") + text
        else:
            last.tail = (last.tail or "") + text

    def begin():
        return etree.SubElement(el, "p")

    for piece in content:
        if not isinstance(piece, str):
            if tag(piece) in BLOCKS:
                el.append(piece)
                par, blank = None, True
            else:
                par = begin() if par is None else par
                par.append(piece)
                if last:
                    last.text += text_of(piece)
                blank = False
            continue
        fb2_cancel.check()
        for number, line in enumerate(piece.replace("\r\n", "\n").replace("\r", "\n").expandtabs(4).split("\n")):
            words_of = line.strip()
            if not words_of:
                if number and par is not None and number < piece.count("\n"):
                    par, blank = None, True
                elif line and par is not None:
                    add(" ")
                continue
            if number:  # not the rest of a line that began before an element
                indent = len(line) - len(line.lstrip())
                typed = txt_to_fb2.Line(words_of, " " * indent)
                typed.blank_before = typed.blank_after = 1 if blank else 0
                before, last = last, typed
                kind = None if headings else txt_to_fb2.heading_kind(typed, 0)
                if kind:
                    etree.SubElement(el, f"h{kind + 1}").text = words_of
                    par, blank = None, True
                    continue
                if par is None or blank or style == "line" or indent >= 2 and (style == "indent" or not paged) or \
                        style == "set in" and before is not None and txt_to_fb2.ends_early(before, words_of, reach):
                    par = begin()
                elif not join_broken(par, words_of):
                    add(" ")
            else:
                if par is None:
                    par = begin()
                if last:
                    last.text += line.rstrip()
            add(line.lstrip() if number else line)
            blank = False
    for p in list(el.iterchildren("p")):
        if not text_of(p) and p.find(".//img") is None and p.find(".//*[@id]") is None and p.find(".//a[@name]") is None:
            remove(p)


GUTENBERG = re.compile(r"^(?:The )?Project Gutenberg(?:'s|’s)? (?:(?:e-?book|e-?text) of )?|"
                       r"\W*(?:A |The )?Project Gutenberg(?: e-?book| e-?text)?\W*$", re.I)


def html_details(root, src):
    lang = (root.get("lang") or root.get("xml:lang") or "").strip()
    title_el = root.find(".//title")
    title = text_of(title_el) if title_el is not None else ""
    authors = []
    if "Project Gutenberg" in title:  # "The Project Gutenberg eBook of <title>, by <author>"
        title = GUTENBERG.sub("", title).strip(" .|—-")
        found = re.match(r"(.+?),? (?:by|par|von|por|di|door|af|av) ([^,]+)$", title)
        if found and looks_like_names(found.group(2)):
            title, authors = found.group(1), split_names(found.group(2))
    for el in root.iter("meta"):
        if (el.get("name") or el.get("property") or "").lower() in ("author", "dc.creator", "book:author") and \
                (el.get("content") or "").strip():
            authors += [a for a in split_names(" ".join(el.get("content").split())) if a not in authors]
    return {
        "title": title,
        "authors": authors,
        "language": lang or meta(root, "language", "dc.language", "content-language"),
        "description": meta(root, "description", "dc.description", "og:description"),
        "subjects": [k.strip() for k in meta(root, "keywords").split(",") if k.strip()][:20],
        "publisher": meta(root, "publisher", "dc.publisher"),
        "date": meta(root, "date", "dc.date", "article:published_time")[:10],
    }


CODE_RULE = re.compile(r"\b(?:code|kbd|samp|tt)\s*\{[^{}]*\}", re.I)


def html_book(src, version="", labels=None, data=None, beside=None):
    """(FB2 root, warnings) for the web page src (.html, .htm, .xhtml). beside: a function that gives the data of the picture
    with this address, or None, for a page that is stored together with its pictures."""
    raw = read_document(src, data)
    check_elements(raw, src)
    notes = []
    text = decode_html(raw, fb2_encoding.chosen(), notes)
    check_elements(text, src)  # once more: some encodings write "<" as another byte
    root = parse_html(text, notes, src)
    info = html_details(root, src)
    body = root.find("body")
    if body is None:
        body = root
    pictures = Pictures(None if data is not None else Path(src).parent)
    styles = "\n".join(style.text or "" for style in root.iter("style") if tag(style.getparent()) != "svg")[:MAX_STYLES]
    # An FB2 file cannot hold looks, but it can hold the spaces of program code.
    pictures.css = styles if wanted() else "\n".join(CODE_RULE.findall(styles))
    for img in body.iter("img") if beside is not None else ():
        address = (img.get("src") or "").strip()
        found = beside(address) if address and address not in pictures.by_source else None
        if found:
            pictures.by_source[address] = pictures.add(found, posixpath.basename(address))
    page_pictures.prepare(body, lambda data: pictures.add(data, load=pictures.beside("")), styles=styles, web=True)
    typed_pages(body, text, src)
    own_tags(body)
    tidy(body, info, pictures, Path(src).stem)
    if not text_of(body) and not pictures.files:
        raise DocumentError(f"{src} has no text to convert.")
    root, warnings = page_book(src, body, info, pictures, version, labels, "web page")
    return root, notes + warnings


# ---------- Markdown ----------
FRONT_MATTER = re.compile(r"^---[ \t]*\r?\n(.*?)\r?\n(?:---|\.\.\.)[ \t]*(?:\r?\n|$)", re.S)


def front_matter(text):
    """(details, rest of the text) from a YAML block at the start, as Pandoc and many editors write it."""
    m = FRONT_MATTER.match(text)
    if not m:
        return {}, text
    info = {}
    key = None
    for line in m.group(1).splitlines():
        item = re.match(r"^\s*-\s+(.*)$", line)
        if item and key == "author":
            info.setdefault("authors", []).append(item.group(1).strip().strip("'\""))
            continue
        pair = re.match(r"^([A-Za-z_-]+)\s*:\s*(.*)$", line)
        if not pair:
            continue
        key, value = pair.group(1).lower(), pair.group(2).strip().strip("'\"")
        if key in ("author", "authors", "creator"):
            key = "author"
            if value.startswith("["):
                info["authors"] = [v.strip().strip("'\"") for v in value.strip("[]").split(",") if v.strip()]
            elif value:
                info["authors"] = split_names(value)
        elif key in ("title", "lang", "language", "description", "date", "publisher") and value:
            info[{"lang": "language"}.get(key, key)] = value
    return info, text[m.end():]


def heading_anchor(text, separator="-"):
    """The anchor of a heading, as GitHub, VS Code, Pandoc and this program's own Markdown files make it."""
    return re.sub(r"[^\w\- ]", "", text.strip().lower()).replace(" ", separator)


def check_markdown_size(text, label):
    """Refuse a Markdown text that could make more than MAX_ELEMENTS elements, before the Markdown
    library spends time and memory on it. Every line makes at most one paragraph, heading or list item,
    and every element inside a line needs signs such as *, _, `, [, <, | or ~ (most need two)."""
    lines = len(re.findall(r"(?m)^[ \t]*\S", text))
    signs = sum(text.count(sign) for sign in "*_`[<|~")
    if lines + signs // 2 > zip_limits.MAX_ELEMENTS:
        raise TooManyElements(too_many(label))
    # The Markdown library goes through a line once for every level it is nested in (four spaces or a
    # tab each), so very deep indentation of many lines takes time and memory far beyond the file's size.
    work = 0
    for match in re.finditer(r"(?m)^[ \t]{8,}(?=\S).*", text):
        line = match.group()
        indent = len(line) - len(line.lstrip(" \t"))
        work += line[:indent].expandtabs(4).count(" ") // 4 * len(line)
    if work > MARKDOWN_WORK:
        raise DocumentError(f"{label} is nested too deeply to convert.")
    # The library also takes time that grows with the square of the number of marks in one paragraph.
    for paragraph in re.finditer(PARAGRAPH_RUN, text):
        marks = sum(paragraph.group().count(sign) for sign in "*_`[~^<")
        if marks > PARAGRAPH_MARKS:
            raise DocumentError(f"{label} has a paragraph with too many marks such as * or [ (more than "
                                f"{PARAGRAPH_MARKS:,}), so it was refused for safety.")


MARKDOWN_WORK = 300_000_000  # about 300 MB of memory in the Markdown library; books need a tiny part of it
PARAGRAPH_MARKS = 60_000  # in one paragraph: some 30,000 words in italics, about 15 seconds of reading
# Lines that go on one paragraph: not blank, and not the start of a list item, heading, quote, table row
# or indented code, each of which the library reads on its own.
PARAGRAPH_RUN = re.compile(r"(?m)^(?![ \t]*(?:[-+*]\s|\d+[.)]\s|#|>|\|)|[ \t]*$|    |\t).*(?:\n(?![ \t]*(?:[-+*]\s|\d+[.)]\s|#|>|\|)|[ \t]*$|    |\t).*)*")
UNCLOSED_LINKS = 50  # more links than this left open with "](" in a paragraph are plain text


def pass_open_links(processor):
    """Make processor (one of the Markdown library's link readers) pass over a "](" that is never closed, if a paragraph has
    very many of them: it would search the rest of the paragraph for the end of each one in turn. The library has put code
    aside before it looks for links, so code stays as it is."""
    full_search = processor.getLink
    seen, unclosed = "", frozenset()  # the end of a paragraph, and how far from its end those in it are

    def get_link(data, index):
        nonlocal seen, unclosed
        if data.startswith("(", index) and data.count("](", index) >= UNCLOSED_LINKS:
            # Only what follows a "(" says if it is closed, and a link that was read changes only what stands before.
            if not seen.endswith(data[index:]):
                seen, opened = data[index:], []
                for match in re.finditer(r"\]\(|[()]", data[index - 1:]):
                    if match.group() != ")":
                        opened.append(len(seen) + 1 - match.end() + 1 if match.group() == "](" else -1)
                    elif opened:
                        opened.pop()
                unclosed = frozenset(place for place in opened if place >= 0)
                if len(unclosed) <= UNCLOSED_LINKS:
                    unclosed = frozenset()
            if len(data) - index in unclosed:
                return "", None, index, False
        return full_search(data, index)
    processor.getLink = get_link


def quick_link_text(processor):
    """Make processor (one of the Markdown library's link readers) find the end of a link's text by looking
    forward from its start. The library finds the ends of all brackets of the paragraph again after each
    link, which made a paragraph of 4,000 links take over half a minute. The result is the same."""
    full_search = processor.getText
    brackets = re.compile(r"[\[\]]")

    def get_text(data, index):
        if getattr(processor, "_bracket_data", None) is not data:  # else the library knows the ends already
            depth = 0
            for match in brackets.finditer(data, index, index + 1000):
                depth += 1 if match.group() == "[" else -1
                if depth < 0:
                    return data[index:match.start()], match.end(), True
        return full_search(data, index)  # far away or never closed: the library's own search
    processor.getText = get_text


# {#name}, also with classes and the like after it: {#name .class key=value}
HEADING_NAME = re.compile(r"(?<!\\)\{#([^\s{}]+)(?:[ \t][^{}\n]*)?\}[ \t]*$")


def join_places(body):
    """Put the place of a link that stands in a paragraph of its own, <a id="name"></a>, at the start of the text that
    follows, so that no empty line stands for it."""
    for p in reversed(list(body.iter("p"))):
        following = p.getnext()
        if following is None or not len(p) or text_of(p) or "\xa0" in p.text_content() \
                or any(tag(a) != "a" or a.get("href") or len(a) or not (a.get("id") or a.get("name")) for a in p):
            continue
        goal = next((el for el in following.iter() if tag(el) in ("p", *HEADINGS, "li", "td", "th")), None)
        if goal is None:
            continue
        places = list(p)
        places[-1].tail, goal.text = goal.text, None
        goal[:0] = places
        p.getparent().remove(p)


def markdown_html(text, codes=None):
    """The HTML of a Markdown text: CommonMark-style, with footnotes ([^1]), tables, fenced code and
    ~~struck-out~~ text. codes: the pieces of code that md_blocks took out of the text."""
    codes = [] if codes is None else codes
    from html import escape as html_escape
    from xml.etree import ElementTree
    import markdown
    from markdown.blockprocessors import BlockProcessor
    from markdown.extensions.fenced_code import FencedCodeExtension
    from markdown.extensions.footnotes import FootnoteExtension
    from markdown.extensions.tables import TableExtension
    from markdown.extensions.toc import TocExtension
    from markdown.extensions.smarty import SmartyExtension
    from markdown.inlinepatterns import InlineProcessor, LinkInlineProcessor, SimpleTagInlineProcessor
    from markdown.preprocessors import Preprocessor
    from markdown.treeprocessors import Treeprocessor
    from markdown.util import AtomicString

    class Codes(BlockProcessor):
        """Puts the pieces of code back into the text."""
        PLACE = re.compile(md_blocks.PLACE.pattern + r"\s*$")

        def test(self, parent, block):
            return bool(self.PLACE.match(block))

        def run(self, parent, blocks):
            number = int(self.PLACE.match(blocks.pop(0)).group(1))
            if isinstance(codes[number], md_blocks.Formula):  # alone in its paragraph, in the middle of the page
                ElementTree.SubElement(parent, "p", style="text-align: center").text = AtomicString(
                    f"{md_blocks.CODE}{number}{md_blocks.CODE}")
                return
            pre = ElementTree.SubElement(parent, "pre")
            ElementTree.SubElement(pre, "code").text = AtomicString(html_escape(codes[number], quote=False))

    class HeadingNames(Treeprocessor):
        """A name in braces after a heading, "## Second part {#part2}", is where links lead and no part of the text."""
        def run(self, root):
            for el in root.iter():
                name = HEADING_NAME.search(el.text or "") if el.tag in HEADINGS else None
                if name:
                    el.text = el.text[:name.start()].rstrip()
                    el.set("id", name.group(1))

    class PandocDivs(Preprocessor):
        """The marks around Pandoc's fenced divs are left out; their content stays."""
        def run(self, lines):
            return ["" if line.startswith(":::") else line for line in lines]

    class LineEnd(InlineProcessor):
        """A backslash at the end of a line is a line break in CommonMark (and in this program's own files); the library
        knows only two spaces there."""
        def handleMatch(self, m, data):
            return ElementTree.Element("br"), m.start(1), m.end(1)

    class Formulas(InlineProcessor):
        """$x^2$ and, within a text, $$x^2$$."""
        def handleMatch(self, m, data):
            left = md_blocks.take_formulas(m.group(), codes)
            return (None, None, None) if left == m.group() else (left, m.start(), m.end())

    dashes = SmartyExtension(smart_dashes=True, smart_quotes=False, smart_angled_quotes=False,
                             smart_ellipses=False)  # --- and -- as dashes; quotes stay as written

    md = markdown.Markdown(extensions=[FootnoteExtension(BACKLINK_TEXT=""), TableExtension(), dashes,
                                       FencedCodeExtension(), TocExtension(slugify=heading_anchor, separator="-")],
                            output_format="html")
    md.parser.blockprocessors.register(Codes(md.parser), "codes", 95)
    # A list with numbers and one with bullets are two lists, also when one follows the other.
    md.parser.blockprocessors["olist"].SIBLING_TAGS = ["ol"]
    md.parser.blockprocessors["olist"].LAZY_OL = False  # a list may begin with another number than 1
    md.parser.blockprocessors["ulist"].SIBLING_TAGS = ["ul"]
    md.treeprocessors.register(HeadingNames(md), "heading_names", 30)  # before the text in the headings is read
    md.ESCAPED_CHARS.extend(c for c in "<>|~$" if c not in md.ESCAPED_CHARS)
    for processor in md.inlinePatterns:
        if isinstance(processor, LinkInlineProcessor):
            quick_link_text(processor)
            pass_open_links(processor)
    # Both of these after code was put aside, which stays as it is.
    md.preprocessors.register(PandocDivs(md), "pandoc_divs", 15)
    md.inlinePatterns.register(LineEnd(r"(?<!\\)(?:\\\\)*(\\\n)", md), "line_end", 185)
    md.inlinePatterns.register(SimpleTagInlineProcessor(r"()~~(.+?)~~", "del"), "strike", 40)
    md.inlinePatterns.register(Formulas(tex_math.DISPLAY.pattern, md), "formulas_apart", 187)
    md.inlinePatterns.register(Formulas(tex_math.INLINE.pattern, md), "formulas", 186)
    # Pandoc's H~2~O and x^2^
    md.inlinePatterns.register(SimpleTagInlineProcessor(r"()(?<![~\\])~(?!~)([^\s~]+)~", "sub"), "sub", 39)
    md.inlinePatterns.register(SimpleTagInlineProcessor(r"()(?<!\\)\^([^\s^]+)\^", "sup"), "sup", 38)
    # Code that stands inside HTML, which the library does not look into, is still to be put back.
    def back(m):
        code = codes[int(m.group(1))]
        return code if isinstance(code, md_blocks.Formula) else f"<pre><code>{html_escape(code, quote=False)}</code></pre>"
    return md_blocks.PLACE.sub(back, md.convert(text))


def markdown_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the Markdown text src (.md, .markdown)."""
    text, _, notes = decode_text(read_document(src, data), fb2_encoding.chosen())
    text = text.replace("\r\n", "\n")
    info, text = front_matter(text)
    check_markdown_size(text, src)
    text, codes = md_blocks.for_library(text)
    if fb2_rules.now().all_spaces:  # the library would drop them
        text = re.sub("(?m)^\xa0+", lambda found: "&nbsp;" * len(found.group()), text)
    check_markdown_size(text, src)
    root = parse_html(f"<html><body>{markdown_html(text, codes)}</body></html>", notes, src)
    body = root.find("body")
    join_places(body)
    pictures = Pictures(None if data is not None else Path(src).parent)
    found = {}
    tidy(body, found, pictures, Path(src).stem)
    for key, value in found.items():
        if value and not info.get(key):
            info[key] = value
    if not text_of(body) and not pictures.files:
        raise DocumentError(f"{src} has no text to convert.")
    root, warnings = page_book(src, body, info, pictures, version, labels, "Markdown file")
    return root, notes + warnings


# ---------- comic books ----------
def natural_key(name):
    """Sort key that puts page2.jpg before page10.jpg."""
    parts = re.split(r"(\d+)", name)
    parts[::2] = [part.lower() for part in parts[::2]]
    # A number as (how many digits, the digits), which sorts like the number itself, however long it is.
    parts[1::2] = [(len(part.lstrip("0")), part.lstrip("0")) for part in parts[1::2]]
    return parts


def comic_details(xml):
    """Title, authors, series and summary from a ComicInfo.xml file, as comic programs write it."""
    try:
        root = etree.fromstring(xml, etree.XMLParser(resolve_entities=False, no_network=True))
    except etree.XMLSyntaxError:
        return {}

    def get(name):
        el = next((e for e in root.iter() if isinstance(e.tag, str) and tag(e) == name.lower()), None)
        return " ".join((el.text or "").split()) if el is not None else ""
    title = get("Title")
    series, number = get("Series"), get("Number")
    if series and not title:
        title = f"{series} {number}".strip()
    elif series and series.lower() not in title.lower():
        title = f"{series} {number}. {title}".replace(" .", ".").strip()
    authors = [a for key in ("Writer", "Penciller", "Artist") for a in split_names(get(key))]
    return {"title": title, "authors": list(dict.fromkeys(authors)), "description": get("Summary"),
            "language": get("LanguageISO"), "publisher": get("Publisher"), "date": get("Year")}


def cbz_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the comic book src (.cbz): its pictures in name order, one after the other;
    the first is also the cover."""
    import zipfile
    try:
        zf = open_zip(src if data is None else data, src)
    except (OSError, zipfile.BadZipFile) as exc:
        raise DocumentError(f"{src} is not a valid comic book: {exc}") from exc
    with zf:
        infos = [i for i in zf.infolist() if not i.is_dir() and not i.filename.startswith("__MACOSX/")]
        info = {}
        pictures = Pictures()
        body = lxml_html.Element("body")
        about = [i for i in infos if posixpath.basename(i.filename).lower() == "comicinfo.xml" and i.file_size < 1024 * 1024]
        if about:  # a comic book has one; of several, the one nearest to the top is read
            try:
                info = comic_details(zf.read(min(about, key=lambda i: i.filename.count("/"))))
            except ZipTooLarge:
                pass
        pages = sorted((i for i in infos if re.search(r"\.(jpe?g|png|gif|webp|bmp|tiff?)$", i.filename, re.I)),
                       key=lambda i: natural_key(i.filename))
        for item in pages:
            if item.file_size > MAX_PICTURE_SIZE or pictures.total + item.file_size > MAX_PICTURES_TOTAL:
                pictures.missing.append(posixpath.basename(item.filename))
                continue
            try:
                data = zf.read(item)
            except ZipTooLarge:  # unpacks to far more than its size in the archive
                pictures.missing.append(posixpath.basename(item.filename))
                continue
            name = pictures.add(data, posixpath.basename(item.filename))
            if name:
                div = lxml_html.Element("div")
                div.append(lxml_html.Element("img", src=name, alt=""))
                body.append(div)
    if not len(body):
        raise DocumentError(f"{src} has no pictures to convert.")
    info["cover"] = body[0][0].get("src")
    if len(body) > 1:
        body.remove(body[0])  # the first page is shown as the cover
    return page_book(src, body, info, pictures, version, labels, "comic book")
