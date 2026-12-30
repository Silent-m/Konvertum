"""The program's own writer of Kindle books (.azw3) for fb2_to_docx, without Calibre or any program of Amazon's.

An .azw3 file ("KF8") is a small database. Its first record says what the book is, the next ones hold the packed text,
and then come indexes, pictures and a few closing records. The text is made of the same XHTML pages as this program's
EPUB books (see fb2_epub), each cut up in two sorts of parts: a skeleton (the page with its content taken out) and
chunks (pieces of the content, at most a few thousand bytes each). The indexes say where each chunk goes, and list the
chapters. Links lead to a place in a chunk, and not to a name.

The layout follows public descriptions of the format (the MobileRead wiki) and the contents of Kindle books. Amazon does
not document it, so fields whose meaning is not known have the values that they have in other books.
"""
import datetime
import hashlib
import io
import re
import struct
import unicodedata

from lxml import etree

import fb2_cancel
from fb2_epub import EpubWriter
from fb2_genres import genre_name
from fb2_to_docx import ConversionError, __version__, find, full_name, local, open_image, plain_text
from mobi_to_fb2 import LANGUAGES

RECORD_SIZE = 4096  # bytes of text in one record
CHUNK_SIZE = 8192  # bytes; a chunk is no longer than this
SPLIT_TEXT = CHUNK_SIZE // 8  # letters; an endless paragraph is cut into pieces of this length, at most 6 bytes a letter
PAGE_SIZE = 120_000  # bytes; a page larger than this is divided into its sections, which old readers show faster
INDEX_SIZE = 0xE000  # bytes of entries in one record of an index, whose places are 16-bit numbers
LABELS_SIZE = 0xF000  # bytes of labels in one record
MAX_LABEL = 500  # bytes of one label
MAX_RECORDS = 65535
WINDOW, SHORTEST, LONGEST = 2047, 3, 10  # how far back and how long a repeated piece of the packed text may be
NONE = 0xFFFFFFFF
THUMBNAIL = (330, 470)
LANGUAGE_NUMBERS = {code: number for number, code in LANGUAGES.items()}
BASE32 = "0123456789ABCDEFGHIJKLMNOPQRSTUV"
LINK = re.compile(rb'"kindle:pos:fid:~~~~:off:(\d{10})"')  # stands in a chunk until the place it leads to is known
WITH_ID = re.compile(rb'<[A-Za-z][^\s<>]*\s(?:[^<>]*?\s)?id="([^"<>]*)"')
WITHOUT_AID = {"br", "img", "col", "hr"}
BLOCKS = {"p", "h1", "h2", "h3", "h4", "h5", "h6", "div", "section", "aside", "blockquote", "table", "ul", "ol"}
XMLNS_EPUB = "http://www.idpf.org/2007/ops"
# The reader's own settings decide the line spacing, the margins and whether lines are justified.
STYLE = """\
body { %FONT% }
p { margin: 0; text-indent: 1.5em; }
h1, h2, h3, h4, h5, h6 { text-align: center; text-indent: 0; margin: 1.2em 0 0.8em; page-break-after: avoid; }
h1 { font-size: 1.5em; } h2 { font-size: 1.3em; } h3 { font-size: 1.15em; } h4, h5, h6 { font-size: 1em; }
h1.book-title { font-size: 1.8em; margin-top: 3em; }
p.authors { text-align: center; text-indent: 0; font-size: 1.2em; margin-top: 1em; }
p.subtitle, p.poem-title { text-align: center; text-indent: 0; font-weight: bold; margin: 0.8em 0; }
p.text-author, p.date { text-align: right; text-indent: 0; font-style: italic; }
p.empty-line { text-indent: 0; }
blockquote { margin: 1em 0 1em 2em; }
blockquote.epigraph { margin-left: 35%; font-size: 0.95em; }
div.poem { margin: 1em 0 1em 2em; }
div.stanza { margin-bottom: 1em; }
p.v { text-indent: 0; text-align: left; }
div.image { text-align: center; margin: 1em 0; text-indent: 0; }
div.image img { max-width: 100%; }
img.inline { height: 1em; }
table { border-collapse: collapse; margin: 1em auto; }
td, th { border: 1px solid #888; padding: 0.2em 0.4em; vertical-align: top; }
td p, th p { text-indent: 0; text-align: left; }
section, aside { display: block; }
a.noteref { vertical-align: super; font-size: 0.75em; text-decoration: none; }
aside { margin: 0.8em 0; }
aside p { text-indent: 0; }
p.info { text-indent: 0; text-align: left; }
code { white-space: pre-wrap; }
"""


# ---------- numbers and packing ----------
def base32(number, width=1):
    out = ""
    while number:
        number, digit = divmod(number, 32)
        out = BASE32[digit] + out
    return out.rjust(width, "0")


def varint(value):
    """value in bytes of 7 bits, the last of them marked."""
    out = [value & 0x7F | 0x80]
    while value := value >> 7:
        out.append(value & 0x7F)
    return bytes(reversed(out))


def padded(data, size=4):
    return bytes(data) + b"\0" * (-len(data) % size)


def pack_text(data):
    """data (at most a record of text) packed with the PalmDOC method."""
    out = bytearray()
    plain = bytearray()  # bytes that cannot stand by themselves, collected in groups of up to 8

    def flush():
        if plain:
            out.append(len(plain))
            out.extend(plain)
            plain.clear()
    last = {}  # each three bytes: the last place where they were
    i, size = 0, len(data)
    while i < size:
        key = data[i:i + SHORTEST]
        start = last.get(key)
        if start is not None and i - start <= WINDOW and len(key) == SHORTEST:
            length = SHORTEST
            while length < LONGEST and i + length < size:
                if data[start + length] != data[i + length]:
                    # Another place further back may have more of it.
                    better = data.rfind(data[i:i + length + 1], max(0, i - WINDOW), start + length)
                    if better < 0:
                        break
                    start = better
                length += 1
            flush()
            out += struct.pack(">H", 0x8000 | (i - start) << 3 | length - SHORTEST)
            for k in range(i, i + length):
                last[data[k:k + SHORTEST]] = k
            i += length
            continue
        last[key] = i
        byte = data[i]
        if byte == 0x20 and i + 1 < size and 0x40 <= data[i + 1] < 0x80:
            flush()
            out.append(data[i + 1] | 0x80)  # a space and a letter in one byte
            last[data[i + 1:i + 1 + SHORTEST]] = i + 1
            i += 2
            continue
        if byte == 0 or 9 <= byte < 0x80:
            flush()
            out.append(byte)
        else:
            plain.append(byte)
            if len(plain) == 8:
                flush()
        i += 1
    flush()
    return bytes(out)


def text_records(text):
    """The records of the packed text. A letter cut in two by the end of a record is completed after the packed part;
    the last byte says how many bytes that took."""
    records = []
    for start in range(0, len(text), RECORD_SIZE):
        fb2_cancel.check()
        end = start + RECORD_SIZE
        rest = end
        while rest < len(text) and text[rest] & 0xC0 == 0x80:
            rest += 1
        records.append(pack_text(text[start:end]) + text[end:rest] + bytes([rest - end if rest > end else 0]))
    return records


# ---------- indexes ----------
class Labels:
    """The texts that an index refers to, each stored once; add gives the place of a text."""

    def __init__(self):
        self.records = [bytearray()]
        self.places = {}

    def add(self, text):
        data = text.encode("utf-8")[:MAX_LABEL].decode("utf-8", "ignore").encode("utf-8")
        if data not in self.places:
            entry = varint(len(data)) + data
            if len(self.records[-1]) + len(entry) > LABELS_SIZE:
                self.records.append(bytearray())
            self.places[data] = (len(self.records) - 1) * 0x10000 + len(self.records[-1])
            self.records[-1] += entry
        return self.places[data]


def index_header(kind, sort, places_at, count, encoding, total, labels):
    """The first 192 bytes of a record of an index."""
    head = b"INDX" + struct.pack(">13L", 192, 0, kind, sort, places_at, count, encoding, NONE, total, 0, 0, 0, labels)
    return head.ljust(180, b"\0") + struct.pack(">3L", 192 if sort else 0, 0, 0)


def index_records(entries, tags, labels=None):
    """The records of an index: what it is, its entries, and its labels. entries: [(name, {tag: [numbers]})];
    tags: [(tag, numbers in one value, mask, the bits for "present" within the mask)]."""
    bodies, rows, size = [], [], 0
    for name, values in entries:
        control, data = 0, b""
        for tag, _, _, bits in tags:
            if tag in values:
                control |= bits
                data += b"".join(map(varint, values[tag]))
        name = name.encode("ascii")
        row = bytes([len(name)]) + name + bytes([control]) + data
        if rows and size + len(row) + 2 * len(rows) > INDEX_SIZE:
            bodies.append((rows, last))
            rows, size = [], 0
        rows.append(row)
        size += len(row)
        last = name
    if rows:
        bodies.append((rows, last))
    label_records = [padded(r) for r in labels.records if r] if labels else []
    tagx = b"".join(bytes([tag, numbers, mask, 0]) for tag, numbers, mask, _ in tags) + b"\0\0\0\1"
    tagx = b"TAGX" + struct.pack(">LL", 12 + len(tagx), 1) + tagx
    ends, places = b"", b""
    for rows, last in bodies:  # the last name of each record and how many entries it has
        places += struct.pack(">H", 192 + len(tagx) + len(ends))
        ends += bytes([len(last)]) + last + struct.pack(">H", len(rows))
    facts = padded(tagx + ends)
    records = [index_header(0, 2, 192 + len(facts), len(bodies), 65001, len(entries), len(label_records))
               + facts + padded(b"IDXT" + places)]
    for rows, _ in bodies:
        data, places = b"", b""
        for row in rows:
            places += struct.pack(">H", 192 + len(data))
            data += row
        data = padded(data)
        records.append(index_header(1, 0, 192 + len(data), len(rows), NONE, 0, 0) + data + padded(b"IDXT" + places))
    return records + label_records


# ---------- pages cut up in skeletons and chunks ----------
def flat(el):
    return etree.tostring(el, encoding="utf-8", with_tail=False)


def escaped(text):
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").encode("utf-8")


class Page:
    """One page of the book. All places are counted from the start of the whole text, with the chunks put in."""

    def __init__(self, number, start, before, body, after, first_chunk):
        self.number = number
        self.start = start
        self.skeleton = bytearray(before)
        self.chunks = []  # [place, selector, bytearray]
        self.first_chunk = first_chunk
        self.end = start + len(before)  # where the next part goes
        self.ids = {}  # id: (number of the chunk, offset in it)
        self.waiting = []  # ids of elements in the skeleton; links to them lead to the chunk that follows
        self.chunk = None  # the chunk being filled
        self.selector = f"P-//*[@aid='{body.get('aid')}']"
        self.fill(body)
        if not self.chunks:
            self.add(b"<p>\xc2\xa0</p>")
        for name in self.waiting:  # nothing follows: the last chunk
            self.ids.setdefault(name, (first_chunk + len(self.chunks) - 1, 0))
        self.frame(after)

    def add(self, piece, block=False):
        """Put piece into the chunk being filled, or into a new one. block: the piece is a paragraph or the like."""
        if self.chunk is None or len(self.chunk) + len(piece) > CHUNK_SIZE:
            self.chunk = bytearray()
            self.chunks.append([self.end, self.selector, self.chunk])
            if block and len(self.chunks) > 1:  # some readers take a link to offset 0 for one to the start of the page
                self.chunk += b"\n"
                self.end += 1
        number = self.first_chunk + len(self.chunks) - 1
        for name in self.waiting:
            self.ids.setdefault(name, (number, len(self.chunk)))
        self.waiting = []
        for m in WITH_ID.finditer(piece):
            self.ids.setdefault(m[1].decode("utf-8"), (number, len(self.chunk) + m.start()))
        self.chunk += piece
        self.end += len(piece)

    def frame(self, piece):
        """Put piece into the skeleton."""
        self.skeleton += piece
        self.end += len(piece)
        self.chunk = None

    def words(self, text):
        for start in range(0, len(text or ""), SPLIT_TEXT):
            self.add(escaped(text[start:start + SPLIT_TEXT]))

    def fill(self, el):
        """Put what is in el into chunks; an element too large for one goes into the skeleton, and its content into
        chunks of its own."""
        self.words(el.text)
        for child in el:
            fb2_cancel.check()
            piece = flat(child)
            if len(piece) <= CHUNK_SIZE:
                self.add(piece, child.tag in BLOCKS)
            else:
                shell = etree.Element(child.tag, child.attrib)
                shell.text = "\n"
                opening, closing = flat(shell).split(b"\n")
                if child.get("id"):
                    self.waiting.append(child.get("id"))
                self.frame(opening)
                self.selector = f"P-//*[@aid='{child.get('aid')}']"
                self.fill(child)
                self.frame(closing)
                self.selector = f"S-//*[@aid='{child.get('aid')}']"
            self.words(child.tail)


def divided(body):
    """The page body, or the pages it is divided into: a section that is too large gives each section in it a page."""
    if len(body) != 1 or body[0].tag != "section" or len(flat(body)) <= PAGE_SIZE:
        return [body]
    around = body[0]
    inner = around.findall("section")
    if around.text:
        return [body]
    if len(inner) == len(around):  # nothing stands before the first section, so that one stays
        inner = inner[1:]
    if not inner or around[-len(inner):] != inner:
        return [body]
    pages = [body]
    for section in inner:
        fb2_cancel.check()
        page = etree.Element("body")
        page.append(section)
        pages += divided(page)
    return pages


# ---------- the book ----------
class KindleWriter(EpubWriter):
    def formula(self, el):
        return self.inline(el)  # these books cannot hold formulas, so it is the formula in one line

    def prepare(self, pages):
        """The pages as trees, with a number (aid) on each element, and with links and pictures in Kindle's own form.
        Returns ([(file name, title, body)], the places that the links lead to)."""
        pictures = {name: (n, media) for n, (name, media, _) in enumerate(self.image_files, 1)}
        trees, links, number = [], [], 0
        for name, title, html in pages:
            fb2_cancel.check()
            body = etree.fromstring(f'<body xmlns:epub="{XMLNS_EPUB}">{html}</body>'.encode("utf-8"),
                                    etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))
            parts = divided(body)
            for el in (el for part in parts for el in part.iter()):
                kind = el.attrib.pop("{%s}type" % XMLNS_EPUB, None)
                if kind:  # "noteref" or "footnote"
                    el.set("role", "doc-" + kind)
                if el.tag == "img":
                    n, media = pictures[el.get("src")]
                    el.set("src", f"kindle:embed:{base32(n, 4)}?mime={media.replace('jpeg', 'jpg')}")
                elif el.tag == "a" and el.get("href") and not re.match(r"[a-z]+:", el.get("href"), re.I):
                    page, _, target = el.get("href").partition("#")
                    el.set("href", f"kindle:pos:fid:~~~~:off:{len(links):010d}")
                    links.append((page or name, target))
                if el.tag not in WITHOUT_AID:
                    el.set("aid", base32(number))
                    number += 1
                    if el.text is None and not len(el):
                        el.text = ""  # written as <p></p>, not as <p/>
            for part in parts:
                etree.cleanup_namespaces(part)
                trees.append((name, title, part))
                name = None  # the file is the first of its parts
        return trees, links

    def cut(self, pages):
        """The pages cut up: ([Page], {a file name or an id: (chunk, offset)}); no id looks like a file name."""
        trees, links = self.prepare(pages)
        parts, places, start, chunks = [], {}, 0, 0
        lang = f' lang="{self.lang}" xml:lang="{self.lang}"' if self.lang != "und" else ""
        lang += self.side
        for number, (name, title, body) in enumerate(trees):
            before = (f'<?xml version="1.0" encoding="utf-8"?><!DOCTYPE html>'
                      f'<html xmlns="http://www.w3.org/1999/xhtml"{lang}><head><title>').encode("utf-8")
            before += escaped(title or "Book") + (b'</title><link rel="stylesheet" type="text/css" '
                                                  b'href="kindle:flow:0001?mime=text/css"/></head>')
            before += f'<body aid="{body.get("aid")}">'.encode("ascii")
            page = Page(number, start, before, body, b"</body></html>", chunks)
            parts.append(page)
            places[name] = (chunks, 0)
            places.update(page.ids)
            start = page.end
            chunks += len(page.chunks)

        def lead(m):
            page, target = links[int(m[1])]
            chunk, offset = places.get(target) or places.get(page) or (0, 0)
            return f'"kindle:pos:fid:{base32(chunk, 4)}:off:{base32(offset, 10)}"'.encode("ascii")
        for page in parts:
            for chunk in page.chunks:
                chunk[2] = LINK.sub(lead, bytes(chunk[2]))
            page.skeleton = LINK.sub(lead, bytes(page.skeleton))
        return parts, places

    def chapters(self, places, starts, end):
        """The entries of the table of contents, all of the first level first, then all of the second, and so on, and
        their labels."""
        labels = Labels()
        found, stack = [], []  # found: [depth, parent, place, chunk, offset, label]
        for level, text, name, target in self.toc or [(1, self.details["title"] or "Book", None, "")]:
            while stack and stack[-1][0] >= level:
                stack.pop()
            chunk, offset = places.get(target) or places.get(name) or (0, 0)
            entry = [len(stack), stack[-1][1] if stack else None, starts[chunk] + offset, chunk, offset,
                     labels.add(" ".join(text.split()))]
            found.append(entry)
            stack.append((level, len(found) - 1))
        order = sorted(range(len(found)), key=lambda n: found[n][0])
        rank = {n: k for k, n in enumerate(order)}
        ends, open_ones, children = {}, [], {}
        for n, (depth, parent, place, *_) in enumerate(found):
            while open_ones and found[open_ones[-1]][0] >= depth:
                ends[open_ones.pop()] = place
            open_ones.append(n)
            if parent is not None:
                children.setdefault(parent, []).append(rank[n])
        ends.update(dict.fromkeys(open_ones, end))
        width = len(f"{max(len(found) - 1, 0):X}")
        entries = []
        for n in order:
            depth, parent, place, chunk, offset, label = found[n]
            values = {1: [place], 2: [max(0, ends[n] - place)], 3: [label], 4: [depth], 6: [chunk, offset]}
            if parent is not None:
                values[21] = [rank[parent]]
            if n in children:
                values[22], values[23] = [children[n][0]], [children[n][-1]]
            entries.append((f"{rank[n]:0{width}X}", values))
        return entries, labels

    def thumbnail(self):
        """A small JPEG picture of the cover for the list of books, or None."""
        data = next((data for name, _, data in self.image_files if name == self.cover), None)
        if data is None:
            return None
        try:
            with open_image(data) as image:
                image.draft("RGB", THUMBNAIL)  # JPEG pictures are read in a smaller size at once
                image.thumbnail(THUMBNAIL)
                if image.mode not in ("RGB", "L"):
                    layered = image.convert("RGBA")
                    image = layered.convert("RGB")
                    image.paste((255, 255, 255), (0, 0))
                    image.paste(layered, (0, 0), layered)
                out = io.BytesIO()
                image.save(out, "JPEG", quality=85)
                return out.getvalue()
        except Exception:  # a cover that Pillow cannot read whole is still shown by itself
            return None

    # ---------- what the book is ----------
    def facts(self, start, pictures, cover, thumbnail):
        """The details of the book (the EXTH part of the first record)."""
        d = self.details
        number = struct.Struct(">L").pack
        found = []

        def add(kind, value):
            if isinstance(value, str):
                value = value.strip().encode("utf-8")
            if value:
                found.append(struct.pack(">LL", kind, len(value) + 8) + value)
        for author in filter(None, map(full_name, d["authors"])):
            add(100, author)
        add(101, d["publish"]["publisher"])
        if d["annotation"] is not None:
            add(103, " ".join(plain_text(p) for p in d["annotation"].iter() if local(p.tag) in ("p", "v"))[:4000])
        add(104, re.sub(r"\s+", "", d["publish"]["isbn"]))
        info = find(self.root, "description", "title-info")
        for genre in (g for g in (info if info is not None else ()) if local(g.tag) == "genre"):
            if plain_text(genre) != "unrecognised":
                add(105, genre_name(plain_text(genre), self.lang))
        date_el = find(info, "date")
        if date_el is not None:
            date = (date_el.get("value") or plain_text(date_el)).strip()
            if re.fullmatch(r"\d{4}(-\d{2}(-\d{2})?)?", date):
                add(106, date)
        add(108, f"Konvertum {__version__}")
        add(503, d["title"] or "Book")
        if self.lang != "und":
            add(524, self.lang)
        if self.rtl_book:
            add(525, "horizontal-rl")
            add(527, "rtl")
        # A personal document. Marked as a book of the shop ("EBOK"), it would be looked for in the reader's account.
        add(501, "PDOC")
        add(116, number(start))
        add(125, number(pictures))
        add(131, number(0))
        if cover is not None:
            add(201, number(cover))
            add(203, number(0))
            add(129, f"kindle:embed:{base32(cover + 1, 4)}")
        if thumbnail is not None:
            add(202, number(thumbnail))
        # The version of the format's own tools whose layout this file has; readers look at it to know what to expect.
        for kind, value in ((204, 202), (205, 2), (206, 9), (207, 0)):
            add(kind, number(value))
        data = b"".join(found)
        return padded(b"EXTH" + struct.pack(">LL", len(data) + 12, len(found)) + data)

    def first_record(self, text_length, records, at, exth):
        """The first record. at: the numbers of the records that it names."""
        title = (self.details["title"] or "Book").encode("utf-8")[:MAX_LABEL].decode("utf-8", "ignore").encode("utf-8")
        head = [NONE] * 62  # numbers of 4 bytes, from byte 32 of the record on
        fields = {
            32: at["id"], 36: 8, 80: at["after_text"], 84: 16 + 264 + len(exth), 88: len(title),
            92: LANGUAGE_NUMBERS.get(self.short_lang, 0), 96: 0, 100: 0, 104: 8, 108: at["pictures"],
            112: 0, 116: 0, 120: 0, 124: 0, 128: 0x50, 172: 0, 176: 0, 180: 0, 184: 0, 188: 0,
            192: at["flows"], 196: 2, 200: at["fcis"], 204: 1, 208: at["flis"], 212: 1, 216: 0, 220: 0, 228: 0,
            240: 1, 244: at["chapters"], 248: at["chunks"], 252: at["skeletons"], 260: at["guide"], 268: 0, 276: 0}
        fields.update({offset: 0 for offset in range(132, 164, 4)})
        for offset, value in fields.items():
            head[(offset - 32) // 4] = value
        record = struct.pack(">HHLHHHH", 2, 0, text_length, records, RECORD_SIZE, 0, 0)
        record += b"MOBI" + struct.pack(">LLL", 264, 2, 65001) + struct.pack(">62L", *head) + exth
        return padded(record + title + b"\0\0") + b"\0" * 8192  # room, as other books have it

    def write(self, out):
        self.build_pages()
        # The reader shows the cover by itself, so a page with it would show it twice.
        pages = [p for p in self.pages if p[0] != "cover.xhtml"] or [("text0.xhtml", self.details["title"], "")]
        parts, places = self.cut(pages)
        starts = [chunk[0] for page in parts for chunk in page.chunks]
        text = bytearray()
        skeletons, chunks, selectors = [], [], Labels()
        for page in parts:
            size = len(page.skeleton)
            skeletons.append((f"SKEL{page.number:010d}", {1: [len(page.chunks)] * 2, 6: [page.start, size] * 2}))
            text += page.skeleton
            inside = 0
            for place, selector, data in page.chunks:
                chunks.append((f"{place:010d}", {2: [selectors.add(selector)], 3: [page.number], 4: [len(chunks)],
                                                 6: [inside, len(data)]}))
                text += data
                inside += len(data)
        chapters, names = self.chapters(places, starts, len(text))
        start_label = Labels()
        guide = [("text", {1: [start_label.add("Start")], 6: [0, 0]})]
        font = f'font-family: "{self.options.font}", serif;' if self.options.font else ""
        first_flow = len(text)
        text += self.css(STYLE).replace("%FONT%", font).encode("utf-8")

        pictures = [data for _, _, data in self.image_files]
        cover = next((n for n, (name, _, _) in enumerate(self.image_files) if name == self.cover), None)
        thumbnail = self.thumbnail()
        if thumbnail:
            pictures.append(thumbnail)

        records = [b""] + text_records(bytes(text))
        count = len(records) - 1
        at = {"id": int(hashlib.sha1(self.identifier().encode("utf-8")).hexdigest()[:8], 16)}
        if sum(map(len, records)) % 4:
            records.append(b"\0" * (-sum(map(len, records)) % 4))

        def put(name, new):
            at[name] = len(records)
            records.extend(new)
        at["after_text"] = len(records)
        put("chunks", index_records(chunks, [(2, 1, 1, 1), (3, 1, 2, 2), (4, 1, 4, 4), (6, 2, 8, 8)], selectors))
        put("skeletons", index_records(skeletons, [(1, 1, 3, 2), (6, 2, 12, 8)]))
        put("guide", index_records(guide, [(1, 1, 1, 1), (6, 2, 2, 2)], start_label))
        put("chapters", index_records(chapters, [
            (1, 1, 1, 1), (2, 1, 2, 2), (3, 1, 4, 4), (4, 1, 8, 8), (21, 1, 16, 16), (22, 1, 32, 32), (23, 1, 64, 64),
            (6, 2, 128, 128)], names))
        put("pictures", pictures)
        if not pictures:
            at["pictures"] = NONE
        put("flows", [b"FDST" + struct.pack(">6L", 12, 2, 0, first_flow, first_flow, len(text))])
        put("flis", [b"FLIS" + struct.pack(">LHHLLHHLLL", 8, 65, 0, 0, NONE, 1, 3, 3, 1, NONE)])
        put("fcis", [b"FCIS" + struct.pack(">10LHHL", 20, 16, 2, 0, len(text), 0, 40, 0, 40, 8, 1, 1, 0)])
        records.append(b"\xe9\x8e\r\n")
        if len(records) > MAX_RECORDS:
            raise ConversionError(f"{self.details['title'] or 'The book'} is too large to convert")
        exth = self.facts(starts[0], len(pictures), cover, len(pictures) - 1 if thumbnail else None)
        records[0] = self.first_record(len(text), count, at, exth)
        self.save(out, records)
        return self.warnings

    def save(self, out, records):
        """Write the records as a Palm database."""
        name = unicodedata.normalize("NFKD", self.details["title"] or "").encode("ascii", "ignore")
        name = re.sub(rb"[^A-Za-z0-9]+", b"_", name).strip(b"_")[:31] or b"Book"
        now = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
        total = len(records)
        place = 78 + 8 * total + 2
        with open(out, "wb") as f:
            f.write(name.ljust(32, b"\0") + struct.pack(">HHLLLLLL", 0, 0, now, now, 0, 0, 0, 0) + b"BOOKMOBI"
                    + struct.pack(">LLH", 2 * total - 1, 0, total))
            for n, record in enumerate(records):
                f.write(struct.pack(">LL", place, 2 * n))
                place += len(record)
            f.write(b"\0\0")
            for record in records:
                fb2_cancel.check()
                f.write(record)


def write_kindle(root, out, options):
    """Write the book as a Kindle book (.azw3) to out; return warnings in plain words."""
    return KindleWriter(root, options).write(out)
