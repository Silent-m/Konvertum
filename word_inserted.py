"""Whole files inside a Word document: Word can put a file into another as it is (altChunk), and shows its text at that place.
Programs that make Word files of web pages do so too. Each such file is read by the reader for its kind, and its blocks take
the place of the mark that stands for it."""
import base64
import contextlib
import contextvars
import email
import io
import posixpath
import re
from urllib.parse import unquote, urljoin

from lxml import etree

import book_extras as extras
import fb2_cancel
from zip_limits import MAX_ELEMENTS, TooManyElements, too_many

FB = "http://www.gribuser.ru/xml/fictionbook/2.0"
HREF = "{http://www.w3.org/1999/xlink}href"
RELATION = "/aFChunk"  # the end of the kind of link that leads to such a file
MAX_DEPTH = 3  # files inside each other
MAX_FILES = 1000  # in one document, those inside other ones as well
MAX_SIZE = 512 * 1024 * 1024  # of all of them together
MAX_PARTS = 1000  # of a web page saved as one file (.mht)



class Used:
    """What the files inside one document have taken together."""

    def __init__(self):
        self.depth = self.files = self.size = self.elements = 0


USED = contextvars.ContextVar("word_inserted", default=None)


@contextlib.contextmanager
def counted():
    """While a document is read, the files inside it are counted together, also those inside other ones."""
    token = USED.set(Used()) if USED.get() is None else None
    try:
        yield
    finally:
        if token is not None:
            USED.reset(token)


class Unreadable(Exception):
    """The file cannot be read; the text says why."""


def fb(name):
    return "{%s}%s" % (FB, name)


def local(el):
    return el.tag.rpartition("}")[2] if isinstance(el.tag, str) else ""


def kind_of(data, content_type):
    """The kind of an inserted file. What it holds counts more than what the document says about it."""
    start = data[:4096].lstrip(b"\xef\xbb\xbf \t\r\n")
    if start.startswith(b"PK\x03\x04"):
        return "docx"
    if start.startswith(b"{\\rtf"):
        return "rtf"
    if start.startswith(b"\xd0\xcf\x11\xe0"):
        return "doc"
    said = content_type.lower()
    plain = start.replace(b"\0", b"").lower()  # a web page can be in UTF-16
    if re.match(rb"(?:[a-z-]+:[^\n]*\n(?:[ \t][^\n]*\n)*?)*?(?:mime-version|content-type):", plain) and (
            "rfc822" in said or "mht" in said or "multipart" in said or b"mime-version:" in plain):
        return "mht"
    if "<pkg:package" in plain.decode("latin-1") or "<w:document" in plain.decode("latin-1"):
        return None
    if "html" in said or re.search(rb"<(?:!doctype html|html|head|body)\b", plain):
        return "html"
    if said.startswith("text/plain") and b"\0" not in data[:4096].replace(b"\xff\xfe", b"")[1::2]:
        return "txt"
    if said.startswith("text/plain") and data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "txt"
    return None


def web_page(data):
    """(the page, {address: picture}) of a web page saved as one file (.mht)."""
    message = email.message_from_bytes(data)
    page, base, files = None, "", {}
    for number, part in enumerate(message.walk()):
        fb2_cancel.check()
        if number > MAX_PARTS:
            break
        if part.is_multipart():
            continue
        content = part.get_payload(decode=True) or b""
        place = str(part.get("Content-Location") or "").strip()
        if page is None and part.get_content_type() in ("text/html", "application/xhtml+xml"):
            base = place
            coding = str(part.get_content_charset() or "")
            try:
                page = content.decode(coding).encode("utf-8-sig") if coding else content
            except (LookupError, UnicodeError):
                page = content
            continue
        if place:
            files[place] = content
        name = str(part.get("Content-ID") or "").strip().strip("<>")
        if name:
            files["cid:" + name] = content
    if page is None:
        raise Unreadable("it has no text")

    def picture(address):
        for name in (address, unquote(address), urljoin(base, address) if base else address):
            if name in files:
                return files[name]
        return None
    return page, picture


def read(data, content_type, name, version, labels):
    """(FB2 root, warnings) of an inserted file."""
    kind = kind_of(data, content_type)
    file = io.BytesIO(data)
    if kind == "docx":
        from docx_to_fb2 import docx_book
        return docx_book(name, version, labels, data=file)
    if kind == "rtf":
        from rtf_to_fb2 import rtf_book as reader
    elif kind == "doc":
        from doc_to_fb2 import doc_book as reader
    elif kind == "txt":
        from txt_to_fb2 import txt_book as reader
    elif kind in ("html", "mht"):
        from html_to_fb2 import html_book
        page, picture = web_page(data) if kind == "mht" else (data, None)
        return html_book(name, version, labels, data=io.BytesIO(page), beside=picture)
    else:
        raise Unreadable("files of this kind are not read here")
    return reader(name, version, labels, data=file)


def book_of(part, version, labels):
    """(FB2 root, warnings) of the inserted file that the part of the document holds. Raises Unreadable."""
    used = USED.get()
    name = posixpath.basename(str(part.partname))
    used.depth += 1
    before, facts = extras.NOW.get(), extras.FACTS.set({})
    # All its lines are text of the document: none becomes a mere detail of the book, nor does a picture become the cover.
    now = extras.NOW.set(before[:4] + (True,) + before[5:6] + (False,) + before[7:])
    try:
        used.files += 1
        used.size += len(part.blob)
        if used.depth > MAX_DEPTH or used.files > MAX_FILES or used.size > MAX_SIZE:
            raise Unreadable("there are too many files inside each other or in the document")
        root, warnings = read(part.blob, part.content_type, name, version, labels)
        used.elements += sum(1 for _ in root.iter())
        if used.elements > MAX_ELEMENTS:
            raise TooManyElements(too_many(name))
        return root, warnings
    except (TooManyElements, fb2_cancel.Cancelled, Unreadable, MemoryError):
        raise
    except Exception as exc:  # a damaged file can upset its reader in many unforeseen ways
        raise Unreadable(str(exc) or type(exc).__name__) from exc
    finally:
        extras.NOW.reset(now)
        extras.FACTS.reset(facts)
        used.depth -= 1


class Line:
    """A paragraph that is ready, with what docx_to_fb2 asks an Inline for."""

    def __init__(self, els, level=0, id=None):
        self.els, self.level, self.id = els, level, id

    def plain(self):
        return " ".join("".join(el.itertext()).strip() for el in self.els).strip()

    def lines(self, verse=False):
        if self.id and self.els:
            self.els[0].set("id", self.id)
        return self.els

    def into_title(self, title, section=None):
        if section is not None and self.id:
            section.set("id", self.id)
        for el in self.els:
            el.tag = fb("p")
            title.append(el)
        if section is None and self.id and len(title):
            title[0].set("id", self.id)
        if not len(title):
            etree.SubElement(title, fb("p"))


class Ready(list):
    """The blocks of a note that is ready."""


class Joiner:
    """Makes the books of inserted files a part of the book that the reader book (docx_to_fb2.Book) builds."""

    def __init__(self, book):
        self.book = book
        self.count = 0
        self.told = set()

    def items(self, el, at_start=False):
        """The blocks, as Book.blocks gives them, of the file that the element <w:altChunk> stands for."""
        book = self.book
        rel = book.rel_part.rels.get(el.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"))
        if rel is None or rel.is_external:
            self.tell("A file that belongs to this document is not stored in it, so it was left out.")
            return []
        part = rel.target_part
        name = posixpath.basename(str(part.partname))
        try:
            root, warnings = book_of(part, book.version, book.labels)
        except Unreadable:
            self.tell(f'The file "{name}" inside this document could not be read, so it was left out.')
            return []
        for text in warnings:
            self.tell(text)
        self.count += 1
        return self.joined(root, f"f{self.count}-", at_start)

    def tell(self, text):
        if text not in self.told:
            self.told.add(text)
            self.book.warnings.append(text)

    def joined(self, root, mark, at_start):
        book = self.book
        for binary in root.findall(fb("binary")):
            name = mark + binary.get("id")
            # as in Book.binaries: name of the picture -> (its name in the book, its kind, its data)
            book.binaries[name] = name, binary.get("content-type"), base64.b64decode(binary.text or "")
        bodies = root.findall(fb("body"))
        numbers, waiting = {}, []  # the name of a note in the file -> (its number in the book, what stands for it)
        for body in bodies[1:]:
            for note in body.iter(fb("section")):
                if not note.get("id") or any(local(child) == "section" for child in note):
                    continue
                kind = "endnote" if note.get(extras.END) else "footnote"
                own = note.get(extras.OWN_MARK) or ""
                items = Ready()
                number, label = book.add_note(items, kind, own)
                if kind == "endnote":
                    book.note_forms[number] = note.get(extras.END)
                numbers[note.get("id")] = number, label
                waiting.append((note, items))
        comments = {}
        for note in root.iter(extras.NOTE):
            if len(book.extras.comments) >= extras.MAX_COMMENTS:
                book.extras.skipped += 1
                continue
            comments[note.get("number")] = book.extras.comment(
                note.get("author") or "", note.get("date") or "", [line.text or "" for line in note.iter(extras.LINE)])
        for body in bodies:
            for el in body.iter(etree.Element):
                if el.get("id"):
                    el.set("id", mark + el.get("id"))
                target = el.get(HREF) or ""
                if el.tag == extras.COMMENT:
                    el.set("number", str(comments.get(el.get("number"), 0)))
                elif target.startswith("#") and target[1:] in numbers:
                    number, label = numbers[target[1:]]
                    el.set(HREF, f"#n{number}")
                    if el.get("type") == "note" and not len(el):
                        el.text = f"[{label}]" if label.isdigit() else label
                elif target.startswith("#"):
                    el.set(HREF, "#" + mark + target[1:])
        for note, items in waiting:
            for child in list(note):
                if local(child) != "title":
                    items += self.block(child)
        return self.blocks(bodies[0], at_start) if bodies else []

    def blocks(self, body, at_start):
        found = []
        waiting = [(el, 1) for el in reversed(body)]  # sections stand inside each other, deeply in some files
        while waiting:
            el, depth = waiting.pop()
            fb2_cancel.check()
            name = local(el)
            if name == "section":
                title = el.find(fb("title"))
                named = title is not None and "".join(title.itertext()).strip()
                if el.get("id") and not named:  # links lead to its first paragraph
                    first = next((c for c in el if local(c) in ("p", "subtitle") and not c.get("id")), None)
                    if first is not None:
                        first.set("id", el.get("id"))
                if named:
                    title.set("id", el.get("id") or "")
                waiting += [(child, depth + bool(named)) for child in reversed(el)]
            elif name == "title":
                lines = [line for line in el if local(line) == "p"]
                if not lines or not "".join(el.itertext()).strip():
                    continue
                id = el.get("id") or None
                if el.getparent() is body:
                    found.append(("title", Line(lines, id=id)) if at_start and not found else
                                 ("heading", 1, Line(lines, 1, id)))
                    continue
                said = el.get(extras.LEVEL) or ""
                level = int(said) if re.fullmatch("[1-9]", said) else max(depth - 1, 1)
                found.append(("heading", level, Line(lines, level, id)))
            else:
                found += self.block(el)
        return found

    @staticmethod
    def block(el):
        """The items for a block that is no section."""
        name = local(el)
        el.tail = None
        if el.tag == extras.PART:
            return [("part", extras.NEW_PAGE)] if extras.part_of(el)[1] else []
        if name == "empty-line":
            return [("empty", el.get(extras.RULE) or False, el.get(extras.STYLE) or "")]
        if name == "p":
            return [("p", Line([el]), "")]
        return [("table", el)] if name else []


def pour(el, out):
    """Write the content of the ready paragraph el into the paragraph of a table cell that the Inline out is writing."""
    into = out.current
    extras.add_text(into, el.text or "")
    into.extend(list(el))
    out.leaf = None


def texts(items):
    """The text of the blocks, line by line."""
    for item in items:
        if item[0] in ("heading", "title", "p"):
            yield item[-1 if item[0] == "heading" else 1].plain()
        elif item[0] == "table":
            yield " ".join(" ".join(item[1].itertext()).split())


def into_cell(items, out, first):
    """Write the blocks of an inserted file into a table cell through the Inline out. first: nothing stands in it yet. Returns
    whether nothing stands in it still."""
    def lines(item):
        if item[0] in ("heading", "title", "p"):
            yield from item[-1 if item[0] == "heading" else 1].lines()
        elif item[0] == "table":
            if local(item[1]) in ("table", "image"):
                yield item[1]
            else:
                yield from [el for el in item[1].iter() if local(el) in ("p", "v", "subtitle", "text-author", "image")
                            and not any(local(a) in ("p", "v", "subtitle", "text-author") for a in el.iterancestors())]
    for item in items:
        for el in lines(item):
            fb2_cancel.check()
            name = local(el)
            if name == "table" and (out.book.nested >= extras.MAX_NESTED - 1 or not extras.wanted()):
                text = " ".join(" ".join(el.itertext()).split())
                el, name = etree.Element(fb("p")), "p"
                el.text = text
            if name == "table":
                if not first:
                    out.text(" ")
                out.nested_table(el)
            else:
                if not first and extras.wanted():
                    out.cell_paragraph(None)
                elif not first:
                    out.text(" ")
                out.flush()
                if name == "image":
                    out.current.append(el)
                    out.leaf = None
                else:
                    pour(el, out)
            first = False
    return first
