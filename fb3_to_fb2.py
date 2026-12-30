"""FictionBook 3 (.fb3) to FictionBook 2 (.fb2).

An FB3 book is a zip archive built like a Word file: lists of relationships lead from the archive to the description of
the book, from there to its text, and from the text to the pictures. The text is written out here as the pages of an
e-book, in memory, which the reader of EPUB books then reads; so every result keeps what it keeps of an EPUB book."""
import posixpath
import tempfile
import zipfile
import zlib
from html import escape
from urllib.parse import unquote

from lxml import etree

import book_extras as extras
import fb2_cancel
import fb2_rules
from epub_to_fb2 import FIGURE, FRAME, MARK, MAX_EPUB_SIZE, NOTE_MARK, EpubError, epub_book
from html_to_fb2 import MAX_DEPTH, DocumentError, deeper_than
from zip_limits import ZipTooLarge, check_elements, open_zip

BOOK, BODY, IMAGE = "/relationships/book", "/relationships/body", "/relationships/image"  # ends of their types
COVER = "/metadata/thumbnail"
FRAGMENT = "This file holds only a sample of the book, not the whole text."
INLINE = {"strong": "strong", "em": "em", "strikethrough": "s", "sub": "sub", "sup": "sup", "code": "code", "underline": "u"}
LOOKS = {"smallcaps": ' style="font-variant:small-caps"', "spacing": ' k:style="letter-spacing:2pt"'}
BLOCKS = {"p", "ol", "ul", "pre", "table", "poem", "blockquote", "br", "div", "subtitle", "section", "title", "epigraph",
          "subscription", "annotation", "marker", "stanza", "notes", "notebody", "clipped"}
ROLES = {"translator": "trl", "editor": "edt", "illustrator": "ill"}
MEDIA = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".gif": "image/gif", ".svg": "image/svg+xml"}
XHTML = (f'<?xml version="1.0" encoding="utf-8"?>\n<html xmlns="http://www.w3.org/1999/xhtml" xmlns:k="{extras.K}" '
         'xmlns:epub="http://www.idpf.org/2007/ops"><head><title>x</title></head><body>%s</body></html>')


def local(el):
    return el.tag.rpartition("}")[2] if isinstance(el.tag, str) else ""


def attr(el, name):
    """The attribute called name, in whatever name space."""
    return next((value for key, value in el.attrib.items() if key.rpartition("}")[2] == name), "")


def child(el, *path):
    for name in path:
        el = next((c for c in el if local(c) == name), None) if el is not None else None
    return el


def words(el):
    return " ".join("".join(el.itertext()).split()) if el is not None else ""


def place(name):
    """The name of a part of the archive in one form: they are written with codes such as %D0 or without, and capital
    letters do not count."""
    return posixpath.normpath("/" + unquote(name).replace("\\", "/")).lstrip("/").lower()


class Fb3:
    """Reads one FB3 file."""

    def __init__(self, src, zf):
        self.src, self.zf = src, zf
        self.names = {place(info.filename): info for info in reversed(zf.infolist())}
        if sum(info.file_size for info in zf.infolist()) > MAX_EPUB_SIZE:
            raise DocumentError(f"{src} is too large to convert")
        self.marks = 0
        self.warnings = []
        self.pictures = {}  # name of a picture in the archive -> its name in the e-book
        start = self.relations("")
        self.about_place = self.target(start, BOOK)
        self.cover = self.target(start, COVER)
        self.text_place = self.target(self.relations(self.about_place), BODY) if self.about_place else None
        if not self.text_place:
            raise DocumentError(f"{src} is not a valid FB3 book: it has no text")
        self.about, self.text = self.xml(self.about_place), self.xml(self.text_place)
        if fb2_rules.now().all_spaces:
            extras.free_kept(self.text)
            extras.keep_spaces(self.text)
        self.links = {attr(rel, "Id"): self.found(rel, self.text_place) for rel in self.relations(self.text_place)[1]
                      if attr(rel, "Type").lower().endswith(IMAGE)}
        self.is_fragment = child(self.about, "fb3-fragment") is not None or any(
            local(el) == "clipped" for el in self.text.iter(etree.Element))
        if self.is_fragment:
            self.warnings.append(FRAGMENT)

    # ---------- the archive ----------
    def xml(self, name):
        data = self.zf.read(self.names[name])
        self.marks = check_elements(data, self.src, self.marks)
        root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True,
                                                      remove_comments=True, remove_pis=True))
        if deeper_than(root, MAX_DEPTH):
            raise DocumentError(f"{self.src} is nested too deeply to convert.")
        return root

    def relations(self, name):
        """(name, the elements of the list of relationships of the part called name)."""
        folder, base = posixpath.split(name)
        listed = posixpath.join(folder, "_rels", base + ".rels")
        root = self.xml(listed) if listed in self.names else ()
        return name, [el for el in root if local(el) == "Relationship" and attr(el, "TargetMode") != "External"]

    def found(self, rel, base):
        target = attr(rel, "Target")
        return place(target if target.startswith("/") else posixpath.join("/", posixpath.dirname(base), target))

    def target(self, relations, kind):
        base, listed = relations
        for rel in listed:
            if attr(rel, "Type").lower().endswith(kind) and self.found(rel, base) in self.names:
                return self.found(rel, base)
        return None

    # ---------- the text ----------
    def picture(self, name):
        """The name in the e-book of the picture called name in the archive."""
        if name not in self.pictures:
            ending = posixpath.splitext(name)[1]
            self.pictures[name] = f"img/{len(self.pictures) + 1}{ending if ending in MEDIA else ''}"
        return self.pictures[name]

    def image(self, el, float_to=""):
        name = self.links.get(attr(el, "src")) or place(attr(el, "src"))
        width = attr(el, "width").strip()
        look = ";".join(filter(None, (f"width:{width}" if width else "", f"float:{float_to}" if float_to else "")))
        return f'<img{self.name(el)} src="{escape(self.picture(name))}" alt="{escape(attr(el, "alt"))}"' \
               + (f' style="{escape(look)}"' if look else "") + "/>"

    @staticmethod
    def name(el):
        found = attr(el, "id")
        return f' id="{escape(found)}"' if found else ""

    def inline(self, el, float_to=""):
        """The words inside el, with their marks."""
        out = [escape(el.text or "")]
        for part in el:
            kind = local(part)
            if kind == "img":
                out.append(self.image(part, float_to))
            elif kind == "br":
                out.append("<br/>")
            elif kind == "paper-page-break":
                before, after = attr(part, "page-before"), attr(part, "page-after")
                number = after or (str(int(before) + 1) if before.isdecimal() and len(before) < 9 else "")
                out.append(f'<span epub:type="pagebreak" title="{escape(number)}"></span>')
            elif kind == "note":
                out.append(f'<a epub:type="noteref" href="{self.address(attr(part, "href"))}">{self.inline(part)}</a>')
            elif kind == "a":
                href = attr(part, "href")
                href = self.address(href[1:]) if href.startswith("#") else escape(href)
                out.append(f'<a{self.name(part)} {FIGURE}="1" href="{href}">{self.inline(part, float_to)}</a>')  # never a note
            elif kind in INLINE:
                out.append(f"<{INLINE[kind]}{self.name(part)}>{self.inline(part, float_to)}</{INLINE[kind]}>")
            elif kind:
                look = LOOKS.get(kind, "")
                gap = " " if kind in BLOCKS else ""  # a paragraph where the format has only words
                out.append(f"{gap}<span{self.name(part)}{look}>{self.inline(part, float_to)}</span>{gap}")
            out.append(escape(part.tail or ""))
        return "".join(out)

    def address(self, name):
        name = name.removeprefix("#")
        return escape(f"{self.places.get(name, '')}#{name}")

    def lines(self, el, glue="<br/>"):
        """The paragraphs of el as lines of one."""
        return glue.join(self.inline(p) for p in el if local(p) == "p") if any(local(p) == "p" for p in el) else self.inline(el)

    def typed(self, el):
        """The paragraphs of el as lines with the spaces between their words. Those that only set the text of the file in
        order, at the ends of a paragraph that begins a new line there, do not count."""
        found = [self.inline(p) if local(p) == "p" else "" for p in el if local(p) in ("p", "br")]
        return "\n".join(line.strip() if line[:1] in "\r\n" else line for line in found)

    def before(self, el, level):
        """The title and the epigraphs of el. level: that of the heading, or 0 for a title that is no heading of a chapter."""
        out = []
        for part in el:
            if local(part) == "title":
                kind = f"h{min(level, 6)}" if level else "p"
                look = "" if level else ' class="subtitle"'
                out.append(f"<{kind}{self.name(part)}{look}>{self.lines(part)}</{kind}>")
                out += [self.signed(sub) for sub in part if local(sub) == "subscription"]
            elif local(part) == "epigraph":
                out.append(f'<div class="epigraph"{self.name(part)}>{self.blocks(part, 0, True)}</div>')
        return "".join(out)

    def signed(self, el, inside=False):
        """What stands under a text: the name of its author, a place and a date. inside: it is in a poem or a quote."""
        look = 'class="text-author"' if inside else 'style="text-align:right"'
        return "".join(f"<p {look}{self.name(p)}>{self.inline(p)}</p>" if local(p) == "p" else self.blocks([p], 0) for p in el)

    def blocks(self, parts, level, inside=False, float_to=""):
        """The blocks parts, one after the other. level: that of the headings of the sections among them."""
        out = []
        for el in parts:
            kind, name = local(el), self.name(el)
            if kind == "p":
                out.append(f"<p{name}>{self.inline(el, float_to)}</p>")
            elif kind == "section":
                out.append(self.section(el, level))
            elif kind == "subtitle":
                out.append(f'<p class="subtitle"{name}>{self.inline(el)}</p>')
            elif kind == "br":
                clear = attr(el, "clear")
                if clear == "page":
                    out.append(f'<hr {MARK}="part {extras.NEW_PAGE}"/>')
                elif not clear:
                    out.append(f'<p class="empty-line"{name}>\u00a0</p>')
            elif kind in ("ol", "ul"):
                out.append(self.before(el, 0) + self.items(el, kind))
            elif kind == "pre":
                out.append(self.before(el, 0) + f"<pre{name}>{self.typed(el)}</pre>" + self.under(el))
            elif kind == "blockquote":
                out.append(f"<blockquote{name}>{self.before(el, 0)}{self.blocks(self.rest(el), 0, True)}</blockquote>")
            elif kind == "poem":
                out.append(f'<div class="poem"{name}>{self.before(el, 0)}{self.blocks(self.rest(el), 0, True)}</div>')
            elif kind == "stanza":
                lines = "".join(f'<p class="v"{self.name(p)}>{self.inline(p)}</p>' if local(p) == "p" else '</div><div class="stanza">'
                                for p in el if local(p) in ("p", "br"))
                out.append(f'<div class="stanza">{self.before(el, 0)}{lines}</div>{self.under(el, True)}')
            elif kind == "table":
                out.append(self.before(el, 0) + self.table(el))
            elif kind == "subscription":
                out.append(self.signed(el, inside))
            elif kind == "div":
                out.append(self.box(el))
            elif kind == "img":
                out.append(f"<p>{self.image(el, float_to)}</p>")
            elif kind == "annotation":
                out.append(f"<blockquote{name}>{self.blocks(el, 0, True)}</blockquote>")
            elif kind and kind not in ("title", "epigraph", "fb3-relations", "fb3-classification", "clipped"):
                out.append(self.blocks(el, level, inside, float_to) if any(local(part) in BLOCKS or local(part) == "img" for part in el)
                           else f"<p{name}>{self.inline(el)}</p>")
        return "".join(out)

    @staticmethod
    def rest(el):
        return [part for part in el if local(part) not in ("title", "epigraph")]

    def under(self, el, inside=False):
        return "".join(self.signed(part, inside) for part in el if local(part) == "subscription")

    def items(self, el, kind):
        out, is_open = [f"<{kind}{self.name(el)}>"], False
        for part in el:
            if local(part) == "li":
                out.append(("</li>" if is_open else "") + f"<li{self.name(part)}>{self.inline(part)}")
                is_open = True
            elif local(part) in ("ol", "ul"):  # a list in the list belongs to the item before it
                out.append(("" if is_open else "<li>") + self.before(part, 0) + self.items(part, local(part)))
                is_open = True
        return "".join(out) + ("</li>" if is_open else "") + f"</{kind}>"

    def table(self, el):
        out = [f"<table{self.name(el)}>"]
        for row in el:
            if local(row) != "tr":
                continue
            out.append(f"<tr{self.name(row)}>")
            for cell in row:
                if local(cell) not in ("td", "th"):
                    continue
                spans = "".join(f' {key}="{attr(cell, key)}"' for key in ("colspan", "rowspan") if attr(cell, key).isdecimal())
                look = f'text-align:{attr(cell, "align") or attr(row, "align") or "left"};vertical-align:{attr(cell, "valign") or "top"}'
                held = self.before(cell, 0) + self.blocks(self.rest(cell), 0) if len(cell) else self.inline(cell)
                out.append(f'<{local(cell)}{self.name(cell)}{spans} style="{escape(look)}">{held}</{local(cell)}>')
            out.append("</tr>")
        return "".join(out) + "</table>"

    def box(self, el):
        """A block that stands out from the text: beside it, in a frame, or with a sign at its beginning."""
        side = attr(el, "float") if attr(el, "float") in ("left", "right") else ""
        marker = child(el, "marker")
        sign = "".join(self.image(img) for img in marker if local(img) == "img") if marker is not None else ""
        held = self.before(el, 0) + (f"<p>{sign}</p>" if sign else "") + self.blocks(
            [part for part in self.rest(el) if part is not marker], 0, float_to=side)
        frame = f' {FRAME}="{escape(extras.frame_text(extras.SIDES))}"' if attr(el, "border") in ("true", "1") else ""
        align = attr(el, "align")
        if frame or align in ("left", "right", "center"):  # these belong to each paragraph
            look = f' style="text-align:{align}"' if align in ("left", "right", "center") else ""
            held = held.replace("<p>", f"<p{frame}{look}>").replace("<p id=", f"<p{frame}{look} id=")
        return f"<div{self.name(el)}>{held}</div>"

    def section(self, el, level):
        fb2_cancel.check()
        return f"<section{self.name(el)}>{self.before(el, level)}{self.blocks(self.rest(el), level + 1)}</section>"

    def leave_out(self, parts):
        """Take out the sections parts and the notes that only they refer to."""
        def called(where):
            return {attr(note, "href").removeprefix("#") for note in where.iter(etree.Element) if local(note) == "note"}
        gone = set()
        for el in parts:
            gone |= called(el)
            if el.getparent() is not None:
                el.getparent().remove(el)
        gone -= called(self.text)
        for note in [note for note in self.text.iter(etree.Element) if local(note) == "notebody" and attr(note, "id") in gone]:
            note.getparent().remove(note)

    def note(self, el):
        mark = self.own_marks.get(attr(el, "id"), "")
        typed = f' {NOTE_MARK}="{escape(mark)}"' if mark else ""
        title = words(child(el, "title")).strip("[](){}. ")
        head = "" if title.isdecimal() or title and title == mark else self.before(el, 0)  # the number is written anyway
        return f'<aside epub:type="footnote"{self.name(el)}{typed}>{head}{self.blocks(self.rest(el), 0)}</aside>'

    def pages(self):
        """[(name, page of the e-book)]: one for each section of the first level, and one for the notes."""
        if not self.is_fragment:  # these stand in the sample of the book instead of the full text
            self.leave_out([el for el in self.text.iter(etree.Element) if attr(el, "output") == "trial-only"])
        sections = [el for el in self.text if local(el) not in ("title", "epigraph", "notes")]
        notes = [el for el in self.text if local(el) == "notes"]
        self.places = {}  # id -> the page that it is on
        for n, el in enumerate(sections):
            self.places.update((attr(part, "id"), f"text{n}.xhtml") for part in el.iter(etree.Element) if attr(part, "id"))
        for el in notes:
            self.places.update((attr(part, "id"), "notes.xhtml") for part in el.iter(etree.Element) if attr(part, "id"))
        self.own_marks = {}  # id of a note -> the mark that the book itself gives it
        for el in self.text.iter(etree.Element):
            if local(el) == "note" and attr(el, "autotext") == "keep" and not any(c.isdecimal() for c in words(el)):
                self.own_marks.setdefault(attr(el, "href").removeprefix("#"), extras.typed_mark(words(el).strip("[](){} ")))
        out = []
        title = child(self.text, "title")
        epigraphs = [el for el in self.text if local(el) == "epigraph"]
        self.has_title = bool(epigraphs) or title is not None and words(title).lower() != self.info["title"].lower()
        if self.has_title:
            out.append(("title.xhtml", self.before(self.text, 1)))
        out += [(f"text{n}.xhtml", self.blocks([el], 1)) for n, el in enumerate(sections)]
        held = "".join(self.note(el) for group in notes for el in group if local(el) == "notebody")
        if held:
            out.append(("notes.xhtml", f'<section epub:type="footnotes">{held}</section>'))
        return [(name, XHTML % text) for name, text in out if text]

    # ---------- the details of the book ----------
    def details(self):
        about = self.about
        paper = child(about, "paper-publish-info")
        paper = paper if paper is not None else etree.Element("none")
        written = child(about, "written")
        date = child(written, "date")
        note = child(about, "annotation")
        series = []

        def sequences(el):
            for part in el:
                if local(part) == "sequence":
                    if words(child(part, "title", "main")):
                        series.append((words(child(part, "title", "main")), attr(part, "number")))
                    sequences(part)
        sequences(about)
        people = {}
        for person in child(about, "fb3-relations") if child(about, "fb3-relations") is not None else ():
            if local(person) == "subject":
                name = " ".join(filter(None, (words(child(person, key)) for key in ("first-name", "middle-name", "last-name"))))
                people.setdefault(attr(person, "link"), []).append(name or words(child(person, "title", "main")))
        kinds = child(about, "fb3-classification")
        isbn = child(paper, "isbn") if child(paper, "isbn") is not None else child(about, "document-info", "isbn")
        return {
            "title": words(child(about, "title", "main")), "subtitle": words(child(about, "title", "sub")), "people": people,
            "language": words(child(about, "lang")), "series": series, "publisher": attr(paper, "publisher"), "isbn": words(isbn),
            "date": (attr(date, "value") or words(date) if date is not None else "") or attr(paper, "year"),
            "subjects": [words(el) for el in kinds if local(el) == "subject" and words(el)] if kinds is not None else [],
            "description": "".join(f"<p>{escape(words(p))}</p>" for p in note if words(p)) if note is not None else "",
        }

    def package(self, pages):
        info = self.info
        meta = [f'<dc:title id="t">{escape(info["title"])}</dc:title>']
        if info["subtitle"]:
            meta.append(f'<dc:title id="s">{escape(info["subtitle"])}</dc:title>'
                        '<meta refines="#s" property="title-type">subtitle</meta>')
        meta += [f"<dc:creator>{escape(name)}</dc:creator>" for name in info["people"].get("author", ())]
        for role, code in ROLES.items():
            for n, name in enumerate(info["people"].get(role, ())):
                meta.append(f'<dc:contributor id="{role}{n}">{escape(name)}</dc:contributor><meta refines="#{role}{n}" '
                            f'property="role" scheme="marc:relators">{code}</meta>')
        meta += [f"<dc:{key}>{escape(info[key])}</dc:{key}>" for key in ("language", "publisher", "description", "date") if info[key]]
        if info["isbn"]:
            meta.append(f'<dc:identifier>urn:isbn:{escape(info["isbn"])}</dc:identifier>')
        meta += [f"<dc:subject>{escape(subject)}</dc:subject>" for subject in info["subjects"]]
        for n, (name, number) in enumerate(info["series"]):
            meta.append(f'<meta property="belongs-to-collection" id="c{n}">{escape(name)}</meta>'
                        f'<meta refines="#c{n}" property="collection-type">series</meta>'
                        + (f'<meta refines="#c{n}" property="group-position">{escape(number)}</meta>' if number else ""))
        items = "".join(f'<item id="p{n}" href="{name}" media-type="application/xhtml+xml"/>' for n, (name, _) in enumerate(pages))
        for n, (name, shown) in enumerate(self.pictures.items()):
            media = MEDIA.get(posixpath.splitext(shown)[1], "image/jpeg")
            items += f'<item id="i{n}" href="{escape(shown)}" media-type="{media}"/>'
            if name == self.cover:
                meta.append(f'<meta name="cover" content="i{n}"/>')
        spine = "".join(f'<itemref idref="p{n}"/>' for n in range(len(pages)))
        return ('<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata '
                f'xmlns:dc="http://purl.org/dc/elements/1.1/">{"".join(meta)}</metadata><manifest>{items}</manifest>'
                f"<spine>{spine}</spine></package>")

    def write(self, out):
        """Write the book into the file object out as an e-book."""
        self.info = self.details()
        pages = self.pages()
        if not pages:
            raise DocumentError(f"{self.src} is not a valid FB3 book: it has no text")
        if self.cover:
            self.picture(self.cover)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as zf:
            zf.writestr("META-INF/container.xml", '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                                                  '<rootfile full-path="content.opf"/></rootfiles></container>')
            zf.writestr("content.opf", self.package(pages))
            for name, text in pages:
                zf.writestr(name, text)
            for name, shown in self.pictures.items():
                fb2_cancel.check()
                try:
                    if name in self.names:
                        zf.writestr(shown, self.zf.read(self.names[name]))
                except ZipTooLarge:
                    self.warnings.append(f'Picture "{posixpath.basename(name)}" unpacks to far more than its size, '
                                         f"so it was left out for safety.")
                except (RuntimeError, NotImplementedError, zipfile.BadZipFile, zlib.error):
                    pass  # damaged, locked or packed in an unknown way: the reader of the e-book says that it is missing
        out.seek(0)


def title_of_book(root):
    """The title and the epigraphs before the first section are read as a section of their own: they belong to the whole
    text, where FB2 has a place for them."""
    text = next(el for el in root if local(el) == "body")
    first = child(text, "section")
    held = [el for el in first if local(el) in ("title", "epigraph")] if first is not None else []
    if not held or any(local(el) not in ("title", "epigraph", "empty-line") for el in first) or len(text) < 2:
        return
    text.remove(first)
    text[:0] = held


def fb3_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the FB3 file src; raises DocumentError if it cannot be read. data, if given, is a file
    object with the book (for a book inside a zip archive)."""
    try:
        with open_zip(data if data is not None else src, src) as zf, tempfile.TemporaryFile(prefix="~konvertum-") as out:
            book = Fb3(src, zf)
            book.write(out)
            root, warnings = epub_book(src, version, labels, out, marked=True)
            if book.has_title:
                title_of_book(root)
            return root, book.warnings + warnings
    except (ZipTooLarge, EpubError) as exc:
        raise DocumentError(str(exc).replace("EPUB book", "FB3 book")) from exc
    except (KeyError, zipfile.BadZipFile, etree.XMLSyntaxError) as exc:
        raise DocumentError(f"{src} is not a valid FB3 book: {exc}") from exc
