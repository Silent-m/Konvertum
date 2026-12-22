"""Word (.docx) to FictionBook 2 (.fb2), the opposite direction of fb2_to_docx.

Headings become nested sections, Word footnotes and endnotes become FB2 notes, and pictures,
tables, links, quotes and bold, italic, struck-out, raised and lowered text are kept. The
book's title, authors, language and annotation come from the file's details.
"""
import base64
import datetime
import io
import posixpath
import re
import uuid
import zipfile
from pathlib import Path

from lxml import etree

import fb2_cancel
import fb2_changes
import fb2_math
from zip_limits import (
    MAX_ELEMENTS, OFFICE_MARKS, TooManyElements, ZipTooLarge, check_elements, check_ratio, check_zip, is_number, open_zip,
    too_many)

FB = "http://www.gribuser.ru/xml/fictionbook/2.0"
XLINK = "http://www.w3.org/1999/xlink"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
V = "urn:schemas-microsoft-com:vml"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
RT_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
RT_ENDNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
RT_NUMBERING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
CT_WITH_MACROS = "application/vnd.ms-word.document.macroEnabled.main+xml"  # the text of a .docm file
MACRO_PART = "vbaproject.bin"  # the part of a Word file that holds its macros
MACROS_MESSAGE = "This document contains macros (small programs). They were left out."
HREF = "{%s}href" % XLINK
MAX_DOCX_SIZE = 512 * 1024 * 1024  # for the file itself and for all its parts together, unpacked
WEB_LINK = re.compile(r"^(https?|ftp|mailto|tel):", re.I)  # the only links carried into the FB2 book
KEPT_PICTURES = {"image/jpeg": "jpg", "image/png": "png"}
CONVERTIBLE_PICTURES = ("image/gif", "image/bmp", "image/tiff", "image/webp", "image/x-ms-bmp")
NOTES_TITLES = {"ru": "Примечания", "uk": "Примітки", "be": "Заўвагі"}
MONOSPACE = re.compile(r"courier|consolas|mono|menlo|lucida console", re.I)
SERIES_SUBJECT = re.compile(r"^(.+), (?:book|книга|кніга) (\S+)$")


def comments_note(count):
    """The message about comments that were left out of the book, as a list."""
    return [f"The document has {count} comment(s) in the margin. They were left out."] if count else []


def leave_out_deleted(root):
    """Take out of root the table rows that were deleted with Track Changes, and join each paragraph whose end was
    deleted with the paragraph after it, as Word does when the changes are accepted. (Deleted words are passed over
    when the text is read.)"""
    for mark in list(root.iterfind(f".//{w('tr')}/{w('trPr')}/{w('del')}")):
        row = mark.getparent().getparent()
        table = row.getparent()
        if table is not None:
            table.remove(row)
            if table.tag == w("tbl") and table.find(w("tr")) is None and table.getparent() is not None:
                table.getparent().remove(table)
    waiting, last = [], None  # what goes to the next paragraph, and the last paragraph it comes from
    ends = [p for p in root.iter(w("p")) if any(
        p.find(f"{w('pPr')}/{w('rPr')}/{w(name)}") is not None for name in ("del", "moveFrom"))]
    for p in ends:
        fb2_cancel.check()
        after = p.getnext()
        content = [c for c in p if c.tag != w("pPr")]
        if last is not p:
            waiting = []
        if after is None or after.tag != w("p"):  # nothing to join it with: only an empty paragraph goes
            if not waiting and all(c.tag in (w("del"), w("moveFrom")) for c in content) and (
                    after is not None or p.getprevious() is not None and p.getparent().tag != w("tc")):
                p.getparent().remove(p)
            else:
                put_first(p, waiting)
            waiting, last = [], None
            continue
        waiting += content
        p.getparent().remove(p)
        last = after
        if after.find(f"{w('pPr')}/{w('rPr')}/{w('del')}") is None and \
                after.find(f"{w('pPr')}/{w('rPr')}/{w('moveFrom')}") is None:
            put_first(after, waiting)
            waiting, last = [], None


def put_first(p, content):
    """Put the elements content at the start of the paragraph p, after its properties."""
    start = 1 if len(p) and p[0].tag == w("pPr") else 0
    p[start:start] = content


class DocxError(Exception):
    """The file is not a Word document this converter can read."""


def w(name):
    return "{%s}%s" % (W, name)


def fb(name):
    return "{%s}%s" % (FB, name)


def local(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def on(el):
    """A Word on/off property such as <w:b/> or <w:b w:val="0"/>."""
    return el is not None and el.get(w("val"), "true").lower() not in ("0", "false", "off", "none")


def add_text(el, text):
    """Append text at the end of el, after its last child if it has one."""
    if not text:
        return
    if len(el):
        el[-1].tail = (el[-1].tail or "") + text
    else:
        el.text = (el.text or "") + text


def has_content(el):
    return bool((el.text or "").strip()) or any(
        local(c.tag) == "image" or has_content(c) or (c.tail or "").strip() for c in el)


def split_name(name):
    """first, middle, last from "First Middle Last"; a single word is a nickname."""
    parts = name.split()
    if len(parts) == 1:
        return None, None, None, parts[0]
    if len(parts) == 2:
        return parts[0], None, parts[1], None
    return parts[0], " ".join(parts[1:-1]), parts[-1], None


def safe_parser():
    """An XML parser that expands no entities and fetches nothing, for parts of an untrusted file."""
    return etree.XMLParser(resolve_entities=False, no_network=True)


PICTURE_ENDINGS = (".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".webp")
PARAGRAPH_TAG = re.compile(rb"<(?:[A-Za-z][\w.-]*:)?p[\s/>]")
MAX_PART_ENTRIES = 200_000  # links and pictures that the parts name; each takes far more memory than a paragraph


def unpacked_size(src):
    """The size of all parts of the Word file src together, unpacked: a small file can hold gigabytes
    of packed zeros (a "zip bomb"). 0 if src is not a zip archive, which the Word reader then reports.
    Raises ZipTooLarge if a part unpacks to far more than its packed size, and TooManyElements if the
    parts hold too much markup: the Word reader reads them all, so they are measured first."""
    try:
        with open_zip(src) as zf:
            infos = zf.infolist()
            total = sum(info.file_size for info in infos)
            if total > MAX_DOCX_SIZE:
                return total
            for info in infos:
                check_ratio(info, src)
            marks = paragraphs = entries = 0
            for info in infos:
                name = info.filename.lower()
                if name.endswith(PICTURE_ENDINGS):
                    continue
                # Every other part is measured, whatever its name ends with: the list of contents can say that
                # a part of any name holds the text.
                data = zf.read(info)
                marks = check_elements(data, src, marks, per_element=OFFICE_MARKS)
                paragraphs += len(PARAGRAPH_TAG.findall(data))
                if name.endswith(".rels") or name == "[content_types].xml":
                    entries += data.count(b"<")
                if paragraphs > MAX_ELEMENTS or entries > MAX_PART_ENTRIES:
                    raise TooManyElements(too_many(src))
            return total
    except ZipTooLarge:
        raise
    except (OSError, zipfile.BadZipFile):
        return 0


def is_strict(src):
    """True for a .docx file saved in Word's "Strict Open XML" variant."""
    try:
        with open_zip(src) as zf:
            return b"purl.oclc.org/ooxml" in zf.read("_rels/.rels")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False


def strict_message(src):
    return (f"{src} is saved as \"Strict Open XML\", which cannot be read. Open it in Word "
            f"and save it as an ordinary Word document (.docx) first.")


def has_macros(src):
    """True if the Word file src holds macros. They are only looked for by name, never read or run."""
    with open_zip(src) as zf:
        return any(posixpath.basename(name).lower() == MACRO_PART for name in zf.namelist())


def open_word(src):
    """The Word document src (a path or a file object). python-docx refuses a document with macros (.docm),
    although its text is kept in the same way as in a .docx file."""
    from docx.opc.constants import CONTENT_TYPE as CT
    from docx.opc.part import PartFactory
    from docx.package import Package
    from docx.parts.document import DocumentPart

    PartFactory.part_type_for[CT_WITH_MACROS] = DocumentPart
    part = Package.open(src).main_document_part
    if part.content_type not in (CT.WML_DOCUMENT_MAIN, CT_WITH_MACROS):
        raise ValueError(f"file '{src}' is not a Word file, content type is '{part.content_type}'")
    return part.document


def without_missing_parts(src):
    """A copy of the Word file src, as a file object, without the links between its parts that lead to
    parts it does not hold, so that the Word reader can open the rest; None if there are none."""
    out = io.BytesIO()
    removed = 0
    with open_zip(src) as zf:
        names = set(zf.namelist())
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as copy:
            for info in zf.infolist():
                data = zf.read(info)
                if info.filename.endswith(".rels"):
                    folder = posixpath.dirname(posixpath.dirname(info.filename))
                    root = etree.fromstring(data, safe_parser())
                    for rel in list(root):
                        target = rel.get("Target") or ""
                        if rel.get("TargetMode") == "External" or "://" in target:
                            continue
                        name = target.lstrip("/") if target.startswith("/") else \
                            posixpath.normpath(posixpath.join(folder, target))
                        if name not in names:
                            root.remove(rel)
                            removed += 1
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                copy.writestr(info, data)
    if not removed:
        return None
    out.seek(0)
    return out


class Book:
    """Reads one .docx file and builds the FB2 tree. version names this program in the
    book's details; labels are the labels of fb2_to_docx's book information page."""

    def __init__(self, src, version="", labels=None):
        self.version = version
        self.labels = labels or {}
        from docx.opc.exceptions import PackageNotFoundError

        src = Path(src)
        if src.suffix.lower() == ".doc":
            raise DocxError("Old Word .doc files cannot be read. Open the file in Word and save it as .docx first.")
        unpacked = 0
        try:
            check_zip(src)
            unpacked = unpacked_size(src)
        except ZipTooLarge as exc:
            raise DocxError(str(exc)) from exc
        except OSError:
            pass  # reported below by the Word reader
        try:
            if src.stat().st_size > MAX_DOCX_SIZE or unpacked > MAX_DOCX_SIZE:
                raise DocxError(f"{src} is too large to convert")
            try:
                self.doc = open_word(str(src))
            except KeyError:  # a part that the file names is not in it, such as a picture
                if is_strict(src):
                    raise
                data = without_missing_parts(src)
                if data is None:
                    raise
                self.doc = open_word(data)
            self.doc.element.body  # a "Strict Open XML" file can open, but without a body
        except (PackageNotFoundError, zipfile.BadZipFile, KeyError, ValueError, AttributeError,
                etree.XMLSyntaxError) as exc:
            if is_strict(src):
                raise DocxError(strict_message(src)) from exc
            raise DocxError(f"{src} is not a valid Word file: {exc}") from exc
        self.src = src
        self.part = self.doc.part
        self.warnings = []  # a missing picture is named when the reader comes to it
        if has_macros(src):
            self.warnings.append(MACROS_MESSAGE)
        self.styles = {}  # style id -> lower-case style name
        self.style_levels = {}  # style id -> outline level from the style
        self.style_numbering = {}  # style id -> its list numbering, as in "List Bullet"
        for style in self.doc.styles.element.iterfind(w("style")):
            sid = style.get(w("styleId"))
            name = style.find(w("name"))
            self.styles[sid] = (name.get(w("val")) if name is not None else sid or "").lower()
            num = style.find(f"{w('pPr')}/{w('numPr')}")
            if num is not None:
                self.style_numbering[sid] = num
            lvl = style.find(f"{w('pPr')}/{w('outlineLvl')}")
            if lvl is not None and is_number(lvl.get(w("val"))):
                self.style_levels[sid] = int(lvl.get(w("val"))) + 1
        self.binaries = {}  # picture part name -> (binary id, content type, bytes)
        self.notes = []  # (note number, [paragraph elements])
        self.note_numbers = {}  # ("footnote" or "endnote", Word id) -> number
        self.rel_part = self.part  # the part whose links and pictures are being read
        self.note_part = {}
        self.word_notes = {"footnote": self.note_parts(RT_FOOTNOTES, "footnote"),
                           "endnote": self.note_parts(RT_ENDNOTES, "endnote")}
        self.pending = []  # paragraphs of text boxes, placed after the paragraph that holds them
        self.built_formulas = 0  # formulas with fractions, roots and the like, written in one line
        self.numbering = self.read_numbering()
        self.counters = {}  # list -> {level: the number reached}
        self.in_toc = False  # inside Word's table of contents field
        body = self.doc.element.body
        self.struck = False  # inside deleted text, which is kept only if the user chose so
        if not fb2_changes.kept():
            leave_out_deleted(body)
        # Bookmarks that links point to; Word's own table of contents marks (_Toc...) are left out.
        self.targets = {h.get(w("anchor")) for h in body.iter(w("hyperlink")) if h.get(w("anchor"))}
        for instr in body.iter(w("instrText")):
            m = re.match(r'\s*HYPERLINK\s+\\l\s+"([^"]+)"', instr.text or "")
            if m:
                self.targets.add(m.group(1))
        self.targets = {t for t in self.targets if not t.startswith("_Toc")}
        self.ids = {}  # bookmark name -> FB2 id

    def comments(self):
        """How many comments the Word file has."""
        return sum(1 for _ in self.doc.element.body.iter(w("commentReference")))

    # ---------- reading helpers ----------
    def note_parts(self, reltype, kind):
        for rel in self.part.rels.values():
            if rel.reltype == reltype and not rel.is_external:
                self.note_part[kind] = rel.target_part
                root = etree.fromstring(rel.target_part.blob, safe_parser())
                if not fb2_changes.kept():
                    leave_out_deleted(root)
                return {n.get(w("id")): n for n in root.iterfind(w(kind))
                        if n.get(w("type")) in (None, "normal")}
        return {}

    def read_numbering(self):
        """(numId, level) -> number format, such as "bullet" or "decimal"."""
        formats = {}
        for rel in self.part.rels.values():
            if rel.reltype != RT_NUMBERING or rel.is_external:
                continue
            root = etree.fromstring(rel.target_part.blob, safe_parser())
            abstract = {}
            for ab in root.iterfind(w("abstractNum")):
                abstract[ab.get(w("abstractNumId"))] = {
                    lvl.get(w("ilvl")): (lvl.find(w("numFmt")).get(w("val"))
                                         if lvl.find(w("numFmt")) is not None else "decimal")
                    for lvl in ab.iterfind(w("lvl"))}
            for num in root.iterfind(w("num")):
                ref = num.find(w("abstractNumId"))
                if ref is not None:
                    for ilvl, fmt in abstract.get(ref.get(w("val")), {}).items():
                        formats[(num.get(w("numId")), ilvl)] = fmt
        return formats

    def style_name(self, p):
        sid = p.find(f"{w('pPr')}/{w('pStyle')}")
        sid = sid.get(w("val")) if sid is not None else None
        return sid, self.styles.get(sid, (sid or "").lower())

    def heading_level(self, p, sid, name):
        m = re.fullmatch(r"heading (\d)", name)
        if m:
            return int(m.group(1))
        lvl = p.find(f"{w('pPr')}/{w('outlineLvl')}")
        if lvl is not None and is_number(lvl.get(w("val"))) and int(lvl.get(w("val"))) < 9:
            return int(lvl.get(w("val"))) + 1
        return self.style_levels.get(sid) if sid and self.style_levels.get(sid, 10) < 10 else None

    def list_prefix(self, p, sid):
        num = p.find(f"{w('pPr')}/{w('numPr')}")
        style_num = self.style_numbering.get(sid)
        if num is None:
            num = style_num
        if num is None:
            return ""
        num_id = num.find(w("numId"))
        if num_id is None and style_num is not None:
            num_id = style_num.find(w("numId"))
        ilvl = num.find(w("ilvl"))
        num_id = num_id.get(w("val")) if num_id is not None else None
        ilvl = ilvl.get(w("val")) if ilvl is not None else "0"
        if not num_id or num_id == "0":
            return ""
        fmt = self.numbering.get((num_id, ilvl), "decimal")
        level = int(ilvl) if is_number(ilvl) else 0
        counters = self.counters.setdefault(num_id, {})
        for deeper in [k for k in counters if k > level]:
            del counters[deeper]  # a higher item starts the deeper levels again
        n = counters[level] = counters.get(level, 0) + 1
        indent = " " * 4 * level
        if fmt == "bullet":
            return indent + "• "
        if fmt == "none":
            return indent
        if fmt in ("lowerLetter", "upperLetter"):
            letter = chr(ord("a") + (n - 1) % 26)
            return indent + (letter.upper() if fmt == "upperLetter" else letter) + ") "
        return indent + f"{n}. "

    def fb2_id(self, name):
        if name not in self.ids:
            self.ids[name] = f"b{len(self.ids) + 1}"
        return self.ids[name]

    # ---------- pictures ----------
    def picture(self, rid, name):
        """The binary id for the picture with relationship id rid, or None."""
        rel = self.rel_part.rels.get(rid)
        if rel is None or rel.is_external:
            self.warnings.append(f'Picture "{name}" is not stored in the Word file, so it was left out.')
            return None
        part = rel.target_part
        key = str(part.partname)
        if key in self.binaries:
            return self.binaries[key][0]
        ctype, data = part.content_type, part.blob
        shown = Path(key).name
        from fb2_to_docx import too_many_pixels
        if ctype in KEPT_PICTURES and too_many_pixels(data):  # the header only: nothing is unpacked
            self.warnings.append(f'Picture "{shown}" is far too large (more than 80 million pixels), '
                                 f'so it was left out for safety.')
            return None
        if ctype not in KEPT_PICTURES:
            if ctype not in CONVERTIBLE_PICTURES:
                self.warnings.append(f'Picture "{shown}" is a drawing in a format that FB2 cannot hold '
                                     f'(such as EMF or WMF), so it was left out.')
                return None
            try:
                from fb2_to_docx import open_image
                with open_image(data) as img:  # refuses decompression bombs, as for FB2 books
                    img.seek(0)
                    out = io.BytesIO()
                    img.convert("RGBA" if img.mode in ("P", "RGBA", "LA") else "RGB").save(out, "PNG")
                ctype, data = "image/png", out.getvalue()
            except Exception as exc:  # Pillow missing, or the picture is damaged or far too large
                if type(exc).__name__ == "DecompressionBombError":
                    self.warnings.append(f'Picture "{shown}" is far too large (more than 80 million pixels), '
                                         f'so it was left out for safety.')
                    return None
                self.warnings.append(f'Picture "{shown}" is damaged or in an unknown format, so it was left out.')
                return None
        bid = f"img{len(self.binaries) + 1}.{KEPT_PICTURES[ctype]}"
        self.binaries[key] = (bid, ctype, data)
        return bid

    def drawing_pictures(self, el):
        """Binary ids of the pictures in a <w:drawing> or <w:pict>."""
        ids = []
        blips = [b.get("{%s}embed" % R) or b.get("{%s}link" % R) for b in el.iter("{%s}blip" % A)]
        blips += [d.get("{%s}id" % R) for d in el.iter("{%s}imagedata" % V)]
        names = [d.get("name") or d.get("descr") for d in el.iter() if local(d.tag) == "docPr"]
        for i, rid in enumerate(r for r in blips if r):
            bid = self.picture(rid, names[i] if i < len(names) and names[i] else f"picture {rid}")
            if bid:
                ids.append(bid)
        boxes = [t for t in el.iter() if local(t.tag) == "txbxContent"]
        if boxes:
            self.pending.append(boxes[0])  # Word stores a text box twice, for old and new versions
        elif not blips:
            self.warnings.append("A chart or shape drawn in Word cannot be converted, so it was left out.")
        return ids

    # ---------- text inside a paragraph ----------
    def runs(self, el, out):
        """Write the runs under el (a paragraph, link or similar) into out, an Inline."""
        for child in el:
            tag = local(child.tag)
            if child.tag == w("r"):
                self.run(child, out)
            elif child.tag == w("hyperlink"):
                if out.field_skip:
                    continue
                target = None
                rid = child.get("{%s}id" % R)
                rels = self.rel_part.rels
                if rid and rid in rels and rels[rid].is_external:
                    target = rels[rid].target_ref
                elif child.get(w("anchor")):
                    target = "#" + self.fb2_id(child.get(w("anchor")))
                if target and not out.link:
                    out.open_link(target)
                    self.runs(child, out)
                    out.close_link()
                else:
                    self.runs(child, out)
            elif child.tag == w("bookmarkStart"):
                if child.get(w("name")) in self.targets:
                    out.anchors.append(self.fb2_id(child.get(w("name"))))
            elif child.tag == w("del") and fb2_changes.kept():
                before, self.struck = self.struck, True
                self.runs(child, out)
                self.struck = before
            elif child.tag in (w("del"), w("moveFrom")) or tag in ("pPr", "rPr", "proofErr"):
                continue
            elif child.tag == w("fldSimple"):
                instr = (child.get(w("instr")) or "").strip()
                m = re.match(r'HYPERLINK\s+(?:\\l\s+)?"([^"]+)"', instr)
                if m and not out.link:
                    url = m.group(1)
                    out.open_link(url if "\\l" not in instr else "#" + self.fb2_id(url))
                    self.runs(child, out)
                    out.close_link()
                elif not instr.upper().startswith(("PAGE", "NUMPAGES")):
                    self.runs(child, out)
            elif child.tag == "{%s}AlternateContent" % MC:
                choice = child.find("{%s}Choice" % MC)
                if choice is None:
                    choice = child.find("{%s}Fallback" % MC)
                if choice is not None:
                    self.runs(choice, out)
            elif tag in ("oMath", "oMathPara"):
                if out.field_skip or out.in_toc_field:
                    continue
                for text, level in fb2_math.formula(child):
                    out.text(text, {level} if level else ())
                self.built_formulas += fb2_math.is_built(child)
            elif tag in ("ins", "moveTo", "smartTag", "customXml", "sdt", "sdtContent", "dir", "bdo"):
                self.runs(child, out)

    def run(self, r, out):
        props = r.find(w("rPr"))
        fmt = {"strikethrough"} if self.struck else set()
        if props is not None:
            if on(props.find(w("b"))):
                fmt.add("strong")
            if on(props.find(w("i"))):
                fmt.add("emphasis")
            if on(props.find(w("strike"))) or on(props.find(w("dstrike"))):
                fmt.add("strikethrough")
            va = props.find(w("vertAlign"))
            if va is not None and va.get(w("val")) in ("superscript", "subscript"):
                fmt.add("sup" if va.get(w("val")) == "superscript" else "sub")
            fonts = props.find(w("rFonts"))
            if fonts is not None and MONOSPACE.search(fonts.get(w("ascii")) or fonts.get(w("hAnsi")) or ""):
                fmt.add("code")
            style = props.find(w("rStyle"))
            name = self.styles.get(style.get(w("val")), "") if style is not None else ""
            if name in ("strong",) or name.endswith(" strong"):
                fmt.add("strong")
            if name in ("emphasis",) or name.endswith(" emphasis"):
                fmt.add("emphasis")
            if "code" in name or "html" in name and "typewriter" in name:
                fmt.add("code")
            if on(props.find(w("vanish"))) or on(props.find(w("webHidden"))):
                return
        self.run_content(list(r), fmt, out)

    def run_content(self, children, fmt, out):
        fb2_cancel.check()
        for child in children:
            tag = local(child.tag)
            if child.tag == w("fldChar"):
                out.field_char(child.get(w("fldCharType")), self)
            elif child.tag == w("instrText"):
                out.field_instr(child.text or "")
            elif out.field_skip or out.in_instr:
                continue
            elif child.tag == w("t") or child.tag == w("delText") and self.struck:
                out.text(child.text or "", fmt)
            elif tag in ("tab", "ptab"):
                out.text(" ", fmt)
            elif tag in ("br", "cr"):
                if child.get(w("type")) in ("page", "column"):
                    out.only_break = True
                else:
                    out.line_break()
            elif tag == "noBreakHyphen":
                out.text("‑", fmt)
            elif tag == "softHyphen":
                out.text("­", fmt)
            elif tag in ("footnoteReference", "endnoteReference"):
                kind = tag[:-len("Reference")]
                number = self.note(kind, child.get(w("id")))
                if number:
                    out.note(number)
            elif tag in ("drawing", "pict", "object"):
                for bid in self.drawing_pictures(child):
                    out.image(bid)
            elif child.tag == "{%s}AlternateContent" % MC:
                choice = child.find("{%s}Choice" % MC)
                if choice is None:
                    choice = child.find("{%s}Fallback" % MC)
                if choice is not None:
                    self.run_content(list(choice), fmt, out)

    def note(self, kind, word_id):
        key = (kind, word_id)
        if key in self.note_numbers:
            return self.note_numbers[key]
        source = self.word_notes[kind].get(word_id)
        if source is None:
            return None
        number = len(self.notes) + 1
        self.note_numbers[key] = number
        self.notes.append((number, source, kind))
        return number

    def inline(self, el, prefix=""):
        """The paragraph el as a list of FB2 <p> lines (soft line breaks start a new line)."""
        out = Inline(self)
        if prefix:
            out.text(prefix)
        self.runs(el, out)
        return out

    # ---------- blocks ----------
    def blocks(self, container):
        """Block items in order: ("heading", level, Inline), ("p", Inline, style, alignment),
        ("table", element), ("image", ids), ("empty",)."""
        items = []
        for el in container:
            fb2_cancel.check()
            if el.tag == w("p"):
                items += self.paragraph(el)
            elif el.tag == w("tbl"):
                if not self.in_toc:
                    items.append(("table", self.table(el)))
            elif el.tag == w("sdt"):
                gallery = el.find(f"{w('sdtPr')}/{w('docPartObj')}/{w('docPartGallery')}")
                if gallery is not None and "contents" in (gallery.get(w("val")) or "").lower():
                    continue  # Word's table of contents
                content = el.find(w("sdtContent"))
                if content is not None:
                    items += self.blocks(content)
            elif local(el.tag) in ("customXml", "ins", "moveTo"):
                items += self.blocks(el)
        return items

    def paragraph(self, p):
        items = self.paragraph_items(p)
        while self.pending:
            box = self.pending.pop(0)
            items += self.blocks(box)
        return items

    def paragraph_items(self, p):
        sid, name = self.style_name(p)
        was_in_toc = self.in_toc
        out = Inline(self)
        if name.startswith("toc") or name == "table of contents" or name.startswith("table of figures"):
            out.field_skip = 1  # entries of a table of contents are left out
        out.in_toc_field = self.in_toc
        level = self.heading_level(p, sid, name)
        prefix = "" if level else self.list_prefix(p, sid)
        if prefix:
            out.text(prefix)
        self.runs(p, out)
        self.in_toc = out.in_toc_field
        if was_in_toc or name.startswith("toc") or name == "table of contents" or out.toc_seen:
            return []
        align = p.find(f"{w('pPr')}/{w('jc')}")
        align = align.get(w("val")) if align is not None else ""
        if not out.has_text():
            if out.images:
                return [("image", out.images)]
            if out.only_break:
                return []
            return [("empty",)]
        if level:
            return [("heading", level, out)]
        kind = "p"
        if name == "title":
            kind = "title"
        elif name in ("subtitle", "section subtitle"):
            kind = "subtitle"
        elif name in ("verse", "verse quote"):  # the program's own styles for poems (see BOOK_STYLES)
            return [("verse", out, align, name == "verse quote")]
        elif name == "poem title":
            kind = "poemtitle"
        elif name == "text author":
            kind = "textauthor"
        elif name in ("quote", "intense quote", "block text") or "quote" in name or "epigraph" in name:
            kind = "cite"
        return [(kind, out, align)]

    def table(self, tbl):
        table = etree.Element(fb("table"))
        spans = {}  # column -> [td, rowspan] of the cell that a vertical merge continues
        for tr in tbl.iterfind(w("tr")):
            row = etree.SubElement(table, fb("tr"))
            header = on(tr.find(f"{w('trPr')}/{w('tblHeader')}"))
            col = 0
            grid_before = tr.find(f"{w('trPr')}/{w('gridBefore')}")
            if grid_before is not None and is_number(grid_before.get(w("val"))):
                col += int(grid_before.get(w("val")))
            continued = []  # cells of earlier rows that this row continues
            for tc in tr.iterfind(w("tc")):
                pr = tc.find(w("tcPr"))
                span = pr.find(w("gridSpan")) if pr is not None else None
                span = int(span.get(w("val"))) if span is not None and is_number(span.get(w("val"))) else 1
                merge = pr.find(w("vMerge")) if pr is not None else None
                if merge is not None and merge.get(w("val"), "continue") == "continue" and col in spans:
                    spans[col][1] += 1
                    spans[col][0].set("rowspan", str(spans[col][1]))
                    continued.append(spans[col])
                    col += span
                    continue
                cell = etree.SubElement(row, fb("th" if header else "td"))
                if span > 1:
                    cell.set("colspan", str(span))
                out = Inline(self, cell)
                first = True
                for p in tc.iter(w("p")):
                    if not first:
                        out.text(" ")
                    first = False
                    self.runs(p, out)
                out.finish_cell()
                if merge is not None:
                    spans[col] = [cell, 1]
                else:
                    spans.pop(col, None)
                col += span
            if not len(row):
                # Every cell of the row continues a cell above it: the row is left out (FB2 has no
                # empty rows), so those cells span one row less.
                table.remove(row)
                for merged in continued:
                    merged[1] -= 1
                    if merged[1] > 1:
                        merged[0].set("rowspan", str(merged[1]))
                    else:
                        merged[0].attrib.pop("rowspan", None)
        return table if len(table) else None

    # ---------- the book ----------
    def build(self):
        items = self.blocks(self.doc.element.body)
        core = self.doc.core_properties
        author_text, comments = core_texts(core)
        title = (core.title or "").strip()
        cover = None
        body_title = None
        authors = [a.strip() for a in re.split(r"[;\n]" if ";" in author_text else r"[,\n]",
                                                  author_text) if a.strip()]
        # A picture before any text is the cover; a Title paragraph at the start is the book title.
        while items and items[0][0] == "empty":
            items.pop(0)
        if items and items[0][0] == "image" and len(items[0][1]) == 1:
            cover = items.pop(0)[1][0]
        while items and items[0][0] == "empty":
            items.pop(0)
        info = {}
        start = next((i for i, item in enumerate(items[:40]) if item[0] in ("title", "heading")), None)
        if start is not None and items[start][0] == "title" and self.info_lines(items[:start], core, info):
            del items[:start]  # the book information page that fb2_to_docx writes before the title
        else:
            info = {}
        if items and items[0][0] == "title":
            body_title = items.pop(0)[1]
            if not title:
                title = body_title.plain()
            if items and items[0][0] == "p" and authors and items[0][1].plain() in (
                    ", ".join(authors), "; ".join(authors)):
                items.pop(0)  # the authors line under the title, as fb2_to_docx writes it
        if not title:
            title = self.src.stem
        lang = self.language(items)

        root = etree.Element(fb("FictionBook"), nsmap={None: FB, "l": XLINK})
        desc = etree.SubElement(root, fb("description"))
        title_info = etree.SubElement(desc, fb("title-info"))
        etree.SubElement(title_info, fb("genre")).text = "unrecognised"
        for name in authors or ["Unknown"]:
            self.person(title_info, "author", name)
        etree.SubElement(title_info, fb("book-title")).text = title
        if comments.strip():
            annotation = etree.SubElement(title_info, fb("annotation"))
            for line in comments.strip().splitlines():
                if line.strip():
                    etree.SubElement(annotation, fb("p")).text = line.strip()
        if (core.keywords or "").strip():
            etree.SubElement(title_info, fb("keywords")).text = core.keywords.strip()
        if cover:
            page = etree.SubElement(title_info, fb("coverpage"))
            etree.SubElement(page, fb("image"), {HREF: "#" + cover})
        etree.SubElement(title_info, fb("lang")).text = lang
        for name in info.get("translator", []):
            self.person(title_info, "translator", name)
        series = info.get("series") or [m.groups() for m in [SERIES_SUBJECT.match((core.subject or "").strip())] if m]
        for name, number in series:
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
        if info.get("publisher") or info.get("isbn"):
            publish = etree.SubElement(desc, fb("publish-info"))
            for key in ("publisher", "city", "year", "isbn"):
                if info.get(key):
                    etree.SubElement(publish, fb(key)).text = info[key]

        body = etree.SubElement(root, fb("body"))
        if body_title is not None:
            body_title.into_title(etree.SubElement(body, fb("title")))
        self.sections(body, items)
        # Notes, which may refer to further notes, so the list can grow while it is written.
        if self.notes:
            notes = etree.SubElement(root, fb("body"), name="notes")
            head = etree.SubElement(notes, fb("title"))
            etree.SubElement(head, fb("p")).text = NOTES_TITLES.get(lang, "Notes")
            i = 0
            while i < len(self.notes):
                number, source, kind = self.notes[i]
                i += 1
                self.rel_part = self.note_part[kind]
                sec = etree.SubElement(notes, fb("section"), id=f"n{number}")
                etree.SubElement(etree.SubElement(sec, fb("title")), fb("p")).text = str(number)
                self.sections_content(sec, self.blocks(source))
                fix_section(sec)
        for bid, ctype, data in self.binaries.values():
            el = etree.SubElement(root, fb("binary"), id=bid)
            el.set("content-type", ctype)
            el.text = base64.b64encode(data).decode("ascii")
        return root

    def info_lines(self, items, core, info):
        """True if items are only a book information page (labels such as "Series:", the
        annotation, blank lines and the cover); its details are put into info."""
        labels = {}
        for lang_labels in self.labels.values():
            for key, label in lang_labels.items():
                if key != "book":
                    labels[label] = key
        labels["ISBN"] = "isbn"
        annotation = " ".join(core_texts(core)[1].split())
        found = False
        for item in items:
            if item[0] in ("empty", "image"):
                continue
            if item[0] != "p":
                return False
            text = item[1].plain()
            label, _, value = text.partition(": ")
            key = labels.get(label)
            if key and value:
                found = True
                if key == "series":
                    m = re.match(r"^(.+), \S+ (\S+)$", value)
                    info.setdefault("series", []).append(m.groups() if m else (value, ""))
                elif key == "translator":
                    info["translator"] = [v.strip() for v in value.split(",") if v.strip()]
                elif key == "publisher":
                    parts = [v.strip() for v in value.split(",")]
                    if parts and re.fullmatch(r"\d{4}", parts[-1]):
                        info["year"] = parts.pop()
                    if len(parts) > 1:
                        info["city"] = parts.pop()
                    info["publisher"] = ", ".join(parts)
                else:
                    info[key] = value
            elif not annotation or " ".join(text.split()) not in annotation:
                return False
        return found or bool(annotation)

    def person(self, parent, tag, name):
        el = etree.SubElement(parent, fb(tag))
        first, middle, last, nick = split_name(name)
        if nick:
            etree.SubElement(el, fb("nickname")).text = nick
            return
        etree.SubElement(el, fb("first-name")).text = first
        if middle:
            etree.SubElement(el, fb("middle-name")).text = middle
        etree.SubElement(el, fb("last-name")).text = last

    def language(self, items):
        lang = (self.doc.core_properties.language or "").strip()
        if not lang:
            el = self.doc.styles.element.find(
                f"{w('docDefaults')}/{w('rPrDefault')}/{w('rPr')}/{w('lang')}")
            lang = el.get(w("val"), "") if el is not None else ""
        lang = lang.split("-")[0].lower()
        sample = " ".join(i[-1 if i[0] == "heading" else 1].plain()
                          for i in items[:200] if i[0] in ("p", "heading", "cite"))
        cyrillic = len(re.findall("[а-яё]", sample, re.I))
        latin = len(re.findall("[a-z]", sample, re.I))
        if cyrillic > latin and lang not in ("ru", "uk", "be", "bg", "sr", "mk", "kk"):
            lang = "ru"  # the text is Cyrillic, whatever Word's default language says
        if not re.fullmatch(r"[a-z]{2,3}", lang):
            lang = "ru" if cyrillic > latin else "en"
        return lang

    def sections(self, body, items):
        """Nest the items into sections by heading level."""
        items = poems(items)
        stack = [(0, body)]  # (level, element)
        lead = []
        for item in items:
            if item[0] == "heading":
                level = item[1]
                while len(stack) > 1 and stack[-1][0] >= level:
                    stack.pop()
                parent = stack[-1][1]
                if parent is body and lead:
                    if body.find(fb("title")) is not None and not body.findall(fb("section")) and all(
                            i[0] in ("cite", "empty") for i in lead):
                        self.sections_content(body, [i for i in lead if i[0] == "cite"])  # epigraphs
                    else:
                        sec = etree.SubElement(body, fb("section"))
                        self.sections_content(sec, lead)
                    lead = []
                sec = etree.SubElement(parent, fb("section"))
                item[2].into_title(etree.SubElement(sec, fb("title")), sec)
                stack.append((level, sec))
            elif len(stack) == 1:
                lead.append(item)
            else:
                self.sections_content(stack[-1][1], [item])
        if lead or not any(local(c.tag) == "section" for c in body):
            sec = etree.SubElement(body, fb("section"))
            self.sections_content(sec, lead)
        for sec in reversed(list(body.iter(fb("section")))):  # inner sections first
            fix_section(sec)
        if not any(local(c.tag) == "section" for c in body):
            etree.SubElement(etree.SubElement(body, fb("section")), fb("empty-line"))

    def sections_content(self, sec, items):
        cite = None
        for item in items:
            kind = item[0]
            if kind != "cite":
                cite = None
            if kind == "empty":
                etree.SubElement(sec, fb("empty-line"))
            elif kind == "image":
                for bid in item[1]:
                    etree.SubElement(sec, fb("image"), {HREF: "#" + bid})
            elif kind == "poem" and len(item) > 2 and item[2]:  # a poem in a quote or an epigraph
                last = last_block(sec)
                if last is not None and local(last.tag) in ("cite", "epigraph") and last.find(fb("text-author")) is None:
                    while local(sec[-1].tag) == "empty-line":
                        sec.remove(sec[-1])
                    sec[-1].append(item[1])
                else:
                    starts = not any(local(c.tag) not in ("title", "epigraph") for c in sec)
                    etree.SubElement(sec, fb("epigraph" if starts and sec.find(fb("title")) is not None
                                             else "cite")).append(item[1])
            elif kind in ("table", "poem"):
                if item[1] is not None:
                    sec.append(item[1])
            elif kind == "cite":
                tag = "text-author" if item[2] in ("right", "end") else "p"
                if cite is None:  # a quote directly above is continued
                    last = last_block(sec)
                    if last is not None and local(last.tag) in ("cite", "epigraph") and (
                            tag == "text-author" or last.find(fb("text-author")) is None):
                        cite = last
                        while local(sec[-1].tag) == "empty-line":
                            sec.remove(sec[-1])
                if cite is not None and cite.find(fb("text-author")) is not None and tag == "p":
                    cite = None  # text after the author starts a new quote
                if cite is None:
                    starts = not any(local(c.tag) not in ("title", "epigraph") for c in sec)
                    cite = etree.SubElement(sec, fb("epigraph" if starts and sec.find(fb("title")) is not None
                                                     else "cite"))
                for line in item[1].lines():
                    line.tag = fb(tag)
                    cite.append(line)
            elif kind in ("p", "title", "subtitle"):
                for line in item[1].lines():
                    if kind != "p":
                        line.tag = fb("subtitle")
                        if len(line) == 1 and local(line[0].tag) == "strong" and not (line.text or "").strip() \
                                and not (line[0].tail or "").strip():
                            etree.strip_tags(line, fb("strong"))  # a subtitle is bold by its look
                    sec.append(line)
            elif kind == "heading":  # a heading inside a note
                for line in item[2].lines():
                    line.tag = fb("subtitle")
                    sec.append(line)


def poems(items):
    """The items with the program's own verse lines ("Verse" style) joined into poems: the "Poem Title"
    paragraphs before them are the poem's title (later ones, a stanza's), an empty paragraph between
    lines starts a new stanza, and "Text Author" paragraphs after them are the poem's author."""
    out, i, n = [], 0, len(items)

    def kind(at):
        return items[at][0] if at < n else None

    while i < n:
        if kind(i) not in ("poemtitle", "verse"):
            item = items[i]
            out.append(("p",) + item[1:] if item[0] in ("poemtitle", "textauthor") else item)
            i += 1
            continue
        start = i
        titles = []
        while kind(i) == "poemtitle":
            titles.append(items[i][1])
            i += 1
        if kind(i) != "verse":  # titles with no verse after them stay paragraphs
            out += [("p",) + item[1:] for item in items[start:i]]
            continue
        quote = items[i][3]
        poem = etree.Element(fb("poem"))
        if titles:
            title = etree.SubElement(poem, fb("title"))
            for inline in titles:
                for line in inline.lines():
                    line.tag = fb("p")
                    etree.strip_tags(line, fb("strong"))  # bold by its look
                    title.append(line)
        stanza = etree.SubElement(poem, fb("stanza"))
        while i < n:
            if kind(i) == "verse" and items[i][3] == quote:
                for line in items[i][1].lines():
                    line.tag = fb("v")
                    stanza.append(line)
                i += 1
            elif kind(i) == "empty" and kind(i + 1) in ("verse", "poemtitle", "textauthor"):
                i += 1  # between stanzas, or before the author
                if kind(i) != "textauthor":
                    stanza = etree.SubElement(poem, fb("stanza"))
            elif kind(i) == "poemtitle" and kind(i + 1) == "verse":
                if len(stanza):
                    stanza = etree.SubElement(poem, fb("stanza"))
                title = etree.SubElement(stanza, fb("title"))
                for line in items[i][1].lines():
                    line.tag = fb("p")
                    etree.strip_tags(line, fb("strong"))
                    title.append(line)
                i += 1
            else:
                break
        for st in poem.findall(fb("stanza")):
            if not len(st.findall(fb("v"))):
                poem.remove(st)
        while kind(i) == "textauthor" and not quote:
            for line in items[i][1].lines():
                line.tag = fb("text-author")
                if len(line) == 1 and local(line[0].tag) == "emphasis" and not (line.text or "").strip() \
                        and not (line[0].tail or "").strip():
                    etree.strip_tags(line, fb("emphasis"))  # the author is in italics by its look
                poem.append(line)
            i += 1
        if kind(i) == "empty" and kind(i + 1) not in ("empty",):
            i += 1  # the empty paragraph the program writes after each stanza
        out.append(("poem", poem, quote))
    return out


def fix_section(sec):
    """Make a section follow the FB2 rules: content after the title, either subsections
    or text but not both, no empty-line at the ends, and no picture before the first text."""
    children = list(sec)
    head = [c for c in children if local(c.tag) in ("title", "epigraph")]
    rest = [c for c in children if c not in head]
    subs = [c for c in rest if local(c.tag) == "section"]
    content = [c for c in rest if local(c.tag) != "section"]
    if subs and content:
        # Text before the first subsection goes into an untitled section of its own.
        first = rest.index(subs[0])
        wrap = etree.Element(fb("section"))
        for c in rest[:first]:
            wrap.append(c)
        subs[0].addprevious(wrap)
        fix_section(wrap)
        for c in rest[first:]:
            if local(c.tag) != "section":  # cannot happen with nesting by heading level
                sec.remove(c)
        return
    if subs:
        return
    while content and local(content[0].tag) == "empty-line":
        sec.remove(content.pop(0))
    while content and local(content[-1].tag) == "empty-line":
        sec.remove(content.pop())
    previous = None
    for c in list(content):
        if local(c.tag) == "empty-line" and previous == "empty-line":
            sec.remove(c)
            content.remove(c)
        previous = local(c.tag)
    if content and local(content[0].tag) == "image":
        first = content.pop(0)  # one picture may stand at the top, after the title
        if content and local(content[0].tag) == "image":
            content[0].addprevious(etree.Element(fb("empty-line")))
        if not content:
            first.addnext(etree.Element(fb("empty-line")))
    elif not content and head:
        sec.append(etree.Element(fb("empty-line")))
    elif not content and not head:
        sec.getparent().remove(sec)


def last_block(sec):
    """The last child of sec that is not an empty line, or None."""
    return next((c for c in reversed(sec) if local(c.tag) != "empty-line"), None)


MAX_INSTRUCTION = 20_000  # characters of a field's instruction (a link's address, say) that are kept


class Inline:
    """Collects the text of one paragraph as FB2 lines with formatting."""

    def __init__(self, book, target=None):
        self.book = book
        self.cell = target is not None
        self.lines_made = [target if target is not None else etree.Element(fb("p"))]
        self.waiting = []  # text that goes on where the last text ended, put there all at once by flush()
        self.leaf = None  # (format, element) of the last text written
        self.link = None  # the <a> being written
        self.anchors = []
        self.images = []  # pictures that stand alone (if the paragraph has no text)
        self.field_stack = []  # for each open field: [instruction, phase, link opened, skip]
        self.in_instr = False
        self.field_skip = 0
        self.in_toc_field = False
        self.toc_seen = False
        self.only_break = False
        self.has_inline_image = False

    @property
    def line_els(self):
        self.flush()
        return self.lines_made

    def flush(self):
        """Put the waiting text in its place. A paragraph can come in many thousands of pieces of the same
        format, and adding each to the text already there takes time that grows with the square of their number."""
        if self.waiting:
            text, self.waiting = "".join(self.waiting), []
            add_text(self.leaf[1], text)

    @property
    def current(self):
        return self.line_els[-1]

    def container(self):
        self.flush()
        return self.link if self.link is not None else self.current

    def text(self, text, fmt=frozenset()):
        if not text:
            return
        if self.field_skip or self.in_toc_field:
            return
        fmt = frozenset(fmt)
        parent = self.link if self.link is not None else self.lines_made[-1]
        if self.leaf is not None and self.leaf[0] == fmt and self.leaf[2] is parent:
            fb2_cancel.check()
            self.waiting.append(text)
            return
        self.flush()
        if not fmt:
            add_text(parent, text)
            self.leaf = (fmt, parent, parent)
            return
        el = parent
        for name in ("strong", "emphasis", "strikethrough", "sup", "sub", "code"):
            if name in fmt:
                el = etree.SubElement(el, fb(name))
        el.text = text
        self.leaf = (fmt, el, parent)

    def line_break(self):
        if self.cell or self.link is not None:
            self.text(" ")
            return
        self.line_els.append(etree.Element(fb("p")))
        self.leaf = None

    def open_link(self, href):
        if self.field_skip or self.in_toc_field:
            return
        if not href.startswith("#") and not WEB_LINK.match(href.strip()):
            return  # links to files on the computer or network, or to programs, are not carried over
        self.link = etree.SubElement(self.current, fb("a"), {HREF: href})
        self.leaf = None

    def close_link(self):
        self.flush()
        if self.link is not None and not has_content(self.link):
            parent = self.link.getparent()
            add_text(parent, self.link.tail or "")
            parent.remove(self.link)
        self.link = None
        self.leaf = None

    def note(self, number):
        if self.field_skip or self.in_toc_field:
            return
        a = etree.SubElement(self.current, fb("a"), {HREF: f"#n{number}", "type": "note"})
        a.text = f"[{number}]"
        self.leaf = None

    def image(self, bid):
        if self.field_skip or self.in_toc_field:
            return
        self.images.append(bid)
        etree.SubElement(self.container(), fb("image"), {HREF: "#" + bid})
        self.leaf = None
        self.has_inline_image = True

    # Word fields: { HYPERLINK "url" } becomes a link, { TOC } is left out, others show their result.
    def field_char(self, kind, book):
        if kind == "begin":
            self.field_stack.append(["", "instr", False, False])
            self.in_instr = True
        elif kind == "separate" and self.field_stack:
            field = self.field_stack[-1]
            field[1] = "result"
            self.in_instr = False
            instr = field[0].strip()
            if re.match(r"TOC\b", instr):
                self.in_toc_field = True
                self.toc_seen = True
                field[3] = True
            m = re.match(r'HYPERLINK\s+(?:\\l\s+)?"([^"]+)"', instr)
            if m and self.link is None and not self.in_toc_field:
                url = m.group(1)
                self.open_link("#" + book.fb2_id(url) if "\\l" in instr.split('"')[0] else url)
                field[2] = True
        elif kind == "end":
            if self.field_stack:
                field = self.field_stack.pop()
                if field[2]:
                    self.close_link()
                if field[3]:
                    self.in_toc_field = False
            else:
                self.in_toc_field = False  # the end of a table of contents that began in an earlier paragraph
            self.in_instr = bool(self.field_stack) and self.field_stack[-1][1] == "instr"

    def field_instr(self, text):
        if self.field_stack and self.field_stack[-1][1] == "instr" and \
                len(self.field_stack[-1][0]) < MAX_INSTRUCTION:
            self.field_stack[-1][0] += text

    # ---------- results ----------
    def has_text(self):
        return any((el.text or "").strip() or any(
            (c.tail or "").strip() or local(c.tag) not in ("image",) and has_content(c) for c in el)
            for el in self.line_els)

    def plain(self):
        return " ".join("".join(el.itertext()).strip() for el in self.line_els).strip()

    def lines(self):
        """The non-empty lines as <p> elements; ids of bookmarks go on the first one."""
        result = [el for el in self.line_els if has_content(el)]
        for el in result:
            if el.text:
                el.text = el.text.lstrip()
        if result and self.anchors:
            result[0].set("id", self.anchors[0])
        return result

    def into_title(self, title, section=None):
        lines = self.lines()
        if section is not None and self.anchors:
            section.set("id", self.anchors[0])
            for el in lines:
                el.attrib.pop("id", None)
        for el in lines:
            el.tag = fb("p")
            title.append(el)
        if not len(title):
            etree.SubElement(title, fb("p"))

    def finish_cell(self):
        cell = self.current
        if cell.text:
            cell.text = cell.text.lstrip()


# Texts that python-docx puts into every new Word file; they say nothing about the book.
TEMPLATE_AUTHOR = "python-docx"
TEMPLATE_COMMENTS = "generated by python-docx"


def core_texts(core):
    """The author and comments of a Word file, without python-docx's template texts."""
    author = (core.author or "").strip()
    comments = core.comments or ""
    if author == TEMPLATE_AUTHOR:
        author = ""
    if comments.strip() == TEMPLATE_COMMENTS:
        comments = ""
    return author, comments


def strip_unused_ids(root):
    """Remove link targets that nothing links to, and links to targets that do not exist."""
    ids = {el.get("id") for el in root.iter() if el.get("id")}
    for a in list(root.iter(fb("a"))):
        href = a.get(HREF, "")
        if href.startswith("#") and href[1:] not in ids:
            parent = a.getparent()
            text = "".join(a.itertext())
            idx = list(parent).index(a)
            if idx == 0:
                parent.text = (parent.text or "") + text + (a.tail or "")
            else:
                prev = parent[idx - 1]
                prev.tail = (prev.tail or "") + text + (a.tail or "")
            parent.remove(a)


def docx_book(src, version="", labels=None):
    """(FB2 root, warnings) for the Word file src; raises DocxError if it cannot be read."""
    book = Book(src, version, labels)
    try:
        root = book.build()
    except RecursionError as exc:
        raise DocxError(f"{src} is nested too deeply to convert.") from exc
    strip_unused_ids(root)
    return root, book.warnings + comments_note(book.comments()) + fb2_math.formula_note(book.built_formulas)


# Elements whose content is running text: lines and spaces are never added inside them.
TEXT_HOLDERS = {"p", "v", "subtitle", "text-author", "td", "th", "date"}


def lay_out(root):
    """Put each block of the book on a line of its own, indented by its depth, so that the file is easy to
    read. Only the room between blocks is touched: inside a paragraph, a verse or a table cell nothing is
    added, because there a line break would read as a space (a name in bold followed by a full stop in
    italics would get a space before the full stop)."""
    stack = [(root, 0)]
    while stack:
        el, level = stack.pop()
        if (not len(el) or local(el.tag) in TEXT_HOLDERS or (el.text or "").strip()
                or any((child.tail or "").strip() for child in el)):
            continue  # running text, or an element with no children
        inner = "\n" + "  " * (level + 1)
        el.text = inner
        for child in el:
            child.tail = inner
            stack.append((child, level + 1))
        el[-1].tail = "\n" + "  " * level
    root.tail = None


def write_fb2(root, out):
    """Write the FB2 tree root to the file out."""
    lay_out(root)
    # Written straight to the file, without first making the whole text in memory (a book with many
    # pictures is mostly their text form, which would otherwise be held twice).
    with open(out, "wb") as f:
        f.write(b"<?xml version='1.0' encoding='utf-8'?>\n")
        etree.ElementTree(root).write(f, encoding="utf-8")
        f.write(b"\n")
