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

import book_extras as extras
import docx_prepare
import drawing
import fb2_cancel
import fb2_changes
import fb2_math
import fb2_pictures
import fb2_rules
import office_strict
import office_math
import old_formulas
import symbol_fonts
import word_drawing
import word_fields
import word_inserted
from fb2_lang import book_language
from zip_limits import (
    MAX_ELEMENTS, OFFICE_MARKS, TooManyElements, ZipTooLarge, check_elements, check_ratio, check_zip, is_number, open_zip,
    too_many)

FB = "http://www.gribuser.ru/xml/fictionbook/2.0"
XLINK = "http://www.w3.org/1999/xlink"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
V = "urn:schemas-microsoft-com:vml"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
RT_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
RT_ENDNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
RT_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
RT_NUMBERING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
CT_WITH_MACROS = "application/vnd.ms-word.document.macroEnabled.main+xml"  # the text of a .docm file
OTHER_DOCUMENTS = (CT_WITH_MACROS, "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
                   "application/vnd.ms-word.template.macroEnabledTemplate.main+xml")  # a template named .docx, too
WORD_PART = "application/vnd.openxmlformats-officedocument.wordprocessingml."
PART_KINDS = {part: f"{part}+xml" for part in ("header", "footer", "footnotes", "endnotes", "comments", "styles",
                                               "numbering", "settings")}
MACRO_PART = "vbaproject.bin"  # the part of a Word file that holds its macros
MACROS_MESSAGE = "This document contains macros (small programs). They were left out."
HREF = "{%s}href" % XLINK
MAX_DOCX_SIZE = 512 * 1024 * 1024  # for the file itself and for all its parts together, unpacked
WEB_LINK = re.compile(r"^(https?|ftp|mailto|tel):", re.I)  # the only links carried into the FB2 book
KEPT_PICTURES = {"image/jpeg": "jpg", "image/png": "png"}
NOTES_TITLES = {"ru": "Примечания", "uk": "Примітки", "be": "Заўвагі", "fr": "Notes", "de": "Anmerkungen", "es": "Notas",
                "it": "Note", "pl": "Przypisy", "he": "הערות", "ar": "الهوامش", "fa": "یادداشت‌ها", "ur": "حواشی"}
HIGHLIGHTS = {  # Word's marker colours
    "yellow": "#ffff00", "green": "#00ff00", "cyan": "#00ffff", "magenta": "#ff00ff", "blue": "#0000ff",
    "red": "#ff0000", "darkBlue": "#000080", "darkCyan": "#008080", "darkGreen": "#008000",
    "darkMagenta": "#800080", "darkRed": "#800000", "darkYellow": "#808000", "darkGray": "#808080",
    "lightGray": "#c0c0c0", "black": "#000000", "none": "", "white": "#ffffff"}
PAGE_FIELD = re.compile(r"\s*(?:PAGE|NUMPAGES)\b", re.I)  # the instruction of a field that shows a page number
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
            if table.tag == w("tbl") and next(table_parts(table, "tr"), None) is None and table.getparent() is not None:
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


def open_simple_fields(root):
    """Write the fields that root holds as one element, <w:fldSimple>, in the longer form that Word uses itself, so that
    all fields are read in one way. The numbers of the pages stay as they are: they are left out of the text."""
    for field in list(root.iter(w("fldSimple"))):
        fb2_cancel.check()
        instruction = field.get(w("instr")) or ""
        if PAGE_FIELD.match(instruction):
            continue

        def add(tag, kind=None):
            run = etree.Element(w("r"))
            el = etree.SubElement(run, w(tag))
            if kind:
                el.set(w("fldCharType"), kind)
            field.addprevious(run)
            return el
        add("fldChar", "begin")
        add("instrText").text = instruction
        add("fldChar", "separate")
        for child in list(field):
            field.addprevious(child)
        add("fldChar", "end")
        field.getparent().remove(field)


def field_instructions(root):
    """The instructions of the fields in root. Word can cut one into several pieces."""
    pieces, around = [], []  # of the field being read, and of those around it
    for el in root.iter(w("fldChar"), w("instrText")):
        kind = el.get(w("fldCharType"))
        if el.tag == w("instrText"):
            pieces.append(el.text or "")
        elif kind == "begin":
            around.append(pieces)
            pieces = []
        elif kind in ("separate", "end"):
            if pieces:
                yield "".join(pieces)[:MAX_INSTRUCTION]
            pieces = around.pop() if kind == "end" and around else []
    if pieces:
        yield "".join(pieces)[:MAX_INSTRUCTION]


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
    last = next(reversed(el), None)  # not len(el): lxml counts the children one by one
    if last is not None:
        last.tail = (last.tail or "") + text
    else:
        el.text = (el.text or "") + text


def is_line(part):
    """True if this part of a drawing is a line across the page: Word's own dividing line or a drawn one."""
    if part.tag == "{%s}rect" % V:
        return part.get("{urn:schemas-microsoft-com:office:office}hr") in ("t", "true", "1")
    if part.tag == "{%s}line" % V:
        ends = [re.fullmatch(r"\s*(-?\d{1,5}(?:\.\d*)?)(?:pt)?\s*,\s*(-?\d{1,5}(?:\.\d*)?)(?:pt)?\s*", part.get(name) or "")
                for name in ("from", "to")]
        if not all(ends):
            return False
        (x1, y1), (x2, y2) = [(float(end[1]), float(end[2])) for end in ends]
        return extras.is_rule(abs(x2 - x1), abs(y2 - y1))
    if part.tag == "{%s}spPr" % WPS:
        kind, size = part.find("{%s}prstGeom" % A), part.find("{%s}xfrm/{%s}ext" % (A, A))
        if kind is None or kind.get("prst") not in ("line", "straightConnector1") or size is None:
            return False
        sides = [size.get(side) or "" for side in ("cx", "cy")]
        return all(map(is_number, sides)) and extras.is_rule(*(int(side) / 12700 for side in sides))
    return False


def leave_out_page_number(p, numbers):
    """Take the page number at the end of p, a line of a list of figures, out of it. numbers: the texts that a field
    for a page number shows; some programs put the whole line into that field."""
    parts = [el for el in p.iter(w("t"), w("tab")) if el.getparent().tag == w("r")]
    if not extras.PAGE_NUMBER.fullmatch("".join(el.text or "" for el in numbers)):
        numbers = []
    tab = next((n for n in range(len(parts) - 1, -1, -1) if parts[n].tag == w("tab")), None)
    if tab is not None:
        after = parts[tab + 1:]
        if after == numbers or extras.PAGE_NUMBER.fullmatch("".join(el.text or "" for el in after)):
            numbers = parts[tab:]
    for el in numbers:
        el.getparent().remove(el)


def in_the_line(drawing):
    """False for a drawing that stands beside the text or behind it."""
    if local(drawing.tag) == "drawing":
        return not any(local(c.tag) == "anchor" for c in drawing)
    return not any("position:absolute" in (c.get("style") or "").replace(" ", "").lower() for c in drawing)


def lengths(style):
    """The lengths in the style of a drawing of older versions of Word, in points, and its other values as they are."""
    found = {}
    for part in (style or "").lower().split(";"):
        name, _, value = part.partition(":")
        length = extras.points(value)
        found[name.strip()] = value.strip() if length is None else length
    return found


def word_text(body):
    """The text of a shape in a drawing canvas (<a:txBody>) as paragraphs of Word."""
    box = etree.Element(w("txbxContent"))
    for par in body.iterfind("{%s}p" % A):
        p = etree.SubElement(box, w("p"))
        for piece in par:
            kind = local(piece.tag)
            if kind not in ("r", "fld", "br"):
                continue
            r = etree.SubElement(p, w("r"))
            look = piece.find("{%s}rPr" % A)
            props = etree.SubElement(r, w("rPr"))
            for mark in ("b", "i"):
                if look is not None and look.get(mark) in ("1", "true"):
                    etree.SubElement(props, w(mark))
            if kind == "br":
                etree.SubElement(r, w("br"))
            for text in piece.iterfind("{%s}t" % A):
                etree.SubElement(r, w("t")).text = text.text
    return box


def raw_text(p):
    """The text of the paragraph p with its tabs."""
    return "".join("\t" if el.tag == w("tab") else el.text or "" for el in p.iter(w("t"), w("tab"))
                   if el.getparent().tag == w("r"))


def table_parts(el, kind):
    """The rows of a table ("tr") or the cells of a row ("tc"), also those that stand in a content control,
    such as a section that repeats."""
    for child in el:
        if child.tag == w(kind):
            yield child
        elif local(child.tag) in ("sdt", "sdtContent", "customXml", "ins", "moveTo"):
            yield from table_parts(child, kind)


def whole(el, name):
    """The whole number in the attribute name of the element el, or None."""
    text = el.get(w(name)) if el is not None else None
    return int(text) if text and is_number(text.removeprefix("-")) else None


def edge_of(line):
    """The border of a cell or a paragraph as extras.edge gives it."""
    size = whole(line, "sz")
    return extras.edge(extras.EDGE_KINDS.get(line.get(w("val")), "single"), 0.5 if size is None else size / 8,
                       extras.color("#" + (line.get(w("color")) or "")))


def page_border(el, paper=None):
    """The extras.Border that <w:pgBorders> says, or None. paper: the extras.Paper, if the header is not inside the lines."""
    if el is None:
        return None
    sides = {local(side.tag): (edge_of(side), min(whole(side, "space") or 0, 31)) for side in el
             if isinstance(side.tag, str) and side.get(w("val")) not in (None, "nil", "none")}
    border = extras.Border.of(sides, "page" if el.get(w("offsetFrom")) == "page" else "text",
                              {"firstPage": "first", "notFirstPage": "others"}.get(el.get(w("display")), "all"))
    return border and border.on_page(paper)


def list_value(el, name):
    """The number that the child of el called name gives, or None."""
    found = el.find(w(name))
    value = found.get(w("val")) if found is not None else None
    return int(value) if is_number(value) and int(value) <= 32767 else None  # Word's most


class TableLines:
    """Finds the lines, widths and heights of the table tbl of a Word document for the table of the book."""

    def __init__(self, book, tbl):
        pr = tbl.find(w("tblPr"))
        style = pr.find(w("tblStyle")) if pr is not None else None
        sid = style.get(w("val")) if style is not None else book.normal_table
        self.pr = {local(prop.tag): prop for prop in pr} if pr is not None else {}
        self.styled = book.of_style(sid, "tblPr")
        self.paragraphs = book.of_style(sid, "pPr")
        self.bands = [max(1, whole(self.styled.get(f"tblStyle{kind}BandSize"), "val") or 1) for kind in ("Row", "Col")]
        self.usual = {}  # side, or "insideH" and "insideV" -> the line that the table gives its cells there
        for borders in (self.styled.get("tblBorders"), self.pr.get("tblBorders")):
            self.read(borders, self.usual)
        self.grid = [whole(col, "w") for col in tbl.iterfind(f"{w('tblGrid')}/{w('gridCol')}")]
        self.rows = sum(1 for _ in table_parts(tbl, "tr"))
        self.at = -1
        self.places = {}  # cell of the book -> [first row, last row, first column, span, its own lines]
        self.parts = book.parts_of_table(sid) if extras.look_wanted() else {}
        look = self.pr.get("tblLook")
        said = look.attrib if look is not None else {}
        bits = int(said[w("val")], 16) if re.fullmatch("[0-9A-Fa-f]{1,8}", said.get(w("val"), "")) else 0x04A0
        self.shown = {name: said[w(name)] in ("1", "true", "on") if w(name) in said else bool(bits & bit) for name, bit in (
            ("firstRow", 0x20), ("lastRow", 0x40), ("firstColumn", 0x80), ("lastColumn", 0x100), ("noHBand", 0x200), ("noVBand", 0x400))}
        self.widths = {}  # (column, span) -> width in twips that a cell asks for
        self.columns = 1

    @staticmethod
    def read(borders, into):
        for line in borders if borders is not None else ():
            name = {"start": "left", "end": "right"}.get(local(line.tag), local(line.tag))
            into[name] = edge_of(line)

    def row(self, tr, row):
        self.at += 1
        height = tr.find(f"{w('trPr')}/{w('trHeight')}")
        extras.set_height(row, (whole(height, "val") or 0) / 20)

    def part_look(self, col, span):
        """(background, {the properties of text}) that the style of the table gives this cell of the row being read, which
        may be one for the first row, every second one and so on."""
        if not self.parts:
            return None, {}
        first, last = self.at == 0 and self.shown["firstRow"], self.at == self.rows - 1 and self.shown["lastRow"]
        left, right = col == 0 and self.shown["firstColumn"], col + span >= len(self.grid) and self.shown["lastColumn"]
        row, column = self.at - self.shown["firstRow"], col - self.shown["firstColumn"]
        names = ["wholeTable"]
        if not self.shown["noVBand"] and not left and not right:
            names.append(f"band{1 + column // self.bands[1] % 2}Vert")
        if not self.shown["noHBand"] and not first and not last:
            names.append(f"band{1 + row // self.bands[0] % 2}Horz")
        names += [name for name, here in (("firstCol", left), ("lastCol", right), ("firstRow", first), ("lastRow", last),
                                          ("neCell", first and right), ("nwCell", first and left), ("seCell", last and right),
                                          ("swCell", last and left)) if here]
        ground, letters = None, {}
        for name in names:
            fill, props = self.parts.get(name, (None, {}))
            ground, letters = fill or ground, {**letters, **props}
        return ground, letters

    def cell(self, col, span, pr):
        self.columns = max(self.columns, col + span)
        width = pr.find(w("tcW")) if pr is not None else None
        if width is not None and width.get(w("type"), "dxa") == "dxa" and whole(width, "w"):
            self.widths[col, span] = max(whole(width, "w"), self.widths.get((col, span), 0))

    def put(self, cell, col, span, pr):
        own = {}
        self.read(pr.find(w("tcBorders")) if pr is not None else None, own)
        self.places[cell] = [self.at, self.at, col, span, own]
        place = pr.find(w("vAlign")) if pr is not None else None
        if place is not None and place.get(w("val")) in ("center", "bottom"):
            cell.set(extras.VALIGN, place.get(w("val")))

    def goes_on(self, cell, col, span, pr):
        """The cell reaches down into this row, whose part of it may have a line below of its own."""
        place = self.places.get(cell)
        if place:
            place[1] = self.at
            own = {}
            self.read(pr.find(w("tcBorders")), own)
            if "bottom" in own:
                place[4]["bottom"] = own["bottom"]

    def finish(self, table):
        found = {}
        for cell, (first, last, col, span, own) in self.places.items():
            sides = {side: own.get(side) or self.usual.get(side if edge else inside)
                     for side, edge, inside in (("top", first == 0, "insideH"), ("left", col == 0, "insideV"),
                                                ("bottom", last == self.rows - 1, "insideH"),
                                                ("right", col + span >= self.columns, "insideV"))}
            found[cell] = {side: line for side, line in sides.items() if line}
        extras.share_edges({cell: (place[:4], found[cell]) for cell, place in self.places.items()})
        for cell, sides in found.items():
            extras.set_edges(cell, sides)
        widths = [width or 0 for width in self.grid]
        asked = [self.widths.get((col, 1)) for col in range(self.columns)]
        if all(asked):  # what the cells ask for counts more than the grid, which some programs leave as it was made
            widths = asked
        extras.set_columns(table, [width / 20 for width in widths[:self.columns]] if len(widths) >= self.columns else None)
        jc = self.pr.get("jc", self.styled.get("jc"))
        place = {"center": "center", "right": "right", "end": "right"}.get(jc.get(w("val")) if jc is not None else "")
        if place:
            table.set(extras.PLACE, place)


class ListLevel:
    """The form of the numbers on one level of a list."""

    def __init__(self, lvl=None):
        def value(name, usual):
            found = lvl.find(w(name)) if lvl is not None else None
            return found.get(w("val")) or "" if found is not None else usual
        self.kind = value("numFmt", "decimal")
        self.text = value("lvlText", "" if lvl is not None else "%1.")[:MAX_LABEL]
        self.after = "" if value("suff", "tab") == "nothing" else " "
        self.style = value("pStyle", None)
        self.start = self.restart = None
        self.plain = self.hidden = False
        if lvl is not None:
            self.start, self.restart = list_value(lvl, "start"), list_value(lvl, "lvlRestart")
            self.plain = on(lvl.find(w("isLgl")))  # every number in ordinary digits
            self.hidden = on(lvl.find(f"{w('rPr')}/{w('vanish')}"))
        if self.start is None:
            self.start = 1 if lvl is None else 0


class List:
    """A list: its counter, its levels {"0": ListLevel} and the first numbers that it has of its own."""

    def __init__(self, key, levels, starts):
        self.key, self.levels, self.starts = key, levels, starts

    def level_of(self, sid):
        return next((ilvl for ilvl, level in self.levels.items() if level.style == sid), None)


MAX_LABEL = 255  # characters of the text around a number
LIST_KINDS = {"decimal": "decimal", "lowerLetter": "lower-alpha", "upperLetter": "upper-alpha",
              "lowerRoman": "lower-roman", "upperRoman": "upper-roman"}
MORE_KINDS = {**LIST_KINDS, "russianLower": "lower-russian", "russianUpper": "upper-russian", "decimalZero": "zero",
              "none": "bullet", "bullet": "bullet"}
NO_LEVEL = ListLevel()
NO_LIST = List(None, {}, {})


def with_part(address, part):
    """The address of a web page with the place in it that a link leads to: Word keeps the two apart."""
    return f"{address}#{part}" if part and address and "#" not in address else address


def field_link(instr, found, book):
    """Where a HYPERLINK field leads; found is the match of its first address."""
    if "\\l" in instr.split('"')[0]:
        return "#" + book.fb2_id(found.group(1))
    part = re.search(r'\\l\s+"([^"]+)"', instr[found.end():])
    return with_part(found.group(1), part and part.group(1))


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
MAX_PACKED_PICTURE = 32 * 1024 * 1024  # unpacked size of a picture up to which it may be packed to any size
MAX_PART_ENTRIES = 200_000  # links and pictures that the parts name; each takes far more memory than a paragraph
MAX_HEAD_SHAPES = 20  # sizes of pages for which the pictures of one header or footer are placed anew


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
                if not info.filename.lower().endswith(PICTURE_ENDINGS) or info.file_size > MAX_PACKED_PICTURE:
                    check_ratio(info, src)  # an ordinary drawing with much empty space can be packed very small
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

    for kind in OTHER_DOCUMENTS:
        PartFactory.part_type_for[kind] = DocumentPart
    PartFactory.part_class_selector = part_class
    part = Package.open(src).main_document_part
    if part.content_type not in (CT.WML_DOCUMENT_MAIN, *OTHER_DOCUMENTS):
        raise ValueError(f"file '{src}' is not a Word file, content type is '{part.content_type}'")
    return part.document


def part_class(content_type, relation):
    """What python-docx is to read a part as. A Word file inside the document (see word_inserted) can be said to be of the same
    kind as the text of the document itself, but it is a file of its own."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.part import Part
    from docx.parts.image import ImagePart
    return Part if relation.endswith(word_inserted.RELATION) else ImagePart if relation == RT.IMAGE else None


def without_missing_parts(src):
    """A copy of the Word file src, as a file object, without the links between its parts that lead to
    parts it does not hold, and with the kind of the parts whose kind the list of contents does not say, so
    that the Word reader can open the rest; None if there are none."""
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
                elif info.filename.lower() == "[content_types].xml":
                    root = etree.fromstring(data, safe_parser())
                    space = root.tag.rpartition("}")[0] + "}"
                    known = {(el.get("Extension") or "").lower() for el in root}
                    named = {(el.get("PartName") or "").lower() for el in root}
                    for name in names:
                        ending = posixpath.splitext(name)[1].lower()
                        found = PART_KINDS.get(re.sub(r"\d*\.xml$", "", posixpath.basename(name).lower())) if \
                            ending == ".xml" and name.startswith("word/") else None
                        if found and "/" + name.lower() not in named and "xml" not in known:
                            etree.SubElement(root, space + "Override", PartName="/" + name, ContentType=WORD_PART + found)
                            removed += 1
                        elif ending in PICTURE_ENDINGS and ending[1:] not in known and "/" + name.lower() not in named:
                            kind = ending[1:].replace("jpg", "jpeg").replace("tiff", "tif").replace("tif", "tiff")
                            etree.SubElement(root, space + "Default", Extension=ending[1:], ContentType="image/" + kind)
                            known.add(ending[1:])
                            removed += 1
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                copy.writestr(info, data)
    if not removed:
        return None
    out.seek(0)
    return out


UNDERLINES = (("double", "double"), ("dash", "dashed"), ("dot", "dotted"), ("wav", "wavy"))  # in the names Word has for them


class Book:
    """Reads one .docx file and builds the FB2 tree. version names this program in the
    book's details; labels are the labels of fb2_to_docx's book information page. data: a file object with
    the file, if it is not one of its own."""

    def __init__(self, src, version="", labels=None, data=None):
        self.version = version
        self.labels = labels or {}
        from docx.opc.exceptions import PackageNotFoundError

        src = Path(src)
        if src.suffix.lower() == ".doc":
            raise DocxError("Old Word .doc files cannot be read. Open the file in Word and save it as .docx first.")
        unpacked = 0
        source = src if data is None else data
        try:
            check_zip(source)
            unpacked = unpacked_size(source)
        except ZipTooLarge as exc:
            raise DocxError(str(exc)) from exc
        except OSError:
            pass  # reported below by the Word reader
        try:
            if data is None and src.stat().st_size > MAX_DOCX_SIZE or unpacked > MAX_DOCX_SIZE:
                raise DocxError(f"{src} is too large to convert")
            try:
                file = office_strict.ordinary(source) if office_strict.is_strict(source) else str(src) if data is None else data
                self.doc = open_word(file)
            except KeyError:  # a part that the file names is not in it, such as a picture
                whole_file = without_missing_parts(file)
                if whole_file is None:
                    raise
                self.doc = open_word(whole_file)
            self.doc.element.body  # raises an error if there is none
        except (PackageNotFoundError, zipfile.BadZipFile, KeyError, ValueError, AttributeError,
                etree.XMLSyntaxError) as exc:
            raise DocxError(f"{src} is not a valid Word file: {exc}") from exc
        self.src = src
        self.part = self.doc.part
        self.unknown_signs = 0
        self.warnings = []  # a missing picture is named when the reader comes to it
        if has_macros(source):
            self.warnings.append(MACROS_MESSAGE)
        self.styles = {}  # style id -> lower-case style name
        self.style_levels = {None: None}  # style id -> level of its headings (see style_level)
        self.style_els = {}  # style id -> the style itself
        for style in self.doc.styles.element.iterfind(w("style")):
            sid = style.get(w("styleId"))
            name = style.find(w("name"))
            self.styles[sid] = (name.get(w("val")) if name is not None else sid or "").lower()
            self.style_els[sid] = style
        self.binaries = {}  # picture part name -> (binary id, content type, bytes)
        self.drawings = {}  # name of an SVG, EMF or WMF picture -> its drawing.Drawn
        self.larger = {}  # the same name -> those of the pictures made of it for places where it is larger
        self.drawn = None  # the reader of the drawings
        self.notes = []  # (note number, [paragraph elements])
        self.note_numbers = {}  # ("footnote" or "endnote", Word id) -> number
        self.rel_part = self.part  # the part whose links and pictures are being read
        self.note_part = {}
        self.word_notes = {"footnote": self.note_parts(RT_FOOTNOTES, "footnote"),
                           "endnote": self.note_parts(RT_ENDNOTES, "endnote")}
        self.pending = []  # paragraphs of text boxes, placed after the paragraph that holds them
        self.lines = None  # the finder of lines across the page, while the text itself is read
        self.beside = []  # pictures beside the text, placed there, too
        self.sides = True  # the text may flow round them where it is read now
        self.rooms = None  # {drawing: (the width of the text on its page, in points, and the margin at its left)}
        self.note_labels = {}  # number of a note -> what stands for it in the text: its number, or a mark typed by hand
        self.own_marks = {}  # number of a note -> the mark typed by hand, or ""
        self.unnumbered = 0  # the notes with such a mark
        self.note_forms = {}  # number of an endnote -> how it is numbered
        self.end_forms = {}  # Word id of an endnote -> how it is numbered, one of extras.NUMBERS
        self.part_ends = {}  # <w:sectPr> -> what stands for the part that begins after it (see read_heads)
        self.head_lines = {}  # name of a header or footer in the file -> its lines
        self.built_formulas = 0  # formulas with fractions, roots and the like, written in one line
        self.extras = extras.Extras()  # comments, headers and footers
        self.inserted = word_inserted.Joiner(self)  # the reader of the files inside the document
        self.comment_numbers = {}  # Word's number of a comment -> its number in the book
        self.style_props = {}  # (style id, "pPr" or "rPr") -> the style's properties, with those it is based on
        self.nested = 0  # tables inside the cells of tables
        self.numbering = self.read_numbering()
        self.counters = {}  # kind of list -> {level: the number reached}
        self.lists_begun = set()
        self.in_toc = False  # inside Word's table of contents field
        body = self.doc.element.body
        open_simple_fields(body)
        self.figure_lines = set()  # the paragraphs of lists of figures and the like
        instructions = list(field_instructions(body))
        figures = self.figure_lists(body, instructions)
        self.has_contents = any(re.match(r"\s*TOC\b", text) for text in field_instructions(body))
        self.struck = False  # inside deleted text, which is kept only if the user chose so
        if not fb2_changes.kept():
            leave_out_deleted(body)
        index = self.prepare(body)
        # Bookmarks that links point to; Word's own table of contents marks (_Toc...) are left out.
        self.targets = {h.get(w("anchor")) for h in body.iter(w("hyperlink")) if h.get(w("anchor"))}
        for text in instructions:
            m = re.match(r'\s*HYPERLINK\s+\\l\s+"([^"]+)"', text)
            if m:
                self.targets.add(m.group(1))
        places = {mark.get(w("name")) for mark in body.iter(w("bookmarkStart"))}
        self.references = places & set(map(extras.reference, instructions))  # those that cross-references lead to
        self.targets = {t for t in self.targets if not t.startswith("_Toc")} | figures | self.references | index
        self.counted = {}  # the name of a kind of figures or tables -> how many are numbered so far
        self.ids = {}  # bookmark name -> FB2 id
        self.same_place = {}  # FB2 id -> that of the first bookmark in the same paragraph, the only one in the book

    def prepare(self, body):
        """Change what Word writes in a way of its own (see docx_prepare); the names of the places that the index leads to."""
        notes = [note for kind in self.word_notes.values() for note in kind.values()]
        shown = word_fields.Shown()

        def level(p):
            return self.heading_level(p, *self.style_name(p))
        for part in (body, *notes):
            docx_prepare.join_first_letters(part)
            docx_prepare.show_fields(part, shown, level)
        docx_prepare.mark_notes_again(body, notes)
        return docx_prepare.link_index(body, notes, lambda p: self.style_name(p)[1])

    def figure_lists(self, body, instructions):
        """Make ordinary paragraphs of the lists of figures, tables and the like in the document; the names of the
        bookmarks that they lead to. Their lines become links without page numbers: the new book has pages of its own."""
        names, fields, lines = set(), [], {}  # lines: paragraph -> [the names that it leads to, its page numbers]
        if not any("TOC" in text.upper() or extras.lists_figures(text) for text in instructions) and not any(
                name.startswith("table of figures") for name in self.styles.values()):
            return names
        p = None
        inside = contents = numbers = 0  # the open fields that list figures, are of the kind TOC, or show a page number
        for el in list(body.iter(w("p"), w("hyperlink"), w("fldChar"), w("instrText"), w("t"))):
            fb2_cancel.check()
            tag = local(el.tag)
            if tag == "p":
                p = el
                if inside or self.style_name(p)[1].startswith("table of figures") and not contents:
                    lines[p] = [[], []]
            elif tag == "fldChar":
                kind = el.get(w("fldCharType"))
                if kind == "begin" and len(fields) < MAX_FIELDS:
                    fields.append({"instr": "", "figures": False, "marks": [el], "result": False, "kind": ""})
                    continue
                if not fields:
                    continue
                field = fields[-1]
                field["marks"].append(el)
                if kind == "separate" and not field["result"]:
                    field["result"] = True
                    found = re.match(r"\s*(TOC|PAGEREF)\b", field["instr"], re.I)
                    field["kind"] = found[1].upper() if found else ""
                    place = re.match(r'\s*(?:PAGEREF\s+|HYPERLINK\s+\\l\s+)"?([^"\s]+)', field["instr"])
                    if place and p in lines and inside:
                        lines[p][0].append(place[1])
                    contents += field["kind"] == "TOC"
                    numbers += field["kind"] == "PAGEREF"
                    field["figures"] = extras.lists_figures(field["instr"]) or (  # made from paragraphs of a style
                        p in lines and field["kind"] == "TOC" and not re.search(r"\\[ou]\b", field["instr"]))
                    if field["figures"]:
                        inside += 1
                        lines.setdefault(p, [[], []])
                elif kind == "end":
                    fields.pop()
                    contents -= field["kind"] == "TOC"
                    numbers -= field["kind"] == "PAGEREF"
                    if field["figures"]:
                        inside -= 1
                        for mark in field["marks"]:
                            mark.getparent().remove(mark)
            elif tag == "instrText" and fields and not fields[-1]["result"]:
                if len(fields[-1]["instr"]) < MAX_INSTRUCTION:
                    fields[-1]["instr"] += el.text or ""
                fields[-1]["marks"].append(el)
            elif tag == "hyperlink" and p in lines and el.get(w("anchor")):
                lines[p][0].append(el.get(w("anchor")))
            elif tag == "t" and numbers and p in lines:
                lines[p][1].append(el)
        for field in fields:  # a list without an end, in a damaged file
            for mark in field["marks"] if field["figures"] else ():
                mark.getparent().remove(mark)
        for p, (leads_to, numbers) in lines.items():
            self.figure_lines.add(p)
            names.update(leads_to)
            leave_out_page_number(p, numbers)
            if leads_to and not any(True for _ in p.iter(w("hyperlink"))) and not any(
                    "HYPERLINK" in (i.text or "") for i in p.iter(w("instrText"))):
                link = etree.Element(w("hyperlink"))
                link.set(w("anchor"), leads_to[0])
                link.extend([child for child in p if child.tag != w("pPr")])
                p.append(link)
        return names

    def comments(self):
        """How many comments of the Word file are not in the book."""
        if extras.holds("comments"):
            return 0
        return sum(1 for _ in self.doc.element.body.iter(w("commentReference")))

    def read_comments(self):
        """Take the comments in the margin into the book, if the result can hold them."""
        if not extras.holds("comments"):
            return
        for rel in self.part.rels.values():
            if rel.reltype != RT_COMMENTS or rel.is_external:
                continue
            for note in etree.fromstring(rel.target_part.blob, safe_parser()).iterfind(w("comment")):
                fb2_cancel.check()
                if len(self.comment_numbers) >= extras.MAX_COMMENTS:
                    self.extras.skipped += 1
                    continue
                lines = ["".join(" " if t.tag == w("tab") else t.text or "" for t in p.iter(w("t"), w("tab")))
                         for p in note.iter(w("p"))]
                self.comment_numbers[note.get(w("id"))] = self.extras.comment(
                    note.get(w("author")) or "", note.get(w("date")) or "", lines)

    def read_heads(self):
        """Take the headers and footers of the parts of the document into the book. self.part_ends then holds the end of
        each part after which others begin, and what stands for that in the text (see book_extras.Heads)."""
        if not extras.wanted():
            return
        heads = extras.Heads(self.extras)
        both, apart = (on(self.doc.settings.element.find(w(name))) for name in ("evenAndOddHeaders", "bordersDoNotSurroundHeader"))
        self.read_end_forms()
        last, own = None, {}  # own: a part that says nothing about a header has that of the part before it
        for section in self.doc.element.body.iter(w("sectPr")):
            fb2_cancel.check()
            if local(section.getparent().tag) == "sectPrChange":
                continue
            own.update(self.heads_of(section) if extras.heads_wanted() else {})
            pages = ["default"] + ["first"] * on(section.find(w("titlePg"))) + ["even"] * both
            kind = section.find(w("type"))
            kind = kind.get(w("val")) if kind is not None else None
            numbers = section.find(w("pgNumType"))
            form, start = (numbers.get(w(name)) if numbers is not None else None for name in ("fmt", "start"))
            size, columns = section.find(w("pgSz")), section.find(w("cols"))
            wide, high, columns = (whole(el, name) for el, name in ((size, "w"), (size, "h"), (columns, "num")))
            paper = None if not apart else self.paper_of(section)
            mark = heads.section({(name, page): own.get((name, page), []) for page in pages for name in ("header", "footer")},
                                 kind not in ("continuous", "nextColumn"),
                                 extras.Pages.of(form, int(start) if is_number(start) else None,
                                                 {"oddPage": "odd", "evenPage": "even"}.get(kind, ""),
                                                 bool(wide and high and wide > high), columns, self.paper_of(section), page_border(section.find(w("pgBorders")), paper),
                                                 self.note_words(section)))
            if mark:
                self.part_ends[last] = mark
            last = section
        if heads.full:
            self.warnings.append(extras.TOO_MANY_HEADS)

    def heads_of(self, section):
        """{("header" or "footer", page): lines} that a part of the document has of its own."""
        found = {}
        for ref in section:
            kind = local(ref.tag).removesuffix("Reference")
            page = ref.get(w("type")) or "default"
            rel = self.part.rels.get(ref.get("{%s}id" % R))
            if kind not in ("header", "footer") or rel is None or rel.is_external:
                continue
            shape = self.page_edges(section)
            file = str(rel.target_part.partname)
            name = (file, None) if (file, None) in self.head_lines else (file, shape)
            if name not in self.head_lines:
                root = etree.fromstring(rel.target_part.blob, safe_parser())
                self.rel_part = rel.target_part
                lines = self.head_lines[name] = self.head_blocks(root, shape)
                self.rel_part = self.part
                # Only pictures that stand by themselves depend on the size of the page; so it is read once for all
                # parts without them, and not for more than a few sizes with them.
                if not any(isinstance(piece, extras.Logo) and piece.side for _, pieces in lines for piece in pieces) or \
                        sum(known == file for known, _ in self.head_lines) >= MAX_HEAD_SHAPES:
                    self.head_lines[file, None] = lines
            found[kind, page] = self.head_lines[name]
        return found

    @staticmethod
    def paper_of(section):
        """The extras.Paper of the part of the document, or None."""
        size, edges = section.find(w("pgSz")), section.find(w("pgMar"))
        found = [whole(el, name) for el, names in ((size, ("w", "h")), (edges, ("left", "right", "top", "bottom", "header", "footer")))
                 for name in names]
        if None in found[:2]:
            return None
        if found[2] is not None and edges.get(w("gutter")):  # room for the binding
            found[2] += whole(edges, "gutter") or 0
        return extras.Paper.of(*(value / 20 if value is not None else None for value in found))

    @staticmethod
    def page_edges(section):
        """(width, height, and the margins at the left, right, top and bottom) of the pages of the part, in points."""
        size, edges = section.find(w("pgSz")), section.find(w("pgMar"))
        found = [whole(el, name) for el, name in ((size, "w"), (size, "h"), (edges, "left"), (edges, "right"), (edges, "top"), (edges, "bottom"))]
        return tuple((abs(value) if value is not None else usual) / 20 for value, usual in zip(found, (12240, 15840, 1440, 1440, 1440, 1440)))

    def head_blocks(self, container, page):
        """The lines of the paragraphs and tables in a header or footer, or in a part of it. page: what page_edges() gives."""
        lines = []
        for el in container:
            fb2_cancel.check()
            if el.tag == w("p"):
                lines += self.head_line(el, page)
            elif el.tag == w("tbl"):
                lines += self.head_table(el, page)
            elif el.tag == "{%s}AlternateContent" % MC and len(el):
                lines += self.head_blocks(el[0], page)
            elif el.tag == w("altChunk"):
                lines += [("", [text]) for text in word_inserted.texts(self.inserted.items(el))]
            elif local(el.tag) in ("sdt", "sdtContent", "customXml", "ins", "moveTo", "txbxContent"):
                lines += self.head_blocks(el, page)
        return lines

    def head_table(self, tbl, page):
        """The lines for a table in a header or footer (see extras.head_table)."""
        cells = [tc for tr in table_parts(tbl, "tr") for tc in table_parts(tr, "tc")]
        if self.nested >= extras.MAX_NESTED or len(cells) > extras.MAX_HEAD_CELLS:
            lines = []
            for tc in cells:
                if len(lines) >= extras.MAX_HEAD_LINES and len(cells) > extras.MAX_HEAD_CELLS:
                    break
                lines += self.head_blocks(tc, page)
            return lines
        contents = []

        def fill(tc, cell):
            etree.SubElement(cell, fb("p")).set(extras.HEAD_MARK, str(len(contents)))
            contents.append(self.head_blocks(tc, page))
        self.nested += 1
        table = self.table(tbl, fill)
        self.nested -= 1
        return extras.head_table(table, contents) if table is not None else []

    def head_logos(self, el, page):
        """The pictures (extras.Logo) of a drawing in a header or footer, whose text boxes then wait in self.pending."""
        if not extras.holds("heads"):
            return []
        known = len(self.warnings)
        found = self.drawing_pictures(el, in_head=True)
        if len(self.warnings) > known and word_drawing.LEFT_OUT in self.warnings[known:] and not any(
                local(part.tag) in ("chart", "relIds") for part in el.iter() if isinstance(part.tag, str)):
            self.warnings.remove(word_drawing.LEFT_OUT)  # a line or an arrow, which only adorns the page
        place, frame = word_drawing.head_place(el), word_drawing.head_frame(el)
        made = []
        for pic in found:
            size = tuple(extras.length(pic.details, name) for name in (extras.WIDTH, extras.HEIGHT))
            made.append(extras.Logo.of(pic, pic.details.get("alt"), *size, *(extras.logo_place(page, size, *place, frame) if place else ())))
        return [logo.paler(self.paler, *word_drawing.paleness(el)) for logo in made if logo is not None]

    def paler(self, bid, gain, black):
        """The name in the book of the picture called bid after fb2_pictures.paler, or None if it stays as it is."""
        import fb2_pictures
        key = f"{bid} {gain} {black}"
        if key not in self.binaries:
            data = next((data for name, _, data in self.binaries.values() if name == bid), None)
            data = data and fb2_pictures.paler(data, gain, black)
            if not data:
                return None
            ctype = fb2_pictures.kind_of(data)
            self.binaries[key] = f"pale{len(self.binaries) + 1}.{KEPT_PICTURES[ctype]}", ctype, data
        return self.binaries[key][0]

    def head_line(self, p, page):
        """The lines [(alignment, [pieces])] of a header or footer for a paragraph, as Extras.head takes them, and those of the
        text boxes in it."""
        lines, pieces, instr, state = [], [], "", None
        around, self.pending = self.pending, []
        drawings = {w("drawing"), w("pict"), w("object")}
        sid = self.style_name(p)[0]
        out = Inline(self)
        self.start_look(p, out, sid)
        run, marks, signs = None, frozenset(), None  # the run being read, its look, and its font if this is one with signs

        def number():
            return extras.page_field(instr)

        def add(piece):
            pieces.append(extras.marked(piece, marks))

        def parts(el):
            for child in el:
                if child.tag == "{%s}AlternateContent" % MC:
                    chosen = word_drawing.choice_of(child)
                    if chosen is not None:
                        yield from parts(chosen)
                    continue
                if child.tag in (w("moveFrom"), w("del"), w("rPr"), w("pPr")):
                    continue
                yield child
                if child.tag not in drawings:
                    yield from parts(child)
        look = extras.head_look(self.head_shape(p, sid), page[0] - page[2] - page[3])
        for el in parts(p):
            if el.tag == w("r"):
                run = el
                marks = self.run_format(el, out)
                signs = self.signs_of(el)
            hidden = marks is None
            if hidden and el.tag not in (w("fldChar"), w("instrText")):
                continue
            if el.tag in drawings:
                pieces += self.head_logos(el, page)
            elif el.tag == w("fldSimple"):
                instr = el.get(w("instr")) or ""
                if number():
                    inner = el.find(w("r"))
                    marks = self.run_format(inner, out) if inner is not None else frozenset()
                    if marks is not None:
                        add(number())
            elif el.tag == w("fldChar"):
                kind = el.get(w("fldCharType"))
                if kind == "begin":
                    instr, state = "", "instr"
                elif kind == "separate":
                    state = "number" if number() else None
                    if state and not hidden:
                        add(number())
                elif kind == "end":
                    if state == "instr" and number() and not hidden:  # a field without a result
                        add(number())
                    state = None
            elif el.tag == w("instrText") and state == "instr" and len(instr) < MAX_INSTRUCTION:
                instr += el.text or ""
            elif state is None and el.getparent() is run and not any(
                    a.tag == w("fldSimple") and extras.page_field(a.get(w("instr")) or "") for a in el.iterancestors()):
                if el.tag == w("t"):
                    add(symbol_fonts.text(signs, el.text or ""))
                elif el.tag in (w("tab"), w("ptab")):
                    add("\t")
                elif el.tag == w("sym"):
                    add(self.sign(el))
                elif el.tag == w("noBreakHyphen"):
                    add("\u2011")
                elif el.tag in (w("br"), w("cr")) and extras.holds("heads"):
                    lines.append(pieces)
                    pieces = []
        boxes, self.pending = self.pending, around
        align = self.layout(p).get("align", "")
        lines.append(pieces)
        return [(align, look + extras.joined_pieces(line)) for line in lines] + [line for box in boxes for line in self.head_blocks(box, page)]

    def head_shape(self, p, sid):
        """The look of a paragraph of a header or footer."""
        layout = self.layout(p)
        sides = self.borders(p, sid)
        sides.pop("between", None)
        return extras.framed(extras.par_look(**{name: value for name, value in layout.items() if name in ("left", "first", "right", "tabs")}), sides)

    # ---------- looks ----------
    def of_style(self, sid, part):
        """The properties {name: element} that the style sid gives, with those of the styles it is based on. part is
        "pPr" (paragraph) or "rPr" (text)."""
        key = (sid, part)
        if key not in self.style_props:
            found, seen = {}, set()
            while sid in self.style_els and sid not in seen and len(seen) < 50:
                seen.add(sid)
                style = self.style_els[sid]
                for prop in style.find(w(part)) if style.find(w(part)) is not None else ():
                    found.setdefault(local(prop.tag), prop)
                based = style.find(w("basedOn"))
                sid = based.get(w("val")) if based is not None else None
            self.style_props[key] = found
        return self.style_props[key]

    def parts_of_table(self, sid):
        """{part of a table, such as "firstRow" or "wholeTable": (background, {properties of text})} of the table style sid."""
        if sid not in self.table_parts_of:
            chain, at = [], sid
            while at in self.style_els and at not in chain and len(chain) < 50:
                chain.append(at)
                based = self.style_els[at].find(w("basedOn"))
                at = based.get(w("val")) if based is not None else None
            found = {}
            for style in reversed([self.style_els[at] for at in chain]):
                for name, part in (("wholeTable", style), *((part.get(w("type")), part) for part in style.iterfind(w("tblStylePr")))):
                    ground, letters = found.get(name, (None, {}))
                    shade = part.find(f"{w('tcPr')}/{w('shd')}")
                    own = {local(prop.tag): prop for prop in part.find(w("rPr"))} if part.find(w("rPr")) is not None else {}
                    found[name] = (extras.color("#" + (shade.get(w("fill")) or "")) if shade is not None else None) or ground, \
                        {**letters, **{key: own[key] for key in ("b", "i", "color", "caps", "smallCaps") if key in own}}
            self.table_parts_of[sid] = {name: part for name, part in found.items() if any(part)}
        return self.table_parts_of[sid]

    def layout(self, p):
        """What extras.par_look takes ("align", "left", "first", "right", "before", "after", "line", "tabs") for the paragraph
        p, from its own properties or its style's."""
        own = p.find(w("pPr"))
        own = {local(prop.tag): prop for prop in own} if own is not None else {}
        sid = own["pStyle"].get(w("val")) if "pStyle" in own else self.normal
        styled = self.of_style(sid, "pPr")
        found = {}
        jc = own.get("jc", styled.get("jc", self.in_table.get("jc", self.par_defaults.get("jc"))))
        rtl = on(own.get("bidi", styled.get("bidi")))
        found["align"] = jc.get(w("val"), "") if jc is not None else "" if rtl else "left"
        if found["align"] in ("right", "end", "left", "start") and rtl:
            del found["align"]  # there "right" is the side where a line ends, which is the left one
        for props in (self.par_defaults, self.in_table, styled, own):
            ind = props.get("ind")
            if ind is None:
                continue
            for name, keys, sign in (("left", ("left", "start"), 1), ("right", ("right", "end"), 1),
                                     ("first", ("firstLine",), 1), ("first", ("hanging",), -1)):
                number = next((ind.get(w(key)) for key in keys if ind.get(w(key)) is not None), "")
                if is_number(number.removeprefix("-")):
                    found[name] = sign * int(number) / 20
        if extras.holds("space"):
            self.read_spacing(p, own, styled, sid, found)
        tabs = {}
        for props in (styled, own):  # those of a style stay unless the paragraph takes them out
            for tab in props["tabs"] if "tabs" in props else ():
                place, kind = whole(tab, "pos"), tab.get(w("val"))
                if place is None:
                    continue
                if kind == "clear":
                    tabs.pop(place, None)
                elif kind != "bar":
                    tabs[place] = (place / 20, {"center": "c", "right": "r", "end": "r", "decimal": "d"}.get(kind, "l"),
                                   {"dot": ".", "middleDot": ".", "hyphen": "-", "underscore": "_",
                                    "heavy": "_"}.get(tab.get(w("leader")), ""))
        if tabs:
            found["tabs"] = tuple(tabs.values())
        ground = own.get("shd", styled.get("shd"))
        if ground is not None:
            found["back"] = extras.color("#" + (ground.get(w("fill")) or ""))
        return found

    def read_spacing(self, p, own, styled, sid, found):
        """Put the room above and below the paragraph p and the height of its lines into found."""
        spacing = {}
        for props in (self.par_defaults, self.in_table, styled, own):
            if "spacing" in props:
                spacing.update({local(name): text for name, text in props["spacing"].attrib.items()})
        for name in ("before", "after"):
            text = spacing.get(name, "")
            lines = spacing.get(name + "Lines", "")
            found[name] = 14 if spacing.get(name + "Autospacing") in ("1", "true", "on") else \
                int(lines) * 0.12 if is_number(lines) and int(lines) else int(text) / 20 if is_number(text) else 0
        line, rule = spacing.get("line", ""), spacing.get("lineRule", "auto")
        if is_number(line) and int(line):
            found["line"] = int(line) / 240 if rule == "auto" else (int(line) / 20,)
            if rule == "atLeast" and int(line) < 280:  # lower than ordinary text is anyway
                found["line"] = 1
        else:
            found["line"] = 1
        if on(own.get("contextualSpacing", styled.get("contextualSpacing"))):  # no room between neighbours of one style
            for name, other in (("before", p.getprevious()), ("after", p.getnext())):
                if other is not None and other.tag == w("p") and (self.style_name(other)[0] or self.normal) == sid:
                    found[name] = 0

    def look(self, props, out):
        """The look of a run with the properties props (its <w:rPr>, or None), as an entry for Inline.text."""
        if out.link is not None or not extras.wanted():
            return None
        own = {local(prop.tag): prop for prop in props} if props is not None else {}
        named = {}
        if "rStyle" in own:
            if "hyperlink" in self.styles.get(own["rStyle"].get(w("val")), ""):
                return None
            named = self.of_style(own["rStyle"].get(w("val")), "rPr")
        styled = out.style_look
        u = own.get("u", named.get("u", styled.get("u")))
        under = u is not None and u.get(w("val"), "single") != "none"
        if under:
            under = next((kind for sign, kind in UNDERLINES if sign in u.get(w("val"), "").lower()), True)
        found = {**styled, **named, **own}
        caps = on(found.get("caps"))
        apart = 0 if out.heading else (whole(found.get("spacing"), "val") or 0) / 20
        if not extras.look_wanted() or out.heading:  # for the letters of a heading, see heading_letters
            return extras.text_look(under, caps=caps, apart=apart)
        fore = found["color"].get(w("val"), "") if "color" in found else ""
        back = HIGHLIGHTS.get(found["highlight"].get(w("val"))) if "highlight" in found else None
        if back is None and "shd" in found:
            back = extras.color("#" + found["shd"].get(w("fill"), ""))
        font, size = self.font_size(found)
        return extras.text_look(under, extras.color("#" + fore), back, font if font != self.base[0] and not symbol_fonts.is_one(font) else None,
                                size if size != self.base[1] else None, on(found.get("smallCaps")), caps, apart)

    def heading_letters(self, r, out):
        """Count the letters of the run r of a heading under the look that they have."""
        props = r.find(w("rPr"))
        own = {local(prop.tag): prop for prop in props} if props is not None else {}
        named = self.of_style(own["rStyle"].get(w("val")), "rPr") if "rStyle" in own else {}
        found = {**out.style_look, **named, **own}

        def shown(prop):
            return on(own[prop]) if prop in own else on(named.get(prop)) != on(out.style_look.get(prop))
        fore = found["color"].get(w("val"), "") if "color" in found else ""
        back = HIGHLIGHTS.get(found["highlight"].get(w("val"))) if "highlight" in found else None
        if back is None and "shd" in found:
            back = extras.color("#" + found["shd"].get(w("fill"), ""))
        font, size = self.font_size(found)
        font = font or self.base[0]
        look = extras.heading_look(None if symbol_fonts.is_one(font) else font, size or self.base[1], extras.color("#" + fore), back,
                                   on(found.get("smallCaps")), shown("b"), shown("i"))
        letters = sum(len("".join((t.text or "").split())) for t in r.iter(w("t")))
        out.letters[look] = out.letters.get(look, 0) + letters

    def font_size(self, props):
        """(font, size in points) that the properties props ask for."""
        fonts, size = props.get("rFonts"), props.get("sz")
        name = None
        if fonts is not None:
            theme = fonts.get(w("asciiTheme")) or ""
            name = self.theme_fonts()["major" if theme.startswith("major") else "minor"] if theme else \
                extras.family(fonts.get(w("ascii")) or fonts.get(w("hAnsi")))
        return name, int(size.get(w("val"))) / 2 if size is not None and is_number(size.get(w("val"))) else None

    def theme_fonts(self):
        if self.theme is None:
            self.theme = {"major": None, "minor": None}
            for rel in self.part.rels.values():
                if rel.reltype.endswith("/theme") and not rel.is_external:
                    root = etree.fromstring(rel.target_part.blob, safe_parser())
                    for kind in self.theme:
                        latin = root.find(".//{%s}%sFont/{%s}latin" % (A, kind, A))
                        self.theme[kind] = extras.family(latin.get("typeface")) if latin is not None else None
        return self.theme

    def read_base(self):
        """Find the font and size of the document's ordinary text, for looks that differ from them."""
        self.theme = None
        self.base = (None, None)
        self.normal_table = next((sid for sid, el in self.style_els.items() if el.get(w("type")) == "table"
                                  and el.get(w("default")) in ("1", "true")), None)
        found = self.doc.styles.element.find(f"{w('docDefaults')}/{w('pPrDefault')}/{w('pPr')}")
        self.in_table = {}  # what the style of the table being read gives its paragraphs
        self.in_part = {}  # what it gives the letters in the cell being read
        self.table_parts_of = {}  # see parts_of_table
        self.par_defaults = {local(prop.tag): prop for prop in found} if found is not None else {}
        self.normal = next((sid for sid, el in self.style_els.items() if el.get(w("type")) == "paragraph"
                            and el.get(w("default")) in ("1", "true")), None)
        if not extras.look_wanted():
            return
        defaults = self.doc.styles.element.find(f"{w('docDefaults')}/{w('rPrDefault')}/{w('rPr')}")
        found = {local(prop.tag): prop for prop in defaults} if defaults is not None else {}
        font, size = self.font_size({**found, **self.of_style(self.normal, "rPr")})
        self.base = font or "Times New Roman", size or 10  # what Word takes if the file says nothing

    # ---------- reading helpers ----------
    def note_parts(self, reltype, kind):
        for rel in self.part.rels.values():
            if rel.reltype == reltype and not rel.is_external:
                self.note_part[kind] = rel.target_part
                root = etree.fromstring(rel.target_part.blob, safe_parser())
                open_simple_fields(root)
                if not fb2_changes.kept():
                    leave_out_deleted(root)
                return {n.get(w("id")): n for n in root.iterfind(w(kind))
                        if n.get(w("type")) in (None, "normal")}
        return {}

    def read_numbering(self):
        """numId -> List: the lists of the document, with the form of the numbers of each level."""
        lists = {}
        for rel in self.part.rels.values():
            if rel.reltype != RT_NUMBERING or rel.is_external:
                continue
            root = etree.fromstring(rel.target_part.blob, safe_parser())
            kinds, shared = {}, {}
            for ab in root.iterfind(w("abstractNum")):
                key = ab.get(w("abstractNumId"))
                linked = ab.find(w("numStyleLink"))
                kinds[key] = ({lvl.get(w("ilvl")): ListLevel(lvl) for lvl in ab.iterfind(w("lvl"))},
                              linked.get(w("val")) if linked is not None else None)
                named = ab.find(w("styleLink"))
                if named is not None:
                    shared[named.get(w("val"))] = key
            for num in root.iterfind(w("num")):
                ref = num.find(w("abstractNumId"))
                key = ref.get(w("val")) if ref is not None else None
                if key not in kinds:
                    continue
                if not kinds[key][0] and kinds[key][1] in shared:  # a list style: its levels stand elsewhere
                    key = shared[kinds[key][1]]
                levels, starts = kinds[key][0], {}
                for over in num.iterfind(w("lvlOverride")):
                    ilvl = over.get(w("ilvl"))
                    own = over.find(w("lvl"))
                    if own is not None:
                        levels = {**levels, ilvl: ListLevel(own)}
                    first = list_value(over, "startOverride")
                    if first is not None:
                        starts[ilvl] = first
                lists[num.get(w("numId"))] = List(key, levels, starts)
        return lists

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
        return self.style_level(sid)

    def style_level(self, sid):
        """The level of the headings of the style sid, its own or that of the style it is based on; None if its
        paragraphs are no headings."""
        if sid not in self.style_levels:
            found = None
            for style in self.style_chain(sid):
                lvl = style.find(f"{w('pPr')}/{w('outlineLvl')}")
                m = re.fullmatch(r"heading (\d)", self.styles.get(style.get(w("styleId")), ""))
                if lvl is not None and is_number(lvl.get(w("val"))):
                    found = int(lvl.get(w("val"))) + 1
                elif m:
                    found = int(m.group(1))
                if found is not None:
                    break
            self.style_levels[sid] = found if found is not None and found < 10 else None
        return self.style_levels[sid]

    def style_chain(self, sid):
        """The style sid, the style it is based on, and so on."""
        seen = set()
        while sid in self.style_els and sid not in seen and len(seen) < 50:
            seen.add(sid)
            yield self.style_els[sid]
            based = self.style_els[sid].find(w("basedOn"))
            sid = based.get(w("val")) if based is not None else None

    def list_place(self, p, sid):
        """(numId, level) of the paragraph p, from its own properties or its style's; numId is None outside lists."""
        num = p.find(f"{w('pPr')}/{w('numPr')}")
        num_id, ilvl = (num.find(w("numId")), num.find(w("ilvl"))) if num is not None else (None, None)
        if num_id is None:
            for style in self.style_chain(sid):
                num = style.find(f"{w('pPr')}/{w('numPr')}")
                if num is None:
                    continue
                ilvl = num.find(w("ilvl")) if ilvl is None else ilvl
                num_id = num.find(w("numId"))
                if num_id is not None:
                    if ilvl is None:  # then the list says which of its levels belongs to the style
                        found = self.numbering.get(num_id.get(w("val")))
                        ilvl = found.level_of(style.get(w("styleId"))) if found else None
                    break
        if num_id is None:
            return None, 0
        ilvl = ilvl if isinstance(ilvl, str) or ilvl is None else ilvl.get(w("val"))
        return num_id.get(w("val")), int(ilvl) if is_number(ilvl) else 0

    def list_prefix(self, p, sid, heading=False):
        """(the bullet or number of the paragraph p as text, its place in a list or None)."""
        num_id, level = self.list_place(p, sid)
        if not num_id or num_id == "0":
            return "", None
        if on(p.find(f"{w('pPr')}/{w('rPr')}/{w('vanish')}")) and not any(
                on(r.find(f"{w('rPr')}/{w('vanish')}")) is False for r in p.iter(w("r"))):
            return "", None  # Word does not count a hidden paragraph
        found = self.numbering.get(num_id) or NO_LIST
        form = found.levels.get(str(level)) or NO_LEVEL
        n = self.count(num_id, found, level)
        name = f"w{num_id}" if re.fullmatch(r"\w{1,18}", num_id) else "w"
        if form.kind == "bullet":
            if heading:
                return "", None
            place = level
            if level == 0:  # "List Bullet 2" is the second level by its name only
                place = extras.level_by_name([self.styles.get(sid, "")])
            return " " * 4 * level + "• ", extras.Item("bullet", place, name=name)
        if form.hidden:
            return "", None
        if not heading and form.kind in LIST_KINDS and form.text in (f"%{level + 1}.", f"%{level + 1})") and not form.plain:
            place = level
            if level == 0:
                place = extras.level_by_name([self.styles.get(sid, "")])
            item = extras.Item(LIST_KINDS[form.kind], place, n, form.text[-1], name)
            return " " * 4 * level + extras.label_text(item) + " ", item
        # A number of another form, such as "2.1.4", "(a)" or "Chapter 1:", is written as text.
        counts = self.counters[found.key]

        def number(m):
            at = int(m[1]) - 1
            other = found.levels.get(str(at)) or NO_LEVEL
            return extras.counted(counts.get(at, other.start), "decimal" if form.plain else
                                  MORE_KINDS.get(other.kind, "decimal"))
        label = re.sub(r"%([1-9])", number, form.text).strip()
        return (label + form.after if label else ""), None

    def count(self, num_id, found, level):
        """Count a paragraph on this level of a list; the number it gets. Lists of one kind go on counting together,
        except where one of them has a first number of its own."""
        counts = self.counters.setdefault(found.key, {})
        if num_id not in self.lists_begun:
            self.lists_begun.add(num_id)
            for ilvl in found.starts:
                counts.pop(int(ilvl) if is_number(ilvl) else 0, None)
        for deeper in [k for k in counts if k > level]:
            after = (found.levels.get(str(deeper)) or NO_LEVEL).restart
            if after is None or level < after:
                del counts[deeper]  # a higher item starts the deeper levels again
        for higher in range(level):  # a deeper item that comes first takes the higher levels as begun
            if higher not in counts:
                counts[higher] = found.starts.get(str(higher), (found.levels.get(str(higher)) or NO_LEVEL).start)
        if level in counts:
            counts[level] += 1
        else:
            counts[level] = found.starts.get(str(level), (found.levels.get(str(level)) or NO_LEVEL).start)
        return counts[level]

    def fb2_id(self, name):
        if name not in self.ids:
            self.ids[name] = f"b{len(self.ids) + 1}"
        return self.ids[name]

    # ---------- pictures ----------
    def picture(self, rid, name, size=None):
        """The binary id for the picture with relationship id rid, or None. size: how large it is shown, in points."""
        rel = self.rel_part.rels.get(rid)
        if rel is None or rel.is_external:
            self.warnings.append(f'Picture "{name}" is not stored in the Word file, so it was left out.')
            return None
        part = rel.target_part
        key = str(part.partname)
        if key in self.binaries:
            return self.sharp(key, part.blob, size) if key in self.drawings else self.binaries[key][0]
        ctype, data = part.content_type, part.blob
        shown = Path(key).name
        from fb2_to_docx import too_many_pixels
        if data.startswith((b"\xff\xd8", b"\x89PNG")):  # some programs name another kind than the picture has
            ctype = fb2_pictures.kind_of(data)
        elif ctype in KEPT_PICTURES:
            ctype = ""
        if ctype in KEPT_PICTURES and too_many_pixels(data):  # the header only: nothing is unpacked
            self.warnings.append(f'Picture "{shown}" is far too large (more than 80 million pixels), '
                                 f'so it was left out for safety.')
            return None
        if ctype not in KEPT_PICTURES:
            try:
                if drawing.kind_of(data):  # SVG, EMF or WMF
                    self.drawings[key] = drawing.draw(data, size)
                    data = self.drawings[key].data
                else:
                    from fb2_to_docx import open_image
                    with open_image(data) as img:  # refuses decompression bombs, as for FB2 books
                        img.seek(0)
                        img.load()
                        data = fb2_pictures.pack(img, data)
                ctype = fb2_pictures.kind_of(data)
            except drawing.DrawingError as exc:
                self.warnings.append(f'Picture "{shown}" {exc}')
                return None
            except Exception as exc:  # Pillow missing, or the picture is damaged or far too large
                if type(exc).__name__ == "DecompressionBombError":
                    self.warnings.append(f'Picture "{shown}" is far too large (more than 80 million pixels), '
                                         f'so it was left out for safety.')
                    return None
                self.warnings.append(f'Picture "{shown}" is damaged or in an unknown format, so it was left out.')
                return None
        bid = f"{'drawing' if key in self.drawings else 'img'}{len(self.binaries) + 1}.{KEPT_PICTURES[ctype]}"
        self.binaries[key] = (bid, ctype, data)
        return bid

    def sharp(self, key, data, size):
        """The binary id of the picture of a drawing that has pixels enough for this size. If there is none, one is made."""
        names = key, *self.larger.get(key, ())
        name = next((name for name in names if self.drawings[name].is_sharp(size)), None)
        if name is None:
            name = names[-1]
            try:
                done = drawing.draw(data, size)
            except drawing.DrawingError:  # what there is must do
                return self.binaries[name][0]
            name = f"{key} {len(names) + 1}"
            ctype = fb2_pictures.kind_of(done.data)
            self.drawings[name] = done
            self.binaries[name] = f"drawing{len(self.binaries) + 1}.{KEPT_PICTURES[ctype]}", ctype, done.data
            self.larger.setdefault(key, []).append(name)
        return self.binaries[name][0]

    def drawing_pictures(self, el, in_head=False):
        """The pictures (extras.Picture) for a <w:drawing>, <w:pict> or <w:object>. in_head: in a header or footer, where a
        line across the page is a picture as well."""
        if self.drawn is None:
            self.drawn = word_drawing.Drawings(self)
        self.drawn.in_head = in_head
        return self.drawn.read(el)

    def side(self, drawing, own):
        """(side, width, height) of a picture that the text flows round, from its drawing and the elements of this; else
        None."""
        if not self.sides or not extras.wanted():
            return None
        if self.rooms is None:
            self.read_rooms()
        room, margin = self.rooms.get(drawing) or self.rooms[None]
        wrap = next((el for el in own if local(el.tag) in ("wrapSquare", "wrapTight", "wrapThrough", "wrap")), None)
        if wrap is None:
            return None
        if local(wrap.tag) == "wrap":  # a drawing of older versions of Word
            if wrap.get("type") not in ("square", "tight", "through"):
                return None
            place = next((lengths(el.get("style")) for el in own if "width" in (el.get("style") or "")), {})
            width, height = place.get("width"), place.get("height")
            align, start = place.get("mso-position-horizontal"), place.get("margin-left", place.get("left"))
            base = place.get("mso-position-horizontal-relative")
            around = wrap.get("side")
        else:
            at = next((el for el in own if local(el.tag) == "positionH"), None)
            size = next((el for el in own if local(el.tag) == "extent"), None)
            if at is None or size is None:
                return None
            width, height = (int(size.get(name)) / 12700 if is_number(size.get(name)) else None for name in ("cx", "cy"))
            said = {local(el.tag): (el.text or "").strip() for el in at.iter() if isinstance(el.tag, str)}
            align, start = said.get("align"), said.get("posOffset", "")
            start = int(start) / 12700 if re.fullmatch(r"-?\d{1,9}", start) else None
            base = at.get("relativeFrom")
            around = wrap.get("wrapText")
        if not isinstance(width, float) or not isinstance(height, (float, type(None))):
            return None
        align = align if align in ("left", "right", "center", "inside", "outside") else None
        start = start if isinstance(start, float) else 0
        if not align and base in ("rightMargin", "right-margin-area", "outsideMargin", "outer-margin-area"):
            align = "right"
        if around in ("left", "right"):  # the text stands on this side of it
            align = {"left": "right", "right": "left"}[around]
        side = extras.side_of(align, start - (margin if base == "page" else 0), width, room)
        return (side, width, height) if side else None

    def read_rooms(self):
        """Find the room for the text around each drawing of the text, on the pages of its part of the document. That of the
        first pages, under None, is for all others."""
        self.rooms, waiting = {}, []
        for el in self.doc.element.body.iter(w("drawing"), w("pict"), w("sectPr")):
            fb2_cancel.check()
            if el.tag != w("sectPr"):
                waiting.append(el)
            elif local(el.getparent().tag) != "sectPrChange":  # it stands at the end of its part
                room = self.text_room(el)
                self.rooms.setdefault(None, room)
                self.rooms.update(dict.fromkeys(waiting, room))
                waiting = []
        self.rooms.setdefault(None, self.text_room(None))

    @staticmethod
    def text_room(section):
        """(the width of the text, the margin at its left) on the pages of the part, in points."""
        size, edges = (section.find(w(name)) if section is not None else None for name in ("pgSz", "pgMar"))
        found = [el.get(w(name)) if el is not None else None for el, name in ((size, "w"), (edges, "left"), (edges, "right"))]
        if not all(map(is_number, found)):
            return extras.USUAL_ROOM, 72
        wide, left, right = (int(value) / 20 for value in found)
        columns = section.find(w("cols"))
        count = columns.get(w("num")) if columns is not None else None
        return (wide - left - right) / (int(count) if is_number(count) and 0 < int(count) < 20 else 1), left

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
                    target = with_part(rels[rid].target_ref, child.get(w("anchor")))
                elif child.get(w("anchor")):
                    target = "#" + self.fb2_id(child.get(w("anchor")))
                if target and not out.link:
                    out.open_link(target)
                    self.runs(child, out)
                    out.close_link()
                else:
                    self.runs(child, out)
            elif child.tag == w("tbl"):  # a table inside a paragraph, as some programs write it
                self.pending.append([child])
            elif child.tag == w("bookmarkStart"):
                if child.get(w("name")) in self.targets:
                    out.anchors.append(self.fb2_id(child.get(w("name"))))
            elif child.tag == w("del") and fb2_changes.kept():
                before, self.struck = self.struck, True
                self.runs(child, out)
                self.struck = before
            elif child.tag in (w("del"), w("moveFrom")) or tag in ("pPr", "rPr", "proofErr"):
                continue
            elif child.tag == "{%s}AlternateContent" % MC:
                choice = word_drawing.choice_of(child)
                if choice is not None:
                    self.runs(choice, out)
            elif tag in ("oMath", "oMathPara"):
                self.formula(child, out)
            elif child.tag in (w("commentRangeStart"), w("commentRangeEnd")):
                out.comment(self.comment_numbers.get(child.get(w("id"))), "start" if tag.endswith("Start") else "end")
            elif tag in ("ins", "moveTo", "smartTag", "customXml", "sdt", "sdtContent", "dir", "bdo"):
                self.runs(child, out)

    def formula(self, el, out):
        if out.field_skip or out.in_toc_field:
            return
        source = office_math.word_to_mathml(el) if extras.holds("math") else ""
        if source:
            out.open_formula(source)
        for text, level in fb2_math.formula(el):
            out.text(text, {level} if level else ())
        if source:
            out.close_formula()
        else:
            self.built_formulas += fb2_math.is_built(el)

    def old_formula(self, el):
        """The formula in a <w:object> made with the Equation Editor or MathType, or None."""
        found = next((e for e in el.iter() if isinstance(e.tag, str) and local(e.tag) == "OLEObject"), None)
        if found is None or not re.match(r"(?i)equation|mathtype", found.get("ProgID") or ""):
            return None
        rel = self.rel_part.rels.get(found.get("{%s}id" % R))
        el = None if rel is None or rel.is_external else old_formulas.embedded(rel.target_part.blob)
        return el if el is not None and fb2_math.plain(fb2_math.formula(el)).strip() else None

    def run(self, r, out):
        fmt = self.run_format(r, out)
        if fmt is not None:
            if out.heading and extras.look_wanted():
                self.heading_letters(r, out)
            self.run_content(list(r), fmt, out, self.signs_of(r))

    @staticmethod
    def signs_of(r):
        """The font of the run r if it is one with signs in the places of letters, such as Wingdings, else None."""
        fonts = r.find(f"{w('rPr')}/{w('rFonts')}")
        name = fonts.get(w("ascii")) if fonts is not None and fonts.get(w("ascii")) == fonts.get(w("hAnsi")) else None
        return name if symbol_fonts.is_one(name) else None

    def run_format(self, r, out):
        """The marks of the text of the run r, such as {"strong", ("look", ...)}; None if it is hidden."""
        props = r.find(w("rPr"))
        fmt = {"strikethrough"} if self.struck else set()
        style = props.find(w("rStyle")) if props is not None else None
        sid = style.get(w("val")) if style is not None else None
        own = {local(prop.tag): prop for prop in props} if props is not None else {}
        if sid or out.style_fmt or own:
            named = self.of_style(sid, "rPr") if sid else {}

            def shown(prop):
                """True if the run has prop, from its own mark or else from its styles. Word turns such a mark off
                again where the styles of the paragraph and of the letters both have it."""
                return on(own[prop]) if prop in own else on(named.get(prop)) != (prop in out.style_fmt)
            rtl = on(own.get("rtl"))  # Hebrew and Arabic letters have marks of their own
            if shown("b") or rtl and on(own.get("bCs")):
                fmt.add("strong")
            if shown("i") or rtl and on(own.get("iCs")):
                fmt.add("emphasis")
            if shown("strike") or shown("dstrike"):
                fmt.add("strikethrough")
            va = own.get("vertAlign", named.get("vertAlign", out.style_look.get("vertAlign")))
            if va is not None and va.get(w("val")) in ("superscript", "subscript"):
                fmt.add("sup" if va.get(w("val")) == "superscript" else "sub")
        if props is not None:
            name = self.styles.get(sid, "")
            if name in ("strong",) or name.endswith(" strong"):
                fmt.add("strong")
            if name in ("emphasis",) or name.endswith(" emphasis"):
                fmt.add("emphasis")
            if "code" in name or "html" in name and "typewriter" in name:
                fmt.add("code")
            if on(props.find(w("vanish"))) or on(props.find(w("webHidden"))):
                return None
        if extras.is_typewriter(self.font_of(own, self.of_style(sid, "rPr") if sid else {}, self.of_style(out.style, "rPr"))):
            fmt.add("code")
        look = self.look(props, out)
        if look:
            fmt.add(look)
        return fmt

    @staticmethod
    def font_of(*places):
        """The name of the font that the first of places, the marks {name: element} of a text and of its styles, gives it."""
        for marks in places:
            fonts = marks.get("rFonts")
            if fonts is not None and any(fonts.get(w(name)) for name in ("ascii", "hAnsi", "asciiTheme", "hAnsiTheme")):
                return "" if fonts.get(w("asciiTheme")) else fonts.get(w("ascii")) or fonts.get(w("hAnsi"))
        return ""

    def run_content(self, children, fmt, out, signs=None):
        """signs: the font of the text, if it is one with signs in the places of letters, such as Wingdings."""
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
                out.text(symbol_fonts.text(signs, child.text or ""), fmt)
            elif child.tag == w("sym"):  # Word's Insert Symbol
                out.text(self.sign(child), fmt)
            elif tag in ("tab", "ptab"):
                out.tab(fmt)
            elif tag in ("br", "cr"):
                if child.get(w("type")) in ("page", "column"):
                    out.only_break = True
                    out.new_page(child.get(w("type")) == "page")  # a new column parts the words as well
                else:
                    out.line_break()
            elif child.tag == w("commentReference"):
                out.comment(self.comment_numbers.get(child.get(w("id"))), "")
            elif tag == "noBreakHyphen":
                out.text("‑", fmt)
            elif tag == "softHyphen":
                out.text("­", fmt)
            elif tag in ("footnoteReference", "endnoteReference"):
                kind = tag[:-len("Reference")]
                mark = ""
                again = child.get(docx_prepare.AGAIN)  # the text of a mark that comes a second time
                if again is not None and (kind, child.get(w("id"))) not in self.note_numbers:
                    out.text(again, fmt)
                    continue
                if child.get(w("customMarkFollows"), "0").lower() not in ("0", "false", "off"):  # the rest of the run is the mark typed by hand
                    rest = children[children.index(child) + 1:]
                    if all(el.tag in (w("t"), w("sym")) for el in rest):
                        mark = extras.typed_mark("".join(
                            self.sign(el) if el.tag == w("sym") else symbol_fonts.text(signs, el.text or "") for el in rest))
                number = self.note(kind, child.get(w("id")), mark)
                if number:
                    out.note(number, self.note_labels[number])
                    if mark:
                        return
            elif tag == "object" and (made := self.old_formula(child)) is not None:
                self.formula(made, out)
            elif tag in ("drawing", "pict", "object"):
                for bid in self.drawing_pictures(child):
                    if out.cell or out.in_toc_field or in_the_line(child):
                        out.image(bid)
                    else:
                        self.beside.append(bid)
            elif child.tag == "{%s}AlternateContent" % MC:
                choice = word_drawing.choice_of(child)
                if choice is not None:
                    self.run_content(list(choice), fmt, out, signs)
            elif child.tag == w("r"):  # some programs put a run into a run
                self.run(child, out)
            elif tag == "ruby":  # a word with a reading mark over it
                base, reading = child.find(w("rubyBase")), child.find(w("rt"))
                if base is not None:
                    out.ruby("".join(t.text or "" for t in base.iter(w("t"))) or "\ufffc" * (len(base) > 0),
                             lambda fmt: self.runs(base, out),
                             "".join(t.text or "" for t in reading.iter(w("t"))) if reading is not None else "", fmt)

    def sign(self, el):
        """The character that Word's <w:sym> stands for."""
        try:
            code = int(el.get(w("char")) or "", 16)
        except ValueError:
            return ""
        found = symbol_fonts.sign(el.get(w("font")), code)
        if found is None:  # a font this program does not know: the character itself, or a mark that one is missing
            found = chr(code) if 32 <= code < 0xD800 else "\ufffd"
            self.unknown_signs += found == "\ufffd"
        return found

    def note(self, kind, word_id, mark=""):
        """The number in the book of the note of this kind with this id, or None. mark: the mark typed by hand for it."""
        key = (kind, word_id)
        if key in self.note_numbers:
            return self.note_numbers[key]
        source = self.word_notes[kind].get(word_id)
        if source is None:
            return None
        number, _ = self.add_note(source, kind, mark)
        self.note_numbers[key] = number
        if kind == "endnote":
            self.note_forms[number] = self.end_forms.get(word_id, extras.USUAL_END)
        if mark:
            self.leave_out_mark(source, mark)
        return number

    def add_note(self, source, kind, mark=""):
        """(number, what stands for it) of a new note. source: its element in the file, or its blocks as word_inserted.Ready."""
        number = len(self.notes) + 1
        self.notes.append((number, source, kind))
        self.unnumbered += bool(mark)
        self.note_labels[number] = mark or str(number - self.unnumbered)
        self.own_marks[number] = mark
        return number, self.note_labels[number]

    def leave_out_mark(self, note, mark):
        """Take the mark typed by hand off the beginning of the note, where it stands again."""
        texts = list(next(note.iter(w("p")), note).iter(w("t"), w("sym")))
        for n, el in enumerate(texts):
            begin = "".join((one.text or "") if one.tag == w("t") else self.sign(one) for one in texts[:n + 1]).lstrip()
            if not mark.startswith(begin):
                if begin.startswith(mark) and el.tag == w("t"):  # the text goes on in the same run
                    el.text = begin[len(mark):]
                    texts = texts[:n]
                else:
                    texts = []
                break
            if begin == mark:
                texts = texts[:n + 1]
                break
        else:
            texts = []
        for el in texts:
            el.getparent().remove(el)

    def end_form(self, section=None):
        """How the document, or this part of it, numbers its endnotes: one of extras.NUMBERS."""
        for el in (section, self.doc.settings.element):
            form = el.find(f"{w('endnotePr')}/{w('numFmt')}") if el is not None else None
            if form is not None:
                return form.get(w("val")) if form.get(w("val")) in extras.NUMBERS else extras.USUAL_END
        return extras.USUAL_END

    def read_end_forms(self):
        """Find out how each endnote is numbered, which the part of the document says in which it is."""
        waiting = []
        if self.word_notes["endnote"]:
            for el in self.doc.element.body.iter(w("endnoteReference"), w("sectPr")):
                if el.tag == w("endnoteReference"):
                    waiting.append(el.get(w("id")))
                elif local(el.getparent().tag) != "sectPrChange":
                    self.end_forms.update(dict.fromkeys(waiting, self.end_form(el)))
                    waiting = []

    def note_words(self, section):
        """What is special in the endnotes of this part of the document, as extras.Pages has it."""
        if not self.end_forms:
            return ""
        whole, part = (el.find(w("endnotePr")) for el in (self.doc.settings.element, section))
        said = {local(el.tag): el.get(w("val")) for pr in (whole, part) if pr is not None for el in pr}
        place = whole.find(w("pos")) if whole is not None else None  # which only the document as a whole can say
        form = self.end_form(section)
        return extras.note_words(form if form != self.end_form() else "",
                                 place is not None and place.get(w("val")) == "sectEnd" and not on(section.find(w("noEndnote"))),
                                 said.get("numRestart") == "eachSect")

    def inline(self, el, prefix=""):
        """The paragraph el as a list of FB2 <p> lines (soft line breaks start a new line)."""
        out = Inline(self)
        out.style = self.style_name(el)[0] or self.normal
        if prefix:
            out.text(prefix)
        self.runs(el, out)
        return out

    # ---------- blocks ----------
    def blocks(self, container):
        """Block items in order: ("heading", level, Inline), ("p", Inline, style, alignment),
        ("table", element), ("image", ids), ("empty",) or ("empty", line) for a line across the page."""
        items = []
        for el in container:
            fb2_cancel.check()
            line = self.line_before(el) if self.lines and el.tag in (w("p"), w("tbl")) else None
            if line:
                items.append(("empty", line if extras.wanted() else None))
            if el.tag == w("p"):
                items += self.paragraph(el)
                end = el.find(f"{w('pPr')}/{w('sectPr')}") if self.part_ends else None
                if end is not None and end in self.part_ends:
                    items.append(("part", self.part_ends[end]))
            elif el.tag == w("tbl"):
                if not self.in_toc:
                    items.append(("table", self.table(el)))
                    items += self.boxes()
            elif el.tag == w("sdt"):
                gallery = el.find(f"{w('sdtPr')}/{w('docPartObj')}/{w('docPartGallery')}")
                if gallery is not None and "contents" in (gallery.get(w("val")) or "").lower():
                    content = el.find(w("sdtContent"))
                    if content is not None and any(self.contents_entry(child) for child in content):
                        items += self.after_contents(content)
                        continue
                content = el.find(w("sdtContent"))
                if content is not None:
                    items += self.blocks(content)
            elif local(el.tag) in ("customXml", "ins", "moveTo"):
                items += self.blocks(el)
            elif el.tag == "{%s}AlternateContent" % MC and len(el):  # the first way is the one wanted most
                items += self.blocks(el[0])
            elif el.tag == w("altChunk"):
                items += self.inserted.items(el, not items and container is self.doc.element.body)
        return items

    def line_before(self, el):
        """The line across the page between the paragraph or table el and the paragraph before it, or None."""
        if el.tag == w("tbl"):
            return self.lines.paragraph()
        sid, name = self.style_name(el)
        shown = self.borders(el, sid)
        left = self.layout(el).get("left", 0) if shown else 0
        return self.lines.paragraph(shown, left, name in ("title", "subtitle", "section subtitle") or
                                    self.heading_level(el, sid, name) is not None)

    def borders(self, p, sid):
        """{side: line as extras.edge gives it} of the sides on which the paragraph p of the style sid has a line."""
        own = p.find(f"{w('pPr')}/{w('pBdr')}")
        shown = {}
        for frame in (self.of_style(sid or self.normal, "pPr").get("pBdr"), own):
            for side in frame if frame is not None else ():
                name_of = {"start": "left", "end": "right"}.get(local(side.tag), local(side.tag))
                shown.pop(name_of, None)
                if side.get(w("val")) not in ("nil", "none"):
                    shown[name_of] = edge_of(side)
        return shown

    def blocks_apart(self, container):
        """The blocks of a text that does not stand between the paragraphs of the page: a note or a text box."""
        before, self.lines = self.lines, extras.LineFinder() if extras.wanted() else None
        items = self.blocks(container)
        line = self.lines.paragraph() if self.lines else None
        if line:
            items.append(("empty", line))
        self.lines = before
        return items

    def after_contents(self, content):
        """The blocks that stand after the table of contents in its content control, where some documents hold
        the text of whole chapters too. The table of contents itself is left out."""
        found = []
        extras.tell(extras.CONTENTS)
        for el in content if content is not None else ():
            inside = self.in_toc
            made = self.blocks([el])
            if inside or self.in_toc or not found and not made or self.contents_entry(el):
                found = [[item for item in made if item[0] == "part"]]
            elif found:
                found.append(made)
        return [item for made in found for item in made]

    def contents_entry(self, el):
        """True if el is a line of a table of contents: in one of its styles, or with a field of its own."""
        if el in self.figure_lines:
            return False
        name = self.style_name(el)[1] if el.tag == w("p") else ""
        return name.startswith("toc") or name == "table of contents" or any(
            re.match(r"\s*(TOC|PAGEREF)\b", "".join(i.itertext())) for i in el.iter(w("instrText")))

    def paragraph(self, p):
        self.new_page = [False, False]  # whether a new page begins before and after the paragraph
        items = self.paragraph_items(p)
        before, after = ([("part", extras.NEW_PAGE)] * bool(said) for said in self.new_page)
        return before + self.with_pictures(items) + after

    def with_pictures(self, items):
        """items, those of a paragraph, with the pictures that stand beside it and the text boxes in it."""
        if self.beside:
            text = bool(items) and items[0][0] == "p"
            before = [bid for bid in self.beside if text and extras.SIDE in bid.details]
            after = [bid for bid in self.beside if not (text and extras.SIDE in bid.details)]
            items = [("image", [bid], (), "beside") for bid in before] + [item for item in items if item[0] != "empty"] \
                + ([("image", extras.place_pictures(after))] if after else [])
            self.beside = []
        return items + self.boxes()

    def boxes(self):
        """The blocks in the text boxes met since the last time."""
        items = []
        while self.pending:
            box = self.pending.pop(0)
            items += self.blocks_apart(box)
        return items

    def paragraph_items(self, p):
        sid, name = self.style_name(p)
        was_in_toc = self.in_toc
        out = Inline(self)
        contents = (name.startswith("toc") or name == "table of contents") and p not in self.figure_lines and (
            was_in_toc or self.has_contents or extras.contents_line(raw_text(p)))  # else the style is used for headings
        if contents:
            out.field_skip = 1  # entries of a table of contents are left out
        out.in_toc_field = self.in_toc
        level = self.heading_level(p, sid, name)
        prefix, item = self.list_prefix(p, sid, heading=bool(level))
        if level and not re.search(r"[^\W\d_]{3}", prefix) and not any((t.text or "").strip() for t in p.iter(w("t"))):
            prefix = ""  # an empty line in the look of a heading makes no chapter
        self.start_look(p, out, sid, prefix, item, heading=level is not None or name == "title")
        self.runs(p, out)
        self.share_place(out.anchors)
        self.in_toc = out.in_toc_field
        if was_in_toc or contents or out.toc_seen:
            extras.tell(extras.CONTENTS)
            return []
        if out.breaks or extras.wanted():
            self.new_page = out.pages_around()
            self.new_page[0] = self.new_page[0] or on(self.par_prop(p, sid, "pageBreakBefore"))
        align = p.find(f"{w('pPr')}/{w('jc')}")
        align = align.get(w("val")) if align is not None else ""
        if not out.has_text():
            if out.images:
                return [("image", extras.place_pictures(out.images, out.look, out.line_els))]
            if out.only_break:
                return []
            return [("empty", False, extras.without(out.look, "border", "tab-stops") if extras.holds("space") else "")]
        letters = max(out.letters, key=out.letters.get, default="")
        if level:
            out.look = extras.joined(out.look, letters)
            out.level = level
            return [("heading", level, out)]
        kind = "p"
        if name == "title":
            kind = "title"
        elif name in ("subtitle", "section subtitle"):
            kind = "subtitle"
        elif name in ("verse", "verse quote"):  # the program's own styles for poems (see BOOK_STYLES)
            out.look = ""
            return [("verse", out, align, name == "verse quote")]
        elif name == "poem title":
            kind = "poemtitle"
        elif name == "text author":
            kind = "textauthor"
        elif name in ("quote", "intense quote", "block text") or "quote" in name or "epigraph" in name:
            kind = "cite"
        if kind != "p":  # it has a look of its own in every format; only a centred quote stays centred
            out.look = extras.framed(extras.par_look("center" if kind == "cite" and align == "center" else ""),
                                     extras.frame(out.look))
        if letters:
            out.look = extras.joined(out.look, letters)
        return [(kind, out, align)]

    def par_prop(self, p, sid, name):
        """The property name of the paragraph p of the style sid, or None."""
        own = p.find(f"{w('pPr')}/{w(name)}")
        return own if own is not None else self.of_style(sid or self.normal, "pPr").get(name)

    def share_place(self, anchors):
        """An element has room for one name only: links to the other names of its place will lead to that one."""
        self.same_place.update((other, anchors[0]) for other in anchors[1:] if other != anchors[0])

    def start_look(self, p, out, sid, prefix="", item=None, heading=False, in_cell=False):
        """Give out the look of the paragraph p and write the bullet or number of a list item."""
        out.heading, out.style = heading, sid or self.normal
        if not heading and not self.own_look(self.styles.get(sid, "")):
            out.style_fmt = self.style_format(sid)
        if extras.wanted():
            out.style_look = self.of_style(sid or self.normal, "rPr")
            if in_cell and self.in_part:  # what the style of the table says counts less than that of the paragraph
                out.style_look = {**self.in_part, **out.style_look}
                out.style_fmt = out.style_fmt | {prop for prop in ("b", "i") if on(self.in_part.get(prop))}
            layout = self.layout(p)
            if item:  # the result's own lists have their places
                for name in ("left", "first", "tabs"):
                    layout.pop(name, None)
            out.look = extras.par_look(**layout)
            sides = self.borders(p, sid)
            if heading or in_cell or "left" in sides or "right" in sides:  # others are lines across the page (see line_before)
                out.look = extras.framed(out.look, sides)
        if prefix:
            out.label(prefix, item)

    @staticmethod
    def own_look(name):
        """True if paragraphs of the style called name become a part of the book with a look of its own."""
        return name in ("title", "subtitle", "section subtitle", "verse", "verse quote", "poem title", "text author",
                        "block text") or "quote" in name or "epigraph" in name

    def style_format(self, sid):
        """The marks, such as {"b", "i"}, that the paragraph style sid gives its text and ordinary text has not."""
        if not sid or sid == self.normal:
            return frozenset()
        props, usual = self.of_style(sid, "rPr"), self.of_style(self.normal, "rPr")
        return frozenset(prop for prop in ("b", "i", "strike", "dstrike")
                         if on(props.get(prop)) and not on(usual.get(prop)))

    def cell_content(self, tc, out):
        """Write the paragraphs of the table cell tc, and the tables in it, into out."""
        first = True
        for el in self.cell_blocks(tc):
            fb2_cancel.check()
            if el.tag == w("altChunk"):
                first = word_inserted.into_cell(self.inserted.items(el), out, first)
                continue
            if el.tag == w("tbl"):
                self.nested += 1
                inner = self.table(el)
                self.nested -= 1
                if inner is not None:
                    if not first:
                        out.text(" ")
                    out.nested_table(inner)
                    first = False
                continue
            sid, _ = self.style_name(el)
            prefix, item = self.list_prefix(el, sid)
            cell_look = out.look
            self.start_look(el, out, sid, in_cell=True)
            place = out.first_in_cell(item) if first else out.cell_paragraph(item)
            out.look = cell_look
            if prefix:
                out.label(prefix, None)
            first = False
            before, self.lines = self.lines, extras.LineFinder()
            self.runs(el, out)
            if self.lines.paragraph() and place is not None:  # a line drawn in the cell
                place.set(extras.STYLE, extras.framed(place.get(extras.STYLE), {"bottom": "", **extras.frame(place.get(extras.STYLE))}))
            self.lines = before

    def cell_blocks(self, tc):
        """The paragraphs and tables of a cell. A table nested too deeply is given as its paragraphs."""
        for el in tc:
            if el.tag in (w("p"), w("altChunk")) or el.tag == w("tbl") and self.nested < extras.MAX_NESTED:
                yield el
            elif el.tag == w("tbl"):
                yield from el.iter(w("p"))
            elif local(el.tag) in ("sdt", "sdtContent", "customXml", "ins", "moveTo"):
                yield from self.cell_blocks(el)

    def cell_lines(self, tc):
        """The paragraphs of a cell, with those of the tables in it; text boxes come after the table."""
        for el in self.cell_blocks(tc):
            if el.tag != w("tbl"):
                yield el
                continue
            self.nested += 1
            for tr in table_parts(el, "tr"):
                for inner in table_parts(tr, "tc"):
                    yield from self.cell_lines(inner)
            self.nested -= 1

    def table(self, tbl, fill=None):
        """The table of the book for tbl. fill(cell of the file, cell of the book): writes the content of a cell in another
        way than as text."""
        table = etree.Element(fb("table"))
        lines = TableLines(self, tbl) if extras.wanted() else None
        outside, self.in_table = self.in_table, lines.paragraphs if lines else {}
        spans = {}  # column -> [td, rowspan] of the cell that a vertical merge continues
        anchors = []  # links to a place in a cell lead to the table
        for tr in table_parts(tbl, "tr"):
            row = etree.SubElement(table, fb("tr"))
            if lines:
                lines.row(tr, row)
            header = on(tr.find(f"{w('trPr')}/{w('tblHeader')}"))
            col = 0
            grid_before = tr.find(f"{w('trPr')}/{w('gridBefore')}")
            if grid_before is not None and is_number(grid_before.get(w("val"))):
                col += int(grid_before.get(w("val")))
            continued = []  # cells of earlier rows that this row continues
            for tc in table_parts(tr, "tc"):
                pr = tc.find(w("tcPr"))
                span = pr.find(w("gridSpan")) if pr is not None else None
                span = int(span.get(w("val"))) if span is not None and is_number(span.get(w("val"))) else 1
                if lines:
                    lines.cell(col, span, pr)
                merge = pr.find(w("vMerge")) if pr is not None else None
                if merge is not None and merge.get(w("val"), "continue") == "continue" and col in spans:
                    spans[col][1] += 1
                    spans[col][0].set("rowspan", str(spans[col][1]))
                    if lines:
                        lines.goes_on(spans[col][0], col, span, pr)
                    continued.append(spans[col])
                    col += span
                    continue
                cell = etree.SubElement(row, fb("th" if header else "td"))
                if span > 1:
                    cell.set("colspan", str(span))
                out = Inline(self, cell)
                if extras.wanted():
                    part_ground, self.in_part = lines.part_look(col, span)
                    if fill is None:
                        around = self.in_part
                        self.cell_content(tc, out)
                        self.in_part = around
                    self.in_part = {}
                    shade = pr.find(w("shd")) if pr is not None else None
                    ground = extras.color("#" + (shade.get(w("fill")) or "")) if shade is not None else None
                    ground = ground or part_ground
                    if ground and extras.look_wanted():
                        cell.set(extras.FILL, ground)
                    lines.put(cell, col, span, pr)
                else:
                    for n, p in enumerate(self.cell_lines(tc)):
                        if p.tag == w("altChunk"):
                            word_inserted.into_cell(self.inserted.items(p), out, not n)
                            continue
                        if n:
                            out.text(" ")
                        sid = self.style_name(p)[0]
                        out.style = sid or self.normal
                        prefix = self.list_prefix(p, sid)[0].lstrip()
                        if prefix:
                            out.text(prefix)
                        self.runs(p, out)
                out.finish_cell()
                if fill is not None:
                    fill(tc, cell)
                anchors += out.anchors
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
        if anchors and not self.nested:
            table.set("id", anchors[0])
            self.share_place(anchors)
        self.in_table = outside
        if lines:
            lines.finish(table)
        return table if len(table) else None

    # ---------- the book ----------
    def build(self):
        self.read_base()
        self.read_comments()
        self.read_heads()
        self.lines = extras.LineFinder()
        items = self.blocks(self.doc.element.body)
        line = self.lines.paragraph()
        if line:
            items.append(("empty", line if extras.wanted() else None))
        self.lines = None
        core = self.doc.core_properties
        author_text, comments = core_texts(core)
        title = (core.title or "").strip()
        cover = None
        body_title = None
        authors = [a.strip() for a in re.split(r"[;\n]" if ";" in author_text else r"[,\n]",
                                                  author_text) if a.strip()]
        # A picture before any text is the cover; a Title paragraph at the start is the book title.
        parts = []  # what stands for new parts of the document before the title

        def next_items():
            while items and items[0][0] in ("empty", "part"):
                if items[0][0] == "part":
                    parts.append(items[0])
                items.pop(0)
        next_items()
        if items and items[0][0] == "image" and len(items[0][1]) == 1 and items[0][3:] != ("beside",) \
                and not extras.keeps_first_picture():
            cover = items.pop(0)[1][0]
            next_items()
        info = {}
        start = next((i for i, item in enumerate(items[:40]) if item[0] in ("title", "heading")), None)
        if start is not None and items[start][0] == "title" and self.info_lines(items[:start], core, info) and not extras.keeping():
            parts += [item for item in items[:start] if item[0] == "part"]
            del items[:start]  # the book information page that fb2_to_docx writes before the title
        elif not extras.keeping():
            info = {}
        if on(self.doc.settings.element.find(w("autoHyphenation"))):
            extras.tell(extras.HYPHENS)
        if extras.told(extras.CONTENTS):  # the heading of the contents goes with their lines
            lone = next((i for i, item in enumerate(items) if item[0] in ("p", "heading") and
                         item[2 if item[0] == "heading" else 1].plain().lower().strip(" :")
                         in extras.TOC_TITLES), None)
            if lone is not None:
                del items[lone]
        front, items = extras.before_title(items, "title")
        if items and items[0][0] == "title":
            body_title = items.pop(0)[1]
            if not title:
                title = body_title.plain()
            first = next((n for n, item in enumerate(items) if item[0] != "empty"), 0)
            if items and items[first][0] == "p" and authors and not extras.keeping() and items[first][1].plain() in (
                    ", ".join(authors), "; ".join(authors)):
                items.pop(first)  # the authors line under the title, as fb2_to_docx writes it
        nameless = not title
        if nameless:
            title = self.src.stem
        lang = self.language(items)

        root = etree.Element(fb("FictionBook"), nsmap={None: FB, "l": XLINK})
        for name, value in ((extras.FONT, self.base[0]), (extras.SIZE, self.base[1])):
            if value:
                root.set(name, str(value))
        if nameless and extras.wanted():
            root.set(extras.NAMELESS, "1")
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
        for item in parts:
            body.append(extras.part_mark(item[1], etree.Element))
        self.sections_content(body, front)
        if body_title is not None:
            body_title.into_title(etree.SubElement(body, fb("title")))
        self.sections(body, items)
        # Notes, which may refer to further notes, so the list can grow while it is written.
        self.sides = False
        if self.notes:
            notes = etree.SubElement(root, fb("body"), name="notes")
            head = etree.SubElement(notes, fb("title"))
            etree.SubElement(head, fb("p")).text = NOTES_TITLES.get(lang, "Notes")
            i = 0
            while i < len(self.notes):
                number, source, kind = self.notes[i]
                i += 1
                self.rel_part = self.note_part.get(kind, self.part)
                sec = etree.SubElement(notes, fb("section"), id=f"n{number}")
                if kind == "endnote" and extras.wanted():
                    sec.set(extras.END, self.note_forms.get(number, extras.USUAL_END))
                if self.own_marks[number] and extras.wanted():
                    sec.set(extras.OWN_MARK, self.own_marks[number])
                etree.SubElement(etree.SubElement(sec, fb("title")), fb("p")).text = self.note_labels[number]
                self.sections_content(sec, source if isinstance(source, word_inserted.Ready) else self.blocks_apart(source))
                fix_section(sec)
        for bid, ctype, data in self.binaries.values():
            el = etree.SubElement(root, fb("binary"), id=bid)
            el.set("content-type", ctype)
            el.text = base64.b64encode(data).decode("ascii")
        extras.settle(root)
        self.extras.attach(root)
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
            if item[0] in ("empty", "image", "part"):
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
            lang = "ru" if cyrillic > latin else book_language(sample)
        return lang

    @staticmethod
    def keeps_room():
        """True if empty lines are to stay as they are."""
        return extras.holds("space")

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
                if item[2].level and extras.keeping():
                    sec.find(fb("title")).set(extras.LEVEL, str(item[2].level))
                stack.append((level, sec))
            elif len(stack) == 1:
                lead.append(item)
            else:
                self.sections_content(stack[-1][1], [item])
        if lead or not any(local(c.tag) == "section" for c in body):
            sec = etree.SubElement(body, fb("section"))
            self.sections_content(sec, lead)
        for sec in reversed(list(body.iter(fb("section")))):  # inner sections first
            fix_section(sec, self.keeps_room())
        if not any(local(c.tag) == "section" for c in body):
            etree.SubElement(etree.SubElement(body, fb("section")), fb("empty-line"))

    def sections_content(self, sec, items):
        cite = None
        signed = False  # the quote has its author; looked for only once, as a quote can be the whole of a long text
        for item in items:
            kind = item[0]
            if kind != "cite":
                cite = None
            if kind == "empty":
                etree.SubElement(sec, fb("empty-line"), {extras.RULE: item[1]} if item[1:] and item[1] else
                                 {extras.STYLE: item[2]} if item[2:] and item[2] else {})
            elif kind == "part":
                sec.append(extras.part_mark(item[1], etree.Element))
            elif kind == "image":
                for n, bid in enumerate(item[1]):
                    put_picture(sec, bid)
                    if n == 0 and len(item) > 2 and item[2]:
                        sec[-1].set("id", item[2][0])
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
                        cite, signed = last, last.find(fb("text-author")) is not None
                        while local(sec[-1].tag) == "empty-line":
                            sec.remove(sec[-1])
                if cite is not None and signed and tag == "p":
                    cite = None  # text after the author starts a new quote
                if cite is None:
                    starts = not any(local(c.tag) not in ("title", "epigraph") for c in sec)
                    cite = etree.SubElement(sec, fb("epigraph" if starts and sec.find(fb("title")) is not None
                                                     else "cite"))
                    signed = False
                for line in item[1].lines():
                    line.tag = fb(tag)
                    line.attrib.pop(NEW_PAGE, None)
                    cite.append(line)
                    signed = signed or tag == "text-author"
            elif kind in ("p", "title", "subtitle"):
                for line in item[1].lines():
                    if line.attrib.pop(NEW_PAGE, None):
                        sec.append(extras.part_mark(extras.NEW_PAGE, etree.Element))
                    if kind != "p":
                        line.tag = fb("subtitle")
                        if len(line) == 1 and local(line[0].tag) == "strong" and not (line.text or "").strip() \
                                and not (line[0].tail or "").strip():
                            etree.strip_tags(line, fb("strong"))  # a subtitle is bold by its look
                    sec.append(line)
            elif kind == "heading":  # a heading inside a note
                for line in item[2].lines():
                    line.tag = fb("subtitle")
                    line.attrib.pop(NEW_PAGE, None)
                    sec.append(line)


def poems(items):
    """The items with the program's own verse lines ("Verse" style) joined into poems: the "Poem Title"
    paragraphs before them are the poem's title (later ones, a stanza's), an empty paragraph between
    lines starts a new stanza, and "Text Author" paragraphs after them are the poem's author."""
    out, i, n = [], 0, len(items)

    def kind(at):
        if at < n and items[at][0] == "empty" and items[at][1:] and items[at][1]:
            return "line"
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
                for line in items[i][1].lines(verse=True):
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


def fix_section(sec, room=False):
    """Make a section follow the FB2 rules: content after the title, either subsections
    or text but not both, no empty-line at the ends, and no picture before the first text.
    room: keep every empty line, as the document has them."""
    children = list(sec)
    head = [c for c in children if local(c.tag) in ("title", "epigraph")]
    rest = [c for c in children if local(c.tag) not in ("title", "epigraph")]
    subs = [c for c in rest if local(c.tag) == "section"]
    content = [c for c in rest if local(c.tag) != "section"]
    if subs and content:
        # Text before the first subsection goes into an untitled section of its own.
        first = rest.index(subs[0])
        wrap = etree.Element(fb("section"))
        for c in rest[:first]:
            wrap.append(c)
        subs[0].addprevious(wrap)
        fix_section(wrap, room)
        for c in rest[first:]:
            if local(c.tag) != "section":  # cannot happen with nesting by heading level
                sec.remove(c)
        return
    if subs:
        return
    if room and any(not is_blank(c) for c in content):
        for before, c in zip(content, content[1:]):
            if c.get(extras.RULE) and is_blank(before):  # a line across the page takes the place of the empty one before it
                sec.remove(before)
        return
    for at in range(len(content) - 1, -1, -1):
        if is_blank(content[at]):
            sec.remove(content.pop(at))
        elif content[at].tag != extras.PART:
            break
    found, content, previous = content, [], True  # so those at the start go too
    for c in found:
        if is_blank(c) and previous:
            sec.remove(c)
            continue
        if local(c.tag) == "empty-line" and content and is_blank(content[-1]):
            sec.remove(content.pop())  # a line across the page takes the place of the empty one before it
        content.append(c)
        previous = local(c.tag) == "empty-line" or c.tag == extras.PART
    if content and local(content[0].tag) == "image" and not content[0].get(extras.SIDE):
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
    return next((c for c in reversed(sec) if not is_blank(c)), None)


def is_blank(el):
    """True for an empty line of the book, unless a line across the page stands there."""
    return local(el.tag) == "empty-line" and not el.get(extras.RULE)


NEW_PAGE = "new-page"  # attribute of a line while the book is made: a new page begins before it
MAX_INSTRUCTION = 20_000  # characters of a field's instruction (a link's address, say) that are kept
MAX_FIELDS = 1000  # fields inside each other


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
        self.field_stack = []  # for each open field: [instruction, phase, link opened, skip, word with a reading mark]
        self.in_instr = False
        self.field_skip = 0
        self.look = ""  # the look of the paragraph (see book_extras)
        self.item = None  # its place in a list
        self.level = 0  # that of a heading in the document, if the document says it
        self.style = None  # the style of the paragraph
        self.style_look = {}  # the look that the paragraph's style gives its text
        self.style_fmt = frozenset()  # the bold and the like that it gives (see Book.style_format)
        self.heading = False
        self.letters = {}  # the looks of the letters of a heading, and how many have each
        self.in_formula = None
        self.word = None  # the word with a reading mark being written
        self.link_in_word = False
        self.readings = []  # reading marks that are to follow the text in brackets
        self.word_before = ""  # the last word that has one of them
        self.readings_fmt = frozenset()
        self.in_list_cell = False
        self.in_toc_field = False
        self.toc_seen = False
        self.only_break = False
        self.breaks = set()  # the numbers of the lines that begin on a new page
        self.first_seen = False  # the first paragraph of the table cell is there, though it may be empty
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
        if self.readings:
            readings, self.readings = self.readings, []
            opening, closing = extras.brackets(self.word_before)
            self.text(opening + extras.joined_readings(readings) + closing, self.readings_fmt)
            self.flush()

    @property
    def current(self):
        return self.line_els[-1]

    def container(self):
        self.flush()
        return self.holder()

    def holder(self):
        """The element that what comes next goes into."""
        if self.in_formula is not None:
            return self.in_formula
        if self.word is not None and not (self.link is not None and self.link_in_word):
            return self.word
        return self.link if self.link is not None else self.lines_made[-1]

    # ---------- reading marks ----------
    def ruby(self, word, write, reading, fmt=frozenset()):
        """A word with a reading mark over it, or with the reading in brackets if the result cannot show such marks.
        write(fmt) writes the word, of which word is the text, with the formats fmt."""
        reading = " ".join(extras.clean(reading).split())[:extras.MAX_READING]
        if not reading or self.field_skip or self.in_toc_field:
            write(fmt)
        elif not word.strip():
            write(fmt)
            self.text(reading, fmt)
        elif not extras.shows_readings() or self.word is not None or self.in_formula is not None:
            # The readings of words that follow one another stand together after the last one, so that a word with a
            # mark over each letter stays whole.
            before, self.readings = self.readings, []
            if extras.DOTS.match(reading):
                self.readings = before
                self.flush()
                write(frozenset(fmt) | {"emphasis"})  # they only stress the word
                return
            write(fmt)
            self.readings, self.word_before, self.readings_fmt = before + [reading], word, frozenset(fmt)
        else:
            self.word = etree.SubElement(self.container(), extras.RUBY, reading=reading)
            self.link_in_word = False
            self.leaf = None
            write(fmt)
            self.flush()
            el, self.word, self.leaf = self.word, None, None
            if not has_content(el):  # such as a picture that is missing: the reading is all there is
                el.getparent().remove(el)
                self.text(reading.join(extras.brackets(word)), fmt)
                return
            while len(el) == 1 and not el.text and not el[0].tail and el[0].tag != extras.RUBY and (
                    local(el[0].tag) in ("strong", "emphasis", "strikethrough", "sup", "sub", "code") or el[0].tag == extras.LOOK
                    or local(el[0].tag) == "a" and el[0].get("type") != "note" and self.link is None):
                inner = el[0]  # the look of the whole word is that of its reading too
                el.getparent().replace(el, inner)
                el.text, el[:], inner.text = inner.text, list(inner), None
                inner.append(el)

    # ---------- what goes beyond FB2 (see book_extras) ----------
    def open_formula(self, source):
        """The text up to close_formula is the plain form of the formula with the MathML source."""
        if self.field_skip or self.in_toc_field:
            return
        self.in_formula = etree.SubElement(self.container(), extras.MATH, mathml=source)
        self.leaf = None

    def close_formula(self):
        self.flush()
        self.in_formula = self.leaf = None

    def comment(self, number, at):
        """The place of a comment: its start, its end, or the comment itself."""
        if number and not self.field_skip and not self.in_toc_field:
            etree.SubElement(self.container(), extras.COMMENT, number=str(number), at=at)
            self.leaf = None

    def printed(self, number):
        """Here a page of the printed book begins."""
        etree.SubElement(self.container(), extras.PRINTED, number=number)
        self.leaf = None

    def label(self, text, item=None):
        """The bullet or number of a list item. It is only marked as such when the paragraph is one of a list."""
        if not extras.lists_wanted() or self.field_skip or self.in_toc_field or item is None and not self.in_list_cell:
            self.text(text)
            return
        if item is not None:
            self.item = item
        etree.SubElement(self.container(), extras.LABEL).text = text
        self.leaf = None

    def begun(self):
        """True if the table cell has any content yet."""
        return len(self.current) > 0 or bool((self.current.text or "").strip() or extras.frame(self.current.get(extras.STYLE)))

    def first_in_cell(self, item):
        self.in_list_cell = item is not None
        for name, value in ((extras.STYLE, self.look), (extras.LIST, item)):
            if value:
                self.current.set(name, str(value))
        return self.current

    def cell_paragraph(self, item=None):
        """A new paragraph in a table cell."""
        if self.link is not None or self.word is not None:
            self.text(" ")
            return None
        self.in_list_cell = item is not None
        mark = etree.SubElement(self.current, extras.PAR)
        mark.text = " "
        for name, value in ((extras.STYLE, self.look), (extras.LIST, item)):
            if value:
                mark.set(name, str(value))
        self.leaf = None
        return mark

    def nested_table(self, table):
        """A table inside a table cell: the same as any table, under names that a writer can pass over."""
        names = {"table": extras.TABLE, "tr": extras.ROW, "td": extras.CELL, "th": extras.CELL}
        first = True
        for el in table.iter():
            if isinstance(el.tag, str) and el.tag.startswith("{%s}" % FB) and local(el.tag) in names:
                if local(el.tag) == "th":
                    el.set("head", "1")
                if local(el.tag) in ("td", "th"):
                    if not first:
                        el.text = " " + (el.text or "")
                    first = False
                el.tag = names[local(el.tag)]
        self.current.append(table)
        self.flush()
        self.leaf = None

    def text(self, text, fmt=frozenset()):
        if not text:
            return
        if self.field_skip or self.in_toc_field:
            return
        fmt = frozenset(fmt)
        if self.readings:
            self.flush()
        parent = self.holder()
        if self.leaf is not None and self.leaf[0] == fmt and self.leaf[2] is parent:
            fb2_cancel.check()
            self.waiting.append(text)
            return
        self.flush()
        if not fmt:
            add_text(parent, text)
            self.leaf = (fmt, parent, parent)
            return
        el = self.marked(parent, fmt)
        el.text = text
        self.leaf = (fmt, el, parent)

    def tab(self, fmt=frozenset()):
        """A jump to the next tab stop; for results that cannot hold one it is a space, and in program code four."""
        if "code" in fmt:
            self.text(" " * 4, fmt)
            return
        if not extras.wanted() or self.heading or self.field_skip or self.in_toc_field or self.word is not None \
                or self.in_formula is not None:
            self.text(" ", fmt)
            return
        etree.SubElement(self.marked(self.container(), fmt), extras.TAB).text = " "
        self.leaf = None

    @staticmethod
    def marked(el, fmt):
        """The innermost of the elements that text in the formats fmt stands in, made in el."""
        for name in ("strong", "emphasis", "strikethrough", "sup", "sub", "code"):
            if name in fmt:
                el = etree.SubElement(el, fb(name))
        for name in fmt:
            if isinstance(name, tuple):  # a look that FB2 has no mark for
                el = etree.SubElement(el, extras.LOOK, style=name[1])
        return el

    def line_break(self):
        if self.cell and extras.wanted() and self.link is None and self.word is None and self.begun():
            self.broken_line()
            return
        if self.cell or self.link is not None or self.word is not None:
            self.text(" ")
            return
        self.line_els.append(etree.Element(fb("p")))
        self.leaf = None

    def broken_line(self):
        """A new line in the same paragraph of a table cell: a paragraph of the same look, without room between the two."""
        place = next((el for el in reversed(self.current) if el.tag == extras.PAR), self.current)
        first, second = extras.cut_lines(place.get(extras.STYLE), 2)
        look, self.look = self.look, second
        self.cell_paragraph(None)
        self.look = look
        if first:
            place.set(extras.STYLE, first)

    def new_page(self, page=True):
        """What comes next stands on a new page, or in a new column of the same page."""
        if self.cell or self.field_skip or self.in_toc_field:
            return
        if self.link is None and self.word is None and has_content(self.current):
            self.line_break()
        if not page or not extras.wanted():
            return
        self.breaks.add(len(self.lines_made) - 1)

    def pages_around(self):
        """Whether a new page begins [before, after] all of the paragraph's text."""
        full = [n for n, el in enumerate(self.line_els) if has_content(el)] if self.breaks else []
        return [bool(full) and min(self.breaks) <= full[0],
                max(self.breaks, default=-1) > (full[-1] if full else -1)]

    def page_marks(self):
        """The items for the new pages before and after the paragraph."""
        return [[("part", extras.NEW_PAGE)] * said for said in self.pages_around()]

    def open_link(self, href):
        if self.field_skip or self.in_toc_field:
            return
        if not href.startswith("#") and not WEB_LINK.match(href.strip()):
            return  # links to files on the computer or network, or to programs, are not carried over
        self.flush()
        self.link_in_word = self.word is not None
        self.link = etree.SubElement(self.word if self.word is not None else self.current, fb("a"), {HREF: href})
        self.leaf = None

    def close_link(self):
        self.flush()
        if self.link is not None and not has_content(self.link):
            parent = self.link.getparent()
            add_text(parent, self.link.tail or "")
            parent.remove(self.link)
        self.link = None
        self.link_in_word = False
        self.leaf = None

    def note(self, number, label=None):
        """A link to the note with this number. label: what is shown for it, if not the number."""
        if self.field_skip or self.in_toc_field:
            return
        self.flush()
        a = etree.SubElement(self.word if self.word is not None else self.current, fb("a"),
                             {HREF: f"#n{number}", "type": "note"})
        label = str(number) if label is None else label
        a.text = f"[{label}]" if label.isdigit() else label
        self.leaf = None

    def image(self, bid):
        if self.field_skip or self.in_toc_field:
            return
        self.images.append(bid)
        put_picture(self.container(), bid)
        self.leaf = None
        self.has_inline_image = True

    # Word fields: { HYPERLINK "url" } becomes a link, { TOC } is left out, others show their result.
    def field_char(self, kind, book):
        if kind == "begin":
            self.field_stack.append(["", "instr", False, False, False])
            self.in_instr = True
        elif kind == "separate" and self.field_stack:
            field = self.field_stack[-1]
            field[1] = "result"
            self.in_instr = False
            instr = field[0].strip()
            field[4] = self.field_ruby(instr)  # then the result says the same again
            self.field_skip += field[4]
            if re.match(r"TOC\b", instr):
                self.in_toc_field = True
                self.toc_seen = True
                field[3] = True
            m = re.match(r'HYPERLINK\s+(?:\\l\s+)?"([^"]+)"', instr)
            if m and self.link is None and not self.in_toc_field:
                self.open_link(field_link(instr, m, book))
                field[2] = True
            elif self.link is None and not self.in_toc_field and extras.reference(instr) in book.references:
                self.open_link("#" + book.fb2_id(extras.reference(instr)))
                field[2] = self.link is not None
            name = extras.numbered(instr)
            if name:  # the number of a figure or table, which lists made by LibreOffice lead to
                book.counted[name] = book.counted.get(name, -1) + 1
                if f"{name}!{book.counted[name]}|sequence" in book.targets:
                    self.anchors.append(book.fb2_id(f"{name}!{book.counted[name]}|sequence"))
        elif kind == "end":
            if self.field_stack:
                field = self.field_stack.pop()
                if field[1] == "instr":
                    self.field_ruby(field[0])
                self.field_skip -= field[4]
                if field[2]:
                    self.close_link()
                if field[3]:
                    self.in_toc_field = False
            else:
                self.in_toc_field = False  # the end of a table of contents that began in an earlier paragraph
            self.in_instr = bool(self.field_stack) and self.field_stack[-1][1] == "instr"

    def field_ruby(self, instruction):
        """Write the word with a reading mark that a field shows; True if it does."""
        found = extras.reading_field(instruction)
        if found:
            self.ruby(found[0], lambda fmt: self.text(found[0], fmt), found[1])
        return found is not None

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

    def lines(self, verse=False):
        """The non-empty lines as <p> elements; ids of bookmarks go on the first one. verse: the spaces that set them in stay."""
        result, empty, new_page = [], 0, False
        for n, el in enumerate(self.line_els):
            new_page = new_page or n in self.breaks
            if has_content(el):
                if new_page and result:
                    el.set(NEW_PAGE, "1")
                    empty = 0
                new_page = False
                result.append(el)
                if empty and self.look and len(result) > 1 and extras.holds("space"):
                    el.set(extras.STYLE, str(empty))  # for the loop below
                empty = 0
            else:
                empty += 1
        for el, look in zip(result, extras.cut_lines(self.look, len(result))):
            if el.get(extras.STYLE):  # lines without text above it
                look = extras.joined(look, f"margin-top:{min(14 * int(el.get(extras.STYLE)), extras.MAX_SPACE)}pt")
            if look:
                el.set(extras.STYLE, look)
        for n, el in enumerate(result):
            if el.text:
                el.text = el.text if verse or fb2_rules.now().all_spaces else el.text.lstrip()
            elif len(el) and el[0].tag == extras.LABEL:
                el[0].text = el[0].text.lstrip()
            if self.item is not None:
                el.set(extras.LIST, str(self.item) if n == 0 else f"more {self.item.level}")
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
            el.attrib.pop(NEW_PAGE, None)
            title.append(el)
        if not len(title):
            etree.SubElement(title, fb("p"))

    def finish_cell(self):
        cell = self.current
        if cell.text and not fb2_rules.now().all_spaces:
            cell.text = cell.text.lstrip()


def put_picture(parent, picture):
    """Put the picture (its id in the book, or an extras.Picture) into parent."""
    el = etree.SubElement(parent, fb("image"), {HREF: "#" + picture})
    for name, value in getattr(picture, "details", {}).items():
        el.set(name, value)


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
    dead = {a: None for a in root.iter(fb("a")) if a.get(HREF, "").startswith("#") and a.get(HREF)[1:] not in ids}
    for parent in {a.getparent(): None for a in dead}:  # one pass over each parent, however many it holds
        fb2_cancel.check()
        last, texts = None, [parent.text or ""]
        for child in list(parent):
            if child in dead:
                texts += [*child.itertext(), child.tail or ""]
                parent.remove(child)
                continue
            set_text_after(parent, last, texts)
            last, texts = child, [child.tail or ""]
        set_text_after(parent, last, texts)


def set_text_after(parent, last, texts):
    """Make texts the text of parent after its child last, or before its children if last is None."""
    if last is None:
        parent.text = "".join(texts) or None
    else:
        last.tail = "".join(texts) or None


def docx_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the Word file src; raises DocxError if it cannot be read. data: a file object with the file, if
    it is inside another one."""
    def read():
        with word_inserted.counted():
            book = Book(src, version, labels, data)
            root = book.build()
        return root.find(fb("body")), root, book

    try:
        body, root, book = extras.readings(read)
    except RecursionError as exc:
        raise DocxError(f"{src} is nested too deeply to convert.") from exc
    if body is not None and extras.only_code(body):  # code that a style names as such
        for part in root.findall(fb("body")):
            etree.strip_tags(part, fb("code"))
    for a in root.iter(fb("a")) if book.same_place else ():
        target = book.same_place.get(a.get(HREF, "")[1:])
        if target:
            a.set(HREF, "#" + target)
    strip_unused_ids(root)
    if book.unknown_signs:
        book.warnings.append(f"{book.unknown_signs} sign(s) from a special symbol font are unknown and are shown as \ufffd.")
    return root, book.warnings + comments_note(book.comments()) + book.extras.skipped_note() + fb2_math.formula_note(book.built_formulas)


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
        if (not len(el) or local(el.tag) in TEXT_HOLDERS or el.tag == extras.HEAD or (el.text or "").strip()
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
