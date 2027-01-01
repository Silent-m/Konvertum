"""The program's own RTF writer for fb2_to_docx: RTF files without LibreOffice.

The book is first laid out as the Word document the program makes, with every setting applied,
and that document is then written out in Rich Text Format. So the RTF file has the same page
size, margins, fonts, font size, headings, page breaks, pictures, tables with joined cells,
footnotes and clickable table of contents as the DOCX file. Word, LibreOffice, WordPad and other
word processors open it.
"""
import copy
import re
import struct

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

import book_extras as extras
import fb2_cancel
import fb2_math
from docx_extras import GAP, MARKERS
from fb2_to_docx import web_address
from zip_limits import PictureCopies

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
FORMULA = "{%s}oMath" % fb2_math.M
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
EMU_PER_TWIP = 635
# Windows language numbers for the language tags the converter uses (fb2_to_docx.LANG_TAGS).
LCIDS = {
    "ru-RU": 1049, "uk-UA": 1058, "be-BY": 1059, "en-US": 1033, "en-GB": 2057, "de-DE": 1031,
    "fr-FR": 1036, "es-ES": 3082, "it-IT": 1040, "pl-PL": 1045, "bg-BG": 1026, "cs-CZ": 1029,
    "kk-KZ": 1087, "pt-PT": 2070, "nl-NL": 1043, "fi-FI": 1035, "sv-SE": 1053, "lv-LV": 1062,
    "lt-LT": 1063, "et-EE": 1061, "he-IL": 1037, "ar-SA": 1025, "fa-IR": 1065, "ur-PK": 1056, "ja-JP": 1041, "zh-CN": 2052,
    "hu-HU": 1038, "da-DK": 1030, "nb-NO": 1044, "nn-NO": 2068, "el-GR": 1032, "ro-RO": 1048, "ko-KR": 1042,
}
BREAKS = {"continuous": r"\sbknone", "oddPage": r"\sbkodd", "evenPage": r"\sbkeven"}  # how a part begins
PAGE_FORMATS = {"lowerRoman": r"\pgnlcrm", "upperRoman": r"\pgnucrm", "lowerLetter": r"\pgnlcltr", "upperLetter": r"\pgnucltr"}
FONT_FAMILIES = {  # RTF font family of well-known fonts; others are \fnil
    "calibri": "swiss", "arial": "swiss", "verdana": "swiss", "segoe ui": "swiss", "tahoma": "swiss",
    "carlito": "swiss", "liberation sans": "swiss", "dejavu sans": "swiss", "noto sans": "swiss",
    "cambria": "roman", "times new roman": "roman", "georgia": "roman", "caladea": "roman",
    "liberation serif": "roman", "dejavu serif": "roman", "noto serif": "roman", "palatino linotype": "roman",
    "courier new": "modern", "consolas": "modern", "liberation mono": "modern", "dejavu sans mono": "modern",
}
ALIGN = {"left": r"\ql", "start": r"\ql", "center": r"\qc", "right": r"\qr", "end": r"\qr",
         "both": r"\qj", "distribute": r"\qd"}
BORDER_KINDS = {"single": r"\brdrs", "double": r"\brdrdb", "dotted": r"\brdrdot", "dashed": r"\brdrdash",
                "thick": r"\brdrth", "threeDEmboss": r"\brdremboss", "threeDEngrave": r"\brdrengrave"}


MARKER_COLORS = {name: color[1:].upper() for color, name in MARKERS.items()}
LEVEL_KINDS = {"decimal": 0, "upperRoman": 1, "lowerRoman": 2, "upperLetter": 3, "lowerLetter": 4, "bullet": 23}


def rtf_char(ch):
    """One character as RTF text."""
    parts = []
    code = ord(ch)
    if ch in "\\{}":
        parts.append("\\" + ch)
    elif ch == "\t":
        parts.append(r"\tab ")
    elif ch == "\n":
        parts.append(r"\line ")
    elif ch == " ":
        parts.append(r"\~")
    elif ch == "­":
        parts.append(r"\-")
    elif ch == "‑":
        parts.append(r"\_")
    elif 32 <= code < 128:
        parts.append(ch)
    elif code < 32:
        pass  # other control characters have no place in text
    elif code < 0x10000:
        parts.append(f"\\u{code if code < 32768 else code - 65536}?")
    else:  # beyond the 16-bit range: a pair of UTF-16 halves, as Word writes it
        code -= 0x10000
        for half in (0xD800 + (code >> 10), 0xDC00 + (code & 0x3FF)):
            parts.append(f"\\u{half - 65536}?")
    return "".join(parts)


class _Chars(dict):
    """RTF text of each character met so far, made once (the 16-bit range only, so it stays small)."""

    def __missing__(self, ch):
        value = rtf_char(ch)
        if ord(ch) < 0x10000:
            self[ch] = value
        return value


CHARS = _Chars()


def text(value):
    """value as RTF text: the special characters escaped, everything beyond ASCII as \\uN."""
    return "".join(map(CHARS.__getitem__, value))


FORMULA_SETTINGS = {"begChr", "chr", "count", "degHide", "endChr", "limLoc", "mcJc", "pos", "sepChr", "subHide", "supHide", "type",
                    "vertJc"}
FORMULA_NUMBERS = {"sty": ("p", "b", "i", "bi"),  # \msty0 to \msty3, \mscr0 to \mscr5
                   "scr": ("roman", "script", "fraktur", "double-struck", "sans-serif", "monospace")}


def formula_words(el, font):
    """The Word formula el as RTF. Its control words are the names of Word's formula elements with an "m" before them."""
    name = fb2_math.local(el)
    if name == "t":
        return text(el.text or "")
    if name == "r":
        words = []
        props = fb2_math.part(el, "rPr")
        for prop in props if props is not None else ():
            kind = fb2_math.local(prop)
            if kind == "nor":
                words.append(r"\mnor")
            elif prop.get("{%s}val" % fb2_math.M) in FORMULA_NUMBERS.get(kind, ()):
                words.append(rf"\m{kind}{FORMULA_NUMBERS[kind].index(prop.get('{%s}val' % fb2_math.M))}")
        return rf"{{\mr{''.join(words)}\f{font} " + "".join(formula_words(t, font) for t in el if fb2_math.local(t) == "t") + "}"
    if name in FORMULA_SETTINGS:
        return rf"{{\m{name} {text(el.get('{%s}val' % fb2_math.M, '1'))}}}"
    if name == "rPr" or not el.tag.startswith("{%s}" % fb2_math.M) or name != "oMath" and not len(el) and name.endswith("Pr"):
        return ""
    return rf"{{\m{name}" + "".join(formula_words(child, font) for child in el) + "}"


def on(el):
    """True if a Word on/off property (<w:b/>, <w:b w:val="0"/>, ...) is on."""
    return el.get(W + "val", "true") not in ("0", "false", "off")


def png_size(data):
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        return struct.unpack(">II", data[16:24])
    return None


def jpeg_size(data):
    i = 2
    while i + 9 < len(data):
        if data[i] != 0xFF:
            i += 1
            continue
        marker = data[i + 1]
        if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7 or marker == 0xFF:
            i += 1 if marker == 0xFF else 2
            continue
        length = struct.unpack(">H", data[i + 2:i + 4])[0]
        if 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
            height, width = struct.unpack(">HH", data[i + 5:i + 9])
            return width, height
        i += 2 + length
    return None


TAB_KINDS = {"left": "", "center": r"\tqc", "right": r"\tqr", "decimal": r"\tqdec"}
TAB_LEADERS = {"dot": r"\tldot", "hyphen": r"\tlhyph", "underscore": r"\tlul"}
UNDERLINES = {"double": r"\uldb", "dotted": r"\uld", "dash": r"\uldash", "wave": r"\ulwave"}


def attribute(el, name, default=None):
    """The attribute name of the element el, which may be None."""
    return el.get(W + name, default) if el is not None else default


class RtfWriter:
    def __init__(self, doc):
        self.doc = doc
        self.part = doc.part
        self.fonts = {}  # font name -> number
        self.colors = {}  # "RRGGBB" -> number (from 1; 0 is the automatic colour)
        self.style_numbers = {}  # style id -> RTF style number
        self.bookmarks = {}  # bookmark id -> name
        self.notes = {}  # ("footnote" or "endnote", id) -> (the note, the part that holds it)
        self.end_places = False
        self.end_form = None  # how endnotes are numbered, one of extras.NUMBERS
        self.props_cache = {}
        self.copies = PictureCopies("RTF")
        self.shapes = 0  # pictures beside the text
        self.theme_fonts = self.read_theme()
        self.font(self.theme_fonts["minor"])  # font 0, the default
        styles_el = doc.styles.element
        self.style_els = {s.get(W + "styleId"): s for s in styles_el.iter(W + "style")}
        defaults = styles_el.find(W + "docDefaults")
        self.default_ppr = defaults.find(f"{W}pPrDefault/{W}pPr") if defaults is not None else None
        self.default_rpr = defaults.find(f"{W}rPrDefault/{W}rPr") if defaults is not None else None
        self.default_para = next((s.get(W + "styleId") for s in self.style_els.values()
                                  if s.get(W + "type") == "paragraph" and on_default(s)), "Normal")
        self.style_numbers[self.default_para] = 0
        self.found_sections = None
        self.sect = next(iter(self.sections()), None)  # the part of the document that is being written
        self.links_part = self.part  # the part whose links are being read: the body or the notes
        for kind, relation in (("footnote", RT.FOOTNOTES), ("endnote", RT.ENDNOTES)):
            part = next((p for r, p in self.part.related_parts.items() if self.part.rels[r].reltype == relation), None)
            if part is None:
                continue
            root = getattr(part, "element", None)
            if root is None:
                root = etree.fromstring(part.blob)
            self.notes.update({(kind, note.get(W + "id")): (note, part) for note in root.iter(W + kind)})
            if kind == "endnote":
                form = doc.settings.element.find(f"{W}endnotePr/{W}numFmt")
                self.end_places = doc.settings.element.find(f"{W}endnotePr/{W}pos") is not None  # each part has its own at its end
                self.end_form = form.get(W + "val") if form is not None else extras.USUAL_END
        self.items = getattr(doc, "list_items", {})  # the paragraphs of lists -> their places (extras.Item)
        self.list_numbers = {}  # Word's number of a list that is used -> its number in the RTF file
        self.comments = self.read_comments()
        self.begun = set()  # the comments already written
        self.depth = 0  # of the table being written, inside other tables
        self.lang = None
        if self.default_rpr is not None:
            lang = self.default_rpr.find(W + "lang")
            if lang is not None:
                self.lang = LCIDS.get(lang.get(W + "val"))

    # ---------- what goes beyond FB2 (see book_extras) ----------
    def read_comments(self):
        """{number: (author, initials, date, [lines])} of the comments in the margin."""
        part = next((p for r, p in self.part.related_parts.items() if self.part.rels[r].reltype == RT.COMMENTS), None)
        found = {}
        for note in part.element if part is not None else ():
            found[note.get(W + "id")] = (
                note.get(W + "author", ""), note.get(W + "initials", ""), note.get(W + "date", ""),
                ["".join(t.text or "" for t in p.iter(W + "t")) for p in note.iter(W + "p")])
        return found

    def sections(self):
        """The properties (<w:sectPr>) of the parts of the document that have headers and footers of their own. The document
        is finished when it is read here, so they are looked for once."""
        if self.found_sections is None:
            body = self.doc.element.body
            self.found_sections = [*body.iterfind(f"{W}p/{W}pPr/{W}sectPr"), *body.iterfind(W + "sectPr")]
        return self.found_sections

    def heads(self, sect):
        """[(kind, page, its part of the file)] of the headers and footers of a part; page is "default", "first" or "even"."""
        found = []
        for ref in sect:
            kind = ref.tag[len(W):].removesuffix("Reference")
            if kind in ("header", "footer") and ref.get(R + "id") in self.part.rels:
                found.append((kind, ref.get(W + "type", "default"), self.part.related_parts[ref.get(R + "id")]))
        return found

    def background(self, props):
        """The colour "RRGGBB" behind text or in a table cell, from <w:highlight> or <w:shd>; None if there is none."""
        if "highlight" in props:
            return MARKER_COLORS.get(props["highlight"].get(W + "val"))
        shade = props.get("shd")
        fill = shade.get(W + "fill", "") if shade is not None else ""
        return fill if re.fullmatch("[0-9A-Fa-f]{6}", fill) else None

    def cell_color(self, tcpr):
        return self.background({"shd": tcpr.find(W + "shd")}) if tcpr is not None else None

    @staticmethod
    def description(drawing):
        """What the picture shows, in words, if the document says it."""
        props = drawing.find(f".//{WP}docPr")
        return props.get("descr", "") if props is not None else ""

    def list_mark(self, p):
        """The place of the paragraph p in a list, with the bullet or number for programs that know no lists."""
        item = self.items.get(p)
        if item is None or item.kind == "more":
            return ""
        number = p.find(f"{W}pPr/{W}numPr/{W}numId").get(W + "val")
        ls = self.list_numbers.setdefault(number, len(self.list_numbers) + 1)
        return rf"{{\listtext\pard\plain {text(extras.label_text(item))}\tab}}\ls{ls}\ilvl{item.level} "

    def list_tables(self):
        """The tables of the lists used, for the head of the file."""
        if not self.list_numbers:
            return ""
        numbering = self.part.numbering_part.element
        abstracts = {el.get(W + "abstractNumId"): el for el in numbering if el.tag == W + "abstractNum"}
        nums = {el.get(W + "numId"): el for el in numbering if el.tag == W + "num"}
        lists, overrides, done = [], [], set()
        for number, ls in self.list_numbers.items():
            abstract = nums[number].find(W + "abstractNumId").get(W + "val")
            ident = 1000 + int(abstract)
            if abstract not in done:
                done.add(abstract)
                levels = []
                for lvl in abstracts[abstract].iter(W + "lvl"):
                    level = int(lvl.get(W + "ilvl"))
                    kind, sign = lvl.find(W + "numFmt").get(W + "val"), lvl.find(W + "lvlText").get(W + "val")
                    if kind == "bullet":
                        shown = r"{\leveltext\'01" + text(sign) + r";}{\levelnumbers;}"
                    else:
                        sign = sign[2:]
                        shown = rf"{{\leveltext\'{1 + len(sign):02x}\'{level:02x}{sign};}}{{\levelnumbers\'01;}}"
                    levels.append(rf"{{\listlevel\levelnfc{LEVEL_KINDS[kind]}\leveljc0\levelfollow0\levelstartat1{shown}"
                                  rf"\fi-360\li{360 * (level + 1)}}}")
                lists.append(rf"{{\list\listtemplateid{ident}\listhybrid{''.join(levels)}\listid{ident}}}" + "\n")
            starts = [(int(el.get(W + "ilvl")), el[0].get(W + "val")) for el in nums[number].iter(W + "lvlOverride")]
            # Word wants an entry for every level or for none.
            known = dict(starts)
            levels = "".join(rf"{{\lfolevel\listoverridestartat\levelstartat{known[n]}}}" if n in known else r"{\lfolevel}"
                             for n in range(9)) if known else ""
            overrides.append(rf"{{\listoverride\listid{ident}\listoverridecount{9 if known else 0}{levels}\ls{ls}}}")
        return r"{\*\listtable" + "".join(lists) + r"}{\*\listoverridetable" + "".join(overrides) + "}\n"

    def comment(self, number):
        author, initials, date, lines = self.comments.get(number, ("", "", "", [""]))
        when = ""
        m = re.match(r"(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)", date)
        if m:  # the date in the bits of one number, as Word writes it
            year, month, day, hour, minute = map(int, m.groups())
            if year >= 1900:
                when = rf"{{\*\atndate {minute | hour << 6 | day << 11 | month << 16 | (year - 1900) << 20}}}"
        body = r"\par ".join(text(line) for line in lines)
        return (rf"{{\*\atnid {text(initials)}}}{{\*\atnauthor {text(author)}}}\chatn "
                rf"{{\*\annotation{{\*\atnref {number}}}{when}\pard\plain {body}}}")

    def heads_rtf(self, sect):
        out = []
        settings = self.doc.settings.element.find(W + "evenAndOddHeaders")
        both = settings is not None and on(settings)
        if both:
            out.append(r"\facingp")
        if sect.find(W + "titlePg") is not None and on(sect.find(W + "titlePg")):
            out.append(r"\titlepg")
        numbers = sect.find(W + "pgNumType")
        if numbers is not None:
            out.append(PAGE_FORMATS.get(numbers.get(W + "fmt"), ""))
            if numbers.get(W + "start"):
                out.append(rf"\pgnrestart\pgnstarts{int(numbers.get(W + 'start'))}")
        for kind, page, part in self.heads(sect):
            letter = {"first": "f", "even": "l"}.get(page, "r" if both else "")
            lines = []
            self.links_part, self.sect = part, sect
            for el in part.element:
                if el.tag == W + "p":
                    self.paragraph(el, lines)
                elif el.tag == W + "tbl":
                    self.table(el, lines)
            self.links_part = self.part
            out.append("{" + rf"\{kind}{letter} " + "".join(lines) + "}")
        return "".join(out)

    # ---------- fonts, colours and styles ----------
    def read_theme(self):
        fonts = {"major": "Cambria", "minor": "Calibri"}
        try:
            theme = self.part.part_related_by(RT.THEME)
        except KeyError:
            return fonts
        try:
            root = etree.fromstring(theme.blob)
        except etree.XMLSyntaxError:
            return fonts
        for kind in ("major", "minor"):
            latin = root.find(f".//{A}{kind}Font/{A}latin")
            if latin is not None and latin.get("typeface"):
                fonts[kind] = latin.get("typeface")
        return fonts

    def font(self, name):
        if name not in self.fonts:
            self.fonts[name] = len(self.fonts)
        return self.fonts[name]

    def color(self, value):
        value = value.upper()
        if value not in self.colors:
            self.colors[value] = len(self.colors) + 1
        return self.colors[value]

    def style_chain(self, style_id, kind):
        """The <w:style> elements from the most basic to style_id itself."""
        chain, seen = [], set()
        while style_id and style_id not in seen and style_id in self.style_els:
            seen.add(style_id)
            el = self.style_els[style_id]
            if el.get(W + "type") != kind:
                break
            chain.insert(0, el)
            based = el.find(W + "basedOn")
            style_id = based.get(W + "val") if based is not None else None
        return chain

    def merged(self, parts, tag):
        """The properties under tag (pPr or rPr) of all parts, later ones winning: {name: element}."""
        props = {}
        for part in parts:
            if part is None:
                continue
            pr = part if part.tag == W + tag else part.find(W + tag)
            if pr is None:
                continue
            for child in pr:
                name = child.tag[len(W):] if child.tag.startswith(W) else None
                if name in (None, "rPr", "pPrChange", "rPrChange", "sectPr"):
                    continue
                if name in ("spacing", "ind") and name in props:  # attributes add up
                    joined = copy.deepcopy(props[name])
                    for key, value in child.attrib.items():
                        joined.set(key, value)
                    props[name] = joined
                else:
                    props[name] = child
        return props

    def para_props(self, style_id, table_styles=()):
        """(paragraph properties, character properties) of a paragraph style, with the defaults and,
        in a table, the table style's look for text."""
        key = (style_id, tuple(t.get(W + "styleId") for t in table_styles))
        if key not in self.props_cache:
            chain = list(table_styles) + self.style_chain(style_id or self.default_para, "paragraph")
            self.props_cache[key] = (self.merged([self.default_ppr] + chain, "pPr"),
                                     self.merged([self.default_rpr] + chain, "rPr"))
        pprops, rprops = self.props_cache[key]
        return dict(pprops), dict(rprops)  # copies, as callers add to them

    def ppr_rtf(self, props):
        out = []
        jc = props.get("jc")
        rtl = "bidi" in props and on(props["bidi"])
        if rtl:  # where RTF names a side it is that of the page, where Word does so it is that of the text
            side = jc.get(W + "val") if jc is not None else "left"
            out.append(r"\rtlpar" + ALIGN.get({"left": "right", "start": "right", "right": "left", "end": "left"}.get(
                side, side), ""))
        elif jc is not None:
            out.append(ALIGN.get(jc.get(W + "val"), ""))
        spacing = props.get("spacing")
        if spacing is not None:
            before, after = spacing.get(W + "before"), spacing.get(W + "after")
            if before:
                out.append(rf"\sb{int(before)}")
            if after:
                out.append(rf"\sa{int(after)}")
            line, rule = spacing.get(W + "line"), spacing.get(W + "lineRule", "auto")
            if line:
                if rule == "exact":
                    out.append(rf"\sl-{int(line)}\slmult0")
                elif rule == "atLeast":
                    out.append(rf"\sl{int(line)}\slmult0")
                else:
                    out.append(rf"\sl{int(line)}\slmult1")
        ind = props.get("ind")
        if ind is not None:
            left = ind.get(W + "left") or ind.get(W + "start")
            right = ind.get(W + "right") or ind.get(W + "end")
            if rtl:
                out.append(rf"\lin{int(left or 0)}\rin{int(right or 0)}")
                left, right = right, left
            if left:
                out.append(rf"\li{int(left)}")
            if right:
                out.append(rf"\ri{int(right)}")
            if ind.get(W + "firstLine"):
                out.append(rf"\fi{int(ind.get(W + 'firstLine'))}")
            elif ind.get(W + "hanging"):
                out.append(rf"\fi-{int(ind.get(W + 'hanging'))}")
        for name, word in (("keepNext", r"\keepn"), ("keepLines", r"\keep"), ("pageBreakBefore", r"\pagebb"),
                           ("widowControl", r"\widctlpar"), ("contextualSpacing", r"\contextualspace")):
            if name in props and on(props[name]):
                out.append(word)
        for tab in props.get("tabs", ()):
            if tab.get(W + "val") in TAB_KINDS and tab.get(W + "pos"):
                out.append(TAB_KINDS[tab.get(W + "val")] + TAB_LEADERS.get(tab.get(W + "leader"), "")
                           + rf"\tx{int(tab.get(W + 'pos'))}")
        outline = props.get("outlineLvl")
        if outline is not None and outline.get(W + "val", "9") not in ("9",):
            out.append(rf"\outlinelevel{int(outline.get(W + 'val'))}")
        ground = props.get("shd")
        if ground is not None and re.fullmatch("[0-9A-Fa-f]{6}", ground.get(W + "fill") or ""):
            out.append(rf"\shading0\cbpat{self.color(ground.get(W + 'fill'))}")
        bdr = props.get("pBdr")
        if bdr is not None:
            for side, word in (("top", "t"), ("left", "l"), ("bottom", "b"), ("right", "r")):
                b = bdr.find(W + side)
                if b is not None and b.get(W + "val") not in (None, "nil", "none"):
                    out.append(rf"\brdr{word}" + self.border(b))
        return "".join(out)

    def border(self, b):
        kind = BORDER_KINDS.get(b.get(W + "val"), r"\brdrs")
        width = max(2, int(int(b.get(W + "sz", "4")) * 2.5))
        out = rf"{kind}\brdrw{width}"
        if b.get(W + "space"):
            out += rf"\brsp{int(b.get(W + 'space')) * 20}"
        color = b.get(W + "color")
        if color and color != "auto":
            out += rf"\brdrcf{self.color(color)}"
        return out

    def font_of(self, fonts):
        for theme in ("asciiTheme", "hAnsiTheme"):
            value = fonts.get(W + theme)
            if value:
                return self.theme_fonts["major" if value.startswith("major") else "minor"]
        return fonts.get(W + "ascii") or fonts.get(W + "hAnsi")

    def rpr_rtf(self, props):
        out = []
        fonts = props.get("rFonts")
        name = self.font_of(fonts) if fonts is not None else None
        out.append(rf"\f{self.font(name or self.theme_fonts['minor'])}")
        size = props.get("sz")
        out.append(rf"\fs{int(size.get(W + 'val')) if size is not None else 20}")
        for tag, word in (("b", r"\b"), ("i", r"\i"), ("strike", r"\strike"), ("dstrike", r"\striked1"),
                          ("caps", r"\caps"), ("smallCaps", r"\scaps"), ("vanish", r"\v")):
            if tag in props and on(props[tag]):
                out.append(word)
        u = props.get("u")
        if u is not None and u.get(W + "val", "single") != "none":
            out.append(UNDERLINES.get(u.get(W + "val"), r"\ul"))
        va = props.get("vertAlign")
        if va is not None:
            out.append({"superscript": r"\super", "subscript": r"\sub"}.get(va.get(W + "val"), ""))
        color = props.get("color")
        if color is not None and color.get(W + "val") not in (None, "auto"):
            out.append(rf"\cf{self.color(color.get(W + 'val'))}")
        back = self.background(props)
        if back:
            number = self.color(back)
            out.append(rf"\highlight{number}" if "highlight" in props else rf"\chshdng0\chcbpat{number}")
        spacing = props.get("spacing")
        if spacing is not None and spacing.get(W + "val"):
            out.append(rf"\expndtw{int(spacing.get(W + 'val'))}")
        kern = props.get("kern")
        if kern is not None and kern.get(W + "val"):
            out.append(rf"\kerning{int(kern.get(W + 'val'))}")
        lang = props.get("lang")
        lcid = LCIDS.get(lang.get(W + "val")) if lang is not None else None
        if lcid:
            out.append(rf"\lang{lcid}")
        if "rtl" in props and on(props["rtl"]):  # the look for letters from right to left has words of its own
            twins = [rf"\a{part[1:]}" for part in out if re.fullmatch(r"\\(f|fs|b|i)\d*", part)]
            return r"\ltrch\fcs0 " + "".join(out) + r"\rtlch\fcs1 " + "".join(twins)
        return "".join(out)

    def style_number(self, style_id):
        if style_id not in self.style_numbers:
            self.style_numbers[style_id] = max(self.style_numbers.values()) + 1
        return self.style_numbers[style_id]

    def stylesheet(self):
        entries = []
        for style_id, number in sorted(self.style_numbers.items(), key=lambda item: item[1]):
            el = self.style_els.get(style_id)
            if el is None:
                continue
            name_el = el.find(W + "name")
            name = name_el.get(W + "val") if name_el is not None else style_id
            if el.get(W + "type") == "character":
                props = self.merged([self.default_rpr] + self.style_chain(style_id, "character"), "rPr")
                entries.append(rf"{{\*\cs{number}\additive {self.rpr_rtf(props)} {text(name)};}}")
                continue
            ppr, rpr = self.para_props(style_id)
            head = rf"{{\s{number}" if number else "{"
            based = el.find(W + "basedOn")
            extra = ""
            if based is not None and based.get(W + "val") in self.style_numbers:
                extra += rf"\sbasedon{self.style_numbers[based.get(W + 'val')]}"
            nxt = el.find(W + "next")
            if nxt is not None and nxt.get(W + "val") in self.style_numbers:
                extra += rf"\snext{self.style_numbers[nxt.get(W + 'val')]}"
            entries.append(rf"{head}{self.ppr_rtf(ppr)}{self.rpr_rtf(rpr)}{extra} {text(name)};}}")
        return r"{\stylesheet" + "".join(entries) + "}"

    # ---------- content ----------
    def paragraph(self, p, out, end=r"\par", in_table=False, table_styles=(), new_page=False):
        ppr = p.find(W + "pPr")
        style_el = ppr.find(W + "pStyle") if ppr is not None else None
        style_id = style_el.get(W + "val") if style_el is not None else self.default_para
        if style_id not in self.style_els:
            style_id = self.default_para
        pprops, rprops = self.para_props(style_id, table_styles)
        if ppr is not None:
            pprops.update(self.merged([ppr], "pPr"))
            if ppr.find(W + "rPr") is not None:  # the paragraph mark's own look, as for an empty line
                rprops = dict(rprops, **self.merged([ppr.find(W + "rPr")], "rPr"))
        if "jc" not in pprops and [child.tag for child in p if child.tag != W + "pPr"] == [FORMULA + "Para"]:
            pprops["jc"] = etree.Element(W + "jc", {W + "val": "center"})  # as Word shows a formula on a line of its own
        number = self.style_number(style_id)
        nested = (rf"\itap{self.depth}" if self.depth > 1 else "") if in_table else ""
        out.append(r"\pard\plain" + (rf"\s{number}" if number else "") + (r"\intbl" if in_table else "") + nested
                   + self.ppr_rtf(pprops) + (r"\pagebb" if new_page else "") + self.rpr_rtf(rprops) + " "
                   + self.list_mark(p))
        self.inline(p, out, rprops)
        out.append(end + "\n")

    def inline(self, el, out, base):
        for child in el:
            tag = child.tag
            if tag == W + "r":
                self.run(child, out, base)
            elif tag == W + "hyperlink":
                anchor, rid = child.get(W + "anchor"), child.get(R + "id")
                target = None
                if anchor:
                    target = r"\\l " + '"' + text(anchor) + '"'
                elif self.web_target(rid):
                    target = '"' + text(self.web_target(rid)) + '"'
                if target is None:
                    self.inline(child, out, base)
                    continue
                out.append(r"{\field{\*\fldinst HYPERLINK " + target + r"}{\fldrslt ")
                self.inline(child, out, base)
                out.append("}}")
            elif tag == W + "bookmarkStart":
                name = child.get(W + "name", "")
                self.bookmarks[child.get(W + "id")] = name
                if name and not name.startswith("_GoBack"):
                    out.append(r"{\*\bkmkstart " + text(name) + "}")
            elif tag == W + "bookmarkEnd":
                name = self.bookmarks.get(child.get(W + "id"))
                if name and not name.startswith("_GoBack"):
                    out.append(r"{\*\bkmkend " + text(name) + "}")
            elif tag in (W + "commentRangeStart", W + "commentRangeEnd"):
                word = "atrfstart" if tag.endswith("Start") else "atrfend"
                out.append(rf"{{\*\{word} {child.get(W + 'id')}}}")
            elif tag in (FORMULA, FORMULA + "Para"):
                out.append(self.formula(child))
            elif tag in (W + "smartTag", W + "ins", W + "fldSimple", W + "customXml"):
                if tag == W + "fldSimple" and child.get(W + "instr"):
                    out.append(r"{\field{\*\fldinst " + text(child.get(W + "instr")) + r"}{\fldrslt ")
                    self.inline(child, out, base)
                    out.append("}}")
                else:
                    self.inline(child, out, base)

    def formula(self, el):
        """A formula; programs that do not know formulas show the line of text that follows it."""
        line = "".join(rf"{{\{'super' if level == 'sup' else level} {text(piece)}}}" if level else text(piece)
                       for piece, level in fb2_math.formula(el))
        return (r"{\mmath{\*" + formula_words(el, self.font("Cambria Math"))[1:] + r"{\mmathPict " + line + "}}")

    def run(self, r, out, base):
        rpr = r.find(W + "rPr")
        props = dict(base)
        if rpr is not None:
            rstyle = rpr.find(W + "rStyle")
            if rstyle is not None and rstyle.get(W + "val") in self.style_els:
                chain = self.style_chain(rstyle.get(W + "val"), "character")
                props.update(self.merged(chain, "rPr"))
            props.update(self.merged([rpr], "rPr"))
        look = self.rpr_rtf(props) + "".join(rf"\{tag}0" for tag in ("b", "i") if tag in base and on(base[tag]) and not on(props[tag]))
        if rpr is not None and rpr.find(W + "rStyle") is not None:
            sid = rpr.find(W + "rStyle").get(W + "val")
            if sid in self.style_els:
                look = rf"\cs{self.style_number(sid)}" + look
        parts = []
        for child in r:
            tag = child.tag
            if tag == W + "t":
                parts.append(text(child.text or ""))
            elif tag == W + "tab":
                parts.append(r"\tab ")
            elif tag == W + "br":
                kind = child.get(W + "type")
                parts.append(r"\page " if kind == "page" else r"\column " if kind == "column" else r"\line ")
            elif tag == W + "noBreakHyphen":
                parts.append(r"\_")
            elif tag == W + "softHyphen":
                parts.append(r"\-")
            elif tag in (W + "footnoteRef", W + "endnoteRef"):
                parts.append(r"\chftn ")
            elif tag in (W + "footnoteReference", W + "endnoteReference"):  # the number, then the note in its own group
                own = child.get(W + "customMarkFollows") == "1"  # or the mark typed by hand
                mark = "".join(text(t.text or "") for t in child.itersiblings(W + "t")) if own else r"\chftn"
                note = self.note(tag[len(W):-len("Reference")], child.get(W + "id"))
                out.append("{" + look + " " + "".join(parts) + mark + (note + "}" if own else "}" + note))
                parts = []
                if own:
                    break
            elif tag == W + "commentReference":
                out.append(self.comment(child.get(W + "id")))
            elif tag == W + "drawing":
                lower = self.reach(child)
                parts.append(f"{{{'\\dn' if lower > 0 else '\\up'}{abs(lower)} {self.picture(child)}}}" if lower else self.picture(child))
            elif tag == W + "fldChar":
                kind = child.get(W + "fldCharType")
                parts.append({"begin": r"{\field{\*\fldinst ", "separate": r"}{\fldrslt ", "end": "}}"}[kind]
                             if kind in ("begin", "separate", "end") else "")
            elif tag == W + "instrText":
                parts.append(text(child.text or ""))
        if parts:
            fields = [p for p in parts if p.startswith((r"{\field", r"}{\fldrslt", "}}"))]
            if fields and len(fields) == len(parts):
                out.append("".join(parts))  # field marks stay outside the run's own group
            else:
                out.append("{" + look + " " + "".join(parts) + "}")

    def web_target(self, rid):
        """The address of a web link (external relationship rid), if it is a safe kind of link."""
        rels = self.links_part.rels if self.links_part is not None else {}
        if not rid or rid not in rels or not rels[rid].is_external:
            return None
        return web_address(rels[rid].target_ref)

    def note(self, kind, number):
        note, part = self.notes.get((kind, number), (None, None))
        out = [r"{\footnote" + (r"\ftnalt" if kind == "endnote" else "")]
        if note is not None:
            paras = [p for p in note if p.tag in (W + "p", W + "tbl")]
            saved, self.links_part = self.links_part, part
            try:
                for i, p in enumerate(paras):
                    if p.tag == W + "tbl":
                        self.table(p, out)
                        continue
                    self.paragraph(p, out, end="" if i == len(paras) - 1 else r"\par")
            finally:
                self.links_part = saved
        out.append("}")
        return "".join(out)

    def picture(self, drawing):
        blip = drawing.find(f".//{A}blip")
        extent = drawing.find(f".//{WP}extent")
        if blip is None or extent is None:
            return ""
        rid = blip.get(R + "embed")
        try:
            part = self.links_part.related_parts[rid]
        except KeyError:
            return ""
        data = part.blob
        self.copies.add(str(part.partname), len(data))
        size = png_size(data)
        kind = r"\pngblip"
        if size is None and data[:2] == b"\xff\xd8":
            kind, size = r"\jpegblip", jpeg_size(data)
        if size is None:  # GIF, BMP, TIFF: kept as PNG or JPEG
            from fb2_to_docx import to_png_or_jpeg
            data, _ = to_png_or_jpeg(data)
            if data is None:
                return ""
            size = png_size(data)
            if size is None:
                kind, size = r"\jpegblip", jpeg_size(data)
        width = max(1, int(extent.get("cx", "0")) // EMU_PER_TWIP)
        height = max(1, int(extent.get("cy", "0")) // EMU_PER_TWIP)
        hexdata = data.hex()
        lines = "\n".join(hexdata[i:i + 128] for i in range(0, len(hexdata), 128))
        alt = text(self.description(drawing))
        shown = rf"{{\*\picprop{{\sp{{\sn wzDescription}}{{\sv {alt}}}}}}}" if alt else ""
        pict = (rf"{{\pict{shown}{kind}\picw{size[0]}\pich{size[1]}\picwgoal{width}\pichgoal{height}"
                f"\n{lines}\n}}")
        side, free = self.side_of(drawing), self.free_place(drawing)
        if side is None and free is None:
            return pict
        self.shapes += 1
        if free is not None:
            x, y, on_page, wrap = free
            left, top, align = int(x or 0) // EMU_PER_TWIP, y // EMU_PER_TWIP, 2 if x is None else 0
            if x is None:
                left = (self.text_width() - width) // 2
            properties = "".join(rf"{{\sp{{\sn {name}}}{{\sv {value}}}}}" for name, value in (
                ("shapeType", 75), ("fFlipH", 0), ("fFlipV", 0), ("pib", pict), ("fLine", 0), ("posh", align), ("posrelh", 0),
                ("posrelv", 1 if on_page else 2), ("fBehindDocument", int(not wrap)), ("fLayoutInCell", 1)))
            around = {"square": r"\shpwr2\shpwrk0", "line": r"\shpwr1"}.get(wrap, r"\shpwr3")
            return (rf"{{\shp{{\*\shpinst\shpleft{left}\shptop{top}\shpright{left + width}\shpbottom{top + height}\shpfhdr1"
                    rf"\shpbxmargin\shpbxignore\shpby{'page' if on_page else 'para'}\shpbyignore{around}\shpfblwtxt{int(not wrap)}"
                    rf"\shpz{self.shapes}\shplid{1025 + self.shapes}{properties}}}}}")
        room = self.text_width()
        left = 0 if side == "left" else max(0, room - width)
        top = self.top_of(drawing) // EMU_PER_TWIP
        gap = GAP  # in EMU, as the properties of a drawing have it
        properties = "".join(rf"{{\sp{{\sn {name}}}{{\sv {value}}}}}" for name, value in (
            ("shapeType", 75), ("fFlipH", 0), ("fFlipV", 0), ("pib", pict), ("fLine", 0), ("dxWrapDistLeft", gap),
            ("dxWrapDistRight", gap), ("dyWrapDistTop", 0), ("dyWrapDistBottom", 0), ("posh", 1 if side == "left" else 3),
            ("posrelh", 2), ("fAllowOverlap", 0), ("fBehindDocument", 0), ("fLayoutInCell", 1)))
        return (rf"{{\shp{{\*\shpinst\shpleft{left}\shptop{top}\shpright{left + width}\shpbottom{top + height}\shpfhdr0"
                rf"\shpbxcolumn\shpbxignore\shpbypara\shpbyignore\shpwr2\shpwrk0\shpfblwtxt0\shpz{self.shapes}"
                rf"\shplid{1025 + self.shapes}{properties}}}}}")

    @staticmethod
    def side_of(drawing):
        """"left" or "right" for a picture that stands beside the text (see docx_extras.stand_beside), else None."""
        if drawing.find(f"{WP}anchor/{WP}positionH[@relativeFrom='margin']") is not None:
            return None
        place = drawing.find(f"{WP}anchor/{WP}positionH/{WP}align")
        return place.text if place is not None and place.text in ("left", "right") else None

    @staticmethod
    def free_place(drawing):
        """For a picture that stands freely in a header or footer (see docx_extras.free_anchor): how far it is from the left
        edge of the text in EMU, None if in its middle, how far below its paragraph or the upper edge of the page, True for
        the page, and how words stand beside it, as extras.Logo has it. Otherwise None."""
        across = drawing.find(f"{WP}anchor/{WP}positionH[@relativeFrom='margin']")
        if across is None:
            return None
        x, down = across.find(WP + "posOffset"), drawing.find(f"{WP}anchor/{WP}positionV")
        wrap = next((shown for name, shown in (("wrapSquare", "square"), ("wrapTopAndBottom", "line"))
                     if drawing.find(f"{WP}anchor/{WP}{name}") is not None), "")
        return (int(x.text) if x is not None else None, int(down.find(WP + "posOffset").text),
                down.get("relativeFrom") == "page", wrap)

    @staticmethod
    def top_of(drawing):
        """How far below the beginning of its paragraph a picture beside the text stands, in EMU."""
        place = drawing.find(f"{WP}anchor/{WP}positionV/{WP}posOffset")
        return int(place.text) if place is not None else 0

    @staticmethod
    def reach(drawing):
        """How far a picture in the line reaches below it, in half points."""
        moved = drawing.getparent().find(f"{W}rPr/{W}position")
        return -int(moved.get(W + "val")) if moved is not None else 0

    def text_width(self):
        """The width of the text on the page, in twips."""
        sect = self.sect
        size, margins = sect.find(W + "pgSz"), sect.find(W + "pgMar")
        return int(size.get(W + "w")) - int(margins.get(W + "left")) - int(margins.get(W + "right"))

    def table(self, tbl, out):
        self.depth += 1
        try:
            self.table_of(tbl, out)
        finally:
            self.depth -= 1

    def table_of(self, tbl, out):
        tpr = tbl.find(W + "tblPr")
        style_id = None
        if tpr is not None and tpr.find(W + "tblStyle") is not None:
            style_id = tpr.find(W + "tblStyle").get(W + "val")
        chain = self.style_chain(style_id, "table") if style_id else []
        borders, margin = {}, 108
        for el in chain + ([tpr] if tpr is not None else []):
            source = el if el.tag == W + "tblPr" else el.find(W + "tblPr")
            if source is None:
                continue
            found = source.find(W + "tblBorders")
            if found is not None:
                for b in found:
                    borders[b.tag[len(W):]] = b
            left = source.find(f"{W}tblCellMar/{W}left")
            if left is None:
                left = source.find(f"{W}tblCellMar/{W}start")
            if left is not None and left.get(W + "w"):
                margin = int(left.get(W + "w"))
        grid = [int(g.get(W + "w", "0")) for g in tbl.iterfind(f"{W}tblGrid/{W}gridCol")]
        if not grid or not all(grid):
            width = 9000
            columns = max(1, len(grid))
            grid = [width // columns] * columns
        rows = [tr for tr in tbl if tr.tag == W + "tr"]
        rtl = tpr is not None and tpr.find(W + "bidiVisual") is not None
        begin = int(attribute(tpr.find(W + "tblInd") if tpr is not None else None, "w") or 0) - margin
        place = {"center": r"\trqc", "right": r"\trqr"}.get(
            attribute(tpr.find(W + "jc") if tpr is not None else None, "val"), "")
        for n, tr in enumerate(rows):
            height = attribute(tr.find(f"{W}trPr/{W}trHeight"), "val")
            shape = (rf"\trrh{int(height)}" if height else "") + place
            defs, cells = [r"\trowd" + (r"\rtlrow" if rtl else "") + rf"\trgaph{margin}\trleft{begin}" + shape], []
            col, edge = 0, begin
            for tc in (c for c in tr if c.tag == W + "tc"):
                tcpr = tc.find(W + "tcPr")
                span, vmerge = 1, None
                if tcpr is not None:
                    gs = tcpr.find(W + "gridSpan")
                    if gs is not None:
                        span = max(1, int(gs.get(W + "val", "1")))
                    vm = tcpr.find(W + "vMerge")
                    if vm is not None:
                        vmerge = vm.get(W + "val", "continue")
                cell = ""
                if vmerge == "restart":
                    cell += r"\clvmgf"
                elif vmerge == "continue":
                    cell += r"\clvmrg"
                for side, word, inner in (("top", "t", "insideH"), ("left", "l", "insideV"),
                                          ("bottom", "b", "insideH"), ("right", "r", "insideV")):
                    outer = ((side == "top" and n == 0) or (side == "bottom" and n == len(rows) - 1)
                             or (side == "left" and col == 0) or (side == "right" and col + span >= len(grid)))
                    b = borders.get(side if outer else inner)
                    if b is None and outer and side in ("left", "right"):
                        b = borders.get("start" if side == "left" else "end")
                    own = tcpr.find(f"{W}tcBorders/{W}{side}") if tcpr is not None else None
                    b = own if own is not None else b
                    if b is not None and b.get(W + "val") not in (None, "nil", "none"):
                        cell += rf"\clbrdr{word}" + self.border(b)
                cell += {"center": r"\clvertalc", "bottom": r"\clvertalb"}.get(
                    attribute(tcpr.find(W + "vAlign") if tcpr is not None else None, "val"), "")
                fill = self.cell_color(tcpr)
                if fill:
                    cell += rf"\clcbpat{self.color(fill)}"
                col += span
                edge = sum(grid[:col]) + begin if col <= len(grid) else edge + 1000
                defs.append(cell + rf"\cellx{edge}")
                items = [item for item in tc if item.tag in (W + "p", W + "tbl")]
                cell_end = r"\nestcell{\nonesttables\par}" if self.depth > 1 else r"\cell"
                part = []
                for i, item in enumerate(items):
                    if item.tag == W + "tbl":
                        self.table(item, part)
                    else:
                        self.paragraph(item, part, end=cell_end if i == len(items) - 1 else r"\par",
                                       in_table=True, table_styles=chain)
                if not items or items[-1].tag == W + "tbl":
                    part.append(rf"\pard\plain\intbl\itap{self.depth}{cell_end}" + "\n" if self.depth > 1 else
                                r"\pard\plain\intbl\cell" + "\n")
                cells.append("".join(part))
            row_def = "".join(defs)
            if self.depth > 1:
                out.append("".join(cells) + r"{\*\nesttableprops" + row_def + r"\nestrow}{\nonesttables\par}" + "\n")
                continue
            out.append(row_def + "\n" + "".join(cells) + row_def + r"\row" + "\n")
        if self.depth == 1:
            out.append(r"\pard" + "\n")

    def body(self):
        out = []
        sections = self.sections()
        held, fresh = None, False  # a paragraph that holds only a page break; is a part of the document beginning
        for el in self.doc.element.body:
            fb2_cancel.check()
            if el.tag == W + "p" and el.find(f"{W}pPr/{W}sectPr") is not None:
                this = sections[sections.index(el.find(f"{W}pPr/{W}sectPr")) + 1]
                kind = this.find(W + "type")
                begins = BREAKS.get(kind.get(W + "val") if kind is not None else None, r"\sbkpage")
                before = self.sect  # this paragraph still belongs to the part that ends with it
                heads, self.sect = self.heads_rtf(this), before
                self.paragraph(el, out, end=r"\sect\sectd" + begins + self.shape(this) + heads, new_page=held is not None)
                self.sect = this
                held = None
            elif el.tag == W + "p":
                if held is not None:  # the next page starts with this paragraph, without an empty line
                    self.paragraph(el, out, new_page=True)
                    held = None
                elif only_page_break(el):
                    held = el
                else:
                    begun = len(out)
                    self.paragraph(el, out)
                    if fresh and len(el) < 2:  # LibreOffice forgets the columns of a part that begins with an empty line
                        out[begun:] = [re.sub(r"\\par\n$", r"\\~\\par\n", "".join(out[begun:]))]
            elif el.tag == W + "tbl":
                if held is not None:
                    self.paragraph(held, out)
                    held = None
                self.table(el, out)
            fresh = el.tag == W + "p" and el.find(f"{W}pPr/{W}sectPr") is not None
        return out

    # ---------- the whole file ----------
    def page(self):
        sect = next(iter(self.sections()), None)
        out = []
        if sect is not None:
            size = sect.find(W + "pgSz")
            if size is not None:
                out.append(rf"\paperw{int(size.get(W + 'w'))}\paperh{int(size.get(W + 'h'))}")
                if size.get(W + "orient") == "landscape":
                    out.append(r"\landscape")
            margins = sect.find(W + "pgMar")
            if margins is not None:
                for side, word in (("left", "margl"), ("right", "margr"), ("top", "margt"), ("bottom", "margb")):
                    if margins.get(W + side):
                        out.append(rf"\{word}{abs(int(margins.get(W + side)))}")
                out.append(self.head_distances(margins))
            if sect.find(W + "bidi") is not None:
                out.append(r"\rtldoc")
        return "".join(out)

    @staticmethod
    def head_distances(margins):
        """How far headers and footers are from the edge of the page, if it is not as usual."""
        return "".join(rf"\{word}{abs(int(margins.get(W + side)))}" for side, word in (("header", "headery"), ("footer", "footery"))
                       if margins.get(W + side, "720") != "720")

    def shape(self, sect):
        """The size of the pages of a part of the document and their margins, if not all have the same, and its columns."""
        sizes = [part.find(W + "pgSz") for part in self.sections()]
        out = ""
        if len({(attribute(size, "w"), attribute(size, "h")) for size in sizes}) > 1:
            size = sect.find(W + "pgSz")
            out = rf"\pgwsxn{int(size.get(W + 'w'))}\pghsxn{int(size.get(W + 'h'))}"
            if size.get(W + "orient") == "landscape":
                out += r"\lndscpsxn"
        sides = "left", "right", "top", "bottom", "header", "footer"
        if len({tuple(attribute(part.find(W + "pgMar"), side) for side in sides) for part in self.sections()}) > 1:
            margins = sect.find(W + "pgMar")
            out += "".join(rf"\marg{side[0]}sxn{abs(int(attribute(margins, side, '1440')))}" for side in sides[:4])
            out += self.head_distances(margins)
        border = sect.find(W + "pgBorders")
        if border is not None:
            shown = {"firstPage": 1, "notFirstPage": 2}.get(border.get(W + "display"), 0)
            out += rf"\bordersurhdr\bordersurftr\pgbrdropt{shown + 32 * (border.get(W + 'offsetFrom') == 'page')}"
            out += "".join(rf"\pgbrdr{side.tag[len(W)]}" + self.border(side) for side in border)
        notes = sect.find(W + "endnotePr")
        if self.end_places and sect.find(W + "noEndnote") is None:
            out += r"\endnhere"
        if notes is not None:
            out += r"\saftnrestart" * (notes.find(W + "numRestart") is not None)
            if notes.find(W + "numFmt") is not None:
                out += rf"\saftn{END_FORMS.get(attribute(notes.find(W + 'numFmt'), 'val'), 'nar')}"
        count = attribute(sect.find(W + "cols"), "num", "1")
        if count.isdigit() and int(count) > 1:
            out += rf"\cols{int(count)}\colsx{int(attribute(sect.find(W + 'cols'), 'space', '708'))}"
        return out

    def info(self):
        props = self.doc.core_properties
        out = []
        for word, value in (("title", props.title), ("author", props.author), ("subject", props.subject),
                            ("doccomm", props.comments)):
            if value and value != "generated by python-docx":  # python-docx's own placeholder
                out.append(rf"{{\{word} {text(value)}}}")
        return r"{\info" + "".join(out) + "}" if out else ""

    def write(self, out):
        body = list(self.body())  # made first: it chooses the fonts and colours the head lists
        heads = "".join(map(self.heads_rtf, self.sections()[:1]))
        shape = "".join(map(self.shape, self.sections()[:1]))
        settings = self.doc.settings.element
        tab = settings.find(W + "defaultTabStop")
        head = [r"{\rtf1\ansi\ansicpg1252\deff0\uc1"]
        if self.lang:
            head.append(rf"\deflang{self.lang}")
        stylesheet = self.stylesheet()  # before the font and colour tables, which it adds to
        fonts = []
        for name, number in self.fonts.items():
            family = FONT_FAMILIES.get(name.lower(), "nil")
            fonts.append(rf"{{\f{number}\f{family}\fcharset0\fprq2 {text(name)};}}")
        head.append(r"{\fonttbl" + "".join(fonts) + "}")
        colors = "".join(rf"\red{int(c[0:2], 16)}\green{int(c[2:4], 16)}\blue{int(c[4:6], 16)};"
                         for c in self.colors)
        head.append(r"{\colortbl;" + colors + "}")
        head.append(stylesheet)
        head.append(self.list_tables())
        head.append(self.info())
        head.append("\n" + self.page())
        head.append(rf"\deftab{int(tab.get(W + 'val'))}" if tab is not None and tab.get(W + "val") else "")
        if settings.find(W + "autoHyphenation") is not None and on(settings.find(W + "autoHyphenation")):
            head.append(r"\hyphauto1")
        head.append(r"{\*\ftnsep \pard\plain\sa0\sl240\slmult1 {\chftnsep}\par}"
                    r"{\*\ftnsepc \pard\plain\sa0\sl240\slmult1 {\chftnsepc}\par}")  # the short line above footnotes
        ends = END_FORMS.get(self.end_form, END_FORMS[extras.USUAL_END]) if self.end_form else ""
        if ends:
            head.append(r"{\*\aftnsep \pard\plain\sa0\sl240\slmult1 {\chftnsep}\par}"
                        r"{\*\aftnsepc \pard\plain\sa0\sl240\slmult1 {\chftnsepc}\par}")
        places = r"\aendnotes" if self.end_places else r"\aenddoc"
        # LibreOffice reads how the first part numbers its pages, and the lines round them, only without \sbknone.
        own = r"\pgn" in heads or r"\pgbrdr" in shape
        head.append(r"\widowctrl\ftnbj\ftnnar\ftnrstcont" + (rf"\fet2{places}\aftnrstcont\aftn{ends}" if ends else r"\fet0")
                    + r"\viewkind1\sectd" + ("" if own else r"\sbknone") + self.page()
                    + shape + heads + "\n")
        # Written piece by piece: joined into one text first, a book with many pictures (whose text form
        # is twice their size) would be held in memory twice more.
        with open(out, "w", encoding="ascii", newline="\r\n") as f:
            f.write("".join(head))
            for piece in body:
                f.write(piece)
            f.write("}")


END_FORMS = {"decimal": "nar", "lowerRoman": "nrlc", "upperRoman": "nruc", "lowerLetter": "nalc", "upperLetter": "nauc",
             "numberInDash": "nar"}  # how endnotes are numbered: the ends of the RTF words for it


def only_page_break(p):
    """True if the paragraph p holds a page break and nothing else."""
    breaks = 0
    for child in p:
        if child.tag == W + "pPr":
            continue
        if child.tag != W + "r":
            return False
        for item in child:
            if item.tag == W + "br" and item.get(W + "type") == "page":
                breaks += 1
            elif item.tag != W + "rPr":
                return False
    return breaks == 1


def on_default(style):
    return style.get(W + "default") in ("1", "true", "on")


def write_rtf(doc, out):
    """Write the Word document doc (made by fb2_to_docx.Converter) as an RTF file out."""
    RtfWriter(doc).write(out)
