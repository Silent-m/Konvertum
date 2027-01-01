"""The program's own ODT writer for fb2_to_docx: OpenDocument text files without LibreOffice.

As for RTF, the book is first laid out as the Word document the program makes, with every setting
applied, and that document is then written out as an OpenDocument text file (.odt), the own format
of LibreOffice Writer. So the ODT file has the same page size, margins, fonts, font size,
headings, page breaks, pictures, tables with joined cells, footnotes and clickable table of
contents as the DOCX file. LibreOffice, OpenOffice, Word, Google Docs and other word processors
open it.
"""
import copy
import re
import zipfile
from xml.sax.saxutils import escape, quoteattr

import book_extras as extras
import fb2_cancel
import office_math
from docx_extras import GAP
from fb2_rtf import EMU_PER_TWIP, R, W, A, WP, RtfWriter, attribute, on, only_page_break, png_size

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
TWIPS_PER_CM = 567
EMU_PER_CM = 360000
MIMETYPE = "application/vnd.oasis.opendocument.text"
NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
}
NS_DECL = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items())
ALIGN = {"left": "start", "start": "start", "center": "center", "right": "end", "end": "end",
         "both": "justify", "distribute": "justify"}
LIST_FORMATS = {"decimal": "1", "lower-alpha": "a", "upper-alpha": "A", "lower-roman": "i", "upper-roman": "I"}
FORMULA_TYPE = "application/vnd.oasis.opendocument.formula"
THREE_SHADES = {"threeDEmboss": "ridge", "threeDEngrave": "groove"}
BORDER_KINDS = {**THREE_SHADES, "single": "solid", "double": "double", "dotted": "dotted", "dashed": "dashed", "thick": "solid"}
# Word's character property tags that become ODF text properties.
TEXT_TAGS = ("rFonts", "sz", "b", "i", "strike", "dstrike", "caps", "smallCaps", "vanish", "u", "vertAlign",
             "color", "spacing", "lang")


def cm(value):
    """A length in centimetres, as ODF writes it."""
    return f"{value:.3f}".rstrip("0").rstrip(".") + "cm"


def twips(value):
    return cm(int(value) / TWIPS_PER_CM)


def pt(value):
    return f"{value:.1f}".rstrip("0").rstrip(".") + "pt"


def style_name(name):
    """A Word style name as an ODF style name: spaces and other signs become _XX_, as LibreOffice
    writes them ("Heading 1" -> "Heading_20_1"), so LibreOffice knows its own styles."""
    out = []
    for ch in name:
        if ch.isalnum() and ch.isascii() or ch in "-.":
            out.append(ch)
        else:
            out.append(f"_{ord(ch):x}_")
    result = "".join(out)
    return result if result[:1].isalpha() else "S" + result


class ListPiece(str):
    """A paragraph of a list, with its place in it."""
    item = None


def attrs(props):
    return "".join(f" {k}={quoteattr(v)}" for k, v in sorted(props.items()))


TAB_KINDS = {"left": "", "center": ' style:type="center"', "right": ' style:type="right"',
             "decimal": ' style:type="char" style:char="."'}
TAB_LEADERS = {name: f' style:leader-style="{kind}" style:leader-text="{sign}"' for name, kind, sign in (
    ("dot", "dotted", "."), ("hyphen", "dash", "-"), ("underscore", "solid", "_"))}


class OdtWriter(RtfWriter):
    """Reads the Word document as the RTF writer does (styles, theme fonts, footnotes) and writes ODF."""

    def __init__(self, doc):
        super().__init__(doc)
        self.named = {}  # Word paragraph style id -> ODF style name, for the styles that are used
        self.auto = {}  # (family, parent, properties) -> automatic style name
        self.auto_count = {}  # family -> how many of them there are
        self.auto_xml = []
        self.font_faces = {}  # font name -> family kind
        self.pictures = {}  # part name -> name in the ODT file
        self.files = {}  # name in the ODT file -> (bytes, media type)
        self.formulas = 0
        self.has_ruby = False  # words with reading marks
        self.next_page = None  # the page style that begins with the next paragraph or table
        self.next_number = None  # the number of that page, if it does not go on from the page before
        self.note_ids, self.note_count = 0, {"footnote": 0, "endnote": 0}  # those with a number, in this part of the document
        self.part_number = 0  # of the document that is being written, counted from 0
        self.own_ends = any(el.find(W + "endnotePr") is not None for el in self.sections())
        self.table_count = self.own_sections = 0
        self.field = []  # stack of fields: True while their instruction is read, False in their result
        self.note_names, self.around_note = {}, None  # name of the bookmark round the mark of a note -> (name of the note, its kind)
        self.note_again = None  # these two of a note whose mark comes again now
        self.in_note = False
        self.note_mark = ""  # the mark typed by hand of the note being written, until its text has begun
        self.note_tables = 0
        self.rtl_pages = doc.element.body.find(f"{W}sectPr/{W}bidi") is not None  # as in Hebrew and Arabic books
        self.toc_instruction = None
        self.prefix = ""  # of the names of automatic styles, which each file of the document has its own of
        self.list_styles = []  # [{level: (kind, sign)}] of the lists used
        self.list_of = {}  # name of a list -> the number of its style

    # ---------- properties ----------
    def para_odf(self, props):
        out = {}
        jc = props.get("jc")
        if jc is not None and jc.get(W + "val") in ALIGN:
            out["fo:text-align"] = ALIGN[jc.get(W + "val")]
        if "bidi" in props and on(props["bidi"]):
            out["style:writing-mode"] = "rl-tb"
            # The sides of the page: programs do not agree on where "start" is in such a paragraph.
            side = out.get("fo:text-align", "start")
            out["fo:text-align"] = {"start": "right", "end": "left"}.get(side, side)
        elif self.rtl_pages:
            out["style:writing-mode"] = "lr-tb"
        spacing = props.get("spacing")
        if spacing is not None:
            for side, key in (("before", "fo:margin-top"), ("after", "fo:margin-bottom")):
                if spacing.get(W + side) is not None:
                    out[key] = twips(spacing.get(W + side))
            line, rule = spacing.get(W + "line"), spacing.get(W + "lineRule", "auto")
            if line:
                if rule == "exact":
                    out["fo:line-height"] = pt(int(line) / 20)
                elif rule == "atLeast":
                    out["style:line-height-at-least"] = pt(int(line) / 20)
                else:
                    out["fo:line-height"] = f"{round(int(line) * 100 / 240)}%"
        ind = props.get("ind")
        if ind is not None:
            left = ind.get(W + "left") or ind.get(W + "start")
            right = ind.get(W + "right") or ind.get(W + "end")
            if left:
                out["fo:margin-left"] = twips(left)
            if right:
                out["fo:margin-right"] = twips(right)
            if ind.get(W + "firstLine"):
                out["fo:text-indent"] = twips(ind.get(W + "firstLine"))
            elif ind.get(W + "hanging"):
                out["fo:text-indent"] = twips(-int(ind.get(W + "hanging")))
        if "contextualSpacing" in props and on(props["contextualSpacing"]):
            out["style:contextual-spacing"] = "true"
        if "keepNext" in props and on(props["keepNext"]):
            out["fo:keep-with-next"] = "always"
        if "keepLines" in props and on(props["keepLines"]):
            out["fo:keep-together"] = "always"
        if "pageBreakBefore" in props and on(props["pageBreakBefore"]):
            out["fo:break-before"] = "page"
        if "widowControl" in props and on(props["widowControl"]):
            out["fo:widows"] = out["fo:orphans"] = "2"
        tabs = [tab for tab in props.get("tabs", ()) if tab.get(W + "val") in TAB_KINDS and tab.get(W + "pos")]
        if tabs:  # XML of its own, see props_xml; ODF counts from the left margin of the paragraph, Word from that of the page
            left = int((ind.get(W + "left") or ind.get(W + "start") or 0) if ind is not None else 0)
            out["tabs"] = "<style:tab-stops>" + "".join(
                f'<style:tab-stop style:position="{twips(int(tab.get(W + "pos")) - left)}"{TAB_KINDS[tab.get(W + "val")]}'
                f'{TAB_LEADERS.get(tab.get(W + "leader"), "")}/>' for tab in tabs) + "</style:tab-stops>"
        ground = props.get("shd")
        if ground is not None and re.fullmatch("[0-9A-Fa-f]{6}", ground.get(W + "fill") or ""):
            out[PAR_GROUND] = "#" + ground.get(W + "fill").lower()
        bdr = props.get("pBdr")
        if bdr is not None:
            for side in ("top", "left", "bottom", "right"):
                b = bdr.find(W + side)
                if b is not None and b.get(W + "val") not in (None, "nil", "none"):
                    out[f"fo:border-{side}"] = self.border_odf(b)
                    if b.get(W + "val") == "double":
                        out[f"style:border-line-width-{side}"] = double_line(b)
                    if b.get(W + "space"):
                        out[f"fo:padding-{side}"] = pt(int(b.get(W + "space")))
                    indent = (ind.get(W + side) or "") if ind is not None and side in ("left", "right") else ""
                    if indent.isdigit() and 0 < int(indent) <= int(b.get(W + "space") or 0) * 20 + 20:
                        out[f"fo:margin-{side}"] = "0cm"  # here the line itself stands at the margin, in Word the text
        return out

    def border_odf(self, b):
        kind = BORDER_KINDS.get(b.get(W + "val"), "solid")
        width = max(0.25, int(b.get(W + "sz", "4")) / 8) * (3 if kind in ("double", "ridge", "groove") else 1)  # both lines and the room between them
        color = b.get(W + "color")
        color = "#" + color.lower() if color and color != "auto" and len(color) == 6 else "#808080" if kind in ("ridge", "groove") else "#000000"
        return f"{pt(width)} {kind} {color}"

    def text_odf(self, props):
        out = {}
        fonts = props.get("rFonts")
        name = (self.font_of(fonts) if fonts is not None else None) or self.theme_fonts["minor"]
        self.font_faces.setdefault(name, None)
        for key in ("style:font-name", "style:font-name-asian", "style:font-name-complex"):
            out[key] = name
        size = props.get("sz")
        size = pt(int(size.get(W + "val")) / 2) if size is not None else "10pt"
        for key in ("fo:font-size", "style:font-size-asian", "style:font-size-complex"):
            out[key] = size
        if "b" in props and on(props["b"]):
            for key in ("fo:font-weight", "style:font-weight-asian", "style:font-weight-complex"):
                out[key] = "bold"
        if "i" in props and on(props["i"]):
            for key in ("fo:font-style", "style:font-style-asian", "style:font-style-complex"):
                out[key] = "italic"
        if "strike" in props and on(props["strike"]):
            out["style:text-line-through-style"] = "solid"
        if "dstrike" in props and on(props["dstrike"]):
            out["style:text-line-through-style"] = "solid"
            out["style:text-line-through-type"] = "double"
        if "caps" in props and on(props["caps"]):
            out["fo:text-transform"] = "uppercase"
        if "smallCaps" in props and on(props["smallCaps"]):
            out["fo:font-variant"] = "small-caps"
        if "vanish" in props and on(props["vanish"]):
            out["text:display"] = "none"
        u = props.get("u")
        if u is not None and u.get(W + "val", "single") != "none":
            out["style:text-underline-style"] = "solid"
            out["style:text-underline-width"] = "auto"
            out["style:text-underline-color"] = "font-color"
            if u.get(W + "val") == "double":
                out["style:text-underline-type"] = "double"
            else:
                out["style:text-underline-style"] = {"dotted": "dotted", "dash": "dash", "wave": "wave"}.get(
                    u.get(W + "val"), "solid")
        va = props.get("vertAlign")
        if va is not None and va.get(W + "val") in ("superscript", "subscript"):
            out["style:text-position"] = "super 58%" if va.get(W + "val") == "superscript" else "sub 58%"
        back = self.background(props)
        if back:
            out["fo:background-color"] = "#" + back.lower()
        color = props.get("color")
        if color is not None and color.get(W + "val") not in (None, "auto") and len(color.get(W + "val")) == 6:
            out["fo:color"] = "#" + color.get(W + "val").lower()
        spacing = props.get("spacing")
        if spacing is not None and spacing.get(W + "val"):
            out["fo:letter-spacing"] = pt(int(spacing.get(W + "val")) / 20)
        lang = props.get("lang")
        if lang is not None and lang.get(W + "val"):
            code, _, country = lang.get(W + "val").partition("-")
            out["fo:language"] = code.lower()
            if country:
                out["fo:country"] = country.upper()
        return out

    # ---------- styles ----------
    def named_style(self, style_id):
        """The ODF name of a Word paragraph style, written to styles.xml once it is used."""
        if style_id not in self.named:
            el = self.style_els.get(style_id)
            name_el = el.find(W + "name") if el is not None else None
            display = name_el.get(W + "val") if name_el is not None else style_id
            if style_id == self.default_para:
                display = "Standard"
            self.named[style_id] = (style_name(display), display)
        return self.named[style_id][0]

    def outline(self, pprops):
        """The heading level (1 to 10) of a paragraph, or None for ordinary text."""
        el = pprops.get("outlineLvl")
        if el is None:
            return None
        try:
            level = int(el.get(W + "val", "9"))
        except ValueError:
            return None
        return level + 1 if 0 <= level <= 8 else None

    def auto_style(self, family, parent, props, extra=""):
        """The name of an automatic style with these properties; extra is XML inside it. The first paragraph or table of a
        part of the document says that pages of its kind begin there."""
        page = ""
        if self.next_page and family in ("paragraph", "table"):
            page = f' style:master-page-name="{self.next_page}"'
            if self.next_number is not None:
                if f"<style:{family}-properties" not in extra:
                    extra = f"<style:{family}-properties/>" + extra
                extra = extra.replace(f"<style:{family}-properties",
                                      f'<style:{family}-properties style:page-number="{self.next_number}"', 1)
            self.next_page = self.next_number = None
        key = (family, parent, tuple(sorted(props.items())), extra, page)
        if key not in self.auto:
            prefix = {"paragraph": "P", "text": "T", "table": "Tb", "table-column": "Tc", "table-row": "Tr",
                      "table-cell": "Td", "graphic": "fr"}[family]
            self.auto_count[family] = self.auto_count.get(family, 0) + 1
            name = f"{self.prefix}{prefix}{self.auto_count[family]}"
            self.auto[key] = name
            parent_attr = f' style:parent-style-name="{parent}"' if parent else ""
            self.auto_xml.append(f'<style:style style:name="{name}" style:family="{family}"{parent_attr}{page}>'
                                 f'{extra}</style:style>')
        return self.auto[key]

    @staticmethod
    def split(props):
        """Paragraph-level ODF properties, character-level ones."""
        para = {k: v for k, v in props.items() if not k.startswith("text:") and k in PARA_KEYS}
        text = {k: v for k, v in props.items() if k not in para}
        return para, text

    def props_xml(self, para, text):
        out = ""
        para = {"fo:background-color" if key == PAR_GROUND else key: value for key, value in para.items()}
        tabs = para.pop("tabs", None)
        if tabs:
            out += f"<style:paragraph-properties{attrs(para)}>{tabs}</style:paragraph-properties>"
        elif para:
            out += f"<style:paragraph-properties{attrs(para)}/>"
        if text:
            out += f"<style:text-properties{attrs(text)}/>"
        return out

    # ---------- content ----------
    def paragraph(self, p, out, in_table=False, table_styles=(), new_page=False):
        ppr = p.find(W + "pPr")
        style_el = ppr.find(W + "pStyle") if ppr is not None else None
        style_id = style_el.get(W + "val") if style_el is not None else self.default_para
        if style_id not in self.style_els:
            style_id = self.default_para
        pprops, rprops = self.para_props(style_id, table_styles)
        named = self.named_style(style_id)
        base_para, base_text = self.para_odf(pprops), self.text_odf(rprops)
        own_para, own_text = dict(base_para), dict(base_text)
        if ppr is not None:
            pprops.update(self.merged([ppr], "pPr"))
            own_para = self.para_odf(pprops)
            if ppr.find(W + "rPr") is not None:  # the paragraph mark's own look, as for an empty line
                rprops = dict(rprops, **self.merged([ppr.find(W + "rPr")], "rPr"))
                own_text = self.text_odf(rprops)
        if table_styles:  # the table style's look for text: written into each paragraph's own style
            plain_p, plain_t = self.para_props(style_id)
            base_para, base_text = self.para_odf(plain_p), self.text_odf(plain_t)
        if new_page:
            own_para["fo:break-before"] = "page"
        elif not in_table and any(br.get(W + "type") == "column" for br in p.iterfind(f"{W}r/{W}br")) and not p.findtext(f".//{W}t"):
            own_para["fo:break-before"] = "column"
        if self.next_page:  # which begins a new page itself
            own_para.pop("fo:break-before", None)
        if own_para != base_para or own_text != base_text or self.next_page:
            props = {k: v for k, v in own_para.items() if base_para.get(k) != v}
            ends = "fo:margin-top", "fo:margin-bottom"  # LibreOffice takes one that is missing beside the other for that of the standard style
            if any(key in props for key in ends):
                props.update((key, own_para[key]) for key in ends if key in own_para)
            texts = {k: v for k, v in own_text.items() if base_text.get(k) != v}
            name = self.auto_style("paragraph", named, props, self.props_xml(props, texts))
        else:
            name = named
        level = self.outline(pprops)
        body = []
        self.inline(p, body, rprops, own_text)
        content = "".join(body)
        if level is not None and not in_table and not self.in_note:
            out.append(f'<text:h text:style-name="{name}" text:outline-level="{level}">{content}</text:h>')
        else:
            made = ListPiece(f'<text:p text:style-name="{name}">{content}</text:p>')
            made.item = self.items.get(p)
            out.append(made)

    # ---------- what goes beyond FB2 (see book_extras) ----------
    def joined(self, pieces):
        """The pieces of the text as one, the paragraphs of lists among them put into lists."""
        out, held = [], []
        for piece in pieces:
            item = getattr(piece, "item", None)
            if item is not None and (held or item.kind != "more"):
                held.append(piece)
                continue
            if held:
                out.append(self.lists(held))
                held = []
            out.append(piece)
        if held:
            out.append(self.lists(held))
        return "".join(out)

    def lists(self, held):
        out, open_levels, last, counter = [], 0, None, extras.Counter()
        for piece in held:
            item = piece.item
            if item.kind == "more":
                while open_levels > item.level + 1:
                    out.append("</text:list-item></text:list>")
                    open_levels -= 1
                out.append(piece)
                continue
            style = self.list_style(item)
            if style != last:
                out.append("</text:list-item></text:list>" * open_levels)
                open_levels, last = 0, style
            while open_levels > item.level + 1:
                out.append("</text:list-item></text:list>")
                open_levels -= 1
            if open_levels == item.level + 1:
                out.append("</text:list-item>")
                goes_on = counter.goes_on(item)
            else:
                goes_on = counter.goes_on(item)
                while open_levels < item.level:
                    out.append(self.list_start(open_levels, style) + "<text:list-item>")
                    open_levels += 1
                out.append(self.list_start(open_levels, style))
                open_levels += 1
            out.append("<text:list-item>" if goes_on else f'<text:list-item text:start-value="{item.number}">')
            out.append(piece)
        out.append("</text:list-item></text:list>" * open_levels)
        return "".join(out)

    def list_start(self, level, style):
        return f'<text:list text:style-name="L{style + 1}">' if level == 0 else "<text:list>"

    def list_style(self, item):
        """The number of the list style that item needs."""
        sort = (item.kind, item.sign)
        style = self.list_of.get(item.name)
        if style is None or self.list_styles[style].get(item.level, sort) != sort:
            style = self.list_of[item.name] = len(self.list_styles)
            self.list_styles.append({})
        self.list_styles[style][item.level] = sort
        return style

    def list_styles_xml(self):
        out = []
        for n, levels in enumerate(self.list_styles):
            out.append(f'<text:list-style style:name="L{n + 1}">')
            for level in range(extras.MAX_LEVEL + 1):
                kind, sign = levels.get(level, ("bullet", ""))
                place = 360 * (level + 1)
                props = ('<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
                         '<style:list-level-label-alignment text:label-followed-by="listtab" '
                         f'text:list-tab-stop-position="{twips(place)}" fo:text-indent="{twips(-360)}" '
                         f'fo:margin-left="{twips(place)}"/></style:list-level-properties>')
                if kind == "bullet":
                    out.append(f'<text:list-level-style-bullet text:level="{level + 1}" text:bullet-char="•">{props}'
                               "</text:list-level-style-bullet>")
                else:
                    out.append(f'<text:list-level-style-number text:level="{level + 1}" style:num-suffix="{sign}" '
                               f'style:num-format="{LIST_FORMATS[kind]}">{props}</text:list-level-style-number>')
            out.append("</text:list-style>")
        return "".join(out)

    def formula(self, el):
        """A Word formula as an object in the text, which LibreOffice Math and Word can change."""
        self.formulas += 1
        name = f"Object {self.formulas}"
        source = office_math.in_one_row(office_math.word_to_mathml(el))  # LibreOffice puts loose parts below each other
        self.files[name + "/content.xml"] = (b'<?xml version="1.0" encoding="UTF-8"?>\n' + source.encode("utf-8"), "text/xml")
        frame = self.auto_style("graphic", None, {"formula": ""}, '<style:graphic-properties style:vertical-pos="middle" '
                                'style:vertical-rel="text" fo:border="none" fo:padding="0cm" draw:ole-draw-aspect="1"/>')
        return (f'<draw:frame draw:style-name="{frame}" draw:name="{name}" text:anchor-type="as-char" draw:z-index="0">'
                f'<draw:object xlink:href="./{name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>'
                f"</draw:frame>")

    def comment(self, number):
        if number in self.begun or number not in self.comments:
            return ""
        self.begun.add(number)
        author, _, date, lines = self.comments[number]
        date = f"<dc:date>{escape(date.removesuffix('Z'))}</dc:date>" if date else ""
        text = "".join(f"<text:p>{odf_text(line)}</text:p>" for line in lines)
        return (f'<office:annotation office:name="c{number}"><dc:creator>{escape(clean(author))}</dc:creator>{date}{text}'
                f"</office:annotation>")

    def master_pages(self):
        """(automatic styles, page layouts, master pages): one of the last two for each part of the document."""
        saved = self.auto, self.auto_count, self.auto_xml, self.prefix
        self.auto, self.auto_count, self.auto_xml, self.prefix = {}, {}, [], "M"
        layouts, pages = [], []
        for n, sect in enumerate(self.sections()):
            layout, heads = self.master_page(sect)
            numbers = sect.find(W + "pgNumType")
            form = NUM_FORMATS.get(numbers.get(W + "fmt")) if numbers is not None else None
            layout = self.page_layout(layout, "pm%d", form, sect)
            if layout not in layouts:
                layouts.append(layout)
            pages.append(f'<style:master-page style:name="{self.page_name(n)}" '
                         f'style:page-layout-name="pm{layouts.index(layout) + 1}"' + (
                             f">{heads}</style:master-page>" if heads else "/>"))
        styles = "".join(self.auto_xml)
        self.auto, self.auto_count, self.auto_xml, self.prefix = saved
        return styles, "".join(layout % n for n, layout in enumerate(layouts, 1)), "".join(pages)

    def begin_pages(self, n):
        """The part of the document with this number, counted from 0, begins with the next paragraph or table."""
        self.sect = self.sections()[n]
        numbers = self.sect.find(W + "pgNumType")
        self.next_number = numbers.get(W + "start") if numbers is not None else None
        if n or self.next_number is not None:
            self.next_page = self.page_name(n)

    @staticmethod
    def page_name(n):
        """The name of the page style for the part of the document with this number, counted from 0."""
        return f"Part{n + 1}" if n else "Standard"

    def master_page(self, sect):
        """(properties of the page layout, content) of the headers and footers of a part of the document."""
        settings = self.doc.settings.element.find(W + "evenAndOddHeaders")
        title = sect.find(W + "titlePg")
        shown = {"default": True, "even": settings is not None and on(settings), "first": title is not None and on(title)}
        layout, content = "", []
        self.sect = sect
        for kind in ("header", "footer"):
            for page, tag in (("default", kind), ("even", f"{kind}-left"), ("first", f"{kind}-first")):
                part = next((held for k, p, held in self.heads(sect) if (k, p) == (kind, page)), None)
                if part is None or not shown[page]:
                    continue
                lines = []
                self.links_part = part
                for el in part.element:
                    if el.tag == W + "p":
                        self.paragraph(el, lines, in_table=True)
                    elif el.tag == W + "tbl":
                        self.table(el, lines)
                self.links_part = self.part
                content.append(f"<style:{tag}>{self.joined(lines)}</style:{tag}>")
                if f"<style:{kind}-style>" not in layout:
                    layout += (f'<style:{kind}-style><style:header-footer-properties '
                               f'fo:min-height="{twips(self.head_room(kind))}" fo:margin-'
                               f'{"bottom" if kind == "header" else "top"}="0cm" style:dynamic-spacing="true"/>'
                               f"</style:{kind}-style>")
        return layout, "".join(content)

    def head_room(self, kind):
        """The height of the header or footer in twips. Word puts it into the margin of the page, ODF inside it."""
        margins = self.sect.find(W + "pgMar")
        margin = abs(int(margins.get(W + ("top" if kind == "header" else "bottom"), "1440")))
        return max(20, margin - self.head_distance(kind))  # it grows with its text

    def head_distance(self, kind):
        margins = self.sect.find(W + "pgMar")
        margin = abs(int(margins.get(W + ("top" if kind == "header" else "bottom"), "1440")))
        return min(margin, abs(int(margins.get(W + kind, "720"))))

    def inline(self, el, out, base, base_odf):
        for child in el:
            tag = child.tag
            if tag == W + "r":
                self.run(child, out, base, base_odf)
            elif tag == W + "hyperlink":
                anchor, rid = child.get(W + "anchor"), child.get(R + "id")
                target = None
                if anchor:
                    target = "#" + anchor
                elif self.web_target(rid):
                    target = self.web_target(rid)
                inner = []
                self.inline(child, inner, base, base_odf)
                if target is None or self.in_instruction():
                    out.extend(inner)
                else:
                    # The link's look comes from its text, as in the DOCX file, not from the word
                    # processor's own blue link style.
                    out.append(f'<text:a xlink:type="simple" xlink:href={quoteattr(target)} '
                               f'text:style-name="Link" text:visited-style-name="Link">{"".join(inner)}</text:a>')
            elif tag == W + "bookmarkStart":
                name = child.get(W + "name", "")
                self.bookmarks[child.get(W + "id")] = name
                following = child.getnext()
                if following is not None and following.find(W + "footnoteReference") is not None or \
                        following is not None and following.find(W + "endnoteReference") is not None:
                    self.around_note = name  # ODF leads to the note by its own name
                    self.bookmarks.pop(child.get(W + "id"))
                    continue
                if name and not name.startswith("_GoBack"):
                    out.append(f"<text:bookmark-start text:name={quoteattr(name)}/>")
            elif tag == W + "bookmarkEnd":
                name = self.bookmarks.get(child.get(W + "id"))
                if name and not name.startswith("_GoBack"):
                    out.append(f"<text:bookmark-end text:name={quoteattr(name)}/>")
            elif tag == W + "commentRangeStart":
                out.append(self.comment(child.get(W + "id")))
            elif tag == W + "commentRangeEnd":
                if child.get(W + "id") in self.begun:
                    out.append(f'<office:annotation-end office:name="c{child.get(W + "id")}"/>')
            elif tag in (M + "oMath", M + "oMathPara"):
                out.append(self.formula(child))
            elif tag == W + "fldSimple" and extras.page_field(child.get(W + "instr", "")):
                kind, *form = extras.page_field(child.get(W + "instr"))
                field = FIELDS[kind] % (f' style:num-format="{NUM_FORMATS.get(form[0], "1")}"' if form else "")
                run = child.find(W + "r")
                made = []
                if run is not None:  # the look of the number is that of its run
                    run = copy.deepcopy(run)
                    for text in run.iter(W + "t"):
                        text.text = FIELD_PLACE
                    self.run(run, made, base, base_odf)
                out.append("".join(made).replace(FIELD_PLACE, field, 1) if any(FIELD_PLACE in piece for piece in made) else field)
            elif tag in (W + "smartTag", W + "ins", W + "fldSimple", W + "customXml"):
                self.inline(child, out, base, base_odf)

    def in_instruction(self):
        return bool(self.field) and self.field[-1]

    def run(self, r, out, base, base_odf):
        rpr = r.find(W + "rPr")
        props = dict(base)
        if rpr is not None:
            rstyle = rpr.find(W + "rStyle")
            if rstyle is not None and rstyle.get(W + "val") in self.style_els:
                props.update(self.merged(self.style_chain(rstyle.get(W + "val"), "character"), "rPr"))
            props.update(self.merged([rpr], "rPr"))
        look = self.text_odf(props)
        diff = {k: v for k, v in look.items() if base_odf.get(k) != v}
        for key in base_odf:  # bold or italic text in a bold heading that is switched off here
            if key not in look and key in OFF_VALUES:
                diff[key] = OFF_VALUES[key]
        parts = []

        def flush():
            if not parts:
                return
            content = "".join(parts)
            parts.clear()
            if diff:
                out.append(f'<text:span text:style-name="{self.auto_style("text", None, diff, self.props_xml({}, diff))}">'
                           f"{content}</text:span>")
            else:
                out.append(content)

        for child in r:
            tag = child.tag
            if tag == W + "fldChar":
                kind = child.get(W + "fldCharType")
                flush()
                if kind == "begin":
                    self.field.append(True)
                elif kind == "separate" and self.field:
                    self.field[-1] = False
                elif kind == "end" and self.field:
                    self.field.pop()
                continue
            if self.in_instruction():
                if tag == W + "instrText" and (child.text or "").strip().upper().startswith("TOC"):
                    self.toc_instruction = child.text
                elif tag == W + "instrText" and extras.note_reference(child.text or ""):
                    self.note_again = self.note_names.get(extras.note_reference(child.text)[0])
                continue
            if tag == W + "t" and self.note_again:
                name, kind = self.note_again
                self.note_again = None
                parts.append(f'<text:note-ref text:note-class="{kind}" text:reference-format="text" text:ref-name="{name}">'
                             f'{odf_text(child.text or "")}</text:note-ref>')
            elif tag == W + "t":
                if self.note_mark and (child.text or "").strip():
                    known, self.note_mark = self.note_mark, ""
                    if (child.text or "").strip() == known:
                        continue  # the mark typed by hand: ODF puts it in by itself, as it does the numbers
                parts.append(odf_text(child.text or ""))
            elif tag == W + "tab":
                parts.append("<text:tab/>")
            elif tag == W + "br":
                if child.get(W + "type") not in ("page", "column"):
                    parts.append("<text:line-break/>")
            elif tag == W + "noBreakHyphen":
                parts.append("\u2011")
            elif tag == W + "softHyphen":
                parts.append("\u00ad")
            elif tag == W + "ruby":
                flush()
                word = []
                self.inline(child.find(W + "rubyBase"), word, base, base_odf)
                align = child.find(f"{W}rubyPr/{W}rubyAlign")
                style = "RuC" if align is not None and align.get(W + "val") == "center" else "Ru"
                self.has_ruby = True
                reading = escape(clean("".join(t.text or "" for t in child.find(W + "rt").iter(W + "t"))))
                out.append(f'<text:ruby text:style-name="{style}"><text:ruby-base>{"".join(word)}</text:ruby-base>'
                           f'<text:ruby-text text:style-name="Rubies">{reading}</text:ruby-text></text:ruby>')
            elif tag in (W + "footnoteRef", W + "endnoteRef"):
                pass  # the note's own number: ODF puts it in by itself
            elif tag in (W + "footnoteReference", W + "endnoteReference"):
                flush()
                own = child.get(W + "customMarkFollows") == "1"  # the mark typed by hand stands after it
                mark = "".join(t.text or "" for t in child.itersiblings(W + "t")) if own else ""
                out.append(self.note(tag[len(W):-len("Reference")], child.get(W + "id"), mark))
                if own:
                    break
            elif tag == W + "commentReference":
                flush()
                out.append(self.comment(child.get(W + "id")))
            elif tag == W + "drawing":
                flush()
                out.append(self.picture(child))
        flush()

    def end_notes(self, n):
        """(how the endnotes of the part of the document with this number, counted from 0, are numbered, True if they begin with
        1 again, True if they stand at its end)."""
        sect = self.sections()[n]
        form = attribute(sect.find(f"{W}endnotePr/{W}numFmt"), "val", self.end_form)
        return form, sect.find(f"{W}endnotePr/{W}numRestart") is not None, self.end_places and sect.find(W + "noEndnote") is None

    def note(self, kind, number, mark=""):
        note, part = self.notes.get((kind, number), (None, None))
        self.note_ids += 1
        if self.around_note:
            self.note_names[self.around_note] = f"ftn{self.note_ids}", kind
            self.around_note = None
        if not mark:
            self.note_count[kind] += 1
        shown, label = self.note_count[kind], bool(mark)
        if mark:
            shown = escape(mark)
        elif kind == "endnote":
            form, _, at_end = self.end_notes(self.part_number)
            shown = extras.page_number(shown, form)
            label = self.own_ends and not at_end  # ODF has one way of numbering for all those at the end of the document
        body = []
        if note is not None and not self.in_note:
            self.in_note, self.note_mark = True, mark
            fields, self.field = self.field, []
            saved, self.links_part = self.links_part, part
            try:
                for p in note:
                    if p.tag == W + "tbl":
                        self.table_in_note(p, body)
                    elif p.tag == W + "p":
                        self.paragraph(p, body)
            finally:
                self.links_part = saved
            self.field = fields
            self.in_note, self.note_mark = False, ""
        if not body:
            body.append('<text:p text:style-name="Footnote"/>')
        label = f' text:label="{shown}"' if label else ""
        return (f'<text:note text:id="ftn{self.note_ids}" text:note-class="{kind}">'
                f"<text:note-citation{label}>{shown}</text:note-citation>"
                f"<text:note-body>{self.joined(body)}</text:note-body></text:note>")

    def table_in_note(self, tbl, out):
        """A table in a note stands in a frame in the line, because LibreOffice leaves out one that stands there by itself."""
        made = []
        self.table(tbl, made)
        frame = self.auto_style("graphic", "Graphics", {}, '<style:graphic-properties style:vertical-pos="top" '
                                'style:vertical-rel="baseline" fo:border="none" fo:padding="0cm" fo:margin="0cm"/>')
        wide = sum(int(col.get(W + "w", "0")) for col in tbl.iterfind(f"{W}tblGrid/{W}gridCol")) or 9000
        self.note_tables += 1
        out.append(f'<text:p text:style-name="Footnote"><draw:frame draw:style-name="{frame}" draw:name="Table{self.note_tables}" '
                   f'text:anchor-type="as-char" svg:width="{twips(wide + 10)}" draw:z-index="0">'
                   f'<draw:text-box fo:min-height="0.4cm">{self.joined(made)}</draw:text-box></draw:frame></text:p>')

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
        key = str(part.partname)
        if key not in self.pictures:
            data = part.blob
            if png_size(data) is not None:
                ext, mtype = "png", "image/png"
            elif data[:2] == b"\xff\xd8":
                ext, mtype = "jpg", "image/jpeg"
            else:  # GIF, BMP, TIFF: kept as PNG or JPEG, as in the RTF file
                from fb2_to_docx import to_png_or_jpeg
                data, _ = to_png_or_jpeg(data)
                if data is None:
                    self.pictures[key] = None
                    return ""
                ext, mtype = ("jpg", "image/jpeg") if data[:2] == b"\xff\xd8" else ("png", "image/png")
            name = f"Pictures/{len(self.files) + 1:04d}.{ext}"
            self.files[name] = (data, mtype)
            self.pictures[key] = name
        name = self.pictures[key]
        if name is None:
            return ""
        width = cm(int(extent.get("cx", "0")) / EMU_PER_CM)
        height = cm(int(extent.get("cy", "0")) / EMU_PER_CM)
        alt = clean(self.description(drawing))
        alt = f"<svg:desc>{escape(alt)}</svg:desc>" if alt else ""
        side, free = self.side_of(drawing), self.free_place(drawing)
        place, anchor, shift = 'style:vertical-pos="top" style:vertical-rel="baseline"', "as-char", ""
        lower = self.reach(drawing) / 2
        if lower and not side:
            place = 'style:vertical-pos="from-top" style:vertical-rel="baseline"'
            shift = f'svg:y="{cm((lower * 12700 - int(extent.get("cy", "0"))) / EMU_PER_CM)}" '
        if side:
            gap = cm(GAP / EMU_PER_CM)
            place = (f'style:wrap="parallel" style:number-wrapped-paragraphs="no-limit" style:vertical-pos="top" '
                     f'style:vertical-rel="paragraph" style:horizontal-pos="{side}" style:horizontal-rel="paragraph" '
                     f'fo:margin-left="{gap if side == "right" else "0cm"}" fo:margin-right="{gap if side == "left" else "0cm"}"')
            anchor = "paragraph"
            top = self.top_of(drawing)
            if top:
                place = place.replace('vertical-pos="top"', 'vertical-pos="from-top"')
                shift = f'svg:y="{cm(top / EMU_PER_CM)}" '
        if free is not None:
            x, y, on_page, wrap = free
            around = {"square": 'style:wrap="parallel" style:number-wrapped-paragraphs="no-limit"',
                      "line": 'style:wrap="none"'}.get(wrap, 'style:wrap="run-through" style:run-through="background"')
            gap = cm(GAP / EMU_PER_CM) if wrap == "square" else "0cm"
            place = (f'{around} style:vertical-pos="from-top" style:vertical-rel="{"page" if on_page else "paragraph"}" '
                     f'style:horizontal-pos="{"center" if x is None else "from-left"}" style:horizontal-rel="page-content" '
                     f'style:flow-with-text="false" fo:margin-left="{gap}" fo:margin-right="{gap}"')
            anchor = "paragraph"
            shift = ("" if x is None else f'svg:x="{cm(x / EMU_PER_CM)}" ') + f'svg:y="{cm(y / EMU_PER_CM)}" '
        frame = self.auto_style("graphic", "Graphics", {}, f'<style:graphic-properties {place} fo:border="none" fo:padding="0cm"/>')
        return (f'<draw:frame draw:style-name="{frame}" draw:name="Picture{len(self.files)}_{self.note_ids}" '
                f'text:anchor-type="{anchor}" {shift}svg:width="{width}" svg:height="{height}" draw:z-index="0">'
                f'<draw:image xlink:href="{name}" xlink:type="simple" xlink:show="embed" '
                f'xlink:actuate="onLoad"/>{alt}</draw:frame>')

    def table(self, tbl, out, new_page=False):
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
            columns = max(1, len(grid))
            grid = [9000 // columns] * columns
        rows = [tr for tr in tbl if tr.tag == W + "tr"]
        # The cells of each row with their first column, width in columns and vertical joining.
        layout = []
        for tr in rows:
            cells, col = [], 0
            for tc in (c for c in tr if c.tag == W + "tc"):
                tcpr = tc.find(W + "tcPr")
                span, vmerge = 1, None
                if tcpr is not None:
                    gs = tcpr.find(W + "gridSpan")
                    if gs is not None:
                        try:
                            span = max(1, int(gs.get(W + "val", "1")))
                        except ValueError:
                            span = 1
                    vm = tcpr.find(W + "vMerge")
                    if vm is not None:
                        vmerge = vm.get(W + "val", "continue")
                cells.append((col, span, tc, vmerge))
                col += span
            layout.append(cells)
        columns = max([len(grid)] + [c[0] + c[1] for cells in layout for c in cells])
        grid = grid + [grid[-1]] * (columns - len(grid))
        self.table_count += 1
        indent = int(attribute(tpr.find(W + "tblInd") if tpr is not None else None, "w") or 0)
        table_props = {"style:width": twips(sum(grid)), "table:align": "left",
                       "fo:margin-left": twips(indent - margin) if indent - margin and not self.in_note else "0cm"}
        place = attribute(tpr.find(W + "jc") if tpr is not None else None, "val")
        if place in ("center", "right"):
            table_props = {"style:width": twips(sum(grid)), "table:align": place}
        if tpr is not None and tpr.find(W + "bidiVisual") is not None:
            table_props["style:writing-mode"] = "rl-tb"
        if tbl.find(f"{W}tr/{W}tc/{W}tcPr/{W}tcBorders") is not None:  # each cell says its lines, and neighbours share them
            table_props["table:border-model"] = "collapsing"
        if new_page and not self.next_page:
            table_props["fo:break-before"] = "page"
        tstyle = self.auto_style("table", None, table_props, f"<style:table-properties{attrs(table_props)}/>")
        xml = [f'<table:table table:name="Table{self.table_count}" table:style-name="{tstyle}">']
        for width in grid:
            cstyle = self.auto_style("table-column", None, {"w": width},
                                     f'<style:table-column-properties style:column-width="{twips(width)}"/>')
            xml.append(f'<table:table-column table:style-name="{cstyle}"/>')
        for n, cells in enumerate(layout):
            height = attribute(rows[n].find(f"{W}trPr/{W}trHeight"), "val")
            if height:
                rstyle = self.auto_style("table-row", None, {"h": height},
                                         f'<style:table-row-properties style:min-row-height="{twips(height)}"/>')
                xml.append(f'<table:table-row table:style-name="{rstyle}">')
            else:
                xml.append("<table:table-row>")
            col = 0
            for start, span, tc, vmerge in cells:
                while col < start:
                    xml.append("<table:covered-table-cell/>")
                    col += 1
                if vmerge == "continue":
                    xml.append("<table:covered-table-cell/>" * span)
                    col += span
                    continue
                down = 1
                if vmerge == "restart":
                    for below in layout[n + 1:]:
                        match = next((c for c in below if c[0] == start), None)
                        if match is None or match[3] != "continue":
                            break
                        down += 1
                cell_props = {"fo:padding-left": twips(margin), "fo:padding-right": twips(margin),
                              "fo:padding-top": "0cm", "fo:padding-bottom": "0cm"}
                last_row = n + down - 1 == len(rows) - 1
                for side, inner in (("top", "insideH"), ("left", "insideV"), ("bottom", "insideH"),
                                    ("right", "insideV")):
                    outer = ((side == "top" and n == 0) or (side == "bottom" and last_row)
                             or (side == "left" and start == 0) or (side == "right" and start + span >= len(grid)))
                    b = borders.get(side if outer else inner)
                    if b is None and outer and side in ("left", "right"):
                        b = borders.get("start" if side == "left" else "end")
                    own = tc.find(f"{W}tcPr/{W}tcBorders/{W}{side}")
                    b = own if own is not None else b
                    if side in ("top", "left") and not outer and own is None:
                        b = None  # drawn once, as the bottom or right edge of the cell before
                    if b is not None and b.get(W + "val") not in (None, "nil", "none"):
                        cell_props[f"fo:border-{side}"] = self.border_odf(b)
                        if b.get(W + "val") == "double":
                            cell_props[f"style:border-line-width-{side}"] = double_line(b)
                    else:
                        cell_props[f"fo:border-{side}"] = "none"
                place = attribute(tc.find(f"{W}tcPr/{W}vAlign"), "val")
                if place in ("center", "bottom"):
                    cell_props["style:vertical-align"] = "middle" if place == "center" else "bottom"
                fill = self.cell_color(tc.find(W + "tcPr"))
                if fill:
                    cell_props["fo:background-color"] = "#" + fill.lower()
                dstyle = self.auto_style("table-cell", None, cell_props,
                                         f"<style:table-cell-properties{attrs(cell_props)}/>")
                span_attrs = ""
                if span > 1:
                    span_attrs += f' table:number-columns-spanned="{span}"'
                if down > 1:
                    span_attrs += f' table:number-rows-spanned="{down}"'
                content = []
                for item in tc:
                    if item.tag == W + "p":
                        self.paragraph(item, content, in_table=True, table_styles=chain)
                    elif item.tag == W + "tbl":
                        self.table(item, content)
                if not content:
                    content.append('<text:p text:style-name="Standard"/>')
                xml.append(f'<table:table-cell table:style-name="{dstyle}" office:value-type="string"'
                           f'{span_attrs}>{self.joined(content)}</table:table-cell>')
                xml.append("<table:covered-table-cell/>" * (span - 1))
                col += span
            while col < columns:
                xml.append("<table:covered-table-cell/>")
                col += 1
            xml.append("</table:table-row>")
        xml.append("</table:table>")
        out.append("".join(xml))

    def body(self):
        out = []
        held = None  # a paragraph that holds only a page break
        toc = None  # the paragraphs of the table of contents while they are written
        last_style = None
        begun = 0  # where it begins in out
        self.begin_pages(0)
        for el in self.doc.element.body:
            fb2_cancel.check()
            if el.tag == W + "p":
                if toc is None and is_toc_start(el):
                    # Word's TOC field becomes an ODF table of contents, with its heading as the title.
                    title = out.pop() if last_style == "TOCHeading" and out else ""
                    toc = [title.replace("<text:h ", "<text:p ").replace("</text:h>", "</text:p>")]
                    if toc[0]:
                        toc[0] = '<text:index-title text:name="Contents_Head">' + toc[0] + "</text:index-title>"
                target = toc if toc is not None else out
                if held is not None:  # the next page starts with this paragraph, without an empty line
                    self.paragraph(el, target, new_page=True)
                    held = None
                elif only_page_break(el):
                    held = el
                else:
                    self.paragraph(el, target)
                if toc is not None and not self.field:
                    out.append(f'<text:table-of-content text:name="Contents" text:protected="false">'
                               f'<text:table-of-content-source text:outline-level="{self.toc_levels()}"/>'
                               f'<text:index-body>{"".join(toc)}</text:index-body></text:table-of-content>')
                    toc = None
                ppr = el.find(W + "pPr")
                if ppr is not None and ppr.find(W + "sectPr") is not None:
                    self.in_section(out, begun, self.part_number)
                    self.part_number += 1
                    begun = len(out)
                    if not self.goes_on(self.part_number):
                        self.begin_pages(self.part_number)
                    if self.end_notes(self.part_number)[1]:
                        self.note_count["endnote"] = 0
                style = ppr.find(W + "pStyle") if ppr is not None else None
                last_style = style.get(W + "val") if style is not None else None
            elif el.tag == W + "tbl":
                self.table(el, out, new_page=held is not None)
                held = None
                last_style = None
        if toc is not None:  # a field that never ends: its paragraphs as they are
            out.extend(toc)
        self.in_section(out, begun, self.part_number)
        return out

    def goes_on(self, n):
        """True if the part of the document with this number, counted from 0, begins in the middle of a page and differs from
        the one before only in its columns."""
        sect = self.sections()[n]
        return attribute(sect.find(W + "type"), "val") == "continuous" and all(
            sect.find(W + name) is None for name in ("headerReference", "footerReference", "pgNumType", "titlePg"))

    def in_section(self, out, begun, n):
        """Make a section of what stands in out from the place begun on, if that part of the document has columns or its
        endnotes at its end."""
        columns = self.sections()[n].find(W + "cols")
        count = attribute(columns, "num", "1")
        count = int(count) if count.isdigit() else 1
        form, again, at_end = self.end_notes(n) if self.end_form else (None, False, False)
        if count < 2 and not at_end or len(out) == begun:
            return
        self.own_sections += 1
        notes = ""
        if at_end:
            notes = '<text:notes-configuration text:note-class="endnote"' + (' text:start-value="0"' if again else "") + (
                f' style:num-format="{NUM_FORMATS.get(form, "1")}"' if form != self.end_form else "") + "/>"
        balanced = "false" if n + 1 < len(self.sections()) and self.goes_on(n + 1) else "true"
        self.auto_xml.append(
            f'<style:style style:name="Se{self.own_sections}" style:family="section"><style:section-properties '
            f'text:dont-balance-text-columns="{balanced}"><style:columns fo:column-count="{count}" '
            f'fo:column-gap="{twips(attribute(columns, "space", "708"))}"/>{notes}</style:section-properties></style:style>')
        out[begun:] = [f'<text:section text:style-name="Se{self.own_sections}" text:name="Section{self.own_sections}">'
                       f"{self.joined(out[begun:])}</text:section>"]

    def toc_levels(self):
        """The heading levels the table of contents lists, from its field's instruction."""
        found = re.search(r'\\o\s+"\d+-(\d+)"', self.toc_instruction or "")
        return found.group(1) if found else "3"

    # ---------- the whole file ----------
    def page_layout(self, heads="", name="pm1", form=None, sect=None):
        sect = self.doc.element.body.find(W + "sectPr") if sect is None else sect
        props = {"style:num-format": form} if form else {}
        if form in ("a", "A"):
            props["style:num-letter-sync"] = "true"
        if sect is not None:
            size = sect.find(W + "pgSz")
            if size is not None:
                props["fo:page-width"] = twips(size.get(W + "w"))
                props["fo:page-height"] = twips(size.get(W + "h"))
                props["style:print-orientation"] = ("landscape" if size.get(W + "orient") == "landscape"
                                                    else "portrait")
            if sect.find(W + "bidi") is not None:
                props["style:writing-mode"] = "rl-tb"
            margins = sect.find(W + "pgMar")
            if margins is not None:
                for side in ("left", "right", "top", "bottom"):
                    if margins.get(W + side):
                        props[f"fo:margin-{side}"] = twips(abs(int(margins.get(W + side))))
                for kind, side in (("header", "top"), ("footer", "bottom")):
                    if f"<style:{kind}-style>" in heads:
                        props[f"fo:margin-{side}"] = twips(self.head_distance(kind))
            self.page_border(sect.find(W + "pgBorders"), props)
        percent = "%%" if "%" in name else "%"
        side = "right" if "style:writing-mode" in props else "left"
        return (f'<style:page-layout style:name="{name}"><style:page-layout-properties{attrs(props)}>'
                '<style:footnote-sep style:width="0.018cm" style:distance-before-sep="0.101cm" '
                f'style:distance-after-sep="0.101cm" style:line-style="solid" style:adjustment="{side}" '
                f'style:rel-width="25{percent}" style:color="#000000"/></style:page-layout-properties>'
                f"{heads}</style:page-layout>")

    def page_border(self, borders, props):
        """Put the lines round the page into the properties of its layout. ODF has them at the margins, round the headers too,
        and what is between them and the text is their padding."""
        for b in borders if borders is not None and borders.get(W + "display") != "firstPage" else ():
            side = b.tag[len(W):]
            if b.get(W + "val") in (None, "nil", "none") or side not in ("top", "left", "bottom", "right"):
                continue
            margin, space = extras.points(props.get(f"fo:margin-{side}")) or 0, int(b.get(W + "space") or 0)
            thick = max(0.25, int(b.get(W + "sz", "4")) / 8) * (3 if b.get(W + "val") in ("double", *THREE_SHADES) else 1)
            outside = space if borders.get(W + "offsetFrom") == "page" else margin - space - thick
            outside = max(0, min(outside, margin - thick))
            props[f"fo:margin-{side}"] = pt(outside)
            props[f"fo:padding-{side}"] = pt(max(0, margin - outside - thick))
            props[f"fo:border-{side}"] = self.border_odf(b)
            if b.get(W + "val") == "double":
                props[f"style:border-line-width-{side}"] = double_line(b)

    def styles_xml(self):
        head_styles, layouts, master = self.master_pages()
        settings = self.doc.settings.element
        default_p = self.para_odf(self.merged([self.default_ppr], "pPr"))
        default_t = self.text_odf(self.merged([self.default_rpr], "rPr"))
        hyphenate = settings.find(W + "autoHyphenation")
        if hyphenate is not None and on(hyphenate):
            default_t.update({"fo:hyphenate": "true", "fo:hyphenation-remain-char-count": "2",
                              "fo:hyphenation-push-char-count": "2"})
        tab = settings.find(W + "defaultTabStop")
        if tab is not None and tab.get(W + "val"):
            default_p["style:tab-stop-distance"] = twips(tab.get(W + "val"))
        styles = [f'<style:default-style style:family="paragraph">{self.props_xml(*self.split({**default_p, **default_t}))}'
                  "</style:default-style>",
                  '<style:style style:name="Graphics" style:family="graphic"/>',
                  '<style:style style:name="Footnote_20_anchor" style:display-name="Footnote anchor" '
                  'style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>',
                  '<style:style style:name="Footnote_20_Symbol" style:display-name="Footnote Symbol" '
                  'style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>',
                  '<style:style style:name="Link" style:family="text"/>']
        for style_id, (name, display) in list(self.named.items()):
            pprops, rprops = self.para_props(style_id)
            para, text = self.para_odf(pprops), self.text_odf(rprops)
            level = self.outline(pprops)
            extra = f' style:default-outline-level="{level}"' if level is not None else ""
            shown = f" style:display-name={quoteattr(display)}" if display != name else ""
            styles.append(f'<style:style style:name="{name}"{shown} style:family="paragraph"{extra}>'
                          f"{self.props_xml(para, text)}</style:style>")
        if not any(n == "Standard" for n, _ in self.named.values()):
            styles.append('<style:style style:name="Standard" style:family="paragraph"/>')
        if not any(n == "Footnote" for n, _ in self.named.values()):
            styles.append('<style:style style:name="Footnote" style:family="paragraph"/>')
        styles.append('<text:notes-configuration text:note-class="footnote" '
                      'text:citation-style-name="Footnote_20_Symbol" '
                      'text:citation-body-style-name="Footnote_20_anchor" style:num-format="1" '
                      'text:start-value="0" text:footnotes-position="page" text:start-numbering-at="document"/>')
        if self.end_form:
            styles.append('<text:notes-configuration text:note-class="endnote" '
                          'text:citation-style-name="Footnote_20_Symbol" '
                          'text:citation-body-style-name="Footnote_20_anchor" '
                          f'style:num-format="{NUM_FORMATS.get(self.end_form, "1")}" text:start-value="0"/>')
        if self.has_ruby:
            styles.append('<style:style style:name="Rubies" style:family="text"><style:text-properties fo:font-size="50%" '
                          'style:font-size-asian="50%" style:font-size-complex="50%"/></style:style>')
        fonts = "".join(f'<style:font-face style:name={quoteattr(f)} svg:font-family={quoteattr(font_family(f))}/>'
                        for f in self.font_faces)
        return (f'<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles {NS_DECL} office:version="1.3">'
                f"<office:font-face-decls>{fonts}</office:font-face-decls>"
                f"<office:styles>{''.join(styles)}</office:styles>"
                f"<office:automatic-styles>{head_styles}{layouts}</office:automatic-styles>"
                f"<office:master-styles>{master}</office:master-styles></office:document-styles>")

    def meta_xml(self, generator):
        props = self.doc.core_properties
        out = [f"<meta:generator>{escape(generator)}</meta:generator>"]
        for tag, value in (("dc:title", props.title), ("meta:initial-creator", props.author),
                           ("dc:creator", props.author), ("dc:subject", props.subject),
                           ("dc:description", props.comments), ("dc:language", props.language)):
            if value and value != "generated by python-docx":  # python-docx's own placeholder
                out.append(f"<{tag}>{escape(clean(value))}</{tag}>")
        return (f'<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta {NS_DECL} office:version="1.3">'
                f"<office:meta>{''.join(out)}</office:meta></office:document-meta>")

    def manifest_xml(self):
        entries = ['<manifest:file-entry manifest:full-path="/" manifest:version="1.3" '
                   f'manifest:media-type="{MIMETYPE}"/>']
        for name in ("content.xml", "styles.xml", "meta.xml"):
            entries.append(f'<manifest:file-entry manifest:full-path="{name}" manifest:media-type="text/xml"/>')
        for name, (_, mtype) in self.files.items():
            if name.startswith("Object "):
                entries.append(f'<manifest:file-entry manifest:full-path="{name.partition("/")[0]}/" '
                               f'manifest:media-type="{FORMULA_TYPE}"/>')
            entries.append(f'<manifest:file-entry manifest:full-path="{name}" manifest:media-type="{mtype}"/>')
        return ('<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest '
                'xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
                + "".join(entries) + "</manifest:manifest>")

    def write(self, out, generator="Konvertum"):
        body = self.joined(self.body())
        styles = self.styles_xml()  # after the text, which decides the styles that are used
        if self.has_ruby:
            for name, align in (("Ru", "distribute-space"), ("RuC", "center")):
                self.auto_xml.append(f'<style:style style:name="{name}" style:family="ruby"><style:ruby-properties '
                                     f'style:ruby-position="above" style:ruby-align="{align}"/></style:style>')
        content = (f'<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content {NS_DECL} office:version="1.3">'
                   "<office:font-face-decls>"
                   + "".join(f'<style:font-face style:name={quoteattr(f)} svg:font-family={quoteattr(font_family(f))}/>'
                             for f in self.font_faces)
                   + f"</office:font-face-decls><office:automatic-styles>{''.join(self.auto_xml)}{self.list_styles_xml()}"
                   f"</office:automatic-styles><office:body><office:text>{body}</office:text></office:body>"
                   "</office:document-content>")
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr(zipfile.ZipInfo("mimetype"), MIMETYPE, zipfile.ZIP_STORED)  # first and uncompressed
            z.writestr("content.xml", content)
            z.writestr("styles.xml", styles)
            z.writestr("meta.xml", self.meta_xml(generator))
            for name, (data, _) in self.files.items():
                z.writestr(name, data, zipfile.ZIP_STORED)  # pictures are compressed already
            z.writestr("META-INF/manifest.xml", self.manifest_xml())


def double_line(b):
    """How thick the two lines of a double border are, and the room between them."""
    return " ".join([pt(max(0.25, int(b.get(W + "sz", "4")) / 8))] * 3)


FIELD_PLACE = "\ue0f0"  # stands for a field while the text around it is written
FIELDS = {"page": '<text:page-number%s text:select-page="current">1</text:page-number>',
          "pages": "<text:page-count%s>1</text:page-count>"}
NUM_FORMATS = {"lowerRoman": "i", "upperRoman": "I", "lowerLetter": "a", "upperLetter": "A"}
PAR_GROUND = "ground"  # the colour behind a paragraph, which has the same name in ODF as that behind letters; see props_xml
PARA_KEYS = {"tabs", PAR_GROUND, "fo:text-align", "fo:margin-top", "fo:margin-bottom", "fo:line-height", "style:line-height-at-least",
             "fo:margin-left", "fo:margin-right", "fo:text-indent", "style:contextual-spacing",
             "fo:keep-with-next", "fo:keep-together", "fo:break-before", "fo:widows", "fo:orphans",
             "fo:border-top", "fo:border-left", "fo:border-bottom", "fo:border-right", "fo:padding-top",
             "fo:padding-left", "fo:padding-bottom", "fo:padding-right", "style:tab-stop-distance",
             "style:border-line-width-top", "style:border-line-width-left", "style:border-line-width-bottom",
             "style:border-line-width-right", "style:writing-mode"}
OFF_VALUES = {"fo:font-weight": "normal", "style:font-weight-asian": "normal", "style:font-weight-complex": "normal",
              "fo:font-style": "normal", "style:font-style-asian": "normal", "style:font-style-complex": "normal",
              "style:text-underline-style": "none", "style:text-line-through-style": "none",
              "style:text-position": "0% 100%", "fo:text-transform": "none", "fo:font-variant": "normal",
              "text:display": "true"}
CONTROL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
SPACES = re.compile("  +")


def clean(value):
    return CONTROL.sub("", value)


def odf_text(value):
    """Text as ODF writes it: runs of spaces as <text:s/>, as XML would otherwise join them."""
    value = escape(clean(value)).replace("\t", "<text:tab/>").replace("\n", "<text:line-break/>")

    def spaces(m):
        n = len(m.group()) - 1
        return " " + (f'<text:s text:c="{n}"/>' if n > 1 else "<text:s/>")
    value = SPACES.sub(spaces, value)
    if value.startswith(" "):
        value = "<text:s/>" + value[1:]
    return value


def is_toc_start(p):
    """True if the paragraph p starts a Word TOC field."""
    for instr in p.iter(W + "instrText"):
        if (instr.text or "").strip().upper().startswith("TOC"):
            return True
    return False


def font_family(name):
    return f"'{name}'" if " " in name else name


def write_odt(doc, out, version=""):
    """Write the Word document doc (made by fb2_to_docx.Converter) as an ODT file out."""
    OdtWriter(doc).write(out, f"Konvertum/{version}" if version else "Konvertum")
