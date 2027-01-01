"""Writes what the book in memory holds beyond FB2 (see book_extras) into a Word document: real lists, looks of text
and paragraphs, comments, headers and footers. The class Converter of fb2_to_docx uses it."""
import copy
import re
from pathlib import Path

import docx
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_UNDERLINE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.parts.comments import CommentsPart
from docx.package import ImageParts
from docx.parts.hdrftr import FooterPart, HeaderPart
from docx.shared import Emu, Pt, RGBColor
from docx.text.run import Run
from lxml import etree

import book_extras as extras
import fb2_bidi

ALIGN = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT, "left": WD_ALIGN_PARAGRAPH.LEFT,
         "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}
UNDERLINES = {"": WD_UNDERLINE.SINGLE, "double": WD_UNDERLINE.DOUBLE, "dotted": WD_UNDERLINE.DOTTED,
              "dashed": WD_UNDERLINE.DASH, "wavy": WD_UNDERLINE.WAVY}
TABS = {"l": "left", "c": "center", "r": "right", "d": "decimal"}
LEADERS = {".": "dot", "-": "hyphen", "_": "underscore"}
FORMATS = {"bullet": "bullet", "decimal": "decimal", "lower-alpha": "lowerLetter", "upper-alpha": "upperLetter",
           "lower-roman": "lowerRoman", "upper-roman": "upperRoman"}
MARKERS = {"#ffff00": "yellow", "#00ff00": "green", "#00ffff": "cyan", "#ff00ff": "magenta", "#0000ff": "blue",
           "#ff0000": "red", "#000080": "darkBlue", "#008080": "darkCyan", "#008000": "darkGreen",
           "#800080": "darkMagenta", "#800000": "darkRed", "#808000": "darkYellow", "#808080": "darkGray",
           "#c0c0c0": "lightGray"}  # the only backgrounds that Word's own marker pen has
LEVEL_INDENT = 360  # twips from one list level to the next


def template(name):
    """A function for a part of python-docx that reads its empty form. python-docx looks for it by way of its folder
    "parts", which the program made by PyInstaller does not have on the disk, so on Linux it would not be found."""
    return classmethod(lambda cls: (Path(docx.__file__).parent / "templates" / name).read_bytes())


CommentsPart._default_comments_xml = template("default-comments.xml")
HeaderPart._default_header_xml = template("default-header.xml")
FooterPart._default_footer_xml = template("default-footer.xml")


class PictureParts(ImageParts):
    """The pictures of a Word document, found by their check code. python-docx itself reads all the pictures again
    for each new one, which takes minutes for a book of comics."""

    def __init__(self, pictures=()):
        super().__init__()
        self.by_code, self.numbers, self.free = {}, set(), 1
        for picture in pictures:
            self.append(picture)

    def append(self, item):
        super().append(item)
        self.by_code.setdefault(item.sha1, item)
        self.numbers.add(item.partname.idx)

    def _get_by_sha1(self, sha1):
        return self.by_code.get(sha1)

    def _next_image_partname(self, ext):
        while self.free in self.numbers:
            self.free += 1
        return PackURI(f"/word/media/image{self.free}.{ext}")


def quick_pictures(doc):
    package = doc.part.package
    package.__dict__["image_parts"] = PictureParts(package.image_parts)  # where python-docx keeps them


class WebAddresses:
    """The web addresses that a part of a Word document links to, each with its number. python-docx looks through all
    of them for each new one."""

    def __init__(self, part):
        self.rels = part.rels
        self.known = {}
        self.free = 1

    def number(self, address):
        if address not in self.known:
            while f"rId{self.free}" in self.rels:
                self.free += 1
            self.known[address] = f"rId{self.free}"
            self.rels.add_relationship(RT.HYPERLINK, address, self.known[address], is_external=True)
        return self.known[address]


THEME_FONTS = {"major": "Cambria", "minor": "Calibri"}  # of headings and of ordinary text


def standard_fonts(doc, chosen=""):
    """Give the new document doc the standard fonts, or the chosen one for both. The template of python-docx has the two the
    other way round."""
    part = doc.part.part_related_by(RT.THEME)
    theme = etree.fromstring(part.blob)
    for kind, name in THEME_FONTS.items():
        theme.find(f".//{{*}}{kind}Font/{{*}}latin").set("typeface", chosen or name)
    part._blob = etree.tostring(theme, encoding="UTF-8", xml_declaration=True, standalone=True)


def element(name, **values):
    el = OxmlElement(f"w:{name}")
    for key, value in values.items():
        el.set(qn(f"w:{key}"), str(value))
    return el


def shading(color):
    return element("shd", val="clear", color="auto", fill=color[1:].upper())


def set_text_look(run, text):
    """Give the run the look text (see book_extras)."""
    look = extras.looks(text)
    if "font-family" in look:
        run.font.name = look["font-family"]
        for side in ("cs", "eastAsia"):
            run._r.rPr.rFonts.set(qn(f"w:{side}"), look["font-family"])
    if "font-variant" in look:
        run.font.small_caps = True
    if "color" in look:
        run.font.color.rgb = RGBColor.from_string(look["color"][1:].upper())
    if "font-size" in look:
        run.font.size = Pt(round(2 * extras.length(look, "font-size")) / 2)
    back = look.get("background-color")
    if back in MARKERS:
        run._r.get_or_add_rPr()._insert_highlight(element("highlight", val=MARKERS[back]))
    if "text-decoration" in look:
        run.font.underline = UNDERLINES[look["text-decoration"][len("underline "):]]
    if "text-transform" in look:
        run.font.all_caps = True
    if "letter-spacing" in look:
        insert_before(run._r.get_or_add_rPr(), element("spacing", val=round(20 * extras.length(look, "letter-spacing"))), (
            "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", *AFTER_RTL))
    if back and back not in MARKERS:  # the schema puts it behind all of the above
        pr = run._r.rPr if run._r.rPr is not None else run._r.get_or_add_rPr()
        after = next((el for el in pr if el.tag in (qn("w:vertAlign"), qn("w:lang"))), None)
        pr.append(shading(back)) if after is None else after.addprevious(shading(back))


def set_heading_look(par, look, placed=False):
    """Give the letters of the heading par the look that extras.heading_letters found. placed: only the letters have the background."""
    if not placed:
        set_ground(par, look)
    marks = {name: look[name] for name in (*extras.OF_HEADINGS[:5], *["background-color"] * bool(placed)) if name in look}
    for run in par.runs if look else ():
        set_text_look(run, extras.css(marks))
        run.bold, run.italic = look.get("font-weight") == "bold", look.get("font-style") == "italic"


KANA = re.compile("[\u3041-\u30ff\uff66-\uff9f]")


def ruby(runs, marks, size, lang):
    """The runs with the marks over them as Word's phonetic guide, in a run of its own. size: of the runs, in points."""
    half = max(2, round(size))  # half points: the marks are half as large as the word
    ruby = element("ruby")
    props = element("rubyPr")
    reading = "".join(t.text or "" for run in marks for t in run.iter(qn("w:t")))
    align = "distributeSpace" if all(extras.CJK.match(char) or char.isspace() for char in reading) else "center"
    for name, value in (("rubyAlign", align), ("hps", half), ("hpsRaise", max(2, round(size * 2 - 2))),
                        ("hpsBaseText", round(size * 2)), ("lid", lang)):
        props.append(element(name, val=value))
    text, word = element("rt"), element("rubyBase")
    text.extend(marks)
    word.extend(runs)
    for run in marks:
        run = Run(run, None)
        run.font.size = Pt(half / 2)
    ruby.extend((props, text, word))
    outer = element("r")
    outer.append(ruby)
    return outer


def set_ground(par, look):
    """Give the paragraph par the background that look, as extras.looks gives it, names."""
    if "background-color" in look:
        insert_before(par._p.get_or_add_pPr(), shading(look["background-color"]), BEFORE_BORDERS[1:] + AFTER_BIDI)


def set_par_look(par, text):
    look = extras.looks(text)
    place = par.paragraph_format
    if "margin-left" in look:
        place.left_indent = Pt(extras.length(look, "margin-left"))
    if "margin-right" in look:
        place.right_indent = Pt(extras.length(look, "margin-right"))
    if "text-indent" in look:
        place.first_line_indent = Pt(extras.length(look, "text-indent"))
    if "margin-top" in look:
        place.space_before = Pt(extras.length(look, "margin-top"))
    if "margin-bottom" in look:
        place.space_after = Pt(extras.length(look, "margin-bottom"))
    if "line-height" in look:
        height = look["line-height"]
        if height == "1pt" and not par.text:  # a paragraph that only shows a line
            above, below = place.space_before, place.space_after
            small_line(par)
            place.space_before, place.space_after = above, below
        elif height.endswith("pt"):  # letters that are higher still have room, as in a line that Word calls "at least" so high
            place.line_spacing = Pt(float(height[:-2]))
            place.line_spacing_rule = WD_LINE_SPACING.EXACTLY if "line-rule" in look else WD_LINE_SPACING.AT_LEAST
        else:
            place.line_spacing = float(height)
    set_ground(par, look)
    stops = extras.tab_stops(look)
    if stops:
        tabs = element("tabs")
        for at, kind, leader in stops:
            tabs.append(element("tab", val=TABS[kind], **{"leader": LEADERS[leader]} if leader else {}, pos=round(at * 20)))
        insert_before(par._p.get_or_add_pPr(), tabs, BEFORE_BORDERS[2:] + AFTER_BIDI)
    sides = extras.frame(text)
    set_borders(par, sides, rooms_of(look))
    if par._p.getparent().tag == qn("w:tc"):
        keep_in_cell(par, sides)
    # "right" names the side of the page; in Word, a paragraph written from right to left starts there by itself.
    if "text-align" in look and not (look["text-align"] == "right" and fb2_bidi.is_rtl(par.text)):
        par.alignment = ALIGN[look["text-align"]]


FRAME_ROOM = 4  # points between the text and the lines at its left and right


def keep_in_cell(par, sides):
    """Move the text of the paragraph par, which has lines on these sides, away from the edges of its table cell: the lines
    stand outside the text, and not every program shows them outside the room of the cell."""
    place = par.paragraph_format
    room = FRAME_ROOM + 1  # with the thickness of the line
    if fb2_bidi.is_rtl(par.text) and ("left" in sides or "right" in sides):  # where Word changes the two sides round
        sides = ("left", "right")
    if "left" in sides:
        left, first = ((value.pt if value is not None else 0) for value in (place.left_indent, place.first_line_indent))
        place.left_indent = Pt(left + max(0, room - left - min(first, 0)))
    if "right" in sides:
        place.right_indent = Pt(max(room, place.right_indent.pt if place.right_indent is not None else 0))


BEFORE_BORDERS = ("shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
                  "autoSpaceDN", "bidi")  # what the schema puts after the borders of a paragraph, with AFTER_BIDI


def rooms_of(look):
    return [round(float(part)) for part in look.get("border-room", "1 1").split()]


def set_borders(par, sides, rooms=(1, 1)):
    """Draw a line on these sides of the paragraph par: {side: line, as extras.frame gives it}. rooms: points between the text and the
    lines over it, under it and, if that is told, at its left."""
    places = {"top": rooms[0], "bottom": rooms[1], "left": rooms[2] if len(rooms) > 2 else FRAME_ROOM, "right": FRAME_ROOM}
    if not sides:
        return
    borders = element("pBdr")
    for side in extras.SIDES:
        if side in sides:
            kind, size, colour = extras.line_parts(sides[side])
            borders.append(element(side, val=EDGE_KINDS[kind], sz=max(2, min(round(size * 8), 96)),
                                   space=min(places[side], 31),
                                   color="auto" if colour == "#000000" else colour[1:].upper()))
    insert_before(par._p.get_or_add_pPr(), borders, BEFORE_BORDERS + AFTER_BIDI)


def no_line(par):
    """Without the line that the style of the book's title has under it."""
    borders = element("pBdr")
    borders.append(element("bottom", val="nil"))
    insert_before(par._p.get_or_add_pPr(), borders, BEFORE_BORDERS + AFTER_BIDI)


# ---------- pictures beside the text ----------
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
GAP = 114300  # between the picture and the text beside it, as Word has it: 9 points
MIDDLE_ANCHOR = """<wp:anchor xmlns:wp="%s" distT="0" distB="0" distL="%d" distR="%d" simplePos="0" relativeHeight="%d"
 behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"><wp:simplePos x="0" y="0"/><wp:positionH
 relativeFrom="column"><wp:align>%s</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>%d</wp:posOffset>
</wp:positionV><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/></wp:anchor>"""


def stand_beside(inline, side, number, top=0):
    """Make the picture inline, which stands in the line, stand at the side of the paragraph, whose text flows round it;
    top is how far below the beginning of the paragraph, in EMU."""
    anchor = parse_xml(MIDDLE_ANCHOR % (WP, GAP, GAP, 1024 + number, side, top))
    take_place(inline, anchor)


def take_place(inline, anchor):
    """Move the picture inline to the anchor."""
    before = anchor.find("{%s}effectExtent" % WP)
    for child in list(inline):
        if child.tag == "{%s}extent" % WP:
            before.addprevious(child)
        elif child.tag != before.tag:
            anchor.append(child)
    inline.getparent().replace(inline, anchor)


def lower(run, points):
    """Let the picture in the run reach some points below the line of text, as those of formulas do."""
    insert_before(run._r.get_or_add_rPr(), element("position", val=str(-round(points * 2))),
                  ("sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign") + AFTER_RTL)


# ---------- text written from right to left ----------
AFTER_BIDI = ("adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
              "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
              "pPrChange")
AFTER_RTL = ("cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange")


def insert_before(parent, new, names):
    """Put new into parent at the place that the schema gives it: before the first child with one of the names."""
    names = {qn(f"w:{name}") for name in names}
    after = next((el for el in parent if el.tag in names), None)
    parent.append(new) if after is None else after.addprevious(new)


def set_directions(doc, notes, rtl_book):
    """Mark the paragraphs, the parts of the text, the tables and the pages that run from right to left. notes: the
    elements that hold the footnotes and the endnotes."""
    body = doc.element.body
    lang = (doc.core_properties.language or "") if rtl_book else ""
    for part in (body, *notes):
        for p in part.iter(qn("w:p")):
            text = "".join(t.text or "" for t in p.iter(qn("w:t")))
            style = p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
            contents = style is not None and style.get(qn("w:val")) == "TOCHeading"  # stands over the lines below it
            rtl = fb2_bidi.is_rtl(text, rtl_book) or contents and rtl_book
            if not text and p.getparent() is body and p.find(f"{qn('w:pPr')}/{qn('w:jc')}") is not None:
                rtl = False  # a picture: its sides are those of the page
            if rtl:
                insert_before(p.get_or_add_pPr(), element("bidi"), AFTER_BIDI)
            if rtl or fb2_bidi.RTL.search(text):
                mark_runs(p, rtl)
    if not rtl_book:
        return
    for props in body.iter(qn("w:tblPr")):
        insert_before(props, element("bidiVisual"), (
            "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd",
            "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange"))
    for section in body.iter(qn("w:sectPr")):
        insert_before(section, element("bidi"), ("rtlGutter", "docGrid", "printerSettings", "sectPrChange"))
    for mark in doc.styles.element.xpath("w:docDefaults/w:rPrDefault/w:rPr/w:lang") if lang else ():
        mark.set(qn("w:bidi"), lang)


def mark_runs(p, rtl):
    """Cut the runs of the paragraph p where the direction changes, and mark those from right to left. Word takes
    the look of such a run from properties of their own (bCs, iCs, szCs)."""
    runs = list(p.iter(qn("w:r")))
    text = "".join(t.text or "" for r in runs for t in r if t.tag == qn("w:t"))
    kinds = [kind != "L" and (rtl or kind == "R") for kind in fb2_bidi.resolved(text, rtl)]
    at, last = 0, rtl
    for r in runs:
        pieces = []  # (from right to left, [children of the run])
        for child in list(r):
            if child.tag == qn("w:rPr"):
                continue
            if child.tag != qn("w:t") or not child.text:
                if not pieces:
                    pieces.append((last, []))
                pieces[-1][1].append(child)
                continue
            words, start = child.text, 0
            here = kinds[at:at + len(words)]
            at += len(words)
            for n in range(1, len(words) + 1):
                if n < len(words) and here[n] == here[start]:
                    continue
                last = here[start]
                new = copy.copy(child)
                new.text = words[start:n]
                new.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                if not pieces or pieces[-1][0] != last:
                    pieces.append((last, []))
                pieces[-1][1].append(new)
                start = n
        props = r.find(qn("w:rPr"))
        for child in list(r):
            if child is not props:
                r.remove(child)
        before = r  # the first piece stays in r, each further one goes into a new run after the one before it
        for n, (right, children) in enumerate(pieces):
            run = r
            if n:
                run = OxmlElement("w:r")
                if props is not None:
                    run.append(copy.deepcopy(props))
                before.addnext(run)
            before = run
            for child in children:
                run.append(child)
        for run, (right, _) in zip([r, *following(r, len(pieces) - 1)], pieces):
            if right:
                mark_run(run)


def following(el, count):
    found = []
    for _ in range(count):
        el = el.getnext()
        found.append(el)
    return found


def mark_run(run):
    props = run.get_or_add_rPr()
    for name in ("b", "i"):
        there = props.find(qn(f"w:{name}"))
        if there is not None:
            twin = element(f"{name}Cs")
            for key, value in there.attrib.items():
                twin.set(key, value)
            there.addnext(twin)
    size = props.find(qn("w:sz"))
    if size is not None and props.find(qn("w:szCs")) is None:
        size.addnext(element("szCs", val=size.get(qn("w:val"))))
    fonts = props.find(qn("w:rFonts"))
    if fonts is not None and fonts.get(qn("w:ascii")) and not fonts.get(qn("w:cs")):
        fonts.set(qn("w:cs"), fonts.get(qn("w:ascii")))
    insert_before(props, element("rtl"), AFTER_RTL)


class Lists:
    """Real Word lists. Each list of the book gets a list definition; where its numbers do not simply go on, a
    second "w:num" that starts with the right number."""

    def __init__(self, doc):
        self.doc = doc
        self.numbering = None
        self.lists = {}  # name of the list -> [its definition, {level: kind and sign}, the number of its w:num]
        self.counter = extras.Counter()
        self.last_abstract = self.last_num = 0
        self.items = doc.list_items = {}  # the paragraph (its <w:p>) -> its Item, for the ODT and RTF writers

    def start(self):
        self.numbering = self.doc.part.numbering_part.element
        for el in self.numbering:
            if el.tag == qn("w:abstractNum"):
                self.last_abstract = max(self.last_abstract, int(el.get(qn("w:abstractNumId"))))
            elif el.tag == qn("w:num"):
                self.last_num = max(self.last_num, int(el.get(qn("w:numId"))))
        self.first_num = next((el for el in self.numbering if el.tag == qn("w:num")), None)

    def put(self, par, item):
        """Make the paragraph par the item of a list."""
        self.items[par._p] = item
        if item.kind != "more":
            if self.numbering is None:
                self.start()
            sort = (item.kind, item.sign)
            known = self.lists.get(item.name)
            if known is None or known[1].get(item.level, sort) != sort:
                known = self.lists[item.name] = self.define()
                self.counter.reached.pop(item.name, None)
            if item.level not in known[1]:
                known[1][item.level] = sort
                for level in range(len(known[0]) - 1, item.level + 1):
                    known[0].append(element("lvl", ilvl=level))
                    self.set_level(known[0][-1], extras.Item("bullet", level))
                self.set_level(known[0][1 + item.level], item)
            before = {level: n for level, n in self.counter.reached.get(item.name, {}).items() if level < item.level}
            if not self.counter.goes_on(item):
                known[2] = self.number(known[0], {**{level: n + 1 for level, n in before.items()},
                                                  item.level: item.number})
            props = par._p.get_or_add_pPr()
            num = props.get_or_add_numPr()
            num.get_or_add_ilvl().val = item.level
            num.get_or_add_numId().val = known[2]
        left = LEVEL_INDENT * (item.level + 1)
        par.paragraph_format.left_indent = Pt(left / 20)
        if item.kind != "more":
            par.paragraph_format.first_line_indent = Pt(-LEVEL_INDENT / 20)

    def define(self):
        self.last_abstract += 1
        abstract = element("abstractNum", abstractNumId=self.last_abstract)
        abstract.append(element("multiLevelType", val="hybridMultilevel"))
        if self.first_num is None:
            self.numbering.append(abstract)
        else:  # the schema wants every definition before the first w:num
            self.first_num.addprevious(abstract)
        return [abstract, {}, self.number(abstract)]

    def set_level(self, lvl, item):
        lvl[:] = [element("start", val=1), element("numFmt", val=FORMATS[item.kind]),
                  element("lvlText", val="•" if item.kind == "bullet" else f"%{item.level + 1}{item.sign}"),
                  element("lvlJc", val="left"), element("pPr")]
        lvl[-1].append(element("ind", left=LEVEL_INDENT * (item.level + 1), hanging=LEVEL_INDENT))

    def number(self, abstract, starts=None):
        self.last_num += 1
        num = element("num", numId=self.last_num)
        num.append(element("abstractNumId", val=abstract.get(qn("w:abstractNumId"))))
        for level, start in sorted((starts or {}).items()):
            num.append(element("lvlOverride", ilvl=level))
            num[-1].append(element("startOverride", val=start))
        self.numbering.append(num)
        return self.last_num


class Comments:
    """Comments in the margin. Their places are written with the text, their texts at the end."""

    def __init__(self, doc, root):
        self.doc = doc
        self.texts = extras.comments_of(root)
        self.marks = {}  # number of the comment -> {"start", "end", "": the mark in the document}

    def place(self, par, el):
        number, at = el.get("number"), el.get("at")
        if number not in self.texts or at in self.marks.setdefault(number, {}):
            return
        if at in ("start", "end"):
            mark = element("commentRange" + at.capitalize(), id=number)
        else:
            at = ""
            mark = OxmlElement("w:r")
            mark.append(element("commentReference", id=number))
        self.marks[number][at] = mark
        par._p.append(mark)

    def finish(self):
        for number, marks in self.marks.items():
            if "" not in marks:
                last = marks.get("end", marks.get("start"))
                marks[""] = OxmlElement("w:r")
                marks[""].append(element("commentReference", id=number))
                last.addnext(marks[""])
            if ("start" in marks) != ("end" in marks):  # one of them stood in text that was left out
                mark = marks.get("start", marks.get("end"))
                mark.getparent().remove(mark)
            author, date, lines = self.texts[number]
            note = element("comment", id=number, author=author,
                           initials="".join(word[0] for word in author.split()[:3]))
            if date:
                note.set(qn("w:date"), date)
            for line in lines:
                p = OxmlElement("w:p")
                p.append(OxmlElement("w:r"))
                p[0].append(OxmlElement("w:t"))
                p[0][0].text = line
                p[0][0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                note.append(p)
            self.doc.part._comments_part.element.append(note)


EDGE_KINDS = {"single": "single", "double": "double", "dotted": "dotted", "dashed": "dashed", "ridge": "threeDEmboss", "groove": "threeDEngrave",
              "none": "nil"}


def set_cell_lines(cell, cell_el):
    """Draw the lines of the table cell that the element cell_el says, and put its text in the middle or at the bottom."""
    props = cell._tc.get_or_add_tcPr()
    sides = extras.edges(cell_el)
    if sides:
        borders = element("tcBorders")
        for side, (kind, size, colour) in sides.items():
            borders.append(element(side, val=EDGE_KINDS[kind], **({} if kind == "none" else {
                "sz": max(2, round(size * 8)), "space": 0, "color": "auto" if colour == "#000000" else colour[1:].upper()})))
        insert_before(props, borders, ("shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"))
    place = cell_el.get(extras.VALIGN)
    if place in ("center", "bottom"):
        insert_before(props, element("vAlign", val=place), ("hideMark",))


def set_table_shape(table, el, count, room):
    """Give the table of the document the widths of its columns, the heights of its rows and the place on the page that the
    table el of the book says. room: the width of the text in points."""
    widths = extras.columns_of(el, count, room)
    if widths:
        table.autofit = False
        for col, width in zip(table._tbl.tblGrid.gridCol_lst, widths):
            col.w = Pt(width)
        for tr in table._tbl.tr_lst:
            at = 0
            for tc in tr.tc_lst:
                span = tc.grid_span
                tc.width = Pt(sum(widths[at:at + span]))
                at += span
        width = table._tbl.tblPr.find(qn("w:tblW"))
        if width is not None:
            width.set(qn("w:type"), "dxa")
            width.set(qn("w:w"), str(round(20 * sum(widths))))
    place = extras.table_place(el)
    if place:
        table.alignment = {"center": WD_TABLE_ALIGNMENT.CENTER, "right": WD_TABLE_ALIGNMENT.RIGHT}[place]
    inside = extras.table_indent(el)
    if inside is not None:
        insert_before(table._tbl.tblPr, element("tblInd", w=round(20 * inside), type="dxa"), (
            "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange"))
    room = el.get(extras.INSET) or ""
    if extras.POINTS.match(room):
        sides = element("tblCellMar")
        sides.extend(element(side, w=round(20 * float(room[:-2])), type="dxa") for side in ("left", "right"))
        insert_before(table._tbl.tblPr, sides, ("tblLook", "tblCaption", "tblDescription", "tblPrChange"))
        from docx.text.paragraph import Paragraph
        for p in table._tbl.xpath("./w:tr/w:tc/w:p[not(w:r)]"):  # an empty cell must not make its row higher
            if p.find(qn("w:pPr")) is None:
                small_line(Paragraph(p, None))
    for tr, row in zip(table._tbl.tr_lst, (row for row in el if extras.is_row(row))):
        height = extras.row_height(row)
        if height:
            if room and height < 200:  # which a PDF file has; there the row stands on one page
                tr.get_or_add_trPr().append(element("cantSplit"))
            tr.get_or_add_trPr().append(element("trHeight", val=round(20 * height)))


def end_part(sect_pr, new_page, small=False):
    """End the part of the document that sect_pr, the last element of its text, describes. A new one begins, on a new page
    or on the same one. small: a paragraph that is only needed for this takes no room. False if nothing stands before it."""
    last = sect_pr.getprevious()
    if last is None:
        return False
    if last.tag != qn("w:p") or last.pPr is not None and last.pPr.find(qn("w:sectPr")) is not None or \
            small and last.pPr is not None and last.pPr.find(qn("w:pageBreakBefore")) is not None and last.find(qn("w:r")) is None:
        last = OxmlElement("w:p")  # the last condition is for LibreOffice, which else loses an empty page
        sect_pr.addprevious(last)
        if small:
            from docx.text.paragraph import Paragraph
            small_line(Paragraph(last, None))
    for br in last.xpath("./w:r/w:br[@w:type='page']") if new_page else ():
        if not any(t.text for t in last.iter(qn("w:t"))):  # the new part begins on a new page anyway
            br.getparent().getparent().remove(br.getparent())
    last.get_or_add_pPr().append(copy.deepcopy(sect_pr))
    for kind in sect_pr.findall(qn("w:type")):
        sect_pr.remove(kind)
    insert_before(sect_pr, element("type", val="nextPage" if new_page else "continuous"), (
        "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols"))
    return True


AFTER_COLUMNS = ("formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
                 "printerSettings", "sectPrChange")


def set_endnotes(doc, root, parts, forms):
    """Say where the endnotes of the document stand and how each part numbers its own. parts: as add_heads has it; forms:
    {number of a section, counted from 1: how its endnotes are numbered}, for those that have some."""
    whole = doc.settings.element.find(qn("w:endnotePr"))
    if whole is None:
        return
    pages = extras.pages_of(root)
    usual = whole.find(qn("w:numFmt"))
    usual = usual.get(qn("w:val")) if usual is not None else None
    said = [pages.get(part, extras.Pages()).notes.split() for part in parts]
    at_end = any("end" in words for words in said)
    if at_end:
        whole.insert(0, element("pos", val="sectEnd"))
    for n, (section, words) in enumerate(zip(doc.sections, said), 1):
        form = forms.get(n, usual)
        props = element("endnotePr")
        if form != usual:
            props.append(element("numFmt", val=form))
        if "again" in words:
            props.append(element("numRestart", val="eachSect"))
        if len(props):
            insert_before(section._sectPr, props, BEFORE_TYPE)
        if at_end and "end" not in words and n < len(said):  # they wait for the end of a later part
            insert_before(section._sectPr, element("noEndnote"), AFTER_COLUMNS[AFTER_COLUMNS.index("noEndnote") + 1:])


BEFORE_TYPE = ("type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", *AFTER_COLUMNS)


def border_element(border, section, heads):
    """The lines round the pages of a section with these heads ("header", "footer"). Word takes no more than 31 points
    between them and the text, or the edge of the page: the nearer of the two is said."""
    paper = extras.Paper(*(size.pt for size in (
        section.page_width, section.page_height, section.left_margin, section.right_margin, section.top_margin,
        section.bottom_margin, section.header_distance, section.footer_distance)))
    away = border.box(paper, heads)
    near = border._replace(base="text", room=(0,) * 4).box(paper, heads)
    inside = tuple(edge + 1 - room for edge, room in zip(near, away))
    worst = {base: max(room for side, room in zip(("left", "top", "right", "bottom"), rooms) if side in border.sides)
             for base, rooms in (("page", away), ("text", inside))}
    base = border.base if worst[border.base] <= 31 else min(worst, key=worst.get)
    border = border._replace(base=base, room=away if base == "page" else inside)
    said = element("pgBorders", offsetFrom=border.base,
                   **{"display": {"first": "firstPage", "others": "notFirstPage"}[border.show]} if border.show != "all" else {})
    for side, room in zip(("left", "top", "right", "bottom"), border.room):
        if side in border.sides:
            kind, size, colour = extras.line_parts(border.sides[side])
            said.append(element(side, val=EDGE_KINDS[kind], sz=max(2, min(round(size * 8), 96)), space=max(0, min(round(room), 31)),
                                color="auto" if colour == "#000000" else colour[1:].upper()))
    said[:] = sorted(said, key=lambda el: extras.SIDES.index(el.tag.rsplit("}", 1)[-1]))
    return said


def free_anchor(inline, logo, number, room, page_height):
    """Make the picture inline, which stands in the line, stand where the extras.Logo of a header or footer says. room:
    the width of the text; page_height; both in points."""
    width, height = inline.extent.cx, inline.extent.cy
    if logo.side == "center" and not logo.x:
        across = "<wp:align>center</wp:align>"
    else:
        middle = (Pt(room) - width) // 2
        start = {"left": 0, "center": middle, "right": Pt(room) - width}[logo.side] + Pt(logo.x)
        across = f"<wp:posOffset>{int(start)}</wp:posOffset>"
    down = int(Pt(page_height) - Pt(logo.y) - height if logo.base == "bottom" else Pt(logo.y))
    gap = GAP if logo.wrap == "square" else 0
    anchor = parse_xml(
        f'<wp:anchor xmlns:wp="{WP}" distT="0" distB="0" distL="{gap}" distR="{gap}" simplePos="0" relativeHeight="{number}" '
        f'behindDoc="{int(not logo.wrap)}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="margin">{across}</wp:positionH><wp:positionV relativeFrom='
        f'"{"paragraph" if logo.base == "par" else "page"}"><wp:posOffset>{down}</wp:posOffset></wp:positionV>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        + {"square": '<wp:wrapSquare wrapText="bothSides"/>', "line": "<wp:wrapTopAndBottom/>"}.get(logo.wrap, "<wp:wrapNone/>")
        + "</wp:anchor>")
    take_place(inline, anchor)


LINE_MARKS = {"strong": "bold", "emphasis": "italic", "strikethrough": "strike", "sup": "superscript", "sub": "subscript"}


def set_marks(run, piece):
    """Give the run the look of a piece of a header or footer (extras.Words or extras.Field)."""
    names, look = extras.marks_of(piece)
    for name in names:
        if name == "code":
            run.font.name = "Courier New"
        else:
            setattr(run.font, LINE_MARKS[name], True)
    if look:
        set_text_look(run, look)


def set_head_look(par, piece, room):
    """Give the paragraph par of a header or footer the look that extras.head_look made. room: the width of its text."""
    look = extras.looks(piece[1])
    if "background-color" in look:
        insert_before(par._p.get_or_add_pPr(), element("shd", val="clear", color="auto", fill=look["background-color"][1:].upper()),
                      BEFORE_BORDERS[1:] + AFTER_BIDI)
    set_borders(par, extras.frame(piece[1]), rooms_of(look))
    place = par.paragraph_format
    if "line-height" in look and look["line-height"].endswith("pt"):  # from a PDF file, which tells the whole room
        place.space_before, place.space_after = Pt(extras.length(look, "margin-top")), Pt(0)
        place.line_spacing, place.line_spacing_rule = Pt(extras.length(look, "line-height")), WD_LINE_SPACING.AT_LEAST
    for name, side in (("margin-left", "left_indent"), ("margin-right", "right_indent"), ("text-indent", "first_line_indent")):
        if name in look:
            setattr(place, side, Pt(extras.length(look, name)))
    stops = extras.head_stops(piece, room)
    if stops:
        tabs = element("tabs")
        places = {round(at * 20): (kind, leader) for at, kind, leader in stops}
        for at in sorted({4680, 9360, *places}):  # the first two are those of the style Header
            kind, leader = places.get(at, (None, ""))
            tabs.append(element("tab", val=TABS[kind] if kind else "clear", **{"leader": LEADERS[leader]} if leader else {}, pos=at))
        insert_before(par._p.get_or_add_pPr(), tabs, BEFORE_BORDERS[2:] + AFTER_BIDI)


def small_line(par, height=1):
    """Make the paragraph par, which Word wants after a table, as low as it can be, or just so many points high."""
    par.paragraph_format.space_before = par.paragraph_format.space_after = Pt(0)
    par.paragraph_format.line_spacing = Pt(max(1, height))
    par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    look = par._p.get_or_add_pPr()
    for props in look.findall(qn("w:rPr")):
        look.remove(props)
    props = element("rPr")
    props.append(element("sz", val=2))
    insert_before(look, props, ("sectPr", "pPrChange"))


def even_spaces(doc):
    """Tabs and spaces between words in small print are as small as these, as they would make their lines higher."""
    heads = [rel.target_part.element for rel in doc.part.rels.values() if rel.reltype.endswith(("/header", "/footer"))]
    for root in (doc.element.body, *heads):
        for par in root.iter(qn("w:p")):
            runs, last, waiting = par.findall(qn("w:r")), None, []
            if len(runs) < 2 and (not runs or (runs[0].text or "x").strip()):
                continue
            for run in runs:
                size = run.find(qn("w:rPr") + "/" + qn("w:sz"))
                if size is None and not (run.text or "x").strip():
                    waiting.append(run)
                    continue
                last = size.get(qn("w:val")) if size is not None else None
                for space in waiting:
                    give_size(space, last)
                waiting = []
            line = par.find(qn("w:pPr") + "/" + qn("w:spacing"))
            if waiting and len(waiting) == len(runs) and line is not None and line.get(qn("w:lineRule")) == "atLeast":
                last = min(24, max(2, int(line.get(qn("w:line"))) // 12))
            for space in waiting:
                give_size(space, last)


def give_size(run, size):
    """Give the letters of the run, which says nothing of it, this size in half points, if there is one."""
    if size is not None:
        insert_before(run.get_or_add_rPr(), element("sz", val=size), ("szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign") + AFTER_RTL)


def begins_page(sect_pr):
    """True if only lines and pictures that stand behind the text come after the last new page of the document."""
    last = sect_pr.getprevious()
    while last is not None and last.tag == qn("w:p") and not last.xpath(".//w:t | .//wp:inline | .//w:tab | .//w:br"):
        look = last.pPr
        if look is not None and look.find(qn("w:sectPr")) is not None:
            kind = sect_pr.find(qn("w:type"))
            return kind is None or kind.get(qn("w:val")) != "continuous"
        if look is not None and look.find(qn("w:pageBreakBefore")) is not None:
            return True
        last = last.getprevious()
    return False


def add_heads(doc, root, parts=(1,), picture=None, table=None):
    """Write the headers and footers of the book root into the document. parts: the number of the part of the book that each
    section of the document holds. picture(run, logo, part, width, height): puts the picture of an extras.Logo into the run
    in that part of the file, not wider or higher than these, and returns it. table(element, holder, room, write): puts a
    table into the holder, a header, a footer or a cell; write(cell, element) writes the content of its cells."""
    from fb2_to_docx import web_address
    pictures, placed = 0, root.get(extras.PLACED)
    addresses = {}  # a header or footer -> its WebAddresses
    used = set()  # those that a section takes over from the one before it, if it says nothing about them
    every = extras.heads_of(root)
    numbers, papers = extras.pages_of(root), extras.papers(root)
    two_sided, last = any(page == "even" for _, _, page, _ in every), None
    for section, part in zip(doc.sections, parts):
        heads = [head[1:] for head in every if head[0] == part]
        pages = numbers.get(part, extras.Pages())
        if pages.format or pages.start is not None:
            said = element("pgNumType", **{"fmt": pages.format} if pages.format else {},
                           **{"start": pages.start} if pages.start is not None else {})
            insert_before(section._sectPr, said, ("cols", *AFTER_COLUMNS))
        if part in papers:
            paper = papers[part]
            for name, size in zip(("page_width", "page_height", "left_margin", "right_margin", "top_margin", "bottom_margin",
                                   "header_distance", "footer_distance"), paper):
                setattr(section, name, Pt(size))
            section.orientation = WD_ORIENT.LANDSCAPE if paper.width > paper.height else WD_ORIENT.PORTRAIT
        elif pages.turned:
            section.page_width, section.page_height = section.page_height, section.page_width
            section.orientation = WD_ORIENT.LANDSCAPE
        border = extras.Border.read(pages.border)
        if border:
            insert_before(section._sectPr, border_element(border, section, {kind for kind, _, lines in heads if lines}),
                          ("lnNumType", "pgNumType", "cols", *AFTER_COLUMNS))
        if pages.columns:
            columns = section._sectPr.find(qn("w:cols"))
            if columns is None:
                columns = element("cols")
                insert_before(section._sectPr, columns, AFTER_COLUMNS)
            columns.set(qn("w:num"), pages.columns)
            columns.set(qn("w:space"), str(20 * int(pages.gap or 0) or 708))
        kind = section._sectPr.find(qn("w:type"))
        if pages.side and kind is not None and kind.get(qn("w:val")) == "nextPage":
            kind.set(qn("w:val"), pages.side + "Page")
        same = placed and last == (heads, papers.get(part)) and pages.start is None and kind is not None and kind.get(qn("w:val")) == "continuous"
        last = heads, papers.get(part)  # a part that only has other columns goes on with the headers and footers
        found = {(kind, page) for kind, page, _ in heads}
        if two_sided and not any(page == "even" for _, page in found):  # which Word has in all parts or in none
            heads += [(kind, "even", lines) for kind, page, lines in heads if page == "default"]
            found = {(kind, page) for kind, page, _ in heads}
        for kind, page, lines in heads + [(kind, page, []) for kind, page in sorted(used - found)
                                          if page != "first" or any(page == "first" for _, page in found)]:
            used.add((kind, page))
            if page == "first":
                section.different_first_page_header_footer = True
            elif page == "even":
                doc.settings.odd_and_even_pages_header_footer = True
            holder = getattr(section, {"default": "", "first": "first_page_", "even": "even_page_"}[page] + kind)
            if not same:
                holder.is_linked_to_previous = False
            side = {"header": "top_margin", "footer": "bottom_margin"}[kind]
            need = extras.logo_room(lines, kind, Emu(section.page_height).pt, Emu(getattr(section, kind + "_distance")).pt)
            if need and need + 6 > Emu(getattr(section, side)).pt:  # the text keeps clear of them
                setattr(section, side, Pt(need + 6))
            room = section.page_width - section.left_margin - section.right_margin
            if same:
                continue
            beside = extras.logo_indents(lines, kind, Emu(getattr(section, kind + "_distance")).pt, Emu(room).pt)
            logos = any(isinstance(piece, extras.Logo) for piece in extras.pieces_in(lines))

            def write(into, lines, wide, beside=()):
                """Write the lines into the header, footer or table cell, which is so wide."""
                nonlocal pictures
                par = into.paragraphs[0]  # that it has from the beginning
                if not lines and placed:
                    small_line(par)  # the text may come near the edge of the paper, as on a cover
                free = True
                for n, (align, pieces) in enumerate(lines):
                    inner = next((piece[1] for piece in pieces if isinstance(piece, tuple) and piece[0] == "table"), None)
                    if inner is not None and table is not None:
                        if free:
                            par._p.getparent().remove(par._p)
                        elif into._element[-1].tag == qn("w:tbl"):
                            small_line(into.add_paragraph())  # two tables would become one
                        table(inner, into, wide, lambda cell, el: write(
                            cell, [extras.read_line(line) for line in el.iterfind(extras.LINE)], cell.width or wide))
                        free = False
                        continue
                    par = par if free else into.add_paragraph()
                    free = False
                    if align in ALIGN:
                        par.alignment = ALIGN[align]
                    if logos or into is not holder:
                        par.paragraph_format.space_after = Pt(0)
                    pictures += write_line(par, pieces, wide)
                    for side, size in zip(("left_indent", "right_indent"), beside[n] if beside else ()):
                        if size > 0:
                            setattr(par.paragraph_format, side, Pt(size))
                if placed and lines and not free and all(isinstance(piece, extras.Logo) and piece.side for _, pieces in lines for piece in pieces):
                    small_line(par)  # only pictures that stand elsewhere on the page
                if into._element[-1].tag == qn("w:tbl"):
                    small_line(into.add_paragraph())

            def write_line(par, pieces, wide):
                """Write the pieces of a line into the paragraph; returns how many pictures that stand by themselves it has."""
                count = 0
                if placed and any("\t" in piece for piece in pieces if isinstance(piece, str)):
                    stops = par.paragraph_format.tab_stops
                    for stop in par.style.paragraph_format.tab_stops if par.style is not None else ():
                        stops.add_tab_stop(stop.position, WD_TAB_ALIGNMENT.CLEAR)
                    if any("\t\t" in piece for piece in pieces if isinstance(piece, str)):  # nothing stands in the middle
                        pieces = [extras.marked(piece.replace("\t\t", "\t"), getattr(piece, "marks", ())) if isinstance(piece, str) else piece for piece in pieces]
                    else:
                        stops.add_tab_stop(int(wide / 2), WD_TAB_ALIGNMENT.CENTER)
                    look = next((piece[1] for piece in pieces if not isinstance(piece, str) and piece[0] == "frame"), "")
                    narrower = re.search(r"margin-right:(\d+(?:\.\d+)?)pt", look)  # the line, and the one under it, end before the text does
                    stops.add_tab_stop(int(wide - Pt(float(narrower[1]) if narrower else 0)), WD_TAB_ALIGNMENT.RIGHT)
                for piece in pieces:
                    if isinstance(piece, str):
                        run = par.add_run(piece)
                        set_marks(run, piece)
                        address = web_address(extras.link_of(piece)) if extras.link_of(piece) else ""
                        if address:
                            if holder.part not in addresses:
                                addresses[holder.part] = WebAddresses(holder.part)
                            link = element("hyperlink", history="1")
                            link.set(qn("r:id"), addresses[holder.part].number(address))
                            par._p.append(link)
                            link.append(run._r)
                    elif piece[0] == "frame":
                        set_head_look(par, piece, Emu(wide).pt)
                    elif isinstance(piece, extras.Logo):
                        most = (section.page_width, section.page_height) if piece.side else (wide, int(section.page_height * 0.3))
                        shown = picture and picture(par.add_run(), piece, holder.part, *most)
                        if shown is not None and piece.side:
                            count += 1
                            free_anchor(shown._inline, piece, pictures + count, Emu(room).pt, Emu(section.page_height).pt)
                    else:
                        field = element("fldSimple", instr=f" {extras.field_of(piece)} ")
                        run = par.add_run("1")
                        set_marks(run, piece)
                        field.append(run._r)
                        par._p.append(field)
                return count
            write(holder, lines, room, beside)


def without_label(p):
    """A copy of the paragraph p without the bullet or number at its start."""
    p = copy.deepcopy(p)
    extras.take_label(p)
    return p
