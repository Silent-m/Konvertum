"""OpenDocument text (.odt) to FictionBook 2 (.fb2).

Reads the own format of LibreOffice Writer and OpenOffice, which Word and Google Docs can also save:
headings become chapters, footnotes and endnotes become FB2 notes, and bold, italic, underlined,
struck-out, raised and lowered text, links, lists, quotes, tables with joined cells and pictures are
kept. The title, authors, language, description and keywords come from the document's properties.
A table of contents made by the word processor is left out, because the converted book makes its
own. The page is built as for a web page and read in the same way (see html_to_fb2).
"""
import copy
import io
import posixpath
import re
import zipfile
from pathlib import Path
from urllib.parse import unquote

from lxml import etree
from lxml import html as lxml_html

import book_extras as extras
import fb2_bidi
import fb2_cancel
import fb2_changes
import symbol_fonts
from epub_to_fb2 import BESIDE, FIGURE, FRAME, ITEM, MARK, SHOWN, draw_lines

from html_to_fb2 import EPUB_NS, MAX_PICTURE_SIZE, DocumentError, Pictures, looks_like_names, page_book, split_names, tidy
from zip_limits import OFFICE_MARKS, ElementBudget, ZipTooLarge, check_elements, is_number, open_zip

MAX_PART_SIZE = 256 * 1024 * 1024  # content.xml, styles.xml or one picture, unpacked
MAX_TOTAL_SIZE = 1024 * 1024 * 1024  # everything in the file, unpacked
MAX_RATIO = 200  # unpacked size over packed size of one part: more is a zip bomb
OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
LOEXT = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"
XLINK = "http://www.w3.org/1999/xlink"
DC = "http://purl.org/dc/elements/1.1/"
SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
META = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0"
MIMETYPES = ("application/vnd.oasis.opendocument.text", "application/vnd.oasis.opendocument.text-template")
HEADING_STYLE = re.compile(r"^(?:heading|заголовок|überschrift|titre|título|titolo|nagłówek)\s*(\d)$", re.I)
TITLE_STYLE = re.compile(r"^(?:title|название|заголовок|titel|titre|título|titolo|tytuł)$", re.I)
SUBTITLE_STYLE = re.compile(r"^(?:(?:section )?subtitle|подзаголовок|untertitel|sous-titre)$", re.I)
# The program's own styles for poems (see BOOK_STYLES in fb2_to_docx), so that poems come back as poems.
POEM_STYLES = {"verse": ("verse", False), "verse quote": ("verse", True), "poem title": ("poemtitle",),
               "text author": ("textauthor",)}
QUOTE_STYLE = re.compile(r"quot|epigraph|цитата|эпиграф|zitat|citation", re.I)
SKIPPED = {"table-of-content", "sequence-decls", "variable-decls", "user-field-decls",
           "tracked-changes", "soft-page-break", "bookmark-end", "reference-mark-end", "annotation",
           "annotation-end", "change", "change-start", "change-end", "toc-mark", "alphabetical-index-mark",
           "page-number", "page-count", "page-variable-get", "page-continuation", "forms", "dde-connection-decls",
           "note-citation", "number", "ruby-text", "hidden-text", "script", "execute-macro"}
MATHML = "http://www.w3.org/1998/Math/MathML"
NUMBER_KINDS = {"a": "lower-alpha", "A": "upper-alpha", "i": "lower-roman", "I": "upper-roman"}
MAX_DEPTH = 200
PAGE_FORMATS = {"1": "decimal", "i": "lowerRoman", "I": "upperRoman", "a": "lowerLetter", "A": "upperLetter"}
MAX_STYLE_CHAIN = 50  # styles based on each other that are followed for one paragraph
MAX_SPACES = 100_000  # spaces written as a number (text:c) in one file, all together


def q(ns, name):
    return f"{{{ns}}}{name}"


FIGURE_LISTS = q(TEXT, "illustration-index"), q(TEXT, "table-index"), q(TEXT, "object-index"), q(TEXT, "user-index")


def local_name(el):
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def decode_name(name):
    """A style name as LibreOffice writes it ("Heading_20_1") as people see it ("Heading 1")."""
    return re.sub(r"_([0-9a-fA-F]{1,6})_", lambda m: chr(int(m.group(1), 16)) if int(m.group(1), 16) < 0x110000 else m.group(),
                  name or "")


class Style:
    def __init__(self):
        self.name = ""  # the name people see, of this style or the named style it comes from
        self.parent = None
        self.props = {}  # bold, italic, underline, strike, position, align, outline
        self.css = {}  # colours, font and indents (see book_extras), as a style sheet names them
        self.list_numbered = None


class ListLevel:
    """The form of the bullet or the numbers on one level of a list."""

    def __init__(self, el=None):
        def value(ns, name):
            return (el.get(q(ns, name)) or "")[:MAX_LABEL] if el is not None else ""
        form = value(STYLE, "num-format")
        self.numbered = el is not None and local_name(el) in ("list-level-style-number", "outline-level-style")
        self.kind = "bullet" if not form or not self.numbered else NUMBER_KINDS.get(form, "decimal") if form[0] not in "аА" \
            else "lower-russian" if form[0] == "а" else "upper-russian"
        self.before, self.after = value(STYLE, "num-prefix"), value(STYLE, "num-suffix")
        self.pattern = value(LOEXT, "num-list-format")  # such as "%1%.%2%.", in files by newer versions of LibreOffice
        shown = value(TEXT, "display-levels")
        self.shown = max(1, min(int(shown), 10)) if is_number(shown) else 1
        start = value(TEXT, "start-value")
        self.start = int(start) if is_number(start) and len(start) < 7 else 1

    def plain(self, level):
        """True for a bullet and for a number of the usual form, such as "1." or "a)"."""
        if not self.numbered:
            return True
        if self.pattern and self.pattern not in (f"%{level}%.", f"%{level}%)"):
            return False
        return self.kind in extras.KINDS[1:] and self.shown == 1 and not self.before and self.after in (".", ")")


OUTLINE = "\0outline"  # the name of the list style with the numbers of headings
MAX_LABEL = 255
NO_LEVEL = ListLevel()


class Reader:
    def __init__(self, zf, pictures, budget):
        self.zf = zf
        self.pictures = pictures
        self.budget = budget  # an ElementBudget, charged for what is made
        self.spaces = 0  # spaces written as a number so far
        self.styles = {}  # (family, name) -> Style
        self.list_styles = {None: {}}  # name -> {level: ListLevel}; OUTLINE: the numbers of headings
        self.notes = []  # (number, [paragraph elements])
        self.deleted = {}  # change id -> the text deleted with Track Changes, if it is to be kept
        self.struck = False  # inside such text
        self.depth = 0
        self.lang_counts = {}
        self.picture_names = {}
        self.default_lang = ""
        self.fonts = {}  # name of a font declaration -> name of the font
        self.numbers = {}  # list style or id of a list -> (name of the last such list, {level: the number reached})
        self.outline_counts = {}
        self.list_count = 0
        self.ended_comments = set()  # names of the comments whose text has an end of its own
        self.comment_numbers = {}
        self.in_cell = False
        self.boxes = []  # text boxes with lists or tables, waiting for the end of the paragraph they are in
        self.lines = extras.LineFinder()
        self.rules = []  # the elements of the page after which a line across it stands
        self.pages = {}  # name of a page style -> [the next one, {(kind, page): lines} of its headers and footers]
        self.parts = []  # [(element of the page or None, what stands for the part of the document that begins after it)]
        self.heads = extras.Heads(pictures.extras)
        self.room = extras.USUAL_ROOM, 72  # the width of the text on the page, and the margin at its left
        self.rooms = {}  # name of a page style -> the same for its pages
        self.layouts = {}  # name of a page style -> (how its pages are numbered, "odd" or "even" if all are such pages)
        self.beside = None  # pictures beside the text of the paragraph being read; None where they stay in the text

    # ---------- styles ----------
    def read_styles(self, root):
        for face in root.iterfind(f"{q(OFFICE, 'font-face-decls')}/{q(STYLE, 'font-face')}"):
            self.fonts[face.get(q(STYLE, "name"))] = face.get(q(SVG, "font-family")) or ""
        for container in (root.find(q(OFFICE, "styles")), root.find(q(OFFICE, "automatic-styles"))):
            if container is None:
                continue
            for el in container:
                if el.tag == q(STYLE, "style"):
                    style = Style()
                    family = el.get(q(STYLE, "family"))
                    name = el.get(q(STYLE, "name"))
                    style.name = el.get(q(STYLE, "display-name")) or decode_name(name)
                    style.parent = el.get(q(STYLE, "parent-style-name"))
                    if el.get(q(STYLE, "master-page-name")) is not None:
                        style.props["page"] = el.get(q(STYLE, "master-page-name"))
                        for props in el:
                            if props.get(q(STYLE, "page-number")):
                                style.props["page-number"] = props.get(q(STYLE, "page-number"))
                    shown = el.find(q(STYLE, "graphic-properties"))
                    for key in ("wrap", "horizontal-pos", "horizontal-rel") if shown is not None else ():
                        if shown.get(q(STYLE, key)):
                            style.props[key] = shown.get(q(STYLE, key))
                    if el.get(q(STYLE, "default-outline-level")):
                        style.props["outline"] = el.get(q(STYLE, "default-outline-level"))
                    if el.get(q(STYLE, "list-style-name")):
                        style.props["list"] = el.get(q(STYLE, "list-style-name"))
                    text = el.find(q(STYLE, "text-properties"))
                    if text is not None:
                        weight = text.get(q(FO, "font-weight"))
                        if weight:
                            style.props["b"] = weight == "bold" or is_number(weight) and int(weight) >= 600
                        slant = text.get(q(FO, "font-style"))
                        if slant:
                            style.props["i"] = slant in ("italic", "oblique")
                        underline = text.get(q(STYLE, "text-underline-style"))
                        if underline:
                            style.props["u"] = underline != "none"
                        strike = text.get(q(STYLE, "text-line-through-style"))
                        if strike:
                            style.props["s"] = strike != "none"
                        position = text.get(q(STYLE, "text-position"))
                        if position:
                            style.props["pos"] = text_position(position)
                        if text.get(q(TEXT, "display")) == "none":
                            style.props["hidden"] = True
                        font = (text.get(q(FO, "font-family")) or self.fonts.get(text.get(q(STYLE, "font-name")), "")).strip("'\" ")
                        if symbol_fonts.is_one(font):
                            style.props["signs"] = font
                        lang = text.get(q(FO, "language"))
                        if lang and lang not in ("zxx", "none"):
                            style.props["lang"] = lang.lower()
                    para = el.find(q(STYLE, "paragraph-properties"))
                    if para is not None and para.get(q(FO, "text-align")):
                        style.props["align"] = para.get(q(FO, "text-align"))
                    for side in ("", "-top", "-bottom", "-left", "-right") if para is not None else ():
                        border = para.get(q(FO, "border" + side))
                        for edge in ([side[1:]] if side else ["top", "bottom", "left", "right"]) if border else ():
                            style.props["border " + edge] = border.split()[0] not in ("none", "hidden")
                    if para is not None and para.get(q(FO, "margin-left")):
                        style.props["left"] = para.get(q(FO, "margin-left"))
                    self.read_look(style, text, para)
                    if family == "table-cell":
                        cell = el.find(q(STYLE, "table-cell-properties"))
                        if cell is not None and cell.get(q(FO, "background-color")):
                            style.css["background-color"] = cell.get(q(FO, "background-color"))
                    self.styles[(family, name)] = style
                elif el.tag == q(STYLE, "default-style") and el.get(q(STYLE, "family")) == "paragraph":
                    text = el.find(q(STYLE, "text-properties"))
                    style = self.styles[("paragraph", None)] = Style()
                    self.read_look(style, text, None)
                    lang = text.get(q(FO, "language")) if text is not None else None
                    if lang and lang not in ("zxx", "none"):
                        self.default_lang = lang.lower()
                elif el.tag in (q(TEXT, "list-style"), q(TEXT, "outline-style")):
                    levels = {}
                    for level in el:
                        n = level.get(q(TEXT, "level"), "1")
                        if is_number(n) and isinstance(level.tag, str):
                            levels[int(n)] = ListLevel(level)
                    self.list_styles[el.get(q(STYLE, "name")) if el.tag == q(TEXT, "list-style") else OUTLINE] = levels

    def prop(self, family, name, key):
        """A property of a style, from the style itself or the styles it is based on."""
        seen = set()
        while name and (family, name) not in seen and len(seen) < MAX_STYLE_CHAIN:
            seen.add((family, name))
            style = self.styles.get((family, name))
            if style is None:
                return None
            if key in style.props:
                return style.props[key]
            name = style.parent
        return None

    # ---------- what goes beyond FB2 (see book_extras) ----------
    def read_look(self, style, text, para):
        """Take the look in the properties of text and paragraphs into style."""
        if not extras.wanted():
            return
        if para is not None:
            for name in ("margin-left", "text-indent"):
                if para.get(q(FO, name)):
                    style.css[name] = para.get(q(FO, name))
        if text is None or not extras.look_wanted():
            return
        for name in ("color", "background-color", "font-size", "font-variant"):
            if text.get(q(FO, name)):
                style.css[name] = text.get(q(FO, name))
        font = text.get(q(FO, "font-family")) or self.fonts.get(text.get(q(STYLE, "font-name")), "")
        if extras.family(font):
            style.css["font-family"] = "'" + extras.family(font) + "'"

    def css(self, family, name, *wanted):
        """The style attribute with the properties wanted (or all those of text) of a style and those it is based on."""
        found, seen = {}, set()
        while name and (family, name) not in seen and len(seen) < MAX_STYLE_CHAIN:
            seen.add((family, name))
            style = self.styles.get((family, name))
            if style is None:
                break
            for key, value in style.css.items():
                found.setdefault(key, value)
            name = style.parent
        wanted = wanted or extras.KEPT_ON_REQUEST
        return "; ".join(f"{key}: {found[key]}" for key in wanted if key in found)

    def base_css(self):
        """The font and size of ordinary text."""
        first = self.css("paragraph", "Standard", "font-family", "font-size")
        default = self.styles.get(("paragraph", None), Style()).css
        return "; ".join([f"{key}: {default[key]}" for key in ("font-family", "font-size") if key in default] + [first])

    def comment(self, el, dst):
        """Take the comment el into the book and mark its place in dst."""
        if not extras.holds("comments") or len(self.comment_numbers) >= extras.MAX_COMMENTS:
            return
        lines = ["".join(p.itertext()) for p in el.iter(q(TEXT, "p"))]
        number = self.pictures.extras.comment(el.findtext(q(DC, "creator")) or "", (el.findtext(q(DC, "date")) or "")[:19],
                                              lines)
        name = el.get(q(OFFICE, "name"))
        ranged = name in self.ended_comments and name not in self.comment_numbers
        self.comment_numbers[name if ranged else number] = number
        dst.append(lxml_html.Element("span", {MARK: f"comment {number} {'start' if ranged else 'here'}"}))

    def comment_end(self, el, dst):
        number = self.comment_numbers.pop(el.get(q(OFFICE, "name")), None)
        if number is not None:
            for at in ("end", "here"):
                dst.append(lxml_html.Element("span", {MARK: f"comment {number} {at}"}))

    def read_heads(self, root):
        """Read the headers and footers of the page styles. To be called before the styles of the text are read, whose
        names may be the same."""
        pages = root.findall(f"{q(OFFICE, 'master-styles')}/{q(STYLE, 'master-page')}")
        pages.sort(key=lambda page: page.get(q(STYLE, "name")) != "Standard")
        for page in pages:
            heads = {}
            for el in page if extras.holds("heads") else ():
                m = re.fullmatch(r"(header|footer)(-left|-first)?", el.tag.rsplit("}", 1)[-1])
                if not m or el.get(q(STYLE, "display")) == "false":
                    continue
                lines = []
                for p in el.iter(q(TEXT, "p"), q(TEXT, "h")):
                    pieces = []
                    self.head_pieces(p, pieces)
                    lines.append((self.prop("paragraph", p.get(q(TEXT, "style-name")), "align") or "", pieces))
                heads[m.group(1), {"-left": "even", "-first": "first"}.get(m.group(2), "default")] = lines
            self.pages[page.get(q(STYLE, "name"))] = page.get(q(STYLE, "next-style-name")), heads
        layouts = {el.get(q(STYLE, "name")): el for el in root.iter(q(STYLE, "page-layout"))}
        for page in pages:
            name, layout = page.get(q(STYLE, "name")), layouts.get(page.get(q(STYLE, "page-layout-name")))
            shown = layout.find(q(STYLE, "page-layout-properties")) if layout is not None else None
            if shown is None:
                continue
            self.layouts[name] = (PAGE_FORMATS.get(shown.get(q(STYLE, "num-format"))),
                                  {"left": "even", "right": "odd"}.get(layout.get(q(STYLE, "page-usage")), ""))
            wide, left, right = (extras.points(shown.get(q(FO, name))) for name in ("page-width", "margin-left", "margin-right"))
            if None not in (wide, left, right):
                columns = shown.find(q(STYLE, "columns"))
                count = columns.get(q(FO, "column-count")) if columns is not None else None
                self.rooms[name] = (wide - left - right) / (int(count) if is_number(count) and 0 < int(count) < 20 else 1), left
        if pages:
            self.room = self.rooms.get(pages[0].get(q(STYLE, "name")), self.room)

    def heads_from(self, name):
        """The headers and footers, as Heads.section takes them, of the pages from one with the page style name on."""
        after, heads = self.pages.get(name, (None, {}))
        if after is None or after == name or after not in self.pages:
            return heads
        back, others = self.pages[after]
        if back == name:  # left and right pages in turn
            return {**heads, **{(kind, "even"): others.get((kind, "default"), []) for kind in ("header", "footer")}}
        return {**others, **{(kind, "first"): heads.get((kind, "default"), []) for kind in ("header", "footer")}}

    def numbers_from(self, name, number):
        """How the pages from one with the page style name on are numbered. number: that of the first, as the file says it."""
        form, side = self.layouts.get(name, (None, ""))
        after = self.pages.get(name, (None, {}))[0]
        if after in self.pages:  # nearly all pages have that style
            form = self.layouts.get(after, (None, ""))[0]
        return extras.Pages.of(form, int(number) if is_number(number) else None, side)

    def begin_part(self, el, before):
        """Note it if a page with other headers or footers begins with the element el, a paragraph, table or list. before:
        the element of the result that it comes after, or None."""
        if not self.pages:
            return
        first = el if el.tag in (q(TEXT, "p"), q(TEXT, "h"), q(TABLE, "table")) else \
            next(el.iter(q(TEXT, "p"), q(TEXT, "h"), q(TABLE, "table")), None)
        page = number = None
        if first is not None:
            page, number = (self.prop("table", first.get(q(TABLE, "style-name")), key) if first.tag == q(TABLE, "table") else
                            self.prop("paragraph", first.get(q(TEXT, "style-name")), key) for key in ("page", "page-number"))
        if page:
            self.room = self.rooms.get(page, self.room)
        if not extras.holds("heads"):
            return
        if self.heads.last is None:
            page = page or next(iter(self.pages))
            self.heads.section(self.heads_from(page), True, self.numbers_from(page, number))
        elif page:
            mark = self.heads.section(self.heads_from(page), True, self.numbers_from(page, number))
            if mark:
                self.parts.append((before, mark))

    def head_pieces(self, el, pieces, depth=0):
        """The pieces of a line of a header or footer, as Extras.head takes them."""
        self.budget.spend()
        if depth > 20:
            return
        pieces.append(re.sub(r"\s+", " ", el.text or ""))
        for child in el:
            name = child.tag.rsplit("}", 1)[-1] if isinstance(child.tag, str) else ""
            if name in ("page-number", "page-count"):
                form = PAGE_FORMATS.get(child.get(q(STYLE, "num-format")))
                pieces.append(("page" if name == "page-number" else "pages", *([form] if form else [])))
            elif name in ("tab", "s"):
                pieces.append("\t" if name == "tab" else " ")
            elif name not in SKIPPED and name != "frame":
                self.head_pieces(child, pieces, depth + 1)
            pieces.append(re.sub(r"\s+", " ", child.tail or ""))

    def names(self, family, name):
        """The names people see of a style and the styles it is based on, nearest first."""
        out, seen = [], set()
        while name and (family, name) not in seen and len(seen) < MAX_STYLE_CHAIN:
            seen.add((family, name))
            style = self.styles.get((family, name))
            out.append(style.name if style else decode_name(name))
            name = style.parent if style else None
        return out

    def kind(self, el):
        """("h", level), ("title",), ("subtitle",), ("quote",), the program's own poem kinds ("verse", quoted),
        ("poemtitle",) and ("textauthor",), or ("p",) for a paragraph or heading."""
        name = el.get(q(TEXT, "style-name"))
        names = self.names("paragraph", name)
        if el.tag == q(TEXT, "h"):
            try:
                level = int(el.get(q(TEXT, "outline-level")) or self.prop("paragraph", name, "outline") or 1)
            except ValueError:
                level = 1
            if any(TITLE_STYLE.match(n) for n in names) and not any(HEADING_STYLE.match(n) for n in names):
                return ("title",)
            return ("h", max(1, min(level, 6)))
        for n in names:
            if n.lower() in POEM_STYLES:
                return POEM_STYLES[n.lower()]
            if TITLE_STYLE.match(n):
                return ("title",)
            if SUBTITLE_STYLE.match(n):
                return ("subtitle",)
            match = HEADING_STYLE.match(n)
            if match:
                return ("h", max(1, min(int(match.group(1)), 6)))
            if QUOTE_STYLE.search(n):
                return ("quote",)
        outline = self.prop("paragraph", name, "outline")
        if is_number(str(outline or "")) and 1 <= int(outline) <= 10:
            return ("h", min(int(outline), 6))
        return ("p",)

    # ---------- text ----------
    def text_format(self, family, name):
        out = set()
        for key in ("b", "i", "u", "s"):
            if self.prop(family, name, key):
                out.add(key)
        pos = self.prop(family, name, "pos")
        if pos:
            out.add(pos)
        if self.prop(family, name, "signs"):  # a font with signs in the places of letters
            out.add(("signs", self.prop(family, name, "signs")))
        if self.prop(family, name, "hidden"):
            out.add("hidden")
        lang = self.prop(family, name, "lang")
        if lang:
            self.lang_counts[lang] = self.lang_counts.get(lang, 0) + 1
        return out

    def inline(self, src, dst, formats):
        """Copy the text and inline parts of the ODF element src into the HTML element dst, with
        the formats (b, i, u, s, sup, sub) that src's own style adds to those it is inside."""
        self.depth += 1
        if self.depth > MAX_DEPTH:
            self.depth -= 1
            raise RecursionError
        signs = next((entry[1] for entry in formats if isinstance(entry, tuple)), None)
        try:
            self.add_text(dst, with_signs(src.text, signs))
            for child in src:
                self.inline_child(child, dst, formats)
                self.add_text(dst, with_signs(child.tail, signs))
        finally:
            self.depth -= 1

    def inline_child(self, child, dst, formats):
        fb2_cancel.check()
        self.budget.spend()  # a row that the file repeats is read again each time, so what is made is counted
        tag = child.tag
        if tag == q(TEXT, "s"):
            try:
                n = max(1, min(int(child.get(q(TEXT, "c"), "1")), 1000))
            except ValueError:
                n = 1
            n = min(n, max(1, MAX_SPACES - self.spaces))
            self.spaces += n
            self.add_text(dst, " " * n)
        elif tag == q(TEXT, "tab"):
            self.add_text(dst, " ")
        elif tag == q(TEXT, "line-break"):
            dst.append(lxml_html.Element("br"))
        elif tag == q(TEXT, "span"):
            own = self.text_format("text", child.get(q(TEXT, "style-name")))
            if "hidden" in own:
                return
            into = self.wrap(dst, own - formats)
            look = self.css("text", child.get(q(TEXT, "style-name")))
            if look:
                into.append(lxml_html.Element("span", style=look))
                into = into[-1]
            if any(isinstance(entry, tuple) for entry in own):
                formats = {entry for entry in formats if not isinstance(entry, tuple)}
            self.inline(child, into, formats | own)
        elif tag == q(TEXT, "a"):
            href = child.get(q(XLINK, "href")) or ""
            if href.startswith("#"):
                href = "#" + bookmark_id(href[1:])
            a = lxml_html.Element("a", href=href) if href and not href.lower().startswith("javascript:") \
                else lxml_html.Element("span")
            if child.get(FIGURE):
                a.set(FIGURE, "1")
            dst.append(a)
            self.inline(child, a, formats)
        elif tag in (q(TEXT, "bookmark"), q(TEXT, "bookmark-start"), q(TEXT, "reference-mark"),
                     q(TEXT, "reference-mark-start")):
            name = child.get(q(TEXT, "name"))
            if name:
                dst.append(lxml_html.Element("a", id=bookmark_id(name)))
        elif tag == q(TEXT, "note"):
            number = len(self.notes) + 1
            a = lxml_html.Element("a", href=f"#odtnote{number}")
            a.set(f"{{{EPUB_NS}}}type", "noteref")
            a.text = str(number)
            dst.append(a)
            paragraphs = []
            self.notes.append((number, paragraphs))
            body = child.find(q(TEXT, "note-body"))
            if body is not None:
                around, self.lines, self.in_cell = (self.lines, self.in_cell), extras.LineFinder(), False
                self.nested_blocks(body, paragraphs, in_note=True)
                if self.lines.paragraph() and extras.wanted():
                    self.rules += paragraphs[-1:]
                self.lines, self.in_cell = around
        elif tag == q(DRAW, "frame"):
            self.frame(child, dst, formats)
        elif tag == q(DRAW, "a"):
            for inner in child:
                self.inline_child(inner, dst, formats)
        elif tag == q(TEXT, "change"):  # the place of deleted text
            for n, p in enumerate(self.deleted.pop(child.get(q(TEXT, "change-id")), ())):
                if n:
                    dst.append(lxml_html.Element("br"))
                self.inline(p, self.wrap(dst, {"s"} - formats), formats | {"s"})
        elif tag == q(OFFICE, "annotation"):
            self.comment(child, dst)
        elif tag == q(OFFICE, "annotation-end"):
            self.comment_end(child, dst)
        elif tag == q(TEXT, "ruby"):  # a word with a reading mark over it
            base, reading = child.find(q(TEXT, "ruby-base")), child.find(q(TEXT, "ruby-text"))
            if base is not None:
                dst.append(lxml_html.Element("ruby"))
                word = lxml_html.Element("rb")
                dst[-1].append(word)
                self.inline(base, word, formats)
                dst[-1].append(lxml_html.Element("rt"))
                dst[-1][-1].text = "".join(reading.itertext()) if reading is not None else ""
        elif local_name(child) in SKIPPED:
            return
        elif tag.startswith((f"{{{TEXT}}}", f"{{{LOEXT}}}")):
            self.inline(child, dst, formats)  # a field: its text as shown
        elif tag.startswith(f"{{{DRAW}}}"):
            self.shape(child, dst, formats)

    def wrap(self, dst, formats):
        """dst, or the innermost of new bold, italic... elements put into it for formats."""
        tags = {"b": "strong", "i": "em", "u": "u", "s": "s", "sup": "sup", "sub": "sub"}
        for key in ("b", "i", "u", "s", "sup", "sub"):
            if key in formats:
                el = lxml_html.Element(tags[key])
                dst.append(el)
                dst = el
        return dst

    @staticmethod
    def add_text(dst, value):
        if not value:
            return
        value = re.sub(r"[\r\n\t]+", " ", value)  # line breaks in the XML file itself are no text
        last = next(reversed(dst), None)  # not len(dst): lxml counts the children one by one
        if last is not None:
            last.tail = (last.tail or "") + value
        else:
            dst.text = (dst.text or "") + value

    def frame(self, frame, dst, formats):
        image = frame.find(q(DRAW, "image"))
        box = frame.find(q(DRAW, "text-box"))
        formula = self.formula(frame.find(q(DRAW, "object")))
        if formula is not None:
            dst.append(formula)
            return
        if image is not None:
            href = (image.get(q(XLINK, "href")) or "").lstrip("./")
            name = self.picture(href)
            if name is None:
                binary = image.find(q(OFFICE, "binary-data"))  # a picture inside a flat .fodt file
                if binary is not None and binary.text:
                    import base64
                    try:
                        name = self.pictures.add(base64.b64decode(binary.text), "picture")
                    except ValueError:
                        name = None
            if name is not None:
                alt = frame.findtext(q(SVG, "desc")) or frame.findtext(q(SVG, "title")) or ""
                img = lxml_html.Element("img", src=name, alt=" ".join(alt.split())[:2000])
                side = self.side(frame)
                if side:
                    img.set(BESIDE, side)
                size = [f"{side}: {frame.get(q(SVG, side))}" for side in ("width", "height") if frame.get(q(SVG, side))]
                if size and extras.wanted():
                    img.set("style", "; ".join(size))
                if self.beside is not None and frame.get(q(TEXT, "anchor-type"), "as-char") != "as-char":
                    self.beside.append(img)
                else:
                    dst.append(img)
            elif re.match(r"^(https?|ftp):", href, re.I):  # a picture on the internet, which is not fetched
                self.pictures.web += 1
            elif href and href not in self.zf.NameToInfo:  # a file outside the ODT file, which is not read
                self.pictures.outside.append(posixpath.basename(href.replace("\\", "/")) or href)
        else:
            self.box(box, dst, formats)

    def side(self, frame):
        """The side on which the picture in the frame stands, if the text flows round it; else None."""
        name = frame.get(q(DRAW, "style-name"))
        wrap = self.prop("graphic", name, "wrap")
        if not extras.wanted() or wrap not in ("left", "right", "parallel", "dynamic", "biggest"):
            return None
        room, margin = self.room
        align = self.prop("graphic", name, "horizontal-pos")
        align = None if align in ("from-left", "from-inside") else align
        rel = self.prop("graphic", name, "horizontal-rel") or ""
        if rel == "page-end-margin":
            align = "right"
        if wrap in ("left", "right"):  # the text stands on this side of it
            align = {"left": "right", "right": "left"}[wrap]
        start = extras.points(frame.get(q(SVG, "x"))) or 0
        return extras.side_of(align, start - (margin if rel == "page" else 0), extras.points(frame.get(q(SVG, "width"))), room)

    def shape(self, el, dst, formats):
        """The text in a drawn shape, or in the parts of a group of them."""
        self.lines.drawn += (self.beside is not None or extras.wanted()) and is_line(el)
        if el.tag == q(DRAW, "g"):
            for part in el:
                if part.tag == q(DRAW, "frame"):
                    self.frame(part, dst, formats)
                elif isinstance(part.tag, str) and part.tag.startswith(f"{{{DRAW}}}"):
                    self.inline_child(part, dst, formats)
        elif any(p.tag.startswith((f"{{{TEXT}}}", f"{{{TABLE}}}")) and ("".join(p.itertext()).strip() or len(p)) for p in el
                 if isinstance(p.tag, str)):  # most shapes hold an empty paragraph
            self.box(el, dst, formats)

    def box(self, box, dst, formats):
        if box is not None and any(p.tag in (q(TEXT, "list"), q(TABLE, "table"), q(TEXT, "section")) for p in box):
            self.boxes.append(box)  # after the paragraph, as no paragraph can hold a list or a table
        elif box is not None:  # a text box: its text, in the paragraph
            for p in box:
                if p.tag in (q(TEXT, "p"), q(TEXT, "h")):
                    if len(dst) or (dst.text or "").strip():
                        dst.append(lxml_html.Element("br"))
                    self.inline(p, dst, formats)
                elif p.tag == q(DRAW, "frame"):
                    self.frame(p, dst, formats)

    def formula(self, obj):
        """The MathML of a formula, which LibreOffice stores as an object of its own, or None."""
        if obj is None:
            return None
        found = obj.find("{%s}math" % MATHML)
        if found is None:
            href = (obj.get(q(XLINK, "href")) or "").removeprefix("./").strip("/")
            try:
                found = xml(self.zf, href + "/content.xml", "The formula") if href else None
            except (etree.XMLSyntaxError, DocumentError, zipfile.BadZipFile):
                return None
        if found is None or found.tag != "{%s}math" % MATHML:
            return None
        for el in found.iter():
            self.budget.spend()
        found = copy.deepcopy(found)
        found.tail = None
        return found

    def picture(self, href):
        if not href or re.match(r"^[a-z][a-z0-9+.-]*:", href, re.I):
            return None  # a picture outside the file, which is not fetched
        if href in self.picture_names:
            return self.picture_names[href]
        name = None
        try:
            info = self.zf.getinfo(href)
        except KeyError:
            info = None
        if info is not None and info.file_size > MAX_PICTURE_SIZE:  # refused before it is unpacked
            self.pictures.missing.append(Path(href).name)
        elif info is not None:
            name = self.pictures.add(self.zf.read(info), Path(href).name)
        self.picture_names[href] = name
        return name

    # ---------- blocks ----------
    def paragraph(self, el):
        self.budget.spend()
        kind = self.kind(el)
        name = el.get(q(TEXT, "style-name"))
        tag = {"h": f"h{kind[1]}" if kind[0] == "h" else "p", "title": "h1"}.get(kind[0], "p")
        out = lxml_html.Element(tag)
        if kind[0] == "title":
            out.set("class", "book-title")
        own = self.text_format("paragraph", name) - {"hidden"}
        if kind[0] in ("h", "title", "poemtitle"):
            own -= {"b", "i"}  # bold or in italics by the heading's look
        if kind[0] == "quote" or kind == ("verse", True):
            own -= {"i"}  # a quote is in italics by its look
        if self.struck:
            own = own | {"s"}
        inner = self.wrap(out, own)
        self.inline(el, inner, own)
        align = self.prop("paragraph", name, "align")
        ends = ("start", "left") if align in ("start", "left") and fb2_bidi.is_rtl("".join(el.itertext())) else ()
        if align in ("center", "end", "right", "justify", *ends) and kind[0] in ("p", "quote"):
            out.set("style", "text-align: " + {"end": "right", "start": "left"}.get(align, align))
        if extras.wanted() and kind[0] in ("p", "quote"):
            look = [out.get("style"), self.css("paragraph", name),
                    self.css("paragraph", name, "margin-left", "text-indent") if kind[0] == "p" else ""]
            if any(look):
                out.set("style", "; ".join(part for part in look if part))
        if extras.wanted():
            sides = self.borders(name)
            if sides and (kind[0] in ("h", "title", "subtitle") or self.in_cell or "left" in sides or "right" in sides):
                out.set(FRAME, " ".join(sides))  # others are lines across the page (see line_before)
        return kind, out

    def blocks(self, container, out, in_note=False, quote=None):
        """Read the paragraphs, headings, lists and tables in container into the list out."""
        around, self.boxes = self.boxes, []
        try:
            self.read_blocks(container, out, in_note, quote)
        finally:
            self.boxes = around

    def read_blocks(self, container, out, in_note, quote):
        poem = None  # the poem being read: [its <div class="poem">, the stanza, quoted, ended by its author]
        titles = []  # "Poem Title" paragraphs waiting for the lines of their poem
        ahead = []  # the pictures that stand beside the paragraph being read, which come before it

        def flush_titles():
            nonlocal quote
            if titles:
                quote = None
                for p in titles:  # titles with no lines after them stay paragraphs
                    p.attrib.pop("class", None)
                out.extend(titles)
                titles.clear()

        def put_boxes():
            """The text boxes with lists and tables and the pictures beside the text, after the paragraph that they are
            in."""
            nonlocal poem, quote
            if self.boxes:
                boxes, self.boxes = self.boxes, []
                flush_titles()
                poem = quote = None
                for box in boxes:
                    if box.tag == "p":  # a picture, read already
                        out.append(box)
                    else:
                        self.nested_blocks(box, out, in_note)

        def draw_line(shown):
            """Note that a line across the page stands here."""
            nonlocal poem, quote
            if shown:
                flush_titles()
                poem = quote = None
                self.rules += out[-1:]

        for el in container:
            put_boxes()
            tag = el.tag
            if not in_note and (tag in (q(TEXT, "p"), q(TEXT, "h"), q(TEXT, "list"), q(TABLE, "table"),
                                        q(TEXT, "table-of-content"))):
                self.begin_part(el, next(out.iterchildren(reversed=True), None))
            if (not in_note or extras.wanted() and not self.in_cell) and \
                    tag in (q(TEXT, "p"), q(TEXT, "h"), q(TEXT, "list"), q(TABLE, "table")):
                draw_line(self.line_before(el))
            if tag in (q(TEXT, "p"), q(TEXT, "h")):
                around, self.beside = self.beside, None if in_note else []
                kind, p = self.paragraph(el)
                pictures, self.beside = self.beside or [], around
                if self.in_cell and self.lines.paragraph():  # a line drawn in the cell
                    p.set(FRAME, " ".join({**dict.fromkeys((p.get(FRAME) or "").split()), "bottom": None}))
                if kind[0] == "p" and text_or_picture(p) and not in_note:
                    for picture in [picture for picture in pictures if picture.get(BESIDE)]:
                        pictures.remove(picture)
                        ahead.append(lxml_html.Element("p"))
                        ahead[-1].append(picture)
                if text_or_picture(p):
                    for picture in pictures:
                        self.boxes.append(lxml_html.Element("p"))
                        self.boxes[-1].append(picture)
                else:
                    p.extend(pictures)
                if kind[0] == "h" and not in_note:
                    self.put_label(p, self.heading_label(el))
                if not in_note:
                    poem, quote, done = self.poem_part(kind, p, poem, titles, out, quote)
                    if done:
                        continue
                    flush_titles()
                    poem = None
                if not text_or_picture(p) and not (self.in_cell and p.get(FRAME)):
                    if not in_note:
                        quote = None
                    continue
                if in_note and p.tag != "p":
                    p.tag = "p"
                    p.attrib.pop("class", None)
                if kind[0] == "quote" and not in_note:
                    if quote is None:
                        quote = lxml_html.Element("blockquote")
                        out.append(quote)
                    quote.append(p)
                    continue
                quote = None
                if kind[0] == "subtitle" and not in_note:
                    p.set("class", "subtitle")
                out.extend(ahead)
                ahead.clear()
                out.append(p)
            elif tag == q(TEXT, "list"):
                quote = None
                flush_titles()
                poem = None
                out.extend(self.list(el, 1, el.get(q(TEXT, "style-name")), in_note))
            elif tag == q(TABLE, "table"):
                quote = None
                flush_titles()
                poem = None
                nested = in_note and self.in_cell
                table = self.table(el, in_note and not nested)
                if in_note and not nested:
                    out.extend(table)
                elif table is not None:
                    out.append(table)
            elif tag in (*FIGURE_LISTS, q(TEXT, "section"), q(TEXT, "index-body"), q(TEXT, "alphabetical-index"),
                         q(OFFICE, "text"), q(TEXT, "list-item"),
                         q(TEXT, "list-header"), q(TEXT, "numbered-paragraph"), q(TEXT, "bibliography"),
                         q(TEXT, "index-title")):
                flush_titles()
                poem = None
                self.nested_blocks(el, out, in_note)
            elif tag == q(TEXT, "change"):  # whole paragraphs deleted between two others
                before, self.struck = self.struck, True
                self.nested_blocks(self.deleted.pop(el.get(q(TEXT, "change-id")), ()), out, in_note)
                self.struck = before
            elif local_name(el) in SKIPPED:
                continue
            elif isinstance(tag, str) and tag.startswith(f"{{{DRAW}}}"):  # anchored to the page or the paragraph
                p = lxml_html.Element("p")
                self.inline_child(el, p, set())
                if tag == q(DRAW, "frame") or text_or_picture(p):
                    flush_titles()
                    poem = None
                if text_or_picture(p):
                    out.append(p)

        put_boxes()
        flush_titles()

    def line_before(self, el):
        """True if a line across the page stands between el and the paragraph before it."""
        if el.tag != q(TEXT, "p"):
            return self.lines.paragraph()
        name = el.get(q(TEXT, "style-name"))
        return self.lines.paragraph(self.borders(name), self.prop("paragraph", name, "left") or 0,
                                    self.kind(el)[0] in ("h", "title", "subtitle"))

    def borders(self, name):
        """The sides on which a paragraph of the style name has a line."""
        return [side for side in extras.SIDES if self.prop("paragraph", name, "border " + side)]

    @staticmethod
    def poem_part(kind, p, poem, titles, out, quote):
        """Take p into a poem when it is one of the program's own poem paragraphs ("Verse", "Poem Title",
        "Text Author") or an empty line inside a poem: (poem, quote, True). Otherwise (poem, quote, False)
        and the caller reads p as usual. A poem is a <div class="poem"> with the title lines, stanzas
        (<div class="stanza">) and author lines, which the web page reader turns into an FB2 poem."""
        if kind[0] == "poemtitle":
            if poem is not None and not poem[3]:
                poem = None  # a title after lines: the next poem
            p.attrib.pop("style", None)
            p.set("class", "poem-title")
            titles.append(p)
            return poem, quote, True
        if kind[0] == "verse":
            if poem is None or poem[3] or poem[2] != kind[1]:
                div = lxml_html.Element("div")
                div.set("class", "poem")
                if kind[1]:  # a poem inside a quote or an epigraph
                    if quote is None:
                        quote = lxml_html.Element("blockquote")
                        out.append(quote)
                    quote.append(div)
                else:
                    quote = None
                    out.append(div)
                div.extend(titles)
                titles.clear()
                poem = [div, None, kind[1], False]
            if poem[1] is None:
                poem[1] = lxml_html.Element("div")
                poem[0].append(poem[1])
                poem[1].set("class", "stanza")
            p.attrib.pop("style", None)
            poem[1].append(p)
            return poem, quote, True
        if poem is None or titles:
            return poem, quote, False
        if kind[0] == "textauthor" and not poem[2] and text_or_picture(p):
            p.attrib.pop("style", None)
            if len(p) == 1 and p[0].tag in ("em", "i") and not (p.text or "").strip() and not (
                    p[0].tail or "").strip():
                p[0].drop_tag()  # the author is in italics by its look
            p.set("class", "text-author")
            poem[0].append(p)
            poem[1], poem[3] = None, True
            return poem, quote, True
        if not text_or_picture(p) and not poem[3]:
            poem[1] = None  # an empty line between stanzas
            return poem, quote, True
        return poem, quote, False

    def nested_blocks(self, container, out, in_note=False):
        """blocks() for a part inside another (a section, a table cell, a note), under the same depth
        limit as nested lists and text inside text, so that no way of nesting can go deeper."""
        self.depth += 1
        try:
            if self.depth > MAX_DEPTH:
                raise RecursionError
            self.blocks(container, out, in_note)
        finally:
            self.depth -= 1

    @staticmethod
    def put_label(p, label):
        """Write the number label at the start of the heading p, unless the heading is empty."""
        if label and text_or_picture(p):
            p.text = f"{label} {p.text or ''}"

    def heading_label(self, el):
        """The number that the heading el, which is in no list, gets from the numbering of the chapters."""
        levels = self.list_styles.get(OUTLINE)
        level = el.get(q(TEXT, "outline-level"))
        if not levels or not is_number(level) or el.get(q(TEXT, "is-list-header")) == "true" or \
                self.prop("paragraph", el.get(q(TEXT, "style-name")), "list") == "":
            return ""
        return self.count(self.outline_counts, levels, int(level), el.get(q(TEXT, "start-value")) or (
            levels.get(int(level), NO_LEVEL).start if el.get(q(TEXT, "restart-numbering")) == "true" else None))

    @staticmethod
    def count(counts, levels, level, start=None):
        """Count an item on this level of a list with the counts {level: number}; the number as the file shows it."""
        form = levels.get(level, NO_LEVEL)
        for deeper in [k for k in counts if k > level]:
            del counts[deeper]
        for higher in range(1, min(level, 11)):
            counts.setdefault(higher, levels.get(higher, NO_LEVEL).start)
        if is_number(start) and len(str(start)) < 7:
            counts[level] = int(start)
        else:
            counts[level] = counts[level] + 1 if level in counts else form.start
        if not form.numbered:
            return ""

        def number(k):
            return extras.counted(counts.get(k, 1), levels.get(k, NO_LEVEL).kind)
        if form.pattern:
            return re.sub(r"%(\d{1,2})%", lambda m: number(int(m[1])), form.pattern).strip()
        if form.kind == "bullet":
            return (form.before + form.after).strip()
        numbers = [number(k) for k in range(max(1, level - form.shown + 1), level + 1)]
        return (form.before + ".".join(n for n in numbers if n) + form.after).strip()

    def list(self, el, level, style, in_note=False):
        """The blocks of a list: the list itself (an <ol> or <ul>) and the headings that stand in it, which office
        programs write as items of a list when they have a number."""
        self.depth += 1
        try:
            if self.depth > MAX_DEPTH:
                raise RecursionError
            style = el.get(q(TEXT, "style-name")) or style
            if style is None:  # then the paragraphs say it
                first = next(el.iter(q(TEXT, "p"), q(TEXT, "h")), None)
                style = self.prop("paragraph", first.get(q(TEXT, "style-name")), "list") if first is not None else None
            chapters = style == "Outline" and style not in self.list_styles  # the name LibreOffice gives to them
            levels = self.list_styles.get(OUTLINE if chapters else style, {})
            form = levels.get(level, NO_LEVEL)
            if level == 1:
                continued = el.get(q(TEXT, "continue-list"))
                before = self.numbers.get(("id", continued)) or self.numbers.get(style) if \
                    continued or el.get(q(TEXT, "continue-numbering")) == "true" else None
                if chapters:
                    before = "chapters", self.outline_counts
                elif before is None:
                    self.list_count += 1
                    before = f"o{self.list_count}", {}
                self.list_name, self.counts = self.numbers[style] = before
                own = el.get("{http://www.w3.org/XML/1998/namespace}id")
                if own:
                    self.numbers["id", own] = before
            blocks, lst = [], None

            def put(li):
                nonlocal lst
                if len(li) or (li.text or "").strip():
                    if lst is None:
                        lst = lxml_html.Element("ol" if form.numbered else "ul")
                        blocks.append(lst)
                    lst.append(li)
            for item in el:
                if item.tag not in (q(TEXT, "list-item"), q(TEXT, "list-header")):
                    continue
                label = None
                if any(part.tag in (q(TEXT, "p"), q(TEXT, "h")) for part in item):  # else it only holds a deeper list
                    label = "" if item.tag == q(TEXT, "list-header") else \
                        self.count(self.counts, levels, level, item.get(q(TEXT, "start-value")))
                li = self.list_item(form, level, label)
                for part in item:
                    if part.tag in (q(TEXT, "p"), q(TEXT, "h")):
                        kind, p = self.paragraph(part)
                        if kind[0] == "h" and not in_note:
                            self.put_label(p, label)
                            if text_or_picture(p):
                                put(li)
                                blocks.append(p)
                                lst, label = None, ""
                                li = self.list_item(form, level, label)
                            continue
                        if text_or_picture(p):
                            if len(li) or (li.text or "").strip():
                                li.append(lxml_html.Element("br"))
                            look = self.css("paragraph", part.get(q(TEXT, "style-name")))
                            if look:
                                li.append(lxml_html.Element("span", style=look))
                            move_into(p, li[-1] if look else li)
                    elif part.tag == q(TEXT, "list"):
                        for inner in self.list(part, level + 1, style, in_note):
                            if inner.tag in ("ol", "ul"):
                                li.append(inner)
                            else:
                                put(li)
                                blocks.append(inner)
                                lst, label = None, ""
                                li = self.list_item(form, level, label)
                put(li)
            return blocks
        finally:
            self.depth -= 1

    def list_item(self, form, level, label):
        """An empty <li> with the number label; label is None where the item has no text of its own."""
        li = lxml_html.Element("li")
        if form.numbered and label is not None:
            li.set(SHOWN, label)
        if extras.wanted() and form.plain(level) and label != "":
            kind = form.kind if form.numbered else "bullet"
            li.set(ITEM, str(extras.Item(kind, level - 1, self.counts.get(level, 1) if form.numbered else 1,
                                         form.after or (form.pattern[-1:] if form.numbered else "."), self.list_name)))
        return li

    def table(self, el, in_note=False):
        """An HTML table; in a note (FB2 notes hold no tables) the paragraphs of its cells."""
        rows = []
        for part in el.iter(q(TABLE, "table-row")):
            if next((a for a in part.iterancestors(q(TABLE, "table"))), None) is not el:
                continue  # a row of a table inside a cell
            rows.append(part)
        table = lxml_html.Element("table")
        paragraphs = []
        for row in rows:
            try:
                repeat = max(1, min(int(row.get(q(TABLE, "number-rows-repeated"), "1")), 100))
            except ValueError:
                repeat = 1
            for _ in range(repeat):
                fb2_cancel.check()
                self.budget.spend(1 + len(row))
                tr = lxml_html.Element("tr")
                for cell in row:
                    if cell.tag != q(TABLE, "table-cell"):
                        continue
                    td = lxml_html.Element("td")
                    for key, attr in (("number-columns-spanned", "colspan"), ("number-rows-spanned", "rowspan")):
                        value = cell.get(q(TABLE, key))
                        if is_number(value) and int(value) > 1:
                            td.set(attr, str(min(int(value), 63)))
                    content = []
                    look = self.css("table-cell", cell.get(q(TABLE, "style-name")), "background-color")
                    if look and extras.look_wanted():
                        td.set("style", look)
                    around = self.in_cell, self.lines
                    if not in_note:
                        self.in_cell, self.lines = extras.wanted(), extras.LineFinder()
                    self.nested_blocks(cell, content, in_note=True)
                    self.in_cell, self.lines = around
                    if in_note:
                        paragraphs.extend(content)
                        continue
                    for p in content:
                        td.append(p)
                    tr.append(td)
                table.append(tr)  # a row without cells of its own is left out later, and the spans adjusted
        if in_note:
            return paragraphs
        return table if len(table) else None

    # ---------- the result ----------
    def body(self, root, src):
        body = lxml_html.Element("body")
        text = root.find(f"{q(OFFICE, 'body')}/{q(OFFICE, 'text')}")
        if text is None:
            raise DocumentError(f"{src} has no text to convert.")
        if fb2_changes.kept():
            for region in text.iterfind(f"{q(TEXT, 'tracked-changes')}/{q(TEXT, 'changed-region')}"):
                found = region.find(q(TEXT, "deletion"))
                if found is not None:
                    name = region.get(q(TEXT, "id")) or region.get("{http://www.w3.org/XML/1998/namespace}id")
                    self.deleted[name] = [el for el in found if el.tag != q(OFFICE, "change-info")]
        figure_lists(text)
        cross_references(text)
        if extras.look_wanted():
            body.set("style", self.base_css())
        if extras.holds("comments"):
            self.ended_comments = {el.get(q(OFFICE, "name")) for el in text.iter(q(OFFICE, "annotation-end"))} - {None}
        self.blocks(text, body)
        if self.lines.paragraph():
            self.rules += body[-1:]
        for number, paragraphs in self.notes:
            aside = lxml_html.Element("aside", id=f"odtnote{number}")
            aside.set(f"{{{EPUB_NS}}}type", "footnote")
            for p in paragraphs:
                aside.append(p)
            if not len(aside):
                aside.append(lxml_html.Element("p"))
                aside[0].text = " "
            body.append(aside)
        self.place_formulas(body)
        return body

    @staticmethod
    def place_formulas(body):
        """LibreOffice says of every formula that it stands on a line of its own, also of one within a sentence."""
        seen = {}
        for math in body.iter("{%s}math" % MATHML):
            around = next((el for el in math.iterancestors() if el.tag in ("p", "li", "td", "th") or HEADING.match(str(el.tag))), None)
            if around is None:
                continue
            if around not in seen:
                inside = sum(len("".join(m.itertext()).strip()) for m in around.iter(math.tag))
                seen[around] = sum(1 for _ in around.iter(math.tag)) == 1 and \
                    len("".join(around.itertext()).strip()) <= inside
            if not seen[around] and math.get("display"):
                math.set("display", "inline")


HEADING = re.compile(r"^h[1-6]$")


def text_position(value):
    """"sup", "sub" or None for an ODF text position such as "super 58%", "-33% 58%" or "0% 100%"."""
    word = value.split()[0] if value.split() else ""
    if word in ("super", "sub"):
        return "sup" if word == "super" else "sub"
    try:
        shift = float(word.rstrip("%"))
    except ValueError:
        return None
    return "sup" if shift > 0 else "sub" if shift < 0 else None


def with_signs(text, font):
    """text with the signs of a font such as Wingdings, which LibreOffice keeps as characters of its own, as Unicode
    has them."""
    if not text or not font:
        return text
    return "".join((symbol_fonts.sign(font, ord(c)) or c) if "\uf020" <= c <= "\uf0ff" else c for c in text)


def is_line(el):
    """True if the drawing el is a line across the page."""
    def size(name):
        return extras.points(el.get(q(SVG, name)))
    if el.tag == q(DRAW, "line"):
        ends = [size(name) for name in ("x1", "x2", "y1", "y2")]
        return None not in ends and extras.is_rule(abs(ends[1] - ends[0]), abs(ends[3] - ends[2]))
    if el.tag not in (q(DRAW, "rect"), q(DRAW, "custom-shape")) or "".join(el.itertext()).strip():
        return False
    sides = size("width"), size("height")
    return None not in sides and extras.is_rule(*sides)


def figure_lists(text):
    """Prepare the lists of figures, tables and objects in the text: their page numbers are left out, because the new
    book has pages of its own, and what their lines lead to gets a bookmark."""
    links = {}  # (kind, name) -> the address that leads there
    for index in text.iter(*FIGURE_LISTS):
        for p in index.iter(q(TEXT, "p")):
            fb2_cancel.check()
            if index.tag == q(TEXT, "user-index") and next(p.iter(q(TEXT, "a")), None) is None:
                continue  # entries that the author typed, as in an index
            for a in p.iter(q(TEXT, "a")):
                a.set(FIGURE, "1")
                href = unquote(a.get(q(XLINK, "href")) or "")
                name, _, kind = href[1:].rpartition("|")
                if href.startswith("#") and kind in ("sequence", "graphic", "table", "frame", "ole"):
                    a.set(q(XLINK, "href"), href)
                    links[kind, name] = href[1:]
            leave_out_page_number(p)
    counts = {}
    for el in list(text.iter(q(TEXT, "sequence"), q(DRAW, "frame"), q(TABLE, "table"))) if links else ():
        if el.tag == q(TEXT, "sequence"):  # the number in the caption of a figure
            name = el.get(q(TEXT, "name"))
            counts[name] = counts.get(name, -1) + 1
            found = links.pop(("sequence", f"{name}!{counts[name]}"), None)
        else:
            name = el.get(q(TABLE if el.tag == q(TABLE, "table") else DRAW, "name"))
            found = next((links.pop((kind, name)) for kind in ("table", "graphic", "frame", "ole") if (kind, name) in links), None)
        if found is None:
            continue
        mark = etree.Element(q(TEXT, "bookmark"))
        mark.set(q(TEXT, "name"), found)
        if el.tag == q(TABLE, "table"):
            cell = next(el.iter(q(TEXT, "p")), None)
            if cell is not None:
                mark.tail, cell.text = cell.text, None
                cell.insert(0, mark)
        elif el.getparent().tag != q(OFFICE, "text"):  # there it is in no paragraph
            el.addprevious(mark)


def cross_references(text):
    """Make links of the cross-references in the text whose place is there. One that shows a page number stays as it is."""
    names = {q(TEXT, "bookmark-ref"): ("bookmark", "bookmark-start"), q(TEXT, "reference-ref"): ("reference-mark", "reference-mark-start"),
             q(TEXT, "sequence-ref"): ("sequence",)}
    found = [el for el in text.iter(*names) if el.get(q(TEXT, "reference-format")) != "page"
             and next(el.iterancestors(q(TEXT, "a")), None) is None]
    if not found:
        return
    places = {name: set() for name in ("bookmark", "reference-mark", "sequence")}
    numbers = {}  # the names of figures and tables -> their numbers in the text
    for el in text.iter(*(q(TEXT, name) for kinds in names.values() for name in kinds)):
        kind = local_name(el).removesuffix("-start")
        name = el.get(q(TEXT, "ref-name" if kind == "sequence" else "name"))
        places[kind].add(name)
        if kind == "sequence":
            numbers.setdefault(name, el)
    for el in found:
        fb2_cancel.check()
        kind, name = names[el.tag][0], el.get(q(TEXT, "ref-name"))
        if not name or name not in places[kind]:
            continue
        if kind == "sequence":
            if name in numbers:
                mark = etree.Element(q(TEXT, "bookmark"))
                mark.set(q(TEXT, "name"), "number " + name)
                numbers.pop(name).addprevious(mark)
            name = "number " + name
        el.tag = q(TEXT, "a")
        el.set(q(XLINK, "href"), "#" + name)
        el.set(FIGURE, "1")


def leave_out_page_number(p):
    """Take the page number after the last tab out of p, a line of a list of figures."""
    tab = next(reversed(list(p.iter(q(TEXT, "tab")))), None)
    if tab is None:
        return
    tail = tab.tail
    tab.tail = "\ue000" + (tail or "")
    texts = p.xpath(".//text()")
    at = next(n for n, piece in enumerate(texts) if piece.is_tail and piece.getparent() is tab)
    after = texts[at + 1:]
    tab.tail = tail
    if extras.PAGE_NUMBER.fullmatch((tail or "") + "".join(after)):
        tab.tail = None
        for piece in after:
            if piece.is_tail:
                piece.getparent().tail = None
            else:
                piece.getparent().text = None


def bookmark_id(name):
    """A bookmark name as an HTML id (no spaces or other odd signs)."""
    return "odt-" + re.sub(r"[^A-Za-z0-9_.-]", lambda m: f"_{ord(m.group()):x}_", name)


def text_or_picture(el):
    return bool(el.text_content().strip()) or el.find(".//img") is not None


def move_into(p, li):
    """Move the content of the paragraph p to the end of the list item li."""
    if p.text:
        Reader.add_text(li, p.text)
    for child in list(p):
        li.append(child)


def safe_zip(zf, src):
    """Refuse a file that would unpack to far more than it holds (a zip bomb)."""
    total = 0
    for info in zf.infolist():
        total += info.file_size
        if info.file_size > MAX_PART_SIZE or total > MAX_TOTAL_SIZE or \
                info.file_size > 1024 * 1024 and info.file_size > MAX_RATIO * max(1, info.compress_size):
            raise DocumentError(f"{src} unpacks to far more than its size, so it was refused for safety.")


def xml(zf, name, src):
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, load_dtd=False,
                             remove_comments=True, remove_pis=True)
    try:
        data = zf.read(name)
    except KeyError:
        return None
    check_elements(data, src, per_element=OFFICE_MARKS)
    try:
        try:
            root = etree.fromstring(data, parser)
        except etree.XMLSyntaxError as exc:
            if not str(exc).startswith("xml:id"):
                raise
            # Names of places such as xml:id="123": old versions of LibreOffice wrote them so, and still open them.
            lenient = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, load_dtd=False,
                                      remove_comments=True, remove_pis=True, recover=True)
            root = etree.fromstring(data, lenient)
            if any(error.type_name != "DTD_XMLID_VALUE" for error in lenient.error_log):
                raise
    except etree.XMLSyntaxError as exc:
        if "depth" in str(exc).lower():  # the parser's own limit: more than 256 elements inside each other
            raise DocumentError(f"{src} is nested too deeply to convert.") from exc
        raise
    if root.getroottree().docinfo.doctype:  # anywhere in the part, not only at its start
        raise DocumentError(f"{src} declares a document type (DTD), which ODT files never have; refused for safety.")
    return root


def details(meta):
    info = {"title": "", "authors": [], "language": "", "description": "", "subjects": []}
    if meta is None:
        return info
    office_meta = meta.find(q(OFFICE, "meta"))
    if office_meta is None:
        return info

    def text(ns, name):
        el = office_meta.find(q(ns, name))
        return " ".join((el.text or "").split()) if el is not None else ""
    info["title"] = text(DC, "title")
    author = text(META, "initial-creator")
    info["authors"] = [a.strip() for a in re.split(r"[;,]", author) if a.strip()]
    info["language"] = text(DC, "language").split("-")[0].lower()
    info["description"] = text(DC, "description")
    if info["description"] == "generated by python-docx":  # python-docx's placeholder, kept by LibreOffice
        info["description"] = ""
    words = [" ".join((k.text or "").split()) for k in office_meta.iter(q(META, "keyword"))]
    info["subjects"] = [w for w in words if w][:20]
    return info


def starts_with(path, prefix):
    """True if the file path begins with the bytes prefix; only those first bytes are read."""
    try:
        with open(path, "rb") as fp:
            return fp.read(len(prefix)) == prefix
    except OSError:
        return False


def odt_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the ODT file src; data, if given, is the file's bytes as a file object
    (for a file inside a zip archive)."""
    try:
        zf = open_zip(data if data is not None else src, src)
    except ZipTooLarge as exc:
        raise DocumentError(str(exc)) from exc
    except zipfile.BadZipFile as exc:
        if data is None and starts_with(src, b"<?xml"):
            raise DocumentError(f"{src} is a flat OpenDocument file (.fodt); save it as .odt to convert it.") from exc
        raise DocumentError(f"{src} is not a valid ODT file: it is damaged or not an OpenDocument file.") from exc
    with zf:
        safe_zip(zf, src)
        try:
            mimetype = zf.read("mimetype").decode("ascii", "replace").strip()
        except KeyError:
            mimetype = ""
        if mimetype and mimetype not in MIMETYPES:
            kind = mimetype.rsplit(".", 1)[-1]
            raise DocumentError(f"{src} is not a text document but an OpenDocument {kind} file, "
                                f"which cannot be converted.")
        try:
            content = xml(zf, "content.xml", src)
            for el in content.iter(f"{{{LOEXT}}}*") if content is not None else ():
                if local_name(el).startswith("table") or local_name(el) == "covered-table-cell":
                    el.tag = q(TABLE, local_name(el))  # LibreOffice's own name for a table inside a shape
            styles = xml(zf, "styles.xml", src)
            meta = xml(zf, "meta.xml", src)
        except etree.XMLSyntaxError as exc:
            raise DocumentError(f"{src} is not a valid ODT file: {exc}") from exc
        if content is None:
            raise DocumentError(f"{src} is not a valid ODT file: it has no text part.")
        pictures = Pictures()
        reader = Reader(zf, pictures, ElementBudget(src))
        if styles is not None:
            reader.read_styles(styles)
            reader.read_heads(styles)
        reader.read_styles(content)
        body = reader.body(content, src)
    info = details(meta)
    if not info["language"]:
        lang = max(reader.lang_counts, key=reader.lang_counts.get) if reader.lang_counts else reader.default_lang
        info["language"] = (lang or "").split("-")[0]
    # The first paragraph after the cover picture, if there is one.
    first = next((el for el in body if isinstance(el.tag, str) and
                  (el.text_content().strip() or next(el.iter("img"), None) is None)), None)
    if first is not None and first.tag == "h1" and "book-title" in (first.get("class") or ""):
        # The title paragraph, with the authors' names centred under it (as this program writes them).
        nxt = first.getnext()
        if nxt is not None and nxt.tag == "p" and "center" in (nxt.get("style") or "") and \
                looks_like_names(" ".join(nxt.text_content().split())):
            if not info["authors"]:
                info["authors"] = split_names(" ".join(nxt.text_content().split()))
            body.remove(nxt)
    pictures.comments = 0 if extras.holds("comments") else sum(1 for _ in content.iter(q(OFFICE, "annotation")))
    tidy(body, info, pictures, Path(src).stem)
    draw_lines(reader.rules, reader.parts, body)
    for el in body.iter("h1"):
        el.attrib.pop("class", None)
    if not body.text_content().strip() and not pictures.files:
        raise DocumentError(f"{src} has no text to convert.")
    root, warnings = page_book(src, body, info, pictures, version, labels, "ODT file")
    return root, warnings + [extras.TOO_MANY_HEADS] * reader.heads.full
