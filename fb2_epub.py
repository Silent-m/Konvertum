"""The program's own EPUB writer for fb2_to_docx: EPUB 3 e-books without LibreOffice.

Each chapter becomes its own page file, notes become pop-up footnotes where the reader
supports them, web links stay clickable, and the book's details go into the e-book's metadata.
Older readers find a classic table of contents (toc.ncx) as well as the EPUB 3 one.
"""
import base64
import copy
import datetime
import hashlib
import itertools
import re
import uuid
import zipfile
from xml.sax.saxutils import escape, quoteattr

from lxml import etree

import book_extras as extras
import fb2_bidi
import fb2_cancel
from fb2_genres import genre_name
import office_math
from fb2_to_docx import (
    INFO_LABELS, TOC_LABELS, TOO_MANY_PIXELS, WEB_LINK, book_info, clean, find, full_name, get_href, local, loads_fully,
    XML_LANG, own_lang, plain_text, title_text, to_png_or_jpeg, too_many_pixels)
from fb2_lang import passages

NOTE_HEADINGS = {"ru": "Примечания", "uk": "Примітки", "be": "Заўвагі", "fr": "Notes", "de": "Anmerkungen", "es": "Notas",
                 "it": "Note", "pl": "Przypisy", "he": "הערות", "ar": "الهوامش", "fa": "یادداشت‌ها", "ur": "حواشی"}
IMAGE_TYPES = ((b"\xff\xd8", "image/jpeg", "jpg"), (b"\x89PNG", "image/png", "png"), (b"GIF8", "image/gif", "gif"))
INLINE = {"strong": "strong", "emphasis": "em", "strikethrough": "s", "sup": "sup", "sub": "sub", "code": "code"}
LANG_CODE = re.compile(r"^[a-z]{2,3}(-[A-Za-z0-9]{2,8})*$")
MAX_SPAN = 63
LINE_HEIGHTS = {"standard": "1.35", "1.5": "1.5", "double": "2", "reader": ""}  # "" leaves it to the reader
STYLE = """\
body { margin: 0 2%; %SPACING% %FONT% }
p { margin: 0; text-indent: 1.5em; text-align: justify; hyphens: auto; -webkit-hyphens: auto; }
h1, h2, h3, h4, h5, h6 { text-align: center; margin: 1.2em 0 0.8em; hyphens: manual; page-break-after: avoid; }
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
div.image img { max-width: 100%; max-height: 95vh; }
img.inline { height: 1em; }
table { border-collapse: collapse; margin: 1em auto; }
td, th { border: 1px solid #888; padding: 0.2em 0.4em; vertical-align: top; }
td p, th p { text-indent: 0; text-align: left; }
a.noteref { vertical-align: super; font-size: 0.75em; text-decoration: none; }
aside { margin: 0.8em 0; }
aside p { text-indent: 0; }
p.info { text-indent: 0; text-align: left; }
code { white-space: pre-wrap; }
div.cover { text-align: center; }
div.cover img { max-width: 100%; max-height: 98vh; }
"""


BORDER_ROOM = {"top": "0.1em", "left": "0.4em", "bottom": "0.1em", "right": "0.4em"}  # between a line and the text


def border(sides):
    """The style with lines on these sides of a block, as extras.frame gives them."""
    return ";".join(f"border-{side}:{extras.css_line(line) if line else '1px solid'};padding-{side}:{BORDER_ROOM[side]}"
                    for side, line in sides.items())


class Framed(str):
    """A paragraph with lines around it. Its neighbours with the same frame stand together inside it."""
    frame = ({}, "")  # the sides with a line, and the style with the left margin


def in_frames(parts):
    """The parts of a page as one text, with their frames."""
    out = []
    for frame, group in itertools.groupby(parts, lambda part: getattr(part, "frame", None)):
        text = "".join(group)
        out.append(f'<div style="margin:0.3em 0;{frame[1]}{border(frame[0])}">{text}</div>' if frame else text)
    return "".join(out)


LIST_TYPES = {"lower-alpha": "a", "upper-alpha": "A", "lower-roman": "i", "upper-roman": "I"}


def attr(value):
    return quoteattr(value)


def span_attr(cell, name):
    try:
        value = max(1, min(int(cell.get(name) or 1), MAX_SPAN))
    except ValueError:
        return ""
    return f' {name}="{value}"' if value > 1 else ""


class EpubWriter:
    def __init__(self, root, options):
        self.root = root
        self.options = options
        self.details = book_info(root)
        lang_el = find(root, "description", "title-info", "lang")
        lang = (lang_el.text or "").strip() if lang_el is not None else ""
        self.lang = lang.lower() if LANG_CODE.match(lang.lower()) else "und"
        self.short_lang = self.lang.split("-")[0]
        self.in_code = 0  # inside program code, whose spaces stay
        self.lang_marks = []  # languages that the book marks on the parts being written (xml:lang)
        self.binaries = {b.get("id"): b for b in root if local(b.tag) == "binary" and b.get("id")}
        self.images = {}  # FB2 picture name: (file name, media type), or None if it cannot be used
        self.image_files = []  # (file name, media type, bytes)
        self.cover = None  # file name of the cover picture
        self.warnings = []
        self.warned = set()
        self.ids = {}  # FB2 id: (page file, id in the page)
        self.note_ids = set()  # FB2 ids of notes, which become pop-up footnotes
        self.id_owners = {}  # FB2 id: the element that has it
        self.refs = {}  # FB2 note id: (page file, id, text) of its first reference, for the way back
        self.pages = []  # (file name, title, XHTML body)
        self.toc = []  # (level, text, file name, id)
        self.counter = 0
        self.current = None  # the page being written
        self.printed_pages = {}  # the number of a page of the printed book -> where it begins
        self.formula_pages = set()  # the pages with MathML in them
        self.size = options.font_size  # of the text being written, in points
        self.has_rtl, self.rtl_book = fb2_bidi.directions(root)  # text written from right to left

    # ---------- helpers ----------
    def new_id(self):
        self.counter += 1
        return f"id{self.counter}"

    def warn(self, href, problem):
        if (href, problem) in self.warned:
            return
        self.warned.add((href, problem))
        name = href if len(href) <= 60 else href[:57] + "..."
        self.warnings.append(f'Picture "{name}" {problem}')

    def picture(self, el):
        """The file name of a picture in the e-book, or None if it is left out."""
        if not self.options.pictures:
            return None
        href = get_href(el) or "(no name)"
        if href in self.images:
            return self.images[href] and self.images[href][0]
        binary = self.binaries.get(href)
        try:
            data = base64.b64decode(binary.text or "") if binary is not None else b""
        except ValueError:
            data = b""
        if not data:
            self.warn(href, "is missing from the book file, so it was left out.")
            self.images[href] = None
            return None
        if data.startswith(b"\xff\xd8") and too_many_pixels(data):
            self.warn(href, TOO_MANY_PIXELS)
            self.images[href] = None
            return None
        kind = next(((mt, ext) for magic, mt, ext in IMAGE_TYPES if data.startswith(magic)), None)
        if kind is None or not (data.startswith(b"\xff\xd8") or loads_fully(data)):
            packed, problem = to_png_or_jpeg(data)
            if packed is None:
                self.warn(href, problem)
                self.images[href] = None
                return None
            if problem:
                self.warn(href, problem)
            data = packed
            kind = next((mt, ext) for magic, mt, ext in IMAGE_TYPES if data.startswith(magic))
        name = f"images/img{len(self.image_files) + 1}.{kind[1]}"
        self.image_files.append((name, kind[0], data))
        self.images[href] = (name, kind[0])
        return name

    # ---------- planning: which page holds which id ----------
    def plan(self):
        bodies = [b for b in self.root if local(b.tag) == "body"]
        planned = []  # (kind, elements, depth)
        if bodies:
            main = bodies[0]
            front = []
            for child in main:
                if local(child.tag) == "section":
                    if front:
                        planned.extend(("front", group, 0) for group in runs(front))
                        front = []
                    planned.extend(split_section(child, 1))
                else:
                    front.append(child)
            if front:
                planned.extend(("front", group, 0) for group in runs(front))
        pages = []  # (file name, kind, elements, depth)
        for kind, elements, depth in planned:
            pages.append((f"text{len(pages)}.xhtml", kind, elements, depth))
        for i, body in enumerate(bodies[1:], 1):
            groups = runs(list(body))
            if len(groups) == 1:
                pages.append((f"notes{i}.xhtml", "notes", [body], 0))
                continue
            for k, group in enumerate(groups):  # very many notes: in several pages
                pages.append((f"notes{i}.xhtml" if k == 0 else f"notes{i}_{k}.xhtml", "notes", [body, group, k == 0], 0))
        for name, kind, elements, _ in pages:
            for node in owned(kind, elements):
                if node.get("id") and node.get("id") not in self.ids:
                    self.ids[node.get("id")] = (name, self.new_id())
                    self.id_owners[node.get("id")] = node  # a book may give the same id twice: the first has it
                    if kind == "notes" and local(node.tag) == "section":
                        self.note_ids.add(node.get("id"))
        return pages

    # ---------- inline content ----------
    def words(self, text):
        """Text as XHTML; a passage in another language than the book's is marked with its own."""
        if self.in_code:
            return escape(extras.clean_code(text))
        text = clean(text)
        if self.lang_marks:
            return escape(text)
        out, at = [], 0
        for start, end, code in passages(text, self.short_lang):
            out.append(escape(text[at:start]))
            out.append(f'<span lang="{code}" xml:lang="{code}">{escape(text[start:end])}</span>')
            at = end
        out.append(escape(text[at:]))
        return "".join(out)

    def marked(self):
        """The language marked on the part being written, if it is not the book's."""
        mark = self.lang_marks[-1] if self.lang_marks else None
        return mark if mark and mark != self.short_lang else None

    def inline(self, el):
        own = own_lang(el)
        if own and own != (self.lang_marks[-1] if self.lang_marks else self.short_lang):
            self.lang_marks.append(own)
            try:
                return f'<span lang="{own}" xml:lang="{own}">{self.inline_of(el)}</span>'
            finally:
                self.lang_marks.pop()
        return self.inline_of(el)

    def direction(self, el):
        """The attribute for a paragraph or a cell that does not run in the direction of the book."""
        if not self.has_rtl:
            return ""
        rtl = fb2_bidi.is_rtl("".join(el.itertext()), self.rtl_book)
        return "" if rtl == self.rtl_book else ' dir="rtl"' if rtl else ' dir="ltr"'

    @property
    def side(self):
        """The attribute with the direction of a whole page."""
        return ' dir="rtl"' if self.rtl_book else ""

    def css(self, sheet):
        """The style sheet for the direction of the book."""
        if self.rtl_book:
            sheet = re.sub(r"margin: (\S+) (\S+) (\S+) (\S+);", r"margin: \1 \4 \3 \2;", sheet)
            sheet = re.sub(r"\b(left|right)\b", lambda m: "right" if m.group(1) == "left" else "left", sheet)
        if self.has_rtl:
            here, there = ("ltr", "left") if self.rtl_book else ("rtl", "right")
            sheet += (f'p.v[dir="{here}"], p.info[dir="{here}"], td[dir="{here}"] p, td p[dir="{here}"], th[dir="{here}"] p, '
                      f'th p[dir="{here}"] {{ text-align: {there}; }}\n')
        return sheet

    # ---------- what goes beyond FB2 (see book_extras) ----------
    def styled(self, look, mirrored=False):
        """The attribute with the look of a paragraph or a cell (without a look: nothing)."""
        found = extras.looks(look)
        # Lengths are counted in the size of the text, so that they grow with it.
        lines = [f"{name}:{extras.length(found, name) / self.options.font_size:.3g}em" if name in (
            "margin-left", "margin-right", "text-indent", "margin-top", "margin-bottom") else f"{name}:{value}"
            for name, value in found.items() if name not in ("border", "border-lines", "tab-stops", "line-height")]
        height = extras.line_height(found, self.options.font_size)
        if height:
            lines.append(f"line-height:{height / self.options.font_size:.3g}")
        if mirrored:
            lines = [line.replace("margin-left", "margin-right") for line in lines]
        if "text-align" in found and "text-indent" not in found:
            lines.append("text-indent:0")
        if "border" in found:
            lines.append(border(extras.frame(look)))
        return f' style="{";".join(lines)}"' if lines else ""

    def placed(self, el):
        """The attribute for the block of the picture el, if the document gives it another place than the middle."""
        side, left, right = extras.picture_place(el, extras.picture_size(el)[0] or 0, extras.USUAL_ROOM, self.rtl_book)
        if side == "center" and not left and not right:
            return ""
        return self.styled(extras.css({"text-align": side, **{f"margin-{name}": extras.pt(value) for name, value in (
            ("left", left), ("right", right)) if value >= 1}})).replace(";text-indent:0", "")

    def look(self, el):
        """The text of el with the look it asks for."""
        found = extras.looks(el.get("style"))
        around = self.size
        self.size = extras.length(found, "font-size") or around
        text = self.inline(el)
        lines = []
        for name, value in found.items():
            if name == "font-size":
                value = f"{self.size / around:.3g}em"
            elif name == "font-family":
                value = f"'{value}'"
            lines.append(f"{name}:{value}")
        self.size = around
        if found == {"text-decoration": "underline"}:
            return f"<u>{text}</u>"
        return f'<span style="{";".join(lines)}">{text}</span>' if lines else text

    def formula(self, el):
        """The formula el as MathML, or its text if it cannot be shown."""
        math = office_math.from_text(el.get("mathml"))
        if math is None:
            return self.inline(el)
        self.formula_pages.add(self.current)
        return etree.tostring(math, encoding="unicode", with_tail=False)

    def ruby(self, el):
        """A word with a reading mark; programs that cannot show the mark over the word show it in brackets."""
        opening, closing = extras.brackets("".join(el.itertext()))
        reading = escape(clean(el.get("reading") or ""))
        return f"<ruby>{self.inline(el)}<rp>{opening}</rp><rt>{reading}</rt><rp>{closing}</rp></ruby>"

    @staticmethod
    def picture_look(el):
        """The attribute with the size of the picture el, if the book says it. The height follows from the width, and
        the page's own style keeps the picture inside the page."""
        width, _ = extras.picture_size(el)
        down = extras.reach(el)
        down = f";vertical-align:{extras.pt(-down)}" if down else ""
        return f' style="width:{extras.pt(width)};height:auto;object-fit:contain{down}"' if width else ""

    def parts(self, parts):
        """Paragraphs and tables one after another (as extras.cell_parts gives them), with their lists."""
        out, held = [], []
        for kind, el, *more in parts:
            item = extras.list_item(more[1]) if kind == "p" else None
            if item is not None and (held or item.kind != "more"):
                held.append((item, el, more[0]))
                continue
            if held:
                out.append(self.lists(held))
                held = []
            if kind == "table":
                out.append(self.table(el))
            elif item is not None:  # goes on after something that stands between the parts of a list item
                out.append(self.para(el, look=f"margin-left:{24 * (item.level + 1)}pt"))
            else:
                out.append(self.para(el, look=more[0]))
        if held:
            out.append(self.lists(held))
        return in_frames(out)

    def lists(self, held):
        """The paragraphs held, all of them items of lists, as <ul> and <ol> elements inside each other."""
        out, stack = [], []  # stack: [level, what sort of list it is, the number it has reached] of the open ones
        for item, el, look in held:
            if item.kind == "more":
                while len(stack) > 1 and stack[-1][0] > item.level:
                    out.append(stack.pop()[3])
                if look == extras.EMPTY_ABOVE:
                    out.append('<p class="empty-line"> </p>')
                out.append(self.para(el, look="").replace("<p", '<p style="text-indent:0"', 1))
                continue
            sort = (item.kind, item.sign, item.name)
            while stack and (stack[-1][0] > item.level or stack[-1][0] == item.level and stack[-1][1] != sort):
                out.append(stack.pop()[3])
            value = ""
            if stack and stack[-1][0] == item.level:
                out.append("</li>")
                if item.kind != "bullet" and item.number != stack[-1][2] + 1:
                    value = f' value="{item.number}"'
                stack[-1][2] = item.number
            else:
                tag = "ul" if item.kind == "bullet" else "ol"
                sign = f' type="{LIST_TYPES[item.kind]}"' if item.kind in LIST_TYPES else ""
                start = f' start="{item.number}"' if tag == "ol" and item.number != 1 else ""
                out.append(f"<{tag}{sign}{start}>")
                stack.append([item.level, sort, item.number, f"</li></{tag}>"])
            extras.take_label(el)
            out.append(self.para(el, tag="li", look=look).removesuffix("</li>").replace("<li", "<li" + value, 1))
        while stack:
            out.append(stack.pop()[3])
        return "".join(out)

    def cell(self, cell):
        """The content of a table cell."""
        if not extras.has_parts(cell):
            return self.inline(cell)
        parts = extras.cell_parts(cell)
        if len(parts) == 1 and parts[0][0] == "p" and not parts[0][2] and not parts[0][3]:
            return self.inline(parts[0][1])
        return self.parts(parts)

    def inline_of(self, el):
        out = [self.words(el.text or "")]
        for child in el:
            tag = local(child.tag)
            if tag == "image":
                name = self.picture(child)
                if name:
                    out.append(f'<img class="inline" src={attr(name)} alt={attr(clean(child.get("alt") or ""))}'
                               f'{self.picture_look(child)}/>')
            elif child.tag == extras.MATH:
                out.append(self.formula(child))
            elif child.tag == extras.LOOK:
                out.append(self.look(child))
            elif child.tag == extras.RUBY:
                out.append(self.ruby(child))
            elif child.tag == extras.PRINTED:
                out.append(self.printed(child.get("number")))
            elif tag == "a":
                out.append(self.link(child))
            elif tag in INLINE:
                self.in_code += tag == "code"
                out.append(f"<{INLINE[tag]}>{self.inline(child)}</{INLINE[tag]}>")
                self.in_code -= tag == "code"
            else:
                out.append(self.inline(child))
            out.append(self.words(child.tail or ""))
        return "".join(out)

    def printed(self, number):
        """The mark of the place where a page of the printed book begins."""
        if number in self.printed_pages:
            return ""
        place = f"page-{len(self.printed_pages) + 1}"
        self.printed_pages[number] = self.current + "#" + place
        return f'<span epub:type="pagebreak" role="doc-pagebreak" id="{place}" aria-label={attr(number)}></span>'

    def link(self, el):
        href = next((v for k, v in el.attrib.items() if local(k) == "href"), "") or ""
        text = self.inline(el)
        if href.startswith("#") and href[1:] in self.ids:
            target, target_id = self.ids[href[1:]]
            target_href = attr(("" if target == self.current else target) + "#" + target_id)
            if el.get("type") == "note" or href[1:] in self.note_ids:
                ref_id = self.new_id()
                self.refs.setdefault(href[1:], (self.current, ref_id, plain_text(el)))
                return f'<a class="noteref" epub:type="noteref" id="{ref_id}" href={target_href}>{text}</a>'
            return f"<a href={target_href}>{text}</a>"
        if WEB_LINK.match(href):
            return f"<a href={attr(href)}>{text}</a>"
        return f"<sup>{text}</sup>" if el.get("type") == "note" else text

    def para(self, el, cls=None, tag="p", look=None):
        id_attr = self.anchor(el)
        cls_attr = f' class="{cls}"' if cls else ""
        mark = self.marked() if own_lang(el) is None else None  # a part the book marks as another language
        lang_attr = f' lang="{mark}" xml:lang="{mark}"' if mark else ""
        side = self.direction(el)
        look = el.get(extras.STYLE) if look is None else look
        mirrored = side == ' dir="rtl"' or self.rtl_book and not side
        sides = extras.frame(look) if tag == "p" else {}
        if sides:  # the frame stands around the paragraph and begins at its margin
            found = extras.looks(look)
            room = f"margin-left:{extras.length(found, 'margin-left') / self.options.font_size:.3g}em;" \
                if "margin-left" in found else ""
            look = extras.css({name: value for name, value in found.items() if name not in ("border", "border-lines", "margin-left")})
        words, shape = self.tabbed(el, look) if extras.has_tabs(el) and not mirrored else (self.inline(el), "")
        style = self.styled(look, mirrored)
        if shape:
            style = f'{style[:-1]};{shape}"' if style else f' style="{shape}"'
        text = f"<{tag}{id_attr}{cls_attr}{lang_attr}{side}{style}>{words}</{tag}>"
        if not sides:
            return text
        text = Framed(text)
        text.frame = sides, room.replace("left", "right") if mirrored else room
        return text

    def tabbed(self, el, look):
        """(the text of the paragraph el, which has tabs, what its style needs for them). Each piece takes at least the room up
        to the place where the next one begins; if the last one ends at a tab stop, the leader fills the room before it."""
        em = self.options.font_size
        found = extras.looks(look)
        pieces = extras.tab_pieces(el)
        words = ["".join(piece.itertext()).strip() for piece in pieces]
        widths = [len(text) * em * 0.5 for text in words]
        places = extras.tab_places(widths, found, 5000)
        out = []
        ends_right = places[-1][2] == "r" and found.get("text-align") not in ("center", "right")
        for n, (piece, width, (begins, _, _)) in enumerate(zip(pieces, widths, places)):
            text = self.inline(piece)
            after = places[n + 1] if n + 1 < len(places) else None
            if after is None or n + 2 == len(places) and ends_right:
                out.append(f"<span>{text} </span>" if ends_right else text)
            elif width < after[0] - begins:
                out.append(f'<span style="display:inline-block;text-indent:0;min-width:{(after[0] - begins) / em:.3g}em">'
                           f"{text} </span>")
            else:
                out.append(text + " ")
        if not ends_right:
            return "".join(out), "" if "text-indent" in found or found.get("text-align") else "text-indent:0"
        place = next(place for place, kind, _ in reversed(extras.tab_stops(found)) if kind == "r")
        line = {".": "dotted", "-": "dashed", "_": "solid"}.get(places[-1][1])
        out.insert(-1, '<span style="flex:1;margin:0 0.3em 0.3em' + (f";border-bottom:1px {line}" if line else "") + '"></span>')
        return "".join(out), f"display:flex;max-width:{(place - extras.length(found, 'margin-left')) / em:.4g}em" + (
            "" if "text-indent" in found else ";text-indent:0")

    def anchor(self, el):
        if el.get("id") in self.ids and self.id_owners.get(el.get("id")) is el:
            return f' id="{self.ids[el.get("id")][1]}"'
        return ""

    # ---------- blocks ----------
    def heading(self, title_el, level, in_toc=True):
        text = title_text(title_el)
        if not text:
            return ""
        hid = self.new_id()
        if in_toc and 1 <= level <= self.options.toc_levels:
            self.toc.append((level, text, self.current, hid))
        lines = "<br/>".join(self.inline(p) for p in title_el if local(p.tag) == "p")
        side = self.direction(title_el) + self.heading_look(title_el)
        if level == 0:
            return f'<h1 class="book-title" id="{hid}"{side}>{lines}</h1>'
        shown = min(extras.own_level(title_el, level), 6)
        begins = ' class="new-page"' if level <= self.options.page_breaks < shown else ""  # see fb2_html
        return f'<h{shown} id="{hid}"{begins}{side}>{lines}</h{shown}>'

    def heading_look(self, title_el):
        """The attribute with the lines around a heading, its place and the look that the document gives its letters."""
        look = next((p.get(extras.STYLE) for p in title_el if local(p.tag) == "p"), None)
        style = [border(extras.frame(look))] if extras.frame(look) else []
        if "text-align" in extras.looks(look):
            style.append("text-align:" + extras.looks(look)["text-align"])
        for name, value in extras.heading_letters(title_el).items():
            if name == "font-size":
                value = f"{extras.length({name: value}, name) / self.options.font_size:.3g}em"
            style.append(f"{name}:" + (f"'{value}'" if name == "font-family" else value))
        return f' style="{";".join(style)}"' if style else ""

    def block(self, el, depth, notes=False):
        own = own_lang(el)
        if own:
            self.lang_marks.append(own)
        try:
            return self.block_of(el, depth, notes)
        finally:
            if own:
                self.lang_marks.pop()

    def part(self, el):
        """What stands for the beginning of a part of a document."""
        return '<div style="page-break-before:always;break-before:page"></div>' if extras.part_of(el)[1] else ""

    def block_of(self, el, depth, notes=False):
        out, held = [], []  # held: the paragraphs of a list
        beside = False
        for child in el:
            fb2_cancel.check()
            tag = local(child.tag)
            if tag == "p" and child.get(extras.LIST):
                held.append(("p", self.for_list(child), child.get(extras.STYLE), child.get(extras.LIST)))
                continue
            if held:
                out.append(self.parts(held))
                held = []
            if tag == "section":
                if notes and child.get("id") in self.note_ids:
                    out.append(self.note(child))
                else:
                    inner = self.block(child, depth + 1, notes)
                    out.append(f"<section{self.anchor(child)}>{inner}</section>")
            elif tag == "title":
                if local(el.tag) == "body" and depth == 0 and extras.skips_title(self.root, self.options):
                    continue
                if local(el.tag) in ("body", "section"):
                    out.append(self.heading(child, depth, in_toc=not notes))
                else:
                    out.extend(self.para(p, "poem-title") for p in child if local(p.tag) == "p")
            elif tag == "p":
                out.append(self.para(child))
            elif tag == "v":
                out.append(self.para(child, "v"))
            elif tag == "subtitle":
                out.append(self.para(child, "subtitle"))
            elif tag in ("text-author", "date"):
                out.append(self.para(child, tag))
            elif tag == "empty-line":
                out.append(self.rule(child.get(extras.RULE)) if child.get(extras.RULE) else f'<p class="empty-line"{self.styled(child.get(extras.STYLE))}> </p>')
            elif child.tag == extras.PART:
                out.append(self.part(child))
            elif tag == "image":
                name = self.picture(child)
                if name:
                    alt = next((v for k, v in child.attrib.items() if local(k) == "alt"), "")
                    side = extras.beside(child, extras.USUAL_ROOM)
                    look = self.placed(child)
                    if side:  # the text after it flows round it
                        beside = True
                        room = "0.3em 1em 0.3em 0" if side == "left" else "0.3em 0 0.3em 1em"
                        look = (f' style="float:{side};width:{extras.pt(extras.picture_size(child)[0])};max-width:65%;'
                                f'margin:{room}"')
                    out.append(f'<div class="image"{self.anchor(child)}{look}><img src={attr(name)} alt={attr(alt)}'
                               f'{self.picture_look(child)}/></div>')
            elif tag in ("epigraph", "cite"):
                out.append(f'<blockquote class="{tag}"{self.anchor(child)}>{self.block(child, depth)}</blockquote>')
            elif tag == "poem":
                out.append(f'<div class="poem"{self.anchor(child)}>{self.block(child, depth)}</div>')
            elif tag == "stanza":
                out.append(f'<div class="stanza">{self.block(child, depth)}</div>')
            elif tag == "annotation":
                out.append(f"<div>{self.block(child, depth)}</div>")
            elif tag == "table":
                out.append(self.table(child))
        if held:
            out.append(self.parts(held))
        if beside:  # the next part of the book begins below the picture
            out.append('<div style="clear:both"></div>')
        return in_frames(out)

    def for_list(self, p):
        """A copy of the paragraph p, whose bullet or number a list takes out."""
        made = copy.deepcopy(p)
        if self.id_owners.get(p.get("id")) is p:
            self.id_owners[p.get("id")] = made
        return made

    def table(self, el):
        rows = []
        for row in el:
            if local(row.tag) != "tr":
                continue
            height = extras.row_height(row)
            cells = []
            for cell in row:
                tag = "th" if local(cell.tag) == "th" else "td"
                spans = span_attr(cell, "colspan") + span_attr(cell, "rowspan") + self.direction(cell)
                fill = cell.get(extras.FILL) or ""
                style = [f"background-color:{fill}"] if extras.COLOR.match(fill) else []
                style += self.cell_lines(cell)
                if style:
                    spans += f' style="{";".join(style)}"'
                cells.append(f"<{tag}{spans}>{self.cell(cell)}</{tag}>")
            rows.append((f'<tr style="height:{height / self.options.font_size:.3g}em">' if height else "<tr>") + "".join(cells) + "</tr>")
        widths = extras.columns_of(el, len((el.get(extras.COLUMNS) or "").split()), 2000)
        if not rows or not widths:
            return f"<table{self.anchor(el)}>" + "".join(rows) + "</table>" if rows else ""
        whole = sum(widths)
        side = {"center": "", "right": ";margin-right:0"}.get(extras.table_place(el), ";margin-left:0")
        return (f'<table{self.anchor(el)} style="width:{whole / self.options.font_size:.4g}em;max-width:100%{side}"><colgroup>'
                + "".join(f'<col style="width:{100 * width / whole:.3g}%"/>' for width in widths) + "</colgroup>"
                + "".join(rows) + "</table>")

    @staticmethod
    def rule(line):
        """A line across the page."""
        return "<hr/>" if not extras.EDGE.match(line) else f'<hr style="border:0;border-top:{extras.css_line(line)}"/>'

    @staticmethod
    def cell_lines(cell):
        """The lines of a table cell and the place of its text in it, as entries of a style."""
        style = []
        sides = extras.edges(cell)
        if sides:
            lines = {side: extras.css_line(line) for side, line in zip(extras.SIDES, cell.get(extras.LINES).split(","))}
            if len(set(lines.values())) == 1:
                style.append("border:" + lines["top"])
            else:
                style += [f"border-{side}:{line}" for side, line in lines.items()]
        if cell.get(extras.VALIGN) in ("center", "bottom"):
            style.append("vertical-align:" + {"center": "middle"}.get(cell.get(extras.VALIGN), "bottom"))
        return style

    def note(self, section):
        _, nid = self.ids[section.get("id")]
        if self.id_owners.get(section.get("id")) is not section:  # a second note with the same id
            nid = self.new_id()
        title = find(section, "title")
        label = " ".join(plain_text(p) for p in title if local(p.tag) == "p") if title is not None else ""
        back = self.refs.get(section.get("id"))
        head = ""
        if not label and back:  # a note without a title gets the mark of its reference, as the way back
            label = back[2].strip().strip("[](){}*").strip() or "↩"
        if label:
            mark = escape(label)
            if back:
                mark = f'<a href={attr(back[0] + "#" + back[1])}>{mark}</a>'
            head = f"<p><strong>{mark}</strong></p>"
        body = self.block(_Wrap(section), 2)
        return f'<aside epub:type="footnote" id="{nid}">{head}{body}</aside>'

    # ---------- pages ----------
    def info_page(self):
        details = self.details
        labels = INFO_LABELS.get(self.short_lang, INFO_LABELS["en"])
        lines = []
        for seq in details["sequences"]:
            number = ", " + labels["book"] + " " + seq["number"] if seq["number"] else ""
            lines.append((labels["series"], seq["name"] + number))
        if details["translators"]:
            lines.append((labels["translator"], ", ".join(details["translators"])))
        publish = details["publish"]
        place = ", ".join(v for v in (publish["publisher"], publish["city"], publish["year"]) if v)
        if place:
            lines.append((labels["publisher"], place))
        if publish["isbn"]:
            lines.append(("ISBN", publish["isbn"]))
        if not lines and details["annotation"] is None:
            return
        self.current = "info.xhtml"
        html = "".join(f'<p class="info"><strong>{escape(k)}:</strong> {escape(v)}</p>' for k, v in lines)
        if details["annotation"] is not None:
            html += '<p class="empty-line"> </p>' + self.block(details["annotation"], 0)
        self.pages.append(("info.xhtml", details["title"] or "Info", html))

    def build_pages(self):
        info = find(self.root, "description", "title-info")
        cover = find(info, "coverpage")
        if cover is not None and self.options.title_page:
            img = next((c for c in cover if local(c.tag) == "image"), None)
            name = self.picture(img) if img is not None else None
            if name:
                self.cover = name
                self.pages.append(("cover.xhtml", "Cover",
                                   f'<div class="cover"><img src={attr(name)} alt="Cover"/></div>'))
        elif cover is not None and self.options.pictures:
            img = next((c for c in cover if local(c.tag) == "image"), None)
            if img is not None:  # no cover page, but readers still show it in their library
                self.cover = self.picture(img)
        if self.options.info_page:
            self.info_page()
        planned = self.plan()
        bodies = [b for b in self.root if local(b.tag) == "body"]
        if bodies and find(bodies[0], "title") is None and extras.adds_title(self.root, self.options):
            authors = ", ".join(n for n in map(full_name, self.details["authors"]) if n)
            shown = extras.book_title(self.root)
            html = f'<h1 class="book-title"{self.heading_look(shown) if shown is not None else ""}>' \
                   f'{escape(self.details["title"])}</h1>' if not extras.nameless(self.root) else ""
            if authors:
                html += f'<p class="authors">{escape(authors)}</p>'
            if html:
                self.pages.append(("title.xhtml", self.details["title"], html))
        notes_pages = []
        for name, kind, elements, depth in planned:
            self.current = name
            if kind == "notes":
                body = elements[0]
                html = ""
                if find(body, "title") is None and (len(elements) == 1 or elements[2]):
                    heading = NOTE_HEADINGS.get(self.short_lang, "Notes") if body.get("name") == "notes" else ""
                    if heading:
                        html = f"<h1>{escape(heading)}</h1>"
                        self.toc.append((1, heading, name, ""))
                notes_pages.append((name, body if len(elements) == 1 else _Wrap(body, elements[1]), html))
                continue
            if kind == "front":
                html = self.block(_Wrap(bodies[0], elements), 0)
                title = self.details["title"]
            elif kind == "part":  # a piece of a chapter too large for one page
                section, children, first = elements
                html = (f"<section{self.anchor(section) if first else ''}>"
                        f"{self.block(_Wrap(section, children), depth)}</section>")
                title_el = find(section, "title")
                title = title_text(title_el) if title_el is not None else ""
            else:
                section = elements[0]
                html = f"<section{self.anchor(section)}>{self.block(section, depth)}</section>"
                title_el = find(section, "title")
                title = title_text(title_el) if title_el is not None else ""
            self.pages.append((name, title or self.details["title"], html))
        for name, body, html in notes_pages:  # after the text, so every reference is known
            self.current = name
            heading_html = html
            html = heading_html + self.block(body, 0, notes=True)
            self.pages.append((name, "Notes", html))

    # ---------- files ----------
    def xhtml(self, title, body):
        return ('<?xml version="1.0" encoding="utf-8"?>\n<!DOCTYPE html>\n'
                f'<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" '
                f'lang="{self.lang}" xml:lang="{self.lang}"{self.side}>\n<head>\n<meta charset="utf-8"/>\n'
                f"<title>{escape(title or 'Book')}</title>\n"
                '<link rel="stylesheet" type="text/css" href="style.css"/>\n</head>\n'
                f"<body>\n{body}\n</body>\n</html>\n")

    def nav(self):
        label = TOC_LABELS.get(self.short_lang, "Contents")
        items = self.toc or [(1, self.details["title"] or "Book", self.pages[0][0] if self.pages else "", "")]
        html = f'<nav epub:type="toc" id="toc"><h1>{escape(label)}</h1>' + nested(
            items, lambda f, i: f + ("#" + i if i else "")) + "</nav>"
        if self.printed_pages:
            html += '<nav epub:type="page-list" id="page-list" hidden="hidden"><ol>' + "".join(
                f"<li><a href={attr(place)}>{escape(number)}</a></li>" for number, place in self.printed_pages.items()) + "</ol></nav>"
        return self.xhtml(label, html)

    def ncx(self, identifier):
        points = []
        for n, (level, text, name, hid) in enumerate(self.toc or [(1, self.details["title"] or "Book",
                                                                    self.pages[0][0], "")], 1):
            points.append((level, f'<navPoint id="p{n}" playOrder="{n}"><navLabel><text>{escape(text)}</text>'
                                  f'</navLabel><content src={attr(name + ("#" + hid if hid else ""))}/>'))
        body, stack = [], []
        for level, opening in points:
            while stack and stack[-1] >= level:
                body.append("</navPoint>")
                stack.pop()
            body.append(opening)
            stack.append(level)
        body.extend("</navPoint>" for _ in stack)
        first = len(points) + 1
        pages = "".join(f'<pageTarget id="page{n}" type="normal" playOrder="{first + n}"><navLabel><text>{escape(number)}'
                        f"</text></navLabel><content src={attr(place)}/></pageTarget>"
                        for n, (number, place) in enumerate(self.printed_pages.items()))
        if pages:
            pages = f"<pageList><navLabel><text>Pages</text></navLabel>{pages}</pageList>"
        return ('<?xml version="1.0" encoding="utf-8"?>\n<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" '
                f'version="2005-1"><head><meta name="dtb:uid" content={attr(identifier)}/></head>'
                f'<docTitle><text>{escape(self.details["title"] or "Book")}</text></docTitle>'
                f'<navMap>{"".join(body)}</navMap>{pages}</ncx>')

    def identifier(self):
        doc_id = find(self.root, "description", "document-info", "id")
        seed = plain_text(doc_id) if doc_id is not None else ""
        if not seed:
            seed = self.details["title"] + "|" + "|".join(map(full_name, self.details["authors"]))
        return "urn:uuid:" + str(uuid.UUID(hashlib.sha1(seed.encode("utf-8")).hexdigest()[:32]))

    def extra_details(self):
        """The subtitle, editors, illustrators and rights, which epub_to_fb2 keeps as custom-info."""
        meta, counts = [], {}
        desc = find(self.root, "description")
        for el in (e for e in (desc if desc is not None else ()) if local(e.tag) == "custom-info"):
            kind, value = el.get("info-type", ""), plain_text(el)
            if not value or kind not in ("subtitle", "editor", "illustrator", "rights"):
                continue
            counts[kind] = counts.get(kind, 0) + 1
            name = f"{kind}{counts[kind]}"
            if kind == "rights":
                meta.append(f"<dc:rights>{escape(value)}</dc:rights>")
            elif kind == "subtitle":
                meta.append(f'<dc:title id="{name}">{escape(value)}</dc:title>'
                            f'<meta refines="#{name}" property="title-type">subtitle</meta>')
            else:
                role = {"editor": "edt", "illustrator": "ill"}[kind]
                meta.append(f'<dc:contributor id="{name}">{escape(value)}</dc:contributor>'
                            f'<meta refines="#{name}" property="role" scheme="marc:relators">{role}</meta>')
        return meta

    def opf(self, identifier):
        d = self.details
        meta = [f'<dc:identifier id="bookid">{escape(identifier)}</dc:identifier>',
                f"<dc:title>{escape(d['title'] or 'Book')}</dc:title>",
                f"<dc:language>{self.lang}</dc:language>"]
        for n, author in enumerate(filter(None, map(full_name, d["authors"])), 1):
            meta.append(f'<dc:creator id="author{n}">{escape(author)}</dc:creator>'
                        f'<meta refines="#author{n}" property="role" scheme="marc:relators">aut</meta>')
        for n, translator in enumerate(d["translators"], 1):
            meta.append(f'<dc:contributor id="translator{n}">{escape(translator)}</dc:contributor>'
                        f'<meta refines="#translator{n}" property="role" scheme="marc:relators">trl</meta>')
        meta += self.extra_details()
        if d["annotation"] is not None:
            text = " ".join(plain_text(p) for p in d["annotation"].iter() if local(p.tag) in ("p", "v"))
            meta.append(f"<dc:description>{escape(text[:4000])}</dc:description>")
        if d["publish"]["publisher"]:
            meta.append(f"<dc:publisher>{escape(d['publish']['publisher'])}</dc:publisher>")
        info = find(self.root, "description", "title-info")
        for genre in (g for g in (info if info is not None else ()) if local(g.tag) == "genre"):
            code = plain_text(genre)
            if code and code != "unrecognised":
                meta.append(f"<dc:subject>{escape(genre_name(code, self.lang))}</dc:subject>")
        keywords = find(info, "keywords")
        for word in re.split(r"[,;]", plain_text(keywords)) if keywords is not None else ():
            if word.strip():
                meta.append(f"<dc:subject>{escape(word.strip())}</dc:subject>")
        date_el = find(info, "date")
        if date_el is not None:
            date = (date_el.get("value") or plain_text(date_el)).strip()
            if re.fullmatch(r"\d{4}(-\d{2}(-\d{2})?)?", date):
                meta.append(f"<dc:date>{date}</dc:date>")
        isbn = re.sub(r"\s+", "", d["publish"]["isbn"])
        if isbn:
            meta.append(f'<dc:identifier id="isbn">urn:isbn:{escape(isbn)}</dc:identifier>')
        if d["sequences"]:
            seq = d["sequences"][0]
            meta.append(f'<meta property="belongs-to-collection" id="series">{escape(seq["name"])}</meta>'
                        '<meta refines="#series" property="collection-type">series</meta>')
            meta.append(f'<meta name="calibre:series" content={attr(seq["name"])}/>')
            if re.fullmatch(r"\d+(\.\d+)?", seq["number"]):
                meta.append(f'<meta refines="#series" property="group-position">{seq["number"]}</meta>'
                            f'<meta name="calibre:series_index" content="{seq["number"]}"/>')
        modified = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        meta.append(f'<meta property="dcterms:modified">{modified}</meta>')
        items = ['<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>',
                 '<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>',
                 '<item id="css" href="style.css" media-type="text/css"/>']
        for n, (name, _, _) in enumerate(self.pages):
            formulas = ' properties="mathml"' if name in self.formula_pages else ""
            items.append(f'<item id="page{n}" href="{name}" media-type="application/xhtml+xml"{formulas}/>')
        for n, (name, media_type, _) in enumerate(self.image_files):
            cover = ' properties="cover-image"' if name == self.cover else ""
            items.append(f'<item id="img{n}" href="{name}" media-type="{media_type}"{cover}/>')
            if cover:
                meta.append(f'<meta name="cover" content="img{n}"/>')
        spine = "".join(f'<itemref idref="page{n}"/>' for n in range(len(self.pages)))
        progress = ' page-progression-direction="rtl"' if self.rtl_book else ""
        guide = ('<guide><reference type="cover" title="Cover" href="cover.xhtml"/></guide>\n'
                 if any(p[0] == "cover.xhtml" for p in self.pages) else "")
        return ('<?xml version="1.0" encoding="utf-8"?>\n'
                '<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="bookid" '
                f'xml:lang="{self.lang}">\n<metadata xmlns:dc="http://purl.org/dc/elements/1.1/">'
                f'{"".join(meta)}</metadata>\n<manifest>{"".join(items)}</manifest>\n'
                f'<spine toc="ncx"{progress}>{spine}</spine>\n{guide}</package>\n')

    def style(self):
        font = f'font-family: "{self.options.font}", serif;' if self.options.font else ""
        height = LINE_HEIGHTS[self.options.epub_spacing]
        spacing = f"line-height: {height};" if height else ""
        return self.css(STYLE).replace("%FONT%", font).replace("%SPACING%", spacing)

    def write(self, out):
        self.build_pages()
        identifier = self.identifier()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr(zipfile.ZipInfo("mimetype"), "application/epub+zip", zipfile.ZIP_STORED)
            z.writestr("META-INF/container.xml",
                       '<?xml version="1.0" encoding="utf-8"?>\n<container version="1.0" '
                       'xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                       '<rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>'
                       "</rootfiles></container>")
            z.writestr("OEBPS/content.opf", self.opf(identifier))
            z.writestr("OEBPS/nav.xhtml", self.nav())
            z.writestr("OEBPS/toc.ncx", self.ncx(identifier))
            z.writestr("OEBPS/style.css", self.style())
            for name, title, html in self.pages:
                z.writestr("OEBPS/" + name, self.xhtml(title, html))
            for name, _, data in self.image_files:
                z.writestr("OEBPS/" + name, data, zipfile.ZIP_STORED)
        return self.warnings


class _Wrap(list):
    """Some children of an element, so block() can walk them as if they were the element."""
    def __init__(self, el, children=None):
        super().__init__(children if children is not None else [c for c in el if local(c.tag) != "title"])
        self.tag = el.tag
        self.lang = el.get(XML_LANG)

    def get(self, key, default=None):
        """The element's language, which applies to these children too; it has no other attributes here."""
        return (self.lang or default) if key == XML_LANG else default


# Old e-readers (those built on Adobe's reading engine) cannot show a page of a book larger than about 300 KB,
# and others become slow with large pages; so a long chapter is put into several pages. The size is
# estimated from the text and the number of elements, before the page is written.
PAGE_LIMIT = 200_000


def weight(el):
    """About how many bytes el takes in a page of the e-book."""
    return sum(40 + len((node.text or "").encode("utf-8")) + len((node.tail or "").encode("utf-8"))
               for node in el.iter())


def runs(elements, limit=PAGE_LIMIT):
    """elements cut into runs that each fit in one page; [elements] when they all fit. An element is never cut."""
    groups, group, size = [], [], 0
    for el in elements:
        w = weight(el)
        if group and size + w > limit:
            groups.append(group)
            group, size = [], 0
        group.append(el)
        size += w
    if group or not groups:
        groups.append(group)
    return groups


def split_section(section, depth):
    """(kind, elements, depth) of the pages for a chapter: one page when it fits, otherwise its own text in
    pieces ("part": the section, the children on that page, whether the page starts the chapter) and its
    smaller chapters in pages of their own."""
    if weight(section) <= PAGE_LIMIT:
        return [("chapter", [section], depth)]
    pages, group, first = [], [], True
    has_sections = any(local(child.tag) == "section" for child in section)
    for child in section:
        if has_sections and local(child.tag) == "section":
            if first and group and {local(el.tag) for el in group} <= {"title", "image", "empty-line"} \
                    and weight(child) + sum(map(weight, group)) <= PAGE_LIMIT:
                # the chapter's heading stays on one page with its first smaller chapter, so that a page never
                # holds a heading alone (readers take such a page for a title page and leave the heading out)
                pages.append(("part", [section, group + [child], True], depth))
                first, group = False, []
                continue
            if group or (first and section.get("id")):  # the chapter's own id needs a place too
                pages.extend(("part", [section, part, first and n == 0], depth) for n, part in enumerate(runs(group)))
                first, group = False, []
            pages.extend(split_section(child, depth + 1))
        else:
            group.append(child)
    if group:
        pages.extend(("part", [section, part, first and n == 0], depth) for n, part in enumerate(runs(group)))
    return pages


def owned(kind, elements):
    """The elements whose ids lead to a page planned as (kind, elements)."""
    if kind == "chapter" or (kind == "notes" and len(elements) == 1):
        yield from elements[0].iter()
        return
    if kind in ("part", "notes"):
        parent, children, first = elements
        if first:
            yield parent
    else:
        children = elements
    for el in children:
        yield from el.iter()


def depths(levels):
    """The levels of the entries of a table of contents made into depths that start at 1 and go down one step at
    a time: a book whose chapters stand at level 2, followed by notes at level 1, still gets one list."""
    found, open_levels = [], []
    for level in levels:
        while open_levels and open_levels[-1] >= level:
            open_levels.pop()
        found.append(len(open_levels) + 1)
        open_levels.append(level)
    return found


def nested(entries, href):
    """A nested <ol> list from (level, text, file, id) entries."""
    out, stack = [], []
    entries = [(depth,) + tuple(entry[1:]) for depth, entry in zip(depths([e[0] for e in entries]), entries)]
    for level, text, name, hid in entries:
        while stack and stack[-1] > level:
            out.append("</li></ol>")
            stack.pop()
        if stack and stack[-1] == level:
            out.append("</li>")
        else:
            out.append("<ol>")
            stack.append(level)
        out.append(f"<li><a href={attr(href(name, hid))}>{escape(text)}</a>")
    while stack:
        out.append("</li></ol>")
        stack.pop()
    return "".join(out)


def write_epub(root, out, options):
    """Write the book as an EPUB 3 e-book to out; return warnings in plain words."""
    return EpubWriter(root, options).write(out)
