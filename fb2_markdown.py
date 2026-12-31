"""Markdown (.md) output for fb2_to_docx.

The book becomes a Markdown text: headings with #, bold and italic text, quotes, verse, lists of
contents with links to the chapters, tables, and the notes as Markdown footnotes ([^1]), which
GitHub, Obsidian, Typora, VS Code and Pandoc show as real footnotes. Pictures are written as
files into a folder next to the .md file, named like it with "_files" added, and the text links
to them.
"""
import re
from html import escape as html_escape
from pathlib import Path

import fb2_cancel
import book_extras as extras
from book_extras import clean_code, trimmed
from fb2_epub import EpubWriter, span_attr
from fb2_to_docx import INFO_LABELS, TOC_LABELS, WEB_LINK, book_info, clean, find, full_name, \
    hard_spaces, is_mark, local, plain_text, title_text

NOTE_HEADINGS = {"ru": "Примечания", "uk": "Примітки", "be": "Заўвагі", "fr": "Notes", "de": "Anmerkungen", "es": "Notas",
                 "it": "Note", "pl": "Przypisy", "he": "הערות", "ar": "الهوامش", "fa": "یادداشت‌ها", "ur": "حواشی"}
INLINE = {"strong": "**", "emphasis": "*", "strikethrough": "~~"}
HTML_INLINE = {"strong": "strong", "emphasis": "em", "strikethrough": "del", "code": "code", "sup": "sup",
               "sub": "sub"}
SPECIAL = re.compile(r"([\\`*_\[\]<>|~]|\{(?=#))")  # {#name} after a heading is its name for links
FORMULA = re.compile(r"(?<![\w$])\$(?![\s$])[^$\n]+(?<!\s)\$(?![\w$])|\$\$[^$\n]+\$\$")  # what would be read as one
LINE_START = re.compile(r"^(\s*)([#>+=-]|\d+[.)])(?=\s|$)")


def escape(text):
    """Text with Markdown's marks made literal, so the book's text is shown as it is."""
    text = SPECIAL.sub(r"\\\1", text)
    return FORMULA.sub(lambda m: m.group().replace("$", "\\$"), text) if text.count("$") > 1 else text


def escape_start(line):
    """A line that does not start a heading, quote or list by accident."""
    return LINE_START.sub(lambda m: m.group(1) + (m.group(2)[:-1] + "\\" + m.group(2)[-1]
                                                   if m.group(2)[0].isdigit() else "\\" + m.group(2)), line, count=1)


def slug(text, used):
    """The anchor GitHub, VS Code and Pandoc give a heading: lower case, punctuation dropped,
    spaces as hyphens, and -1, -2 for a repeated heading. used is a dict: each anchor given so far -> the last
    number put behind it."""
    base = re.sub(r"[^\w\- ]", "", text.strip().lower()).replace(" ", "-")
    name, n = base, used.get(base, 0)
    while name in used:
        n += 1
        name = f"{base}-{n}"
    used[base] = n
    used.setdefault(name, 0)
    return name


# Parts of a book that the Markdown file can give an anchor, so that links inside the book lead there.
TARGET_BLOCKS = {"section", "title", "p", "subtitle", "text-author", "date", "image", "epigraph", "cite", "poem",
                 "stanza", "v", "annotation", "table", "td", "th"}


class MarkdownWriter:
    def __init__(self, root, options, picture_folder):
        self.root = root
        self.options = options
        self.folder = picture_folder  # the folder name the text links to, next to the .md file
        self.pictures = EpubWriter(root, options)  # reads and checks the pictures, as for EPUB
        self.lines = []
        self.lang = ""
        self.notes = {}  # FB2 id of a note: its footnote label
        self.toc = []  # (level, text, anchor)
        self.slugs = {}
        self.targets = {}  # FB2 id that a link inside the book leads to: its anchor in the Markdown file
        self.placed = set()
        self.listed = 0  # how many lines there were after the last item of a list
        self.in_code = 0  # inside program code, whose spaces stay

    # ---------- helpers ----------
    def blank(self):
        if self.lines and self.lines[-1] != "":
            self.lines.append("")

    def add(self, lines, prefix=""):
        """Add a block of lines, then an empty line."""
        self.blank()
        for line in lines:
            self.lines.append((prefix + line).rstrip() if line else prefix.rstrip())
        self.lines.append("")

    def picture(self, el):
        name = self.pictures.picture(el)
        if not name:
            return ""
        alt = next((v for k, v in el.attrib.items() if local(k) == "alt"), "")
        return f"![{escape(clean(alt))}](<{self.folder}/{name.split('/')[-1]}>)"

    @property
    def clear(self):
        """What to do with the spaces of the text that is being written."""
        return hard_spaces if self.in_code else clean

    def code_line(self, el):
        """The text of a paragraph that is a line of program code and nothing else, or None."""
        if local(el.tag) not in ("p", "v") or (el.text or "").strip() or el.get("id") in self.targets:
            return None
        if not len(el) or any(local(c.tag) != "code" or len(c) or (c.tail or "").strip() for c in el):
            return None
        return clean_code("".join(c.text or "" for c in el)).rstrip()

    def code_blocks(self, el):
        """{number of a child of el: (the lines of program code that begin there, how many children they are)}. Code that
        needs its spaces is written as a block between two lines of ```; empty lines inside it belong to it."""
        found, start, lines = {}, None, []
        for n, child in enumerate([*el, None]):
            line = self.code_line(child) if child is not None else None
            if line is not None:
                if start is not None and child.get(extras.STYLE) == extras.EMPTY_ABOVE:
                    lines.append("")
                start = n if start is None else start
                lines.append(line)
                count = n + 1 - start
            elif start is not None and child is not None and local(child.tag) == "empty-line":
                lines.append("")
            elif start is not None:
                while lines and not lines[-1]:
                    lines.pop()
                if "" in lines or any(re.search("^ |  ", line) for line in lines):
                    found[start] = lines, count
                start, lines = None, []
        return found

    def inline(self, el):
        clear = self.clear
        parts = [escape(clear(el.text or ""))]
        for child in el:
            tag = local(child.tag)
            if tag == "image":
                parts.append(self.picture(child))
            elif tag == "a":
                parts.append(self.link(child))
            elif tag in INLINE:
                inner = self.inline(child)
                core = inner.strip()
                if core:  # Markdown marks must touch the text they mark
                    lead = inner[:len(inner) - len(inner.lstrip())]
                    trail = inner[len(inner.rstrip()):]
                    parts.append(f"{lead}{INLINE[tag]}{core}{INLINE[tag]}{trail}")
                else:
                    parts.append(inner)
            elif tag == "code":
                self.in_code += 1
                parts.append(f"<code>{self.inline(child)}</code>")
                self.in_code -= 1
            elif tag in ("sup", "sub"):
                parts.append(f"<{tag}>{self.inline(child)}</{tag}>")
            else:
                parts.append(self.inline(child))
            parts.append(escape(clear(child.tail or "")))
        return "".join(parts)

    def html_inline(self, el):
        """The text of el in HTML, for the cells of an HTML table, where Markdown marks do not work."""
        clear = self.clear
        parts = [html_escape(clear(el.text or ""), quote=False)]
        for child in el:
            tag = local(child.tag)
            if tag == "image":
                name = self.pictures.picture(child)
                if name:
                    alt = next((v for k, v in child.attrib.items() if local(k) == "alt"), "")
                    parts.append(f'<img src="{html_escape(self.folder + "/" + name.split("/")[-1])}" '
                                 f'alt="{html_escape(clean(alt))}">')
            elif tag == "a":
                href = next((v for k, v in child.attrib.items() if local(k) == "href"), "") or ""
                if href.startswith("#") and href[1:] in self.notes:
                    parts.append(("" if is_mark(child) else self.html_inline(child)) + f"<sup>{self.notes[href[1:]]}</sup>")
                elif href.startswith("#") and href[1:] in self.targets:
                    parts.append(f'<a href="#{self.targets[href[1:]]}">{self.html_inline(child)}</a>')
                elif WEB_LINK.match(href) and not re.search(r"[\s<>]", href):
                    parts.append(f'<a href="{html_escape(href)}">{self.html_inline(child)}</a>')
                else:
                    parts.append(self.html_inline(child))
            elif tag in HTML_INLINE:
                self.in_code += tag == "code"
                parts.append(f"<{HTML_INLINE[tag]}>{self.html_inline(child)}</{HTML_INLINE[tag]}>")
                self.in_code -= tag == "code"
            else:
                parts.append(self.html_inline(child))
            parts.append(html_escape(clear(child.tail or ""), quote=False))
        return "".join(parts)

    def link(self, el):
        href = next((v for k, v in el.attrib.items() if local(k) == "href"), "") or ""
        if href.startswith("#") and href[1:] in self.notes:
            return ("" if is_mark(el) else self.inline(el)) + f"[^{self.notes[href[1:]]}]"
        text = self.inline(el)
        if href.startswith("#") and href[1:] in self.targets and text.strip():
            return f"[{text}](#{self.targets[href[1:]]})"
        if WEB_LINK.match(href) and not re.search(r"[\s<>]", href):
            return f"[{text}](<{href}>)"
        return text

    def anchor(self, el):
        """The anchor in front of the text of el, if a link inside the book leads there."""
        target = el.get("id")
        if target not in self.targets or target in self.placed:
            return ""
        self.placed.add(target)
        return f'<a id="{self.targets[target]}"></a>'

    def para(self, el, prefix="", before="", after=""):
        text = trimmed(self.inline(el))
        if text:
            self.add([self.anchor(el) + before + escape_start(text) + after], prefix)

    def list_line(self, el, item, lists, prefix):
        """The first paragraph of an item of a list. lists: see block."""
        last = None  # the item before it in the same list
        inside = bool(lists)
        while lists and lists[-1][0] >= item.level:
            last = lists.pop()
        last = last[2] if last is not None and last[0] == item.level else None
        room = lists[-1][1] if lists else 0
        bullet, number = item.kind == "bullet", item.kind == "decimal"
        if not bullet and not number:  # Markdown knows no lists with letters: the letter stays in the text
            self.para(el, prefix + " " * room)
            lists.append([item.level, room, item])
            return
        extras.take_label(el)
        text = trimmed(self.inline(el))
        if not text:
            return
        mark = "- " if bullet else f"{item.number}{item.sign or '.'} "
        apart = number and last is not None and last.kind == item.kind and last.sign == item.sign and item.number != last.number + 1
        if apart:  # another list, whose numbers would go on from those of the one before
            self.add(["<!-- -->"], prefix + " " * room)
        elif inside and self.lines and not self.lines[-1] and (bullet or last is not None and last.kind == "decimal" or item.number == 1) \
                and self.listed == len(self.lines):
            self.lines.pop()
        blank = len(self.lines)
        self.lines.append((prefix + " " * room + mark + self.anchor(el) + escape_start(text)).rstrip())
        if blank and self.lines[blank - 1] and not inside:
            self.lines.insert(blank, prefix.rstrip())
        self.lines.append("")
        self.listed = len(self.lines)  # the next item can follow without an empty line
        lists.append([item.level, room + max(4, len(mark)), item])

    def heading(self, title_el, level, prefix=""):
        text = title_text(title_el)
        if not text:
            return
        anchor = slug(text, self.slugs)
        if 1 <= level <= self.options.toc_levels:
            self.toc.append((level, text, anchor))
        for p in title_el:
            place = self.anchor(p)
            if place:
                self.add([place], prefix)
        # A heading is one line in Markdown; a title of several lines keeps its breaks as <br>.
        inner = "<br>".join(t for t in (self.inline(p).strip() for p in title_el if local(p.tag) == "p") if t)
        self.add(["#" * max(1, min(extras.own_level(title_el, level), 6)) + " " + inner.strip()], prefix)

    # ---------- blocks ----------
    def block(self, el, depth, prefix="", notes=False):
        parent = local(el.tag)
        code = {} if notes else self.code_blocks(el)
        passed = 0  # children before this one are written
        lists = []  # the items of lists that the next paragraph can belong to: [level, how far its text is set in, Item]
        outer = prefix
        for n, child in enumerate(el):
            fb2_cancel.check()
            if n >= passed:
                item = extras.list_item(child.get(extras.LIST)) if local(child.tag) == "p" else None
                if item is not None and item.kind != "more":
                    self.list_line(child, item, lists, outer)
                    continue
                while lists and (item is None or lists[-1][0] > item.level):
                    lists.pop()
                prefix = outer + " " * (lists[-1][1] if lists else 0)
            if n in code:
                lines, count = code[n]
                passed = n + count
                fence = "`" * max(3, 1 + max(map(len, re.findall("`+", "\n".join(lines))), default=0))
                self.add([fence, *lines, fence], prefix)
            if n < passed:
                continue
            tag = local(child.tag)
            place = self.anchor(child)
            if place:
                self.add([place], prefix)
            if tag == "section":
                if notes and child.get("id") in self.notes:
                    self.note(child)
                else:
                    self.block(child, depth + 1, prefix, notes)
            elif tag == "title":
                if parent == "body" and depth == 0 and extras.skips_title(self.root, self.options):
                    continue
                if parent == "section" and not notes or parent == "body":
                    self.heading(child, depth, prefix)
                else:
                    for p in child:
                        if local(p.tag) == "p":
                            self.para(p, prefix, "**", "**")
            elif tag in ("p", "v"):
                self.para(child, prefix)
            elif tag in ("subtitle",):
                self.para(child, prefix, "**", "**")
            elif tag in ("text-author", "date"):
                self.para(child, prefix, "*", "*")
            elif tag == "image":
                text = self.picture(child)
                if text:
                    self.add([text], prefix)
            elif tag in ("epigraph", "cite"):
                self.blank()
                start = len(self.lines)
                self.block(child, depth, "", notes)
                quoted = self.lines[start:]
                while quoted and not quoted[-1]:
                    quoted.pop()
                self.lines[start:] = [prefix + ("> " + line if line else ">") for line in quoted]
                self.lines.append("")
            elif tag == "poem":
                self.block(child, depth, prefix, notes)
            elif tag == "stanza":
                verses = []
                for v in child:
                    if local(v.tag) == "v":
                        text = self.inline(v).strip(" \n")
                        if text:
                            verses.append(self.anchor(v) + escape_start(text))
                    elif local(v.tag) == "subtitle":
                        verses.append(self.anchor(v) + "**" + self.inline(v).strip() + "**")
                    elif local(v.tag) == "title":
                        verses.extend(self.anchor(p) + "**" + self.inline(p).strip() + "**" for p in v if local(p.tag) == "p")
                if verses:  # a backslash at the end of a line keeps the next verse on its own line
                    self.add([v + "\\" for v in verses[:-1]] + verses[-1:], prefix)
            elif tag == "annotation":
                self.block(child, depth, prefix, notes)
            elif tag == "table":
                self.table(child, prefix)

    def table(self, el, prefix):
        rows = [[c for c in row if local(c.tag) in ("td", "th")] for row in el if local(row.tag) == "tr"]
        rows = [r for r in rows if r]
        if not rows:
            return
        header = all(local(c.tag) == "th" for c in rows[0]) and \
            not any(local(c.tag) == "th" for r in rows[1:] for c in r)
        if not header or any(span_attr(c, "colspan") or span_attr(c, "rowspan") for r in rows for c in r):
            # A Markdown table always has one header row and cannot join cells; an HTML table can do
            # both, and Markdown allows it. Markdown marks do not work inside it, so its cells are
            # written in HTML.
            html = ["<table>"]
            for r in rows:
                cells = "".join(f"<{local(c.tag)}{span_attr(c, 'colspan')}{span_attr(c, 'rowspan')}>"
                                f"{self.anchor(c)}{trimmed(self.html_inline(c))}</{local(c.tag)}>" for c in r)
                html.append(f"<tr>{cells}</tr>")
            html.append("</table>")
            self.add(html, prefix)
            return
        width = max(len(r) for r in rows)
        lines = []
        for i, r in enumerate(rows):
            cells = [self.anchor(c) + trimmed(self.inline(c)).replace("\n", " ") for c in r] + [""] * (width - len(r))
            lines.append("| " + " | ".join(cells) + " |")
            if i == 0:
                lines.append("|" + "|".join(["---"] * width) + "|")
        self.add(lines, prefix)

    def note(self, section):
        """A note as a Markdown footnote: [^1]: text, further paragraphs indented."""
        start = len(self.lines)
        self.block(_Without(section, "title"), 2, notes=True)
        body = self.lines[start:]
        del self.lines[start:]
        while body and not body[0]:
            body.pop(0)
        while body and not body[-1]:
            body.pop()
        if not body:
            body = [""]
        first = f"[^{self.notes[section.get('id')]}]: {body[0]}".rstrip()
        self.add([first] + [("    " + line) if line else "" for line in body[1:]])

    # ---------- the book ----------
    def find_targets(self, bodies):
        """The places that links inside the book lead to, other than notes, each with an anchor name
        made only of letters, digits and hyphens, which every Markdown viewer accepts."""
        wanted = {}
        for body in bodies:
            for a in body.iter():
                if local(a.tag) != "a":
                    continue
                href = next((v for k, v in a.attrib.items() if local(k) == "href"), "") or ""
                if href.startswith("#") and href[1:] and href[1:] not in self.notes:
                    wanted.setdefault(href[1:], None)
        used = set()
        for body in bodies:
            for el in body.iter():
                target = el.get("id")
                if target in wanted and target not in self.targets and local(el.tag) in TARGET_BLOCKS:
                    name = "fb2-" + (re.sub(r"[^\w-]", "-", target, flags=re.A).strip("-") or "link")
                    while name in used:
                        name += "-x"
                    used.add(name)
                    self.targets[target] = name

    def find_notes(self, bodies):
        labels = set()
        for body in bodies[1:]:
            for section in body.iter():
                if local(section.tag) != "section" or not section.get("id"):
                    continue
                title = find(section, "title")
                label = " ".join(plain_text(p) for p in title if local(p.tag) == "p") if title is not None else ""
                label = re.sub(r"[^\w\-]", "", label.strip("[]{}() ")) or str(len(self.notes) + 1)
                if len(label) > 12 or label in labels:
                    label = str(len(self.notes) + 1)
                    while label in labels:
                        label += "a"
                labels.add(label)
                self.notes[section.get("id")] = label

    def info_lines(self, details):
        labels = INFO_LABELS.get(self.lang, INFO_LABELS["en"])
        lines = []
        for seq in details["sequences"]:
            number = ", " + labels["book"] + " " + seq["number"] if seq["number"] else ""
            lines.append(f"**{escape(labels['series'])}:** {escape(seq['name'] + number)}")
        if details["translators"]:
            lines.append(f"**{escape(labels['translator'])}:** " + escape(", ".join(details["translators"])))
        publish = details["publish"]
        place = ", ".join(v for v in (publish["publisher"], publish["city"], publish["year"]) if v)
        if place:
            lines.append(f"**{escape(labels['publisher'])}:** {escape(place)}")
        if publish["isbn"]:
            lines.append(f"**ISBN:** {escape(publish['isbn'])}")
        if lines:
            self.add([line + "\\" for line in lines[:-1]] + lines[-1:])
        if details["annotation"] is not None:
            self.block(details["annotation"], 0)

    def text(self):
        details = book_info(self.root)
        lang_el = find(self.root, "description", "title-info", "lang")
        self.lang = (lang_el.text or "").strip().lower()[:2] if lang_el is not None else ""
        bodies = [b for b in self.root if local(b.tag) == "body"]
        self.find_notes(bodies)
        self.find_targets(bodies)
        info = find(self.root, "description", "title-info")
        cover = find(info, "coverpage")
        if cover is not None and self.options.title_page:
            img = next((c for c in cover if local(c.tag) == "image"), None)
            if img is not None:
                text = self.picture(img)
                if text:
                    self.add([text])
        if bodies and find(bodies[0], "title") is None and extras.adds_title(self.root, self.options) and details["title"]:
            self.add(["# " + escape(details["title"])])
            slug(details["title"], self.slugs)  # the title's anchor is taken: a chapter of the same name gets "-1"
            authors = ", ".join(n for n in map(full_name, details["authors"]) if n)
            if authors:
                self.add(["**" + escape(authors) + "**"])
        if self.options.info_page:
            self.info_lines(details)
        contents_at = None
        for i, body in enumerate(bodies):
            if i == 0:
                for child in body:
                    if local(child.tag) == "section" and contents_at is None and (
                            not self.root.get(extras.DOCUMENT) or any(local(el.tag) == "title" for el in child.iter())):
                        self.blank()
                        contents_at = len(self.lines)
                    self.block(_Only(body, child), 0)
            else:
                if find(body, "title") is None and body.get("name") == "notes":
                    self.add(["# " + NOTE_HEADINGS.get(self.lang, "Notes")])
                self.block(body, 0, notes=True)
        if self.toc and extras.wants_contents(self.root, self.options):
            label = TOC_LABELS.get(self.lang, "Contents")
            top = min(level for level, _, _ in self.toc)
            lines = ["# " + label, ""] + [
                "    " * (level - top) + f"- [{escape(text)}](#{anchor})" for level, text, anchor in self.toc]
            slug(label, self.slugs)
            at = contents_at if contents_at is not None else len(self.lines)
            self.lines[at:at] = lines + [""]
        while self.lines and not self.lines[-1]:
            self.lines.pop()
        text = "\n".join(self.lines) + "\n"
        lost = {name for target, name in self.targets.items() if target not in self.placed}
        if lost:  # places the Markdown file has no anchor for: plain text, no link
            def plain(m):
                return m.group("text") if m.group("name") in lost else m.group()

            text = re.sub(r"\[(?P<text>(?:\\.|[^\]\\])*)\]\(#(?P<name>[\w-]+)\)", plain, text)
            text = re.sub(r'<a href="#(?P<name>[\w-]+)">(?P<text>.*?)</a>', plain, text, flags=re.S)
        return text


class _Only(list):
    """One child of an element, walked as if it were the element."""
    def __init__(self, el, child):
        super().__init__([child])
        self.tag = el.tag


class _Without(list):
    """An element without its children of one kind."""
    def __init__(self, el, tag):
        super().__init__([c for c in el if local(c.tag) != tag])
        self.tag = el.tag


def picture_folder(out):
    """The folder next to the .md file that holds its pictures."""
    out = Path(out)
    return out.with_name(out.stem + "_files")


def write_markdown(root, out, options, final=None):
    """Write the book as Markdown to out, its pictures into the folder picture_folder(out); the
    text links to picture_folder(final), the name the file will have in the end. Returns warnings."""
    out = Path(out)
    folder = picture_folder(final or out)
    writer = MarkdownWriter(root, options, folder.name)
    text = writer.text()
    with open(out, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(text)
    if writer.pictures.image_files:
        target = picture_folder(out)
        target.mkdir(exist_ok=True)
        for name, _, data in writer.pictures.image_files:
            (target / name.split("/")[-1]).write_bytes(data)
    return writer.pictures.warnings
