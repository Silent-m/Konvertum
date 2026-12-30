"""Plain text (.txt) output for fb2_to_docx.

The book is written as plain lines: the title and authors first, then each chapter with its
heading, one line per paragraph, and the notes at the end. Lines end in Windows style (CR LF).
"""
import re

import fb2_cancel
import fb2_rules
import book_extras as extras
from book_extras import clean_code
from fb2_to_docx import INFO_LABELS, book_info, clean, find, full_name, local, pieces_of, plain_text, shown_text

TEXT_ENCODINGS = {  # name in Settings and on the command line: Python codec, byte order mark
    "utf-8": ("utf-8", False),
    "utf-8-bom": ("utf-8", True),
    "windows-1251": ("cp1251", False),
    "koi8-r": ("koi8_r", False),
    "utf-16": ("utf-16", False),  # Python writes the byte order mark itself
}
NOTE_HEADINGS = {"ru": "Примечания", "uk": "Примітки", "be": "Заўвагі", "fr": "Notes", "de": "Anmerkungen", "es": "Notas",
                 "it": "Note", "pl": "Przypisy", "he": "הערות", "ar": "الهوامش", "fa": "یادداشت‌ها", "ur": "حواشی"}


CODE_SPACE = "\0"  # a space of program code, until its line is ready; no book can hold this sign


def drawn_words(image):
    """The words in a drawing, or what the book says of it. Of other pictures nothing is told."""
    address = next((v for k, v in image.attrib.items() if local(k) == "href"), "")
    return clean(image.get("alt") or "") if address.startswith("#drawing") else ""


def starts_with_part(el):
    """True if a paragraph starts with a picture or program code: the space after it does not set the paragraph in."""
    return next((side is None for part, side in pieces_of(el, True) if side is None or getattr(part, side)), False)


class TextWriter:
    def __init__(self, root, options):
        self.root = root
        self.options = options
        self.lines = []
        self.lang = ""

    def blank(self, count=1):
        """Make sure the text ends with at least count empty lines (none at the very start)."""
        if not self.lines:
            return
        have = 0
        for line in reversed(self.lines):
            if line:
                break
            have += 1
        self.lines.extend([""] * max(0, count - have))

    def inline(self, el):
        """The text of a paragraph; note links keep their mark, as [1]. The spaces of program code are written as CODE_SPACE."""
        parts = [el.text or ""]
        for child in el:
            tag = local(child.tag)
            if tag == "a" and child.get("type") == "note":
                mark = plain_text(child)
                parts.append(f"[{mark}]" if mark and not mark.startswith("[") else mark)
            elif tag == "code":
                parts.append(clean_code(self.inline(child)).replace(" ", CODE_SPACE))
            elif tag != "image":
                parts.append(self.inline(child))
            elif drawn_words(child):  # as words of their own, not joined with the neighbours
                before, after = "".join(parts)[-1:], (child.tail or "")[:1]
                parts.append((" " if before and not before.isspace() else "") + drawn_words(child)
                             + ("" if after.isspace() or not after and child.getnext() is None else " "))
            tail = child.tail or ""
            if tag == "image" and tail.startswith(" ") and next((p for p in reversed(parts) if p), "").endswith(" "):
                tail = tail[1:]  # the spaces on both sides of a picture that is not shown here
            parts.append(tail)
        return "".join(parts)

    def line(self, el):
        """The text of a paragraph or a cell as a line of the file."""
        text = shown_text(self.inline(el)).rstrip(" ")
        if not fb2_rules.now().all_spaces or starts_with_part(el):
            text = text.lstrip(" ")
        return text.replace(CODE_SPACE, " ").rstrip(" ")

    def para(self, el, prefix=""):
        text = self.line(el)
        if text:
            self.lines.append(prefix + text)

    def heading(self, text):
        self.blank(2)
        self.lines.append(text)
        self.blank()

    def note(self, section, prefix):
        """A note as one block: its short label, such as [1], before its first line."""
        title = find(section, "title")
        label = " ".join(plain_text(p) for p in title if local(p.tag) == "p") if title is not None else ""
        start = len(self.lines)
        self.blank()
        self.block([c for c in section if local(c.tag) != "title"], prefix, notes=True)
        first = next((i for i in range(start, len(self.lines)) if self.lines[i]), None)
        if first is not None and label:
            mark = label if label.startswith("[") else f"[{label}]"
            self.lines[first] = f"{mark} {self.lines[first].lstrip()}"

    def block(self, el, prefix="", notes=False):
        tag_of_el = local(el.tag) if hasattr(el, "tag") else "section"
        for child in el:
            fb2_cancel.check()
            tag = local(child.tag)
            if tag == "section":
                title = find(child, "title")
                label = " ".join(plain_text(p) for p in title if local(p.tag) == "p") if title is not None else ""
                if notes and len(label) <= 8:
                    self.note(child, prefix)
                else:
                    self.block(child, prefix, notes)
                    self.blank()
            elif tag == "title":
                lines = [shown_text("".join(p.itertext())).strip(" ") for p in child if local(p.tag) == "p"]
                lines = [line for line in lines if line]
                if lines and (tag_of_el != "body" or not extras.skips_title(self.root, self.options)):
                    if tag_of_el in ("body", "section"):
                        self.heading("\r\n".join(lines))
                    else:
                        self.para(child, prefix)
            elif tag in ("p", "v", "subtitle", "text-author", "date"):
                self.para(child, prefix)
            elif tag == "empty-line":
                self.lines.append("")
            elif tag == "image" and drawn_words(child):
                self.lines.append(prefix + drawn_words(child))
            elif tag in ("epigraph", "cite"):
                self.blank()
                self.block(child, prefix + "    ", notes)
                self.blank()
            elif tag in ("poem", "annotation"):
                self.block(child, prefix, notes)
            elif tag == "stanza":
                self.block(child, prefix, notes)
                self.blank()
            elif tag == "table":
                for row in child:
                    cells = [self.line(c) for c in row]
                    self.lines.append(prefix + " | ".join(cells))
                self.blank()

    def info_lines(self, details):
        labels = INFO_LABELS.get(self.lang, INFO_LABELS["en"])
        for seq in details["sequences"]:
            number = ", " + labels["book"] + " " + seq["number"] if seq["number"] else ""
            self.lines.append(f"{labels['series']}: {seq['name']}{number}")
        if details["translators"]:
            self.lines.append(f"{labels['translator']}: " + ", ".join(details["translators"]))
        publish = details["publish"]
        place = ", ".join(v for v in (publish["publisher"], publish["city"], publish["year"]) if v)
        if place:
            self.lines.append(f"{labels['publisher']}: {place}")
        if publish["isbn"]:
            self.lines.append(f"ISBN: {publish['isbn']}")
        if details["annotation"] is not None:
            self.blank()
            self.block(details["annotation"])
        self.blank(2)

    def text(self):
        details = book_info(self.root)
        lang_el = find(self.root, "description", "title-info", "lang")
        self.lang = (lang_el.text or "").strip().lower()[:2] if lang_el is not None else ""
        if self.options.info_page:
            self.info_lines(details)
        bodies = [b for b in self.root if local(b.tag) == "body"]
        for i, body in enumerate(bodies):
            if i == 0:
                if find(body, "title") is None and extras.adds_title(self.root, self.options):
                    if details["title"]:
                        self.lines.append(details["title"])
                    authors = [n for n in map(full_name, details["authors"]) if n]
                    if authors:
                        self.lines.append(", ".join(authors))
                    self.blank(2)
            else:
                self.blank(2)
                if find(body, "title") is None and body.get("name") == "notes":
                    self.heading(NOTE_HEADINGS.get(self.lang, "Notes"))
            self.block(body, notes=i > 0)
        while self.lines and not self.lines[-1]:
            self.lines.pop()
        return "\r\n".join(self.lines) + "\r\n"


def write_text(root, out, options):
    """Write the book as plain text to out; return warnings in plain words."""
    codec, bom = TEXT_ENCODINGS[options.text_encoding]
    text = TextWriter(root, options).text()
    data = text.encode(codec, errors="replace")
    warnings = []
    if codec not in ("utf-8", "utf-16"):
        lost = sum(1 for ch in set(text) if ch.encode(codec, errors="replace") == b"?" and ch != "?")
        if lost:
            warnings.append(f"Some characters cannot be written in {options.text_encoding} ({lost} different "
                            "ones) and became \"?\". Choose UTF-8 to keep every character.")
    with open(out, "wb") as f:
        f.write((b"\xef\xbb\xbf" if bom else b"") + data)
    return warnings
