"""Text that an EPUB book holds but does not show: its style sheet, or the text itself, says display: none.

Such text is left out only where that is sure to be right. It stays if a link leads to it (a note that opens in a window of its
own), if it is a note or a heading, if a program or another rule of the style sheet may show it (in some readers, or after a
click), or if so much of the book is hidden that the style sheet must be wrong."""
import re

import fb2_cancel

NONE = re.compile(r"(?:^|;)\s*(?:display\s*:\s*none|visibility\s*:\s*hidden)\b", re.I)
SHOWN = re.compile(r"(?:^|;)\s*(?:display\s*:\s*(?!none\b)[a-z]|visibility\s*:\s*visible)", re.I)
SAID = re.compile(r"(?:^|;)\s*(display|visibility)\s*:\s*([a-z-]+)", re.I)
FOR_ALL = {"", "all", "screen"}  # the media of a style sheet that every reader follows
SIMPLE = re.compile(r"\s*([a-z][a-z0-9]*|\*)?([.#][\w-]+)\s*", re.I)  # p.note, .note or #note
MARK = re.compile(r"[.#][\w-]+")
KEPT = {"h1", "h2", "h3", "h4", "h5", "h6", "nav", "body", "html", "head", "rp", "rt", "script", "style"}
MAX_SHARE = 0.05  # of the letters of the book; if more of them were hidden, all are kept
ALWAYS_ALLOWED = 2000  # letters that may be hidden, however short the book is
HARMLESS = re.compile(r"kobo", re.I)  # the program that Kobo puts into every page of its books


def name_of(el):
    return el.tag.rpartition("}")[2].lower() if isinstance(el.tag, str) else ""


def hiding(declarations):
    """True if the declarations hide the element: of several that say whether it is shown, the last one counts."""
    last = {name.lower(): value.lower() for name, value in SAID.findall(declarations)}
    return last.get("display") == "none" or last.get("visibility") == "hidden" and "display" not in last


def for_all(el):
    """True if the style sheet of a <style> or <link> element counts in every reader."""
    return (el.get("media") or "").strip().lower() in FOR_ALL


def rules(sheet):
    """(selectors, declarations, True if they count only for some readers) of a style sheet."""
    sheet = re.sub(r"/\*.*?(?:\*/|\Z)", "", sheet, flags=re.S)
    heads, begin = [], 0
    for m in re.finditer(r"[{}]", sheet):
        piece, begin = sheet[begin:m.start()], m.end()
        if m.group() == "{":
            heads.append(piece.rpartition(";")[2].strip())
        elif heads:
            head = heads.pop()
            if not head.startswith("@"):
                yield head, piece, bool(heads)


class Rules:
    """What style sheets hide and show: {(kind of element or "", ".class" or "#id")}."""

    def __init__(self):
        self.hidden, self.shown = set(), set()

    def add(self, sheet):
        if not NONE.search(sheet.replace("{", ";")):
            return
        for head, body, some in rules(sheet):
            fb2_cancel.check()
            for selector in head.split(","):
                if hiding(body) and not some:
                    simple = SIMPLE.fullmatch(selector)
                    if simple:
                        self.hidden.add(((simple[1] or "").lower().replace("*", ""), simple[2]))
                elif SHOWN.search(body):
                    self.shown.update(MARK.findall(selector))

    def hides(self, el):
        marks = ["." + name for name in (el.get("class") or "").split()] + ["#" + (el.get("id") or "")]
        if self.shows(el):
            return False
        kind = name_of(el)
        return (el.get("hidden") or "").strip().lower() not in ("until-found", "false") and el.get("hidden") is not None \
            or hiding(el.get("style") or "") or any((name, mark) in self.hidden for mark in marks for name in ("", kind))

    def shows(self, el):
        """True if a rule or the element itself says that it is shown."""
        marks = ["." + name for name in (el.get("class") or "").split()] + ["#" + (el.get("id") or "")]
        return any(mark in self.shown for mark in marks) or SHOWN.search(el.get("style") or "") is not None


def letters(el):
    return sum(len("".join(text.split())) for text in el.itertext())


def is_active(root):
    """True if a program in the page, or its reader, can show what is hidden at first."""
    for el in root.iter():
        name = name_of(el)
        if name == "script" and not HARMLESS.search((el.get("src") or "") + (el.text or "")[:2000]) or name == "trigger":
            return True
        if any(key.rpartition("}")[2].lower().startswith("on") for key in el.attrib):
            return True
    return False


def take_out(el):
    parent, before = el.getparent(), el.getprevious()
    if el.tail:
        if before is not None:
            before.tail = (before.tail or "") + el.tail
        else:
            parent.text = (parent.text or "") + el.tail
    parent.remove(el)


def leave_out(pages, sheets, targets, is_note):
    """Take the hidden text out of the pages, {name: root}. sheets: {name of the page: the texts of the style sheets that it
    follows in every reader}; targets: {(name of the page, id)} to which links lead; is_note: tells whether an element is a
    note."""
    found, whole, read = [], 0, {}
    for page, root in pages.items():
        fb2_cancel.check()
        whole += letters(root)
        linked = tuple(sheets.get(page) or ())
        if linked not in read:
            read[linked] = Rules()
            for sheet in linked:
                read[linked].add(sheet)
        own = Rules()
        own.hidden, own.shown = set(read[linked].hidden), set(read[linked].shown)
        for el in root.iter("{*}style"):
            if for_all(el):
                own.add(el.text or "")
        hidden, inside = [], None
        for el in root.iter():
            if not isinstance(el.tag, str) or inside is not None and inside in el.iterancestors():
                continue
            inside = None
            if name_of(el) not in KEPT and own.hides(el):
                inside = el
                hidden.append(el)
        if not hidden or is_active(root):
            continue
        for el in hidden:
            if not any((page, part.get("id")) in targets or (page, part.get("name")) in targets or name_of(part) in KEPT - {"rp", "rt"}
                       or is_note(part) or part is not el and own.shows(part) for part in el.iter() if isinstance(part.tag, str)):
                found.append(el)
    if sum(map(letters, found)) > max(ALWAYS_ALLOWED, MAX_SHARE * whole):
        return
    for el in found:
        if el.getparent() is not None:
            take_out(el)
