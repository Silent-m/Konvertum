"""Text that an EPUB book holds but does not show: its style sheet, or the text itself, says display: none.

Such text is left out only where that is sure to be right. It stays if a link leads to it (a note that opens in a window of its
own), if it is a note or a heading, if a program or another rule of the style sheet may show it (in some readers, or after a
click), or if so much of the book is hidden that the style sheet must be wrong."""
import re

import fb2_cancel

SAID = re.compile(r"(?:^|;)\s*(display|visibility)\s*:\s*([a-z-]+)\s*(!\s*important)?", re.I)
HIDING = {"display": "none", "visibility": "hidden"}  # each hides by itself, whatever the other one says
FOR_ALL = {"", "all", "screen"}  # the media of a style sheet that every reader follows
SIMPLE = re.compile(r"\s*([a-z][a-z0-9]*|\*)?([.#][\w-]+)\s*", re.I)  # p.note, .note or #note
MARK = re.compile(r"[.#][\w-]+")
KEPT = {"h1", "h2", "h3", "h4", "h5", "h6", "nav", "body", "html", "head", "rp", "rt", "script", "style"}
MAX_SHARE = 0.05  # of the letters of the book; if more of them were hidden, all are kept
ALWAYS_ALLOWED = 2000  # letters that may be hidden, however short the book is
HARMLESS = re.compile(r"kobo", re.I)  # the program that Kobo puts into every page of its books


def name_of(el):
    return el.tag.rpartition("}")[2].lower() if isinstance(el.tag, str) else ""


def said(declarations):
    """(properties that hide the element, properties that show it) of the declarations: of several for one property, the last one
    counts, but one that is marked as important comes first."""
    last, important = {}, set()
    for name, value, mark in SAID.findall(declarations):
        name = name.lower()
        if mark or name not in important:
            last[name] = value.lower()
        if mark:
            important.add(name)
    hiding = {name for name, value in last.items() if value == HIDING[name]}
    return hiding, {name for name, value in last.items() if name not in hiding and (name == "display" or value == "visible")}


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
    """What style sheets hide, {(property, kind of element or "", ".class" or "#id")}, and show, {(property, ".class" or "#id")}."""

    def __init__(self):
        self.hidden, self.shown = set(), set()

    def add(self, sheet):
        if not re.search("display|visibility", sheet, re.I):
            return
        for head, body, some in rules(sheet):
            fb2_cancel.check()
            hiding, showing = said(body)
            for selector in head.split(",") if hiding or showing else ():
                simple = None if some else SIMPLE.fullmatch(selector)
                if simple:
                    self.hidden.update((name, (simple[1] or "").lower().replace("*", ""), simple[2]) for name in hiding)
                self.shown.update((name, mark) for name in showing for mark in MARK.findall(selector))

    def hides(self, el):
        """The properties that hide the element: "display", "visibility", both or none."""
        hiding = said(el.get("style") or "")[0]
        if el.get("hidden") is not None and el.get("hidden").strip().lower() not in ("until-found", "false"):
            hiding.add("display")
        kind = name_of(el)
        hiding.update(name for name in HIDING for mark in marks_of(el) for k in ("", kind) if (name, k, mark) in self.hidden)
        return hiding - self.shows(el)

    def shows(self, el):
        """The properties by which a rule or the element itself says that it is shown."""
        return said(el.get("style") or "")[1] | {name for name in HIDING for mark in marks_of(el) if (name, mark) in self.shown}


def marks_of(el):
    return ["." + name for name in (el.get("class") or "").split()] + ["#" + (el.get("id") or "")]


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
            hiding = own.hides(el) if name_of(el) not in KEPT else None
            if hiding:
                inside = el
                hidden.append((el, hiding))
        if not hidden or is_active(root):
            continue
        for el, hiding in hidden:
            if not any((page, part.get("id")) in targets or (page, part.get("name")) in targets or name_of(part) in KEPT - {"rp", "rt"}
                       or is_note(part) or part is not el and own.shows(part) & hiding for part in el.iter() if isinstance(part.tag, str)):
                found.append(el)
    if sum(map(letters, found)) > max(ALWAYS_ALLOWED, MAX_SHARE * whole):
        return
    for el in found:
        if el.getparent() is not None:
            take_out(el)
