"""Changes made to the text of a Word document (.docx) before docx_to_fb2 reads it, so that it has only to read what it
knows: large first letters join their paragraph, fields without a text get one, a second mark of a note becomes a mark
again, and the lines of the index become links."""
import re

from lxml import etree

import book_extras as extras
import fb2_cancel
import word_fields
import word_index

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
AGAIN = "again"  # attribute of a mark of a note: another one stands before it; holds the text that Word shows for it
MAX_FIELDS = 1000  # inside each other
MAX_INSTRUCTION = 20_000
BETWEEN = {"bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd"}  # these show nothing


def w(name):
    return "{%s}%s" % (W, name)


def local(el):
    return el.tag.rpartition("}")[2] if isinstance(el.tag, str) else ""


def value(el, path):
    found = el.find("/".join(map(w, path.split("/"))))
    return found.get(w("val")) if found is not None else None


# ---------- large first letters ----------
def join_first_letters(root):
    """Word keeps a large first letter (a drop cap) in a paragraph of its own. Put it back at the start of the paragraph it
    belongs to, in the size of the text."""
    for frame in list(root.iter(w("framePr"))):
        fb2_cancel.check()
        if frame.get(w("dropCap")) not in ("drop", "margin"):
            continue
        props = frame.getparent()
        p = props.getparent()
        if local(props) != "pPr" or local(p) != "p" or p.getparent() is None:
            continue
        after = p.getnext()
        while after is not None and local(after) in BETWEEN:
            after = after.getnext()
        if after is None or after.tag != w("p") or is_first_letter(after):
            continue  # one such letter after the other: each would carry all those before it along
        for look in p.iterfind(f"{w('r')}/{w('rPr')}"):
            for name in ("sz", "szCs", "position", "spacing", "w", "kern", "fitText"):
                for el in look.findall(w(name)):
                    look.remove(el)
        own = after.find(w("pPr"))
        page = props.find(w("pageBreakBefore"))
        if page is not None:
            if own is None:
                own = etree.Element(w("pPr"))
                after.insert(0, own)
            if own.find(w("pageBreakBefore")) is None:
                own.append(page)
        content = [child for child in p if child is not props]
        start = 0 if own is None else 1
        after[start:start] = content
        p.getparent().remove(p)


def is_first_letter(p):
    frame = p.find(f"{w('pPr')}/{w('framePr')}")
    return frame is not None and frame.get(w("dropCap")) in ("drop", "margin")


# ---------- fields ----------
class Field:
    def __init__(self, begin, around):
        self.begin, self.around = begin, around
        self.instruction, self.size = [], 0
        self.separate = self.end = None
        self.shown = []  # the elements of its result that show something
        self.inside = False  # in the instruction of the field around it

    def text(self):
        return "".join(self.instruction)


SHOWN = [w(name) for name in ("t", "sym", "drawing", "pict", "object", "footnoteReference", "endnoteReference", "noBreakHyphen")]


def fields_of(root):
    """The fields of the text, in the order in which they end."""
    now = None
    depth = 0
    for el in list(root.iter(w("fldChar"), w("instrText"), "{%s}oMath" % M, *SHOWN)):
        kind = el.get(w("fldCharType")) if el.tag == w("fldChar") else None
        if kind == "begin":
            depth += 1
            if depth > MAX_FIELDS:
                return
            around, now = now, Field(el, now)
            now.inside = around is not None and (around.separate is None or around.inside)
        elif now is None:
            continue
        elif kind == "separate":
            now.separate = el
        elif kind == "end":
            now.end = el
            done, now = now, now.around
            depth -= 1
            yield done
        elif el.tag == w("instrText"):
            if now.separate is None and now.size < MAX_INSTRUCTION:
                now.instruction.append(el.text or "")
                now.size += len(el.text or "")
        elif el.tag != w("t") or (el.text or "").strip():
            field = now
            while field is not None and field.separate is not None:
                field.shown.append(el)
                field = field.around


def form_of(field):
    """The word_fields.Form that comes with the field of an older form, or None."""
    data = field.begin.find(w("ffData"))
    if data is None:
        return None
    box, choices = data.find(w("checkBox")), data.find(w("ddList"))
    if box is not None:
        said = next((el for el in (box.find(w("checked")), box.find(w("default"))) if el is not None), None)
        return word_fields.Form("check", said is not None and said.get(w("val"), "true").lower() not in ("0", "false", "off"))
    if choices is not None:
        items = [el.get(w("val")) or "" for el in choices.iterfind(w("listEntry"))][:word_fields.MAX_ITEMS]
        chosen = value(choices, "result") or value(choices, "default") or "0"
        return word_fields.Form("list", int(chosen) if re.fullmatch(r"\d{1,5}", chosen) else 0, items)
    return None


def paragraph_of(el):
    while el is not None and el.tag != w("p"):
        el = el.getparent()
    return el


def show_fields(root, shown, level):
    """Give the fields that Word works out anew each time the text that they show. shown: the word_fields.Shown of the
    document; level: a function for the level of a paragraph that is a heading, or None."""
    for field in list(fields_of(root)):
        fb2_cancel.check()
        if field.shown or field.inside:
            continue
        instruction = field.text()
        kind = word_fields.name_of(instruction)
        if kind not in word_fields.KINDS:
            continue
        p = paragraph_of(field.end)
        parts = shown.parts(instruction, form_of(field), level(p) or 0 if kind.startswith("AUTONUM") and p is not None else 0)
        if not parts:
            continue
        run = field.end.getparent()
        if field.separate is None:
            mark = etree.Element(w("fldChar"))
            mark.set(w("fldCharType"), "separate")
            field.end.addprevious(mark)
        for what, made in parts:
            if what == "text":
                text = etree.Element(w("t"))
                text.text = made
                field.end.addprevious(text)
            else:
                run.addnext(made)


# ---------- notes ----------
def mark_notes_again(root, texts):
    """Make marks of the same note of the cross-references to notes that look like its mark, in root and in the texts of
    the notes."""
    waiting = [field for part in (root, *texts) for field in fields_of(part) if word_fields.name_of(field.text()) == "NOTEREF"]
    if not waiting:
        return
    notes, open_now = {}, {}  # name of a bookmark -> its note; number of a bookmark -> its name
    for el in root.iter(w("bookmarkStart"), w("bookmarkEnd"), w("footnoteReference"), w("endnoteReference")):
        if el.tag == w("bookmarkStart"):
            open_now[el.get(w("id"))] = el.get(w("name"))
        elif el.tag == w("bookmarkEnd"):
            open_now.pop(el.get(w("id")), None)
        else:
            for name in open_now.values():
                notes.setdefault(name, el)
            if len(open_now) > MAX_FIELDS:  # a damaged file
                open_now.clear()
    for field in waiting:
        fb2_cancel.check()
        name, is_mark = extras.note_reference(field.text()) or (None, False)
        note = notes.get(name)
        shown = [el for el in field.shown if el.tag == w("t")]
        if note is None or not shown or len(shown) != len(field.shown):
            continue
        if not is_mark and not all(map(is_raised, shown)):
            continue  # such as "see note 5"
        mark = etree.Element(note.tag)
        mark.set(w("id"), note.get(w("id")) or "")
        mark.set(AGAIN, "".join(el.text or "" for el in shown))
        shown[0].getparent().replace(shown[0], mark)
        for el in shown[1:]:
            el.getparent().remove(el)


def is_raised(text):
    run = text.getparent()
    return value(run, "rPr/vertAlign") == "superscript" or (value(run, "rPr/rStyle") or "").lower() in (
        "footnotereference", "endnotereference", "footnoteanchor", "endnoteanchor")


# ---------- index ----------
def link_index(root, texts, style_name):
    """Make links of the page numbers in the index; returns the names of the places that they lead to. style_name: a
    function for the name of the style of a paragraph."""
    marks, lines = [], {}
    for part in (root, *texts):
        for field in fields_of(part):
            instruction = field.text()
            if word_index.is_index(instruction) and field.separate is not None:
                p, last = paragraph_of(field.separate), paragraph_of(field.end)
                while p is not None:
                    if p.tag == w("p"):
                        lines[p] = None
                    if p is last:
                        break
                    p = p.getnext()
                    if len(lines) > word_index.MAX_PLACES:
                        break
            elif word_index.WORD.match(instruction):
                marks.append((field, instruction))
    if not marks or not lines:
        return set()
    index, names, places = word_index.Index(), set(), {}
    for field, instruction in marks:
        fb2_cancel.check()
        levels, p, run = word_index.entry(instruction), paragraph_of(field.begin), field.begin.getparent()
        if levels is None or p is None or p in lines or run.getparent() is None:
            continue
        if p not in places:  # one name for all marks in a paragraph
            places[p] = f"_IndexPlace{len(places) + 1}"
            mark = etree.Element(w("bookmarkStart"))
            mark.set(w("name"), places[p])
            run.addprevious(mark)
        index.add(levels, places[p])
    for p in lines:
        fb2_cancel.check()
        if next(p.iter(w("hyperlink")), None) is not None:
            continue
        pieces = [el for el in p.iter(w("t"), w("tab")) if el.getparent().tag == w("r")]
        style = word_index.LEVEL.match(style_name(p))
        found = index.line("".join("\t" if el.tag == w("tab") else el.text or "" for el in pieces), int(style[1]) if style else 1)
        if not found:
            continue
        start, end, leads_to = found
        names.update(leads_to)
        at, rest = 0, None  # rest: the first run after the page numbers
        for el in pieces:
            size = 1 if el.tag == w("tab") else len(el.text or "")
            a, b = max(start - at, 0), min(end - at, size)
            if a < b:
                run = el.getparent()
                if el.tag == w("tab"):
                    run.remove(el)
                else:
                    after = el.text[b:]
                    el.text = el.text[:a]
                    if after:
                        rest = split_run(run, el, after)
            elif at >= end and rest is None:
                rest = el.getparent()
            at += size
        if len(leads_to) == 1:
            stop = rest if rest is not None and rest.getparent() is p else None
            whole = [child for child in p[:p.index(stop) if stop is not None else None] if child.tag != w("pPr")]
            made = [link_to(leads_to[0], whole)]
            p.insert(1 if len(p) and p[0].tag == w("pPr") else 0, made[0])
        else:
            made = [link_to(name, [run_of(text)]) if name else run_of(text) for text, name in word_index.lengths_of(leads_to)]
            if rest is not None:
                for el in made:
                    rest.addprevious(el)
            else:
                p.extend(made)
    return names


def split_run(run, el, text):
    """A new run after run with its look and the text, which stood in it after the element el."""
    new = run_of(text)
    look = run.find(w("rPr"))
    if look is not None:
        new.insert(0, etree.fromstring(etree.tostring(look, with_tail=False)))
    new.extend(list(el.itersiblings()))
    run.addnext(new)
    return new


def run_of(text):
    run = etree.Element(w("r"))
    etree.SubElement(run, w("t")).text = text
    return run


def link_to(name, content):
    link = etree.Element(w("hyperlink"))
    link.set(w("anchor"), name)
    link.extend(content)
    return link
