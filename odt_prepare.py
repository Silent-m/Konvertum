"""Changes made to the text of an OpenDocument file before odt_to_fb2 reads it: the tick boxes and drop-down lists that
LibreOffice takes over from Word documents get a text, and the entries of an index get names for their places."""
import re

from lxml import etree

import fb2_cancel
import word_fields
import word_index

TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
FIELD = "urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0"
MAX_MARKED = 1000  # letters of an entry that is marked in the text
MAX_BETWEEN = 1000  # elements between its two marks


def q(name):
    return "{%s}%s" % (TEXT, name)


def form_fields(text):
    for el in list(text.iter("{%s}fieldmark" % FIELD)):
        fb2_cancel.check()
        kind = (el.get("{%s}type" % FIELD) or "").rpartition(".")[2]
        said = [((param.get("{%s}name" % FIELD) or "").rpartition(".")[2], param.get("{%s}value" % FIELD) or "")
                for param in el.iterfind("{%s}param" % FIELD)]
        values = dict(said)
        if kind == "FORMCHECKBOX":
            form = word_fields.Form("check", values.get("Checkbox_Checked") == "true")
        elif kind == "FORMDROPDOWN":
            chosen = values.get("Dropdown_Selected", "0")
            form = word_fields.Form("list", int(chosen) if re.fullmatch(r"\d{1,5}", chosen) else 0,
                                    [value for name, value in said if name == "Dropdown_ListEntry"])
        else:
            continue
        shown = etree.Element(q("span"))
        shown.text, shown.tail = form.text(), el.tail
        el.getparent().replace(el, shown)


def index_entries(text):
    """(word_index.Index, the lines of the index) of the text, or (None, ()) if it has none."""
    lines = {p for found in text.iter(q("alphabetical-index")) for p in found.iter(q("p"))}
    if not lines:
        return None, ()
    index = word_index.Index()
    for mark in list(text.iter(q("alphabetical-index-mark"), q("alphabetical-index-mark-start"))):
        fb2_cancel.check()
        words = mark.get(q("string-value"))
        if words is None:
            words = marked(mark)
        if not words.strip() and mark.get(q("key1")) and not mark.get(q("key2")):  # as LibreOffice takes one over from Word
            levels = word_index.levels_of(mark.get(q("key1")))
        else:
            keys = (mark.get(q("key1")) or "", mark.get(q("key2")) or "", words)
            levels = tuple(filter(None, map(word_index.plain, keys)))
        if levels:
            place = etree.Element(q("bookmark"))
            place.set(q("name"), f"_IndexPlace{index.count + 1}")
            index.add(levels, place.get(q("name")))
            mark.addprevious(place)
    return index, lines


def marked(mark):
    """The text between the two marks of an entry."""
    p = mark.getparent()
    while p is not None and p.tag not in (q("p"), q("h")):
        p = p.getparent()
    if p is None:
        return ""
    found, el, steps, inside = "", mark, 0, False
    while len(found) <= MAX_MARKED and steps <= MAX_BETWEEN:  # the elements after the mark, in the order of the text
        steps += 1
        if inside and len(el):
            el = el[0]
        else:
            while True:
                found += el.tail or ""
                if el.getnext() is not None:
                    el = el.getnext()
                    break
                el = el.getparent()
                if el is None or el is p:
                    return found if len(found) <= MAX_MARKED else ""  # the entry has no end in its paragraph
        if el.tag == q("alphabetical-index-mark-end") and el.get(q("id")) == mark.get(q("id")):
            return found if len(found) <= MAX_MARKED else ""
        inside = isinstance(el.tag, str)
        found += el.text or "" if inside else ""
    return ""
