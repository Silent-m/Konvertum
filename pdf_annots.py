"""Comments, form entries and typed-in text of a PDF file.

These do not stand in the text of a page. They are annotations: objects of their own laid over the page. What the
page shows as a part of itself (the entries of a form, text typed onto the page, stamps) is put into the page, so
that it is read with the rest of the text. Comments are taken off the page and given to the words they belong to;
pdf_to_fb2 writes them. So are marks without a comment: words struck out, underlined or highlighted."""
import ctypes
import html
import logging
import re
from bisect import bisect_left, bisect_right

import fb2_cancel
from book_extras import MAX_COMMENTS

MAX_ANNOTS = 20_000  # on one page
MAX_TEXT = 200_000  # letters of one comment
MAX_BOXES = 4000  # places of marked words on one page; a mark beyond them has one place, that of the whole mark
RETURNS = re.compile(r"&#(?:13|x0*d);", re.I)  # Acrobat ends the paragraphs of a comment with them
ONE_LINE = re.compile(r"[ \t\xa0]+")


class Mark:
    """A comment, or a mark on some words. boxes: the places of the words it was put on, or that of its icon."""
    __slots__ = ("kind", "boxes", "number", "parent")

    def __init__(self, kind, boxes, parent=None):
        self.kind, self.boxes = kind, boxes
        self.parent = parent  # the place in the list of the page of the comment that this one answers
        self.number = 0  # of the comment in the book; 0 for a mark without words


def iso_date(text):
    """D:20200311101112+01'00' as 2020-03-11T10:11:12, or ""."""
    m = re.match(r"^(?:D:)?(\d{4})(\d\d)(\d\d)(\d\d)?(\d\d)?(\d\d)?", text)
    if not m:
        return ""
    year, month, day, hour, minute, second = (int(part or 0) for part in m.groups())
    if not (year and 1 <= month <= 12 and 1 <= day <= 31 and hour < 24 and minute < 60 and second < 60):
        return ""
    return f"{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}"


class Annots:
    def __init__(self, reader):
        self.reader = reader
        self.raw = raw = reader.raw
        self.words = {raw.FPDF_ANNOT_HIGHLIGHT: "highlight", raw.FPDF_ANNOT_UNDERLINE: "underline",
                      raw.FPDF_ANNOT_SQUIGGLY: "underline", raw.FPDF_ANNOT_STRIKEOUT: "strike"}
        self.notes = {raw.FPDF_ANNOT_TEXT, raw.FPDF_ANNOT_CARET, raw.FPDF_ANNOT_LINE, raw.FPDF_ANNOT_SQUARE,
                      raw.FPDF_ANNOT_CIRCLE, raw.FPDF_ANNOT_POLYGON, raw.FPDF_ANNOT_POLYLINE, raw.FPDF_ANNOT_INK}
        self.marks = {}  # number of a page -> its marks
        self.links = {}  # number of a page put together anew -> the links it had: [(box, target)]
        self.files = sum(1 for n in range(min(raw.FPDFDoc_GetAttachmentCount(reader.doc), 1000)) if self.is_file(reader.doc, n))
        self.comments = []  # (author, date, [lines]) of the comments of the book, which are numbered from 1
        self.skipped = 0  # comments beyond MAX_COMMENTS
        self.crowded = []  # numbers of the pages with annotations beyond MAX_ANNOTS that are not links
        self.form = None
        if reader.doc.get_formtype() != raw.FORMTYPE_NONE:
            log = logging.getLogger("pypdfium2")
            level = log.level
            log.setLevel(logging.ERROR)  # it tells of forms for which only an older form of the page is there
            try:
                reader.doc.init_forms()
                self.form = reader.doc.formenv
            except reader.pdfium.PdfiumError:
                pass
            finally:
                log.setLevel(level)

    def is_file(self, doc, n):
        """True if the file number n attached to the document is more than the settings with which the PDF file was made."""
        attached = self.raw.FPDFDoc_GetAttachment(doc, n)
        size = self.raw.FPDFAttachment_GetName(attached, None, 0) if attached else 0
        if not 2 < size < 10_000:
            return bool(attached)
        buf = (ctypes.c_ushort * (size // 2 + 1))()
        self.raw.FPDFAttachment_GetName(attached, buf, size)
        return not bytes(buf)[:size - 2].decode("utf-16-le", "replace").lower().endswith((".joboptions", ".icc", ".icm"))

    def text(self, annot, key):
        size = self.raw.FPDFAnnot_GetStringValue(annot, key, None, 0)
        if not 2 < size < 8 * MAX_TEXT:
            return ""
        buf = (ctypes.c_ushort * (size // 2 + 1))()
        self.raw.FPDFAnnot_GetStringValue(annot, key, buf, size)
        return bytes(buf)[:size - 2].decode("utf-16-le", "replace")

    def lines(self, annot):
        """The words of a comment, line by line."""
        text = self.text(annot, b"Contents")
        if not text.strip():
            rich = self.text(annot, b"RC")  # the same with bold letters and the like
            text = re.sub(r"<[^>]*>", "", re.sub(r"</p\s*>|<br\s*/?>", "\n", rich))
            text = html.unescape(RETURNS.sub("", text))
        text = re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", text.replace("\r\n", "\n").replace("\r", "\n"))[:MAX_TEXT]
        lines = [ONE_LINE.sub(" ", line).strip() for line in text.strip().split("\n")]
        return lines if any(lines) else []

    def boxes(self, annot, room=2000):
        """The places of the marked words, or that of the annotation itself, as places in the file. room: how many
        places of words are read at most."""
        raw, out = self.raw, []
        points = raw.FS_QUADPOINTSF()
        for n in range(min(raw.FPDFAnnot_CountAttachmentPoints(annot), 2000, room)):
            if raw.FPDFAnnot_GetAttachmentPoints(annot, n, points):
                xs, ys = (points.x1, points.x2, points.x3, points.x4), (points.y1, points.y2, points.y3, points.y4)
                out.append((min(xs), min(ys), max(xs), max(ys)))
        rect = raw.FS_RECTF()
        if not out and raw.FPDFAnnot_GetRect(annot, rect):
            out = [(min(rect.left, rect.right), min(rect.bottom, rect.top), max(rect.left, rect.right), max(rect.bottom, rect.top))]
        return out

    def over_text(self, textpage, box):
        """True if letters of the page stand in the box."""
        size = self.raw.FPDFText_GetBoundedText(textpage, box[0], box[3], box[2], box[1], None, 0)
        if size <= 0:
            return False
        buf = (ctypes.c_ushort * (size + 1))()
        self.raw.FPDFText_GetBoundedText(textpage, box[0], box[3], box[2], box[1], buf, size)
        return len("".join(bytes(buf).decode("utf-16-le", "replace").split()).strip("\0")) > 2

    def is_entry(self, page, annot):
        """True for a field of a form that is filled in."""
        raw = self.raw
        if self.form is None:
            return False
        kind = raw.FPDFAnnot_GetFormFieldType(self.form, annot)
        if kind in (raw.FPDF_FORMFIELD_CHECKBOX, raw.FPDF_FORMFIELD_RADIOBUTTON):
            return bool(raw.FPDFAnnot_IsChecked(self.form, annot))
        if kind == raw.FPDF_FORMFIELD_SIGNATURE:
            return True  # its name and date, if the page shows them
        if kind not in (raw.FPDF_FORMFIELD_TEXTFIELD, raw.FPDF_FORMFIELD_COMBOBOX, raw.FPDF_FORMFIELD_LISTBOX):
            return False
        size = raw.FPDFAnnot_GetFormFieldValue(self.form, annot, None, 0)
        if not 2 < size < 8 * MAX_TEXT:
            return False
        buf = (ctypes.c_ushort * (size // 2 + 1))()
        raw.FPDFAnnot_GetFormFieldValue(self.form, annot, buf, size)
        return bool(bytes(buf).decode("utf-16-le", "replace").strip("\0 \r\n\t"))

    def has_words(self, page, start, end):
        """True if one of the annotations of a page from start to end may be a comment, a mark or a part of its text."""
        raw = self.raw
        kinds = {*self.words, *self.notes, raw.FPDF_ANNOT_FREETEXT, raw.FPDF_ANNOT_STAMP, raw.FPDF_ANNOT_WIDGET}
        for n in range(start, end):
            if n % 1000 == 0:
                fb2_cancel.check()
            annot = raw.FPDFPage_GetAnnot(page, n)
            if annot:
                kind = raw.FPDFAnnot_GetSubtype(annot)
                raw.FPDFPage_CloseAnnot(annot)
                if kind in kinds:
                    return True
        return False

    def read(self, page, number):
        """Take the comments of a page off it, and put into it what belongs to its text. Returns the page to read."""
        raw = self.raw
        if number in self.marks:
            return page  # it is read a second time
        self.marks[number] = marks = []
        every = raw.FPDFPage_GetAnnotCount(page)
        count = min(every, MAX_ANNOTS)
        if count <= 0:
            return page
        if self.has_words(page, count, every):
            self.crowded.append(number + 1)
        textpage, gone, places, stays, others = None, [], {}, False, False
        room = MAX_BOXES
        try:
            for n in range(count):
                if n % 1000 == 0:
                    fb2_cancel.check()
                annot = raw.FPDFPage_GetAnnot(page, n)
                if not annot:
                    continue
                try:
                    kind = raw.FPDFAnnot_GetSubtype(annot)
                    if kind == raw.FPDF_ANNOT_LINK:
                        others = True
                        continue
                    if kind in (raw.FPDF_ANNOT_FILEATTACHMENT, raw.FPDF_ANNOT_POPUP):
                        self.files += kind == raw.FPDF_ANNOT_FILEATTACHMENT
                        gone.append(n)
                        continue
                    if raw.FPDFAnnot_GetFlags(annot) & (raw.FPDF_ANNOT_FLAG_HIDDEN | raw.FPDF_ANNOT_FLAG_NOVIEW):
                        gone.append(n)
                        continue
                    if kind == raw.FPDF_ANNOT_WIDGET and self.is_entry(page, annot):
                        stays = True
                        continue
                    boxes = self.boxes(annot, room)
                    room = max(room - len(boxes), 0)
                    if kind in (raw.FPDF_ANNOT_FREETEXT, raw.FPDF_ANNOT_STAMP) and boxes:
                        textpage = textpage or page.get_textpage()
                        if not self.over_text(textpage, boxes[0]):
                            stays = True
                            continue
                    gone.append(n)
                    name = self.words.get(kind) or "note" if kind in self.words or kind in self.notes or \
                        kind in (raw.FPDF_ANNOT_FREETEXT, raw.FPDF_ANNOT_STAMP) else None
                    if name is None or not boxes or self.text(annot, b"StateModel"):  # "accepted", "done": no words of a reader
                        continue
                    lines = self.lines(annot)
                    if lines and len(self.comments) >= MAX_COMMENTS:
                        self.skipped += 1
                        lines = []
                    if not lines and (name == "note" or not raw.FPDFAnnot_CountAttachmentPoints(annot)):
                        continue
                    parent = raw.FPDFAnnot_GetLinkedAnnot(annot, b"IRT") if raw.FPDFAnnot_HasKey(annot, b"IRT") else None
                    above = None
                    if parent:
                        above = raw.FPDFPage_GetAnnotIndex(page, parent)
                        raw.FPDFPage_CloseAnnot(parent)
                    places[n] = len(marks)
                    marks.append(Mark(name, boxes, above))
                    if lines:
                        self.comments.append((self.text(annot, b"T").strip(), iso_date(self.text(annot, b"M")), lines))
                        marks[-1].number = len(self.comments)
                finally:
                    raw.FPDFPage_CloseAnnot(annot)
        finally:
            if textpage:
                textpage.close()
        for mark in marks:
            mark.parent = places.get(mark.parent)
        for n in reversed(gone):
            raw.FPDFPage_RemoveAnnot(page, n)
        if stays:
            if others:
                self.links[number] = self.reader.page_links(page)
            if raw.FPDFPage_Flatten(page, raw.FLAT_NORMALDISPLAY) == raw.FLATTEN_SUCCESS:
                page.close()
                page = self.reader.doc[number]
            else:
                self.links.pop(number, None)
        return page

    def give(self, number, words, on_page):
        """Tell the words of a page which marks stand on them. on_page: makes a place in the file one on the page.
        A comment near which there is no word is told by no word."""
        marks = self.marks.get(number, ())
        if marks:  # so that only the words at the height of a mark are tried
            words = sorted(words, key=lambda w: w.y + 0.25 * w.size)
            levels = [w.y + 0.25 * w.size for w in words]
            low = sorted(words, key=lambda w: w.y)
            heights = [w.y for w in low]
        for n, mark in enumerate(marks):
            if n % 200 == 0:
                fb2_cancel.check()
            first, steps = mark, 0  # an answer stands where the first comment stands
            while first.parent is not None and steps < 50:
                first, steps = marks[first.parent], steps + 1
            boxes = [on_page(box) for box in first.boxes]
            if first.kind == "note":
                y = (boxes[0][1] + boxes[0][3]) / 2
                w = self.nearest(boxes[0], low[bisect_left(heights, y - 200):bisect_right(heights, y + 50)]) if mark.number else None
                if w is not None:
                    w.marks = [*(w.marks or ()), (mark.number, "here")]
                continue
            found = self.covered(boxes, words, levels)
            if not mark.number or mark.kind in ("strike", "underline"):
                for w in found if mark is first else ():
                    w.look |= {"strike": STRUCK, "underline": UNDER}.get(mark.kind, LIGHT)
            if mark.number and found:
                found[0].marks = [*(found[0].marks or ()), (mark.number, "start")]
                found[-1].marks = [*(found[-1].marks or ()), (mark.number, "end")]

    def unplaced(self, number, told):
        """[(number of a comment, its height on the page in the file)] of the comments of a page that are not in told."""
        return [(mark.number, mark.boxes[0]) for mark in self.marks.get(number, ()) if mark.number and mark.number not in told]

    @staticmethod
    def covered(boxes, words, levels):
        """The words in the boxes, in the order of these. words: in the order of their heights, which are levels."""
        out, seen = [], set()
        for x0, y0, x1, y1 in boxes:
            row = [w for w in words[bisect_right(levels, y0):bisect_left(levels, y1)] if id(w) not in seen and
                   min(x1, w.x1) - max(x0, w.x0) > 0.4 * min(w.x1 - w.x0, x1 - x0)]
            row.sort(key=lambda w: (-round(w.y / 3), w.x0))
            seen.update(map(id, row))
            out += row
        return out

    @staticmethod
    def nearest(box, words):
        """The word beside or under the icon of a comment, if there is one near."""
        x, y = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2

        def far(w):
            return max(w.x0 - x, x - w.x1, 0) + 3 * max(w.y - y, y - (w.y + 0.7 * w.size), 0)
        best = min(words, key=far, default=None)
        return best if best is not None and far(best) < 150 else None


STRUCK, UNDER, LIGHT = 1, 2, 4  # how a word is marked


def drawn_marks(words, rules):
    """Words with a line through them or right under them, drawn on the page itself. rules: [(x0, y, x1)]"""
    ordered = sorted((w for w in words if not w.link), key=lambda w: w.y)
    levels = [w.y for w in ordered]
    for x0, y, x1 in rules[:3000]:
        near = ordered[bisect_left(levels, y - 12):bisect_right(levels, y + 6)]
        for mark, low, high in (STRUCK, 0.16, 0.42), (UNDER, -0.24, -0.03):
            on = sorted((w for w in near if low * w.size < y - w.y < high * w.size and w.x0 < x1 - 1 and w.x1 > x0 + 1), key=lambda w: w.x0)
            if not on or not (abs(on[0].x0 - x0) < 0.25 * on[0].size and abs(on[-1].x1 - x1) < 0.35 * on[-1].size):
                continue  # it is longer or shorter than the words: a line of a table, a fraction
            if any(b.x0 - a.x1 > 0.8 * a.size for a, b in zip(on, on[1:])) or sum(sum(map(str.isalnum, w.text)) for w in on) < 2 or \
                    any(w.math or w.picture for w in on):
                continue
            for w in on:
                w.look |= mark
