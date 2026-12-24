"""The marks in a PDF file that tell its headings, paragraphs, tables and reading order (a "tagged" PDF).

Word processors write them with the pages. They can be missing, incomplete or wrong, so everything here is checked
against the look of the page before pdf_to_fb2 uses it."""
import ctypes
import re

MAX_ELEMENTS = 300_000  # marks in the whole file
MAX_PAGE_ELEMENTS = 30_000  # and on one page
MAX_DEPTH = 40
MANY = 3000  # parts of a chapter or of the whole text, from which on only those near the last page are looked at
NEAR = 1000
MAX_SPAN = 100  # columns or rows that one cell of a table may take
MAX_ROWS = 2000
# Parts of the text that begin on a line of their own.
BLOCKS = {"P", "H", "H1", "H2", "H3", "H4", "H5", "H6", "Title", "LI", "Caption", "TD", "TH", "TOCI", "Note", "FENote",
          "BibEntry", "Code", "Formula", "BlockQuote", "Aside"}
HEADING = re.compile(r"H([1-6]?)$")


class Block:
    """A heading, a paragraph, an entry of a list or a cell of a table, as far as it stands on one page."""
    __slots__ = ("kind", "level", "order", "before", "after", "cell", "note")

    def __init__(self, kind, level, order, cell, note):
        self.kind, self.level, self.order = kind, level, order
        self.cell, self.note = cell, note  # the Cell it stands in; True inside a footnote
        self.before = self.after = False  # it begins on an earlier page or goes on on a later one


class Cell:
    __slots__ = ("across", "down", "table")

    def __init__(self, across, down, table):
        self.across, self.down, self.table = across, down, table


class Table:
    __slots__ = ("rows", "order", "plain")

    def __init__(self, order):
        self.rows = []  # each a list of Cells, with None for a cell without text
        self.order = order
        self.plain = True  # no other table inside


class Marks:
    """The marks of the pages of a file."""

    def __init__(self, raw):
        self.raw = raw
        self.left = MAX_ELEMENTS
        self.last = {}  # for elements with many parts: (depth, kind, parts) -> the first part found on the last page

    def children(self, element, kind, depth):
        """The numbers of the parts of an element that can stand on the page. In a long book all pages together would
        take very long if every page looked at every paragraph of the book."""
        count = min(self.raw.FPDF_StructElement_CountChildren(element), MAX_ELEMENTS)
        if count <= MANY:
            yield from range(max(count, 0))
            return
        found = self.raw.FPDF_StructElement_GetChildAtIndex
        key = depth, kind, count
        start = max(0, self.last.get(key, 0) - NEAR)
        first = next((n for part in (range(start, count), range(start)) for n in part if found(element, n)), None)
        if first is None:
            self.left -= count // 100  # the search took its time too
            return
        self.last[key] = last = first
        for n in range(first, count):
            if found(element, n):
                last = n
            elif n - last > NEAR:
                return
            yield n

    def kind(self, element):
        raw = self.raw
        size = raw.FPDF_StructElement_GetType(element, None, 0)
        if not 2 < size < 200:
            return ""
        buffer = ctypes.create_string_buffer(size)
        raw.FPDF_StructElement_GetType(element, buffer, size)
        return buffer.raw[:size - 2].decode("utf-16-le", "replace")

    def number(self, element, name):
        """The number under that name in the attributes of a cell; 1 if there is none."""
        raw = self.raw
        value = ctypes.c_float()
        for n in range(min(raw.FPDF_StructElement_GetAttributeCount(element), 20)):
            attributes = raw.FPDF_StructElement_GetAttributeAtIndex(element, n)
            found = raw.FPDF_StructElement_Attr_GetValue(attributes, name) if attributes else None
            if found and raw.FPDF_StructElement_Attr_GetNumberValue(found, value) and 1 <= value.value <= MAX_SPAN:
                return int(value.value)
        return 1

    def read(self, page):
        """({number of a piece of text: its Block}, [Table]) of a page."""
        raw = self.raw
        self.pieces, self.tables, self.count = {}, [], 0
        if self.left <= 0:
            return {}, []
        tree = raw.FPDF_StructTree_GetForPage(page)
        if not tree:
            return {}, []
        try:
            for n in range(min(raw.FPDF_StructTree_CountChildren(tree), MAX_PAGE_ELEMENTS)):
                child = raw.FPDF_StructTree_GetChildAtIndex(tree, n)
                if child:
                    self.walk(child, None, None, None, None, False, 0, 0)
        finally:
            raw.FPDF_StructTree_Close(tree)
        if self.count > MAX_PAGE_ELEMENTS or self.left <= 0:
            return {}, []  # only a part was read
        return {n: block for n, block in self.pieces.items() if block}, self.tables

    def walk(self, element, block, table, row, cell, note, sections, depth):
        raw = self.raw
        self.count += 1
        self.left -= 1
        if depth > MAX_DEPTH or self.count > MAX_PAGE_ELEMENTS or self.left <= 0:
            return
        kind = self.kind(element)
        order = self.count
        own = kind in BLOCKS
        note = note or kind in ("Note", "FENote")
        if kind in ("Sect", "Art"):
            sections += 1
        elif kind == "Table":
            if table is not None:
                table.plain = False
            table, row, cell = Table(order), None, None
            self.tables.append(table)
        elif kind == "TR" and table is not None:
            row = []
            table.rows.append(row)
            cell = None
        elif kind in ("TD", "TH") and row is not None:
            cell = Cell(self.number(element, b"ColSpan"), self.number(element, b"RowSpan"), table)
            row.append(cell)
        if own:
            heading = HEADING.match(kind)
            level = int(heading[1] or min(max(sections, 1), 6)) if heading else 1 if kind == "Title" else 0
            block = Block(kind, level, order, cell, note)
        began = False
        for n in self.children(element, kind, depth):
            child = raw.FPDF_StructElement_GetChildAtIndex(element, n)
            if child:
                self.walk(child, block, table, row, cell, note, sections, depth + 1)
                began = True
                if self.count > MAX_PAGE_ELEMENTS or self.left <= 0:
                    return
                continue
            if block is None and row is None:
                continue
            piece = raw.FPDF_StructElement_GetChildMarkedContentID(element, n)
            if piece >= 0:
                began = True
                if block is not None:
                    block.after = False
                    # A number under two marks belongs to a part of the page that is drawn from elsewhere.
                    self.pieces[piece] = block if self.pieces.get(piece, block) is block else None
            elif kind == "TR" and row is not None:
                row.append(None)
            elif block is not None and kind not in ("Table", "THead", "TBody", "TFoot", "Link", "Annot"):
                # This part stands on another page.
                if began:
                    block.after = True
                else:
                    block.before = True

    def objects(self, page, pieces):
        """{address of a piece of text drawn on the page: its Block}"""
        raw = self.raw
        out = {}
        for n in range(min(raw.FPDFPage_CountObjects(page), 200_000) if pieces else 0):
            obj = raw.FPDFPage_GetObject(page, n)
            if raw.FPDFPageObj_GetType(obj) == raw.FPDF_PAGEOBJ_TEXT:
                block = pieces.get(raw.FPDFPageObj_GetMarkedContentID(obj))
                if block:
                    out[ctypes.cast(obj, ctypes.c_void_p).value] = block
        return out


def extent(words):
    """(left, foot, right, top) of some words."""
    return (min(w.x0 for w in words), min(w.y - 0.25 * w.size for w in words),
            max(w.x1 for w in words), max(w.y + 0.75 * w.size for w in words))


def table_rows(table, words):
    """(number of columns, rows as in pdf_to_fb2.Area, box of the words) of a marked table, or None if the marks do not
    agree with the places of the words on the page or if the table only serves to lay out the page."""
    if not table.plain or not 2 <= len(table.rows) <= MAX_ROWS:
        return None
    inside = {}
    for w in words:
        if w.tag is not None and w.tag.cell is not None and w.tag.cell.table is table:
            inside.setdefault(id(w.tag.cell), []).append(w)
    if not inside:
        return None
    rows, count, places = [], 0, []  # places: (row, column, across, down, box)
    held = {}  # column -> how many more rows a cell from above takes there
    for source in table.rows:
        row, at, new = {}, 0, {}
        for cell in source:
            while held.get(at):
                at += 1
            across, down = (cell.across, cell.down) if cell else (1, 1)
            text = inside.get(id(cell)) if cell else None
            if text:
                parts, last = [], None
                for w in sorted(text, key=lambda w: w.tag.order):
                    if last is not None and w.tag is not last:
                        parts.append(None)
                    parts.append(w)
                    last = w.tag
                row[at] = [across, parts, down]
                places.append((len(rows), at, across, down, extent(text)))
            if down > 1:
                new.update({at + k: down for k in range(across)})
            at += across
        held = {k: n - 1 for k, n in {**held, **new}.items() if n > 1}
        count = max(count, at)
        rows.append(row)
        if count > MAX_SPAN:
            return None
    letters = sum(len(w.text) for text in inside.values() for w in text)
    longest = max(sum(len(w.text) for w in text) for text in inside.values())
    if count < 2 or sum(1 for row in rows if row) < 2 or len(places) < 4 or longest > 1200 or letters > 300 * len(places):
        return None
    size = sorted(w.size for text in inside.values() for w in text)[letters and len(places) // 2]
    room = 0.35 * size
    # The columns stand side by side and the rows one under the other.
    left, right, top, foot = {}, {}, {}, {}
    for row, column, across, down, (x0, y0, x1, y1) in places:
        end = column + across - 1
        left[column] = min(left.get(column, x0), x0)
        right[end] = max(right.get(end, x1), x1)
        top[row] = max(top.get(row, y1), y1)
        if down == 1:
            foot[row] = min(foot.get(row, y0), y0)
    edge = None
    for k in range(count):
        if k in left and edge is not None and left[k] < edge - room:
            return None
        if k in right:
            edge = right[k] if edge is None else max(edge, right[k])
    low = None
    for k in range(len(rows)):
        if k in top and low is not None and top[k] > low + room:
            return None
        if k in foot:
            low = foot[k] if low is None else min(low, foot[k])
    if len(left) < 2:
        return None
    # A row whose words stand on another page has no place here.
    while rows and not rows[-1]:
        rows.pop()
    while rows and not rows[0]:
        rows.pop(0)
    return count, rows, extent([w for text in inside.values() for w in text])


def follows(a, b, room=2):
    """True if box b can be read after box a: it stands below it, or further to the right."""
    return b[3] <= a[1] + room and b[2] > a[0] or b[0] >= a[2] - room


def goes_well(boxes):
    """True if nearly every part of the page stands below the one before it or in the next column."""
    wrong = sum(1 for a, b in zip(boxes, boxes[1:]) if not follows(a, b))
    return wrong <= max(1, 0.05 * len(boxes))
