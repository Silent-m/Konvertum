"""PDF files that mark their headings, paragraphs, tables and reading order themselves."""
import pdf_marks
import pytest

import pdf_to_fb2

FILLER = "The lamp was lit every evening at six and the keeper wrote the hour in his book before the ships came near"


class Tagged:
    """Writes small PDF files with marks. A page is a list of (x, y, size, text, number of the mark or None)."""

    def __init__(self):
        self.objects = [b"<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 3 0 R >>", b"", b"",
                        b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>"]
        self.pages, self.owners = [], []

    def add(self, data=b""):
        self.objects.append(data)
        return len(self.objects)

    def page(self, parts):
        drawn = []
        for x, y, size, text, mark in parts:
            text = text.replace("(", r"\(").replace(")", r"\)")
            line = f"BT /F1 {size} Tf {x} {y} Td ({text}) Tj ET"
            drawn.append(line if mark is None else f"/P << /MCID {mark} >> BDC {line} EMC")
        stream = "\n".join(drawn).encode("latin-1")
        content = self.add(b"<< /Length %d >> stream\n%s\nendstream" % (len(stream), stream))
        number = self.add(b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Contents %d 0 R /StructParents %d "
                          b"/Resources << /Font << /F1 4 0 R >> >> >>" % (content, len(self.pages)))
        self.pages.append(number)
        self.owners.append({})
        return len(self.pages) - 1

    def element(self, kind, parent, *kids, extra=""):
        """kids: (page, mark) pairs; other elements add themselves to their parent."""
        number = self.add([kind, parent, list(kids), extra])
        for page, mark in kids:
            self.owners[page][mark] = number
        if parent:
            self.objects[parent - 1][2].append(number)
        return number

    def save(self, path, root):
        self.objects[1] = b"<< /Type /Pages /Count %d /Kids [%s] >>" % (len(self.pages), b" ".join(b"%d 0 R" % p for p in self.pages))
        nums = " ".join(f"{n} [{' '.join(f'{owners[k]} 0 R' if k in owners else 'null' for k in range(max(owners, default=-1) + 1))}]"
                        for n, owners in enumerate(self.owners))
        self.objects[2] = f"<< /Type /StructTreeRoot /K {root} 0 R /ParentTree << /Nums [{nums}] >> >>".encode()
        out, places = bytearray(b"%PDF-1.7\n"), []
        for n, obj in enumerate(self.objects, 1):
            if isinstance(obj, list):
                kind, parent, kids, extra = obj
                inner = " ".join(f"{k} 0 R" if isinstance(k, int) else
                                 f"<< /Type /MCR /Pg {self.pages[k[0]]} 0 R /MCID {k[1]} >>" for k in kids)
                obj = f"<< /Type /StructElem /S /{kind} /P {parent or 3} 0 R /K [{inner}] {extra} >>".encode()
            places.append(len(out))
            out += b"%d 0 obj\n%s\nendobj\n" % (n, obj)
        start = len(out)
        out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(places) + 1) + b"".join(b"%010d 00000 n \n" % p for p in places)
        out += b"trailer << /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF" % (len(places) + 1, start)
        path.write_bytes(out)
        return path


def read(path):
    reader = pdf_to_fb2.PdfReader(path.name, path.read_bytes())
    body, _, _, warnings = reader.read()
    return body, warnings, reader


def texts(body, tag="p"):
    return [" ".join("".join(el.itertext()).split()) for el in body.iter(tag)]


def lines(start, count, y, first, x=60, width=78):
    """Full lines of text that begin with a word, each with a mark of its own; the last one ends the sentence."""
    out, line = [], start
    for word in FILLER.split() * 9:
        if len(line) + len(word) + 1 > width:
            out.append(line)
            line = word
            if len(out) == count - 1:
                break
        else:
            line += " " + word
    return [(x, y - 14 * k, 10, text, first + k) for k, text in enumerate([*out, line + " passed by."])]


def simple(path, blocks, kinds):
    """One page: blocks of lines under each other without any space between them."""
    pdf = Tagged()
    page = pdf.page([line for block in blocks for line in block])
    root = pdf.element("Document", 0)
    for block, kind in zip(blocks, kinds):
        pdf.element(kind, root, *[(page, line[4]) for line in block])
    return pdf.save(path, root)


def test_marked_paragraphs_and_headings(tmp_path):
    blocks, y, first = [], 760, 0
    for name in ("Alder", "Birch", "Cedar", "Dogwood", "Elm"):
        blocks.append([(60, y, 10, f"On the {name.lower()} tree", first)])
        blocks.append(lines(name, 4, y - 14, first + 1))
        blocks.append(lines("Now", 4, y - 70, first + 5))
        y, first = y - 126, first + 9
    path = simple(tmp_path / "a.pdf", blocks, ["H2", "P", "P"] * 5)
    body, warnings, _ = read(path)
    assert texts(body, "h2") == [f"On the {n} tree" for n in ("alder", "birch", "cedar", "dogwood", "elm")]
    assert [t.split()[0] for t in texts(body)] == ["Alder", "Now", "Birch", "Now", "Cedar", "Now", "Dogwood", "Now", "Elm", "Now"]
    assert any("these marks were used" in w for w in warnings) and not any("does not hold them" in w for w in warnings)


def test_a_paragraph_for_every_line_is_not_believed(tmp_path):
    block = lines("Alder", 30, 760, 0)
    whole = simple(tmp_path / "a.pdf", [[line] for line in block], ["P"] * 30)
    plain = simple(tmp_path / "b.pdf", [block], ["P"])
    body, warnings, reader = read(whole)
    assert not reader.marked_breaks and texts(body) == texts(read(plain)[0])
    assert any("does not hold them" in w for w in warnings)


def test_text_marked_as_headings_stays_text(tmp_path):
    blocks = [lines("Alder", 8, 760 - 130 * k, 8 * k) for k in range(5)]
    path = simple(tmp_path / "a.pdf", blocks, ["H1"] * 5)
    body, _, _ = read(path)
    assert not [el for el in body.iter("h1", "h2", "h3")] and len(texts(body)) == 5


def test_a_paragraph_goes_on_on_the_next_page(tmp_path):
    pdf = Tagged()
    ends = "He closed the book and went down to the shore where the boat was waiting now."
    one = pdf.page(lines("Alder", 4, 760, 0) + lines("Birch", 4, 690, 4) + lines("Cedar", 4, 620, 8)[:3] + [(60, 578, 10, ends, 11)])
    two = pdf.page([(60, 760, 10, "Then the wind rose.", 0)] + lines("Dogwood", 4, 746, 1) + lines("Elm", 4, 690, 5))
    root = pdf.element("Document", 0)
    for first in (0, 4):
        pdf.element("P", root, *[(one, first + k) for k in range(4)])
    pdf.element("P", root, *[(one, 8 + k) for k in range(4)], (two, 0))
    for first in (1, 5):
        pdf.element("P", root, *[(two, first + k) for k in range(4)])
    body, _, reader = read(pdf.save(tmp_path / "a.pdf", root))
    found = texts(body)
    assert reader.marked_pages and len(found) == 5
    assert found[2].startswith("Cedar") and found[2].endswith("the boat was waiting now. Then the wind rose.")


def table(pdf, page, root, rows, spans=()):
    """rows: lists of marks, None for an empty cell."""
    whole = pdf.element("Table", root)
    for n, row in enumerate(rows):
        tr = pdf.element("TR", whole)
        for k, mark in enumerate(row):
            across, down = dict(spans).get((n, k), (1, 1))
            pdf.element("TD", tr, *([(page, mark)] if mark is not None else []),
                        extra=f"/A << /O /Table /ColSpan {across} /RowSpan {down} >>" if (across, down) != (1, 1) else "")


@pytest.mark.parametrize("mixed", [False, True])
def test_a_marked_table_without_lines(tmp_path, mixed):
    pdf = Tagged()
    cells = [["Harbour", "Colours", None], [None, "scarlet", "green"], ["Hazel Bay", "4", "seven or"], ["Rowan", None, "2"]]
    places = {(n, k): (60 + 160 * k, 700 - 30 * n) for n in range(4) for k in range(3)}
    parts, marks = lines("Alder", 4, 770, 50), []
    for n, row in enumerate(cells):
        marks.append([])
        for k, text in enumerate(row):
            marks[-1].append(3 * n + k if text else None)
            if text:
                parts.append((*places[n, k], 10, text, 3 * n + k))
    parts.append((380, 628, 10, "eight", 20))  # the second line of a cell
    parts += lines("Birch", 4, 560, 60)
    page = pdf.page(parts)
    root = pdf.element("Document", 0)
    pdf.element("P", root, *[(page, 50 + k) for k in range(4)])
    marks[0] = marks[0][:2]
    marks[1] = marks[1][1:]
    if mixed:  # the cells of a column under the marks of another one
        marks[2] = marks[2][::-1]
    table(pdf, page, root, marks, {(0, 0): (1, 2), (0, 1): (2, 1)}.items())
    cell = next(n for n, obj in enumerate(pdf.objects, 1) if isinstance(obj, list) and (page, 8) in obj[2])
    pdf.objects[cell - 1][2].append((page, 20))
    pdf.owners[page][20] = cell
    pdf.element("P", root, *[(page, 60 + k) for k in range(4)])
    body, _, reader = read(pdf.save(tmp_path / "a.pdf", root))
    whole = " ".join("".join(body.itertext()).split())
    assert all(whole.count(text) == 1 for row in cells for text in row if text and len(text) > 2) and "eight" in whole
    if mixed:
        assert not reader.marked
        return
    rows = [[("".join(td.itertext()).strip(), td.get("colspan"), td.get("rowspan")) for td in tr] for tr in body.iter("tr")]
    assert rows == [[("Harbour", None, "2"), ("Colours", "2", None)], [("scarlet", None, None), ("green", None, None)],
                    [("Hazel Bay", None, None), ("4", None, None), ("seven or eight", None, None)],
                    [("Rowan", None, None), ("", None, None), ("2", None, None)]]


def verses(turned):
    """Two texts side by side whose lines stand at the same heights, close to each other."""
    left = ["The lamp was lit,", "The night is long,", "The keeper hums a", "Slow and old song,", "And far below him", "The water runs on"]
    right = ["A sail goes by,", "A bell is heard,", "The captain waits", "Without a word,", "Until the shore", "Is near again"]
    parts = [(60, 700 - 14 * k, 10, text, k) for k, text in enumerate(left)]
    parts += [(174, 700 - 14 * k, 10, text, 10 + k) for k, text in enumerate(right)]
    pdf = Tagged()
    page = pdf.page(lines("Alder", 4, 770, 50) + parts + lines("Birch", 4, 560, 60))
    root = pdf.element("Document", 0)
    pdf.element("P", root, *[(page, 50 + k) for k in range(4)])
    order = [n for k in range(6) for n in (k, 10 + k)] if turned else [*range(6), *range(10, 16)]
    for n in order:
        pdf.element("P", root, (page, n))
    pdf.element("P", root, *[(page, 60 + k) for k in range(4)])
    return pdf, root, left, right


def test_marked_order(tmp_path):
    pdf, root, left, right = verses(False)
    body, _, reader = read(pdf.save(tmp_path / "a.pdf", root))
    assert reader.marked and texts(body)[1:-1] == left + right


def test_an_order_against_the_look_is_not_used(tmp_path):
    pdf, root, left, right = verses(True)
    body, _, reader = read(pdf.save(tmp_path / "a.pdf", root))
    whole = " ".join("".join(body.itertext()).split())
    assert not reader.marked and all(whole.count(text) == 1 for text in left + right)


def test_marks_in_a_circle_and_very_deep_marks(tmp_path):
    pdf = Tagged()
    page = pdf.page(lines("Alder", 4, 760, 0))
    root = last = pdf.element("Document", 0)
    for _ in range(300):
        last = pdf.element("Sect", last)
    pdf.element("P", last, *[(page, k) for k in range(4)])
    pdf.objects[last - 1][2].append(root)  # the root inside itself
    body, _, _ = read(pdf.save(tmp_path / "a.pdf", root))
    assert len(texts(body)) == 1 and texts(body)[0].startswith("Alder")


def test_too_many_marks_are_left_aside(tmp_path, monkeypatch):
    blocks = [lines("Alder", 4, 760 - 56 * k, 4 * k) for k in range(6)]
    path = simple(tmp_path / "a.pdf", blocks, ["P"] * 6)
    assert read(path)[2].marked_breaks
    monkeypatch.setattr(pdf_marks, "MAX_PAGE_ELEMENTS", 5)
    body, _, reader = read(path)
    assert not reader.marked_breaks and "".join(body.itertext()).count("Alder") == 6


def test_the_marks_of_a_long_text_are_found_page_by_page(tmp_path, monkeypatch):
    monkeypatch.setattr(pdf_marks, "MANY", 20)
    monkeypatch.setattr(pdf_marks, "NEAR", 3)
    pdf = Tagged()
    names = [f"Tree{chr(65 + n)}" for n in range(24)]
    numbers = [pdf.page([line for k in range(4) for line in lines(names[4 * n + k], 3, 700 - 42 * k, 3 * k)]) for n in range(6)]
    root = pdf.element("Document", 0)
    for number in (0, 1, 3, 2, 4, 5):  # two pages change their places in the marks
        for k in range(4):
            pdf.element("P", root, *[(numbers[number], 3 * k + j) for j in range(3)])
    body, _, reader = read(pdf.save(tmp_path / "a.pdf", root))
    assert reader.marked_breaks and [t.split()[0] for t in texts(body)] == names
