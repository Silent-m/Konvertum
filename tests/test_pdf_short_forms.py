"""Short forms and price lists as PDF files: names and values without lines around them, coloured bars over two columns, and tables
that a column of the page cuts."""
import pytest

pytest.importorskip("pypdfium2")
canvas = pytest.importorskip("reportlab.pdfgen.canvas")

import pdf_heads  # noqa: E402
from pdf_to_fb2 import PdfReader, wide_enough  # noqa: E402
from test_pdf_grid import net, read, rows_of, text_of, write  # noqa: E402


def draw(path, pages):
    c = canvas.Canvas(str(path), pagesize=(595, 842))
    for page in pages:
        page(c)
        c.showPage()
    c.save()
    return path


def heads(body):
    return ["".join(el.itertext()) for el in body if el.tag in ("h1", "h2", "h3")]


def test_names_and_values_of_a_form(tmp_path):
    def page(c):
        write(c, [(60, 700, 10, "Number"), (220, 700, 10, "1234567"), (60, 675, 10, "First name"), (220, 675, 10, "Anna"),
                  (60, 650, 10, "Town"), (220, 650, 10, "Riverside"), (60, 625, 10, "Day"), (220, 625, 10, "2 May")])
        write(c, [(60, 560, 10, "Code"), (160, 560, 10, "Branch"), (280, 560, 10, "Place"),
                  (60, 535, 10, "175"), (160, 535, 10, "9000"), (280, 535, 10, "Market Square 3"), (280, 522, 10, "Riverside")])
        write(c, text_of(3, 460, 400))
    body, _, _ = read(draw(tmp_path / "f.pdf", [page]))
    first, second = body.iter("table")
    assert rows_of(first) == [["Number", "1234567"], ["First name", "Anna"], ["Town", "Riverside"], ["Day", "2 May"]]
    assert rows_of(second) == [["Code", "Branch", "Place"], ["175", "9000", "Market Square 3 Riverside"]]
    assert not heads(body)


def test_words_at_both_edges_of_a_form_stay_apart(tmp_path):
    def page(c):
        write(c, [(60, 700, 14, "Surname"), (460, 700, 14, "Class"), (60, 660, 14, "Year")])
    body, _, _ = read(draw(tmp_path / "e.pdf", [page]))
    assert any("Surname" + "\u2003" * 6 in "".join(el.itertext()) for el in body)


def test_an_address_in_large_letters_is_no_heading(tmp_path):
    def page(c):
        write(c, [(60, 740, 12, "Anna Smith"), (60, 727, 12, "4 Mill Road"), (60, 702, 12, "10200 Riverside")])
        write(c, [(x, y, 7, text) for x, y, _, text in text_of(5, 640, 300)])
    body, _, _ = read(draw(tmp_path / "a.pdf", [page]))
    assert not heads(body)


def test_coloured_bars_part_the_columns_and_a_cut_table_is_joined(tmp_path):
    def page(c):
        for y, name in ((740, "Letters at home"), (420, "Parcels abroad")):
            c.setFillGray(0.4)
            c.rect(50, y, 500, 28, stroke=0, fill=1)
            c.setFillGray(1)
            write(c, [(60, y + 9, 13, name)], "Helvetica-Bold")
        c.setFillGray(0)
        for y, sign in ((720, "L"), (400, "P")):
            for n in range(21):
                if n < 12:
                    write(c, [(50, y - 11 * n, 8, f"{sign}{n} word and word and word and word and word on")])
                if n > 6:
                    write(c, [(310, y - 11 * n, 8, f"{sign}{n + 20} word and word and word and word and word")])
        for y, sign in ((700, "l"), (380, "p")):
            x = 310
            net(c, [x, x + 106, x + 182], [y + 20 - 20 * k for k in range(4)])
            write(c, [(x + 5, y + 6 - 20 * k, 8, f"{sign} {k + 1} kg") for k in range(3)] +
                  [(x + 110, y + 6 - 20 * k, 8, f"{k + 2},50") for k in range(3)])
        net(c, [50, 156, 232], [240, 220, 200])
        write(c, [(55, 226, 8, "Weight"), (160, 226, 8, "Price"), (160, 206, 8, "For one")])
    body, _, _ = read(draw(tmp_path / "b.pdf", [page]))
    said = " ".join("".join(body.itertext()).split())
    order = [said.index(t) for t in ("Letters at home", "L0 word", "l 1 kg", "Parcels abroad", "P0 word", "Weight", "p 1 kg")]
    assert order == sorted(order)
    assert [len(table) for table in body.iter("table")] == [3, 5]


def test_names_of_columns_that_stand_close_together():
    class W:
        def __init__(self, x0, x1, y):
            self.x0, self.x1, self.y, self.size = x0, x1, y, 9
    above = [[W(40, 78, 110)], [W(88, 120, 110)], [W(160, 190, 110)]]
    under = [[W(50, 76, 100), W(79, 120, 100)], [W(130, 150, 100)], [W(165, 190, 100)]]
    lines, cuts = [above, under], [82.5, 125, 155]
    PdfReader.part_heads(lines, cuts)
    assert [len(piece) for piece in lines[1]] == [1, 1, 1, 1] and cuts[0] == 77.5


def test_a_date_in_the_header_is_no_page_number(tmp_path):
    def page(number):
        def paint(c):
            write(c, [(60, 800, 9, "Prices from 01/03/2024")])
            write(c, text_of(number, 740, 200))
            write(c, [(530, 30, 10, str(number))])
        return paint
    import pdf_to_fb2
    reader = pdf_to_fb2.PdfReader("x.pdf", draw(tmp_path / "h.pdf", [page(n) for n in range(1, 7)]).read_bytes())
    reader.read()
    assert len(reader.parts) == 1 and ("page",) in reader.parts[0]["heads"][1][2][0][1]
    assert pdf_heads.parts_of(reader, [])


def test_no_column_is_narrower_than_its_longest_word():
    class W:
        def __init__(self, width):
            self.x0, self.x1, self.size = 0, width, 12
    rows = [{0: [1, [W(40)]], 1: [1, [W(20), W(30)]]}]
    assert wide_enough([30, 200], rows, 400) == [54, 176]
    assert wide_enough([30, 44], rows, 400) == [54, 44]
    assert wide_enough([80, 200], rows, 400) == [80, 200]
