"""Tables with lines around their cells, printed contents with the numbers in front, and boxes with text in PDF files."""
import random
import re

import pytest

pytest.importorskip("pypdfium2")
canvas = pytest.importorskip("reportlab.pdfgen.canvas")

import pdf_grid  # noqa: E402
from pdf_to_fb2 import PdfReader  # noqa: E402

WIDTH, HEIGHT = 420, 595
WORDS = "the house stood near a river and every morning light came through small windows while people walked along".split()


def sentence(seed, count=9):
    chosen = random.Random(seed)
    return " ".join(chosen.choice(WORDS) for _ in range(count)).capitalize() + "."


def text_of(seed, top, last):
    return [(60, y, 10, sentence(seed * 50 + n)) for n, y in enumerate(range(top, last, -14))]


def draw(path, pages):
    """pages: [function(canvas)]."""
    c = canvas.Canvas(str(path), pagesize=(WIDTH, HEIGHT))
    for page in pages:
        page(c)
        c.showPage()
    c.save()
    return path


def write(c, items, font="Helvetica"):
    for x, y, size, text in items:
        c.setFont(font, size)
        c.drawString(x, y, text)


def net(c, xs, ys):
    c.setLineWidth(0.5)
    for x in xs:
        c.line(x, ys[0], x, ys[-1])
    for y in ys:
        c.line(xs[0], y, xs[-1], y)


def read(path):
    reader = PdfReader(path.name, path.read_bytes())
    body, _, pictures, warnings = reader.read()
    return body, pictures, warnings


def rows_of(table):
    return [["|".join("".join(p.itertext()) for p in cell) if len(cell) and cell[0].tag == "p" else "".join(cell.itertext())
             for cell in row] for row in table.iter("tr")]


def paragraphs(body):
    return ["".join(p.itertext()) for p in body if p.tag == "p"]


def test_a_ruled_table_keeps_widths_and_lines(tmp_path):
    def page(c):
        net(c, (50, 120, 370), (540, 520, 460, 420))
        write(c, [(54, 526, 10, "Name"), (124, 526, 10, "What to do"), (54, 506, 10, "First"), (124, 506, 10, "1. Open the door"),
                  (124, 492, 10, "2. Wait"), (124, 478, 10, "3. Close the door"), (54, 446, 10, "Second"), (124, 446, 10, "Nothing")])
    body = read(draw(tmp_path / "a.pdf", [page]))[0]
    table, = body.iter("table")
    assert rows_of(table) == [["Name", "What to do"], ["First", "1. Open the door|2. Wait|3. Close the door"], ["Second", "Nothing"]]
    left, right = (float(n) for n in re.findall(r"[\d.]+", next(v for k, v in table.attrib.items() if "col" in k.lower())))
    assert right / left == pytest.approx(250 / 70, rel=0.05)


def test_a_ruled_table_goes_on_over_pages(tmp_path):
    def first(c):
        net(c, (50, 120, 370), (540, 300, 40))
        write(c, [(54, 526, 10, "First"), *((124, y, 10, sentence(y, 7)) for y in range(526, 310, -14)), (54, 286, 10, "Second"),
                  *((124, y, 10, sentence(y, 7)) for y in range(286, 50, -14))])

    def second(c):
        net(c, (50, 120, 370), (540, 500, 400))
        write(c, [(124, 526, 10, "It ends here."), (54, 486, 10, "Third"), (124, 486, 10, "Another step."), (124, 472, 10, "Done.")])
    table, = read(draw(tmp_path / "a.pdf", [first, second]))[0].iter("table")
    rows = rows_of(table)
    assert [row[0] for row in rows] == ["First", "Second", "Third"] and rows[1][1].endswith("It ends here.")


def test_rows_without_lines_between_them(tmp_path):
    names = ["Rent", "Water", "Heating", "Lift", "Cleaning"]

    def page(c):
        net(c, (50, 250, 370), (540, 520, 430))
        write(c, [(54, 526, 10, "What"), (254, 526, 10, "Sum")])
        for n, name in enumerate(names):
            write(c, [(54, 506 - 15 * n, 10, name), (300, 506 - 15 * n, 10, f"{n + 3},50 €")])
    table, = read(draw(tmp_path / "a.pdf", [page]))[0].iter("table")
    assert rows_of(table)[1:] == [[name, f"{n + 3},50 €"] for n, name in enumerate(names)]


def test_a_table_open_at_its_sides(tmp_path):
    def page(c):
        net(c, (150, 260), (540, 520, 460, 400))
        for y in (540, 520, 460, 400):
            c.line(50, y, 370, y)
        write(c, [(54, 526, 10, "Who"), (154, 526, 10, "How"), (264, 526, 10, "Result"), (54, 506, 10, "Somebody"),
                  (154, 506, 10, "They looked at"), (154, 492, 10, "the river"), (264, 506, 10, "It was wide"), (54, 446, 10, "Others"),
                  (154, 446, 10, "They walked"), (264, 446, 10, "It was a long"), (264, 432, 10, "way home")])
    table, = read(draw(tmp_path / "a.pdf", [page]))[0].iter("table")
    assert [row[0] for row in rows_of(table)] == ["Who", "Somebody", "Others"]
    assert all(len(row) == 3 for row in rows_of(table))


def test_grids():
    def box(x0, y0, x1, y1):
        return x0, y0, x1, y1
    across = [box(0, y, 100, y) for y in (0, 30, 60)]
    down = [box(x, 0, x, 60) for x in (0, 40, 100)]
    grid, = pdf_grid.find(across, down)
    assert grid.cells == [(0, 0, 1, 1), (0, 1, 1, 1), (1, 0, 1, 1), (1, 1, 1, 1)]
    link, = pdf_grid.find([*across, box(50, 45, 80, 45)], down)  # a line under some words parts no cells
    assert link.cells == grid.cells
    assert pdf_grid.find(across[:2], down) == [] or len(pdf_grid.find(across[:2], down)[0].ys) == 2
    joined, = pdf_grid.find([box(0, 0, 100, 0), box(0, 30, 100, 30), box(0, 60, 100, 60)], [down[0], box(40, 0, 40, 30), down[2]])
    assert (0, 0, 1, 2) in joined.cells


def test_a_framed_drawing_with_a_caption_is_kept(tmp_path):
    def page(c):
        c.setLineWidth(1)
        c.rect(50, 300, 320, 250)
        c.line(95, 365, 325, 365)
        c.line(95, 532, 325, 532)
        write(c, [(56, 306, 9, "Fig. 1 The shape of the river")])
        c.line(80, 340, 340, 340)
        for x in range(100, 340, 40):
            c.line(x, 334, x, 340)
        c.line(200, 340, 200, 530)
        drawn = random.Random(1)
        for _ in range(60):
            x, y = drawn.randint(90, 320), drawn.randint(350, 520)
            c.circle(x, y, 3, fill=1)
        write(c, text_of(3, 280, 60))
    body, pictures, _ = read(draw(tmp_path / "a.pdf", [page]))
    assert pictures and not list(body.iter("table")) and len(list(body.iter("img"))) == 1


def test_a_coloured_box_stays_text(tmp_path):
    def page(c):
        write(c, text_of(1, 540, 420))
        c.setFillColorRGB(0.8, 0.9, 1)
        c.roundRect(50, 250, 330, 130, 8, stroke=0, fill=1)
        c.setFillColorRGB(0, 0, 0)
        write(c, [(60, y, 10, sentence(y)) for y in range(360, 260, -14)])
        write(c, text_of(2, 220, 60))
    body, pictures, _ = read(draw(tmp_path / "a.pdf", [page]))
    assert not list(body.iter("img")) and sentence(360)[:30] in "".join(body.itertext())


def test_contents_with_the_numbers_in_front(tmp_path):
    names = ["Morning", "Letters", "Winter", "Home", "Summer", "Rain"]

    def contents(c):
        write(c, [(60, 530, 18, "Contents")])
        for n, name in enumerate(names):
            write(c, [(60, 490 - 20 * n, 10, f"{n + 2:02}"), (90, 490 - 20 * n, 10, f"{n + 1}. {name}")])

    def chapter(n):
        return lambda c: (write(c, [(60, 530, 18, f"{n + 1}. {names[n]}")]), write(c, text_of(n, 490, 60)))
    body = read(draw(tmp_path / "a.pdf", [contents, *map(chapter, range(len(names)))]))[0]
    heads = ["".join(h.itertext()) for h in body if re.fullmatch("h[1-6]", h.tag)]
    assert [h for h in heads if h != "Contents"] == [f"{n + 1}. {name}" for n, name in enumerate(names)]
    assert not any(re.match(r"0\d", p) for p in paragraphs(body))


def test_pictures_repeated_at_the_edge_are_left_out(tmp_path):
    def page(n):
        def run(c):
            for k in range(6):  # marks for the thumb
                c.setFillColorRGB(0.1, 0.1 + 0.1 * k, 0.4)
                c.circle(405, 500 - 40 * k, 9, fill=1)
                c.circle(405, 500 - 40 * k, 5, fill=0)
            c.setFillColorRGB(0, 0, 0)
            write(c, text_of(n, 540, 60))
        return run
    body, _, warnings = read(draw(tmp_path / "a.pdf", [page(n) for n in range(8)]))
    assert not list(body.iter("img"))


def test_short_lines_under_each_other_stay_apart(tmp_path):
    lines = ["Anna Example", "12 Long Street", "75000 Somewhere", "France"]

    def page(c):
        write(c, [(60, 540 - 12 * n, 10, line) for n, line in enumerate(lines)])
        write(c, text_of(1, 440, 60))
    assert paragraphs(read(draw(tmp_path / "a.pdf", [page]))[0])[:4] == lines


def test_comment_lines_of_a_program_stay_apart(tmp_path):
    lines = [f"* {sentence(n, 10)[:-1]}" for n in range(5)]

    def page(c):
        write(c, text_of(1, 540, 400))
        write(c, [(60, 360 - 12 * n, 10, line) for n, line in enumerate(lines)])
        write(c, text_of(2, 250, 60))
    assert sum(text.startswith("* ") for text in paragraphs(read(draw(tmp_path / "a.pdf", [page]))[0])) == 5


def test_rows_over_the_whole_width_above_the_columns(tmp_path):
    def page(c):
        net(c, [60, 360], [500, 482, 464])
        net(c, [60, 160, 360], [458, 440, 422])
        write(c, [(64, 487, 10, "Required properties"), (64, 469, 10, "type, name, created"),
                  (64, 445, 10, "Name"), (164, 445, 10, "Description"), (64, 427, 10, "type"), (164, 427, 10, "The kind of the object")])
        write(c, text_of(1, 380, 300))
    body, pictures, _ = read(draw(tmp_path / "a.pdf", [page]))
    tables = list(body.iter("table"))
    assert len(tables) == 1 and not list(body.iter("img"))
    assert rows_of(tables[0]) == [["Required properties"], ["type, name, created"], ["Name", "Description"],
                                  ["type", "The kind of the object"]]


def test_a_listing_on_a_ground_drawn_line_by_line(tmp_path):
    lines = ["node_types:", "  derived_from: Root", "  properties:", "    port:", "      type: integer", "      required: true"]

    def page(c):
        write(c, text_of(2, 540, 470))
        c.setFillColorRGB(0.85, 0.85, 0.85)
        c.rect(60, 350, 300, 100, stroke=0, fill=1)
        c.setFillColorRGB(0.95, 0.95, 0.95)
        for n in range(len(lines)):
            c.rect(64, 431 - 15 * n, 292, 15, stroke=0, fill=1)
        c.setFillColorRGB(0, 0, 0)
        write(c, [(68, 435 - 15 * n, 10, line) for n, line in enumerate(lines)], "Courier")
        write(c, text_of(3, 320, 250))
    body, pictures, _ = read(draw(tmp_path / "a.pdf", [page]))
    text = " ".join(body.itertext())
    assert not list(body.iter("img")) and all(line.strip() in text for line in lines)
