"""Forms, notices, diagrams, maps and brochures as PDF files: tables with names over them or in a frame, lists, drawings made of
many parts, and two pages side by side on one sheet."""
import pytest

pytest.importorskip("pypdfium2")
canvas = pytest.importorskip("reportlab.pdfgen.canvas")

import pdf_grid  # noqa: E402
from fb2_to_docx import convert_file  # noqa: E402
from pdf_to_fb2 import CONTACT  # noqa: E402
from test_pdf_grid import draw, net, read, rows_of, sentence, text_of, write  # noqa: E402


def texts(body):
    return [" ".join("".join(el.itertext()).split()) for el in body if el.tag != "table"]


def test_a_table_with_the_names_of_its_parts(tmp_path):
    """No lines at the sides, the head is a grey box, the names of the parts take the whole width, and the last row is open."""
    def page(c):
        write(c, text_of(1, 560, 480))
        c.setFillGray(0.75)
        c.rect(60, 420, 300, 30, stroke=0, fill=1)
        c.setFillGray(0)
        write(c, [(70, 432, 10, "Kind of care"), (230, 432, 10, "Share that is paid")])
        rows = ["Doctors", ("Visit in the town", "70 %"), ("Visit at home", "60 %"), "Medicines", ("With a paper", "65 %"), ("Other", "15 %")]
        y = 420
        for row in rows:
            c.line(60, y, 360, y)
            if isinstance(row, str):
                write(c, [(70, y - 14, 10, row)], "Helvetica-Bold")
            else:
                write(c, [(70, y - 14, 10, row[0]), (230, y - 14, 10, row[1])])
                c.line(220, y, 220, y - 20)
            y -= 20
        c.line(220, 420, 220, 450)
        write(c, text_of(2, 270, 200))
    body, _, _ = read(draw(tmp_path / "t.pdf", [page]))
    tables = list(body.iter("table"))
    assert len(tables) == 1 and body.find(".//img") is None
    assert rows_of(tables[0]) == [["Kind of care", "Share that is paid"], ["Doctors"], ["Visit in the town", "70 %"], ["Visit at home", "60 %"],
                                  ["Medicines"], ["With a paper", "65 %"], ["Other", "15 %"]]


def test_a_title_on_a_tab_over_the_table():
    across = [(0, y, 200, y) for y in (0, 20, 40, 60)] + [(0, 80, 60, 80)]
    down = [(x, 0, x, 60) for x in (0, 100, 200)] + [(x, 60, x, 80) for x in (0, 60)]
    grid, = pdf_grid.find(across, down)
    assert len(grid.ys) == 4 and len(grid.cells) == 6


def test_frames():
    assert pdf_grid.frames([(0, 0, 50, 0), (0, 40, 50, 40), (80, 10, 120, 10)], [(0, 0, 0, 40), (50, 0, 50, 40)]) == [(0, 0, 50, 40)]


def test_a_framed_part_of_a_form_stays_text(tmp_path):
    def page(c):
        write(c, text_of(3, 560, 500))
        c.roundRect(60, 380, 300, 90, 6)
        write(c, [(70, 450, 10, "Name: Anna Smith"), (70, 430, 10, "Course: first year"), (70, 410, 10, "Date: 1 May")])
        write(c, text_of(4, 340, 280))
    body, _, _ = read(draw(tmp_path / "f.pdf", [page]))
    assert body.find(".//img") is None
    assert [t for t in texts(body) if ":" in t] == ["Name: Anna Smith", "Course: first year", "Date: 1 May"]
    assert not any(el.tag.startswith("h") and el.tag != "hr" for el in body)


@pytest.mark.parametrize("sign", ["-", "o", "\u2022"])
def test_a_list_is_no_table(tmp_path, sign):
    entries = ["a hospital", "a clinic", "a house for rest", "a school in the country", "a centre for children"]

    def page(c):
        write(c, text_of(5, 560, 480))
        for n, entry in enumerate(entries):
            write(c, [(75, 460 - 14 * n, 10, sign), (100, 460 - 14 * n, 10, entry)])
        write(c, text_of(6, 370, 300))
    body, _, _ = read(draw(tmp_path / "l.pdf", [page]))
    assert body.find(".//table") is None
    assert [t for t in texts(body) if t.startswith(sign + " ")] == [f"{sign} {entry}" for entry in entries]


def test_boxes_joined_by_lines_are_one_picture(tmp_path):
    def page(c):
        write(c, text_of(7, 560, 480))
        for k in range(3):
            for n in range(2):
                x, y = 60 + 110 * k, 380 - 100 * n
                c.rect(x, y, 80, 50)
                write(c, [(x + 6, y + 30, 9, f"Part {k + 1}{n + 1}"), (x + 6, y + 15, 9, "of the work")])
                if k:
                    c.line(x - 30, y + 25, x, y + 25)
            c.line(100 + 110 * k, 330, 100 + 110 * k, 380)
        write(c, text_of(8, 230, 180))
    body, _, _ = read(draw(tmp_path / "d.pdf", [page]))
    assert len(list(body.iter("img"))) == 1 and body.find(".//table") is None
    assert not any("Part 1" in t for t in texts(body))


def test_a_caption_in_the_frame_of_a_chart_stays_text(tmp_path):
    def page(c):
        write(c, text_of(9, 560, 500))
        c.rect(50, 180, 320, 300)
        c.line(80, 230, 80, 485)  # the chart reaches over the frame
        for k in range(60):
            c.line(80 + 4 * k, 230 + (k * 37) % 190, 84 + 4 * k, 230 + ((k + 1) * 37) % 190)
        write(c, [(60, 200, 8, "Fig. 1 Most of the letters came in the morning of the first day")])
        write(c, text_of(10, 160, 100))
    body, _, _ = read(draw(tmp_path / "c.pdf", [page]))
    assert len(list(body.iter("img"))) == 1
    assert any(t.startswith("Fig. 1 Most of the letters") for t in texts(body))


def test_an_address_alone_is_no_heading():
    for text in ("www.example.org", "https://example.org/a", "Tel. 01 23 45 67 89", "someone@example.org"):
        assert CONTACT.match(text)
    for text in ("Telephones of the town", "Chapter 1", "www.example.org and others"):
        assert not CONTACT.match(text)


def test_two_pages_side_by_side(tmp_path):
    """Each half is read by itself, its columns too, and the sheet has the number of its left page."""
    path = tmp_path / "s.pdf"
    c = canvas.Canvas(str(path), pagesize=(840, 595))
    for sheet in range(3):
        said = iter(f"{name}{sheet}" for name in ("Left", "Middle", "Right", "Last"))
        for half in (0, 420):
            write(c, [(half + 40, 540, 18, f"Title number {sheet * 2 + bool(half) + 1} of the brochure")], "Helvetica-Bold")
            for column in (0, 1):
                x, name = half + 40 + 180 * column, next(said)
                write(c, [(x, 500 - 13 * n, 9, (name + " " if not n else "") + " ".join(sentence(n + half + 7 * column + 90 * sheet, 6).split()[:6]).lower())
                          for n in range(20 + 3 * column)])
        write(c, [(40, 30, 9, str(2 * sheet + 2)), (790, 30, 9, str(2 * sheet + 3))])
        c.showPage()
    c.save()
    body, _, _ = read(path)
    whole = " ".join(texts(body))
    places = [whole.index(f"{name}{sheet}") for sheet in range(3) for name in ("Left", "Middle", "Right", "Last")]
    assert places == sorted(places)
    heads = ["".join(el.itertext()).strip() for el in body if el.tag in ("h1", "h2", "h3")]
    assert heads == [f"Title number {n} of the brochure" for n in range(1, 7)]


def test_a_column_of_data_is_no_header(tmp_path):
    """The same first lines on some pages, with the text right under them."""
    def page(n):
        def inner(c):
            if n in (2, 4):
                write(c, [(60, 560 - 12 * k, 10, t) for k, t in enumerate(("Material", "Steel and glass of the best kind", f"Weight {n}0 kg with its box"))])
            else:
                write(c, text_of(20 + n, 560, 530))
            write(c, text_of(40 + n, 480, 300))
        return inner
    body, _, _ = read(draw(tmp_path / "c.pdf", [page(n) for n in range(7)]))
    assert sum("Material" in t for t in texts(body)) == 2


@pytest.mark.parametrize("pages, listed", [(3, False), (6, False)])
def test_a_file_without_contents_gets_none(tmp_path, pages, listed):
    def page(n):
        def inner(c):
            write(c, [(60, 540, 18, f"Chapter {n + 1}")], "Helvetica-Bold")
            write(c, text_of(60 + n, 500, 200))
        return inner
    source = draw(tmp_path / "short.pdf", [page(n) for n in range(pages)])
    convert_file(source, tmp_path / "short.md")
    found = (tmp_path / "short.md").read_text(encoding="utf-8")
    assert (found.count("Chapter 1") > 1) == listed
