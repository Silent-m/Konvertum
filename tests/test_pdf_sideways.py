"""Text turned sideways in the cells of a table of a PDF file."""
import sys
from pathlib import Path

import pytest
from reportlab.pdfgen import canvas

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def turned(p, text, x, y, way=90, size=10):
    p.saveState()
    p.translate(x, y)
    p.rotate(way)
    p.setFont("Helvetica", size)
    p.drawString(0, 0, text)
    p.restoreState()


def read(path, draw, rotation=0, shift=0):
    p = canvas.Canvas(str(path), pagesize=(595, 842))
    p.setFont("Helvetica", 10)
    draw(p)
    if rotation:
        p.setPageRotation(rotation)
    if shift:
        p.setCropBox((shift, shift, 595 - shift, 842 - shift))
    p.showPage()
    p.save()
    root, warnings = m.fb2_source(path)
    tables = [[[(" ".join("".join(c.itertext()).split()), c.get("colspan"), c.get("rowspan")) for c in row] for row in table]
              for table in root.iter(FB + "table")]
    return tables, warnings, " ".join("".join(root.find(FB + "body").itertext()).split())


def grid(p, xs, ys):
    for x in xs:
        p.line(x, ys[0], x, ys[-1])
    for y in ys:
        p.line(xs[0], y, xs[-1], y)


def told(warnings):
    return any("sideways" in w for w in warnings)


def texts(table):
    return [[cell[0] for cell in row] for row in table]


@pytest.mark.parametrize("way", [90, -90])
@pytest.mark.parametrize("shift", [0, 20])
def test_a_row_of_sideways_names(tmp_path, way, shift):
    xs, ys = [60, 200, 260, 320, 380], [700, 620, 600, 580, 560]

    def page(p):
        p.drawString(60, 760, "Ordinary words above the table.")
        grid(p, xs, ys)
        for x, name in zip(xs[1:], ("Width", "Whole height", "Weight")):
            turned(p, name, x + 33, 625 if way == 90 else 695, way)
        for n, y in enumerate(ys[1:-1]):
            for x, cell in zip(xs, (f"Place number {n}", f"{n}.5", f"{n + 3}.25", f"{n + 7}")):
                p.drawString(x + 5, y - 14, cell)
    tables, warnings, _ = read(tmp_path / "t.pdf", page, shift=shift)
    assert texts(tables[0]) == [["", "Width", "Whole height", "Weight"], ["Place number 0", "0.5", "3.25", "7"],
                                ["Place number 1", "1.5", "4.25", "8"], ["Place number 2", "2.5", "5.25", "9"]]
    assert not any("sideways" in w for w in warnings)


def test_sideways_names_beside_an_ordinary_one(tmp_path):
    xs, ys = [60, 200, 260, 320], [700, 620, 600, 580]

    def page(p):
        grid(p, xs, ys)
        p.drawString(65, 655, "Place")
        turned(p, "First line", 225, 625)
        turned(p, "and second", 238, 625)
        turned(p, "Height", 290, 625)
        for n, y in enumerate(ys[1:-1]):
            for x, cell in zip(xs, (f"Place number {n}", f"{n}.5", f"{n + 3}.25")):
                p.drawString(x + 5, y - 14, cell)
    tables, warnings, _ = read(tmp_path / "t.pdf", page)
    assert texts(tables[0])[0] == ["Place", "First line and second", "Height"] and not told(warnings)


@pytest.mark.parametrize("upright", [True, False])
def test_the_name_of_a_group_of_rows(tmp_path, upright):
    """With lines round every cell, and as in books, with level lines only."""
    def page(p):
        xs = [60, 85, 200, 300, 400]
        rows = [700 - 20 * n for n in range(8)]
        for y in (rows[0], rows[1], rows[4], rows[7]) if not upright else (rows[0], rows[1], rows[4], rows[7]):
            p.line(xs[0], y, xs[-1], y)
        if upright:
            for y in rows:
                p.line(xs[1], y, xs[-1], y)
            for x in xs:
                p.line(x, rows[0], x, rows[-1])
        for x, cell in zip(xs[1:], ("Name", "First", "Second")):
            p.drawString(x + 5, rows[0] - 14, cell)
        for n in range(6):
            for x, cell in zip(xs[1:], (f"Row {n}", f"{n}.5", f"{n + 3}.25")):
                p.drawString(x + 5, rows[n + 1] - 14, cell)
        turned(p, "North", 76, rows[4] + 15)
        turned(p, "South", 76, rows[7] + 15)
    tables, warnings, _ = read(tmp_path / "t.pdf", page)
    assert len(tables) == 1 and not told(warnings)
    assert texts(tables[0]) == [["", "Name", "First", "Second"], ["North", "Row 0", "0.5", "3.25"], ["Row 1", "1.5", "4.25"], ["Row 2", "2.5", "5.25"],
                                ["South", "Row 3", "3.5", "6.25"], ["Row 4", "4.5", "7.25"], ["Row 5", "5.5", "8.25"]]
    assert tables[0][1][0] == ("North", None, "3") and tables[0][4][0] == ("South", None, "3")


def test_sideways_text_beside_a_table_is_told_as_before(tmp_path):
    def page(p):
        grid(p, [60, 200, 260, 320], [700, 680, 660, 640])
        for n in range(3):
            for x, cell in zip((60, 200, 260), (f"Place number {n}", f"{n}.5", f"{n + 3}.25")):
                p.drawString(x + 5, 686 - 20 * n, cell)
        turned(p, "Printed at the edge", 30, 300)
    tables, warnings, text = read(tmp_path / "t.pdf", page)
    assert texts(tables[0])[0] == ["Place number 0", "0.5", "3.25"]
    assert "edge" not in text and any("sideways" in w for w in warnings)


def test_a_page_shown_turned(tmp_path):
    """The whole page is turned when it is shown, and its table has sideways names."""
    def page(p):
        p.translate(595, 0)
        p.rotate(90)
        xs, ys = [60, 200, 260, 320], [500, 420, 400, 380]
        grid(p, xs, ys)
        for x, name in zip(xs[1:], ("Width", "Height")):
            turned(p, name, x + 33, 425)
        for n, y in enumerate(ys[1:-1]):
            for x, cell in zip(xs, (f"Place number {n}", f"{n}.5", f"{n + 3}.25")):
                p.drawString(x + 5, y - 14, cell)
    tables, warnings, _ = read(tmp_path / "t.pdf", page, rotation=90)
    assert texts(tables[0])[0] == ["", "Width", "Height"] and not told(warnings)
