"""Word, ODT and RTF files made from PDF files look like the pages: fonts, colours, paper, columns, tables and the places of pictures."""
import io
import json
import random
import re

import pytest

pytest.importorskip("pypdfium2")
canvas = pytest.importorskip("reportlab.pdfgen.canvas")

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from PIL import Image  # noqa: E402
from reportlab.lib.utils import ImageReader  # noqa: E402

import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import pdf_look  # noqa: E402
import pdf_process  # noqa: E402
from pdf_to_fb2 import PdfReader  # noqa: E402

WIDTH, HEIGHT = 420, 595
WORDS = "the house stood near a river and every morning light came through small windows while people walked along".split()


def sentence(seed, count=9):
    chosen = random.Random(seed)
    return " ".join(chosen.choice(WORDS) for _ in range(count)).capitalize() + "."


def draw(path, pages, size=(WIDTH, HEIGHT)):
    c = canvas.Canvas(str(path), pagesize=size)
    for page in pages:
        page(c)
        c.showPage()
    c.save()
    return path


def write(c, x, y, text, size=10, font="Helvetica", colour="#000000"):
    c.setFillColor(colour)
    c.setFont(font, size)
    c.drawString(x, y, text)


def column(c, x, top, last, seed, count=6):
    for n, y in enumerate(range(top, last, -14)):
        write(c, x, y, sentence(seed * 50 + n, count))


def picture(c, x, y, width, height, colour):
    data = io.BytesIO()
    image = Image.effect_noise((60, 40), 90).convert("RGB")
    image.paste(colour, (10, 10, 50, 30))
    image.save(data, "PNG")
    data.seek(0)
    c.drawImage(ImageReader(data), x, y, width, height)


def convert(src, out, **options):
    m.convert_file(src, out, options=m.Options(**options))
    return Document(out) if out.suffix == ".docx" else out


def texts(doc):
    return [p.text for p in doc.paragraphs if p.text.strip()]


def colour(run):
    return str(run.font.color.rgb) if run.font.color and run.font.color.type else None


def cover(c):
    picture(c, 30, 500, 120, 60, "red")
    write(c, 60, 420, "A guide for visitors", 28, "Helvetica-Bold", "#c00000")
    write(c, 60, 330, sentence(1, 8), 12, "Times-Roman", "#0000c0")
    write(c, 60, 316, sentence(2, 8), 12, "Times-Roman", "#0000c0")
    picture(c, 60, 40, 100, 50, "blue")
    write(c, 300, 60, "Number 2020-17", 8)


def chapter(c):
    for y in range(540, 60, -14):
        write(c, 60, y, sentence(y + 1000 * c.getPageNumber(), 8))


def test_a_cover_stays_on_its_page(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [cover, chapter, chapter]), tmp_path / "a.docx")
    title = next(p for p in doc.paragraphs if p.text == "A guide for visitors")
    assert title.runs[0].font.size.pt == 28 and colour(title.runs[0]) == "C00000"
    assert title.paragraph_format.left_indent.pt == pytest.approx(30, abs=4) and title.paragraph_format.space_before.pt > 30
    under = next(p for p in doc.paragraphs if p.text.startswith(sentence(1, 8)))
    assert colour(under.runs[0]) == "0000C0" and under.runs[0].font.name == "Times New Roman"
    body = list(doc.element.body)
    first = body[0]
    assert first.find(".//" + qn("w:drawing")) is not None and doc.paragraphs[0].paragraph_format.left_indent in (None, 0)
    side, = doc.tables  # the picture at the foot of the page and the words beside it
    assert side.cell(0, 0)._tc.find(".//" + qn("w:drawing")) is not None and side.cell(0, 1).text.strip() == "Number 2020-17"
    assert not any(line.get(qn("w:val")) not in ("nil", "none") for line in side._tbl.iter(qn("w:left"), qn("w:top")) if line.get(qn("w:val")))
    paper = doc.sections[0]
    assert paper.page_width.pt == pytest.approx(WIDTH, abs=1) and paper.page_height.pt == pytest.approx(HEIGHT, abs=1)
    at = [n for n, el in enumerate(body) if el.find(".//" + qn("w:sectPr")) is not None]
    assert body.index(side._tbl) < at[0] and "".join(t.text for t in body[at[0] + 1].iter(qn("w:t"))).startswith(sentence(2540, 8))


def test_other_formats_and_never_stay_as_they_were(tmp_path):
    src = draw(tmp_path / "a.pdf", [cover, chapter, chapter])
    plain = convert(src, tmp_path / "b.docx", text_look="never")
    assert not any(colour(r) == "C00000" for p in plain.paragraphs for r in p.runs)
    assert "#c00000" not in convert(src, tmp_path / "a.fb2").read_text(encoding="utf-8").lower()
    for fmt in ("odt", "rtf"):
        out = convert(src, tmp_path / f"a.{fmt}")
        again = convert(out, tmp_path / f"{fmt}.docx")
        assert any(colour(r) == "C00000" and r.font.size.pt == 28 for p in again.paragraphs for r in p.runs)


def test_two_columns_and_an_empty_page(tmp_path):
    def columns(c):
        column(c, 40, 540, 60, 3, 5)
        column(c, 225, 540, 60, 4, 5)
    doc = convert(draw(tmp_path / "a.pdf", [chapter, lambda c: None, columns, columns]), tmp_path / "a.docx")
    counts = [int(s._sectPr.find(qn("w:cols")).get(qn("w:num")) or 1) for s in doc.sections]
    assert counts[-1] == 2 and counts[0] == 1
    breaks = [p for p in doc.paragraphs if p.paragraph_format.page_break_before and not p.text]
    assert breaks  # the empty page
    words = " ".join(texts(doc)).split()
    assert words.index(sentence(150, 5).split()[0]) >= 0 and " ".join(words).index(sentence(150, 5)) < " ".join(words).index(sentence(200, 5))


def test_the_printed_contents_stay_with_their_page_numbers(tmp_path):
    def contents(c):
        write(c, 60, 540, "Contents", 16, "Helvetica-Bold")
        for n in range(8):
            name = f"Chapter {n + 1}"
            dots = "." * 70
            write(c, 60, 500 - 16 * n, name + " " + dots + f" {n + 2}")

    def part(n):
        def page(c):
            write(c, 60, 540, f"Chapter {n + 1}", 16, "Helvetica-Bold")
            for y in range(500, 300, -14):
                write(c, 60, y, sentence(n * 100 + y, 8))
        return page
    doc = convert(draw(tmp_path / "a.pdf", [contents, *map(part, range(8))]), tmp_path / "a.docx")
    lines = [p for p in doc.paragraphs if re.fullmatch(r"Chapter \d\t\d", p.text)]
    assert [p.text for p in lines] == [f"Chapter {n}\t{n + 1}" for n in range(1, 9)]
    assert lines[0].paragraph_format.tab_stops[0].leader == 1  # dots
    assert sum(1 for p in doc.paragraphs if p.text.startswith("Chapter 3")) == 2
    starts = [p for p in doc.paragraphs if re.fullmatch(r"Chapter \d", p.text)]
    assert len(starts) == 8


def grid(c, xs, ys):
    c.setLineWidth(0.5)
    for x in xs:
        c.line(x, ys[0], x, ys[-1])
    for y in ys:
        c.line(xs[0], y, xs[-1], y)


def test_colours_lines_and_places_in_a_table(tmp_path):
    def page(c):
        write(c, 60, 560, sentence(5, 8))
        c.setFillColor("#c0c0c0")
        c.rect(50, 500, 320, 30, stroke=0, fill=1)
        grid(c, (50, 210, 370), (530, 500, 440, 400))
        c.setFont("Helvetica-Bold", 10)
        c.setFillColor("#000000")
        c.drawCentredString(130, 511, "Name")
        c.drawCentredString(290, 511, "Amount")
        write(c, 54, 466, "First")
        write(c, 54, 416, "Second")
        c.drawCentredString(290, 466, "100 in all")
        c.drawCentredString(290, 416, "20")
        write(c, 60, 370, sentence(6, 8))
    doc = convert(draw(tmp_path / "a.pdf", [page]), tmp_path / "a.docx")
    table, = doc.tables
    assert [[cell.text for cell in row.cells] for row in table.rows] == [["Name", "Amount"], ["First", "100 in all"], ["Second", "20"]]
    fills = [[(cell._tc.find(".//" + qn("w:shd")).get(qn("w:fill")) if cell._tc.find(".//" + qn("w:shd")) is not None else None)
              for cell in row.cells] for row in table.rows]
    assert [fill and fill.upper() for fill in fills[0]] == ["C0C0C0"] * 2 and fills[1:] == [[None] * 2] * 2
    assert table.cell(1, 1).paragraphs[0].alignment == 1 and table.cell(1, 0).paragraphs[0].alignment in (None, 0)
    assert [round(row.height.pt) for row in table.rows] == [30, 60, 40]
    assert table.cell(1, 0).vertical_alignment == 1


def test_tables_with_names_of_their_own_are_not_joined(tmp_path):
    """The next page begins with a table of the same columns under a name of its own."""
    def rows(c, top, name, first):
        c.setLineWidth(0.5)
        c.rect(50, top, 320, 20)
        c.setFont("Helvetica-Bold", 10)
        c.drawCentredString(210, top + 6, name)
        grid(c, (50, 210, 370), (top, top - 20, top - 40, top - 60))
        for n, (a, b) in enumerate([("Item", "Value of it"), (first, "one"), (first + " too", "two")]):
            font = "Helvetica" if n else "Helvetica-Bold"
            write(c, 54, top - 14 - 20 * n, a, font=font)
            write(c, 214, top - 14 - 20 * n, b, font=font)
    doc = convert(draw(tmp_path / "a.pdf", [lambda c: (column(c, 60, 540, 160, 1), rows(c, 110, "Birds", "Crow")),
                                            lambda c: rows(c, 540, "Fishes", "Pike")]), tmp_path / "a.docx")
    assert [(t.cell(0, 0).text, t.cell(2, 0).text, len(t.rows)) for t in doc.tables] == [("Birds", "Crow", 4), ("Fishes", "Pike", 4)]


def test_a_form_of_tables_is_text_and_no_drawing(tmp_path):
    """Frames close to each other, whose lines meet, were taken for a chart or a table that cannot be read."""
    def page(c):
        c.setLineWidth(0.5)
        c.rect(40, 430, 340, 120)
        for n in range(6):
            write(c, 44, 535 - 14 * n, f"Name {n}", 7)
            write(c, 180, 535 - 14 * n, f"Value of {n}", 7)
        c.rect(40, 405, 60, 15)
        write(c, 44, 409, "COSTS", 7, "Helvetica-Bold")
        xs, ys = (40, 110, 180, 250, 320, 380), list(range(405, 170, -28))
        grid(c, xs, ys)
        for r in range(len(ys) - 1):
            for k, x in enumerate(xs[:-1]):
                write(c, x + 3, ys[r] - 10, f"C{r}{k}", 7)
                write(c, x + 20, ys[r] - 22, f"{r}{k}.50", 7)
    doc = convert(draw(tmp_path / "a.pdf", [page]), tmp_path / "a.docx")
    every = "".join(t.text or "" for t in doc.element.body.iter(qn("w:t")))
    assert doc.element.body.find(".//" + qn("w:drawing")) is None
    for said in ("Name 5", "Value of 5", "COSTS", "C74", "64.50"):
        assert said in every


def test_a_slanted_f_does_not_cut_a_word():
    """The boxes of slanted letters reach over the next ones; that of the f has been cut already."""
    class Font:
        bold = italic = True
        math = False
        name = "Some-BoldItalic"
    run, x = [], 50.0
    for char in "the prices and tarifaires of it":
        wide = 3.0 if char == " " else 5.0
        run.append((char, x, x + (wide if char == "f" else wide + 2.4), 100.0))
        x += wide
    run = [char for n, char in enumerate(run) if n != 3]  # one space is missing in the file
    words = PdfReader.split_run(run, Font, 10.0)
    assert [w.text for w in words] == ["the", "prices", "and", "tarifaires", "of", "it"]


def test_families():
    assert pdf_look.family("ABCDEF+Calibri-BoldItalic") == "Calibri" and pdf_look.family("TimesNewRomanPS-BoldMT") == "Times New Roman"
    assert pdf_look.family("Unheard", pdf_look.SERIF) == "Times New Roman" and pdf_look.family("Unheard") == "Arial"
    assert pdf_look.family("") is None
    assert pdf_look.family("MonotypeCorsiva") == "Monotype Corsiva" and pdf_look.family("LucidaMono") == "Courier New"
    assert pdf_look.family("ABCDEF+Wingdings-Regular", pdf_look.SERIF) is None


def test_a_fault_in_the_look_does_not_cost_the_text(tmp_path, monkeypatch):
    src = draw(tmp_path / "a.pdf", [cover, chapter])

    def fails(self, flow):
        raise IndexError
    monkeypatch.setattr(pdf_look.Look, "begin", fails)
    job = json.loads(json.dumps({"path": str(src), "name": "a.pdf", "look": True}))
    result = pdf_process.read(job, tmp_path)
    assert not result["placed"] and not result.get("error")


def test_a_heading_on_a_coloured_bar(tmp_path):
    def page(c):
        c.setFillColor("#606060")
        c.rect(50, 520, 320, 26, stroke=0, fill=1)
        write(c, 60, 528, "Parcels", 14, "Helvetica-Bold", "#ffffff")
        for y in range(490, 200, -14):
            write(c, 54, y, sentence(y, 8))
    doc = convert(draw(tmp_path / "a.pdf", [page, chapter]), tmp_path / "a.docx")
    bar = next(p for p in doc.paragraphs if p.text == "Parcels")
    assert bar._p.pPr.find(qn("w:shd")).get(qn("w:fill")).upper() == "606060" and colour(bar.runs[0]) == "FFFFFF"


def test_pages_larger_than_any_paper_keep_usual_letters(tmp_path):
    """Word knows no paper of this size: the letters of a poster would be far too large on any other."""
    def page(c):
        for n in range(8):
            write(c, 150, 2200 - 90 * n, sentence(n), 60)
    size = 1700, 2400
    assert PdfReader("a.pdf", draw(tmp_path / "a.pdf", [page], size).read_bytes(), look=True).look is None
    convert(tmp_path / "a.pdf", tmp_path / "a.docx")
    runs = [run for par in Document(tmp_path / "a.docx").paragraphs for run in par.runs]
    assert runs and all(run.font.size is None or run.font.size.pt < 30 for run in runs)


def sheet_of_cells(c, rows=25, columns=10):
    for row in range(rows):
        for n in range(columns):
            c.setFillColor("#ffeecc" if row % 2 else "#ffffff")
            for _ in range(2):  # some programs draw all twice
                c.rect(20 + 38 * n, 550 - 20 * row, 38, 20, fill=1, stroke=1)
            write(c, 23 + 38 * n, 556 - 20 * row, f"{row * 37 + n}", 7)


def test_lines_of_many_cells_are_found_by_their_place(tmp_path):
    reader = PdfReader("a.pdf", draw(tmp_path / "a.pdf", [sheet_of_cells]).read_bytes(), look=True)
    reader.read()
    look = reader.look
    assert 500 < len(look.rules[0]) == len(set(look.rules[0]))
    for y in (60, 133.5, 300, 570):
        near = look.at_height(0, "rules", y, 8)
        assert len(near) < 0.3 * len(look.rules[0])
        assert [one for one in near if one[0][1] - 8 <= y <= one[0][3] + 8] == [one for one in look.rules[0] if one[0][1] - 8 <= y <= one[0][3] + 8]
    upright = look.index(0, "rules", "across", 96, 96, 8)
    assert [one for one in upright if one[0][0] - 8 <= 96 <= one[0][2] + 8] == [one for one in look.rules[0] if one[0][0] - 8 <= 96 <= one[0][2] + 8]


def test_many_drawn_cells_do_not_fill_the_memory(tmp_path, monkeypatch):
    monkeypatch.setattr(pdf_look, "MOST_IN_ALL", 1500)
    reader = PdfReader("a.pdf", draw(tmp_path / "a.pdf", [sheet_of_cells] * 4).read_bytes(), look=True)
    reader.read()
    assert reader.look.rules[1] and not reader.look.rules[3]


def test_a_fault_while_the_look_is_read_does_not_cost_the_text_and_is_told(tmp_path, monkeypatch):
    draw(tmp_path / "a.pdf", [lambda c: write(c, 40, 500, sentence(1))])
    job = {"name": "a.pdf", "path": str(tmp_path / "a.pdf"), "look": True}
    assert pdf_process.LOOK_LEFT_OUT not in pdf_process.read(job, tmp_path)["warnings"]
    monkeypatch.setattr(pdf_look.Look, "begin", lambda self, flow: {}[0])
    result = pdf_process.read(job, tmp_path)
    assert not result["placed"] and pdf_process.LOOK_LEFT_OUT in result["warnings"]
    assert sentence(1).encode() in (tmp_path / "body.xml").read_bytes()
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(pdf_process.LOOK_LEFT_OUT).startswith("Сохранить шрифты")


def test_what_the_file_says_about_an_unknown_font_counts():
    look = pdf_look.Look(type("Reader", (), {"raw": None})())
    look.kinds = {"AdvOT1": pdf_look.SERIF, "AdvOT3": pdf_look.MONO}
    found = [look.family(type("Word", (), {"face": face})()) for face in ("AdvOT1", "AdvOT2", "AdvOT3", "Arial-BoldMT")]
    assert found == ["Times New Roman", "Arial", "Courier New", "Arial"]
