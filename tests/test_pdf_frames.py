"""Frames and coloured boxes of PDF files: round headers and footers, round paragraphs, and the style of the lines of tables."""
import re
import zipfile

import pytest

pytest.importorskip("pypdfium2")
pytest.importorskip("reportlab")

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from reportlab.lib.colors import HexColor  # noqa: E402

import book_extras as extras  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import pdf_heads  # noqa: E402
import pdf_look  # noqa: E402
import pdf_process  # noqa: E402
import pdf_shapes  # noqa: E402
from pdf_to_fb2 import PdfReader  # noqa: E402
from test_pdf_look import HEIGHT, WIDTH, convert, draw, sentence, write  # noqa: E402

ADDRESS = "https://example.com/garden"


def notice(c, y, lines=True):
    """A grey box with a black frame over the whole width, whose lowest line stands at y."""
    c.setFillColor(HexColor("#dddddd"))
    c.setStrokeColor(HexColor("#000000"))
    c.setLineWidth(0.75)
    c.rect(20, y - 6, WIDTH - 40, 32, fill=1, stroke=1)
    c.setFont("Helvetica-Bold", 10)
    parts = (("A list for ", "#000000"), ("MEMBERS ONLY", "#ff0000"), (" of the garden club", "#000000"))
    x = (WIDTH - sum(c.stringWidth(text, "Helvetica-Bold", 10) for text, _ in parts)) / 2
    for text, colour in parts:
        write(c, x, y + 13, text, 10, "Helvetica-Bold", colour)
        x += c.stringWidth(text, "Helvetica-Bold", 10)
    wide = c.stringWidth(ADDRESS, "Helvetica-Bold", 10)
    write(c, (WIDTH - wide) / 2, y, ADDRESS, 10, "Helvetica-Bold", "#0000ff")
    c.setFillColor(HexColor("#0000ff"))
    c.rect((WIDTH - wide) / 2, y - 1.6, wide, 0.8, fill=1, stroke=0)


def line(c, x0, y0, x1, y1, shades=("#c0c0c0", "#606060", "#000000"), size=0.72):
    """A line of several strokes, from the left or from the top."""
    for n, shade in enumerate(shades):
        if shade:
            c.setFillColor(HexColor(shade))
            if x0 == x1:
                c.rect(x0 + n * size, y0, size, y1 - y0, fill=1, stroke=0)
            else:
                c.rect(x0, y0 - (n + 1) * size, x1 - x0, size, fill=1, stroke=0)


def table(c, top, rows, **look):
    """Under a title row with a grey ground."""
    c.setFillColor(HexColor("#dcdcdc"))
    c.rect(20, top - 24, WIDTH - 40, 24, fill=1, stroke=0)
    for n in range(rows + 1):
        line(c, 20, top - 24 * n, WIDTH - 20, top - 24 * n, **look)
    for x in (20, 120, WIDTH - 22):
        line(c, x, top - 24 * rows, x, top, **look)
    for n in range(rows):
        for x, text in ((26, "Name of a flower" if not n else f"Flower {n}"), (126, sentence(n * 7 + 60 * c.getPageNumber(), 5))):
            if n or x == 26:
                write(c, x, top - 24 * n - 16, text)
    write(c, 240, top - 16, "Advice", 10, "Helvetica-Bold")


def paged(c):
    notice(c, 555)
    table(c, 544, 18)
    notice(c, 30)


def borders(cell):
    return {el.tag.split("}")[1]: el.get(qn("w:val")) for el in cell._tc.tcPr.find(qn("w:tcBorders"))}


@pytest.fixture(scope="module")
def framed(tmp_path_factory):
    folder = tmp_path_factory.mktemp("framed")
    return draw(folder / "a.pdf", [paged] * 3)


def test_a_header_in_a_grey_frame_above_a_table(framed, tmp_path):
    doc = convert(framed, tmp_path / "a.docx")
    for part in (doc.sections[0].header, doc.sections[0].footer):
        lines = [p for p in part.paragraphs if "".join(t.text or "" for t in p._p.iter(qn("w:t")))]
        assert len(lines) == 2
        for par in lines:
            props = par._p.pPr
            assert props.find(qn("w:shd")).get(qn("w:fill")) == "DDDDDD" and len(props.find(qn("w:pBdr"))) >= 4
            assert props.find(qn("w:jc")).get(qn("w:val")) == "center"
        red = next(run for run in lines[0].runs if run.text == "MEMBERS ONLY")
        assert str(red.font.color.rgb) == "FF0000" and red.font.bold
        link = lines[1]._p.find(qn("w:hyperlink"))
        assert part.part.rels[link.get(qn("r:id"))].target_ref == ADDRESS
    assert doc.tables[0].cell(0, 0).text == "Name of a flower" and doc.tables[0].cell(0, 1).text == "Advice"
    body = "".join(t.text or "" for t in doc.element.body.iter(qn("w:t")))
    assert "MEMBERS" not in body and all(f"Flower {n}" in body for n in range(1, 18))


def test_raised_lines_and_the_ground_of_the_titles(framed, tmp_path):
    doc = convert(framed, tmp_path / "a.docx")
    for cell in (doc.tables[0].cell(0, 1), doc.tables[0].cell(4, 0)):
        assert set(borders(cell).values()) == {"threeDEmboss"}
    for cell in doc.tables[0].rows[0].cells:
        assert cell._tc.tcPr.find(qn("w:shd")).get(qn("w:fill")) == "DCDCDC"


def test_the_same_in_odt_and_rtf(framed, tmp_path):
    with zipfile.ZipFile(convert(framed, tmp_path / "a.odt")) as odt:
        styles, content = odt.read("styles.xml").decode(), odt.read("content.xml").decode()
    assert "MEMBERS ONLY" in styles and ADDRESS in styles and "#dddddd" in styles.lower() and "#ff0000" in styles.lower()
    assert re.search(r'fo:border[-\w]*="[\d.]+(?:pt|cm|in) ridge', content)
    rtf = convert(framed, tmp_path / "a.rtf").read_text("latin-1")
    assert r"\brdremboss" in rtf and ADDRESS in rtf and "MEMBERS ONLY" in rtf


@pytest.mark.parametrize("shades, kind", [
    (("#000000", "#606060", "#c0c0c0"), "groove"), (("#000000", None, "#000000"), "double"), (("#000000", "#000000"), "single")])
def test_kinds_of_lines(shades, kind):
    near = [((20, 100 - n, 200, 100.7 - n), shade, 0.7) for n, shade in enumerate(shades) if shade]
    near = [((a, y0 + n * 0.3, c, y1 + n * 0.3), shade, size) for n, ((a, y0, c, y1), shade, size) in enumerate(near)] if kind != "double" else near
    assert pdf_look.joined_line(near, False).split()[0] == kind


def test_frames_of_cells_side_by_side_are_no_double_line():
    near = [((20, 100, 200, 100), "#ff8000", 0.5), ((20, 101.4, 200, 101.4), "#ff8000", 0.5)]
    assert pdf_look.joined_line(near, False) == extras.edge("single", 0.5, "#ff8000")


def test_a_bar_on_one_page_only_stays_in_the_text(tmp_path):
    def page(c):
        if c.getPageNumber() == 2:
            c.setFillColor(HexColor("#dddddd"))
            c.rect(40, 540, WIDTH - 80, 18, fill=1, stroke=0)
            write(c, 46, 545, "Roses and tulips", 10, "Helvetica-Bold")
        for y in range(520, 60, -14):
            write(c, 40, y, sentence(y + 1000 * c.getPageNumber(), 8))
    doc = convert(draw(tmp_path / "a.pdf", [page] * 3), tmp_path / "a.docx")
    assert any(p.text == "Roses and tulips" for p in doc.paragraphs)
    assert not any(p.text for p in doc.sections[0].header.paragraphs)


def test_a_frame_round_a_paragraph(tmp_path):
    def page(c):
        for y in range(540, 400, -14):
            write(c, 40, y, sentence(y, 9))
        c.setLineWidth(1)
        c.setStrokeColor(HexColor("#008000"))
        c.setFillColor(HexColor("#eeffee"))
        c.rect(60, 330, 300, 40, fill=1, stroke=1)
        write(c, 70, 354, "Water the roses early in the morning, and never at noon, when")
        write(c, 70, 340, "the sun is high above the garden.")
        for y in range(310, 100, -14):
            write(c, 40, y, sentence(y, 9))
    doc = convert(draw(tmp_path / "a.pdf", [page]), tmp_path / "a.docx")
    par = next(p for p in doc.element.body.iter(qn("w:p")) if "Water the roses" in "".join(t.text or "" for t in p.iter(qn("w:t"))))
    sides = par.pPr.find(qn("w:pBdr"))
    assert sides is not None and {side.get(qn("w:color")) for side in sides} == {"008000"}
    assert par.pPr.find(qn("w:shd")).get(qn("w:fill")) == "EEFFEE"


def test_marks_go_through_the_second_process():
    piece = extras.marked("Roses", ["strong", ("look", "color:#ff0000"), ("link", ADDRESS)])
    part = {"at": 0, "heads": [("header", "default", [("center", (piece, " and tulips"))])]}
    [made] = pdf_process.written([part])
    pieces = [pdf_process.as_piece(p) for p in made["heads"][0][2][0][1]]
    assert pieces == ["Roses", " and tulips"] and pieces[0].marks == piece.marks
    assert extras.link_of(pieces[0]) == ADDRESS and extras.marks_of(pieces[0])[1] == "color:#ff0000"


def test_raised_lines_of_a_word_file_stay(framed, tmp_path):
    convert(framed, tmp_path / "a.docx")
    for first, second in (("a.docx", "b.rtf"), ("b.rtf", "c.docx"), ("a.docx", "b.odt"), ("b.odt", "d.docx"), ("a.docx", "c.pdf")):
        m.convert_file(tmp_path / first, tmp_path / second, options=m.Options())
    for name in ("c.docx", "d.docx"):
        assert "threeDEmboss" in borders(Document(tmp_path / name).tables[0].cell(4, 0)).values()
    assert (tmp_path / "c.pdf").stat().st_size > 1000


def test_a_table_up_to_the_foot_of_a_page_does_not_cost_the_look(tmp_path):
    """Its second page is empty once the parts are joined."""
    def part(first):
        def page(c):
            ys = [HEIGHT - 40 - 20 * n for n in range(26)]
            for x in (40, 160, WIDTH - 40):
                c.line(x, ys[0], x, ys[-1])
            for n, y in enumerate(ys):
                c.line(40, y, WIDTH - 40, y)
                if n < 25:
                    write(c, 46, y - 14, f"Plant {first + n}"), write(c, 166, y - 14, sentence(first + n, 3))
        return page

    def text(c):
        write(c, 40, HEIGHT - 60, sentence(5, 8), 10, colour="#ff0000")
    src = draw(tmp_path / "a.pdf", [part(0), part(25), text])
    reader = PdfReader("a.pdf", src.read_bytes(), look=True)
    reader.read()
    assert any(not page.items for page in reader.pages)


def test_a_header_without_a_known_word_keeps_its_looks():
    word = type("Word", (), {"text": "Elsewhere"})()
    look = type("Look", (), {"head_marks": staticmethod(lambda w: frozenset(["strong"]))})
    assert "".join(pdf_heads.with_looks(look, "The garden", [word])) == "The garden"


def test_points_of_a_chart_beside_the_text_are_no_list_signs():
    word = type("Word", (), {"text": "Roses", "x0": 110, "x1": 140, "y": 100, "size": 10})()
    black, point = ((0, 0, 0, 255), 3), (102, 102, 105, 105)
    assert len(pdf_shapes.list_signs([(point, black, False)], [word], {black})) == 1
    others = [((20 + 7 * n, 100 + 5 * n, 23 + 7 * n, 103 + 5 * n), black, False) for n in range(9)]
    assert not pdf_shapes.list_signs([(point, black, False), *others], [word], {black})


def test_sharp_corners_of_a_curve_do_not_widen_its_picture(tmp_path):
    import ctypes
    import types

    import pypdfium2
    import pypdfium2.raw as raw

    def page(c):
        c.setLineWidth(4)
        curve = c.beginPath()
        curve.moveTo(100, 300)
        for n in range(1, 20):
            curve.lineTo(100 + n, 300 + 40 * (n % 2))
        c.drawPath(curve)
    opened = pypdfium2.PdfDocument(draw(tmp_path / "a.pdf", [page]).read_bytes())[0]
    curve = next(o for n in range(raw.FPDFPage_CountObjects(opened)) if raw.FPDFPath_CountSegments(o := raw.FPDFPage_GetObject(opened, n)) > 10)
    parts = [ctypes.c_float() for _ in range(4)]
    raw.FPDFPageObj_GetBounds(curve, *parts)
    wide = tuple(part.value for part in parts)
    near = PdfReader.without_spikes(types.SimpleNamespace(raw=raw), curve, wide, raw.FPDFPath_CountSegments(curve))
    assert wide[3] - wide[1] > 60 > 52 > near[3] - near[1] > 40


def test_labels_among_many_points_are_no_table():
    table = type("Table", (), {"kind": "table", "x0": 0, "x1": 400, "bottom": 0, "top": 400})()
    points = [((5 + 19 * (n % 20), 5 + 19 * (n // 20), 8 + 19 * (n % 20), 8 + 19 * (n // 20)), 14) for n in range(400)]
    assert PdfReader.is_diagram(table, points) and not PdfReader.is_diagram(table, points[:50])
