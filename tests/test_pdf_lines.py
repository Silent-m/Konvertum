"""Lines, frames, coloured grounds and text columns of PDF pages stay in Word, ODT and RTF files."""
import zipfile
from types import SimpleNamespace

import pytest

pytest.importorskip("pypdfium2")
pytest.importorskip("reportlab")

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Pt  # noqa: E402

import docx_extras  # noqa: E402
import pdf_look  # noqa: E402
from pdf_to_fb2 import PdfReader  # noqa: E402
from test_pdf_look import HEIGHT, WIDTH, colour, column, convert, draw, sentence, write  # noqa: E402

RED, GREEN = "#c00000", "#008000"


def text_of(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def edges(el):
    """{side: (kind, colour)} of the lines round a paragraph or a cell."""
    found = el.find(f".//{qn('w:pBdr')}") if el.tag == qn("w:p") else el.tcPr.find(qn("w:tcBorders"))
    return {side.tag.split("}")[1]: (side.get(qn("w:val")), side.get(qn("w:color"))) for side in found if side.get(qn("w:val")) != "nil"} if found is not None else {}


def paragraphs(doc):
    return list(doc.element.body.iter(qn("w:p")))


def ground(el):
    shade = el.find(f".//{qn('w:shd')}")
    return shade.get(qn("w:fill")) if shade is not None else None


def level(c, x0, y, x1, paint, size=1):
    c.setStrokeColor(paint)
    c.setLineWidth(size)
    c.line(x0, y, x1, y)


def single(c):
    write(c, 40, 540, "Report of the year", 18, "Helvetica-Bold")
    column(c, 40, 500, 440, 1)
    level(c, 40, 430, 380, RED, 2)
    column(c, 40, 410, 350, 2)
    level(c, 40, 340, 200, GREEN)
    column(c, 40, 320, 260, 3)


def test_lines_between_paragraphs(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [single]), tmp_path / "a.docx")
    lines = [edges(p)["bottom"] for p in paragraphs(doc) if "bottom" in edges(p)]
    assert lines == [("single", RED[1:].upper()), ("single", GREEN[1:].upper())]
    title = next(p for p in paragraphs(doc) if text_of(p) == "Report of the year")
    assert not edges(title) and (title.pPr.pStyle.get(qn("w:val")) != "Title" or title.pPr.find(qn("w:pBdr")) is not None)


def framed(c):
    write(c, 40, 560, sentence(1))
    c.setStrokeColor("#808080")
    c.setLineWidth(1)
    c.rect(150, 400, 230, 130)
    c.setFillColor("#000000")
    c.rect(200, 508, 130, 14, fill=1, stroke=0)
    write(c, 225, 511, "About the garden", 10, "Helvetica-Bold", "#ffffff")
    write(c, 160, 480, "Owner:")
    c.setFillColor("#40b0a0")
    c.rect(210, 477, 34, 12, fill=1, stroke=0)
    write(c, 211, 480, "Nobody")
    write(c, 160, 455, "Size of the garden: small")
    write(c, 160, 420, "Opened in spring")
    column(c, 40, 370, 300, 2)


def test_a_frame_round_several_paragraphs(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [framed]), tmp_path / "a.docx")
    cells = [cell for cell in doc.element.body.iter(qn("w:tc")) if "Opened in spring" in text_of(cell)]
    assert len(cells) == 1 and len(edges(cells[0])) == 4 and {line[1] for line in edges(cells[0]).values()} == {"808080"}
    assert all(words in text_of(cells[0]) for words in ("About the garden", "Owner:", "small")) and sentence(1) not in text_of(cells[0])
    title = next(p for p in cells[0].iter(qn("w:p")) if text_of(p) == "About the garden")
    assert ground(title) == "000000" and title.find(f".//{qn('w:color')}").get(qn("w:val")) == "FFFFFF"
    word = next(r for r in cells[0].iter(qn("w:r")) if text_of(r).strip() == "Nobody")
    assert ground(word) == "40B0A0"


def strips(c):
    """A frame whose sides are slender black areas, as Word prints them, with an underlined title in it."""
    write(c, 40, 560, sentence(1))
    c.setFillColor("#000000")
    for box in (40, 480, 340, 2), (40, 400, 340, 2), (40, 402, 2, 40), (40, 442, 2, 38), (378, 402, 2, 40), (378, 442, 2, 38):
        c.rect(*box, fill=1, stroke=0)
    write(c, 140, 440, "Exercise book", 24, "Helvetica-Bold")
    c.rect(140, 436, c.stringWidth("Exercise book", "Helvetica-Bold", 24), 2.8, fill=1, stroke=0)
    column(c, 40, 380, 300, 2)


def test_a_frame_of_slender_areas_and_an_underlined_title(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [strips]), tmp_path / "a.docx")
    title = next(p for p in paragraphs(doc) if text_of(p) == "Exercise book")
    assert set(edges(title)) == {"top", "left", "bottom", "right"}
    assert title.find(f".//{qn('w:u')}").get(qn("w:val")) == "single"


def margin(c):
    c.setStrokeColor(RED)
    c.setLineWidth(0.75)
    c.line(70, 0, 70.6, HEIGHT)
    column(c, 40, 520, 300, c.getPageNumber())


def coloured(c):
    c.setFillColor("#e0f0ff")
    c.rect(0, 0, WIDTH, HEIGHT, fill=1, stroke=0)
    column(c, 40, 520, 300, c.getPageNumber())


@pytest.mark.parametrize("page", [margin, coloured])
def test_what_covers_the_page_stands_behind_the_text(page, tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [page] * 2), tmp_path / "a.docx")
    frame = doc.sections[0].header._element.find(f".//{qn('wp:anchor')}")
    assert frame is not None and frame.get("behindDoc") == "1"
    size = frame.find(qn("wp:extent"))
    assert abs(int(size.get("cy")) - Pt(HEIGHT)) < Pt(2)
    assert int(size.get("cx")) < Pt(2) if page is margin else abs(int(size.get("cx")) - Pt(WIDTH)) < Pt(2)


def hours(c):
    write(c, 40, 540, sentence(1, 12))
    for n, day in enumerate(("Monday", "Tuesday", "Wednesday", "Thursday")):
        write(c, 40, 500 - 12 * n, day, 8)
        write(c, 100, 500 - 12 * n, ":", 8)
        write(c, 110, 500 - 12 * n, f"0{n + 6}h30-13h15", 8)
    column(c, 40, 420, 300, 2)


def test_what_stands_under_each_other_has_tabs(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [hours]), tmp_path / "a.docx")
    days = [p for p in paragraphs(doc) if "h30" in text_of(p)]
    assert len(days) == 4 and all(len(list(p.iter(qn("w:tab")))) >= 2 and p.pPr.find(qn("w:tabs")) is not None for p in days)
    assert len({tuple(tab.get(qn("w:pos")) for tab in p.pPr.find(qn("w:tabs"))) for p in days}) == 1
    for par in days:  # a tab in the usual size would make the line higher
        assert {size.get(qn("w:val")) for run in par.iter(qn("w:r")) for size in run.iter(qn("w:sz"))} <= {"16"}


def columns(c):
    """A bar over two text columns, the left one shorter, and the same once more."""
    for top in 540, 290:
        c.setFillColor("#404040")
        c.rect(30, top - 6, 360, 20, fill=1, stroke=0)
        write(c, 40, top, "Services 290" if top < 300 else sentence(700 + c.getPageNumber(), 3), 12, "Helvetica-Bold", "#ffffff")
        for n in range(6):
            write(c, 30, top - 30 - 13 * n, sentence(top + n, 5), 9)
        for n in range(12):
            write(c, 220, top - 30 - 13 * n, sentence(top + 50 + n, 5), 9)
    write(c, 30, 20, f"Page {c.getPageNumber()}", 8)


@pytest.fixture(scope="module")
def two(tmp_path_factory):
    return draw(tmp_path_factory.mktemp("two") / "a.pdf", [columns] * 4)


def test_the_right_column_begins_where_the_page_has_it(two, tmp_path):
    doc = convert(two, tmp_path / "a.docx")
    counts = [part.find(qn("w:cols")).get(qn("w:num"), "1") for part in doc.element.body.iter(qn("w:sectPr"))]
    assert counts.count("2") >= 8
    body = paragraphs(doc)
    breaks = [n for n, p in enumerate(body) if any(b.get(qn("w:type")) == "column" for b in p.iter(qn("w:br")))]
    assert len(breaks) == 8
    words = text_of(doc.element.body)
    assert words.index(sentence(590, 5)) < words.index("Services 290") and sentence(590, 5) == next(text_of(p) for p in body[breaks[0]:] if text_of(p))
    linked = [part for part in doc.element.body.iter(qn("w:sectPr")) if part.find(qn("w:type")) is not None and
              part.find(qn("w:type")).get(qn("w:val")) == "continuous"]
    assert linked and all(part.find(qn("w:footerReference")) is None for part in linked)  # they go on with that of the part before


def test_columns_in_odt_and_rtf(two, tmp_path):
    with zipfile.ZipFile(convert(two, tmp_path / "a.odt")) as odt:
        content = odt.read("content.xml").decode()
    assert content.count("<text:section ") >= 8 and content.count('fo:break-before="column"') >= 1
    assert "style:master-page-name" not in content[content.index(sentence(540, 5)):content.index("Services 290")]
    rtf = convert(two, tmp_path / "a.rtf").read_text("latin-1")
    assert rtf.count(r"\cols2") >= 8 and rtf.count(r"\column ") == 8


def scaled(c):
    write(c, 40, 540, sentence(1))
    c.saveState()
    c.scale(0.1, 0.1)
    c.setStrokeColor(RED)
    c.setLineWidth(10)
    c.line(400, 5000, 3800, 5000)
    c.restoreState()
    column(c, 40, 480, 300, 2)


def test_a_line_in_a_drawing_that_is_made_smaller(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [scaled]), tmp_path / "a.docx")
    line = next(p for p in paragraphs(doc) if "bottom" in edges(p))
    assert line.find(f".//{qn('w:bottom')}").get(qn("w:sz")) == "8"  # one point, not ten


def wide(c):
    write(c, 40, 540, sentence(1))
    for x, text in (40, "Code"), (120, "Number"), (200, "Place"):
        write(c, x, 500, text)
    level(c, 40, 493, 390, "#808080")
    for n in range(3):
        for x, text in (40, f"17{n}"), (120, f"90{n}"), (200, "Near the river"):
            write(c, x, 480 - 14 * n, text)
    column(c, 40, 400, 300, 2, 12)


def test_a_table_is_as_wide_as_its_lines(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [wide]), tmp_path / "a.docx")
    assert sum(int(col.get(qn("w:w"))) for col in doc.tables[0]._tbl.tblGrid) > 20 * 340


def box_right(c):
    write(c, 40, 540, sentence(1))
    c.setStrokeColor("#f0b000")
    c.setLineWidth(1.5)
    c.rect(120, 440, 260, 70)
    for n, text in enumerate(("Only for small letters", "up to twenty grams and for every", "country of the world")):
        c.setFont("Helvetica", 10)
        write(c, 370 - c.stringWidth(text, "Helvetica", 10), 490 - 14 * n, text)
    column(c, 40, 400, 300, 2)


def test_text_at_the_right_edge_of_a_frame(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [box_right]), tmp_path / "a.docx")
    found = [p for p in paragraphs(doc) if any(words in text_of(p) for words in ("Only for small", "country of"))]
    assert found and all(p.pPr.find(qn("w:jc")).get(qn("w:val")) == "right" for p in found)


def test_a_tab_is_as_small_as_the_words_beside_it():
    doc = Document()
    par = doc.add_paragraph("")
    par.add_run("a").font.size = Pt(8)
    par.add_run("\t")
    par.add_run("b").font.size = Pt(9)
    other = doc.add_paragraph("")
    other.add_run(" ")
    other.add_run("c")
    docx_extras.even_spaces(doc)
    assert [run.font.size for run in par.runs] == [Pt(8), Pt(9), Pt(9)] and [run.font.size for run in other.runs] == [None, None]
    assert colour(par.runs[1]) is None


def test_a_joined_table_leaves_no_empty_frames_behind(tmp_path):
    """The lines of its second part were drawn once more, as empty boxes on pages of their own."""
    def part(first, rows, more):
        def page(c):
            ys = [HEIGHT - 40 - 20 * n for n in range(rows + 1)]
            for n in range(rows):
                for x0, x1 in ((40, 160), (160, WIDTH - 40)):
                    c.rect(x0, ys[n + 1], x1 - x0, 20)
                write(c, 46, ys[n + 1] + 6, f"Plant {first + n}"), write(c, 166, ys[n + 1] + 6, sentence(first + n, 3))
            if more:
                write(c, 40, ys[-1] - 40, sentence(7, 8))
        return page
    doc = convert(draw(tmp_path / "a.pdf", [part(0, 25, False), part(25, 6, True)]), tmp_path / "a.docx")
    assert len(doc.tables) == 1 and len(doc.tables[0].rows) == 31 and not doc.inline_shapes


def test_a_line_at_the_top_begins_the_page_only_once(tmp_path):
    def page(n):
        def fill(c):
            c.line(40, HEIGHT - 50, WIDTH - 40, HEIGHT - 50)
            for k in range(8):
                write(c, 40, HEIGHT - 75 - 15 * k, sentence(10 * n + k, 8))
        return fill
    doc = convert(draw(tmp_path / "a.pdf", [page(0), page(1)]), tmp_path / "a.docx")
    assert doc.element.body.xml.count('w:type="page"') + doc.element.body.xml.count("<w:pageBreakBefore/>") + len(doc.sections) - 1 == 1


def box_words(rows):
    return [SimpleNamespace(text=text, x0=x, x1=x + 5 * len(text), y=y, size=10) for y, row in rows for x, text in row]


def test_a_note_between_two_lines_is_no_table():
    text = [(62 + 47 * n, "letters") for n in range(8)]
    last = [(62, "and"), (90, "more")]
    assert PdfReader.is_hint(box_words([(80, [(62, "Note")]), (68, text), (56, last)]), (60, 50, 430, 92))
    assert not PdfReader.is_hint(box_words([(80, [(62, "Name"), (300, "Price")]), (68, text), (56, last)]), (60, 50, 430, 92))
    assert not PdfReader.is_hint(box_words([(80, [(62, "Name")]), (68, [(62, "Rose"), (380, "12,00")])]), (60, 50, 430, 92))


def test_a_listing_on_a_ground_of_lines_and_side_strips_is_text():
    box = 50, 100, 450, 160
    parts = [(50, 154, 450, 160), (50, 100, 450, 106)] + [(56, y, 444, y + 12) for y in range(106, 154, 12)] + [
        (x, y, x + 6, y + 12) for x in (50, 444) for y in range(106, 154, 12)]
    words = box_words([(140, [(58, "open"), (82, "the"), (100, "garden")]), (128, [(58, "close"), (90, "the"), (110, "gate")])])
    assert PdfReader.is_listing(box, parts, words)
    assert not PdfReader.is_listing(box, parts, words + box_words([(140, [(300, "remark")])]))  # stays a picture, with its columns


def test_a_typewriter_is_not_the_font_of_a_text_in_fonts_without_names():
    from collections import Counter
    look = pdf_look.Look.__new__(pdf_look.Look)
    words = [SimpleNamespace(text="letters" * 9, size=10, face=""), SimpleNamespace(text="code", size=10, face="Mono 0.53")]
    look.names, look.kinds, look.reader = {}, {}, SimpleNamespace(pages=[SimpleNamespace(items=[SimpleNamespace(kind="line", words=words)])])
    for name in ("find_lines", "free_strips", "measure", "find_places", "find_rest"):
        setattr(look, name, lambda *args: None)
    look.begin([])
    assert look.font != "Courier New" and Counter(map(look.family, words))["Courier New"] == 1


def test_each_line_of_a_listing_on_a_ground_stands_for_itself(tmp_path):
    from reportlab.pdfgen.canvas import Canvas
    name = tmp_path / "listing.pdf"
    page = Canvas(str(name), pagesize=(595, 842))
    page.setFont("Times-Roman", 11)
    for n in range(12):
        page.drawString(70, 760 - 13 * n, "The words of a usual paragraph fill the whole line from one edge to the other edge.")
    page.setFont("Courier", 9)
    lines = ["I: creating the first file", "I: substituting names in it", "I: creating the second file", "I: wrap and sort"]
    for n, text in enumerate(lines):
        page.setFillGray(0.95)
        page.rect(70, 557 - 11 * n, 455, 11, stroke=0, fill=1)
        page.setFillGray(0)
        page.drawString(70, 560 - 11 * n, text)
    page.save()
    reader = PdfReader(str(name), name.read_bytes(), None, "", True)
    root = reader.read()[0]
    found = ["".join(p.itertext()).strip() for p in root.iter() if str(p.tag).endswith("}p") or p.tag == "p"]
    assert all(line in found for line in lines), found


def manual(name, pages=24):
    """A manual whose pages name the chapter at the left and the section at the right, over a line, in italics."""
    from reportlab.pdfgen.canvas import Canvas
    page = Canvas(str(name), pagesize=(595, 842))
    words = "amber birch cedar delta ember flint grove hazel inlet jetty knoll larch maple north olive pearl quartz ridge stone tulip".split()
    for n in range(pages):
        page.setFont("Times-Italic", 10)
        page.drawString(85, 798, f"CHAPTER {n // 6 + 1}. {words[n // 6].upper()} WORK")
        page.drawRightString(530, 798, f"{n // 6 + 1}.{n % 6 // 2 + 1}. {words[n // 2 % 20].upper()} AND {words[(7 * (n // 2) + 3) % 20].upper()}")
        page.setLineWidth(0.4)
        page.line(85, 793, 530, 793)
        page.setFont("Times-Roman", 10)
        for k in range(50):
            page.drawString(85, 760 - 13 * k, " ".join(words[(n * 3 + k * 5 + m * (n + 1)) % 20] for m in range(14)) + ".")
        page.drawCentredString(307, 36, str(n + 1))
        page.showPage()
    page.save()


def test_headers_that_name_the_chapter_and_the_section_are_headers(tmp_path):
    name = tmp_path / "manual.pdf"
    manual(name)
    made = convert(name, tmp_path / "manual.docx")
    assert not any("CHAPTER" in p.text for p in made.paragraphs)
    heads = [p for s in made.sections for p in s.header.paragraphs if p.text]
    assert {p.text.split("\t")[0] for p in heads} >= {f"CHAPTER {n}. {w} WORK" for n, w in enumerate(("AMBER", "BIRCH", "CEDAR", "DELTA"), 1)}
    assert any("2.3." in p.text.split("\t")[-1] for p in heads)  # with the section, each in its own place
    assert all(run.italic for p in heads for run in p.runs if run.text.strip())
    stops = [stop.position for p in heads for stop in p.paragraph_format.tab_stops if stop.alignment == 2]
    assert stops and max(stops) <= max(s.page_width - s.left_margin - s.right_margin for s in made.sections)


def test_a_footer_beside_a_large_page_number_keeps_its_size(tmp_path):
    def page(c):
        column(c, 40, 540, 120, c.getPageNumber())
        write(c, 40, 40, "The garden in spring:", 8)
        write(c, 40, 29, "a guide for visitors", 8, "Helvetica-Bold")
        write(c, 360, 30, str(c.getPageNumber()), 14)
    doc = convert(draw(tmp_path / "a.pdf", [page] * 5), tmp_path / "a.docx")
    runs = [run for part in doc.sections for par in part.footer.paragraphs for run in par.runs if "visitors" in run.text]
    assert runs and all(run.font.size == Pt(8) and run.font.bold and not run.font.subscript for run in runs)
