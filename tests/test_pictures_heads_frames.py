"""Text round pictures, headers and footers of each part, and lines around paragraphs, from the files of word processors."""
import io
import re
import sys
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("reportlab")
pdfium = pytest.importorskip("pypdfium2")
sys.path.insert(0, str(Path(__file__).parent.parent))
from docx import Document  # noqa: E402
from docx.enum.section import WD_SECTION  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.shared import Cm  # noqa: E402
from lxml import etree  # noqa: E402
from PIL import Image  # noqa: E402

import book_extras  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
LONG = " ".join(f"word{n}" for n in range(150))
PLAIN = {"toc": False, "title_page": False}
WAYS = ["docx", "odt", "rtf"]


def beside(p, align="left", wrap="wrapSquare", width=5, colour="red", height=None, offset=None):
    """Put a picture into the paragraph p, with the text around it."""
    data = io.BytesIO()
    Image.new("RGB", (50, 40), colour).save(data, "PNG")
    p.add_run().add_picture(data, width=Cm(width), height=Cm(height or width * 0.8))
    inline = p._p.findall(".//{*}inline")[-1]
    place = f"<wp:align>{align}</wp:align>" if offset is None else f"<wp:posOffset>{offset}</wp:posOffset>"
    sides = ' wrapText="bothSides"' if wrap not in ("wrapNone", "wrapTopAndBottom") else ""
    anchor = parse_xml(
        f'<wp:anchor {WP} distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" '
        f'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column">{place}'
        '</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:{wrap}{sides}/></wp:anchor>')
    extent, rest = inline[0], list(inline)[1:]
    anchor.insert(3, extent)
    anchor.extend(rest)
    inline.getparent().replace(inline, anchor)


def lined(p, *sides):
    borders = "".join(f'<w:{side} w:val="single" w:sz="4" w:space="1" w:color="auto"/>' for side in sides)
    p._p.get_or_add_pPr().append(parse_xml(f"<w:pBdr {W}>{borders}</w:pBdr>"))
    return p


def convert(doc, tmp_path, to, by="docx", **options):
    """The result file of doc, by way of the format by, and the messages."""
    report, src = [], tmp_path / "x.docx"
    doc.save(src)
    if by != "docx":
        first = {**PLAIN, **{name: value for name, value in options.items() if name == "toc"}}  # contents are kept only if it has them
        src = m.convert_file(src, tmp_path / f"y.{by}", options=m.Options(**first))
    out = m.convert_file(src, tmp_path / f"z.{to}", options=m.Options(**{**PLAIN, **options}), report=report)
    return out, report


def lines(page):
    """[(left, top, right, words)] of the lines of a page."""
    text = page.get_textpage()
    found = []
    for n in range(text.count_rects()):
        left, bottom, right, top = text.get_rect(n)
        found.append((round(left), round(page.get_height() - top), round(right), text.get_text_bounded(left, bottom, right, top)))
    return found


def drawn(page):
    """The boxes of the lines and pictures on a page: [("line" or "picture", left, top, right, bottom)]."""
    kinds = {2: "line", 3: "picture"}
    return [(kinds[x.type], *(round(v) for v in x.get_bounds())) for x in page.get_objects(max_depth=1) if x.type in kinds]


# ---------- pictures ----------
@pytest.mark.parametrize("by", WAYS)
@pytest.mark.parametrize("side", ["left", "right"])
def test_text_of_a_pdf_flows_round_a_picture(tmp_path, by, side):
    doc = Document()
    p = doc.add_paragraph()
    beside(p, side)
    p.add_run(LONG)
    pdf = pdfium.PdfDocument(convert(doc, tmp_path, "pdf", by)[0])
    page = pdf[0]
    [box] = [box for kind, *box in drawn(page) if kind == "picture"]
    high = page.get_height() - box[1]  # how far the bottom of the picture is from the top
    near = [line for line in lines(page) if line[1] < high - 2]
    under = [line for line in lines(page)[:-1] if line[1] > high + 14]
    assert len(near) > 4 and len(under) > 2
    if side == "left":
        assert all(line[0] > box[2] for line in near) and all(line[0] <= box[0] + 2 for line in under)
    else:
        assert all(line[2] < box[0] for line in near) and max(line[2] for line in under) > box[0] + 20
    assert re.findall(r"word\d+", page.get_textpage().get_text_range()) == LONG.split()


@pytest.mark.parametrize("by", WAYS)
def test_text_of_a_web_page_flows_round_a_picture(tmp_path, by):
    doc = Document()
    p = doc.add_paragraph("First.")
    p = doc.add_paragraph()
    beside(p, "right")
    p.add_run("Second.")
    page = convert(doc, tmp_path, "html", by)[0].read_text(encoding="utf-8")
    assert re.search(r'First\..*<div class="image" style="float:right;width:141[^"]*">.*Second\.', page, re.S)


@pytest.mark.parametrize("to, wanted", [("odt", 'style:wrap="parallel"'), ("rtf", r"\shpwr2"), ("docx", "<wp:wrapSquare")])
def test_text_of_an_office_file_flows_round_a_picture(tmp_path, to, wanted):
    doc = Document()
    p = doc.add_paragraph()
    beside(p, "left")
    p.add_run(LONG)
    out, _ = convert(doc, tmp_path, to, "odt" if to == "docx" else "docx")
    if to != "rtf":
        with zipfile.ZipFile(out) as z:
            assert wanted in z.read("content.xml" if to == "odt" else "word/document.xml").decode()
    else:
        assert wanted in out.read_text(encoding="latin-1")


@pytest.mark.parametrize("change", [{"width": 14}, {"wrap": "wrapTopAndBottom"}, {"align": "center"}, {"wrap": "wrapNone"}])
def test_other_pictures_have_a_place_of_their_own(tmp_path, change):
    doc = Document()
    p = doc.add_paragraph()
    beside(p, **change)
    p.add_run("Text.")
    page = convert(doc, tmp_path, "html")[0].read_text(encoding="utf-8")
    assert '<div class="image">' in page and "float" not in page.split("</style>")[1]


def test_the_place_of_a_picture_tells_its_side(tmp_path):
    doc = Document()
    for offset in (0, 9 * 360000):
        p = doc.add_paragraph("Text.")
        beside(p, offset=offset)
    page = convert(doc, tmp_path, "html")[0].read_text(encoding="utf-8").split("</style>")[1]
    assert re.findall(r"float:(\w+)", page) == ["left", "right"]


@pytest.mark.parametrize("sides", [("left", "right"), ("left", "left"), ("right", "right", "left")])
def test_several_pictures_beside_the_same_text(tmp_path, sides):
    doc = Document()
    p = doc.add_paragraph()
    for n, side in enumerate(sides):
        beside(p, side, width=3, colour=(200, n * 50, 0))
    p.add_run(LONG)
    page = pdfium.PdfDocument(convert(doc, tmp_path, "pdf")[0])[0]
    boxes = [box for kind, *box in drawn(page) if kind == "picture"]
    assert len(boxes) == len(sides)
    for n, one in enumerate(boxes):
        for two in boxes[n + 1:] + [[left, page.get_height() - top - 6, right, page.get_height() - top - 2]
                                    for left, top, right, _ in lines(page)]:
            assert one[2] <= two[0] or two[2] <= one[0] or one[3] <= two[1] or two[3] <= one[1], (one, two)
    assert re.findall(r"word\d+", page.get_textpage().get_text_range()) == LONG.split()


def test_a_paragraph_without_room_beside_a_picture_stands_under_it(tmp_path):
    """A paragraph with a wide margin is not pressed into a few letters a line beside the picture."""
    doc = Document()
    p = doc.add_paragraph()
    beside(p, "right", width=9)
    p.add_run(LONG)
    p.paragraph_format.left_indent = Cm(8)
    pages = list(pdfium.PdfDocument(convert(doc, tmp_path, "pdf")[0]))  # with a wide font the text needs a second page
    page = pages[0]
    [box] = [box for kind, *box in drawn(page) if kind == "picture"]
    high = page.get_height() - box[1]  # how far the bottom of the picture is from the top
    assert all(line[1] > high - 2 for line in lines(page)[:-1])
    assert [word for page in pages for word in re.findall(r"word\d+", page.get_textpage().get_text_range())] == LONG.split()


@pytest.mark.parametrize("after", ["heading", "table", "nothing", "short", "huge", "tall", "frame", "hyphens", "hebrew"])
def test_what_comes_after_a_picture_beside_the_text(tmp_path, after):
    """No text is lost or stands on the picture, whatever comes after it."""
    doc = Document()
    doc.add_paragraph("Before.")
    p = doc.add_paragraph()
    beside(p, "left", height=16 if after == "tall" else None)
    text = {"heading": "Short.", "table": "Short.", "nothing": "Short.", "short": "Short.", "huge": LONG * 60,
            "hyphens": " ".join(["im\u00adpor\u00adtant\u00adly"] * 120),
            "hebrew": "\u05e9\u05dc\u05d5\u05dd " * 150}.get(after, LONG)
    p.add_run(text)
    if after == "heading":
        doc.add_heading("Title", 1)
    elif after == "table":
        doc.add_table(1, 1).cell(0, 0).text = "In a cell"
    elif after == "short":
        for n in range(20):
            doc.add_paragraph(f"Line {n}.")
    elif after == "frame":
        for _ in range(3):
            lined(doc.add_paragraph("Framed " + LONG[:500]), "top", "left", "bottom", "right")
    out, report = convert(doc, tmp_path, "pdf")
    pdf = pdfium.PdfDocument(out)
    assert not report
    words = "".join(page.get_textpage().get_text_range() for page in pdf)
    if after == "hyphens":
        letters = re.sub(r"[^a-z]", "", words.split("Before.")[1])
        assert letters == "importantly" * 120
        assert not any(re.search("[a-z][^a-z ]+ ?[a-z]", line[3]) for line in lines(pdf[0]))  # only at the ends of lines
    elif after != "hebrew":
        for word in set(text.split()):
            assert word in words.replace("\r\n", " ").replace("\ufffe", "")
    boxes = [box for kind, *box in drawn(pdf[0]) + (drawn(pdf[1]) if len(pdf) > 1 else []) if kind == "picture"]
    assert len(boxes) == 1


@pytest.mark.parametrize("to", ["pdf", "docx", "rtf", "odt", "epub", "html"])
def test_notes_beside_a_picture(tmp_path, to):
    """The footnotes of the text beside a picture stand on the same page as their marks."""
    root = etree.fromstring(
        '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">'
        '<description><title-info><book-title>B</book-title></title-info></description><body><section>'
        '<image l:href="#i"/><p>Alpha<a l:href="#n1" type="note">1</a> ' + LONG + '<a l:href="#n2" type="note">2</a></p>'
        '</section></body><body name="notes"><section id="n1"><p>First note.</p></section><section id="n2"><p>Second note.</p>'
        '</section></body><binary id="i" content-type="image/png">iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4'
        '2mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==</binary></FictionBook>')
    image = next(root.iter("{*}image"))
    image.set(book_extras.SIDE, "left")
    image.set(book_extras.WIDTH, "150")
    out = tmp_path / f"b.{to}"
    m.write_result(tmp_path / "b.fb2", out, m.Options(**PLAIN), [], root)
    if to == "pdf":
        text = [page.get_textpage().get_text_range() for page in pdfium.PdfDocument(out)]
        assert len(text) == 1 and "First note." in text[0] and "Second note." in text[0]
    elif to in ("html", "epub"):
        assert out.stat().st_size
    elif to == "rtf":
        assert out.read_text(encoding="latin-1").count(r"\footnote") == 2


# ---------- headers and footers ----------
def parts(*heads, kind=WD_SECTION.NEW_PAGE, first=None):
    """A document with a part for each header; None: the one of the part before."""
    doc = Document()
    for n, text in enumerate(heads):
        section = doc.add_section(kind) if n else doc.sections[0]
        if text is not None:
            section.header.is_linked_to_previous = False
            section.header.paragraphs[0].text = text
            section.footer.is_linked_to_previous = False
            section.footer.paragraphs[0].text = f"foot {text}" if text else ""
        if first == n:
            section.different_first_page_header_footer = True
            section.first_page_header.paragraphs[0].text = "Opening"
        elif n:
            section.different_first_page_header_footer = False
        for line in range(60):
            doc.add_paragraph(f"Text {n} {line}.")
    return doc


def tops(path):
    """The first line of each page of a PDF file."""
    return [min(lines(page), key=lambda line: line[1])[3].strip() for page in pdfium.PdfDocument(path)]


@pytest.mark.parametrize("by", WAYS)
def test_each_part_keeps_its_headers_in_a_pdf(tmp_path, by):
    out, report = convert(parts("One", "Two", None, "Three", first=1), tmp_path, "pdf", by)
    found = tops(out)
    assert list(dict.fromkeys(found)) == ["One", "Opening", "Two", "Three"] and found.count("Opening") == 1 and not report
    foot = [page.get_textpage().get_text_range() for page in pdfium.PdfDocument(out)]
    assert "foot One" in foot[0] and "foot Three" in foot[-1] and "foot" not in foot[found.index("Opening")]


@pytest.mark.parametrize("by", ["docx", "rtf"])
def test_a_part_that_begins_in_the_middle_of_a_page(tmp_path, by):
    """The page keeps the header of the part at its top; the next page has the new one."""
    out, _ = convert(parts("One", "Two", kind=WD_SECTION.CONTINUOUS), tmp_path, "pdf", by)
    found = tops(out)
    both = [n for n, page in enumerate(pdfium.PdfDocument(out)) if "Text 0 59." in page.get_textpage().get_text_range()
            and "Text 1 0." in page.get_textpage().get_text_range()]
    assert len(both) == 1 and found[both[0]] == "One" and found[both[0] + 1] == "Two"


def test_a_part_without_text_keeps_its_new_page(tmp_path):
    """A part that begins on a new page and has no text, and after it one that goes on on the same page."""
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "One"
    doc.add_paragraph("First.")
    for text, kind in (("Two", WD_SECTION.NEW_PAGE), ("Three", WD_SECTION.CONTINUOUS)):
        section = doc.add_section(kind)
        section.header.is_linked_to_previous = False
        section.header.paragraphs[0].text = text
    doc.add_paragraph("Last.")
    out, _ = convert(doc, tmp_path, "pdf")
    pages = [page.get_textpage().get_text_range() for page in pdfium.PdfDocument(out)]
    assert len(pages) == 2 and "First." in pages[0] and "Last." in pages[1] and tops(out) == ["One", "Three"]


@pytest.mark.parametrize("by", ["odt", "rtf"])
def test_each_part_keeps_its_headers_in_a_word_file(tmp_path, by):
    out, _ = convert(parts("One", "Two", "", first=1), tmp_path, "docx", by)
    sections = Document(out).sections
    assert [s.header.paragraphs[0].text for s in sections] == ["One", "Two", ""]
    assert [s.footer.paragraphs[0].text for s in sections] == ["foot One", "foot Two", ""]
    assert [s.different_first_page_header_footer for s in sections] == [False, True, False]
    assert sections[1].first_page_header.paragraphs[0].text == "Opening"


def test_parts_leave_no_mark_where_there_are_no_headers(tmp_path):
    doc = parts("One", "Two")
    for to in ("epub", "html", "fb2", "txt", "md"):
        data = convert(doc, tmp_path, to)[0]
        texts = [data.read_text(encoding="utf-8", errors="replace")]
        if to == "epub":
            with zipfile.ZipFile(data) as z:
                texts = [z.read(name).decode() for name in z.namelist() if name.endswith("html")]
        assert any("Text 1 0." in text for text in texts) and not any("konvertum:" in text or "foot" in text for text in texts)


def test_too_many_headers(tmp_path, monkeypatch):
    monkeypatch.setattr(book_extras, "MAX_PARTS", 3)
    out, report = convert(parts("One", "Two", "Three", "Four"), tmp_path, "pdf")
    assert list(dict.fromkeys(tops(out))) == ["One", "Two", "Three"] and report == [book_extras.TOO_MANY_HEADS]
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "колонтитул" in fb2_i18n.message(report[0])


# ---------- lines and frames ----------
BOX = ("top", "left", "bottom", "right")


def framed():
    doc = Document()
    lined(doc.add_heading("Title", 1), "bottom")
    doc.add_paragraph("Before.")
    lined(doc.add_paragraph("Box one."), *BOX)
    lined(doc.add_paragraph("Box two."), *BOX)
    doc.add_paragraph("Between.")
    lined(doc.add_paragraph("Bar."), "left")
    cell = doc.add_table(1, 1).cell(0, 0)
    lined(cell.paragraphs[0], "bottom").add_run("In a cell.")
    lined(cell.add_paragraph("Cell box."), *BOX)
    return doc


@pytest.mark.parametrize("by", WAYS)
def test_frames_in_a_web_page(tmp_path, by):
    page = convert(framed(), tmp_path, "html", by)[0].read_text(encoding="utf-8").split("</style>")[1]
    assert re.search(r'<h\d[^>]* style="border-bottom:1px solid[^"]*">Title', page)
    found = re.findall(r'<div style="margin:0.3em 0;([^"]*)">(.*?)</div>', page)
    assert [(re.findall(r"border-(\w+)", style), re.sub("<.*?>", "", text)) for style, text in found] == [
        (list(BOX), "Box one.Box two."), (["left"], "Bar."), (["bottom"], "In a cell."), (list(BOX), "Cell box.")]


@pytest.mark.parametrize("by", WAYS)
def test_frames_in_a_pdf(tmp_path, by):
    page = pdfium.PdfDocument(convert(framed(), tmp_path, "pdf", by)[0])[0]
    boxes = {kind: [] for kind in ("flat", "upright")}
    for kind, left, bottom, right, top in drawn(page):
        if kind == "line":
            boxes["flat" if right - left > top - bottom else "upright"].append((left, bottom, right, top))
    # the title, both ends of the frame that two paragraphs share, the line and the frame in the cell; the table has none
    assert len(boxes["flat"]) == 1 + 2 + 1 + 2
    assert len(boxes["upright"]) == 2 * 2 + 1 + 2


@pytest.mark.parametrize("by", ["odt", "rtf"])
def test_frames_in_a_word_file(tmp_path, by):
    doc = Document(convert(framed(), tmp_path, "docx", by)[0])
    found = {"".join(p.xpath(".//w:t/text()")): [el.tag.split("}")[1] for el in p.find(".//{*}pBdr")]
             for p in doc.element.body.iter("{*}p") if p.find(".//{*}pBdr") is not None}
    assert found == {"Title": ["bottom"], "Box one.": list(BOX), "Box two.": list(BOX), "Bar.": ["left"],
                     "In a cell.": ["bottom"], "Cell box.": list(BOX)}


@pytest.mark.parametrize("to", ["fb2", "txt", "md"])
def test_frames_are_left_out_where_there_are_none(tmp_path, to):
    text = convert(framed(), tmp_path, to)[0].read_text(encoding="utf-8", errors="replace")
    assert "Box one." in text and "border" not in text


def test_a_frame_over_several_pages(tmp_path):
    """Its left and right lines go on; it is closed only at its ends."""
    doc = Document()
    lined(doc.add_paragraph(LONG * 14), *BOX)
    pdf = pdfium.PdfDocument(convert(doc, tmp_path, "pdf")[0])
    flat = [sum(1 for kind, left, bottom, right, top in drawn(page) if kind == "line" and right - left > top - bottom)
            for page in pdf]
    assert len(pdf) > 2 and flat == [1] + [0] * (len(pdf) - 2) + [1]
    assert all(sum(kind == "line" for kind, *_ in drawn(page)) >= 2 for page in pdf)


def test_a_picture_among_words_covers_none_of_them_in_a_pdf(tmp_path):
    doc = Document()
    p = doc.add_paragraph(" ".join(["before"] * 40) + " ")
    data = io.BytesIO()
    Image.new("RGB", (50, 40), "red").save(data, "PNG")
    p.add_run().add_picture(data, width=Cm(3))
    p.add_run(" " + " ".join(["after"] * 40))
    page = pdfium.PdfDocument(convert(doc, tmp_path, "pdf")[0])[0]
    [box] = [box for kind, *box in drawn(page) if kind == "picture"]
    text = page.get_textpage()
    for n in range(text.count_chars()):
        left, bottom, right, top = text.get_charbox(n)
        if right > left and text.get_text_range(n, 1).strip():
            assert right <= box[0] + 1 or left >= box[2] - 1 or bottom >= box[3] - 1 or top <= box[1] + 1


@pytest.mark.parametrize("to", ["docx", "odt", "rtf"])
def test_a_frame_in_a_cell_stays_in_its_room(tmp_path, to):
    """Lines outside the room of the cell are not shown by every program. A second conversion moves nothing further."""
    out = convert(framed(), tmp_path, to, "odt" if to == "docx" else "docx")[0]
    if to == "rtf":
        assert r"\li100\ri100" in out.read_text(encoding="latin-1")
        return
    for turn in range(2):
        if to == "docx":
            places = {p.text: p.paragraph_format for p in Document(out).tables[0].cell(0, 0).paragraphs}
            box, line = places["Cell box."], places["In a cell."]
            assert (box.left_indent.pt, box.right_indent.pt) == (5, 5) and line.left_indent is line.right_indent is None
            src = m.convert_file(out, tmp_path / f"t{turn}.odt", options=m.Options(**PLAIN))
            out = m.convert_file(src, tmp_path / f"u{turn}.docx", options=m.Options(**PLAIN))
        else:
            with zipfile.ZipFile(out) as z:
                text = z.read("content.xml").decode()
            [style] = re.findall(r'<text:p text:style-name="([^"]+)"[^>]*>(?:<[^>]*>)*Cell box\.', text)
            style = re.search(rf'<style:style style:name="{style}".*?</style:style>', text, re.S)[0]
            assert 'fo:margin-left="0cm"' in style and 'fo:margin-right="0cm"' in style and 'fo:padding-left="4pt"' in style
            src = m.convert_file(out, tmp_path / f"t{turn}.docx", options=m.Options(**PLAIN))
            out = m.convert_file(src, tmp_path / f"u{turn}.odt", options=m.Options(**PLAIN))


@pytest.mark.parametrize("by", WAYS)
def test_a_frame_in_a_cell_begins_where_the_other_text_of_the_cell_does_in_a_pdf(tmp_path, by):
    doc = Document()
    cell = doc.add_table(1, 1).cell(0, 0)
    cell.text = "First."
    lined(cell.add_paragraph("Cell box."), *BOX)
    cell.add_paragraph("Last.")
    page = pdfium.PdfDocument(convert(doc, tmp_path, "pdf", by)[0])[0]
    first = next(line for line in lines(page) if line[3].startswith("First"))
    upright = sorted(left for kind, left, bottom, right, top in drawn(page) if kind == "line" and top - bottom > right - left)
    assert len(upright) == 2 and abs(upright[0] - first[0]) <= 2


# ---------- room for pictures, page numbers ----------
@pytest.mark.parametrize("by", WAYS)
@pytest.mark.parametrize("widths, side", [((8, 21), True), ((21, 8), False)])
def test_the_room_beside_a_picture_is_that_of_its_own_part(tmp_path, by, widths, side):
    """The picture is as wide as most of the lines of a narrow page."""
    made = tmp_path / f"room.{by}"
    lengths = [round(width * 567) for width in widths]
    if by == "docx":
        doc = Document()
        for n, width in enumerate(widths):
            section = doc.add_section() if n else doc.sections[0]
            section.page_width, section.left_margin, section.right_margin = Cm(width), Cm(1), Cm(1)
            p = doc.add_paragraph("Text ")
        beside(p, width=5.5)
        doc.save(made)
    elif by == "rtf":
        data = io.BytesIO()
        Image.new("RGB", (50, 40), "red").save(data, "PNG")
        shape = (r"{\shp{\*\shpinst\shpleft0\shptop0\shpright3118\shpbottom2000\shpbxcolumn\shpwr2\shpwrk0{\sp{\sn shapeType}{\sv 75}}"
                 r"{\sp{\sn pib}{\sv {\pict\pngblip\picwgoal3118\pichgoal2000 " + data.getvalue().hex() + "}}}}}")
        parts = [rf"\sectd\pgwsxn{length}\marglsxn567\margrsxn567\pard " for length in lengths]
        made.write_text(r"{\rtf1\ansi" + parts[0] + r"Text\par\sect" + parts[1] + shape + r"Text\par}", encoding="ascii")
    else:
        doc = Document()
        doc.add_paragraph("Text")
        beside(doc.add_paragraph("Text "), width=5.5)
        doc.save(tmp_path / "x.docx")
        source = m.convert_file(tmp_path / "x.docx", tmp_path / "x.odt", options=m.Options(**PLAIN))
        with zipfile.ZipFile(source) as old, zipfile.ZipFile(made, "w") as new:
            for name in old.namelist():
                data = old.read(name).decode() if name in ("content.xml", "styles.xml") else old.read(name)
                if name == "styles.xml":
                    layout = re.search(r"<style:page-layout .*?</style:page-layout>", data, re.S)[0]
                    layouts = [re.sub(r'fo:margin-(left|right)="[^"]*"', r'fo:margin-\1="1cm"', re.sub(
                        r'fo:page-width="[^"]*"', f'fo:page-width="{width}cm"', layout)).replace('"pm1"', f'"pm{n}"')
                        for n, width in enumerate(widths, 1)]
                    data = data.replace(layout, "".join(layouts)).replace("</office:master-styles>", (
                        '<style:master-page style:name="Other" style:page-layout-name="pm2"/></office:master-styles>'))
                elif name == "content.xml":
                    style = re.findall(r'<text:p text:style-name="([^"]*)"', data)[-1]
                    data = data.replace("</office:automatic-styles>", f'<style:style style:name="Last" style:family="paragraph" '
                                        f'style:parent-style-name="{style}" style:master-page-name="Other"/></office:automatic-styles>')
                    at = data.rindex("<text:p ")
                    data = data[:at] + data[at:].replace(f'"{style}"', '"Last"', 1)
                new.writestr(name, data)
    page = m.convert_file(made, tmp_path / "x.html", options=m.Options(**PLAIN)).read_text(encoding="utf-8")
    assert ("float:" in page.split("</style>")[1]) == side and "<img" in page


def numbered(*sections, field="PAGE", contents=False):
    """A document with a footer "p 1" and a part for each (number format, number of the first page, how it begins, lines)."""
    doc = Document()
    if contents:  # a table of contents of its own, so that the result gets one
        doc.add_paragraph()._p.append(parse_xml(
            f'<w:fldSimple {W} w:instr=\' TOC \\o "1-3" \'><w:r><w:t>Chapter 0</w:t></w:r></w:fldSimple>'))
    for n, (form, start, kind, count) in enumerate(sections):
        section = doc.add_section(kind) if n else doc.sections[0]
        for old in section._sectPr.findall("{*}pgNumType"):
            section._sectPr.remove(old)
        if form or start is not None:
            said = f' w:fmt="{form}"' * bool(form) + f' w:start="{start}"' * (start is not None)
            section._sectPr.find("{*}cols").addprevious(parse_xml(f"<w:pgNumType {W}{said}/>"))
        if n == 0:
            p = section.footer.paragraphs[0]
            p.add_run("p ")
            p._p.append(parse_xml(f'<w:fldSimple {W} w:instr=" {field} "><w:r><w:t>1</w:t></w:r></w:fldSimple>'))
        doc.add_heading(f"Chapter {n}", 1)
        for line in range(count):
            doc.add_paragraph(f"Text {n} {line}.")
    return doc


def page_numbers(path):
    """What the footer of each page says after "p ", or "" for an empty page."""
    pages = [page.get_textpage().get_text_range() for page in pdfium.PdfDocument(path)]
    return [(re.findall(r"(?m)^p (.*?)\s*$", text) or [""])[0] for text in pages]


PREFACE = ("lowerRoman", None, None, 50), (None, 1, WD_SECTION.NEW_PAGE, 50)


@pytest.mark.parametrize("by", WAYS)
def test_each_part_numbers_its_pages(tmp_path, by):
    out, report = convert(numbered(*PREFACE, ("upperLetter", 27, WD_SECTION.NEW_PAGE, 2)), tmp_path, "pdf", by)
    assert page_numbers(out) == ["i", "ii", "1", "2", "AA"] and not report


def test_page_numbers_of_an_old_word_file(tmp_path, monkeypatch):
    import doc_to_fb2
    source = Path(__file__).parent / "word97.doc"
    read = doc_to_fb2.Document.sections
    more = {0x300E: b"\2", 0x3011: b"\1", 0x501C: b"\7\0"}
    monkeypatch.setattr(doc_to_fb2.Document, "sections", lambda self: [(end, {**props, **more}) for end, props in read(self)])
    seen = []
    section = book_extras.Heads.section
    monkeypatch.setattr(book_extras.Heads, "section", lambda self, *a: seen.append(a[2]) or section(self, *a))
    m.convert_file(source, tmp_path / "x.pdf", options=m.Options(document_page=False))
    assert seen and set(seen) == {book_extras.Pages("lowerRoman", 7, "")}


def test_the_contents_of_a_pdf_have_the_numbers_of_the_pages(tmp_path):
    out, _ = convert(numbered(*PREFACE, (None, None, WD_SECTION.NEW_PAGE, 2), contents=True), tmp_path, "pdf", toc=True)
    first = pdfium.PdfDocument(out)[0].get_textpage().get_text_range()
    assert re.search(r"Chapter 0[ .]*i\b", first) and re.search(r"Chapter 1[ .]*1\b", first)


def test_a_part_that_begins_on_an_odd_page(tmp_path):
    odd = ("lowerRoman", None, None, 2), (None, 1, WD_SECTION.ODD_PAGE, 2), (None, None, WD_SECTION.ODD_PAGE, 2), \
        (None, None, WD_SECTION.EVEN_PAGE, 2)
    assert page_numbers(convert(numbered(*odd), tmp_path, "pdf")[0]) == ["i", "", "1", "", "3", "4"]
    assert page_numbers(convert(numbered(*odd), tmp_path, "pdf", "rtf")[0]) == ["i", "", "1", "", "3", "4"]


@pytest.mark.parametrize("by", WAYS)
def test_numbers_that_begin_again_several_times(tmp_path, by):
    """Also where a part has one page, and in the table of contents."""
    page = WD_SECTION.NEW_PAGE
    out, _ = convert(numbered(("lowerRoman", None, None, 50), (None, 1, page, 2), (None, 1, page, 50), (None, 1, page, 2),
                              ("upperRoman", 1, page, 2), contents=True), tmp_path, "pdf", by, toc=True, document_page=False)
    found = page_numbers(out)
    assert found[-5:] == ["1", "1", "2", "1", "I"] and found[:-5] == ["i", "ii"]
    first = pdfium.PdfDocument(out)[0].get_textpage().get_text_range()
    assert re.findall(r"Chapter \d[ .]*?(\w+)\s", first.split("Text")[0])[:5] == ["i", "1", "1", "1", "I"]


@pytest.mark.parametrize("lines, start, expected", [
    (2, 1, ["i", "", "1"]), (50, 1, ["i", "ii", "iii", "", "1"]), (2, None, ["i", "", "3"]), (50, None, ["i", "ii", "iii", "", "5"])])
@pytest.mark.parametrize("first", [None, 1])
def test_an_odd_page_after_a_picture_at_the_start(tmp_path, lines, start, expected, first):
    """It is a part of the first page, not a cover on a page of its own."""
    doc = numbered(("lowerRoman", first, None, lines), (None, start, WD_SECTION.ODD_PAGE, 2))
    data = io.BytesIO()
    Image.new("RGB", (50, 40), "red").save(data, "PNG")
    doc.paragraphs[0].insert_paragraph_before().add_run().add_picture(data)
    assert page_numbers(convert(doc, tmp_path, "pdf", title_page=True)[0]) == expected


def test_numbers_that_begin_again_in_the_middle_of_a_page(tmp_path):
    out, _ = convert(numbered((None, 5, None, 20), (None, 1, WD_SECTION.CONTINUOUS, 60)), tmp_path, "pdf", document_page=False)
    assert page_numbers(out) == ["5", "2", "3"]


@pytest.mark.parametrize("by", WAYS)
def test_a_field_has_a_number_format_of_its_own(tmp_path, by):
    assert page_numbers(convert(numbered((None, 4, None, 2), field=r"PAGE \* ROMAN"), tmp_path, "pdf", by)[0]) == ["IV"]


def test_parts_without_page_numbers_are_not_divided(tmp_path):
    """Nobody sees in such a document that the numbers begin again."""
    for start, shown in ((WD_SECTION.CONTINUOUS, ["1"]), (WD_SECTION.NEW_PAGE, ["2", "2"])):
        out, _ = convert(numbered((None, None, None, 2), (None, 1, start, 2), field="NUMPAGES"), tmp_path, "pdf")
        assert page_numbers(out) == shown


def test_an_odd_page_without_page_numbers(tmp_path):
    odd = (None, None, None, 2), (None, 1, WD_SECTION.ODD_PAGE, 2)
    assert page_numbers(convert(numbered(*odd, field="NUMPAGES"), tmp_path, "pdf")[0]) == ["3", "", "3"]
    plain = numbered(*odd)
    plain.sections[0].footer.paragraphs[0].clear()  # no headers or footers at all
    for by in ("docx", "rtf"):
        out = convert(plain, tmp_path, "pdf", by)[0]
        pages = [page.get_textpage().get_text_range() for page in pdfium.PdfDocument(out)]
        assert len(pages) == 3 and not pages[1].strip() and "Chapter 1" in pages[2]


def test_page_numbers_in_a_word_file(tmp_path):
    source = m.convert_file(convert(numbered(*PREFACE), tmp_path, "odt")[0], tmp_path / "x2.docx", options=m.Options(**PLAIN))
    found = [section._sectPr.find("{*}pgNumType") for section in Document(source).sections]
    assert [sorted(el.attrib.values()) for el in found] == [["lowerRoman"], ["1"]]


@pytest.mark.parametrize("instruction, piece", [
    (" PAGE ", ("page",)), (r"PAGE  \* MERGEFORMAT", ("page",)), (r"page \* roman \* MERGEFORMAT", ("page", "lowerRoman")),
    (r"PAGE \* Roman", ("page", "upperRoman")), (r"PAGE \* ALPHABETIC", ("page", "upperLetter")),
    (r"NUMPAGES \* Arabic", ("pages", "decimal")), (r"PAGE \* ArabicDash", ("page", "numberInDash")), ("PAGEREF x", None)])
def test_page_fields(instruction, piece):
    assert book_extras.page_field(instruction) == piece
    assert piece is None or book_extras.page_field(book_extras.field_of(piece)) == piece


@pytest.mark.parametrize("number, form, text", [
    (1994, "upperRoman", "MCMXCIV"), (0, "lowerRoman", "0"), (26, "lowerLetter", "z"), (28, "lowerLetter", "bb"),
    (99999, "upperLetter", "99999"), (3, "numberInDash", "- 3 -"), (12, "", "12")])
def test_how_page_numbers_are_written(number, form, text):
    assert book_extras.page_number(number, form) == text


@pytest.mark.parametrize("by", WAYS)
@pytest.mark.parametrize("align", ["both", "distribute", "start"])
def test_justified_headers_in_a_pdf(tmp_path, by, align):
    doc = parts("One")
    for holder in (doc.sections[0].header, doc.sections[0].footer):
        holder.paragraphs[0]._p.get_or_add_pPr().append(parse_xml(f'<w:jc {W} w:val="{align}"/>'))
    out, report = convert(doc, tmp_path, "pdf", by)
    text = pdfium.PdfDocument(out)[0].get_textpage().get_text_range()
    assert tops(out)[0] == "One" and "foot One" in text and not report
