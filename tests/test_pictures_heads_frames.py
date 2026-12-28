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
        src = m.convert_file(src, tmp_path / f"y.{by}", options=m.Options(**PLAIN))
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
    page = pdfium.PdfDocument(convert(doc, tmp_path, "pdf")[0])[0]
    [box] = [box for kind, *box in drawn(page) if kind == "picture"]
    high = page.get_height() - box[1]  # how far the bottom of the picture is from the top
    assert all(line[1] > high - 2 for line in lines(page)[:-1])
    assert re.findall(r"word\d+", page.get_textpage().get_text_range()) == LONG.split()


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
    # the title, both ends of the frame that two paragraphs share, the line and the frame in the cell, and the table's own
    assert len(boxes["flat"]) == 1 + 2 + 1 + 2 + 2
    assert len(boxes["upright"]) == 2 * 2 + 1 + 2 + 2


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
