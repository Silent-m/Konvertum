"""The look of headers and footers, columns, lines, borders round the page, WordArt, endnotes of each part, marks of notes
typed by hand, and pictures behind the pages of an EPUB book are kept."""
import io
import re
import struct
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from PIL import Image

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import book_extras as extras
import drawing
import fb2_to_docx as m

OLD = HERE / "word97-notes.doc"  # endnotes at the end of each part, starred footnotes, text boxes in the header and footer
LOOK = m.Options(document_page=True, text_look=True)
WAYS = ["odt", "rtf"]
W = nsdecls("w")
SHAPE = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
         'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
         'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
         'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
         'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"')


def through(src, way, options=LOOK):
    """The Word document made of src, by way of a file of another kind if one is given."""
    if way:
        src = m.convert_file(src, src.with_name("way." + way), options=options)
    return Document(str(m.convert_file(src, src.with_name("result.docx"), options=options)))


def pdf_of(src):
    pdfium = pytest.importorskip("pypdfium2")
    return pdfium.PdfDocument(str(m.convert_file(src, src.with_name("result.pdf"), options=LOOK)))


def words(page, box=None):
    text = page.get_textpage()
    return text.get_text_bounded(*box) if box else text.get_text_range()


def place(page, word):
    """(left, bottom) of the word on the page, in points."""
    text = page.get_textpage()
    found = text.search(word).get_next()
    assert found, word
    return text.get_charbox(found[0])[0], text.get_charbox(found[0])[1]


def ink(page, color, near=60):
    """The box in points, from the top, of what has the color on the page; None if nothing has."""
    image = page.render(scale=2).to_pil().convert("RGB")
    mask = Image.new("1", image.size)
    mask.putdata([max(abs(a - b) for a, b in zip(dot, color)) < near for dot in zip(*[iter(image.tobytes())] * 3)])
    box = mask.getbbox()
    return box and tuple(side / 2 for side in box)


def picture(color="navy", width=60, height=30):
    data = io.BytesIO()
    Image.new("RGB", (width, height), color).save(data, "PNG")
    data.seek(0)
    return data


# ---------- headers and footers ----------
@pytest.fixture
def headed(tmp_path):
    doc = Document()
    header = doc.sections[0].header
    par = header.paragraphs[0]
    par.add_run("Usual, ")
    run = par.add_run("bold red")
    run.bold, run.font.color.rgb, run.font.size = True, RGBColor(0xC0, 0, 0), Pt(16)
    par.add_run(" and ")
    par.add_run("slanted").italic = True
    table = header.add_table(1, 3, Cm(15))
    table.style = "Table Grid"
    left, middle, right = table.rows[0].cells
    left.text, right.text = "Left words", "Right words"
    middle.paragraphs[0].add_run().add_picture(picture(), width=Pt(60))
    doc.add_paragraph("The text.")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


@pytest.mark.parametrize("way", WAYS)
def test_the_letters_of_a_header_keep_their_look(headed, way):
    runs = [run for par in through(headed, way).sections[0].header.paragraphs for run in par.runs]
    bold, = [run for run in runs if "bold red" in run.text]
    assert bold.bold and str(bold.font.color.rgb) == "C00000" and bold.font.size == Pt(16)
    assert [run.text for run in runs if run.italic] == ["slanted"]
    assert not next(run for run in runs if "Usual" in run.text).bold


@pytest.mark.parametrize("way", WAYS)
def test_a_table_in_a_header_with_a_picture_in_its_middle_cell(headed, way):
    table, = through(headed, way).sections[0].header.tables
    cells = table.rows[0].cells
    assert [cell.text.strip() for cell in cells] == ["Left words", "", "Right words"]
    assert [len(cell._tc.findall(".//" + qn("w:drawing"))) for cell in cells] == [0, 1, 0]


def test_a_table_in_the_header_of_a_pdf_file(headed):
    page = pdf_of(headed)[0]
    blue = ink(page, (0, 0, 128))
    left, right = place(page, "Left words"), place(page, "Right words")
    assert left[0] < blue[0] and blue[2] < right[0] and abs(left[1] - right[1]) < 2
    assert ink(page, (0xC0, 0, 0))


def test_text_boxes_in_the_header_of_an_old_word_file(tmp_path):
    text = extracted(m.convert_file(OLD, tmp_path / "a.docx", options=LOOK), "header", "footer")
    assert "Header words" in text and "Words in a box of the header" in text and "Words in a box of the footer" in text


def extracted(path, *parts):
    with zipfile.ZipFile(path) as file:
        return "\n".join("".join(etree.fromstring(file.read(name)).itertext()) for name in file.namelist()
                         if name.startswith(tuple("word/" + part for part in parts)) and name.endswith(".xml"))


# ---------- columns and spaced letters ----------
@pytest.fixture
def columns(tmp_path):
    doc = Document()
    doc.add_paragraph("Over the whole width. " + "Words and more words. " * 12)
    part = doc.add_section(WD_SECTION.CONTINUOUS)
    for number in range(6):
        doc.add_paragraph(f"Item{number}. " + "Words and more words. " * 12)
    for section, count in ((doc.sections[0], 1), (part, 2)):
        kept = section._sectPr.find(qn("w:cols"))
        kept.set(qn("w:num"), str(count))
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


def test_columns_in_a_pdf_file(columns):
    page = pdf_of(columns)[0]
    first, last = place(page, "Item0"), place(page, "Item5")
    assert last[0] > page.get_width() / 2 > first[0] and place(page, "Over the")[1] > first[1]
    line = [text for text in words(page).splitlines() if text.startswith("Over the")]
    assert line and "Item" not in line[0]


def test_columns_in_a_web_page(columns):
    page = m.convert_file(columns, columns.with_name("a.html"), options=LOOK).read_text("utf-8")
    assert re.search(r"column-count:\s*2|columns:\s*2", page)


def test_spaced_letters_in_a_pdf_file(tmp_path):
    def width(spaced):
        doc = Document()
        run = doc.add_paragraph().add_run("Spaced letters")
        if spaced:
            run._r.get_or_add_rPr().append(parse_xml(f'<w:spacing {W} w:val="60"/>'))
        doc.add_paragraph("End")
        doc.save(tmp_path / "a.docx")
        text = pdf_of(tmp_path / "a.docx")[0].get_textpage()
        start = text.search("S").get_next()[0]
        return text.get_charbox(start + 13)[2] - text.get_charbox(start)[0]
    assert width(True) - width(False) == pytest.approx(13 * 3, abs=3.5)


def test_a_table_in_a_note(tmp_path):
    book = tmp_path / "a.html"
    book.write_text('<html><body><p>Words<a epub:type="noteref" href="#n1">1</a>.</p><aside epub:type="footnote" id="n1"><p>Before</p>'
                    '<table><tr><td>One</td><td>Two</td></tr><tr><td>Three</td><td>Four</td></tr></table></aside></body></html>', "utf-8")
    made = m.convert_file(book, tmp_path / "b.docx")
    with zipfile.ZipFile(made) as file:
        notes = etree.fromstring(file.read("word/footnotes.xml"))
    table, = notes.iter(qn("w:tbl"))
    assert ["".join(cell.itertext()) for cell in table.iter(qn("w:tc"))] == ["One", "Two", "Three", "Four"]
    page = pdf_of(book)[0]
    assert abs(place(page, "One")[1] - place(page, "Two")[1]) < 1 and place(page, "One")[0] < place(page, "Two")[0]


# ---------- lines ----------
def line(width, height, color, tail=""):
    width, height = width * 12700, height * 12700
    return parse_xml(
        f'<w:r {SHAPE}><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" '
        f'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0'
        f'</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>228600</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{width}" cy="{height}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapTopAndBottom/>'
        f'<wp:docPr id="7" name="Line"/><wp:cNvGraphicFramePr/><a:graphic>'
        f'<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvCnPr/><wps:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{width}" cy="{height}"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/>'
        f'</a:prstGeom><a:ln w="25400"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>{tail}</a:ln></wps:spPr><wps:bodyPr/>'
        f'</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')


def test_an_arrow_and_a_line_under_the_words_of_a_header(tmp_path):
    doc = Document()
    head = doc.sections[0].header.paragraphs[0]
    head.text = "Company"
    head._p.append(line(400, 0, "00B050"))
    doc.add_paragraph("Before")
    doc.add_paragraph()._p.append(line(120, 40, "C00000", '<a:tailEnd type="triangle"/>'))
    doc.add_paragraph("After")
    doc.save(tmp_path / "a.docx")
    page = pdf_of(tmp_path / "a.docx")[0]
    left, top, right, bottom = ink(page, (0xC0, 0, 0))
    assert 100 < right - left < 135 and 30 < bottom - top < 55
    left, top, right, bottom = ink(page, (0, 0xB0, 0x50))
    assert right - left > 380 and bottom - top < 5
    assert "C00000" not in words(page)


# ---------- borders round the page ----------
def bordered(tmp_path):
    doc = Document()
    doc.add_paragraph("Words")
    size = doc.sections[0]._sectPr.find(qn("w:pgMar"))
    size.addnext(parse_xml(f'<w:pgBorders {W} w:offsetFrom="text">' + "".join(
        f'<w:{side} w:val="single" w:sz="18" w:space="10" w:color="C00000"/>' for side in ("top", "left", "bottom", "right")) +
        "</w:pgBorders>"))
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


@pytest.mark.parametrize("way", WAYS)
def test_a_border_round_the_page(tmp_path, way):
    borders = through(bordered(tmp_path), way).sections[0]._sectPr.find(qn("w:pgBorders"))
    sides = {el.tag.split("}")[1]: (el.get(qn("w:val")), el.get(qn("w:color")).upper()) for el in borders}
    assert sides == dict.fromkeys(("top", "left", "bottom", "right"), ("single", "C00000"))


def test_a_border_round_the_page_of_a_pdf_and_of_an_old_word_file(tmp_path):
    page = pdf_of(bordered(tmp_path))[0]
    left, top, right, bottom = ink(page, (0xC0, 0, 0))
    assert left < 90 and right > page.get_width() - 90 and top < 72 and bottom > page.get_height() - 72
    assert Document(str(m.convert_file(OLD, tmp_path / "b.docx", options=LOOK))).sections[0]._sectPr.find(qn("w:pgBorders")) is not None


# ---------- notes ----------
def noted(path, again=False, at_end=False):
    """Three parts whose endnotes are numbered i, ii / A, B / 1, 2; in the first one a footnote with a star typed by hand."""
    doc = Document()
    notes = {"footnote": [], "endnote": []}

    def refer(par, kind, text, mark=""):
        number = len(notes[kind]) + 1
        notes[kind].append(f'<w:{kind} w:id="{number}"><w:p><w:r>{f"<w:t>{mark}</w:t>" if mark else f"<w:{kind}Ref/>"}</w:r><w:r>'
                           f'<w:t xml:space="preserve"> {text}</w:t></w:r></w:p></w:{kind}>')
        par._p.append(parse_xml(f'<w:r {W}><w:{kind}Reference {"w:customMarkFollows=" + chr(34) + "1" + chr(34) if mark else ""} '
                                f'w:id="{number}"/>{f"<w:t>{mark}</w:t>" if mark else ""}</w:r>'))

    for part, form in enumerate(("lowerRoman", "upperLetter", "decimal"), 1):
        if part > 1:
            doc.add_section()
        doc.add_heading(f"Part {part}", 1)
        for number in (1, 2):
            refer(doc.add_paragraph(f"Words {number}"), "endnote", f"End {part}-{number}.")
        if part == 1:
            refer(doc.add_paragraph("Star"), "footnote", "Starred.", "*")
        props = doc.sections[-1]._sectPr
        for el in props.findall(qn("w:endnotePr")):
            props.remove(el)
        props.insert(0, parse_xml(f'<w:endnotePr {W}><w:numFmt w:val="{form}"/>'
                                  f'{"<w:numRestart w:val=%seachSect%s/>" % (chr(34), chr(34)) if again else ""}</w:endnotePr>'))
    if at_end:
        doc.settings._element.insert(0, parse_xml(f'<w:endnotePr {W}><w:pos w:val="sectEnd"/></w:endnotePr>'))
    from docx.opc.constants import RELATIONSHIP_TYPE as KINDS
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    for kind, kind_of in (("footnote", KINDS.FOOTNOTES), ("endnote", KINDS.ENDNOTES)):
        data = f'<w:{kind}s {W}>{"".join(notes[kind])}</w:{kind}s>'.encode()
        made = Part(PackURI(f"/word/{kind}s.xml"),
                    f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml", data, doc.part.package)
        doc.part.relate_to(made, kind_of)
    doc.save(path)
    return path


def forms(doc):
    """[(numbering, whether it begins again)] of the endnotes of each part."""
    found = []
    for section in doc.sections:
        el = section._sectPr.find(qn("w:endnotePr"))
        form = None if el is None else el.find(qn("w:numFmt"))
        found.append(("lowerRoman" if form is None else form.get(qn("w:val")),
                      el is not None and el.find(qn("w:numRestart")) is not None))
    return found


@pytest.mark.parametrize("again", [False, True])
def test_each_part_keeps_the_numbering_of_its_endnotes(tmp_path, again):
    doc = through(noted(tmp_path / "a.docx", again, at_end=True), "rtf")
    assert forms(doc) == [("lowerRoman", again), ("upperLetter", again), ("decimal", again)]
    text = "\n".join(words(page) for page in pdf_of(tmp_path / "a.docx"))
    assert re.findall(r"^\s*(\w+)\s*End \d-\d", text, re.M) == (["i", "ii", "A", "B", "1", "2"] if again else ["i", "ii", "C", "D", "5", "6"])


@pytest.mark.parametrize("way", WAYS)
def test_endnotes_at_the_end_of_each_part(tmp_path, way):
    doc = through(noted(tmp_path / "a.docx", True, True), way)
    place = doc.settings._element.find(qn("w:endnotePr") + "/" + qn("w:pos"))
    assert place is not None and place.get(qn("w:val")) == "sectEnd"
    assert [form for form, _ in forms(doc)][:2] == ["lowerRoman", "upperLetter"]


def test_endnotes_at_the_end_of_each_part_of_a_pdf_file(tmp_path):
    pages = [words(page) for page in pdf_of(noted(tmp_path / "a.docx", True, True))]
    assert ["End 1-2." in page and "End 2-1." not in page for page in pages[:1]] == [True] and "End 2-2." in pages[1]


@pytest.mark.parametrize("way", WAYS)
def test_a_mark_typed_by_hand_stays(tmp_path, way):
    doc = through(noted(tmp_path / "a.docx"), way)
    own = [el for el in doc.element.iter(qn("w:footnoteReference")) if el.get(qn("w:customMarkFollows"))]
    assert [el.getparent().findtext(qn("w:t")) for el in own] == ["*"]
    text = extracted(tmp_path / "result.docx", "footnotes")
    assert text.count("*") == 1 and "Starred." in text


def test_notes_with_a_mark_typed_by_hand_in_an_old_word_file(tmp_path):
    text = extracted(m.convert_file(OLD, tmp_path / "a.docx", options=LOOK), "footnotes", "endnotes")
    assert [f"Star note of Part {name}." in text for name in ("one", "two", "three")] == [True] * 3
    assert "Endnote 2 of Part three." in text


# ---------- WordArt and what pictures say ----------
def watermark(tmp_path):
    doc = Document()
    doc.sections[0].header.paragraphs[0]._p.append(parse_xml(
        f'<w:r {SHAPE}><w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" path="m@7,l@8,m@5,21600l@6,21600e">'
        f'<v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype><v:shape id="mark" type="#_x0000_t136" '
        f'style="position:absolute;margin-left:0;margin-top:0;width:400pt;height:120pt;rotation:315;z-index:-1;'
        f'mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;'
        f'mso-position-vertical-relative:margin" fillcolor="silver" stroked="f"><v:fill opacity=".5"/>'
        f'<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict></w:r>'))
    doc.add_paragraph("The text.")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


@pytest.mark.parametrize("way", WAYS)
def test_pale_words_across_the_page_are_drawn(tmp_path, way):
    header = through(watermark(tmp_path), way).sections[0].header._element
    drawn, = header.iter(qn("wp:anchor"))
    size = drawn.find(qn("wp:extent"))
    assert int(size.get("cy")) / 12700 > 250 and drawn.find(qn("wp:docPr")).get("descr") == "DRAFT"
    assert "DRAFT" not in "".join(header.itertext())


def test_wordart_stays_words_in_a_book(tmp_path):
    doc = Document(str(watermark(tmp_path)))
    par = doc.add_paragraph()
    par._p.append(doc.sections[0].header.paragraphs[0]._p.r_lst[0])
    doc.save(tmp_path / "b.docx")
    assert "DRAFT" in m.convert_file(tmp_path / "b.docx", tmp_path / "b.txt").read_text("utf-8")


def test_the_description_of_a_picture_is_not_the_address_of_a_file():
    assert extras.description("A blue \r\n field ") == "A blue field"
    assert extras.description(r"C:\Users\someone\blue.png") == "" == extras.description(None)


# ---------- pictures behind the pages of an EPUB book ----------
def book(path, css, pages, **pictures):
    with zipfile.ZipFile(path, "w") as file:
        file.writestr("mimetype", "application/epub+zip")
        file.writestr("META-INF/container.xml", '<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
                      '<rootfiles><rootfile full-path="O/p.opf" media-type="application/oebps-package+xml"/></rootfiles></container>')
        items = "".join(f'<item id="p{n}" href="t/p{n}.xhtml" media-type="application/xhtml+xml"/>' for n in range(len(pages)))
        items += "".join(f'<item id="{name}" href="i/{name}.png" media-type="image/png"/>' for name in pictures)
        file.writestr("O/p.opf", '<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="i">'
                      '<metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>A title</dc:title><dc:language>en</dc:language>'
                      '<dc:identifier id="i">x</dc:identifier></metadata><manifest>' + items +
                      '<item id="css" href="s/s.css" media-type="text/css"/></manifest><spine>' +
                      "".join(f'<itemref idref="p{n}"/>' for n in range(len(pages))) + "</spine></package>")
        file.writestr("O/s/s.css", css)
        for n, body in enumerate(pages):
            file.writestr(f"O/t/p{n}.xhtml", f'<html xmlns="http://www.w3.org/1999/xhtml"><head><title>x</title></head>{body}</html>')
        for name, size in pictures.items():
            file.writestr(f"O/i/{name}.png", picture("teal", size, size).read())
    return path


def shown(path):
    root = etree.parse(str(m.convert_file(path, path.with_suffix(".fb2")))).getroot()
    body = next(el for el in root if el.tag.endswith("body"))
    return [el.tag.split("}")[1] if el.tag.endswith("image") else "".join(el.itertext()) for el in body.iter("{*}image", "{*}p")
            if el.tag.endswith("image") or "".join(el.itertext()).strip()]


def test_a_picture_that_is_all_a_page_shows(tmp_path):
    long = "<body><p>" + "Words. " * 30 + "</p></body>"
    path = book(tmp_path / "a.epub", ".full { background: #fff url('../i/one.png') no-repeat } body#plate{background-image:url(../i/two.png)}",
                [long, '<body><div class="full"></div></body>', '<body id="plate"><p>Part two</p></body>', long], one=300, two=300)
    first, one, two, title, last = shown(path)
    assert (one, two, title) == ("image", "image", "Part two") and first == last


def test_pictures_that_only_adorn_the_pages(tmp_path):
    long = "<p>" + "Words. " * 30 + "</p>"
    path = book(tmp_path / "a.epub", ".paper { background-image: url(../i/one.png) } .dots { background-image: url(../i/two.png) }",
                [f'<body class="paper">{long}</body>', '<body class="paper"><p>Short</p></body>', '<body class="dots"><p>Dots</p></body>',
                 '<body style="background:url(../i/none.png)"><p>None</p></body>'], one=300, two=40)
    assert shown(path)[1:] == ["Short", "Dots", "None"]


def test_the_description_of_a_picture_in_an_old_word_file():
    from doc_to_fb2 import shapes
    said = "A blue field\0".encode("utf-16-le")
    more = b"name\0\0"
    table = struct.pack("<HI", 0x104, 1) + struct.pack("<HI", 0xC380, len(more)) + struct.pack("<HI", 0xC381, len(said)) + more + said
    records = struct.pack("<HHIII", 75 << 4 | 2, 0xF00A, 8, 1025, 0) + struct.pack("<HHI", 3 << 4 | 3, 0xF00B, len(table)) + table
    data = struct.pack("<HHI", 0x0F, 0xF004, len(records)) + records
    shape, = shapes(data, 0, len(data))
    assert shape["said"] == "A blue field" and shape["kind"] == 75 and shape["id"] == 1025


# ---------- words that would not be seen ----------
def test_white_words_whose_dark_box_is_not_kept_can_be_read(tmp_path):
    def box(words):
        return parse_xml(f'<w:r {SHAPE}><w:pict><v:shape id="b" o:spt="202" style="position:absolute;margin-left:200pt;width:150pt;'
                         f'height:30pt" fillcolor="#1F4E79" stroked="f"><v:textbox><w:txbxContent><w:p><w:r><w:rPr><w:color '
                         f'w:val="FFFFFF"/></w:rPr><w:t>{words}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>')
    doc = Document()
    doc.add_paragraph("Body")._p.append(box("Pale one"))
    doc.sections[0].header.paragraphs[0]._p.append(box("Pale two"))
    cell = doc.add_table(1, 1).rows[0].cells[0]
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {W} w:val="clear" w:color="auto" w:fill="1F4E79"/>'))
    cell.paragraphs[0].add_run("In a dark cell").font.color.rgb = RGBColor(255, 255, 255)
    doc.save(tmp_path / "a.docx")
    m.convert_file(tmp_path / "a.docx", tmp_path / "b.odt", options=LOOK)
    m.convert_file(tmp_path / "b.odt", tmp_path / "c.docx", options=LOOK)
    text = extracted_raw(tmp_path / "c.docx")
    colours = {words: "FFFFFF" in run.upper() for run in re.findall(r"<w:r>.*?</w:r>", text) for words in re.findall(r"<w:t[^>]*>([^<]*)", run)}
    assert (colours["Pale one"], colours["Pale two"], colours["In a dark cell"]) == (False, False, True)


def extracted_raw(path):
    with zipfile.ZipFile(path) as file:
        return "".join(file.read(name).decode() for name in file.namelist() if re.match(r"word/(document|header\d*)\.xml", name))


def test_a_document_with_words_only_in_its_header(tmp_path):
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "Only here"
    doc.save(tmp_path / "a.docx")
    for kind in ("odt", "rtf"):
        m.convert_file(tmp_path / "a.docx", tmp_path / f"a.{kind}")
        assert "Only here" in extracted(m.convert_file(tmp_path / f"a.{kind}", tmp_path / "b.docx"), "header")


def test_a_control_character_in_a_page_does_not_stop_the_book(tmp_path):
    path = book(tmp_path / "a.epub", "", ["<body><p class='a\x01'>One\x01 two</p></body>", "<body><p>Three</p></body>"])
    assert shown(path) == ["One two", "Three"]


def test_a_table_with_a_very_narrow_column_in_a_pdf_file(tmp_path):
    doc = Document()
    table = doc.add_table(1, 3)
    table.autofit = False
    for cell, wide in zip(table.rows[0].cells, (600, 1.5, 600)):
        cell.width = Pt(wide)
    for column, wide in zip(table.columns, (600, 1.5, 600)):
        column.width = Pt(wide)
    table.rows[0].height = Pt(30)
    table.cell(0, 0).text, table.cell(0, 1).text, table.cell(0, 2).text = "First", "a", "Last"
    doc.save(tmp_path / "a.docx")
    text = words(pdf_of(tmp_path / "a.docx")[0])
    assert "First" in text and "Last" in text


@pytest.mark.parametrize("kind", ["docx", "rtf"])
def test_a_very_large_table_in_a_header_is_read_as_its_first_lines(tmp_path, kind):
    rows = extras.MAX_HEAD_CELLS // 4 + 1
    if kind == "docx":
        doc = Document()
        table = doc.sections[0].header.add_table(rows, 4, Cm(15))
        for n, row in enumerate(table.rows):
            for cell in row.cells:
                cell.text = f"cell {n}"
        doc.add_paragraph("The text.")
        doc.save(tmp_path / "a.docx")
    else:
        row = "\\trowd" + "".join(f"\\cellx{2000 * n}" for n in range(1, 5)) + "\\pard\\intbl " + "cell %d\\cell " * 4 + "\\row "
        (tmp_path / "a.rtf").write_text("{\\rtf1\\ansi{\\header " + "".join(row % ((n,) * 4) for n in range(rows)) +
                                        "\\pard\\par}The text.\\par}", encoding="ascii")
    header = through(tmp_path / f"a.{kind}", "odt" if kind == "docx" else None).sections[0].header
    assert not header.tables and 0 < len(header.paragraphs) <= extras.MAX_HEAD_LINES and "cell 0" in [par.text for par in header.paragraphs]


def test_a_header_with_very_many_line_breaks_keeps_its_first_lines(tmp_path):
    (tmp_path / "a.rtf").write_text("{\\rtf1\\ansi{\\header " + "".join(f"line {n}\\line " for n in range(500)) + "\\par}The text.\\par}", encoding="ascii")
    texts = [par.text for par in through(tmp_path / "a.rtf", None).sections[0].header.paragraphs]
    assert texts[:3] == ["line 0", "line 1", "line 2"] and len(texts) <= extras.MAX_HEAD_LINES
