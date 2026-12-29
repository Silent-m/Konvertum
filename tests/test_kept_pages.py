"""The paper, the headers and footers with their pictures, endnotes, and the lines around paragraphs are kept."""
import io
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import book_extras as extras
import fb2_to_docx as m

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
KEEP = m.Options(document_page=True)


def through(src, kind, options=None):
    """The Word document that src becomes, straight or by way of a file of another kind."""
    if kind:
        src = m.convert_file(src, src.with_name("way." + kind), options=options)
    return Document(str(m.convert_file(src, src.with_name("result.docx"), options=options))) if kind else Document(str(src))


def picture(color, width=60, height=30):
    data = io.BytesIO()
    Image.new("RGB", (width, height), color).save(data, "PNG")
    data.seek(0)
    return data


def make_free(run, across, down, wrap):
    """Let the picture in the run stand by itself. across, down: the elements that say where."""
    inline = run._r.find(".//" + qn("wp:inline"))
    anchor = parse_xml(
        f'<wp:anchor xmlns:wp="{WP}" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="5" behindDoc="0" '
        f'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>{across}{down}'
        f'<wp:extent cx="{inline.extent.cx}" cy="{inline.extent.cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}</wp:anchor>')
    for child in list(inline):
        if child.tag != qn("wp:extent"):
            anchor.append(child)
    inline.getparent().replace(inline, anchor)


@pytest.fixture
def letter(tmp_path):
    """A document with a letterhead: a picture in the line and a coloured line under it, one at the right edge of the text,
    one in a table, and one in the footer."""
    doc = Document()
    section = doc.sections[0]
    par = section.header.paragraphs[0]
    par.add_run().add_picture(picture("navy"), width=Pt(60))
    par.add_run("Words beside it")
    par._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {W}><w:bottom w:val="single" w:sz="18" w:space="1" w:color="C00000"/></w:pBdr>'))
    free = section.header.add_paragraph("Second line").add_run()
    free.add_picture(picture("maroon"), width=Pt(90))
    make_free(free, '<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>',
              '<wp:positionV relativeFrom="page"><wp:posOffset>254000</wp:posOffset></wp:positionV>', '<wp:wrapSquare wrapText="bothSides"/>')
    section.footer.paragraphs[0].add_run().add_picture(picture("green"), height=Pt(24))
    doc.add_paragraph("The text.")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


def shown(root):
    """[(width, height, how it stands: "inline" or the edges it is measured from and its wrap)] of the pictures."""
    found = []
    for el in root.iter(qn("wp:inline"), qn("wp:anchor")):
        size = el.find(qn("wp:extent"))
        wrap = [part.tag.split("}")[1] for part in el if "wrap" in part.tag]
        found.append((round(int(size.get("cx")) / 12700), round(int(size.get("cy")) / 12700), *(wrap or ["inline"])))
    return found


# ---------- headers and footers ----------
@pytest.mark.parametrize("kind", ["odt", "rtf"])
def test_pictures_in_headers_and_footers(letter, kind):
    section = through(letter, kind).sections[0]
    assert shown(section.header._element) == [(60, 30, "inline"), (90, 45, "wrapSquare")]
    assert shown(section.footer._element) == [(48, 24, "inline")]
    assert [par.text for par in section.header.paragraphs] == ["Words beside it", "Second line"]
    line = section.header.paragraphs[0]._p.find(".//" + qn("w:bottom"))
    assert (line.get(qn("w:sz")), line.get(qn("w:color")).upper()) == ("18", "C00000")


@pytest.mark.parametrize("kind", ["odt", "rtf"])
def test_a_free_picture_stays_at_its_edge(letter, kind):
    section = through(letter, kind).sections[0]
    anchor = next(section.header._element.iter(qn("wp:anchor")))
    x, y = (int(anchor.find(f"{qn('wp:' + name)}/{qn('wp:posOffset')}").text) / 12700 for name in ("positionH", "positionV"))
    room = section.page_width.pt - section.left_margin.pt - section.right_margin.pt
    assert abs(x + 90 - room) < 1.5 and abs(y - 20) < 1.5
    assert anchor.find(qn("wp:positionV")).get("relativeFrom") == "page"
    assert section.top_margin.pt >= 65  # the text begins below it


def test_pictures_in_the_headers_of_an_old_word_file(tmp_path):
    (tmp_path / "a.doc").write_bytes((HERE / "word97-heads.doc").read_bytes())
    doc = Document(str(m.convert_file(tmp_path / "a.doc", tmp_path / "b.docx", options=KEEP)))
    first, second, third = doc.sections
    assert shown(first.header._element) == [(60, 30, "inline")] and shown(first.footer._element) == [(48, 24, "inline")]
    assert first.header.paragraphs[0]._p.find(".//" + qn("w:bottom")).get(qn("w:color")).upper() == "C00000"
    assert shown(second.header._element) == [(90, 45, "wrapSquare")] and shown(second.footer._element) == [(70, 35, "wrapNone")]
    assert sorted(shown(third.header._element)) == [(50, 25, "wrapSquare"), (70, 35, "wrapSquare")]
    assert [par.text for par in third.header.paragraphs if par.text] == ["Company Ltd.", "Street 5, Town"]
    assert round(first.page_width.cm) == 16 and round(first.page_height.cm) == 24 and round(first.left_margin.cm) == 3


def test_a_picture_beside_the_cells_of_a_table():
    logo = extras.Logo.of("a.png", "", 40, 20)
    lines = extras.row_lines([[("", [logo])], [("", ["Name"]), ("", ["Street"])], [("", [logo])]])
    (_, first), (_, second) = lines
    assert second == ["Street"] and first[-1] == "Name"
    assert {(piece.side, piece.wrap) for piece in first[:-1]} == {("left", "square"), ("right", "square")}
    assert extras.row_lines([[("", ["One"])], [("", ["Two"])]]) == [("", ["One"]), ("", ["Two"])]


def test_header_pictures_in_a_pdf(letter):
    pdfium = pytest.importorskip("pypdfium2")
    page = pdfium.PdfDocument(str(m.convert_file(letter, letter.with_name("b.pdf"))))[0]
    image = page.render(scale=1).to_pil().convert("RGB")
    colours = {color: count for count, color in image.getcolors(1 << 24)}
    assert colours[(0, 0, 128)] > 1500 and colours[(128, 0, 0)] > 3500 and colours[(0, 128, 0)] > 900
    at_right = [x for x in range(image.width) if image.getpixel((x, 40)) == (128, 0, 0)]
    assert abs(max(at_right) - (image.width - 2 / 2.54 * 72)) < 3


def test_header_pictures_are_left_out_on_request(letter):
    doc = Document(str(m.convert_file(letter, letter.with_name("b.odt"), options=m.Options(pictures=False))
                       and m.convert_file(letter.with_name("b.odt"), letter.with_name("c.docx"))))
    assert shown(doc.sections[0].header._element) == [] and doc.sections[0].header.paragraphs[0].text == "Words beside it"


@pytest.mark.parametrize("attributes", [
    'href="#a.png"', 'href="#gone.png" width="50pt" height="20pt"', 'href="#a.png" width="1e9pt" height="nan"',
    'href="#a.png" width="50pt" height="20pt" side="up" x="?" y="99999999pt" wrap="&lt;"'])
def test_odd_pictures_in_a_header(attributes):
    from lxml import etree
    look = attributes.replace("width", "k:width").replace("height", "k:height")
    root = etree.fromstring(f'<a xmlns:k="{extras.K}"><k:head kind="header" page="default"><k:line>x<k:image {look}/>y</k:line></k:head></a>')
    (_, _, _, lines), = extras.heads_of(root)
    assert [piece for piece in lines[0][1] if isinstance(piece, str)] == ["x", "y"]


# ---------- the paper ----------
@pytest.fixture
def papers(tmp_path):
    doc = Document()
    for n, (width, height, side, top) in enumerate(((14.8, 21, 3, 4), (42, 29.7, 5, 2))):
        section = doc.add_section() if n else doc.sections[0]
        section.page_width, section.page_height = Cm(width), Cm(height)
        section.orientation = WD_ORIENT.LANDSCAPE if width > height else WD_ORIENT.PORTRAIT
        section.left_margin, section.right_margin, section.top_margin, section.bottom_margin = Cm(side), Cm(1), Cm(top), Cm(1.5)
        doc.add_paragraph(f"Part {n + 1}.")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


def sizes(doc):
    return [tuple(round(getattr(section, name).cm, 1) for name in ("page_width", "page_height", "left_margin", "right_margin",
                                                                   "top_margin", "bottom_margin")) for section in doc.sections]


@pytest.mark.parametrize("kind", ["odt", "rtf"])
def test_paper_of_the_document(papers, kind):
    assert sizes(through(papers, kind, KEEP)) == [(14.8, 21, 3, 1, 4, 1.5), (42, 29.7, 5, 1, 2, 1.5)]


@pytest.mark.parametrize("kind", ["odt", "rtf"])
def test_paper_of_the_settings_without_the_choice(papers, kind):
    assert sizes(through(papers, kind)) == [(21, 29.7, 2, 2, 2, 2), (29.7, 21, 2, 2, 2, 2)]


def test_paper_of_the_document_in_a_pdf(papers):
    pdfium = pytest.importorskip("pypdfium2")
    pdf = pdfium.PdfDocument(str(m.convert_file(papers, papers.with_name("b.pdf"), options=KEEP)))
    assert [tuple(round(side / 72 * 2.54, 1) for side in page.get_size()) for page in pdf] == [(14.8, 21), (42, 29.7)]


def test_a_book_has_the_paper_of_the_settings(tmp_path):
    (tmp_path / "a.fb2").write_text(
        '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><body><section><p>One.</p></section></body></FictionBook>')
    doc = Document(str(m.convert_file(tmp_path / "a.fb2", tmp_path / "a.docx", options=KEEP)))
    assert sizes(doc) == [(21, 29.7, 2, 2, 2, 2)]


def test_impossible_papers():
    assert extras.Paper.of(612, 792).left == 72
    assert extras.Paper.of(612, 792, 300, 300) is None  # no room for the text
    assert extras.Paper.of(0, 792) is None and extras.Paper.of(612, None) is None and extras.Paper.of(9e9, 792) is None
    assert extras.Paper.of(612, 792, -90, 90).left == 90


# ---------- endnotes ----------
@pytest.fixture
def noted(tmp_path):
    """An RTF file with a footnote and two endnotes, which are numbered i, ii."""
    (tmp_path / "a.rtf").write_bytes(
        rb"{\rtf1\ansi\aftnnrlc\pard One{\super\chftn}{\footnote\pard\chftn At the foot.} two{\super\chftn}"
        rb"{\footnote\ftnalt\pard\chftn At the end.} three{\super\chftn}{\footnote\ftnalt\pard\chftn The last.}\par}")
    return tmp_path / "a.rtf"


def notes(path):
    """The texts of the footnotes and of the endnotes in a Word document."""
    found = []
    with zipfile.ZipFile(path) as z:
        for name in ("footnotes", "endnotes"):
            xml = z.read(f"word/{name}.xml").decode() if f"word/{name}.xml" in z.namelist() else ""
            texts = ["".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", note)).strip()
                     for note in re.findall(rf"<w:{name[:-1]} .*?</w:{name[:-1]}>", xml, re.S)]
            found.append([text for text in texts if text])
    return found


@pytest.mark.parametrize("kind", ["", "odt", "rtf"])
def test_endnotes_stay_endnotes(noted, kind):
    src = noted if not kind else m.convert_file(m.convert_file(noted, noted.with_name("b.docx")), noted.with_name("c." + kind))
    out = m.convert_file(src, noted.with_name("d.docx"))
    assert notes(out) == [["At the foot."], ["At the end.", "The last."]]


def test_endnotes_at_the_end_of_a_pdf(noted):
    pdfium = pytest.importorskip("pypdfium2")
    pdf = pdfium.PdfDocument(str(m.convert_file(noted, noted.with_name("b.pdf"))))
    text = "".join(page.get_textpage().get_text_range() for page in pdf)
    assert text.index("At the foot.") < text.index("At the end.") < text.index("The last.")


def test_endnotes_in_a_book(noted):
    book = m.convert_file(noted, noted.with_name("b.fb2")).read_text(encoding="utf-8")
    assert book.count('type="note"') == 3 and extras.K not in book


# ---------- frames and lines ----------
@pytest.mark.parametrize("kind", ["odt", "rtf"])
def test_frames_keep_their_colour_and_thickness(tmp_path, kind):
    doc = Document()
    doc.add_paragraph("Before.")
    par = doc.add_paragraph("Framed")
    par._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {W}>' + "".join(
        f'<w:{side} w:val="{look}" w:sz="{size}" w:space="1" w:color="{color}"/>' for side, look, size, color in (
            ("top", "single", 24, "FF0000"), ("left", "dashed", 8, "00AA00"), ("bottom", "double", 6, "0000FF"))) + "</w:pBdr>"))
    doc.add_paragraph("After.")
    doc.save(tmp_path / "a.docx")
    par = next(par for par in through(tmp_path / "a.docx", kind).paragraphs if par.text == "Framed")
    found = {el.tag.split("}")[1]: (el.get(qn("w:val")), el.get(qn("w:color")).upper()) for el in par._p.find(".//" + qn("w:pBdr"))}
    assert found == {"top": ("single", "FF0000"), "left": ("dashed", "00AA00"), "bottom": ("double", "0000FF")}
    assert par._p.find(".//" + qn("w:top")).get(qn("w:sz")) == "24"


@pytest.mark.parametrize("said, wanted", [('<a:lum bright="70000" contrast="-70000"/>', (178, 178, 217)),
                                          ('<a:alphaModFix amt="20000"/>', (204, 204, 230)), ("", (0, 0, 128))])
def test_a_pale_picture_behind_the_text_stays_pale(tmp_path, said, wanted):
    pdfium = pytest.importorskip("pypdfium2")
    doc = Document()
    run = doc.sections[0].header.paragraphs[0].add_run()
    run.add_picture(picture("navy"), width=Pt(200))
    if said:
        run._r.find(".//" + qn("a:blip")).append(parse_xml(
            said.replace(" ", ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ', 1)))
    doc.add_paragraph("The text.")
    doc.save(tmp_path / "a.docx")
    image = pdfium.PdfDocument(str(m.convert_file(tmp_path / "a.docx", tmp_path / "a.pdf")))[0].render().to_pil().convert("RGB")
    assert all(abs(one - two) <= 2 for one, two in zip(image.getpixel((100, 60)), wanted))


def many_sizes(tmp_path, parts, with_free_picture):
    """A document whose parts all have pages of another width, and share one header."""
    doc = Document()
    run = doc.sections[0].header.paragraphs[0].add_run("The header")
    if with_free_picture:
        run.add_picture(picture("navy"), width=Pt(60))
        make_free(run, '<wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH>',
                  '<wp:positionV relativeFrom="page"><wp:posOffset>254000</wp:posOffset></wp:positionV>', "<wp:wrapNone/>")
    doc.add_paragraph("Part 0")
    named = doc.sections[0]._sectPr.find(qn("w:headerReference"))
    for n in range(1, parts):
        section = doc.add_section()
        section.page_width = Cm(15) + Pt(n)
        if section._sectPr.find(qn("w:headerReference")) is None:  # every part names the header itself
            section._sectPr.insert(0, parse_xml(named.xml))
        doc.add_paragraph(f"Part {n}")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


@pytest.mark.parametrize("with_free_picture, most", [(False, 1), (True, None)])
def test_shared_header_is_not_read_again_for_every_part(tmp_path, monkeypatch, with_free_picture, most):
    import docx_to_fb2
    read = []
    blocks = docx_to_fb2.Book.head_blocks

    def counted(self, container, page):
        if container.tag == qn("w:hdr"):
            read.append(page)
        return blocks(self, container, page)
    monkeypatch.setattr(docx_to_fb2.Book, "head_blocks", counted)
    m.convert_file(many_sizes(tmp_path, 60, with_free_picture), tmp_path / "a.odt", options=KEEP)
    assert 1 <= len(read) <= (most or 20)


def test_header_and_footer_leave_room_for_the_text_on_a_small_page(tmp_path):
    import pypdfium2
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Pt(252), Pt(144)  # a card
    for side in ("left", "right", "top", "bottom"):
        setattr(section, side + "_margin", Pt(18))
    section.header.paragraphs[0].text, section.footer.paragraphs[0].text = "Header of the card", "Footer of the card"
    for n in range(4):
        doc.add_paragraph(f"Paragraph {n}. " + "Words that fill some lines of the small page. " * 4)
    doc.save(tmp_path / "a.docx")
    pdf = pypdfium2.PdfDocument(m.convert_file(tmp_path / "a.docx", tmp_path / "a.pdf", options=KEEP))
    try:
        assert all([round(side) for side in page.get_size()] == [252, 144] for page in pdf)
        text = " ".join(page.get_textpage().get_text_range() for page in pdf)
    finally:
        pdf.close()
    assert "Header of the card" in text and "Footer of the card" in text and "Paragraph 3." in text


def test_signs_of_a_file_are_not_taken_for_page_numbers_in_a_header(tmp_path):
    box = (r"{\shp{\*\shpinst\shpleft0\shptop0\shpright3000\shpbottom600\shpwr2{\sp{\sn shapeType}{\sv 202}}"
           r"{\shptxt \pard \u-560?frame\u-559? and \u-560?page x\u-559? in the box, page {\field{\*\fldinst PAGE}{\fldrslt 1}}\par}}}")
    (tmp_path / "a.rtf").write_text(
        r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\header \pard The header " + box + r"\par}\pard The text.\par}", encoding="ascii")
    doc = Document(str(m.convert_file(tmp_path / "a.rtf", tmp_path / "a.docx", options=KEEP)))
    header = doc.sections[0].header._element
    assert "in the box" in "".join(header.itertext())
    assert [el.get(qn("w:instr")).strip() for el in header.iter(qn("w:fldSimple"))] == ["PAGE"]


def test_pale_picture_of_all_headers_is_made_once(tmp_path, monkeypatch):
    import fb2_pictures
    from html_to_fb2 import Pictures
    made = []
    paler = fb2_pictures.paler
    monkeypatch.setattr(fb2_pictures, "paler", lambda *args: made.append(args[1:]) or paler(*args))
    pictures = Pictures(tmp_path / "a.odt")
    name = pictures.add(picture("navy").getvalue(), "picture")
    names = {pictures.paler(name, 0.3, 0.35) for _ in range(5)}
    assert len(names) == 1 and names != {None} and names != {name} and made == [(0.3, 0.35)]
