"""Tabs, page breaks, room between lines, table lines and widths, landscape pages and columns, from the files of word
processors to each format that can hold them."""
import re
import sys
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("reportlab")
pdfium = pytest.importorskip("pypdfium2")
sys.path.insert(0, str(Path(__file__).parent.parent))
from docx import Document  # noqa: E402
from docx.enum.section import WD_ORIENT, WD_SECTION  # noqa: E402
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT  # noqa: E402
from docx.enum.text import WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER, WD_UNDERLINE  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Cm, Pt  # noqa: E402

import fb2_to_docx as m  # noqa: E402

HERE = Path(__file__).parent
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
WAYS = ["odt", "rtf", "doc"]  # through which a Word file becomes a Word file again; the .doc file holds the same document


def make_layout():
    doc = Document()
    p = doc.add_paragraph("Rent\t1250.00")
    p.paragraph_format.tab_stops.add_tab_stop(Cm(12), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    p = doc.add_paragraph("Apart.")
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(24), Pt(18)
    doc.add_paragraph("Wide lines.").paragraph_format.line_spacing = 2.0
    p = doc.add_paragraph("Set in. " * 30)
    p.paragraph_format.left_indent, p.paragraph_format.right_indent = Cm(2), Cm(3)
    p = doc.add_paragraph()
    run = p.add_run("capitals")
    run.font.all_caps = True
    p.add_run("double").underline = WD_UNDERLINE.DOUBLE
    run = p.add_run("wide")
    run._r.get_or_add_rPr().append(parse_xml(f'<w:spacing {W} w:val="80"/>'))
    table = doc.add_table(2, 2, "Table Grid")
    table.autofit, table.alignment = False, WD_TABLE_ALIGNMENT.CENTER
    for column, width in zip(table.columns, (6, 2)):
        column.width = Cm(width)
    for row in table.rows:
        row.height = Cm(2)
        for cell, width in zip(row.cells, (6, 2)):
            cell.width, cell.text, cell.vertical_alignment = Cm(width), "cell", WD_ALIGN_VERTICAL.CENTER
    table.cell(0, 0)._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {W}><w:top w:val="double" w:sz="12" w:color="FF0000"/>'
        '<w:left w:val="single" w:sz="36" w:color="0000FF"/></w:tcBorders>'))
    doc.add_paragraph("Between.")
    outer = doc.add_table(1, 2, "Table Grid")
    inner = outer.cell(0, 0).add_table(1, 2)
    inner.cell(0, 0).text, inner.cell(0, 1).text, outer.cell(0, 1).text = "inner one", "inner two", "outer"
    doc.add_page_break()
    doc.add_paragraph("On a new page.")
    doc.add_paragraph("On another one.").paragraph_format.page_break_before = True
    wide = doc.add_section(WD_SECTION.NEW_PAGE)
    wide.orientation, wide.page_width, wide.page_height = WD_ORIENT.LANDSCAPE, wide.page_height, wide.page_width
    doc.add_paragraph("Lying page.")
    last = doc.add_section(WD_SECTION.NEW_PAGE)
    last.orientation, last.page_width, last.page_height = WD_ORIENT.PORTRAIT, last.page_height, last.page_width
    last._sectPr.find(qn("w:cols")).set(qn("w:num"), "2")
    doc.add_paragraph("Two columns. " * 60)
    return doc


def converted(tmp_path, to, by="docx"):
    options = m.Options(toc=False, title_page=False)
    src = tmp_path / "x.docx"
    if by == "doc":
        src = tmp_path / "x.doc"
        src.write_bytes((HERE / "word97-layout.doc").read_bytes())
    else:
        make_layout().save(src)
        if by != "docx":
            src = m.convert_file(src, tmp_path / f"y.{by}", options=options)
    return m.convert_file(src, tmp_path / f"z.{to}", options=options)


@pytest.mark.parametrize("by", WAYS)
def test_paragraphs(tmp_path, by):
    found = {p.text.split()[0]: p for p in Document(converted(tmp_path, "docx", by)).paragraphs if p.text.strip()}
    rent = found["Rent"]
    assert rent.text == "Rent\t1250.00"
    stop = [s for s in rent.paragraph_format.tab_stops if s.alignment != WD_TAB_ALIGNMENT.CLEAR][0]
    assert abs(stop.position.cm - 12) < 0.05 and stop.alignment == WD_TAB_ALIGNMENT.RIGHT and stop.leader == WD_TAB_LEADER.DOTS
    apart = found["Apart."].paragraph_format
    assert rent.paragraph_format.space_after.pt + apart.space_before.pt == 10 + 24 and apart.space_after.pt == 18
    wide = found["Wide"].paragraph_format
    assert wide.line_spacing == 2 or wide.line_spacing_rule == WD_LINE_SPACING.DOUBLE
    inset = found["Set"].paragraph_format
    assert abs(inset.left_indent.cm - 2) < 0.05 and abs(inset.right_indent.cm - 3) < 0.05
    runs = {run.text: run for run in found["capitalsdoublewide"].runs}
    assert runs["capitals"].font.all_caps and runs["double"].font.underline == WD_UNDERLINE.DOUBLE
    assert runs["wide"]._r.find(".//" + qn("w:spacing")).get(qn("w:val")) == "80"


@pytest.mark.parametrize("by", WAYS)
def test_tables(tmp_path, by):
    doc = Document(converted(tmp_path, "docx", by))
    table, outer = doc.tables
    assert table.alignment == WD_TABLE_ALIGNMENT.CENTER
    widths = [int(el.get(qn("w:w"))) / 567 for el in table._tbl.tblGrid]
    assert abs(widths[0] - 6) < 0.2 and abs(widths[1] - 2) < 0.2
    assert abs(table.rows[0].height.cm - 2) < 0.05
    first = table.cell(0, 0)
    assert first.vertical_alignment == WD_ALIGN_VERTICAL.CENTER
    lines = {el.tag.split("}")[1]: (el.get(qn("w:val")), el.get(qn("w:color")).upper()) for el in first._tc.find(".//" + qn("w:tcBorders"))}
    assert lines["top"] == ("double", "FF0000") and lines["left"] == ("single", "0000FF")
    inner = outer.cell(0, 0).tables[0]
    assert [cell.text for cell in inner.rows[0].cells] == ["inner one", "inner two"] and outer.cell(0, 1).text == "outer"


@pytest.mark.parametrize("by", WAYS)
def test_pages(tmp_path, by):
    out = converted(tmp_path, "docx", by)
    doc = Document(out)
    assert [s.orientation for s in doc.sections] == [WD_ORIENT.PORTRAIT, WD_ORIENT.LANDSCAPE, WD_ORIENT.PORTRAIT]
    assert doc.sections[2]._sectPr.find(qn("w:cols")).get(qn("w:num")) == "2"
    pdf = pdfium.PdfDocument(m.convert_file(out, tmp_path / "p.pdf", options=m.Options(toc=False, title_page=False)))
    begun = [page.get_textpage().get_text_range().split("\n")[0].strip()[:14] for page in pdf]
    assert begun[-4:] == ["On a new page.", "On another one", "Lying page.", "Two columns. T"]


def test_pdf(tmp_path):
    pdf = pdfium.PdfDocument(converted(tmp_path, "pdf"))
    assert len(pdf) == 5 and [page.get_width() > page.get_height() for page in pdf] == [False, False, False, True, False]
    text = pdf[0].get_textpage().get_text_range()
    assert re.search(r"Rent ?\.{20,} ?1250\.00", text) and "CAPITALS" in text


def test_web_page(tmp_path):
    page = converted(tmp_path, "html").read_text(encoding="utf-8")
    assert re.search(r"margin-top:3\.09em[^>]*>Apart", page) and re.search(r"line-height:2\.3\d[^>]*>Wide", page)
    assert re.search(r"double[^;\"]*#ff0000|#ff0000[^;\"]*double", page, re.I)


@pytest.mark.parametrize("to", ["fb2", "txt", "md"])
def test_simple_formats_hold_the_text_only(tmp_path, to):
    text = converted(tmp_path, to).read_text(encoding="utf-8")
    assert "inner two" in text and "margin" not in text and "konvertum" not in text.replace("Konvertum", "")


def test_changes_of_a_whole_piece(tmp_path):
    """Word saves only what was changed if it is told to save fast, for example that a piece of the text is bold."""
    import doc_to_fb2
    data = bytearray((HERE / "word97-layout.doc").read_bytes())
    ole = doc_to_fb2.Compound(bytes(data), "x")
    word = ole.stream("WordDocument")
    table = ole.stream("1Table" if word[0x0B] & 2 else "0Table")
    place, size = doc_to_fb2.struct.unpack_from("<II", word, 0x9A + 33 * 8)
    clx = table[place:place + size]
    count = (doc_to_fb2.struct.unpack_from("<I", clx, 1)[0] - 4) // 12
    at = 5 + 4 * (count + 1) + 6  # of the change of the first piece
    assert clx[0] == 2 and data.count(clx) == 1
    start = data.index(clx) + at
    data[start:start + 2] = bytes([0x55 << 1, 1])  # bold
    (tmp_path / "x.doc").write_bytes(data)
    m.convert_file(tmp_path / "x.doc", tmp_path / "z.fb2")
    assert "<strong>Apart." in (tmp_path / "z.fb2").read_text(encoding="utf-8")


def test_new_lines_and_pages_of_a_book_stay_as_they_were(tmp_path):
    """An FB2 book has no such layout, and nothing is put into its results."""
    book = ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><book-title>B</book-title>'
            '</title-info></description><body><section><title><p>One</p></title><p>Text.</p><table><tr><td>a</td></tr></table>'
            '</section></body></FictionBook>')
    (tmp_path / "x.fb2").write_text(book, encoding="utf-8")
    with zipfile.ZipFile(m.convert_file(tmp_path / "x.fb2", tmp_path / "z.docx")) as z:
        xml = z.read("word/document.xml").decode()
    assert "<w:tab/>" not in xml and "w:cols w:num=" not in xml and "landscape" not in xml


def test_lines_of_table_cells_are_drawn_with_few_commands():
    import fb2_pdf
    look = (0.5, "black", "projecting", None, None)
    sides = ("LINEABOVE", "LINEBELOW", "LINEBEFORE", "LINEAFTER")
    found = fb2_pdf.joined_lines([(name, (c, r), (c, r), *look) for r in range(3) for c in range(4) for name in sides])
    assert len(found) == 2 * 3 + 2 * 4  # a line for every row and column, not for every cell
    assert ("LINEABOVE", (0, 1), (3, 1), *look) in found and ("LINEAFTER", (2, 0), (2, 2), *look) in found
    red = (1, "red", "butt", [1, 2], None)
    found = fb2_pdf.joined_lines([("LINEBELOW", (0, 0), (0, 0), *look), ("LINEBELOW", (1, 0), (1, 0), *red),
                                  ("LINEBELOW", (2, 0), (2, 0), *look), ("LINEBEFORE", (0, 0), (0, 1), *look),
                                  ("LINEBEFORE", (0, 3), (0, 3), *look)])
    assert sorted(found, key=repr) == sorted([
        ("LINEBELOW", (0, 0), (0, 0), *look), ("LINEBELOW", (1, 0), (1, 0), *red), ("LINEBELOW", (2, 0), (2, 0), *look),
        ("LINEBEFORE", (0, 0), (0, 1), *look), ("LINEBEFORE", (0, 3), (0, 3), *look)], key=repr)
