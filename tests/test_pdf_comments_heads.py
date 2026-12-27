"""PDF files show the comments of a document as notes, and its headers and footers on the pages."""
import base64
import ctypes
import io
import re
import sys
from pathlib import Path

import pytest

pytest.importorskip("reportlab")
pdfium = pytest.importorskip("pypdfium2")
sys.path.insert(0, str(Path(__file__).parent.parent))
import pypdfium2.raw as raw  # noqa: E402
from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from lxml import etree  # noqa: E402
from PIL import Image  # noqa: E402

import book_extras  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_pdf  # noqa: E402
import fb2_to_docx as m  # noqa: E402

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
PLAIN = {"toc": False, "title_page": False}


def field(p, name):
    p._p.append(parse_xml(f'<w:fldSimple {NS} w:instr=" {name} "><w:r><w:t>1</w:t></w:r></w:fldSimple>'))


def document(pages=1):
    doc = Document()
    for n in range(pages):
        p = doc.add_paragraph(f"Text of page {n + 1}.")
        if n < pages - 1:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
            for _ in range(45):
                doc.add_paragraph("filling")
    return doc, p


def convert(doc, tmp_path, by="docx", **options):
    """The PDF of doc, by way of the format by, and the messages."""
    report, src = [], tmp_path / "x.docx"
    doc.save(src)
    if by != "docx":
        m.convert_file(src, tmp_path / f"y.{by}", report=[])
        src = tmp_path / f"y.{by}"
    m.convert_file(src, tmp_path / "x.pdf", options=m.Options(**{**PLAIN, **options}), report=report)
    return pdfium.PdfDocument(tmp_path / "x.pdf"), report


def value(annot, key):
    size = raw.FPDFAnnot_GetStringValue(annot, key, None, 0)
    data = ctypes.create_string_buffer(size)
    raw.FPDFAnnot_GetStringValue(annot, key, ctypes.cast(data, ctypes.POINTER(raw.FPDF_WCHAR)), size)
    return data.raw.decode("utf-16-le").rstrip("\0")


def notes(pdf):
    """[(page, author, text, (left, bottom, right, top))] of the notes in the file."""
    found = []
    for n, page in enumerate(pdf):
        for k in range(raw.FPDFPage_GetAnnotCount(page)):
            annot = raw.FPDFPage_GetAnnot(page, k)
            if raw.FPDFAnnot_GetSubtype(annot) == raw.FPDF_ANNOT_TEXT:
                rect = raw.FS_RECTF()
                raw.FPDFAnnot_GetRect(annot, rect)
                found.append((n + 1, value(annot, b"T"), value(annot, b"Contents"), (rect.left, rect.bottom, rect.right, rect.top)))
    return found


def lines(pdf, share=(0, 1)):
    """The text of each page between two heights, given as parts of the page."""
    out = []
    for page in pdf:
        high = page.get_height()
        text = page.get_textpage().get_text_bounded(bottom=high * share[0], top=high * share[1])
        out.append(re.sub(r"\s+", " ", text).strip())
    return out


def top(pdf):
    return lines(pdf, (0.94, 1))


def foot(pdf):
    return lines(pdf, (0, 0.065))


@pytest.mark.parametrize("by", ("docx", "odt", "rtf"))
def test_comments_become_notes(tmp_path, by):
    doc, p = document()
    doc.add_comment(p.add_run("a place"), text="First line\nВторая (строка) \\", author="Анна Other", initials="AO")
    p.add_run(", and an end.")
    table = doc.add_table(1, 1)
    doc.add_comment(table.cell(0, 0).paragraphs[0].add_run("cell"), text="In a cell", author="B", initials="B")
    doc.add_comment(doc.add_heading("Chapter", 1).runs[0], text="On a heading", author="B", initials="B")
    pdf, report = convert(doc, tmp_path, by, toc=True)
    found = sorted(notes(pdf), key=lambda note: note[2])
    assert [(author, re.sub(r"[\r\n]+", "|", text)) for _, author, text, _ in found] == [
        ("Анна Other", "First line|Вторая (строка) \\"), ("B", "In a cell"), ("B", "On a heading")]
    assert not report
    assert re.search("a place ?, and an end.", lines(pdf)[0])
    # The sign stands after the words it belongs to and covers no letter.
    page, (left, bottom, right, up) = pdf[0], found[0][3]
    text = page.get_textpage()
    boxes = [text.get_charbox(n) for n in range(text.count_chars()) if text.get_text_range(n, 1).strip()]
    assert not any(a < right - 0.1 and c > left + 0.1 and b < up and d > bottom for a, b, c, d in boxes)
    assert 5 < right - left < 15


def test_long_paragraph_and_comment_at_a_line_end(tmp_path):
    doc = Document()
    for n in range(40):  # wherever the comment falls, the comma after it does not start a line
        p = doc.add_paragraph("word " * 14 + "x" * n)
        doc.add_comment(p.add_run("end"), text=f"Note {n}", author="A", initials="A")
        p.add_run(", more words follow here to fill the next line of it.")
    huge = doc.add_paragraph("many words " * 2000)
    doc.add_comment(huge.add_run("last"), text="Huge", author="A", initials="A")
    pdf, report = convert(doc, tmp_path)
    assert len(notes(pdf)) == 41 and not report
    for page in pdf:
        assert not re.search(r"^\s*,", page.get_textpage().get_text_bounded(), re.M)


def test_comment_in_text_from_right_to_left(tmp_path):
    doc = Document()
    p = doc.add_paragraph("שלום לכולם ")
    doc.add_comment(p.add_run("ספר"), text="הערה", author="A", initials="A")
    p.add_run(" טוב מאוד")
    pdf, _ = convert(doc, tmp_path)
    assert [note[2] for note in notes(pdf)] == ["הערה"]


def test_first_odd_and_even_pages(tmp_path):
    doc, _ = document(4)
    doc.settings.odd_and_even_pages_header_footer = True
    section = doc.sections[0]
    section.different_first_page_header_footer = True
    section.first_page_header.paragraphs[0].text = "first head"
    section.header.paragraphs[0].text = "odd head\t\tright"
    section.even_page_header.paragraphs[0].text = "even head"
    section.even_page_footer.paragraphs[0].text = "even foot"
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("Page ")
    field(p, "PAGE")
    p.add_run(" of ")
    field(p, "NUMPAGES")
    for toc in (False, True):
        pdf, report = convert(doc, tmp_path, toc=toc)
        count = len(pdf)
        assert count >= 4 and not report
        assert top(pdf)[:4] == ["first head", "even head", "odd head right", "even head"]
        assert foot(pdf)[:4] == ["", "even foot", f"Page 3 of {count}", "even foot"]  # no numbers but the document's own


@pytest.mark.parametrize("by", ("odt", "rtf"))
def test_headers_of_other_documents(tmp_path, by):
    doc, _ = document()
    doc.sections[0].header.paragraphs[0].text = "running head"
    pdf, _ = convert(doc, tmp_path, by)
    assert top(pdf)[0] == "running head"


def test_page_numbers_of_the_program_stay_under_a_footer(tmp_path):
    doc, _ = document()
    doc.sections[0].footer.paragraphs[0].text = "A company"
    pdf, _ = convert(doc, tmp_path)
    assert foot(pdf)[0] == "A company 1"


def test_tall_header_moves_the_text_down(tmp_path, monkeypatch):
    doc, _ = document()
    head = doc.sections[0].header
    head.paragraphs[0].text = "line 1"
    for n in range(2, 8):
        head.add_paragraph(f"line {n}")
    pdf, report = convert(doc, tmp_path)
    assert not report
    text = pdf[0].get_textpage()
    start = {words: text.get_charbox(text.search(words).get_next()[0]) for words in ("line 1", "line 7", "Text of page")}
    assert start["line 1"][1] > start["line 7"][3] and start["line 7"][1] > start["Text of page"][3]
    head.add_paragraph("very long " * 3000)
    for paper, size in (("a4", 11), ("a5", 24)):
        pdf, report = convert(doc, tmp_path, paper=paper, font_size=size)
        assert report == [fb2_pdf.HEAD_CUT] and "Text of page 1" in " ".join(lines(pdf))
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(report[0]).startswith("Колонтитул")


def test_long_parts_of_a_header_do_not_cover_each_other(tmp_path):
    doc, _ = document()
    left, right = "long left title " * 5, "long right title " * 5
    doc.sections[0].header.paragraphs[0].text = f"{left}\t{right}"
    pdf, _ = convert(doc, tmp_path)
    assert " ".join(top(pdf)[0].split()) == f"{left}{right}".strip()


def test_cover_has_no_header(tmp_path):
    data = io.BytesIO()
    Image.new("RGB", (60, 80), "red").save(data, "PNG")
    root = etree.fromstring(
        '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">'
        '<description><title-info><book-title>B</book-title><coverpage><image l:href="#c"/></coverpage></title-info>'
        '</description><body><section><p>Text.</p></section></body>'
        f'<binary id="c" content-type="image/png">{base64.b64encode(data.getvalue()).decode()}</binary></FictionBook>')
    more = book_extras.Extras()
    more.head("header", "default", [("", ["usual"])])
    more.head("header", "first", [("", ["opening"])])
    more.comment("A", "", ["its place was lost"])
    more.attach(root)
    warnings = fb2_pdf.write_pdf(root, tmp_path / "b.pdf", m.Options())
    assert top(pdfium.PdfDocument(tmp_path / "b.pdf")) == ["", "opening"]
    assert any("1 comment(s)" in line for line in warnings)


@pytest.mark.parametrize("heads, told", [
    (["One", "Two"], True), (["One", None], False), (["One", "One"], False), (["", "Two"], False), (["One", ""], False),
    ([None, "Two", "Three"], True)])
def test_parts_of_a_document_with_different_headers(tmp_path, monkeypatch, heads, told):
    """Every page has the headers of the first part that has any, and a message says when there are others."""
    doc = Document()
    for n, text in enumerate(heads):
        section = doc.add_section() if n else doc.sections[0]
        if text is not None:
            section.header.is_linked_to_previous = False
            section.header.paragraphs[0].text = text
        doc.add_paragraph(f"Text {n}.")
    pdf, report = convert(doc, tmp_path)
    assert set(top(pdf)) == {next(text for text in heads if text)}
    assert len(report) == told
    if told:
        assert "different headers or footers" in report[0]
        monkeypatch.setattr(fb2_i18n, "language", "ru")
        assert "колонтитулы" in fb2_i18n.message(report[0])


def test_several_comments_on_the_same_words_and_in_a_nested_table(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    first, second = p.add_run("Alpha beta"), p.add_run(" gamma")
    for n in range(5):
        doc.add_comment(first, text=f"note {n}", author="A")
    doc.add_comment([first, second], text="overlapping", author="B")
    inner = doc.add_table(1, 2).cell(0, 0).add_table(1, 2)
    doc.add_comment(inner.cell(0, 1).paragraphs[0].add_run("deep"), text="nested", author="C")
    runs = [doc.add_paragraph().add_run(text) for text in ("start", "end")]
    doc.add_comment(runs, text="two paragraphs", author="D")
    long = doc.add_paragraph()
    for n in range(100):
        doc.add_comment(long.add_run(f"word{n} "), text=f"many {n}", author="E")
    pdf, report = convert(doc, tmp_path)
    found = notes(pdf)
    assert sorted(note[2] for note in found) == sorted(
        [f"note {n}" for n in range(5)] + ["overlapping", "nested", "two paragraphs"] + [f"many {n}" for n in range(100)])
    assert len({(page, box) for page, _, _, box in found}) == len(found) and not report  # none covers another one
    assert all(0 <= box[0] and box[2] <= pdf[0].get_width() for _, _, _, box in found)
