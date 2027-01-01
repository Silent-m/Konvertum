"""Choices of what goes into the result: headers and footers, comments, pages of a PDF file, and where the notes stand."""
import io
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("reportlab")
pdfium = pytest.importorskip("pypdfium2")
sys.path.insert(0, str(Path(__file__).parent.parent))
sys.path.insert(0, str(Path(__file__).parent))
from docx import Document  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from reportlab.pdfgen import canvas  # noqa: E402

import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import pdf_pages  # noqa: E402
from test_kept_looks import noted  # noqa: E402

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
WAYS = ["docx", "odt", "rtf"]
BOOK = """<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"><body>
<section><title><p>One</p></title><p>Words<a l:href="#n1" type="note">[1]</a> here.</p></section>
<section><title><p>Two</p></title><p>More<a l:href="#n2" type="note">[2]</a> there.</p></section></body>
<body name="notes"><title><p>Notes</p></title><section id="n1"><title><p>1</p></title><p>First note.</p></section>
<section id="n2"><title><p>2</p></title><p>Second note.</p></section></body></FictionBook>"""


def convert(src, out, **options):
    report = []
    m.convert_file(src, out, options=m.Options(**options), report=report)
    return report


def source(path, way):
    """The Word file path, or the same as an RTF file where the result is to be a Word file."""
    return path if way != "docx" else m.convert_file(path, path.with_suffix(".rtf"), report=[])


def pages_of(path):
    with pdfium.PdfDocument(path) as pdf:
        return [page.get_textpage().get_text_range() for page in pdf]


def parts(path, *names):
    """The XML of the parts of a Word file whose names contain one of these."""
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode() for n in z.namelist() if any(name in n for name in names))


def as_word(path, folder):
    return path if path.suffix == ".docx" else m.convert_file(path, folder / "again.docx", report=[])


@pytest.fixture
def office(tmp_path):
    """A Word file with a header, a page number, a comment and a landscape part."""
    doc = Document()
    par = doc.add_paragraph("Plain words.")
    doc.add_comment(par.runs, text="A remark.", author="Ann")
    section = doc.sections[0]
    section.header.paragraphs[0].text = "Secret header"
    section.footer.paragraphs[0]._p.append(parse_xml(f'<w:fldSimple {NS} w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'))
    section._sectPr.append(parse_xml(f'<w:pgNumType {NS} w:start="77"/>'))
    wide = doc.add_section()
    wide.page_width, wide.page_height = wide.page_height, wide.page_width
    doc.add_paragraph("Wide words.")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


# ---------- headers, footers, comments ----------
@pytest.mark.parametrize("way", WAYS)
def test_headers_and_footers_are_left_out(office, tmp_path, way):
    for kind in {"odt", "rtf", "docx"} - {way}:
        src = m.convert_file(office, tmp_path / f"s.{kind}", report=[]) if kind != "docx" else office
        out = tmp_path / f"r.{way}"
        convert(src, out, headers=False)
        doc = as_word(out, tmp_path)
        found = parts(doc, "word/header", "word/footer", "word/document")
        assert "Secret" not in found and "PAGE" not in found and "77" not in parts(doc, "word/document").split("<w:sectPr")[-1]
        assert [s.page_width > s.page_height for s in Document(str(doc)).sections] == [False, True]  # the paper stays
        assert "A remark." in parts(doc, "word/comments")
        convert(src, out)
        assert "Secret header" in parts(as_word(out, tmp_path), "word/header")


@pytest.mark.parametrize("way", WAYS)
def test_comments_are_left_out(office, tmp_path, way):
    out = tmp_path / f"r.{way}"
    assert convert(source(office, way), out, comments=False) == []
    found = parts(as_word(out, tmp_path), "word/")
    assert "remark" not in found and "commentR" not in found and "Plain words." in found and "Secret header" in found


def test_pdf_without_headers_and_comments(office, tmp_path):
    out = tmp_path / "r.pdf"
    convert(office, out)
    assert "Secret header" in pages_of(out)[0] and "77" in pages_of(out)[0] and b"A remark" in annotations(out)
    convert(office, out, headers=False, comments=False)
    assert [page.split() for page in pages_of(out)] == [["Plain", "words."], ["Wide", "words."]] and not annotations(out)


def annotations(path):
    import pypdfium2.raw as raw
    with pdfium.PdfDocument(path) as pdf:
        kinds = [raw.FPDFAnnot_GetSubtype(raw.FPDFPage_GetAnnot(page, n)) for page in pdf for n in range(raw.FPDFPage_GetAnnotCount(page))]
    return b"A remark" if raw.FPDF_ANNOT_TEXT in kinds else b""


def test_no_message_about_what_was_to_be_left_out(office, tmp_path):
    assert any("comment" in text for text in convert(office, tmp_path / "r.epub"))
    assert convert(office, tmp_path / "r.epub", comments=False) == []


def test_a_book_as_pdf_without_page_numbers(tmp_path):
    (tmp_path / "b.fb2").write_text(BOOK, encoding="utf-8")
    convert(tmp_path / "b.fb2", tmp_path / "b.pdf", toc=False)
    assert pages_of(tmp_path / "b.pdf")[0].split()[-1] == "1"
    convert(tmp_path / "b.fb2", tmp_path / "b.pdf", toc=False, headers=False)
    assert pages_of(tmp_path / "b.pdf")[0].split()[-1] == "note."


# ---------- notes ----------
def kinds(path):
    """(how many footnotes, how many endnotes) the text of a Word file refers to."""
    text = parts(path, "word/document")
    return len(re.findall("<w:footnoteReference", text)), len(re.findall("<w:endnoteReference", text))


@pytest.mark.parametrize("way", WAYS)
@pytest.mark.parametrize("notes, expected", [("document", (1, 6)), ("page", (7, 0)), ("end", (0, 7))])
def test_notes_of_a_document(tmp_path, way, notes, expected):
    out = tmp_path / f"r.{way}"
    convert(source(noted(tmp_path / "a.docx", True, True), way), out, notes=notes)
    doc = as_word(out, tmp_path)
    assert kinds(doc) == expected
    if notes == "end":
        settings = parts(doc, "word/settings")
        assert "sectEnd" not in settings and "numRestart" not in parts(doc, "word/document")
        assert Document(str(doc)).settings.element.find(qn("w:endnotePr") + "/" + qn("w:numFmt")).get(qn("w:val")) == "decimal"
    assert "*" in parts(doc, "word/footnotes", "word/endnotes")  # a mark typed by hand stays


@pytest.mark.parametrize("way", WAYS)
@pytest.mark.parametrize("notes, expected", [("document", (2, 0)), ("page", (2, 0)), ("end", (0, 2))])
def test_notes_of_a_book(tmp_path, way, notes, expected):
    (tmp_path / "b.fb2").write_text(BOOK, encoding="utf-8")
    convert(tmp_path / "b.fb2", tmp_path / f"b.{way}", notes=notes)
    assert kinds(as_word(tmp_path / f"b.{way}", tmp_path)) == expected


def test_notes_in_a_pdf_file(tmp_path):
    (tmp_path / "b.fb2").write_text(BOOK, encoding="utf-8")
    for notes in ("page", "end"):
        convert(tmp_path / "b.fb2", tmp_path / f"{notes}.pdf", notes=notes, page_breaks=1, toc=False)
    at_foot, at_end = pages_of(tmp_path / "page.pdf"), pages_of(tmp_path / "end.pdf")
    assert ["First note." in page for page in at_foot] == [True, False] and "Second note." in at_foot[1]
    assert not any("note." in page for page in at_end[:-1]) and re.search(r"1\s+First note\.\s+2\s+Second note\.", at_end[-1])
    src = noted(tmp_path / "a.docx", True, True)
    convert(src, tmp_path / "a.pdf", notes="end")
    assert re.findall(r"^\s*(\d|\*)\s*(?:End|Starred)", "\n".join(pages_of(tmp_path / "a.pdf")), re.M) == list("12*3456")
    convert(src, tmp_path / "a.pdf", notes="page")
    assert ["End 3-2." in page for page in pages_of(tmp_path / "a.pdf")] == [False, False, True]


@pytest.mark.parametrize("way", ["fb2", "epub", "html", "md", "txt"])
def test_other_formats_do_not_change(office, tmp_path, way):
    src = noted(tmp_path / "n.docx", True, True)
    convert(src, tmp_path / f"a.{way}")
    convert(src, tmp_path / f"b.{way}", notes="end", headers=False, comments=False)
    first, second = ((tmp_path / f"{name}.{way}").read_bytes() for name in "ab")
    if way == "epub":
        first, second = ([z.read(n) for n in z.namelist() if n.endswith("html")] for z in map(
            lambda data: zipfile.ZipFile(io.BytesIO(data)), (first, second)))
    assert re.sub(rb"<id>.*?</id>", b"", first) == re.sub(rb"<id>.*?</id>", b"", second) if way != "epub" else first == second


# ---------- pages of a PDF file ----------
WORDS = ["apple", "birch", "cedar", "daisy", "elder", "fern", "grape", "holly", "iris", "jasmine", "kale", "lemon"]


@pytest.fixture
def manual(tmp_path):
    """Twelve pages with bookmarks; page 3 has links to pages 5 and 9."""
    c = canvas.Canvas(str(tmp_path / "manual.pdf"))
    for n, word in enumerate(WORDS, 1):
        c.bookmarkPage(f"p{n}")
        c.addOutlineEntry(f"Chapter {word}", f"p{n}", 0)
        c.setFont("Helvetica-Bold", 20)
        c.drawString(72, 760, f"Chapter {word}")
        c.setFont("Helvetica", 11)
        for line in range(6):
            c.drawString(72, 720 - 14 * line, f"The {word} grows in the garden, and this is line {line} about it, long enough")
        if n == 3:
            for to, y in ((5, 600), (9, 580)):
                c.drawString(72, y, f"See the {WORDS[to - 1]} page")
                c.linkRect("", f"p{to}", (72, y - 3, 200, y + 10), relative=0)
        c.showPage()
    c.save()
    return tmp_path / "manual.pdf"


def chapters(path):
    return re.findall(r"<title>\s*<p>Chapter (\w+)", path.read_text(encoding="utf-8"))


@pytest.mark.parametrize("pages, expected", [
    ("", range(1, 13)), ("all", range(1, 13)), ("3-5", (3, 4, 5)), ("10-", (10, 11, 12)), ("2, 7; 4–5 ,2", (2, 4, 5, 7)), ("1-12", range(1, 13))])
def test_only_these_pages(manual, tmp_path, pages, expected):
    convert(manual, tmp_path / "r.fb2", pdf_pages=pages)
    assert chapters(tmp_path / "r.fb2") == [WORDS[n - 1] for n in expected]


def test_a_link_to_a_page_left_out_becomes_text(manual, tmp_path):
    convert(manual, tmp_path / "r.fb2", pdf_pages="3-6")
    text = (tmp_path / "r.fb2").read_text(encoding="utf-8")
    assert re.search(r"<a [^>]*>See the elder page</a>", text) and "See the iris page" in text
    assert not re.search(r"<a [^>]*>See the iris page", text) and len(re.findall("<a ", text)) == 1


@pytest.mark.parametrize("pages, english, russian", [
    ("20-5", "Did you mean 5-20?", "Может быть, нужны страницы 5-20?"), ("0", "no page 0", "Страницы 0 нет"),
    ("two", 'understood: "two"', "«two»"), ("1,,2", "understood", "понять"), ("-5", "understood", "понять"), ("٣", "understood", "понять")])
def test_wrong_pages(monkeypatch, pages, english, russian):
    with pytest.raises(ValueError, match=re.escape(english)) as wrong:
        m.Options(pdf_pages=pages)
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert russian in fb2_i18n.message(str(wrong.value))


def test_pages_that_the_file_does_not_have(manual, tmp_path, monkeypatch):
    with pytest.raises(m.ConversionError, match=r"has 12 page\(s\)\. It has no page\(s\) 13-20, 30\.") as wrong:
        convert(manual, tmp_path / "r.fb2", pdf_pages="5-20, 30")
    assert not (tmp_path / "r.fb2").exists()
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "нет указанных страниц (13-20, 30). Всего страниц в нём: 12." in fb2_i18n.message(str(wrong.value))


def test_messages_name_the_pages_of_the_file(manual):
    from pdf_to_fb2 import PdfReader
    reader = PdfReader("x.pdf", manual.read_bytes(), pages="4, 9-10")
    reader.letters = 1
    reader.crowded, reader.drawn_pages, reader.drawn_parts = [2, 3], [0], {2}
    for name in ("marked", "marked_breaks", "dropped", "margins", "contents"):
        setattr(reader, name, 0)
    text = "\n".join(reader.warnings())
    assert "may be missing: 9, 10." in text and "kept as pictures: 4." in text and "kept as pictures: 10." in text


def test_command_line(manual, office, tmp_path):
    def run(*args):
        return subprocess.run([sys.executable, str(Path(m.__file__)), *map(str, args)], capture_output=True, text=True)
    assert run("--pdf-pages", "5", manual, tmp_path / "r.fb2").returncode == 0 and chapters(tmp_path / "r.fb2") == ["elder"]
    for wrong in ((manual, manual, "-o", tmp_path / "x"), (office, tmp_path / "x.pdf"), (tmp_path,)):
        found = run("--pdf-pages", "5", *wrong)
        assert found.returncode == 2 and "one PDF file" in found.stderr
    assert "Did you mean 5-20?" in run("--pdf-pages", "20-5", manual).stderr
    assert run("--no-headers", "--no-comments", "--notes", "end", office, tmp_path / "r.odt").returncode == 0
    assert not re.search("Secret|remark", parts(tmp_path / "r.odt", ".xml"))


def test_ranges_and_short_text():
    assert pdf_pages.ranges(" 1, 3 , 10 - 15;20-") == [(1, 1), (3, 3), (10, 15), (20, None)]


def test_headers_of_a_pdf_file(tmp_path):
    c = canvas.Canvas(str(tmp_path / "h.pdf"))
    for n, word in enumerate(WORDS, 1):
        c.setFont("Helvetica", 11)
        c.drawString(72, 810, "The garden guide")
        c.drawCentredString(297, 30, str(n + 40))
        for line in range(20):
            c.drawString(72, 740 - 14 * line, f"The {word} grows in the garden, and this is line {line} about it, long enough")
        c.showPage()
    c.save()
    convert(tmp_path / "h.pdf", tmp_path / "a.docx", pdf_pages="6-10")
    found = parts(tmp_path / "a.docx", "word/header", "word/footer")
    assert "The garden guide" in found and "PAGE" in found and 'w:start="46"' in parts(tmp_path / "a.docx", "word/document")
    notes = convert(tmp_path / "h.pdf", tmp_path / "b.docx", pdf_pages="6-10", headers=False)
    assert "The garden guide" not in parts(tmp_path / "b.docx", "word/") and not any("headers" in text for text in notes)
    assert len(Document(str(tmp_path / "b.docx")).sections) == 1


def test_headers_and_notes_of_an_old_word_file(tmp_path):
    src = Path(__file__).parent / "word97-heads.doc"
    convert(src, tmp_path / "a.docx")
    convert(src, tmp_path / "b.docx", headers=False)
    assert "<w:t" in parts(tmp_path / "a.docx", "word/header") and not parts(tmp_path / "b.docx", "word/header", "word/footer")
