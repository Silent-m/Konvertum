"""Links to notes: written in unusual ways in FB2 books, standing in headings or on words of the text, and leading to
notes that an EPUB book keeps in a <span> each."""
import zipfile

import pytest

docx = pytest.importorskip("docx")
from lxml import etree  # noqa: E402

import fb2_to_docx as m  # noqa: E402
from test_book_layouts import FB, epub, read, texts  # noqa: E402
from test_fb2_to_docx import convert, fb2  # noqa: E402

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NOTES = "".join(f'<section id="n{n}"><title><p>{n}</p></title><p>Note {word}.</p></section>'
                for n, word in enumerate(("one", "two", "three"), 1))
HELD = "".join(f'<span id="id{n}"><div class="title1"><p class="p">{n}</p></div><p>Note {word}.</p></span>'
               for n, word in enumerate(("one", "two", "three"), 1))


def footnotes(archive):
    """The texts of the paragraphs with a footnote number, and those of the footnotes."""
    document = etree.fromstring(archive.read("word/document.xml"))
    marked = ["".join(p.itertext()) for p in document.iter(W + "p") if p.find(f".//{W}footnoteReference") is not None]
    if "word/footnotes.xml" not in archive.namelist():
        return marked, []
    notes = etree.fromstring(archive.read("word/footnotes.xml"))
    return marked, [t for t in ("".join(n.itertext()).strip() for n in notes) if t]


def test_links_with_the_name_of_a_file_before_the_place(tmp_path):
    body = ('<section><p>One<a l:href="fb2://1/#n1" type="note">1</a> two<a l:href="book.fb2#n2">2</a> '
            '<a l:href="https://example.org/#n3">web</a></p></section>')
    doc, archive = convert(tmp_path, fb2(body, NOTES))
    assert footnotes(archive)[1] == ["Note one.", "Note two."]
    assert "https://example.org/#n3" in archive.read("word/_rels/document.xml.rels").decode()
    out = m.convert_file(tmp_path / "book.fb2", tmp_path / "book.epub")
    pages = "".join(zipfile.ZipFile(out).read(n).decode() for n in zipfile.ZipFile(out).namelist() if "html" in n)
    assert pages.count('epub:type="noteref"') == 2 and "fb2://" not in pages


def test_a_note_in_a_heading_becomes_a_footnote(tmp_path):
    body = ('<section><title><p>First<a l:href="#n1" type="note">[1]</a></p></title><p>x</p></section>'
            '<section><title><p>Second [<a l:href="#n2" type="note">2</a>]</p></title><p>x</p></section>'
            '<section><title><p>Third</p></title><p>x</p></section>')
    doc, archive = convert(tmp_path, fb2(body, NOTES))
    marked, notes = footnotes(archive)
    assert marked == ["First", "Second []"] and notes == ["Note one.", "Note two."]
    document = etree.fromstring(archive.read("word/document.xml"))
    assert ["".join(link.itertext()) for link in document.iter(W + "hyperlink")] == ["First", "Second", "Third"]


@pytest.mark.parametrize("kind", ["odt", "rtf", "md", "html", "epub", "pdf", "txt"])
def test_words_that_lead_to_a_note_stay(tmp_path, kind):
    src = tmp_path / "book.fb2"
    src.write_text(fb2('<section><p>See <a l:href="#n1" type="note">the letter</a> there.</p></section>', NOTES),
                   encoding="utf-8")
    if kind == "pdf":
        pytest.importorskip("reportlab")
        pdfium = pytest.importorskip("pypdfium2")
    out = m.convert_file(src, tmp_path / f"book.{kind}")
    if kind == "pdf":
        text = "".join(page.get_textpage().get_text_range() for page in pdfium.PdfDocument(str(out)))
    elif kind in ("odt", "epub"):
        with zipfile.ZipFile(out) as zf:
            text = "".join(zf.read(n).decode() for n in zf.namelist() if n.endswith(("content.xml", "html")))
    else:
        text = out.read_text(encoding="utf-8-sig")
    assert "the letter" in text and "Note one." in text


def test_words_that_lead_to_a_footnote_stay_in_word(tmp_path):
    body = '<section><p>See <a l:href="#n1" type="note"><emphasis>the letter</emphasis></a>.</p></section>'
    doc, archive = convert(tmp_path, fb2(body, NOTES))
    assert footnotes(archive) == (["See the letter."], ["Note one."])


@pytest.mark.parametrize("mark, only", [("[1]", True), ("12", True), ("***", True), ("note 3", True), ("Note1", True), ("сна", False), ("a", True),
                                        ("", True), ("[прим. 4]", True), ("Smith", False), ("notebook", False)])
def test_marks_and_words(mark, only):
    link = etree.fromstring("<a/>")
    link.text = mark
    assert m.is_mark(link) is only


@pytest.mark.parametrize("title", ["Сноски", "Notes", ""])
def test_epub_notes_in_a_span_each(tmp_path, title):
    text = ('<p>One<a href="p1.xhtml#id1">[1]</a>, two<a href="p1.xhtml#id2">[2]</a>.</p>'
            '<p>Three<a href="p1.xhtml#id3">[3]</a>.</p>')
    head = f'<div class="title"><p>{title}</p></div>' if title else ""
    body = read(epub(tmp_path / "a.epub", [text, head + HELD]))
    assert [a.get("type") for a in body.iter(FB + "a")] == ["note"] * 3
    assert len(texts(body, "p")) == 2  # neither the notes nor their title are left in the text
    notes = etree.parse(str(tmp_path / "out.fb2")).getroot().findall(FB + "body")[1]
    assert [texts(s, "p") for s in notes.iter(FB + "section")] == [
        ["1", "Note one."], ["2", "Note two."], ["3", "Note three."]]


def test_a_number_that_leads_to_a_chapter_in_a_span_is_no_note(tmp_path):
    chapter = '<span id="{0}"><div class="title1"><p>{1}</p></div><p>Chapter text {1}.</p></span>'
    body = read(epub(tmp_path / "a.epub", [
        '<p><a href="p1.xhtml#c1">1</a></p><p>See chapter <a href="p2.xhtml#c2">2</a> for more.</p>',
        chapter.format("c1", 1), chapter.format("c2", 2)]))
    assert [a.get("type") for a in body.iter(FB + "a")] == [None, None]
    ids = {el.get("id") for el in body.iter() if el.get("id")}
    assert all(a.get("{http://www.w3.org/1999/xlink}href")[1:] in ids for a in body.iter(FB + "a"))
    assert "Chapter text 1." in texts(body, "p") and "Chapter text 2." in texts(body, "p")


def test_words_that_lead_to_a_note_of_an_epub_stay(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<p>See <a class="noteref" href="#f1">the letter</a> and<a class="noteref" href="#f2">2</a>.</p>'
        '<div class="footnote" id="f1" role="doc-footnote"><p>Note one.</p></div>'
        '<div class="footnote" id="f2" role="doc-footnote"><p>Note two.</p></div>']))
    assert texts(body, "p")[0] == "See the letter[1] and[2]."


@pytest.mark.parametrize("kind", ["md", "html", "epub", "docx", "odt", "rtf", "txt"])
def test_notes_come_back_when_their_number_begins_a_line(tmp_path, kind):
    body = ('<section><title><p>One</p></title><p>First<a l:href="#n1" type="note">[1]</a> line.</p>'
            '<p><a l:href="#n2" type="note">[2]</a> A line after its number.</p><p>Last<a l:href="#n3" type="note">[3]</a></p></section>')
    src = tmp_path / "book.fb2"
    src.write_text(fb2(body, NOTES), encoding="utf-8")
    back = m.convert_file(m.convert_file(src, tmp_path / f"there.{kind}"), tmp_path / "back.fb2")
    main, notes = etree.parse(str(back)).getroot().findall(FB + "body")
    assert [t for t in texts(notes, "p") if t.startswith("Note ")] == ["Note one.", "Note two.", "Note three."]
    assert "[2] A line after its number." in texts(main, "p")
