"""Documents come out as they are: no lines are added at their start, their headings, page numbers and paper stay."""
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

HERE = Path(__file__).resolve().parent
BOOK = ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><author><first-name>Anna</first-name>'
        "<last-name>Smith</last-name></author><book-title>A book</book-title><lang>en</lang></title-info></description><body>{}</body>"
        "</FictionBook>")
CHAPTER = "<section><title><p>Chapter {}</p></title><p>Text.</p></section>"
PLAIN_LETTER = ["Paris, 30 December", "Dear Mr Brown,", "Thank you.", "Anna Smith"]


def convert(src, fmt, **options):
    return m.convert_file(src, src.with_name(f"result.{fmt}"), options=m.Options(**options), report=[])


def written(path, text):
    path.write_text(text, encoding="utf-8")
    return path


def words(path):
    """The lines of text that a reader sees in the file."""
    if path.suffix == ".pdf":
        pdfium = pytest.importorskip("pypdfium2")
        text = "\n".join(page.get_textpage().get_text_range() for page in pdfium.PdfDocument(path))
    elif path.suffix == ".docx":
        text = "\n".join(p.text for p in Document(path).paragraphs)
    elif path.suffix == ".html":
        text = re.sub(r"<[^>]*>", "\n", path.read_text(encoding="utf-8").split("<body>")[1])
    else:
        text = path.read_text(encoding="utf-8-sig")
    return [line.strip() for line in text.splitlines() if line.strip()]


@pytest.fixture
def letter(tmp_path):
    doc = Document()
    doc.core_properties.author, doc.core_properties.title = "Anna Smith", "Invoice template"
    doc.sections[0].page_width, doc.sections[0].page_height = Cm(21.59), Cm(27.94)
    doc.sections[0].left_margin = Cm(3)
    for line in PLAIN_LETTER:
        doc.add_paragraph(line)
    doc.save(tmp_path / "letter.docx")
    return tmp_path / "letter.docx"


# ---------- the lines at the start ----------
@pytest.mark.parametrize("fmt", ["pdf", "md", "html", "txt"])
def test_nothing_is_added_to_a_letter(letter, fmt):
    assert words(convert(letter, fmt)) == PLAIN_LETTER


@pytest.mark.parametrize("by", ["odt", "rtf"])
def test_nothing_is_added_to_the_letter_in_other_formats(letter, by):
    assert words(convert(m.convert_file(letter, letter.with_name(f"b.{by}")), "docx")) == PLAIN_LETTER


def test_the_details_of_a_document_stay_in_the_details_of_the_result(letter):
    assert "<title>Invoice template</title>" in convert(letter, "html").read_text(encoding="utf-8")
    assert b"Anna Smith" in zipfile.ZipFile(convert(letter, "epub")).read("OEBPS/content.opf")


@pytest.mark.parametrize("fmt", ["docx", "pdf", "md", "html"])
def test_nothing_is_added_to_a_text_file(tmp_path, fmt):
    src = written(tmp_path / "note.txt", "Shopping:\n\nmilk and bread.\n\nCall Peter tomorrow.\n")
    found = ["Shopping:", "milk and bread.", "Call Peter tomorrow."] + ["1"] * (fmt == "pdf")  # the number of the page
    assert words(convert(src, fmt)) == found


@pytest.mark.parametrize("title_page", [True, False])
@pytest.mark.parametrize("text, wanted", [
    ("The Sea\n\nby John Brown\n\n\nIt was a quiet day.\n\nThe end of it was not.\n",
     ["The Sea", "by John Brown", "It was a quiet day.", "The end of it was not."]),
    ("John Brown\nThe Sea\n\n\nIt was a quiet day.\n\nThe end of it was not.\n\nReally.\n",
     ["John Brown", "The Sea", "It was a quiet day.", "The end of it was not.", "Really."]),
    ("Title: The Sea\nAuthor: John Brown\nLanguage: English\n\n\nIt was a quiet day.\n\nThe end.\n",
     ["Title: The Sea", "Author: John Brown", "Language: English", "It was a quiet day.", "The end."])])
def test_title_and_author_of_a_text_file_stay_in_it(tmp_path, text, wanted, title_page):
    src = written(tmp_path / "sea.txt", text)
    found = words(convert(src, "html", title_page=title_page))
    assert " ".join(found) == " ".join(wanted)


@pytest.mark.parametrize("title_page", [True, False])
def test_title_and_author_of_a_web_page_stay_in_it(tmp_path, title_page):
    src = written(tmp_path / "page.html", "<html><head><title>Radiometers - my site</title></head><body><h1>Radiometers</h1>"
                                          "<p>John Brown</p><h2>Principle</h2><p>One.</p><h2>Use</h2><p>Two.</p></body></html>")
    assert words(convert(src, "md", title_page=title_page)) == ["# Radiometers", "John Brown", "## Principle", "One.", "## Use", "Two."]


def test_title_block_with_an_abstract_stays(tmp_path):
    src = written(tmp_path / "p.html", '<body><header><h1 class="title">The Sea</h1><p class="author">John Brown</p><div class="abstract">'
                                       '<div class="abstract-title">Abstract</div><p>About it.</p></div></header><p>Text.</p></body>')
    assert words(convert(src, "md")) == ["# The Sea", "John Brown", "Abstract", "About it.", "Text."]


def test_authors_under_the_title_of_a_word_file_stay(tmp_path):
    doc = Document()
    doc.core_properties.author = "John Brown"
    doc.add_heading("Report", 0)
    doc.add_paragraph("John Brown").alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("Text.")
    doc.save(tmp_path / "a.docx")
    for src in (tmp_path / "a.docx", *(m.convert_file(tmp_path / "a.docx", tmp_path / f"b.{by}") for by in ("odt", "rtf"))):
        assert words(convert(src, "md", title_page=False)) == ["# Report", "John Brown", "Text."]


def test_an_e_book_still_gets_its_title_page(tmp_path):
    src = written(tmp_path / "book.fb2", BOOK.format("<section><p>Text.</p></section>"))
    assert words(convert(src, "md")) == ["# A book", "**Anna Smith**", "Text."]
    epub = m.convert_file(src, tmp_path / "book.epub")
    assert words(convert(epub, "txt"))[0] == "A book"
    assert words(convert(src, "md", title_page=False)) == ["Text."]


# ---------- the table of contents ----------
@pytest.mark.parametrize("fmt", ["docx", "pdf", "html", "md"])
@pytest.mark.parametrize("count", [2, 3])
def test_contents_of_a_book_from_three_headings_on(tmp_path, fmt, count):
    chapters = "".join(CHAPTER.format(n) for n in range(count))
    src = written(tmp_path / "book.fb2", BOOK.format(chapters))
    assert ("Contents" in " ".join(words(convert(src, fmt)))) == (count == 3)
    assert "Contents" not in " ".join(words(convert(src, fmt, toc=False)))


@pytest.mark.parametrize("fmt", ["docx", "pdf", "html", "odt"])
@pytest.mark.parametrize("count", [3, 40])
def test_a_document_without_contents_gets_none(tmp_path, fmt, count):
    text = "".join(f"## Chapter {n}\n\nText.\n\n" for n in range(count))
    for name in ("note.md", "note.txt"):
        src = written(tmp_path / name, text)
        if fmt == "odt":
            src = m.convert_file(src, tmp_path / "note.odt")  # a file of a word processor
            assert "Contents" not in " ".join(words(convert(src, "docx")))
        else:
            assert "Contents" not in " ".join(words(convert(src, fmt)))


@pytest.mark.parametrize("fmt", ["docx", "pdf", "html", "odt"])
def test_contents_always_or_never_as_chosen(tmp_path, fmt):
    for name, text in (("note.md", "## Chapter 1\n\nText.\n\n## Chapter 2\n\nText.\n"), ("book.fb2", BOOK.format(CHAPTER.format(1)))):
        src = written(tmp_path / name, text)
        if fmt == "odt":
            src = m.convert_file(src, tmp_path / "note.odt", options=m.Options(contents="never"))
        assert "Contents" in " ".join(words(convert(src, "docx" if fmt == "odt" else fmt, contents="always")))
    src = written(tmp_path / "book.fb2", BOOK.format("".join(CHAPTER.format(n) for n in range(5))))
    assert "Contents" not in " ".join(words(convert(src, "docx" if fmt == "odt" else fmt, contents="never")))
    src = written(tmp_path / "plain.md", "Text without any heading.\n\nMore text.\n")
    assert "Contents" not in " ".join(words(convert(src, "docx" if fmt == "odt" else fmt, contents="always")))
    with pytest.raises(ValueError):
        m.Options(contents="sometimes")


def test_a_document_with_contents_of_its_own_keeps_them(tmp_path):
    items = "".join(f'<li><a href="#c{n}">Chapter {n}</a></li>' for n in (1, 2))
    text = "".join(f'<h2 id="c{n}">Chapter {n}</h2><p>Text.</p>' for n in (1, 2))
    src = written(tmp_path / "page.html", f"<body><h2>Contents</h2><ul>{items}</ul>{text}</body>")
    assert "Contents" in " ".join(words(convert(src, "docx")))
    assert "Contents" not in " ".join(words(convert(src, "docx", toc=False)))


def test_contents_stand_after_the_title_of_a_document(tmp_path):
    items = "".join(f'<li><a href="#c{n}">Part {n}</a></li>' for n in range(3))
    src = written(tmp_path / "a.html", f"<body><h1>Radiometers</h1><p>John Brown</p><h2>Contents</h2><ul>{items}</ul>" + "".join(
        f'<h2 id="c{n}">Part {n}</h2><p>Text.</p>' for n in range(3)) + "</body>")
    for fmt in ("docx", "md", "pdf"):
        found = [line.lstrip("# ") for line in words(convert(src, fmt))]
        assert found[:3] == ["Radiometers", "John Brown", "Contents"]


# ---------- the paper and the page numbers ----------
@pytest.mark.parametrize("options, width, left", [
    ({}, 21.6, 3), ({"document_page": False}, 21, 2), ({"paper": "a5"}, 14.8, 3), ({"paper_chosen": True}, 21, 3),
    ({"margins": 1.5}, 21.6, 1.5), ({"margins_chosen": True}, 21.6, 2), ({"margins_chosen": True, "paper_chosen": True}, 21, 2)])
def test_a_chosen_paper_wins_over_that_of_the_document(letter, options, width, left):
    section, = Document(m.convert_file(convert(letter, "odt", **options), letter.with_name("c.docx"))).sections
    assert (round(section.page_width.cm, 1), round(section.left_margin.cm, 1)) == (width, left)


def test_a_chosen_paper_lies_as_the_pages_of_the_document_do(tmp_path):
    from docx.enum.section import WD_ORIENT
    doc = Document()
    doc.sections[0].orientation = WD_ORIENT.LANDSCAPE
    doc.sections[0].page_width, doc.sections[0].page_height = Cm(29.7), Cm(21)
    doc.add_paragraph("Text.")
    doc.save(tmp_path / "a.docx")
    for chosen in ({"paper": "a5"}, {"paper": "a5", "margins": 1.5}):
        section, = Document(m.convert_file(convert(tmp_path / "a.docx", "odt", **chosen), tmp_path / "c.docx")).sections
        assert (round(section.page_width.cm, 1), round(section.page_height.cm, 1)) == (21, 14.8)


def test_only_files_of_word_processors_say_whether_pages_have_numbers(tmp_path, letter):
    assert words(convert(written(tmp_path / "a.md", "Text."), "pdf")) == ["Text.", "1"]
    assert words(convert(letter, "pdf")) == PLAIN_LETTER


# ---------- words divided at the ends of lines ----------
def hyphenates(path):
    return b"autoHyphenation" in zipfile.ZipFile(path).read("word/settings.xml")


def test_words_are_divided_only_if_the_document_does_so(tmp_path, letter):
    for by in ("odt", "rtf"):
        assert not hyphenates(m.convert_file(m.convert_file(letter, tmp_path / f"b.{by}"), tmp_path / "c.docx"))
    doc = Document(letter)
    doc.settings.element.insert(0, OxmlElement("w:autoHyphenation"))
    doc.save(letter)
    for by in ("odt", "rtf"):
        assert hyphenates(m.convert_file(m.convert_file(letter, tmp_path / f"b.{by}"), tmp_path / "c.docx"))
    assert hyphenates(convert(written(tmp_path / "book.fb2", BOOK.format(CHAPTER.format(1))), "docx"))
    assert not hyphenates(convert(written(tmp_path / "a.txt", "Text."), "docx"))


# ---------- the levels of headings ----------
@pytest.mark.parametrize("by", ["", "docx", "odt", "rtf", "html"])
def test_headings_keep_their_levels(tmp_path, by):
    src = written(tmp_path / "a.md", "# One\n\nText.\n\n### Two\n\nText.\n\n## Three\n\nText.\n\n#### Four\n\nText.\n\n# Five\n\nText.\n")
    if by:
        src = m.convert_file(src, tmp_path / f"b.{by}")
    if by != "docx":
        doc = Document(convert(src, "docx"))
        assert [p.style.name for p in doc.paragraphs if p.style.name.startswith("Heading")] == [f"Heading {n}" for n in (1, 3, 2, 4, 1)]
    if by != "html":
        text = convert(src, "html").read_text(encoding="utf-8")
        assert re.findall(r"<h(\d) id", text) == list("13241")
    if by:
        found = words(convert(src, "md"))
        assert [line.replace("*", "") for line in found if line.startswith("#")] == ["# One", "### Two", "## Three", "#### Four", "# Five"]


# ---------- lists in Markdown ----------
LISTS = ("- one\n- two\n    - inner\n    - other\n\n        more of it\n\n    7. seven\n- three\n\nText.\n\n1. first\n2. second\n\n"
         "<!-- -->\n\n1. again\n")


@pytest.mark.parametrize("by", ["docx", "odt", "rtf", "html"])
def test_lists_become_lists_of_markdown(tmp_path, by):
    src = m.convert_file(written(tmp_path / "a.md", LISTS if by == "html" else LISTS.replace("        more of it\n\n", "")), tmp_path / f"b.{by}")
    lines = [line for line in convert(src, "md").read_text(encoding="utf-8").splitlines() if line]
    more = ["        more of it"] * (by == "html")  # the others do not say that it belongs to the item
    assert lines == ["- one", "- two", "    - inner", "    - other", *more, "    7. seven", "- three", "Text.",
                     "1. first", "2. second", "<!-- -->", "1. again"]


# ---------- many files ----------
def test_files_in_the_chosen_format_are_left_alone(tmp_path, letter):
    pdf = convert(letter, "pdf")
    note = written(tmp_path / "note.txt", "Text.")
    assert m.books_for([letter, pdf, note], "pdf") == [letter, note]
    assert m.books_for([letter, pdf, note], "docx") == [pdf, note]
    assert m.books_for([letter, pdf, note], None) == [letter, pdf, note]


def run(*args):
    done = subprocess.run([sys.executable, str(HERE.parent / "fb2_to_docx.py"), *map(str, args)], capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    return done.returncode, done.stdout + done.stderr


def test_a_folder_on_the_command_line(tmp_path, letter):
    written(tmp_path / "note.txt", "Text.")
    written(tmp_path / "book.fb2", BOOK.format(CHAPTER.format(1)))
    convert(letter, "pdf").rename(tmp_path / "paper.pdf")
    code, text = run(tmp_path, "-o", tmp_path / "out")
    assert code == 0 and "Files already in DOCX format, left unchanged: 1" in text
    assert sorted(p.name for p in (tmp_path / "out").iterdir()) == ["book.docx", "note.docx"]
    code, text = run(tmp_path / "paper.pdf", "-f", "pdf")
    assert code and "already" in text and not (tmp_path / "paper.fb2").exists()


@pytest.mark.parametrize("pattern", ["{author} - {title}", r"{last}\{title}"])
def test_a_document_without_an_author_keeps_its_name(tmp_path, pattern):
    note = written(tmp_path / "note.txt", "Text.")
    book = written(tmp_path / "book.fb2", BOOK.format(CHAPTER.format(1)))
    names = [out.relative_to(tmp_path).as_posix() for _, out, _ in m.plan_batch([note, book], None, "docx", pattern)]
    assert names[0] == "note.docx" and names[1] in ("Smith Anna - A book.docx", "Smith/A book.docx")


@pytest.mark.parametrize("fmt", ["md", "txt", "pdf"])
def test_the_heading_of_the_contents_goes_with_their_lines(tmp_path, fmt):
    doc = Document()
    doc.add_paragraph("Contents")
    p = doc.add_paragraph()
    for kind, text in (("begin", 'TOC \\o "1-3"'), ("separate", "One 1"), ("end", "")):
        char = OxmlElement("w:fldChar")
        char.set(qn("w:fldCharType"), kind)
        p.add_run()._r.append(char)
        run = OxmlElement("w:instrText" if kind == "begin" else "w:t")
        run.text = text
        if text:
            p.add_run()._r.append(run)
    doc.add_heading("One", 1)
    doc.add_paragraph("Text.")
    doc.save(tmp_path / "a.docx")
    assert " ".join(words(convert(tmp_path / "a.docx", fmt))).count("Contents") == (0 if fmt == "txt" else 1)


@pytest.mark.parametrize("fmt", ["md", "docx"])
def test_the_same_in_an_rtf_file(tmp_path, fmt):
    field = r"{\field{\*\fldinst TOC \\o}{\fldrslt One 1\par}}"
    path = written(tmp_path / "a.rtf", r"{\rtf1\ansi Contents\par " + field + r"\pard\outlinelevel0 One\par\pard\outlinelevel9 Text.\par}")
    assert " ".join(words(convert(path, fmt))).count("Contents") == 1


# ---------- a picture at the start ----------
def with_picture(tmp_path, title=False, new_page=False):
    pillow = pytest.importorskip("PIL.Image")
    pillow.new("RGB", (300, 120), "steelblue").save(tmp_path / "logo.png")
    doc = Document()
    doc.core_properties.author = doc.core_properties.title = ""
    doc.add_picture(str(tmp_path / "logo.png"), width=Cm(4))
    if new_page:
        doc.add_page_break()
    if title:
        doc.add_heading("Report", 0)
    doc.add_paragraph("Text.")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


@pytest.mark.parametrize("title", [False, True])
@pytest.mark.parametrize("by", ["docx", "odt", "rtf"])
@pytest.mark.parametrize("options", [{}, {"title_page": False}])
def test_a_picture_at_the_start_stays_there(tmp_path, title, by, options):
    src = with_picture(tmp_path, title)
    if by != "docx":
        src = m.convert_file(src, tmp_path / f"b.{by}", report=[])
    if by == "docx":
        made = convert(src, "pdf", **options)
        assert words(made) == [*["Report"] * title, "Text."]
        assert len(pytest.importorskip("pypdfium2").PdfDocument(made)) == 1
        return
    made = Document(convert(src, "docx", **options))
    shown = [p for p in made.paragraphs if p.text or p._p.xpath(".//w:drawing")]
    assert [p.text for p in shown] == ["", *["Report"] * title, "Text."]
    assert not made.element.body.xpath('.//w:br[@w:type="page"]') and abs(made.inline_shapes[0].width - Cm(4)) < Cm(0.05)


@pytest.mark.parametrize("fmt, pages", [("pdf", 2), ("md", 0)])
def test_a_cover_page_made_in_word_stays_a_page(tmp_path, fmt, pages):
    result = convert(with_picture(tmp_path, True, True), fmt)
    if pages:
        assert len(pytest.importorskip("pypdfium2").PdfDocument(result)) == pages
    assert words(result)[-2:] == ["Report", "Text."] if pages else words(result)[1:] == ["# Report", "Text."]


@pytest.mark.parametrize("name, text", [("a.md", "![](logo.png)\n\n# Report\n\nText.\n\n## One\n\nText.\n"),
                                        ("a.html", '<p><img src="logo.png"></p><h1>Report</h1><p>Text.</p><h2>One</h2><p>Text.</p>')])
def test_the_same_in_a_page(tmp_path, name, text):
    with_picture(tmp_path)
    made = Document(convert(written(tmp_path / name, text), "docx"))
    assert made.paragraphs[0]._p.xpath(".//w:drawing") and [p.text for p in made.paragraphs[1:3]] == ["Report", "Text."]


def test_an_ebook_made_from_a_document_has_the_picture_as_its_cover(tmp_path):
    with zipfile.ZipFile(convert(with_picture(tmp_path, True), "epub")) as book:
        assert any(name.endswith("cover.xhtml") for name in book.namelist())


# ---------- no author ----------
@pytest.mark.parametrize("fmt", ["txt", "md", "html", "docx", "epub", "pdf"])
def test_no_result_names_an_unknown_author(tmp_path, fmt):
    letter = with_picture(tmp_path)
    first = m.convert_file(letter, tmp_path / "book.fb2", report=[])
    for src in (letter, first)[fmt == "docx":]:
        result = convert(src, fmt)
        texts = [result.read_bytes()] if fmt not in ("docx", "epub") else \
            [zipfile.ZipFile(result).read(name) for name in zipfile.ZipFile(result).namelist()]
        assert not any(b"Unknown" in text for text in texts)
    plan = m.plan_batch([first], tmp_path, "docx", "{author} - {title}")
    assert plan[0][1].stem.startswith("a")


@pytest.mark.parametrize("name, fmt, can", [
    ("a.mobi", "azw3", True), ("a.prc", "azw3", True), ("a.azw", "azw3", True), ("a.azw3", "azw3", False),
    ("a.epub", "kepub", True), ("a.kepub.epub", "epub", True), ("a.kepub.epub", "kepub", False), ("a.epub", "epub", False),
    ("a.doc", "docx", True), ("a.docm", "docx", True), ("a.dotx", "docx", True), ("a.docx", "docx", False), ("a.fodt", "odt", True), ("a.odt", "odt", False)])
def test_only_a_file_of_the_same_kind_is_left_alone(name, fmt, can):
    assert (fmt in m.formats_for(name)) == can and bool(m.books_for([name], fmt)) == can


# ---------- the place of pictures ----------
PLACES = [(None, 0, 0), (WD_ALIGN_PARAGRAPH.LEFT, 40, 0), (WD_ALIGN_PARAGRAPH.CENTER, 0, 0), (WD_ALIGN_PARAGRAPH.RIGHT, 0, 30)]


@pytest.fixture
def placed(tmp_path):
    Image = pytest.importorskip("PIL.Image")
    Image.new("RGB", (300, 120), "steelblue").save(tmp_path / "logo.png")
    doc = Document()
    for align, left, right in PLACES:
        p = doc.add_paragraph()
        p.add_run().add_picture(str(tmp_path / "logo.png"), width=Cm(4))
        p.alignment = align
        if left:
            p.paragraph_format.left_indent = Pt(left)
        if right:
            p.paragraph_format.right_indent = Pt(right)
        doc.add_paragraph("Text below.")
    doc.save(tmp_path / "placed.docx")
    return tmp_path / "placed.docx"


def pictures_of(path):
    """[(alignment, left indent, right indent)] of the pictures in a Word file, in points."""
    return [(p.alignment, *(round(indent.pt) if indent else 0 for indent in (p.paragraph_format.left_indent, p.paragraph_format.right_indent)))
            for p in Document(path).paragraphs if p._p.xpath(".//w:drawing")]


@pytest.mark.parametrize("middle", ["odt", "rtf"])
def test_pictures_keep_their_side_and_indent(placed, middle):
    copy = m.convert_file(placed, placed.with_name(f"copy.{middle}"), report=[])
    expected = [(align or WD_ALIGN_PARAGRAPH.LEFT, left, right) for align, left, right in PLACES]
    assert pictures_of(convert(copy, "docx")) == expected


def test_pictures_keep_their_side_in_pdf(placed):
    pdfium = pytest.importorskip("pypdfium2")
    page = pdfium.PdfDocument(convert(placed, "pdf"))[0]
    boxes = [part.get_bounds() for part in page.get_objects(max_depth=5) if part.type == 3]
    left, inner, middle, right = boxes
    width = page.get_size()[0]
    assert left[0] == pytest.approx(90, abs=1) and inner[0] == pytest.approx(left[0] + 40, abs=1)  # python-docx has margins of 90 points
    assert middle[0] + middle[2] == pytest.approx(width, abs=1) and right[2] == pytest.approx(width - 90 - 30, abs=1)


@pytest.mark.parametrize("fmt", ["html", "epub"])
def test_pictures_keep_their_side_on_web_pages_and_in_ebooks(placed, fmt):
    result = convert(placed, fmt)
    text = result.read_text(encoding="utf-8") if fmt == "html" else "".join(
        zipfile.ZipFile(result).read(name).decode() for name in zipfile.ZipFile(result).namelist() if name.endswith(".xhtml"))
    looks = re.findall(r'<div class="image"([^>]*)>', text)
    assert looks[-3:] == [' style="text-align:left;margin-left:3.64em"', "", ' style="text-align:right;margin-right:2.73em"']
    assert fmt == "epub" or looks[0] == ' style="text-align:left"'  # in an e-book the first picture is the cover


def test_pictures_of_other_files_stand_in_the_middle(placed):
    folder = placed.parent
    page = written(folder / "page.html", '<html><body><p>Text.</p><p style="text-align:left"><img src="logo.png"></p><p>More.</p></body></html>')
    note = written(folder / "note.md", "Text.\n\n![](logo.png)\n\nMore.\n")
    for src in (page, note, m.convert_file(placed, folder / "book.fb2", report=[]), convert(placed, "epub")):
        found = pictures_of(m.convert_file(src, folder / f"{src.suffix[1:]}.docx", report=[]))
        assert found and all(place == (WD_ALIGN_PARAGRAPH.CENTER, 0, 0) for place in found)


def test_an_indent_never_pushes_a_picture_off_the_page(placed):
    doc = Document(placed)
    doc.paragraphs[2].paragraph_format.left_indent = Pt(400)
    doc.save(placed)
    copy = m.convert_file(placed, placed.with_name("copy.odt"), report=[])
    align, left, _ = pictures_of(convert(copy, "docx"))[1]
    assert align == WD_ALIGN_PARAGRAPH.LEFT and left + Cm(4).pt <= 432 + 1


def test_pictures_start_at_the_right_in_a_text_that_runs_from_right_to_left(placed):
    doc = Document(placed)
    for p in doc.paragraphs:
        p._p.get_or_add_pPr().insert(0, OxmlElement("w:bidi"))
        if p.text:
            p.runs[0].text = "שלום עולם"
    doc.save(placed)
    copy = m.convert_file(placed, placed.with_name("copy.odt"), report=[])
    assert pictures_of(convert(copy, "docx"))[:3] == [
        (WD_ALIGN_PARAGRAPH.RIGHT, 0, 0), (WD_ALIGN_PARAGRAPH.RIGHT, 0, 40), (WD_ALIGN_PARAGRAPH.CENTER, 0, 0)]
