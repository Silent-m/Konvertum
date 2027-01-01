"""Tests for fb2_to_docx. Run with: python -m pytest"""
import base64
import re
import io
import struct
import sys
import zipfile
import zlib
from pathlib import Path

import pytest
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

NS = 'xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"'


def fb2(body, notes="", lang="ru", extra=""):
    notes_body = f'<body name="notes">{notes}</body>' if notes else ""
    return (
        f'<?xml version="1.0" encoding="utf-8"?><FictionBook {NS}><description><title-info>'
        f"<book-title>Book</book-title><lang>{lang}</lang></title-info></description>"
        f"<body>{body}</body>{notes_body}{extra}</FictionBook>"
    )


def png(width, height):
    """A minimal valid PNG of the given pixel size."""
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    raw = b"".join(b"\x00" + b"\x00" * width for _ in range(height))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def convert(tmp_path, text, name="book.fb2", **kwargs):
    src = tmp_path / name
    src.write_text(text, encoding="utf-8")
    out = m.convert_file(src, tmp_path / "book.docx", **kwargs)
    return Document(out), zipfile.ZipFile(out)


def texts(doc):
    return [(p.style.name, p.text) for p in doc.paragraphs]


def test_non_breaking_spaces_are_kept(tmp_path):
    doc, _ = convert(tmp_path, fb2("<section><p>А. С. Пушкин</p></section>"))
    assert "А. С. Пушкин" in [t for _, t in texts(doc)]


def test_paragraph_indentation_is_trimmed(tmp_path):
    doc, _ = convert(tmp_path, fb2("<section><p>\n    Text <emphasis>here</emphasis>\n  </p></section>"))
    assert ("Normal", "Text here") in texts(doc)


def test_only_sections_become_headings(tmp_path):
    body = ("<section><title><p>Chapter</p></title>"
            "<poem><title><p>Poem</p></title><stanza><title><p>Stanza</p></title><v>line</v></stanza></poem>"
            "<section><title><p>Part</p></title><p>x</p></section></section>")
    doc, _ = convert(tmp_path, fb2(body))
    headings = [(s, t) for s, t in texts(doc) if s.startswith("Heading")]
    assert headings == [("Heading 1", "Chapter"), ("Heading 2", "Part")]


def test_notes_become_footnotes(tmp_path):
    body = '<section><p>One<a l:href="#n1" type="note">[1]</a> two<a l:href="#n2" type="note">[2]</a></p></section>'
    notes = ('<title><p>Notes</p></title>'
             '<section id="n1"><title><p>1</p></title><p>First note.</p></section>'
             '<section id="n2"><title><p>2</p></title><p>Second note.</p></section>')
    doc, zf = convert(tmp_path, fb2(body, notes))
    assert [t for _, t in texts(doc)] == ["Book", "One two"]  # the notes body is gone
    xml = zf.read("word/footnotes.xml").decode()
    assert "First note." in xml and "Second note." in xml and ">1<" not in xml
    assert xml.count("<w:footnoteRef/>") == 2
    assert doc.element.body.xml.count("w:footnoteReference") == 2
    assert b"footnotePr" in zf.read("word/settings.xml")


def test_unreferenced_notes_stay_at_the_end(tmp_path):
    body = '<section><p>One<a l:href="#n1" type="note">[1]</a></p></section>'
    notes = ('<section id="n1"><title><p>1</p></title><p>Used.</p></section>'
             '<section id="n2"><title><p>2</p></title><p>Unused.</p></section>')
    doc, _ = convert(tmp_path, fb2(body, notes))
    tail = [t for _, t in texts(doc)][-3:]
    assert tail == ["Примечания", "2", "Unused."]  # the heading is in the book's language (Russian here)
    assert ("Heading 1", "Примечания") in texts(doc)
    assert ("Normal", "2") in texts(doc)  # note titles are not headings


def test_no_footnotes_option_keeps_the_old_layout(tmp_path):
    body = '<section><p>One<a l:href="#n1" type="note">[1]</a></p></section>'
    notes = '<section id="n1"><title><p>1</p></title><p>Note.</p></section>'
    doc, zf = convert(tmp_path, fb2(body, notes), footnotes=False)
    assert "word/footnotes.xml" not in zf.namelist()
    assert ("Normal", "One[1]") in texts(doc)
    assert [t for _, t in texts(doc)][-2:] == ["1", "Note."]


def test_missing_note_target_stays_superscript_text(tmp_path):
    doc, zf = convert(tmp_path, fb2('<section><p>One<a l:href="#nope" type="note">*</a></p></section>'))
    assert "word/footnotes.xml" not in zf.namelist()
    run = doc.paragraphs[-1].runs[-1]
    assert run.text == "*" and run.font.superscript


def test_language_paper_and_hyphenation(tmp_path):
    doc, zf = convert(tmp_path, fb2("<section><p>x</p></section>", lang="ru"))
    section = doc.sections[0]
    assert (round(section.page_width.cm, 1), round(section.page_height.cm, 1)) == (21.0, 29.7)  # A4
    assert 'w:val="ru-RU"' in zf.read("word/styles.xml").decode()
    assert b"<w:autoHyphenation/>" in zf.read("word/settings.xml")


def test_tall_image_fits_the_page(tmp_path):
    data = base64.b64encode(png(100, 800)).decode()
    extra = f'<binary id="img" content-type="image/png">{data}</binary>'
    doc, _ = convert(tmp_path, fb2('<section><image l:href="#img"/></section>', extra=extra))
    shape = doc.inline_shapes[0]
    assert shape.height <= m.MAX_IMAGE_HEIGHT and shape.width <= m.MAX_IMAGE_WIDTH
    assert abs(shape.height / shape.width - 8) < 0.01  # aspect ratio kept


def test_zipped_input_and_default_output(tmp_path):
    src = tmp_path / "book.fb2.zip"
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("book.fb2", fb2("<section><p>Zipped</p></section>"))
    out = m.default_output(src)
    assert out.name == "book.docx"
    m.convert_file(src, out)
    assert "Zipped" in [p.text for p in Document(out).paragraphs]


def test_zip_with_several_books(tmp_path):
    src = tmp_path / "stories.zip"
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("a.fb2", fb2("<section><p>First</p></section>"))
        zf.writestr("more/b.fb2", fb2("<section><p>Second</p></section>"))
        zf.writestr("notes.txt", "not a book")
    assert m.holds_books(src)
    books = m.find_books([src])
    assert [b.name for b in books] == ["a.fb2", "b.fb2"]
    plan = m.plan_batch(books, None, "docx")
    assert [out.name for _, out, _ in plan] == ["a.docx", "b.docx"]
    assert all(out.parent == tmp_path for _, out, _ in plan)
    done, _, failed = m.convert_many(plan)
    assert len(done) == 2 and not failed
    assert "Second" in [p.text for p in Document(tmp_path / "b.docx").paragraphs]


def test_invalid_xml_is_reported(tmp_path):
    src = tmp_path / "bad.fb2"
    src.write_text("<FictionBook><body>", encoding="utf-8")
    with pytest.raises(m.ConversionError):
        m.convert_file(src, tmp_path / "bad.docx")


TWO_CHAPTERS = ("<section><title><p>One</p></title><p>a</p>"
                "<section><title><p>One.A</p></title><p>b</p></section></section>"
                "<section><title><p>Two</p></title><p>c</p></section>")


def test_table_of_contents(tmp_path):
    doc, zf = convert(tmp_path, fb2(TWO_CHAPTERS))
    paragraphs = texts(doc)
    start = paragraphs.index(("TOC Heading", "Содержание"))
    assert [t for _, t in paragraphs[start + 1:start + 4]] == ["One", "One.A", "Two"]
    xml = doc.element.body.xml
    assert 'TOC \\o "1-3"' in xml
    assert xml.count('w:anchor="_TocFb2_') == 3 and xml.count('w:name="_TocFb2_') == 3
    # nothing makes Word ask "Do you want to update the fields?" on opening
    assert b"updateFields" not in zf.read("word/settings.xml") and "w:dirty" not in xml
    # the table comes before the first chapter heading
    assert start < paragraphs.index(("Heading 1", "One"))


def test_no_table_of_contents_for_one_chapter_or_when_disabled(tmp_path):
    doc, _ = convert(tmp_path, fb2("<section><title><p>Only</p></title><p>x</p></section>"))
    assert "TOC" not in doc.element.body.xml
    doc, zf = convert(tmp_path, fb2(TWO_CHAPTERS), toc=False)
    assert "TOC" not in doc.element.body.xml
    assert b"updateFields" not in zf.read("word/settings.xml")


def picture_book(data):
    extra = f'<binary id="pic" content-type="image/x">{base64.b64encode(data).decode()}</binary>' if data else ""
    return fb2('<section><image l:href="#pic"/><p>text <image l:href="#pic"/></p></section>', extra=extra)


def convert_report(tmp_path, text):
    src = tmp_path / "book.fb2"
    src.write_text(text, encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / "book.docx", report=report)
    return Document(out), report


def test_webp_picture_is_converted(tmp_path):
    PIL = pytest.importorskip("PIL.Image")
    buf = io.BytesIO()
    PIL.new("RGB", (40, 20), "red").save(buf, "WEBP")
    doc, report = convert_report(tmp_path, picture_book(buf.getvalue()))
    assert len(doc.inline_shapes) == 2 and report == []


@pytest.mark.parametrize("data, words", [
    (None, "missing from the book file"),
    (b"this is not a picture", "damaged or in an unknown format"),
    (b'<?xml version="1.0"?><svg xmlns="http://www.w3.org/2000/svg"/>', "damaged or empty"),
])
def test_unusable_picture_is_reported_once(tmp_path, data, words):
    doc, report = convert_report(tmp_path, picture_book(data))
    assert len(doc.inline_shapes) == 0
    assert len(report) == 1 and words in report[0] and '"pic"' in report[0]
    assert ("Normal", "text") in texts(doc)  # no empty picture paragraph left behind


def test_cut_off_picture_is_partly_shown(tmp_path):
    PIL = pytest.importorskip("PIL.Image")
    buf = io.BytesIO()
    PIL.effect_noise((64, 64), 50).convert("RGB").save(buf, "PNG")
    doc, report = convert_report(tmp_path, picture_book(buf.getvalue()[:-2000]))
    assert len(doc.inline_shapes) == 2
    assert len(report) == 1 and "cut off" in report[0]


def test_picture_in_a_note_is_kept(tmp_path):
    data = base64.b64encode(png(4, 4)).decode()
    body = '<section><p>x<a l:href="#n1" type="note">1</a></p></section>'
    notes = '<section id="n1"><p>See <image l:href="#pic"/></p></section>'
    extra = f'<binary id="pic" content-type="image/png">{data}</binary>'
    doc, report = convert_report(tmp_path, fb2(body, notes, extra=extra))
    assert not report
    part = next(p for p in doc.part.package.iter_parts() if str(p.partname) == "/word/footnotes.xml")
    assert b"<pic:pic" in part.blob and [rel.reltype.rsplit("/", 1)[1] for rel in part.rels.values()] == ["image"]
    numbers = re.findall(r'<wp:docPr id="(\d+)"', doc.element.xml + part.blob.decode("utf-8"))
    assert len(numbers) == len(set(numbers))


def test_book_without_encoding_line_in_cp1251_is_read(tmp_path):
    src = tmp_path / "book.fb2"
    text = fb2("<section><p>Привет, мир</p></section>").replace('<?xml version="1.0" encoding="utf-8"?>', "")
    src.write_bytes(text.encode("cp1251"))
    report = []
    out = m.convert_file(src, tmp_path / "book.docx", report=report)
    assert "Привет, мир" in [p.text for p in Document(out).paragraphs]
    assert len(report) == 1 and "cp1251" in report[0]


def test_stray_ampersand_and_html_entities_are_repaired(tmp_path):
    body = "<section><p>Tom &amp; Jerry & Co&nbsp;Ltd &mdash; &unknown; &#169;</p></section>"
    doc, report = convert_report(tmp_path, fb2(body))
    assert "Tom & Jerry & Co Ltd — &unknown; ©" in [p.text for p in doc.paragraphs]
    assert len(report) == 1 and "repaired" in report[0]


def test_valid_book_gets_no_repair_note(tmp_path):
    _, report = convert_report(tmp_path, fb2("<section><p>Fine &amp; dandy</p></section>"))
    assert report == []


@pytest.mark.skipif(m.find_soffice() is None, reason="LibreOffice is not installed")
def test_epub_output(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(fb2(TWO_CHAPTERS), encoding="utf-8")
    out = m.convert_file(src, tmp_path / "book.epub", options=m.Options(epub_maker="libreoffice"))
    with zipfile.ZipFile(out) as zf:
        assert zf.read("mimetype") == b"application/epub+zip"
        opf = next(zf.read(n).decode() for n in zf.namelist() if n.endswith(".opf"))
    assert "<dc:language>ru-RU" in opf and "<dc:title>Book" in opf


def test_entity_declarations_are_refused(tmp_path):
    src = tmp_path / "bomb.fb2"
    src.write_text('<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa">]>'
                   f"<FictionBook {NS}><body><section><p>&a;</p></section></body></FictionBook>",
                   encoding="utf-8")
    with pytest.raises(m.ConversionError, match="entities"):
        m.convert_file(src, tmp_path / "bomb.docx")


def test_repeated_note_reference_is_not_copied_again(tmp_path):
    body = ('<section><p>a<a l:href="#n1" type="note">[1]</a> b<a l:href="#n1" type="note">[1]</a></p>'
            "</section>")
    doc, zf = convert(tmp_path, fb2(body, '<section id="n1"><p>Only once.</p></section>'))
    assert zf.read("word/footnotes.xml").decode().count("Only once.") == 1
    assert ("Normal", "a b1") in texts(doc)  # the second mark is a cross-reference to the first one
    assert " NOTEREF " in zf.read("word/document.xml").decode()


def test_output_must_not_be_the_input(tmp_path):
    src = tmp_path / "book.docx"
    src.write_text(fb2("<section><p>x</p></section>"), encoding="utf-8")
    with pytest.raises(m.ConversionError, match="must not be the input"):
        m.convert_file(src, src)
    assert src.read_text(encoding="utf-8").startswith("<?xml")  # left untouched


def test_huge_picture_is_left_out(tmp_path):
    PIL = pytest.importorskip("PIL.Image")
    buf = io.BytesIO()
    PIL.new("1", (12000, 8000)).save(buf, "PNG")  # 96 million pixels
    doc, report = convert_report(tmp_path, picture_book(buf.getvalue()))
    assert len(doc.inline_shapes) == 0
    assert len(report) == 1 and "far too large" in report[0]


# ---------- 0.6.0 options ----------
CHAPTERS = ("<section><title><p>One</p></title><p>a</p>"
            "<section><title><p>One.1</p></title><p>b</p>"
            "<section><title><p>One.1.1</p></title><p>c</p>"
            "<section><title><p>Deep</p></title><p>d</p></section></section></section></section>"
            "<section><title><p>Two</p></title><p>e</p></section>")


def toc_texts(zf):
    xml = zf.read("word/document.xml").decode()
    return re.findall(r'<w:hyperlink w:anchor="_TocFb2_\d+"[^>]*>.*?<w:t[^>]*>([^<]*)</w:t>', xml)


def test_defaults_are_unchanged(tmp_path):
    a, za = convert(tmp_path, fb2(CHAPTERS))
    b, zb = convert(tmp_path, fb2(CHAPTERS), options=m.Options())
    assert za.read("word/document.xml") == zb.read("word/document.xml")
    xml = za.read("word/document.xml").decode()
    assert "pageBreakBefore" not in xml and "0563C1" not in xml
    assert toc_texts(za) == ["One", "One.1", "One.1.1", "Two"]


@pytest.mark.parametrize("levels, expected", [
    (1, ["One", "Two"]), (2, ["One", "One.1", "Two"]), (m.ALL_LEVELS, ["One", "One.1", "One.1.1", "Deep", "Two"])])
def test_table_of_contents_levels(tmp_path, levels, expected):
    _, zf = convert(tmp_path, fb2(CHAPTERS), options=m.Options(toc_levels=levels))
    assert toc_texts(zf) == expected
    assert f'TOC \\o "1-{levels}"' in zf.read("word/document.xml").decode()


@pytest.mark.parametrize("breaks, expected", [(1, ["Two"]), (2, ["One.1", "Two"]), (3, ["One.1", "One.1.1", "Two"])])
def test_page_breaks_before_headings(tmp_path, breaks, expected):
    doc, _ = convert(tmp_path, fb2(CHAPTERS), options=m.Options(page_breaks=breaks))
    # "One" follows the table of contents, which already ends with a page break
    assert [p.text for p in doc.paragraphs if p.paragraph_format.page_break_before] == expected


def test_page_break_for_first_chapter_without_table_of_contents(tmp_path):
    doc, _ = convert(tmp_path, fb2(CHAPTERS), options=m.Options(page_breaks=1, toc=False))
    # the book title is on the first page, so the first chapter starts a new one
    assert [p.text for p in doc.paragraphs if p.paragraph_format.page_break_before] == ["One", "Two"]


def test_leave_out_pictures(tmp_path):
    data = base64.b64encode(png(4, 4)).decode()
    text = fb2('<section><p>x</p><image l:href="#p.png"/></section>',
               extra=f'<binary id="p.png" content-type="image/png">{data}</binary>')
    text = text.replace("</title-info>", '<coverpage><image l:href="#p.png"/></coverpage></title-info>')
    report = []
    _, zf = convert(tmp_path, text, options=m.Options(pictures=False), report=report)
    assert not [n for n in zf.namelist() if n.startswith("word/media/")]
    assert report == []
    _, zf = convert(tmp_path, text)
    assert [n for n in zf.namelist() if n.startswith("word/media/")]


def test_leave_out_title_page(tmp_path):
    data = base64.b64encode(png(4, 4)).decode()
    text = fb2("<title><p>Big Title</p></title><section><title><p>One</p></title><p>x</p></section>",
               extra=f'<binary id="p.png" content-type="image/png">{data}</binary>')
    text = text.replace("</title-info>", '<coverpage><image l:href="#p.png"/></coverpage></title-info>')
    doc, zf = convert(tmp_path, text, options=m.Options(title_page=False))
    assert "Big Title" not in [p.text for p in doc.paragraphs]
    assert not [n for n in zf.namelist() if n.startswith("word/media/")]
    doc, _ = convert(tmp_path, fb2("<section><title><p>One</p></title><p>x</p></section>"),
                     options=m.Options(title_page=False))
    assert [p.text for p in doc.paragraphs][0] == "One"  # no generated title line either


def test_blue_links(tmp_path):
    _, zf = convert(tmp_path, fb2(CHAPTERS), options=m.Options(blue_links=True))
    xml = zf.read("word/document.xml").decode()
    assert xml.count('w:color w:val="0563C1"') == 4 and xml.count('<w:u w:val="single"/>') == 4


def book_with(title, last, first, series=""):
    seq = f'<sequence name="{series}" number="2"/>' if series else ""
    return fb2("<section><p>x</p></section>").replace(
        "<book-title>Book</book-title>",
        f"<author><first-name>{first}</first-name><last-name>{last}</last-name></author>"
        f"<book-title>{title}</book-title>{seq}")


def test_name_pattern(tmp_path):
    info = m.book_info(m.parse_fb2(book_with("Война и мир: том 1?", "Толстой", "Лев", "Эпопея").encode()))
    src = tmp_path / "x.fb2.zip"
    assert m.name_from_pattern(r"{last} {first}\{title}", src, info) == Path("Толстой Лев", "Война и мир_ том 1_")
    assert m.name_from_pattern("{series}/{number} {title}", src, info).parts[0] == "Эпопея"
    assert m.name_from_pattern("{file}", src, info) == Path("x")
    assert m.name_from_pattern(r"..\{title}\..", src, info) == Path("Война и мир_ том 1_")
    assert m.name_from_pattern("{series}", src, m.book_info(m.parse_fb2(fb2("").encode()))) == Path("x")
    assert m.name_from_pattern("CON", src, info) == Path("_CON")
    with pytest.raises(m.ConversionError):
        m.name_from_pattern("{nope}", src, info)


@pytest.mark.parametrize("pattern, name", [
    ("{author} - {title}", "Poems"), ("{title} - {author}", "Poems"), ("{series}. {number}. {title}", "Poems"),
    ("{title} ({series}, {number})", "Poems"), ("{title} #{number}", "Poems"), ("{series} - {author}", "x"),
    ("{title} - {number} - end", "Poems - end"), ("- {title} -", "- Poems -"), ("{title} {number:0>2}", "Poems 00")])
def test_missing_details_leave_no_signs_behind(pattern, name):
    details = {"title": "Poems", "authors": [], "series": "", "number": ""}
    assert m.name_from_pattern(pattern, "x.fb2", details, tidy=True) == Path(name)
    # The ready-made names and --names keep the signs, as in every earlier version.
    assert m.name_from_pattern("{author} - {title}", "x.fb2", details) == Path("- Poems")


def test_many_books(tmp_path):
    folder = tmp_path / "in"
    (folder / "sub").mkdir(parents=True)
    (folder / "a.fb2").write_text(book_with("Same", "Ivanov", "Ivan"), encoding="utf-8")
    (folder / "sub" / "b.fb2").write_text(book_with("Same", "Ivanov", "Ivan"), encoding="utf-8")
    (folder / "bad.fb2").write_text("<oops", encoding="utf-8")
    (folder / "notes.txt").write_text("not a book", encoding="utf-8")
    books = m.find_books([folder, folder / "a.fb2"])
    assert sorted(b.name for b in books) == ["a.fb2", "b.fb2", "bad.fb2"]
    plan = m.plan_batch(books, tmp_path / "out", "docx", r"{last} {first}\{title}")
    done, skipped, failed = m.convert_many(plan)
    assert sorted(out.name for _, out in done) == ["Same (2).docx", "Same.docx"]
    assert all(out.parent == tmp_path / "out" / "Ivanov Ivan" for _, out in done)
    assert [src.name for src, _ in failed] == ["bad.fb2"]
    done, skipped, failed = m.convert_many(m.plan_batch(books, tmp_path / "out", "docx", r"{last} {first}\{title}"),
                                           replace=False)
    assert not done and len(skipped) == 2
    plan = m.plan_batch([folder / "a.fb2"], None, "docx")  # without a folder: next to the book
    assert plan[0][1] == folder / "a.docx"


def test_books_are_read_once_when_names_need_no_details(tmp_path, monkeypatch):
    src = tmp_path / "a.fb2"
    src.write_text(book_with("Title", "Ivanov", "Ivan"), encoding="utf-8")
    bad = tmp_path / "bad.fb2"
    bad.write_text("<oops", encoding="utf-8")
    read = []
    load_book = m.load_book
    monkeypatch.setattr(m, "load_book", lambda *a, **k: read.append(a[0]) or load_book(*a, **k))
    plan = m.plan_batch([src, bad], tmp_path / "out", "txt", r"x\{file}")
    assert not read
    assert [out for _, out, _ in plan] == [tmp_path / "out" / "x" / "a.txt", tmp_path / "out" / "x" / "bad.txt"]
    done, _, failed = m.convert_many(plan)
    assert read == [src, bad] and len(done) == 1
    assert failed[0][0] == bad and "not a valid FB2 file" in failed[0][1]
    read.clear()
    plan = m.plan_batch([src], tmp_path / "out", "txt", "{title}")  # the title is read for the name
    assert read == [src] and plan[0][1].name == "Title.txt"
    assert m.needs_details("{author} - {title}") and m.needs_details("{") and not m.needs_details("{file}")


def test_russian_window_texts(monkeypatch):
    import ast
    import fb2_i18n
    gui = Path(__file__).resolve().parent.parent / "fb2_gui.py"
    texts = set()
    for node in ast.walk(ast.parse(gui.read_text(encoding="utf-8"))):
        if isinstance(node, ast.Call) and getattr(node.func, "id", None) == "tr":
            arg = node.args[0]
            if isinstance(arg, ast.IfExp):
                texts |= {arg.body.value, arg.orelse.value}
            elif isinstance(arg, ast.Constant):
                texts.add(arg.value)
    texts |= {"All", "Never", "Each chapter", "Chapters and level-2 headings", "Headings of levels 1 to 3",
              "Same base name as the input file", "Author folder, then the title", "Author - Title",
              "Series folder, then number and title",
              "Font:", "Font size:", "Margins:", "Paper size:", "Standard (Calibri, headings Cambria)",
              "Narrow (1.5 cm)", "Normal (2 cm)", "Wide (2.5 cm)", "Very wide (3 cm)", "A4 (21 × 29.7 cm)",
              "A5 (14.8 × 21 cm)", "B5 (17.6 × 25 cm)", "US Letter (21.6 × 27.9 cm)",
              "Make EPUB files with:", "TXT file encoding:", "LibreOffice",
              "Language of the book:", "Standard (2 cm)", "Standard (A4)", "Automatic", "Always", "Encoding of text files:", "Files to look for:",
              "Largest number of files at once:",
              "EPUB line spacing:", "Standard", "1.5", "Double", "Let the e-book reader decide",
              "Konvertum", "UTF-8 (recommended)",
              "UTF-8 with BOM", "Windows-1251 (Cyrillic)",
              "KOI8-R (legacy Russian encoding)"}
    missing = sorted(t for t in texts if t not in fb2_i18n.RU and t not in {"1", "2", "3"})
    assert not missing
    assert fb2_i18n.tr("Convert") == "Convert"  # English unless Russian is chosen
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.tr("Converting file {number} of {total}…", number=2, total=5) == "Конвертирование файла 2 из 5…"


@pytest.mark.parametrize("english, russian", [
    ('Picture "a.png" is missing from the book file, so it was left out.',
     "Рисунок «a.png» отсутствует в файле книги, поэтому он пропущен."),
    ('The book file had errors and was repaired: the file does not say its encoding; it was read as '
     'windows-1251; 2 stray "&" sign(s) were kept as text.',
     "В файле книги были ошибки, они исправлены: в файле не указана кодировка; он прочитан в кодировке "
     "windows-1251; лишние знаки «&» оставлены как текст: 2."),
    ("PDF output needs LibreOffice, which was not found. It is free: https://www.libreoffice.org/download/",
     "Для формата PDF нужна программа LibreOffice, а она не найдена. Её можно скачать бесплатно: "
     "https://www.libreoffice.org/download/"),
    ("x.fb2 is not a valid FB2 file: bad tag, line 3", "x.fb2 — повреждённый файл FB2: bad tag, line 3"),
    ("A text file can be converted to FB2, DOCX or Markdown; the result's name must end in .fb2, .docx or .md.",
     "Текстовый файл можно конвертировать в FB2, DOCX или Markdown; имя результата должно оканчиваться на "
     ".fb2, .docx или .md."),
    ('Picture "a.emf" is a drawing that is damaged or empty, so it was left out.',
     "Рисунок «a.emf» повреждён или пуст, поэтому он пропущен."),
    ("Something new", "Something new"),
])
def test_russian_messages(monkeypatch, english, russian):
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(english) == russian


def test_language_is_remembered(monkeypatch, tmp_path):
    import fb2_i18n
    monkeypatch.setenv("APPDATA", str(tmp_path))
    assert fb2_i18n.load_language() == "en"
    assert fb2_i18n.save_language("ru")
    monkeypatch.setattr(fb2_i18n, "language", "en")
    assert fb2_i18n.load_language() == "ru"
    (tmp_path / "Konvertum" / "settings.json").write_text("broken", encoding="utf-8")
    assert fb2_i18n.load_language() == "en"
    monkeypatch.setattr(fb2_i18n, "language", "en")


def test_settings_of_old_name_carry_over(monkeypatch, tmp_path):
    import fb2_i18n
    monkeypatch.setenv("APPDATA", str(tmp_path))
    old = tmp_path / "FB2Converter" / "settings.json"
    old.parent.mkdir()
    old.write_text('{"language": "ru", "format": "pdf"}', encoding="utf-8")
    assert fb2_i18n.load_language() == "ru"
    assert fb2_i18n.load_settings()["format"] == "pdf"
    assert fb2_i18n.save_settings(format="epub")
    new = tmp_path / "Konvertum" / "settings.json"
    assert fb2_i18n.load_settings() == {"language": "ru", "format": "epub"}
    assert new.is_file()
    assert old.read_text(encoding="utf-8") == '{"language": "ru", "format": "pdf"}'  # old file left as it was
    monkeypatch.setattr(fb2_i18n, "language", "en")


# ---------- 0.7.0: layout, merged cells, book information ----------
TABLES = ("<section><title><p>T</p></title><table><tr><th>a</th><th>b</th><th>c</th></tr>"
          "<tr><td>1</td><td>2</td><td>3</td></tr></table>"
          '<table><tr><th rowspan="2">City</th><th colspan="2">People</th></tr><tr><th>1897</th><th>1926</th></tr>'
          '<tr><td>Kiev</td><td colspan="9">none</td></tr><tr><td rowspan="x">bad</td><td>5</td></tr></table></section>')

INFO = ('<annotation><p>First line.</p><p>Second line.</p></annotation>'
        '<translator><first-name>Пётр</first-name><last-name>Переводов</last-name></translator>'
        '<sequence name="Образцы" number="7"/>')
PUBLISH = ("<publish-info><publisher>Пример</publisher><city>Москва</city><year>2026</year>"
           "<isbn>978-5</isbn></publish-info>")


def book_with_details(cover=True):
    cover_el = '<coverpage><image l:href="#c.png"/></coverpage>' if cover else ""
    binary = f'<binary id="c.png" content-type="image/png">{base64.b64encode(png(300, 450)).decode()}</binary>'
    return (f'<?xml version="1.0" encoding="utf-8"?><FictionBook {NS}><description><title-info>'
            f"<book-title>Book</book-title>{INFO}{cover_el}<lang>ru</lang></title-info>{PUBLISH}</description>"
            f"<body>{CHAPTERS}</body>{binary}</FictionBook>")


def template_thumbnail():
    package = Document().part.package
    return next(r.target_part.blob for r in package.rels.values() if r.reltype.endswith("/thumbnail"))


def test_new_settings_are_off_by_default(tmp_path):
    _, zf = convert(tmp_path, book_with_details())
    xml = zf.read("word/document.xml").decode()
    assert "First line." not in xml and "Образцы" not in xml
    assert 'w:w="11906"' in xml and 'w:h="16838"' in xml and 'w:left="1134"' in xml  # A4, 2 cm
    assert "minorHAnsi" in zf.read("word/styles.xml").decode()
    assert zf.read("docProps/thumbnail.jpeg") == template_thumbnail()


def test_layout_choices(tmp_path):
    options = m.Options(font="Times New Roman", font_size=13.2, margins=2.5, paper="a5")
    _, zf = convert(tmp_path, fb2(CHAPTERS), options=options)
    xml = zf.read("word/document.xml").decode()
    assert 'w:w="8391"' in xml and 'w:h="11906"' in xml and 'w:left="1417"' in xml
    styles = zf.read("word/styles.xml").decode()
    assert 'w:ascii="Times New Roman"' in styles and "minorHAnsi" not in styles and "majorHAnsi" not in styles
    default_size = re.search(r'<w:rPrDefault>.*?<w:sz w:val="(\d+)"', styles, re.S).group(1)
    assert default_size == "26"  # 13.2 pt, rounded to half points


@pytest.mark.parametrize("kwargs", [{"font_size": 3}, {"paper": "a3"}, {"margins": 9}, {"font": "<x>"}])
def test_layout_choices_are_checked(kwargs):
    with pytest.raises(ValueError):
        m.Options(**kwargs)


def test_merged_table_cells(tmp_path):
    doc, zf = convert(tmp_path, fb2(TABLES))
    plain, merged = doc.tables
    assert [c.text for c in plain.rows[1].cells] == ["1", "2", "3"]
    assert len(merged.columns) == 3
    assert merged.cell(0, 0).text == "City" and merged.cell(1, 0).text == "City"  # one cell over two rows
    assert merged.cell(0, 1).text == "People" and merged.cell(0, 2).text == "People"
    assert [merged.cell(1, c).text for c in (1, 2)] == ["1897", "1926"]
    assert merged.cell(2, 2).text == "none"  # colspan 9 is cut to the table's width
    assert [merged.cell(3, c).text for c in (0, 1)] == ["bad", "5"]  # a wrong rowspan counts as 1
    xml = zf.read("word/document.xml").decode()
    assert 'w:gridSpan w:val="2"' in xml and "w:vMerge" in xml


def test_table_layout_without_joined_cells_matches_plain_rows():
    import xml.etree.ElementTree as ET
    rows = list(ET.fromstring("<table><tr><td/><td/></tr><tr><td/></tr></table>"))
    places, cols = m.table_layout(rows)
    assert cols == 2 and [(r, c, rs, cs) for _, r, c, rs, cs in places] == [(0, 0, 1, 1), (0, 1, 1, 1), (1, 0, 1, 1)]


def test_info_page(tmp_path):
    doc, zf = convert(tmp_path, book_with_details(), options=m.Options(info_page=True))
    lines = [p.text for p in doc.paragraphs]
    assert "Серия: Образцы, книга 7" in lines and "Перевод: Пётр Переводов" in lines
    assert "Издание: Пример, Москва, 2026" in lines and "ISBN: 978-5" in lines
    assert lines.index("First line.") < lines.index("Book")  # before the book's title
    assert doc.core_properties.comments == "First line. Second line."
    assert doc.core_properties.subject == "Образцы, книга 7"


def test_info_page_is_skipped_without_details(tmp_path):
    a, _ = convert(tmp_path, fb2(CHAPTERS))
    b, _ = convert(tmp_path, fb2(CHAPTERS), options=m.Options(info_page=True))
    assert [p.text for p in a.paragraphs] == [p.text for p in b.paragraphs]


def test_cover_thumbnail(tmp_path):
    pytest.importorskip("PIL")
    from PIL import Image
    _, zf = convert(tmp_path, book_with_details(), options=m.Options(cover_thumbnail=True))
    thumb = zf.read("docProps/thumbnail.jpeg")
    assert thumb != template_thumbnail()
    assert Image.open(io.BytesIO(thumb)).size == (171, 256)
    assert zf.namelist().count("docProps/thumbnail.jpeg") == 1



# ---------- 0.8.0: plain text and the built-in EPUB maker ----------
NOTES_BOOK = ('<section id="c1"><title><p>One</p><p>Second line</p></title>'
              '<p>Text with a note<a l:href="#n1" type="note">[1]</a> and <a l:href="https://example.org/">a link</a>.</p>'
              '<poem><stanza><v>Line one</v><v>Line two</v></stanza></poem>'
              '<epigraph><p>Quoted</p></epigraph><image l:href="#gone.png"/></section>'
              '<section id="c2"><title><p>Two</p></title><p>Back to <a l:href="#c1">one</a>.</p>'
              '<section><title><p>Two.1</p></title><p>Deeper</p></section></section>')
NOTE = '<section id="n1"><title><p>1</p></title><p>The note.</p></section>'


def test_text_output(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(fb2(NOTES_BOOK, NOTE), encoding="utf-8")
    out = m.convert_file(src, tmp_path / "book.txt")
    raw = out.read_bytes()
    text = raw.decode("utf-8")
    assert not raw.startswith(b"\xef\xbb\xbf") and "\r\n" in text and "\n\n" not in text.replace("\r\n", "")
    lines = text.split("\r\n")
    assert "Book" == lines[0]
    assert "One" in lines and "Second line" in lines
    assert "Text with a note[1] and a link." in lines
    assert "Line one" in lines and "    Quoted" in lines
    assert "Примечания" in lines and "[1] The note." in lines


@pytest.mark.parametrize("encoding, codec, bom", [
    ("utf-8-bom", "utf-8", b"\xef\xbb\xbf"), ("windows-1251", "cp1251", b""), ("koi8-r", "koi8_r", b""),
    ("utf-16", "utf-16", b"\xff\xfe")])
def test_text_encodings(tmp_path, encoding, codec, bom):
    src = tmp_path / "book.fb2"
    src.write_text(fb2("<section><p>Привет, мир</p></section>"), encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / "book.txt", options=m.Options(text_encoding=encoding), report=report)
    raw = out.read_bytes()
    assert raw.startswith(bom) and "Привет, мир" in raw.decode(codec)
    assert report == []


def test_text_reports_lost_characters(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(fb2("<section><p>Ελλάδα</p></section>"), encoding="utf-8")
    report = []
    m.convert_file(src, tmp_path / "book.txt", options=m.Options(text_encoding="windows-1251"), report=report)
    assert len(report) == 1 and "cannot be written in windows-1251" in report[0]


def test_text_encodings_match():
    import fb2_text
    assert tuple(fb2_text.TEXT_ENCODINGS) == m.TEXT_ENCODINGS


def epub(tmp_path, text, **options):
    src = tmp_path / "book.fb2"
    src.write_text(text, encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / "book.epub", options=m.Options(epub_maker="builtin", **options),
                         report=report)
    return zipfile.ZipFile(out), report


def test_builtin_epub(tmp_path):
    import xml.etree.ElementTree as ET
    zf, report = epub(tmp_path, fb2(NOTES_BOOK, NOTE))
    names = zf.namelist()
    assert names[0] == "mimetype" and zf.read("mimetype") == b"application/epub+zip"
    assert zf.getinfo("mimetype").compress_type == zipfile.ZIP_STORED
    for name in names:  # every page and list is well-formed XML
        if name.endswith((".xhtml", ".opf", ".ncx", ".xml")):
            ET.fromstring(zf.read(name))
    pages = "".join(zf.read(n).decode() for n in names if n.endswith(".xhtml"))
    assert 'epub:type="noteref"' in pages and 'epub:type="footnote"' in pages
    assert 'href="https://example.org/"' in pages
    assert "<h1" in pages and "<h2" in pages
    nav = zf.read("OEBPS/nav.xhtml").decode()
    assert "One Second line" in nav and "Two.1" in nav
    opf = zf.read("OEBPS/content.opf").decode()
    assert "<dc:language>ru</dc:language>" in opf and "<dc:title>Book</dc:title>" in opf
    assert report == ['Picture "gone.png" is missing from the book file, so it was left out.']


def test_builtin_epub_details_and_cover(tmp_path):
    zf, _ = epub(tmp_path, book_with_details(), info_page=True)
    opf = zf.read("OEBPS/content.opf").decode()
    assert 'properties="cover-image"' in opf and "calibre:series" in opf and "Переводов" in opf
    assert "First line. Second line." in opf  # the annotation as the description
    assert "Серия:" in zf.read("OEBPS/info.xhtml").decode()


def test_zipped_epub(tmp_path):
    zf, _ = epub(tmp_path, fb2("<section><p>Inside the zip</p></section>"))
    zf.close()
    src = tmp_path / "novel.epub.zip"
    with zipfile.ZipFile(src, "w") as z:
        z.write(tmp_path / "book.epub", "novel.epub")
    assert m.is_epub(src) and not m.holds_books(src)
    out = m.default_output(src)
    assert out.name == "novel.fb2"
    m.convert_file(src, out)
    assert "Inside the zip" in out.read_text(encoding="utf-8")


def test_builtin_epub_library_details(tmp_path):
    text = book_with_details().replace(
        "<book-title>", '<genre>sf_fantasy</genre><genre>unrecognised</genre>'
                        '<date value="2001-05-03">2001</date><book-title>', 1)
    zf, _ = epub(tmp_path, text)
    opf = zf.read("OEBPS/content.opf").decode()
    # the genre's code (sf_fantasy) is written as its name, in the book's language
    assert re.search(r"<dc:subject>(Fantasy|Фэнтези)</dc:subject>", opf) and "unrecognised" not in opf
    assert "<dc:date>2001-05-03</dc:date>" in opf
    assert '<reference type="cover"' in opf


def test_builtin_epub_line_spacing(tmp_path):
    for spacing, css in (("standard", "line-height: 1.35;"), ("1.5", "line-height: 1.5;"),
                         ("double", "line-height: 2;"), ("reader", None)):
        sub = tmp_path / spacing
        sub.mkdir()
        zf, _ = epub(sub, fb2("<section><p>x</p></section>"), epub_spacing=spacing)
        with zf:
            style = zf.read("OEBPS/style.css").decode()
        assert (css in style) if css else ("line-height" not in style)
    with pytest.raises(ValueError):
        m.Options(epub_spacing="3")


def test_builtin_epub_keeps_joined_cells(tmp_path):
    zf, _ = epub(tmp_path, fb2(TABLES))
    pages = "".join(zf.read(n).decode() for n in zf.namelist() if n.endswith(".xhtml"))
    assert 'rowspan="2"' in pages and 'colspan="2"' in pages and 'colspan="9"' in pages


def test_builtin_epub_without_pictures_or_title_page(tmp_path):
    zf, report = epub(tmp_path, book_with_details(), pictures=False, title_page=False)
    assert not any(n.startswith("OEBPS/images/") for n in zf.namelist())
    assert "OEBPS/cover.xhtml" not in zf.namelist() and report == []


def test_epub_maker_is_builtin_by_default():
    assert m.Options().epub_maker == "builtin" and m.Options().text_encoding == "utf-8"


# ---------- 0.9.0: Word to FB2, remembered folder and format ----------
FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
HREF = "{http://www.w3.org/1999/xlink}href"


def word_to_fb2(tmp_path, doc, name="doc.docx"):
    src = tmp_path / name
    doc.save(src)
    report = []
    out = m.convert_file(src, m.default_output(src), report=report)
    assert out.suffix == ".fb2"
    import xml.etree.ElementTree as ET
    return ET.parse(out).getroot(), report


def check_sections(el):
    """The FB2 rule: a section holds either subsections or text, and no empty sections."""
    for sec in el.iter(FB + "section"):
        kinds = {c.tag for c in sec} - {FB + "title", FB + "epigraph", FB + "image", FB + "annotation"}
        assert kinds, "empty section"
        assert not (FB + "section" in kinds and len(kinds) > 1), "section mixes text and subsections"


def rich_document():
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = Document()
    doc.core_properties.title = "Пробный документ"
    doc.core_properties.author = "Иван Сергеевич Тургенев; Lev Tester"
    doc.core_properties.comments = "Аннотация."
    doc.add_paragraph("Пробный документ", style="Title")
    doc.add_paragraph("Вступление.")
    doc.add_heading("Первая глава", 1)
    doc.add_paragraph("Эпиграф.", style="Quote")
    doc.add_paragraph("Автор", style="Quote").alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p = doc.add_paragraph("Текст, ")
    p.add_run("жирный").bold = True
    p.add_run(", ")
    p.add_run("курсив").italic = True
    p.add_run().add_break()
    p.add_run("вторая строка. Ссылка: ")
    rid = doc.part.relate_to("https://example.org/",
                             "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                             is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rid)
    run = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "пример"
    run.append(t)
    link.append(run)
    p._p.append(link)
    for text in ("Яблоки", "Груши"):
        doc.add_paragraph(text, style="List Bullet")
    doc.add_heading("Подраздел", 2)
    buf = io.BytesIO(png(4, 4))
    doc.add_picture(buf)
    doc.add_paragraph("Подпись.")
    doc.add_heading("Вторая глава", 1)
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Шапка"
    table.cell(1, 0).text, table.cell(1, 1).text = "1", "2"
    return doc


def test_word_to_fb2(tmp_path):
    root, report = word_to_fb2(tmp_path, rich_document())
    assert report == []
    info = root.find(f"{FB}description/{FB}title-info")
    assert info.findtext(f"{FB}book-title") == "Пробный документ"
    assert [a.findtext(f"{FB}last-name") for a in info.findall(f"{FB}author")] == ["Тургенев", "Tester"]
    assert info.find(f"{FB}author/{FB}middle-name").text == "Сергеевич"
    assert info.findtext(f"{FB}lang") == "ru" and info.findtext(f"{FB}annotation/{FB}p") == "Аннотация."
    body = root.find(f"{FB}body")
    assert body.findtext(f"{FB}title/{FB}p") == "Пробный документ"
    check_sections(body)
    texts = ["".join(p.itertext()) for p in body.iter(FB + "p")]
    assert "Вступление." in texts and "• Яблоки" in texts and "вторая строка. Ссылка: пример" in texts
    epigraph = body.find(f".//{FB}epigraph")
    assert epigraph.findtext(f"{FB}p") == "Эпиграф." and epigraph.findtext(f"{FB}text-author") == "Автор"
    assert body.find(f".//{FB}strong").text == "жирный" and body.find(f".//{FB}emphasis").text == "курсив"
    assert body.find(f".//{FB}a").get(HREF) == "https://example.org/"
    assert body.find(f".//{FB}td").get("colspan") == "2"
    image = body.find(f".//{FB}image")
    binary = root.find(f"{FB}binary")
    assert image.get(HREF) == "#" + binary.get("id") and binary.get("content-type") == "image/png"


def test_word_template_texts_are_left_out(tmp_path):
    doc = Document()  # python-docx fills in author "python-docx" and comments "generated by python-docx"
    doc.add_paragraph("Text.")
    root, report = word_to_fb2(tmp_path, doc)
    info = root.find(f"{FB}description/{FB}title-info")
    assert info.find(f"{FB}annotation") is None
    assert "python-docx" not in "".join(info.find(f"{FB}author").itertext())


def test_fb2_to_word_and_back(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(book_with_details(), encoding="utf-8")
    m.convert_file(src, tmp_path / "book.docx", options=m.Options(info_page=True))
    report = []
    out = m.convert_file(tmp_path / "book.docx", tmp_path / "back.fb2", report=report)
    root = m.load_book(out)
    info = m.book_info(root)
    assert info["title"] == "Book" and info["series"] == "Образцы" and info["number"] == "7"
    assert info["translators"] == ["Пётр Переводов"]
    assert info["publish"] == {"publisher": "Пример", "city": "Москва", "year": "2026", "isbn": "978-5"}
    assert [p.text for p in info["annotation"]] == ["First line. Second line."]
    check_sections(root.find(f"{FB}body"))
    assert root.find(f"{FB}description/{FB}title-info/{FB}coverpage") is not None
    # The book's own table of contents and information page are not repeated in the text.
    text = "".join(root.find(f"{FB}body").itertext())
    assert "Серия:" not in text and "Содержание" not in text


def test_word_footnotes_become_notes(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(fb2(NOTES_BOOK, NOTE), encoding="utf-8")
    m.convert_file(src, tmp_path / "book.docx")
    out = m.convert_file(tmp_path / "book.docx", tmp_path / "back.fb2")
    root = m.load_book(out)
    link = root.find(f".//{FB}a[@type='note']")
    notes = root.findall(f"{FB}body")[1]
    assert notes.get("name") == "notes" and link.get(HREF) == "#" + notes.find(f"{FB}section").get("id")
    assert "The note." in "".join(notes.itertext())


@pytest.mark.parametrize("name, data, message", [
    ("old.doc", b"\xd0\xcf\x11\xe0", r"is not an old Word document \(\.doc\)"),
    ("broken.docx", b"not a zip", "is not a valid Word file"),
])
def test_unreadable_word_files(tmp_path, name, data, message):
    src = tmp_path / name
    src.write_bytes(data)
    with pytest.raises(m.ConversionError, match=message):
        m.convert_file(src, tmp_path / "out.fb2")


def test_word_file_becomes_fb2_or_another_format(tmp_path):
    src = tmp_path / "doc.docx"
    Document().save(src)
    assert m.default_output(src) == tmp_path / "doc.fb2"
    assert m.default_output(src, "pdf") == tmp_path / "doc.pdf"
    assert m.default_output(src, "docx") == tmp_path / "doc.fb2"  # not its own format
    with pytest.raises(m.ConversionError, match="A Word file can be converted to FB2, EPUB, KEPUB, AZW3, ODT, RTF, PDF, TXT, HTML "
                                                "or Markdown"):
        m.convert_file(src, tmp_path / "copy.docx")


def test_many_books_with_word_files(tmp_path):
    (tmp_path / "a.fb2").write_text(fb2("<section><p>x</p></section>"), encoding="utf-8")
    Document().save(tmp_path / "b.docx")
    plan = m.plan_batch(m.find_books([tmp_path / "a.fb2", tmp_path / "b.docx"]), tmp_path / "out", "txt")
    assert [out.name for _, out, _ in plan] == ["a.txt", "b.txt"]
    plan = m.plan_batch(m.find_books([tmp_path / "a.fb2", tmp_path / "b.docx"]), tmp_path / "out", "docx")
    assert [out.name for _, out, _ in plan] == ["a.docx", "b.fb2"]  # a Word file never becomes Word
    # A folder is searched for FB2 books only, so earlier Word results are not converted back.
    assert m.find_books([tmp_path]) == [tmp_path / "a.fb2"]


def test_settings_are_kept_together(monkeypatch, tmp_path):
    import fb2_i18n
    monkeypatch.setenv("APPDATA", str(tmp_path))
    assert fb2_i18n.load_settings() == {}
    assert fb2_i18n.save_language("ru")
    assert fb2_i18n.save_settings(format="pdf", input_folder="C:\\Books")
    assert fb2_i18n.load_settings() == {"language": "ru", "format": "pdf", "input_folder": "C:\\Books"}
    monkeypatch.setattr(fb2_i18n, "language", "en")


# ---------- 0.10.0: EPUB to FB2 ----------
CONTAINER = ('<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
             '<rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>'
             '</rootfiles></container>')
XHTML = '<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>x</title></head><body>{}</body></html>'


def make_epub(path, pages, extra=None, metadata=""):
    """A hand-made EPUB 2 book with an NCX table of contents; pages are (file name, nav title, body)."""
    items = "".join(f'<item id="p{i}" href="{name}" media-type="application/xhtml+xml"/>'
                    for i, (name, _, _) in enumerate(pages))
    spine = "".join(f'<itemref idref="p{i}"/>' for i in range(len(pages)))
    points = "".join(f'<navPoint id="n{i}" playOrder="{i + 1}"><navLabel><text>{title}</text></navLabel>'
                     f'<content src="{name}"/></navPoint>' for i, (name, title, _) in enumerate(pages))
    opf = ('<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="2.0" unique-identifier="id">'
           '<metadata xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:opf="http://www.idpf.org/2007/opf">'
           '<dc:title>Сказка</dc:title><dc:creator opf:role="aut">Иван Петров</dc:creator>'
           f'<dc:language>ru</dc:language><dc:identifier id="id">x1</dc:identifier>{metadata}</metadata>'
           f'<manifest><item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>{items}</manifest>'
           f'<spine toc="ncx">{spine}</spine></package>')
    ncx = ('<?xml version="1.0"?><ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">'
           f'<head/><docTitle><text>Сказка</text></docTitle><navMap>{points}</navMap></ncx>')
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", CONTAINER)
        zf.writestr("OEBPS/content.opf", opf)
        zf.writestr("OEBPS/toc.ncx", ncx)
        for name, _, body in pages:
            zf.writestr("OEBPS/" + name, XHTML.format(body))
        for name, data in (extra or {}).items():
            zf.writestr(name, data)
    return path


HAND_PAGES = [
    ("one.xhtml", "Глава первая",
     '<p>Начало<a href="notes.xhtml#f1" id="r1"><sup>1</sup></a> и <i>курсив</i>.</p>'
     '<div class="poem"><p>Строка один<br/>Строка два</p><p class="text-author">Автор</p></div>'
     '<blockquote><p>Цитата</p></blockquote><p style="text-align:center">* * *</p><p>Конец.</p>'),
    ("two.xhtml", "Глава вторая", "<h2>Глава вторая</h2><p>Текст второй главы.</p>"),
    ("notes.xhtml", "Примечания",
     '<aside epub:type="footnote" id="f1" xmlns:epub="http://www.idpf.org/2007/ops">'
     '<p><a href="one.xhtml#r1">1</a> Текст сноски.</p></aside>'),
]


def epub_to_fb2(tmp_path, src):
    report = []
    out = m.convert_file(src, m.default_output(src), report=report)
    assert out.suffix == ".fb2"
    return m.load_book(out), report


def test_fb2_to_epub_and_back(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(book_with_details(), encoding="utf-8")
    book = m.convert_file(src, tmp_path / "copy.epub", options=m.Options(epub_maker="builtin", info_page=True))
    root, _ = epub_to_fb2(tmp_path, book)
    info = m.book_info(root)
    assert info["title"] == "Book" and info["series"] == "Образцы" and info["number"] == "7"
    assert info["translators"] == ["Пётр Переводов"]
    assert info["publish"] == {"publisher": "Пример", "city": "Москва", "year": "2026", "isbn": "978-5"}
    assert [p.text for p in info["annotation"]] == ["First line. Second line."]
    assert root.find(f"{FB}description/{FB}title-info/{FB}coverpage") is not None
    body = root.find(f"{FB}body")
    check_sections(body)
    titles = [" ".join("".join(t.itertext()).split()) for t in body.iter(f"{FB}title")]
    assert {"One", "One.1", "One.1.1", "Two"} <= set(titles)
    text = "".join(body.itertext())
    assert "Серия:" not in text and "Содержание" not in text


def test_fb2_to_epub_and_back_keeps_notes_and_poems(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(fb2(NOTES_BOOK, NOTE), encoding="utf-8")
    book = m.convert_file(src, tmp_path / "copy.epub", options=m.Options(epub_maker="builtin"))
    root, _ = epub_to_fb2(tmp_path, book)
    link = root.find(f".//{FB}a[@type='note']")
    notes = root.findall(f"{FB}body")[1]
    assert notes.get("name") == "notes" and link.get(HREF) == "#" + notes.find(f"{FB}section").get("id")
    assert "The note." in "".join(notes.itertext())
    assert [v.text for v in root.iter(f"{FB}v")] == ["Line one", "Line two"]
    assert "Quoted" in "".join(root.find(f".//{FB}cite").itertext())
    check_sections(root.find(f"{FB}body"))


def test_hand_made_epub(tmp_path):
    src = make_epub(tmp_path / "tale.epub", HAND_PAGES,
                    metadata='<meta name="calibre:series" content="Сказки"/>'
                             '<meta name="calibre:series_index" content="2.0"/>')
    root, report = epub_to_fb2(tmp_path, src)
    assert report == []
    info = m.book_info(root)
    assert info["title"] == "Сказка" and info["series"] == "Сказки" and info["number"] == "2"
    assert root.find(f".//{FB}title-info/{FB}lang").text == "ru"
    body = root.find(f"{FB}body")
    check_sections(body)
    titles = ["".join(t.itertext()).strip() for t in body.iter(f"{FB}title")]
    assert titles.count("Глава первая") == 1 and titles.count("Глава вторая") == 1
    assert [v.text for v in body.iter(f"{FB}v")] == ["Строка один", "Строка два"]
    assert body.find(f".//{FB}poem/{FB}text-author").text == "Автор"
    assert body.find(f".//{FB}cite") is not None and body.find(f".//{FB}subtitle") is not None
    assert body.find(f".//{FB}emphasis").text == "курсив"
    notes = root.findall(f"{FB}body")[1]
    assert "".join(notes.itertext()).strip().endswith("Текст сноски.")
    assert "Примечания" not in "".join(body.itertext())
    link = body.find(f".//{FB}a[@type='note']")
    assert link.get(HREF) == "#" + notes.find(f"{FB}section").get("id")


def test_copy_protected_epub(tmp_path):
    encryption = ('<encryption xmlns="urn:oasis:names:tc:opendocument:xmlns:container" '
                  'xmlns:enc="http://www.w3.org/2001/04/xmlenc#"><enc:EncryptedData>'
                  '<enc:EncryptionMethod Algorithm="http://www.w3.org/2001/04/xmlenc#aes128-cbc"/>'
                  '<enc:CipherData><enc:CipherReference URI="OEBPS/one.xhtml"/></enc:CipherData>'
                  '</enc:EncryptedData></encryption>')
    src = make_epub(tmp_path / "locked.epub", HAND_PAGES, {"META-INF/encryption.xml": encryption})
    with pytest.raises(m.ConversionError, match="copy-protected"):
        m.convert_file(src, tmp_path / "locked.fb2")


def test_broken_epub(tmp_path):
    src = tmp_path / "broken.epub"
    src.write_bytes(b"not a zip")
    with pytest.raises(m.ConversionError, match="is not a valid EPUB book"):
        m.convert_file(src, tmp_path / "broken.fb2")


def test_epub_formats(tmp_path):
    src = make_epub(tmp_path / "tale.epub", HAND_PAGES)
    assert m.default_output(src) == tmp_path / "tale.fb2"
    assert m.default_output(src, "docx") == tmp_path / "tale.docx"
    assert m.default_output(src, "epub") == tmp_path / "tale.fb2"  # an EPUB book is not made again
    with pytest.raises(m.ConversionError, match="can be converted to FB2, KEPUB, AZW3, DOCX, ODT, RTF, PDF, TXT, HTML "
                                                "or Markdown"):
        m.convert_file(src, tmp_path / "again.epub")
    plan = m.plan_batch(m.find_books([src]), tmp_path / "out", "pdf")
    assert [out.name for _, out, _ in plan] == ["tale.pdf"]
    plan = m.plan_batch(m.find_books([src]), tmp_path / "out", "epub")
    assert [out.name for _, out, _ in plan] == ["tale.fb2"]


def test_epub_to_word(tmp_path):
    src = make_epub(tmp_path / "tale.epub", HAND_PAGES)
    report = []
    doc = Document(m.convert_file(src, tmp_path / "tale.docx", report=report))
    assert report == []
    text = [p.text for p in doc.paragraphs]
    assert "Глава первая" in text and "Глава вторая" in text and "Конец." in text
    assert doc.core_properties.title == "Сказка" and doc.core_properties.author == "Иван Петров"
    xml = zipfile.ZipFile(tmp_path / "tale.docx").read("word/footnotes.xml").decode()
    assert "Текст сноски." in xml


def test_epub_to_text(tmp_path):
    src = make_epub(tmp_path / "tale.epub", HAND_PAGES)
    out = m.convert_file(src, tmp_path / "tale.txt", options=m.Options(text_encoding="windows-1251"))
    text = out.read_bytes().decode("cp1251")
    assert "Глава вторая" in text and "Строка один" in text and "[1] Текст сноски." in text


def test_epub_on_the_command_line(tmp_path, monkeypatch):
    src = make_epub(tmp_path / "tale.epub", HAND_PAGES)
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", str(src)])
    m.main()
    assert (tmp_path / "tale.fb2").exists()
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", "-f", "txt", str(src)])
    m.main()
    assert (tmp_path / "tale.txt").exists()


@pytest.mark.parametrize("english, russian", [
    ("An EPUB book can be converted to FB2, DOCX, RTF, PDF, TXT, HTML or Markdown; the result's name must end "
     "in .fb2, .docx, .rtf, .pdf, .txt, .html or .md.", "Книгу EPUB можно конвертировать в FB2, DOCX, RTF, PDF, "
     "TXT, HTML или Markdown; имя результата должно оканчиваться на .fb2, .docx, .rtf, .pdf, .txt, .html или .md."),
    ("x.epub is copy-protected (DRM), so it cannot be read. Only EPUB books without copy protection can be "
     "converted.", "Книга x.epub защищена от копирования (DRM), поэтому её нельзя прочитать. Конвертировать "
     "можно только книги EPUB без защиты от копирования."),
    ("x.epub is not a valid EPUB book: no list of contents", "x.epub — некорректная книга EPUB: no list of contents"),
    ('Page "a.xhtml" has errors; it was read as far as possible.',
     "На странице «a.xhtml» есть ошибки; она прочитана, насколько это возможно."),
])
def test_russian_epub_messages(monkeypatch, english, russian):
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(english) == russian


# ---------- 0.11.0: PDF without LibreOffice ----------
def pdf(tmp_path, text, **options):
    pytest.importorskip("reportlab")
    import fb2_pdf
    if not fb2_pdf.font_index():
        pytest.skip("no TrueType fonts on this computer")
    src = tmp_path / "book.fb2"
    src.write_text(text, encoding="utf-8")
    root = m.load_book(src)
    writer = fb2_pdf.PdfWriter(root, m.Options(pdf_maker="builtin", **options))
    out = tmp_path / "book.pdf"
    report = writer.write(out)
    return writer, out.read_bytes(), report


def long_notes_book(count=40):
    words = "Съешь же ещё этих мягких французских булок да выпей чаю. " * 12
    body = "".join(f'<p>{words}Сноска<a l:href="#n{i}" type="note">[{i}]</a>.</p>' for i in range(1, count + 1))
    notes = "".join(f'<section id="n{i}"><title><p>{i}</p></title><p>Текст сноски {i}. {words[:40 * (i % 4)]}</p>'
                    "</section>" for i in range(1, count + 1))
    return fb2(f"<section><title><p>Глава</p></title>{body}</section>", notes)


def test_builtin_pdf(tmp_path):
    writer, data, report = pdf(tmp_path, fb2(NOTES_BOOK, NOTE))
    assert data.startswith(b"%PDF-") and b"/Outlines" in data and b"/Helvetica" not in data
    assert writer.footnoted == {"n1": 1} and writer.note_pages[1][0] == writer.note_pages[1][1]
    entries = writer.toc_object._entries
    assert [(e[0], e[1]) for e in entries] == [(0, "One Second line"), (0, "Two"), (1, "Two.1")]
    assert report == ['Picture "gone.png" is missing from the book file, so it was left out.']


def test_builtin_pdf_footnotes_stay_on_their_page(tmp_path):
    writer, _, _ = pdf(tmp_path, long_notes_book())
    assert len(writer.note_pages) == 40
    assert all(mark == text for mark, text in writer.note_pages.values())
    assert max(text for _, text in writer.note_pages.values()) > 3  # the book has many pages


def test_builtin_pdf_endnotes(tmp_path):
    body = ('<section><title><p>T</p></title><table><tr><td>Cell<a l:href="#n1" type="note">[1]</a></td></tr></table>'
            '<p>Text<a l:href="#n2" type="note">[2]</a></p></section>')
    notes = ('<section id="n1"><title><p>1</p></title><p>From a table.</p></section>'
             '<section id="n2"><title><p>2</p></title><p>Footnote.</p></section>'
             '<section id="n3"><title><p>3</p></title><p>Nobody points here.</p></section>')
    writer, _, _ = pdf(tmp_path, fb2(body, notes))
    assert writer.footnoted == {"n2": 1}
    writer, _, _ = pdf(tmp_path, fb2(body, notes), footnotes=False)
    assert writer.footnoted == {}


def test_builtin_pdf_tables_details_and_layout(tmp_path):
    writer, data, _ = pdf(tmp_path, book_with_details(), info_page=True, paper="a5", margins=1.5, font_size=12)
    assert b"/MediaBox [ 0 0 419.5276 595.2756 ]" in data
    writer, data, _ = pdf(tmp_path, fb2(TABLES), toc=False, pictures=False, title_page=False)
    assert data.startswith(b"%PDF-") and writer.toc_flow is None and writer.pictures == {}


def test_builtin_pdf_missing_font(tmp_path):
    _, _, report = pdf(tmp_path, fb2("<section><p>Текст</p></section>"), font="No Such Font 123")
    assert len(report) == 1 and report[0].startswith('The font "No Such Font 123" was not found on this computer, so ')


def test_pdf_maker_is_builtin_by_default(tmp_path, monkeypatch):
    import sys
    import fb2_i18n
    assert m.Options().pdf_maker == "builtin"
    with pytest.raises(ValueError):
        m.Options(pdf_maker="other")
    src = tmp_path / "book.fb2"
    src.write_text(fb2(TWO_CHAPTERS), encoding="utf-8")
    monkeypatch.setitem(sys.modules, "fb2_pdf", None)  # as if the ReportLab package were not installed
    with pytest.raises(m.ConversionError, match="ReportLab") as error:
        m.convert_file(src, tmp_path / "book.pdf")
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(str(error.value)).startswith("Для создания PDF")


def test_russian_pdf_messages(monkeypatch):
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(
        "PDF output needs LibreOffice, which was not found. It is free: https://www.libreoffice.org/download/ "
        "Or let this program make the PDF file itself: --pdf-maker builtin (in the interface: Settings).") == (
        "Для формата PDF нужна программа LibreOffice, а она не найдена. Её можно скачать бесплатно: "
        "https://www.libreoffice.org/download/ Кроме того, эта программа может создать файл PDF сама: "
        "--pdf-maker builtin (в интерфейсе: «Настройки»).")
    assert fb2_i18n.message('The font "X" was not found on this computer, so Arial was used.') == (
        "Шрифт «X» не найден на этом компьютере, поэтому использован Arial.")
    assert fb2_i18n.message("3 different characters are not in the font Arial, so they show as empty boxes "
                            "(for example: ぁあぃ).") == (
        "В шрифте Arial отсутствуют некоторые символы (3), поэтому вместо них отображаются пустые квадратики. Например: ぁあぃ.")


def test_builtin_pdf_huge_paragraph(tmp_path):
    pytest.importorskip("reportlab")
    import fb2_pdf
    markup = "<b>" + "слово " * 3000 + "</b><i>" + "x" * 9000 + '</i> <a href="#k">ссылка</a> конец'
    parts = fb2_pdf.split_markup(markup)
    assert len(parts) > 3 and all(p.count("<b>") == p.count("</b>") for p in parts)
    assert "".join(re.sub("<[^>]+>", "", p) for p in parts).replace(" ", "") == re.sub(
        "<[^>]+>", "", markup).replace(" ", "")
    assert '<a href="#k">ссылка</a>' in parts[-1]
    words = "Слово " * 4000
    writer, data, _ = pdf(tmp_path, fb2(f'<section><p>{words}<a l:href="#n1" type="note">[1]</a> {words}</p></section>',
                                        NOTE))
    assert writer.note_pages[1][0] == writer.note_pages[1][1]
