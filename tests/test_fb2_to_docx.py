"""Tests for fb2_to_docx. Run with: python -m pytest"""
import base64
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
    assert tail == ["Notes", "2", "Unused."]
    assert ("Heading 1", "Notes") in texts(doc)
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
    (b'<?xml version="1.0"?><svg xmlns="http://www.w3.org/2000/svg"/>', "SVG drawing"),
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


def test_picture_in_a_note_is_reported(tmp_path):
    data = base64.b64encode(png(4, 4)).decode()
    body = '<section><p>x<a l:href="#n1" type="note">1</a></p></section>'
    notes = '<section id="n1"><p>See <image l:href="#pic"/></p></section>'
    extra = f'<binary id="pic" content-type="image/png">{data}</binary>'
    _, report = convert_report(tmp_path, fb2(body, notes, extra=extra))
    assert len(report) == 1 and "inside a note" in report[0]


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
    out = m.convert_file(src, tmp_path / "book.epub")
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
    assert ("Normal", "a b[1]") in texts(doc)  # the second reference stays a marker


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
