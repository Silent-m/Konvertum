"""Files built in an unusual way: they are converted in reasonable time, and what is wrong with them is said plainly."""
import pathlib
import sys
import time
import zipfile
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_to_docx as m  # noqa: E402
import fb2_typed  # noqa: E402
import odt_prepare  # noqa: E402
import word_index  # noqa: E402
from test_fb3 import fb3, png  # noqa: E402
from test_flat_and_strict_files import SPACES  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"


def word_file(path, body):
    types = ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" '
             'ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
             'ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.'
             'openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/></Relationships>')
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", f'<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr/></w:body></w:document>')
    return path


@pytest.mark.parametrize("line", (
    "Phone 0033123456789012345678901234)", "Whales " + "m" * 60 + "!", "Whales, " + "1" * 1900 + ")"))
def test_a_line_of_an_index_with_a_long_number_is_read_at_once(line):
    index = word_index.Index()
    index.add(("whales",), "place")
    start = time.monotonic()
    assert index.line(line, 1) is None
    assert time.monotonic() - start < 5


@pytest.mark.parametrize("line, pages", (
    ("Whales, 7, 12", ", 7, 12"), ("Whales\t77", "\t77"), ("Whales, 1-2, 3–4; xii", ", 1-2, 3–4; xii"),
    ("Whales, 7. See also Fish", ", 7"), ("Whales, A-12, 3.14", ", A-12, 3.14"), ("Whales 5 9", " 5 9")))
def test_the_page_numbers_of_a_line_of_an_index_are_found(line, pages):
    index = word_index.Index()
    index.add(("whales",), "place")
    start, end, names = index.line(line, 1)
    assert line[start:end] == pages and names == ["place"]


def test_many_large_first_letters_one_after_the_other(tmp_path):
    letter = (f'<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3"/></w:pPr><w:r><w:rPr><w:sz w:val="120"/></w:rPr>'
              f'<w:t>O</w:t></w:r></w:p>')
    book = word_file(tmp_path / "a.docx", letter * 4000 + "<w:p><w:r><w:t>nce upon a time</w:t></w:r></w:p>" + letter
                     + "<w:p><w:r><w:t>nly this</w:t></w:r></w:p>")
    start = time.monotonic()
    m.convert_file(book, tmp_path / "a.txt")
    assert time.monotonic() - start < 30
    text = (tmp_path / "a.txt").read_text(encoding="utf-8")
    assert "Once upon a time" in text and "Only this" in text and text.count("O") == 4001


def test_many_parts_of_an_fb3_book_that_belong_to_its_sample_only(tmp_path):
    parts = "".join(f'<section output="trial-only"><p>Sample {n}<note href="n{n}">1</note></p></section>' for n in range(6000))
    notes = "".join(f'<notebody id="n{n}"><p>Note {n}</p></notebody>' for n in range(6000))
    book = fb3(tmp_path / "a.fb3", f'{parts}<section><p>The text<note href="n7">1</note>.</p></section><notes>{notes}</notes>')
    start = time.monotonic()
    root, _ = m.fb2_source(book)
    assert time.monotonic() - start < 20
    text = etree.tostring(root, encoding="unicode")
    assert "The text" in text and "Note 7" in text and "Sample" not in text and "Note 8<" not in text


def test_an_fb3_book_without_text_is_refused_as_such(tmp_path):
    with pytest.raises(m.ConversionError, match="is not a valid FB3 book: it has no text"):
        m.fb2_source(fb3(tmp_path / "a.fb3", ""))


def test_a_picture_of_an_fb3_book_that_cannot_be_unpacked_is_left_out(tmp_path):
    book = fb3(tmp_path / "a.fb3", '<section><p>Words <img src="pic"/></p></section>', pic=png())
    data = bytearray(book.read_bytes())
    for mark, at in ((b"PK\x01\x02", 10), (b"PK\x03\x04", 8)):  # the picture is said to be packed in an unknown way
        place = data.find(mark)
        while place >= 0:
            if b"fb3/img/pic.png" in data[place:place + 80]:
                data[place + at:place + at + 2] = (9).to_bytes(2, "little")
            place = data.find(mark, place + 4)
    book.write_bytes(data)
    root, warnings = m.fb2_source(book)
    assert "Words" in etree.tostring(root, encoding="unicode")
    assert any("was left out" in warning for warning in warnings)


def paragraph(inside):
    root = etree.fromstring(f'<text:p xmlns:text="{TEXT}">{inside}</text:p>')
    return next(root.iter("{%s}alphabetical-index-mark-start" % TEXT))


@pytest.mark.parametrize("inside, words", (
    ('a <text:alphabetical-index-mark-start text:id="1"/>blue <text:span>wh<text:span>al</text:span>es'
     '<text:alphabetical-index-mark-end text:id="1"/> x</text:span> y', "blue whales"),
    ('a <text:span><text:alphabetical-index-mark-start text:id="1"/>blue</text:span> whale'
     '<text:alphabetical-index-mark-end text:id="1"/> y', "blue whale"),
    ('<text:alphabetical-index-mark-start text:id="1"/><text:alphabetical-index-mark-end text:id="1"/>', ""),
    ('<text:alphabetical-index-mark-start text:id="1"/>' + "x" * 1500 + '<text:alphabetical-index-mark-end text:id="1"/>', ""),
    ('<text:alphabetical-index-mark-start text:id="1"/>' + "<text:s/>" * 3000 + "far"
     + '<text:alphabetical-index-mark-end text:id="1"/>', "")))
def test_the_words_between_the_two_marks_of_an_entry_of_an_index(inside, words):
    assert odt_prepare.marked(paragraph(inside)) == words


def test_many_entries_of_an_index_marked_in_one_paragraph(tmp_path):
    marks = "".join(f'<text:alphabetical-index-mark-start text:id="i{n}"/>w ' for n in range(12000))
    lines = "".join(f"<text:p>w{n}\t{n}</text:p>" for n in range(100))
    (tmp_path / "a.fodt").write_text(
        f'<?xml version="1.0" encoding="UTF-8"?>\n<office:document {SPACES} office:version="1.3" '
        f'office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text><text:p>{marks}</text:p>'
        f'<text:alphabetical-index text:name="I"><text:index-body>{lines}</text:index-body></text:alphabetical-index>'
        f"<text:p>The end<office:binary-data>AAAA</office:binary-data> of it.</text:p></office:text></office:body>"
        f"</office:document>", encoding="utf-8")
    start = time.monotonic()
    m.convert_file(tmp_path / "a.fodt", tmp_path / "a.txt")
    assert time.monotonic() - start < 30
    assert "The end of it." in (tmp_path / "a.txt").read_text(encoding="utf-8")


class WindowsPath(pathlib.PureWindowsPath):
    """A path as Windows reads it, on a computer where nothing of it is there."""

    def is_dir(self):
        return False

    def exists(self):
        return False


@pytest.mark.parametrize("typed, result", (
    ("Q:", "Q:War and Peace.docx"), (r"\\server\share", r"\\server\share\War and Peace.docx"),
    ("out", r"C:\Books\out.docx"), (r"Q:\new\name.pdf", r"Q:\new\name.pdf")))
def test_an_output_typed_without_a_name_gets_the_usual_one(monkeypatch, typed, result):
    monkeypatch.setattr(fb2_typed, "Path", WindowsPath)
    monkeypatch.setattr(m, "Path", WindowsPath)
    assert str(fb2_typed.output_file(typed, WindowsPath(r"C:\Books\War and Peace.fb2"), "docx")) == result
