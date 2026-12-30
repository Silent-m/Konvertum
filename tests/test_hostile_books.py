"""Tests that specially made files are read quickly, or refused, without filling the memory.
Run with: python -m pytest"""
import io
import struct
import sys
import time
import zipfile
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import docx_to_fb2  # noqa: E402
import fb2_encoding  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import fb2_update  # noqa: E402
import html_to_fb2  # noqa: E402
import mobi_to_fb2  # noqa: E402
import rtf_to_fb2  # noqa: E402
import zip_limits  # noqa: E402
from test_fb2_to_docx import fb2  # noqa: E402
from test_kindle import index_records, kindle_file  # noqa: E402
from test_odt_doc import odt_bytes  # noqa: E402

LIMIT = 60  # seconds; the slowest needs 6 to 15, depending on the computer; each took minutes or never ended


@pytest.fixture(autouse=True)
def quick():
    start = time.monotonic()
    yield
    assert time.monotonic() - start < LIMIT


def convert(tmp_path, name, data, fmt="txt"):
    src = tmp_path / name
    src.write_bytes(data)
    out = tmp_path / f"result.{fmt}"
    m.convert_file(str(src), str(out), report=[])
    return out


def archive(files):
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buffer.getvalue()


def epub(body, css="", extra=None):
    return archive({
        "META-INF/container.xml": '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                                  '<rootfile full-path="c.opf"/></rootfiles></container>',
        "c.opf": '<package xmlns="http://www.idpf.org/2007/opf"><metadata/><manifest>'
                 '<item id="p" href="p.xhtml" media-type="application/xhtml+xml"/>'
                 '<item id="c" href="s.css" media-type="text/css"/></manifest><spine><itemref idref="p"/></spine></package>',
        "p.xhtml": f'<html xmlns="http://www.w3.org/1999/xhtml"><body>{body}</body></html>', "s.css": css, **(extra or {})})


def test_long_declaration(tmp_path):
    with pytest.raises(m.ConversionError):
        convert(tmp_path, "b.fb2", b"<?xml" + b' encoding="x"' * 80000)


@pytest.mark.parametrize("name", ["punycode", "utf-7", "unicode_escape", "idna"])
def test_encodings_that_are_not_for_books(tmp_path, name):
    assert not fb2_encoding.is_for_books(name)
    page = f'<html><head><meta charset="{name}"></head><body><p>text</p>{"b9" * 200000}</body></html>'.encode()
    assert "text" in convert(tmp_path, "b.html", page).read_text(encoding="utf-8")


def test_encodings_for_books():
    assert all(map(fb2_encoding.is_for_books, ("utf-8", "windows-1251", "koi8-r", "cp866", "utf-16", "shift_jis")))


@pytest.mark.parametrize("css", ["/* " * 400000, "a " * 400000, ".x { font-style: italic } /* " + "/* " * 9])
def test_style_sheet_without_ends(tmp_path, css):
    assert "word" in convert(tmp_path, "b.epub", epub('<p class="x">word</p>', css)).read_text(encoding="utf-8")


def test_style_sheet_rules_are_read(tmp_path):
    css = "@media print { .no { color: red } } /* .i { } */ p.i, .j { font-style: italic } .b{font-weight:bold}"
    out = convert(tmp_path, "b.epub", epub('<p>a <span class="i">one</span> <span class="j">two</span> '
                                           '<span class="b">three</span></p>', css), "fb2").read_text(encoding="utf-8")
    assert "<emphasis>one</emphasis> <emphasis>two</emphasis> <strong>three</strong>" in out


def test_protection_list_is_measured(tmp_path, monkeypatch):
    monkeypatch.setattr(zip_limits, "MAX_ELEMENTS", 1000)
    with pytest.raises(m.ConversionError, match="too many elements"):
        convert(tmp_path, "b.epub", epub("<p>x</p>", extra={"META-INF/encryption.xml": "<a>" + "<b/>" * 5000 + "</a>"}))


@pytest.mark.parametrize("name, part", [("word/document.dat", b"<w:p/>"), ("word/document.xml", b"<w:p />"),
                                        ("word/_rels/document.xml.rels", b"<Relationship/>")])
def test_word_parts_of_any_name_are_measured(tmp_path, monkeypatch, name, part):
    monkeypatch.setattr(docx_to_fb2, "MAX_ELEMENTS", 1000)
    monkeypatch.setattr(docx_to_fb2, "MAX_PART_ENTRIES", 1000)
    src = tmp_path / "b.docx"
    src.write_bytes(archive({name: part * 2000}))
    with pytest.raises(zip_limits.TooManyElements):
        docx_to_fb2.unpacked_size(src)


OFFICE = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' \
         'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" ' \
         'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"'


def test_repeated_rows_inside_repeated_rows(tmp_path):
    body = "<text:p>x</text:p>"
    for _ in range(4):
        body = ('<table:table><table:table-row table:number-rows-repeated="100"><table:table-cell>' + body
                + "</table:table-cell></table:table-row></table:table>")
    content = f"<office:document-content {OFFICE}><office:body><office:text>{body}</office:text></office:body>" \
              "</office:document-content>"
    with pytest.raises(m.ConversionError, match="too many elements"):
        convert(tmp_path, "b.odt", odt_bytes(content))


def test_numbers_that_python_does_not_read():
    assert [zip_limits.is_number(v) for v in ("12", "²", "9" * 5000, "", None, "-1")] == [True] + [False] * 5
    names = ["p10.png", "p²1.png", "9" * 5000 + ".png", "p2.png", "p02b.png"]
    assert sorted(names, key=html_to_fb2.natural_key)[1:4] == ["p2.png", "p02b.png", "p10.png"]


def test_odd_numbers_in_a_book(tmp_path):
    text = convert(tmp_path, "b.epub", epub(f'<ol start="²"><li value="{"9" * 5000}">word</li></ol>')).read_text("utf-8")
    assert "word" in text


def test_rtf_code_page_that_does_not_exist(tmp_path):
    assert rtf_to_fb2.codepage(99999) == "cp1252" and rtf_to_fb2.codepage(1251) == "cp1251"
    assert "café" in convert(tmp_path, "b.rtf", b"{\\rtf1\\ansicpg99999 caf\\'e9\\par}").read_text("utf-8")


def test_large_table_with_a_joined_cell(tmp_path):
    rows = "<tr><td>a</td><td>b</td><td>c</td></tr>" * 1500
    out = convert(tmp_path, "b.fb2", fb2(f'<table><tr><td colspan="2">joined</td><td>x</td></tr>{rows}</table>')
                  .encode("utf-8"), "docx")
    table = m.Document(str(out)).tables[0]
    assert len(table.rows) == 1501 and table.cell(0, 1).text == "joined" and table.cell(1500, 2).text == "c"


def test_paragraph_of_very_many_pieces(tmp_path):
    out = convert(tmp_path, "b.epub", epub("<p>" + "<span>one </span><i>two</i><span> </span>" * 3
                                           + "<span>word </span>" * 100000 + "</p>"), "fb2")
    text = "".join(etree.parse(str(out)).getroot().itertext())
    assert "one two one two one two word word" in text and text.count("word ") >= 99999


def test_page_with_very_many_comments(tmp_path):
    page = "<html><body><p>" + "word <!-- c -->" * 100000 + "</p></body></html>"
    assert convert(tmp_path, "b.html", page.encode()).read_text("utf-8").count("word") == 100000


# ---------- Kindle ----------
def kindle(html, **options):
    return kindle_file(b"<html><head></head><body>" + html + b"</body></html>", compression=1, **options)


@pytest.mark.parametrize("html", [
    b"<guide " * 200000, b"<img " * 200000 + b">", b"<p>x</p>" + b" " * 600000 + b"<p>y</p>",
    b"".join(b"<p><a filepos=%010d>x</a> word</p>" % (i * 40 + 30) for i in range(5000)),
    b"<a filepos=" + b"9" * 6000 + b">x</a>"], ids=["guide", "pictures", "spaces", "links", "digits"])
def test_kindle_text_without_ends(tmp_path, html):
    convert(tmp_path, "b.mobi", kindle(b"<p>word</p>" + html))


def test_anchors_go_to_the_right_places():
    text = b"<p>one</p><p>two</p>tail"
    done, moved = mobi_to_fb2.insert_anchors(text, [12, 0, 13, 10, 999])
    a = [b'<a id="k%d"></a>' % n for n in (0, 10, 12, 13, 999)]
    assert done == a[0] + b"<p>one</p>" + a[1] + a[2] + b"<p>" + a[3] + b"two</p>tail" + a[4]
    assert moved == {0: 0, 10: 10, 12: 10, 13: 13, 999: len(text)}


def test_anchors_at_the_end_of_a_page_go_to_the_next():
    a = '<a id="k1"></a> <a id="k2"></a>\n'
    assert mobi_to_fb2.split_pages(f"<p>x</p>\n{a}<mbp:pagebreak/><p>y</p>", []) == ["<p>x</p>", f"\n{a}<p>y</p>"]


@pytest.mark.parametrize("what", ["pages", "styles"])
def test_kindle_parts_that_share_text_are_refused(tmp_path, what):
    page = b"<html><body>" + b"<p>word</p>" * 1000 + b"</body></html>"
    pages = 500 if what == "pages" else 1
    flows = [(0, len(page))] + ([(0, len(page))] * 500 if what == "styles" else [])
    fdst = b"FDST" + struct.pack(">LL", 12, len(flows)) + b"".join(struct.pack(">LL", *f) for f in flows)
    skeletons = index_records([(b"S%05d" % i, {1: [0], 6: [0, len(page)]}) for i in range(pages)], [(1, 1, 1), (6, 2, 2)])
    fragments = index_records([(b"0", {6: [0, 0]})], [(6, 2, 8)])
    with pytest.raises(m.ConversionError, match="damaged"):
        convert(tmp_path, "b.azw3", kindle_file(page, version=8, kf8=(fdst, skeletons, fragments), compression=1))


# ---------- many books, other programs ----------
def test_many_books_of_one_name(tmp_path):
    books = [tmp_path / str(i) / "book.fb2" for i in range(1500)]
    outs = [out for _, out, _ in m.plan_batch(books, str(tmp_path / "out"), "docx")]
    assert len({str(o).lower() for o in outs}) == 1500 and outs[1].name == "book (2).docx"


def test_other_programs_get_their_own_libraries(monkeypatch):
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setenv("LD_LIBRARY_PATH", "/tmp/_MEI1")
    monkeypatch.delenv("LD_LIBRARY_PATH_ORIG", raising=False)
    assert "LD_LIBRARY_PATH" not in fb2_update.outside_environment()
    monkeypatch.setenv("LD_LIBRARY_PATH_ORIG", "/opt/lib")
    assert fb2_update.outside_environment()["LD_LIBRARY_PATH"] == "/opt/lib"


# ---------- old Word documents ----------
class Damaged(Exception):
    pass


@pytest.mark.parametrize("pieces, fine", [(1, True), (50, False)])
def test_old_word_text_pieces_do_not_share_text(pieces, fine):
    import doc_to_fb2
    doc = doc_to_fb2.Document.__new__(doc_to_fb2.Document)
    doc.word = b"word " * 200
    doc.ole = type("Ole", (), {"damaged": lambda self: Damaged()})()
    plc = struct.pack(f"<{pieces + 1}I", *(1000 * k for k in range(pieces + 1))) + \
        struct.pack("<HIH", 0, 0x40000000, 0) * pieces
    doc.part = lambda index: b"\2" + struct.pack("<I", len(plc)) + plc
    if fine:
        doc.read_pieces()
        assert doc.text == "word " * 200
    else:
        with pytest.raises(Damaged):
            doc.read_pieces()


def test_a_text_file_whose_lines_are_all_set_in_is_read_quickly(tmp_path):
    """Such a file is one long quotation; whether the quotation has its author is not looked up for every line."""
    src, out = tmp_path / "a.txt", tmp_path / "a.fb2"
    src.write_text("\n".join(f"    Line {i} of the text." for i in range(60000)), encoding="utf-8")
    start = time.monotonic()
    m.convert_file(src, out, report=[])
    assert time.monotonic() - start < LIMIT / 3  # it took three times the limit
    assert out.read_text(encoding="utf-8").count("Line ") == 60000
