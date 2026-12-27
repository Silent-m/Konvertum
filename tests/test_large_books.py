"""Books with very many links, notes, lines or pieces in one place; results that another program takes away or holds
open; folders that lead back to themselves; and text boxes, links and notes of Word and RTF files.
Run with: python -m pytest"""
import io
import os
import struct
import sys
import time
from pathlib import Path
from types import SimpleNamespace

import docx
import pytest
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from lxml import etree
from lxml import html as lxml_html
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import doc_to_fb2  # noqa: E402
import docx_extras  # noqa: E402
import docx_to_fb2  # noqa: E402
import epub_to_fb2  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_markdown  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import mobi_to_fb2 as mobi  # noqa: E402
import rtf_to_fb2  # noqa: E402
import txt_to_fb2  # noqa: E402
import zip_limits  # noqa: E402
from test_fb2_to_docx import fb2  # noqa: E402
from test_hostile_books import convert, epub  # noqa: E402
from test_kindle import kindle_file  # noqa: E402

LIMIT = 15  # seconds, far more than most of these need
MORE_TIME = {"test_tag_with_very_many_attributes_is_refused": 75, "test_description_with_very_many_attributes": 75}


@pytest.fixture(autouse=True)
def quick(request):
    start = time.monotonic()
    yield
    assert time.monotonic() - start < MORE_TIME.get(request.node.name, LIMIT)


def png(color="red"):
    out = io.BytesIO()
    Image.new("RGB", (40, 30), color).save(out, "PNG")
    out.seek(0)
    return out


# ---------- files and folders ----------
def test_junctions_in_folders_are_not_followed(tmp_path, monkeypatch):
    (tmp_path / "books" / "again").mkdir(parents=True)
    (tmp_path / "books" / "inner").mkdir()
    for name in ("a.fb2", "again/a.fb2", "inner/b.fb2"):
        (tmp_path / "books" / name).write_text(fb2("<section><p>x</p></section>"), encoding="utf-8")
    real = os.lstat

    def junction(path, *args, **kwargs):
        info = real(path, *args, **kwargs)
        if Path(path).name == "again":  # what Windows says about a junction, here one back to the same folder
            return SimpleNamespace(st_mode=info.st_mode, st_file_attributes=0x410, st_reparse_tag=0xA0000003)
        return info

    monkeypatch.setattr(m.os, "lstat", junction)
    found = m.find_books([tmp_path / "books"])
    assert sorted(Path(path).name for path in found) == ["a.fb2", "b.fb2"]


def test_result_that_disappears_is_not_reported_as_saved(tmp_path, monkeypatch):
    src, out = tmp_path / "book.fb2", tmp_path / "book.md"
    src.write_text(fb2("<section><p>Hello</p></section>"), encoding="utf-8")
    out.write_text("earlier", encoding="utf-8")
    real = m.write_result

    def taken_away(source, part, *args, **kwargs):
        real(source, part, *args, **kwargs)
        part.unlink()

    monkeypatch.setattr(m, "write_result", taken_away)
    with pytest.raises(m.ConversionError, match="disappeared") as caught:
        m.convert_file(src, out)
    assert out.read_text(encoding="utf-8") == "earlier"
    assert not list(tmp_path.glob(m.WORK_PREFIX + "*"))
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "антивирусная" in fb2_i18n.message(str(caught.value))


def test_earlier_copy_that_cannot_be_removed_does_not_undo_the_result(tmp_path, monkeypatch):
    part, out = tmp_path / "part.txt", tmp_path / "book.txt"
    part.write_text("new", encoding="utf-8")
    out.write_text("old", encoding="utf-8")

    def held(self, missing_ok=False):
        raise PermissionError(13, "Permission denied")

    monkeypatch.setattr(m.Path, "unlink", held)
    m.copy_over(part, out)
    assert out.read_text(encoding="utf-8") == "new"


# ---------- limits ----------
def many_attributes(count):
    return "<p>x</p><p " + " ".join(f"a{n}=1" for n in range(count)) + ">y</p>"


def test_tag_with_very_many_attributes_is_refused(tmp_path, monkeypatch):
    page = f"<html><body>{many_attributes(60000)}</body></html>".encode()
    with pytest.raises(m.ConversionError, match="more than 1,000 attributes") as caught:
        convert(tmp_path, "page.html", page)
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "атрибутов" in fb2_i18n.message(str(caught.value))
    with pytest.raises(m.ConversionError, match="more than 1,000 attributes"):
        convert(tmp_path, "book.mobi", kindle_file(page))
    assert "y" in convert(tmp_path, "few.html", many_attributes(500).encode()).read_text(encoding="utf-8-sig")


def test_description_with_very_many_attributes():
    assert epub_to_fb2.Epub.description_text(many_attributes(60000)).split() == ["x", "y"]


def test_style_sheets_are_read_up_to_a_limit(tmp_path, monkeypatch):
    book = epub('<p>a <span class="i">word</span> b</p>', ".i { font-style: italic }")
    assert "<emphasis>" in convert(tmp_path, "a.epub", book, "fb2").read_text(encoding="utf-8")
    monkeypatch.setattr(epub_to_fb2, "MAX_STYLES", 10)
    read = epub_to_fb2.Epub.read
    monkeypatch.setattr(epub_to_fb2.Epub, "read", lambda self, name: read(self, name) if name != "s.css" else pytest.fail("unpacked"))
    assert "<emphasis>" not in convert(tmp_path, "a.epub", book, "fb2").read_text(encoding="utf-8")


def test_index_values_are_limited():
    tags = [(1, 1, 3, 0), (0, 0, 0, 1)]
    data = b"\x03" + bytes([0x80 | 49]) + b"\x81" * 49
    assert mobi.tag_values(data, 0, len(data), tags, 1) == {1: [1] * 49}
    with pytest.raises(ValueError):
        mobi.tag_values(data, 0, len(data), tags, 1, room=48)


def test_pieces_of_old_word_documents_are_limited():
    count = doc_to_fb2.MAX_RUNS + 1
    table = b"\x02" + struct.pack("<I", 12 * count + 4) + bytes(12 * count + 4)
    doc = SimpleNamespace(part=lambda index: table, ole=SimpleNamespace(src="book.doc"), word=b"")
    with pytest.raises(doc_to_fb2.TooManyElements):
        doc_to_fb2.Document.read_pieces(doc)


def test_formatted_stretches_of_old_word_documents_are_limited(tmp_path, monkeypatch):
    book = (Path(__file__).parent / "word97.doc").read_bytes()
    convert(tmp_path, "book.doc", book)
    monkeypatch.setattr(doc_to_fb2, "MAX_RUNS", 3)
    with pytest.raises(m.ConversionError, match="too many elements"):
        convert(tmp_path, "book.doc", book)


# ---------- very many of one kind in one place ----------
def segments(text):
    doc = SimpleNamespace(text=text, chars_at=lambda cp, style: {}, fonts=lambda: [], comments=lambda: {})
    return doc_to_fb2.Builder(doc, None).segments(0, len(text), {})


def test_fields_inside_fields_of_old_word_documents():
    deep = 20000
    link = '\x13HYPERLINK "http://a.org"\x14'
    assert segments(link + "\x13DATE\x14" * deep + "word" * 1000 + "\x15" * deep + "end\x15 after") == [
        ("text", "word" * 1000 + "end", frozenset(), "http://a.org"), ("text", " after", frozenset(), None)]
    assert segments('\x13TOC\x14one\x13PAGEREF\x14two\x15\x15three') == [("text", "three", frozenset(), None)]


def test_rows_of_kindle_anchors():
    count = 20000
    body = lxml_html.fragment_fromstring(
        "".join(f'<a id="k{n}"></a>' for n in range(count)) + '<p>one</p> <a id="k77777"></a><h2>two</h2>',
        create_parent="body")
    mobi.move_anchors(body)
    assert [el.get("id") for el in body if el.tag != "a"] == ["k0", "k77777"]
    assert len(body.findall("a")) == count - 1  # the others stay before the paragraph


def test_very_many_links_that_lead_nowhere():
    root = etree.fromstring(f'<body xmlns="{docx_to_fb2.FB}" xmlns:l="http://www.w3.org/1999/xlink"><p id="here">a'
                            + '<a l:href="#gone">b<strong>c</strong>d</a>e' * 20000
                            + '<a l:href="#here">f</a>g<a l:href="#gone">h</a>i</p></body>')
    docx_to_fb2.strip_unused_ids(root)
    p = root[0]
    assert len(p) == 1 and p.text == "a" + "bcde" * 20000 and p[0].text == "f" and p[0].tail == "ghi"


def test_very_many_web_links_in_one_paragraph(tmp_path):
    count = 5000
    page = "<p>" + "".join(f'<a href="http://a.org/{n % (count - 1)}">x</a>' for n in range(count)) + "</p>"
    doc = docx.Document(str(convert(tmp_path, "links.html", page.encode(), "docx")))
    addresses = [link.address for p in doc.paragraphs for link in p.hyperlinks]
    assert addresses == [f"http://a.org/{n % (count - 1)}" for n in range(count)]
    external = [rel for rel in doc.part.rels.values() if rel.is_external]
    assert len(external) == count - 1  # the same address is stored once


def test_pictures_are_found_again_without_reading_all_of_them():
    doc = docx.Document()
    docx_extras.quick_pictures(doc)
    reads = []

    class Counted(docx_extras.PictureParts):
        def __iter__(self):
            reads.append(1)
            return super().__iter__()

    doc.part.package.__dict__["image_parts"] = Counted()
    for n in range(30):
        doc.add_paragraph().add_run().add_picture(png((n % 20, 0, 0)))
    names = sorted(str(part.partname) for part in doc.part.package.image_parts)
    assert len(names) == 20 and len(set(names)) == 20 and "/word/media/image20.png" in names
    assert len(reads) == 1  # only for the line above


def test_text_of_lines_without_empty_lines_between_them():
    line = "слово " * 11 + "конец"
    book = txt_to_fb2.TextBook("\n".join([line] * 30000), "a")
    items = book.paragraphs(0)
    assert items == [("p", " ".join([line] * 30000))]


def test_words_broken_at_the_line_end_are_joined():
    wide = "word " * 13
    text = "\n\n".join("\n".join([wide + "bro-", "ken " + wide + "x", wide + "as -", "it " + wide + "y"]) for _ in range(3))
    kind, joined = txt_to_fb2.TextBook(text, "a").paragraphs(0)[0]
    assert kind == "p" and "broken" in joined and "as - it" in joined


def test_notes_at_the_end_of_a_text_keep_their_paragraphs():
    book = txt_to_fb2.TextBook("Text one[1] and two[2].\n\nMore.\n\nNotes\n\n[1] first\ngoes on\n\nsecond paragraph\n"
                               "[2] other\n", "a")
    book.find_notes()
    assert book.notes == {"1": ["first goes on", "second paragraph"], "2": ["other"]}


def test_many_headings_of_the_same_name():
    used = {}
    names = [fb2_markdown.slug(text, used) for text in ["Part"] * 3 + ["Part-1", "Part"]]
    assert names == ["part", "part-1", "part-2", "part-1-1", "part-3"]
    for _ in range(20000):
        fb2_markdown.slug("Part", used)


# ---------- Word and RTF ----------
def run_with(content):
    names = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' \
            'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"'
    return parse_xml(f'<w:r {nsdecls("w", "r")} {names}>{content}</w:r>')


def boxes(*contents):
    return "<w:drawing>" + "".join(f"<wps:wsp><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx></wps:wsp>"
                                   for content in contents) + "</w:drawing>"


def text_par(text):
    return f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"


def word_to_fb2(tmp_path, doc):
    doc.save(str(tmp_path / "a.docx"))
    m.convert_file(tmp_path / "a.docx", tmp_path / "a.fb2")
    return etree.parse(str(tmp_path / "a.fb2")).getroot()


def test_text_boxes_of_a_word_document(tmp_path):
    doc = docx.Document()
    par = doc.add_paragraph()
    par.add_run().add_picture(png())
    picture = etree.tostring(par._p).decode()
    par._p.getparent().remove(par._p)
    old = f'<w:pict><v:textbox><w:txbxContent>{text_par("caption")}</w:txbxContent></v:textbox></w:pict>'
    doc.add_paragraph("one")._p.append(run_with(
        f'<mc:AlternateContent><mc:Choice Requires="wps">{boxes(picture + text_par("caption"))}</mc:Choice>'
        f"<mc:Fallback>{old}</mc:Fallback></mc:AlternateContent>"))
    doc.add_paragraph("two")._p.append(run_with(boxes(text_par("first box"), text_par("second box"))))
    body = word_to_fb2(tmp_path, doc).find("{*}body")
    assert [t.strip() for t in body.itertext() if t.strip()] == ["one", "caption", "two", "first box", "second box"]
    assert len(body.findall(".//{*}image")) == 1


def test_web_links_keep_the_place_in_the_page(tmp_path):
    doc = docx.Document()
    par = doc.add_paragraph("links ")
    for address in ("https://a.org/page", "https://a.org/page#own"):
        number = doc.part.relate_to(address, RT.HYPERLINK, is_external=True)
        par._p.append(parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{number}" w:anchor="part2"><w:r><w:t>L</w:t></w:r>'
                                f"</w:hyperlink>"))
    par._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr=\' HYPERLINK "https://b.org" \\l "place" \'><w:r><w:t>F</w:t>'
                            f"</w:r></w:fldSimple>"))
    root = word_to_fb2(tmp_path, doc)
    assert [a.get(docx_to_fb2.HREF) for a in root.iter("{*}a")] == [
        "https://a.org/page#part2", "https://a.org/page#own", "https://b.org#place"]


def test_rtf_note_inside_a_note(tmp_path):
    out = convert(tmp_path, "n.rtf", rb"{\rtf1 one{\footnote note{\footnote inner} rest} two\par three\par}")
    text = " ".join(out.read_text(encoding="utf-8-sig").split())
    assert "one[1] two three" in text and "[1] note inner rest" in text


# ---------- tables and lists of a damaged or crafted file that ask for far more memory than the file has ----------
def old_document(parts, text="a" * 100, word=b""):
    doc = object.__new__(doc_to_fb2.Document)
    doc.part = lambda index: parts.get(index, b"")
    doc.text, doc.word, doc.ccp = text, word, {"text": 10, "ftn": 0, "hdd": 0, "mcr": 0, "atn": 90, "edn": 0}
    doc.ole = SimpleNamespace(src="book.doc", damaged=lambda: doc_to_fb2.DocumentError("damaged"))
    return doc


def test_tables_of_old_word_documents_are_not_read_whole(monkeypatch):
    many = doc_to_fb2.MAX_RUNS + 10
    with pytest.raises(doc_to_fb2.TooManyElements):
        old_document({12: bytes(8 * many + 4)}).read_bte(12, chp=True)
    with pytest.raises(doc_to_fb2.TooManyElements):
        old_document({2: bytes(6 * many + 4), 3: bytes(4 * many + 4)}).note_ranges(2, 3, 0)
    count = 100_000
    texts = struct.pack("<5I", 0, 5, 10, 15, 20) + struct.pack("<I", 20) * count
    monkeypatch.setattr(doc_to_fb2.extras, "MAX_COMMENTS", 4)
    found = old_document({4: struct.pack(f"<{count + 1}I", *range(count + 1)) + bytes(30 * count), 5: texts}).comments()
    assert found == {n: ("", 10 + 5 * n, 15 + 5 * n) for n in range(4)}


def test_comments_that_share_their_text_are_refused():
    count = 1000
    refs = struct.pack(f"<{count + 1}I", *range(count + 1)) + bytes(30 * count)
    texts = struct.pack("<2I", 0, 80) * (count // 2 + 1)
    with pytest.raises(doc_to_fb2.DocumentError):
        old_document({4: refs, 5: texts}).comments()


def test_lines_are_not_looked_for_among_too_many_drawings(monkeypatch):
    monkeypatch.setattr(doc_to_fb2, "shapes", lambda *args: pytest.fail("looked for"))
    places = bytes(30 * (doc_to_fb2.MAX_NOTES + 1) + 4)
    assert doc_to_fb2.drawings(old_document({40: places, 50: bytes(100)})) == {}
    assert list(doc_to_fb2.drawings(old_document({40: bytes(34)}))) == [0]


def test_endless_fields_and_line_breaks_of_old_word_documents_are_refused(monkeypatch):
    monkeypatch.setattr(doc_to_fb2, "MAX_FIELDS", 100)
    doc = old_document({}, "\x13" * 200)
    doc.chars_at, doc.comments = lambda cp, style: {}, dict
    with pytest.raises(doc_to_fb2.DocumentError):
        doc_to_fb2.Builder(doc, None).segments(0, 200, {})
    monkeypatch.setattr(doc_to_fb2, "MAX_ELEMENTS", 100)
    doc.text = "\x0b" * 200
    with pytest.raises(doc_to_fb2.TooManyElements):
        doc_to_fb2.Builder(doc, None).segments(0, 200, {})


def test_attributes_of_a_whole_page_are_limited(tmp_path, monkeypatch):
    page = "<html><body>" + "<p class='a' id='b'>word</p>" * 60 + "</body></html>"
    convert(tmp_path, "page.html", page.encode())
    monkeypatch.setattr(zip_limits, "MAX_ALL_ATTRIBUTES", 100)
    with pytest.raises(m.ConversionError, match="more than 100 attributes in its tags"):
        convert(tmp_path, "page.html", page.encode())


def test_very_long_style_attributes(tmp_path):
    page = f'<html><body><div style="{";  " * 500_000}">' + "<p>word</p>" * 500 + "</div></body></html>"
    start = time.monotonic()
    convert(tmp_path, "page.html", page.encode())
    assert time.monotonic() - start < 15


def test_colours_and_lines_of_rtf_files_are_limited(tmp_path, monkeypatch):
    monkeypatch.setattr(rtf_to_fb2, "MAX_PIECES", 100)
    with pytest.raises(m.ConversionError, match="too many elements"):
        convert(tmp_path, "a.rtf", rb"{\rtf1 x" + rb"\line" * 200 + rb"\par}")
    reader = rtf_to_fb2.Reader(r"{\rtf1{\colortbl" + ";" * 200_000 + r"}x\par}", None)
    reader.wanted = reader.looks = True
    reader.run()
    assert len(reader.colors) == rtf_to_fb2.MAX_ENTRIES


@pytest.mark.parametrize("piece", [rb"{\b a}b", rb"{\footnote}", rb"{\footnote a}", rb"{\*\bkmkstart a}", rb"\line ", rb"{\shp{\*\shpinst{\shptxt{\b a}b\par}}}"])
def test_all_kinds_of_pieces_of_a_paragraph_are_counted(tmp_path, monkeypatch, piece):
    convert(tmp_path, "a.rtf", rb"{\rtf1 x" + piece * 20 + rb"\par}")
    for name in ("MAX_PIECES", "MAX_ELEMENTS")["shp" in piece.decode():]:  # a text box is finished paragraph by paragraph
        with monkeypatch.context() as patch:
            patch.setattr(rtf_to_fb2, name, 100)
            patch.setattr(zip_limits, name, 100, raising=False)
            with pytest.raises(m.ConversionError, match="too many elements"):
                convert(tmp_path, "a.rtf", rb"{\rtf1 x" + piece * 200 + rb"\par}")


def test_pieces_are_counted_over_paragraphs_that_wait_for_each_other():
    reader = rtf_to_fb2.Reader(r"{\rtf1 {\b a}b{\footnote {\b a}b\par}{\b a}\par {\b a}b\par}", None)
    reader.run()
    assert reader.pieces == 0


def test_texts_outside_the_rtf_paragraphs_are_limited():
    long = "ab\n" * 100_000
    reader = rtf_to_fb2.Reader(r"{\rtf1{\stylesheet{\s1 %s}}{\info{\title %s}}{\*\bkmkstart %s}{\field{\*\fldinst HYPERLINK %s}{\fldrslt x}}\par}"
                               % ((long,) * 4), None)
    reader.run()
    assert len(str(reader.info["title"])) == 200_000
    assert reader.styles and all(len(name) <= rtf_to_fb2.MAX_NAME for name, *_ in reader.styles.values())
    text = rtf_to_fb2.Text(most=10)
    for _ in range(5000):
        text.add("abc")
    assert str(text) == "abcabcabca" and len(text.new) + len(text.parts) < 10
    text = rtf_to_fb2.Text()
    for _ in range(5000):
        text.add("abc")
    assert str(text) == "abc" * 5000 and len(text.new) + len(text.parts) < 1010


def test_rows_of_an_rtf_table_share_their_description(monkeypatch):
    cells = "".join(rf"\cellx{n}" for n in range(1, 500))
    reader = rtf_to_fb2.Reader(r"{\rtf1\trowd" + cells + r"\intbl a\cell" + r"\row" * 300 + r"\pard x\par}", None)
    reader.run()
    assert reader.described == 499
    reader = rtf_to_fb2.Reader(r"{\rtf1" + (r"\trowd" + cells + r"\intbl a\cell\row") * 30 + r"\pard x\par}", None)
    monkeypatch.setattr(rtf_to_fb2, "MAX_DESCRIBED", 5000)
    reader.run()
    assert reader.described > 5000


def test_the_number_of_pictures_is_limited(tmp_path, monkeypatch):
    picture = rb"{\pict\pngblip 89504e470d0a1a0a0000}"
    monkeypatch.setattr(zip_limits, "MAX_ZIP_ENTRIES", 100)
    with pytest.raises(m.ConversionError, match="too many files inside"):
        convert(tmp_path, "a.rtf", rb"{\rtf1 x" + picture * 200 + rb"\par}")
