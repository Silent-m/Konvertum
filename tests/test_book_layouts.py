"""Books laid out in less usual ways: loose lines of verse, looks given by style sheets and Word styles, chapters
that only the table of contents names, headings inside other elements, and the first Mobipocket books."""
import struct

import pytest

docx = pytest.importorskip("docx")
from docx.enum.style import WD_STYLE_TYPE  # noqa: E402
from lxml import etree  # noqa: E402

import fb2_to_docx as m  # noqa: E402
import mobi_to_fb2  # noqa: E402
from test_kindle import palmdoc_pack  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def epub(path, pages, css="", toc=(), name="Sample"):
    import zipfile
    names = [f"p{n}.xhtml" for n in range(len(pages))]
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/epub+zip")
        zf.writestr("META-INF/container.xml",
                    '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container" version="1.0"><rootfiles>'
                    '<rootfile full-path="c.opf" media-type="application/oebps-package+xml"/></rootfiles></container>')
        zf.writestr("c.opf", '<package xmlns="http://www.idpf.org/2007/opf" version="2.0"><metadata '
                    f'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>{name}</dc:title></metadata><manifest>'
                    '<item id="n" href="t.ncx" media-type="application/x-dtbncx+xml"/>'
                    '<item id="s" href="s.css" media-type="text/css"/>'
                    + "".join(f'<item id="{n[:-6]}" href="{n}" media-type="application/xhtml+xml"/>' for n in names)
                    + '</manifest><spine toc="n">' + "".join(f'<itemref idref="{n[:-6]}"/>' for n in names)
                    + "</spine></package>")
        zf.writestr("s.css", css)
        zf.writestr("t.ncx", '<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1"><navMap>' + "".join(
            f'<navPoint id="n{n}"><navLabel><text>{title}</text></navLabel><content src="{src}"/></navPoint>'
            for n, (title, src) in enumerate(toc)) + "</navMap></ncx>")
        for name, body in zip(names, pages):
            zf.writestr(name, '<html xmlns="http://www.w3.org/1999/xhtml"><head><title>x</title></head><body>'
                        + body + "</body></html>")
    return path


def read(src):
    out = m.convert_file(src, src.with_name("out.fb2"))
    return etree.parse(str(out)).getroot().find(FB + "body")


def texts(root, tag):
    return [" ".join("".join(el.itertext()).split()) for el in root.iter(FB + tag)]


def test_lines_that_stand_in_the_poem_itself(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<div class="poem">Alpha<br/>Beta <i>gamma</i><br/>Delta<br/><br/>Epsilon</div>']))
    assert texts(body, "v") == ["Alpha", "Beta gamma", "Delta", "Epsilon"]
    assert texts(body, "emphasis") == ["gamma"]
    assert len(list(body.iter(FB + "stanza"))) == 2


def test_lines_between_the_blocks_of_a_poem_keep_their_order(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<div class="poem"><p>One</p><div>FIRST</div>Two<br/><p>Three</p>'
        '<div style="text-align:right"><i>(aside)</i></div>Four<div class="stanza">Five <b>six</b><br/>Seven</div>'
        '</div>']))
    assert texts(body, "v") == ["One", "FIRST", "Two", "Three", "(aside)", "Four", "Five six", "Seven"]
    assert texts(body, "emphasis") == ["(aside)"]


def test_the_author_at_the_end_of_a_poem(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<div class="poem"><p>One</p><p>Two</p><p style="text-align:right">A. Author</p></div>']))
    assert texts(body, "v") == ["One", "Two"]
    assert texts(body, "text-author") == ["A. Author"]


def test_italics_and_bold_of_whole_paragraphs(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<h1 class="b">Title</h1><p class="i">whole</p><div class="i"><p>inside</p><p>not <span class="up">this</span>'
        '</p></div><p class="b">strong</p><p>plain</p><p class="subtitle b">Sub</p>'],
        css=".i {font-style: italic} .b {font-weight: bold} .up {font-style: normal}"))
    assert texts(body, "emphasis") == ["whole", "inside", "not"]
    assert texts(body, "strong") == ["strong"]


def test_chapters_that_only_the_table_of_contents_names(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<span id="a"><div><p><strong>FIRST CHAPTER</strong></p></div><p>text one</p></span>',
        '<p id="b">Chapter 2</p><p>The Road</p><p>text two</p><p id="c">Chapter 3</p><p>text three</p>'
        '<p id="d">A paragraph that is no title.</p>'],
        toc=[("First chapter", "p0.xhtml#a"), ("Chapter 2. The Road", "p1.xhtml#b"), ("Chapter 3", "p1.xhtml#c"),
             ("Something else", "p1.xhtml#d")]))
    assert texts(body, "title") == ["FIRST CHAPTER", "Chapter 2 The Road", "Chapter 3"]
    assert not list(body.iter(FB + "strong"))
    assert texts(body, "p")[-1] == "A paragraph that is no title."
    assert "Something else" not in "".join(body.itertext())


def test_chapters_from_the_contents_stand_level_with_the_headings(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<h2>One</h2><p>text</p>', '<p id="b">Two</p><p>text</p>', '<h2>Three</h2><p>text</p>'],
        toc=[("One", "p0.xhtml"), ("Two", "p1.xhtml#b"), ("Three", "p2.xhtml")]))
    assert [texts(section, "title") for section in body.findall(FB + "section")] == [["One"], ["Two"], ["Three"]]


def test_headings_inside_inline_elements(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<h2>Act</h2><span style="x"><div><section><h4>Scene 1</h4></section></div></span><p>text</p>'
        '<span><div><h4>Scene 2</h4></div>loose</span><p>end</p>']))
    assert texts(body, "title") == ["Act", "Scene 1", "Scene 2"]
    assert [t for t in texts(body, "p") if t in ("text", "loose", "end")] == ["text", "loose", "end"]


def test_marks_that_come_from_word_styles(tmp_path):
    doc = docx.Document()
    for name, prop in (("Slanted", "italic"), ("Heavy", "bold"), ("Raised", "superscript")):
        setattr(doc.styles.add_style(name, WD_STYLE_TYPE.CHARACTER).font, prop, True)
    doc.styles.add_style("Letter", WD_STYLE_TYPE.PARAGRAPH).font.italic = True
    p = doc.add_paragraph("plain ")
    for name in ("Slanted", "Heavy", "Raised"):
        p.add_run(name.lower(), style=name)
        p.add_run(" - ")
    off = p.add_run("off", style="Slanted")
    off.italic = False
    p = doc.add_paragraph("whole ", style="Letter")
    p.add_run("turned back", style="Slanted")  # Word turns italics in italics off
    doc.save(tmp_path / "a.docx")
    body = read(tmp_path / "a.docx")
    assert texts(body, "emphasis") == ["slanted", "whole"]
    assert texts(body, "strong") == ["heavy"]
    assert texts(body, "sup") == ["raised"]


def old_mobipocket(text, pictures=()):
    """A book of the first Mobipocket programs: marked as plain text, but a web page."""
    data = text.encode("cp1252")
    records = [struct.pack(">HHLHHHH", 2, 0, len(data), 1, 4096, 0, 0), palmdoc_pack(data), *pictures]
    header = bytearray(78 + 8 * len(records) + 2)
    header[:4] = b"Book"
    header[60:68] = b"TEXtREAd"
    struct.pack_into(">H", header, 76, len(records))
    at = len(header)
    for n, record in enumerate(records):
        struct.pack_into(">L", header, 78 + 8 * n, at)
        at += len(record)
    return bytes(header) + b"".join(records)


def test_an_old_mobipocket_book_that_is_a_web_page(tmp_path):
    import io
    from PIL import Image
    picture = io.BytesIO()
    Image.new("RGB", (4, 4)).save(picture, "BMP")
    src = tmp_path / "a.prc"
    src.write_bytes(old_mobipocket(
        "<HTML><HEAD><metadata><dc:Title>Caf\xe9</dc:Title><dc:Creator>Ann Example</dc:Creator></metadata></HEAD>"
        '<BODY><H2>One</H2><P>Why&nbsp;?<BR>Line <I>two</I></P><P><IMG src="BMP" recindex="00001"></P></BODY></HTML>',
        [picture.getvalue()]))
    out = m.convert_file(src, tmp_path / "out.fb2")
    root = etree.parse(str(out)).getroot()
    assert texts(root, "book-title") == ["Caf\xe9"]
    assert texts(root, "last-name") == ["Example"]
    body = root.find(FB + "body")
    assert "<" not in "".join(body.itertext()) and "&nbsp" not in "".join(body.itertext())
    assert texts(body, "title") == ["One"]
    assert texts(body, "emphasis") == ["two"]
    assert len(list(root.iter(FB + "binary"))) == 1


def test_blockquotes_that_only_set_lines_in():
    page = "<p>NAME</p>" + "<blockquote width='0'>A line of verse, set in.</blockquote>" * 9
    assert "blockquote" not in mobi_to_fb2.unindented(page)
    assert mobi_to_fb2.unindented(page).count("</div>") == 9
    quote = "<p>" + "Ordinary text. " * 20 + "</p><blockquote>A quote.</blockquote>"
    assert mobi_to_fb2.unindented(quote) == quote


def test_a_short_title_is_not_found_inside_a_longer_word(tmp_path):
    def titles(name):
        body = read(epub(tmp_path / "a.epub", ["<h1>Act One</h1><h2>Scene</h2><p>Text.</p>"], name=name))
        return ["".join(t.itertext()).strip() for t in body.findall(FB + "title")]
    assert titles("T") == []
    assert titles("Act One") == ["Act One"]


def test_a_file_of_an_unknown_kind(tmp_path, monkeypatch):
    import fb2_i18n
    src = tmp_path / "a.pdb"
    src.write_bytes(b"Book\0\0\1\2 not a book we know")
    with pytest.raises(m.ConversionError, match=r"files of this type \(\.pdb\) cannot be converted") as caught:
        m.convert_file(src, tmp_path / "out.docx")
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "такого вида (.pdb)" in fb2_i18n.message(str(caught.value))
    src = tmp_path / "a.fb2"
    src.write_bytes(b"not a book")
    with pytest.raises(m.ConversionError, match="not a valid FB2 file"):
        m.convert_file(src, tmp_path / "out.docx")


def drawing(number, **properties):
    """The OfficeArt record of a shape with these properties (their numbers in hexadecimal, after an x)."""
    values = b"".join(struct.pack("<HI", int(k[1:], 16), v) for k, v in properties.items())
    inside = struct.pack("<HHIII", 0x12, 0xF00A, 8, number, 0) + \
        struct.pack("<HHI", len(properties) << 4 | 3, 0xF00B, len(values)) + values
    return struct.pack("<HHI", 0x0F, 0xF004, len(inside)) + inside


def test_dividing_lines_in_an_old_word_document():
    import doc_to_fb2
    from types import SimpleNamespace
    drawings = drawing(1) + drawing(2) + drawing(3, x80=7) + drawing(4, x104=1)
    art = struct.pack("<HHI", 0x0F, 0xF000, 0) + b"\0" + struct.pack("<HHI", 0x0F, 0xF002, len(drawings)) + drawings
    heights = [30, 3000, 30, 30]  # a line, a drawing, a low text box, a low picture
    places = struct.pack("<5I", 10, 20, 30, 40, 50) + b"".join(
        struct.pack("<I4iHI", n, 0, 0, 9000, height, 0, 0) for n, height in enumerate(heights, 1))
    parts = {40: places, 50: art}
    doc = SimpleNamespace(part=lambda n: parts.get(n, b""))

    def left_out_silently():
        return {at for at, group in doc_to_fb2.drawings(doc).items() if not doc_to_fb2.says_something(group)}
    assert left_out_silently() == {10}
    for cut in range(len(art)):  # a damaged file
        parts[50] = art[:cut]
        left_out_silently()

    def left_out(shape):
        data = struct.pack("<IH", 6 + len(shape), 6) + shape
        builder = doc_to_fb2.Builder(SimpleNamespace(data_stream=data, part=lambda n: b""), None)
        assert builder.picture(0) is None
        return builder.other_pictures
    assert left_out(drawing(1, x53F=0x10001)) == 0  # stands for a drawing that is counted by itself
    assert left_out(drawing(1, x3BF=0x8000800)) == 0  # a dividing line
    assert left_out(drawing(1, x3BF=0x80000)) == 1
