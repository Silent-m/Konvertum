"""FB3 books: their text, notes, pictures and details."""
import io
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_to_docx as m  # noqa: E402

FB = "http://www.fictionbook.org/FictionBook3"
RELS = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'
ABOUT = """<title><main>Test book</main><sub>A second title</sub></title>
<sequence id="1" number="3"><title><main>Series</main></title></sequence>
<fb3-relations><subject link="author" id="2"><title><main>Ann Lee</main></title><first-name>Ann</first-name>
<last-name>Lee</last-name></subject><subject link="translator" id="3"><title><main>Bob Ray</main></title>
<first-name>Bob</first-name><last-name>Ray</last-name></subject></fb3-relations>
<fb3-classification><subject>Travel</subject></fb3-classification><lang>en</lang>
<paper-publish-info title="Test book" publisher="Press" year="2009"><isbn>978-5-358-03527-0</isbn></paper-publish-info>
<annotation><p>About the book.</p></annotation>"""


def png(color="red"):
    out = io.BytesIO()
    Image.new("RGB", (40, 20), color).save(out, "PNG")
    return out.getvalue()


def rel(kind, target, name="r1"):
    kind = kind if kind.startswith("http") else f"{FB}/relationships/{kind}"
    return f'<Relationship Id="{name}" Type="{kind}" Target="{target}"/>'


def fb3(path, body, about=ABOUT, parts=(), **pictures):
    """Write an FB3 book. pictures: their names in the text -> data; parts: more parts of the archive or other ones."""
    files = {
        "_rels/.rels": RELS % (rel("Book", "fb3/description.xml") + (rel(
            "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail", "/fb3/img/cover.png", "r2")
            if "cover" in pictures else "")),
        "fb3/description.xml": f'<fb3-description xmlns="{FB}/description">{about}</fb3-description>',
        "fb3/_rels/description.xml.rels": RELS % rel("body", "body.xml"),
        "fb3/body.xml": f'<fb3-body xmlns="{FB}/body" xmlns:xlink="http://www.w3.org/1999/xlink">{body}</fb3-body>',
        "fb3/_rels/body.xml.rels": RELS % "".join(rel("image", f"img/{name}.png", name) for name in pictures),
    }
    files.update({f"fb3/img/{name}.png": data for name, data in pictures.items()})
    files.update(parts)
    with zipfile.ZipFile(path, "w") as zf:
        for name, data in files.items():
            if data is not None:
                zf.writestr(name, data)
    return path


def read(path):
    root, warnings = m.fb2_source(path)
    return etree.tostring(root, encoding="unicode"), warnings


def test_the_text_and_the_details(tmp_path):
    book = fb3(tmp_path / "a.fb3", """<title><p>Test book</p></title>
<section id="s1"><title><p>One</p><p>and more</p></title><epigraph><p>Wise words</p><subscription><p>Sage</p></subscription></epigraph>
<p id="here">Some <strong>bold</strong>, <em>slanted</em> and <strikethrough>struck</strikethrough> words<note href="n1">1</note>.</p>
<br/><subtitle>Between</subtitle>
<poem><title><p>Song</p></title><stanza><p>Line 1</p><p>Line 2</p><br/><p>Line 3</p></stanza><subscription><p>Poet</p></subscription></poem>
<blockquote><p>Said.</p><subscription><p>Speaker</p></subscription></blockquote>
<section id="s2"><title><p>Inner</p></title><p>See <a xlink:href="#here">7</a> and <a xlink:href="https://example.org/">this</a>.</p>
<p><img src="pic" alt="A box"/></p></section></section>
<notes><title><p>Notes</p></title><notebody id="n1"><title><p>1</p></title><p>What it means.</p></notebody></notes>""",
               pic=png(), cover=png("blue"))
    text, warnings = read(book)
    assert not warnings
    for part in ("<book-title>Test book</book-title>", "<first-name>Ann</first-name>", "<lang>en</lang>", "<year>2009</year>",
                 '<sequence name="Series" number="3"/>', "<publisher>Press</publisher>", "<p>About the book.</p>",
                 "<title><p>One</p><p>and more</p></title><epigraph><p>Wise words</p><text-author>Sage</text-author></epigraph>",
                 "<strong>bold</strong>, <emphasis>slanted</emphasis> and <strikethrough>struck</strikethrough> words",
                 "<empty-line/><subtitle>Between</subtitle>", "<v>Line 1</v><v>Line 2</v></stanza><stanza><v>Line 3</v></stanza>",
                 "<text-author>Poet</text-author></poem>", "<cite><p>Said.</p><text-author>Speaker</text-author></cite>",
                 "<title><p>Inner</p></title>", 'href="https://example.org/">this</a>', 'alt="A box"', "What it means."):
        assert part.replace(" ", "") in "".join(text.split()), part
    assert text.count('type="note"') == 1 and ">7</a>" in text  # a link to a place in the text is no note
    assert text.count("<binary") == 2 and "<coverpage>" in text and "Bob" in text


def test_the_title_of_the_text_stays_before_its_first_section(tmp_path):
    text, _ = read(fb3(tmp_path / "a.fb3", """<title><p>Another title</p></title><epigraph><p>Motto</p></epigraph>
<section id="s"><title><p>One</p></title><p>Text.</p></section>"""))
    assert "<body><title><p>Anothertitle</p></title><epigraph><p>Motto</p></epigraph><section><title><p>One" in "".join(text.split())


def test_lists_tables_and_blocks(tmp_path):
    book = fb3(tmp_path / "a.fb3", """<section id="s"><title><p>One</p></title>
<ol><title><p>To do</p></title><li>First</li><li>Second</li><ul><li>Inside</li></ul><li>Third</li></ol>
<table><title><p>Numbers</p></title><tr><th colspan="2"><p>Head</p></th></tr><tr><td align="right"><p>1</p></td><td><p>2</p><p>3</p></td></tr></table>
<pre><p>a  b</p><p>  c</p></pre><p><underline>Under</underline> <spacing>wide</spacing> <smallcaps>caps</smallcaps></p>
<div align="center" border="true"><p>In a box</p></div><br clear="page"/><p>New page</p></section>""")
    out = tmp_path / "a.docx"
    m.convert_file(book, out)
    doc = Document(out)
    texts = [p.text for p in doc.paragraphs]
    for part in ("To do", "First", "Second", "Inside", "Third", "Numbers", "In a box", "New page"):
        assert part in texts
    assert [p._p.pPr.numPr.ilvl.val for p in doc.paragraphs if p.text in ("First", "Second", "Inside", "Third")] == [0, 0, 1, 0]
    assert doc.tables[-1].cell(0, 0).text == "Head" and doc.tables[-1].cell(1, 1).text == "2\n3"
    xml = doc.element.xml
    assert "<w:u " in xml and '<w:spacing w:val="40"/>' in xml and "w:pBdr" in xml and "Courier New" in xml
    assert 'w:type="page"' in xml or "w:pageBreakBefore" in xml


def test_a_note_keeps_its_own_mark_and_printed_pages_are_kept(tmp_path):
    book = fb3(tmp_path / "a.fb3", """<section id="s"><p>One<note href="#a" autotext="keep">*</note> two<note href="b">2</note>
end <paper-page-break page-before="11"/>of a page.</p></section>
<notes><notebody id="a"><p>Star.</p></notebody><notebody id="b"><p>Number.</p></notebody></notes>""")
    m.convert_file(book, tmp_path / "a.epub")
    with zipfile.ZipFile(tmp_path / "a.epub") as zf:
        text = "".join(zf.read(n).decode() for n in zf.namelist() if n.endswith(".xhtml"))
    assert ">*</a>" in text and "Star." in text and "Number." in text
    assert "pagebreak" in text and ">12</a>" in text


def test_the_part_for_the_sample_is_left_out_of_the_whole_book(tmp_path):
    body = """<section id="a"><p>Always</p></section><section id="b" output="trial-only"><p>Buy it<note href="n">1</note></p></section>
<section id="c"><p>End%s</p></section><notes><notebody id="n"><p>Only there.</p></notebody></notes>"""
    text, warnings = read(fb3(tmp_path / "a.fb3", body % ""))
    assert "Always" in text and "End" in text and "Buy it" not in text and "Only there." not in text and not warnings
    text, _ = read(fb3(tmp_path / "b.fb3", body % '<note href="n">1</note>'))
    assert "Buy it" not in text and "Only there." in text
    text, warnings = read(fb3(tmp_path / "c.fb3", body % "", about=ABOUT + '<fb3-fragment full_length="9" fragment_length="1"/>'))
    assert "Buy it" in text and warnings == ["This file holds only a sample of the book, not the whole text."]


def test_the_names_of_the_parts_do_not_matter(tmp_path):
    """Only the lists of relationships say what each part is; names may be coded, and capitals do not count."""
    whole = fb3(tmp_path / "a.fb3", '<section id="s"><p>Text <img src="p"/></p></section>', p=png())
    with zipfile.ZipFile(whole) as zf:
        data = {name: zf.read(name) for name in zf.namelist()}
    with zipfile.ZipFile(tmp_path / "b.fb3", "w") as zf:
        zf.writestr("_rels/.rels", RELS % rel("Book", "/x/%D0%BE%20книге"))
        zf.writestr("X/о книге", data["fb3/description.xml"])
        zf.writestr("x/_rels/о книге.rels", RELS % rel("body", "../Y/../y/TEXT"))
        zf.writestr("y/text", data["fb3/body.xml"])
        zf.writestr("y/_rels/text.rels", RELS % rel("image", "Pic%201", "p"))
        zf.writestr("y/pic 1", data["fb3/img/p.png"])
    text, warnings = read(tmp_path / "b.fb3")
    assert "Test book" in text and "Text" in text and text.count("<binary") == 1 and not warnings


@pytest.mark.parametrize("fmt", [f for f in m.ALL_FORMATS])
def test_every_format_can_be_made(tmp_path, fmt):
    book = fb3(tmp_path / "a.fb3", '<section id="s"><title><p>One</p></title><p>Text</p></section>')
    out = m.default_output(book, fmt)
    assert out.name == "a" + m.ending(fmt)
    m.convert_file(book, out)
    assert out.stat().st_size


def test_a_book_in_a_zip_archive(tmp_path):
    book = fb3(tmp_path / "a.fb3", '<section id="s"><p>Text</p></section>')
    with zipfile.ZipFile(tmp_path / "a.zip", "w") as zf:
        zf.write(book, "a.fb3")
    assert m.kind_of(tmp_path / "a.zip") == "fb3" and "Text" in read(tmp_path / "a.zip")[0]


@pytest.mark.parametrize("parts, message", [
    ({"fb3/body.xml": None}, "is not a valid FB3 book"), ({"_rels/.rels": None}, "is not a valid FB3 book"),
    ({"fb3/body.xml": ""}, "is not a valid FB3 book"), ({"fb3/body.xml": "<a><b></a>"}, "is not a valid FB3 book"),
    ({"fb3/body.xml": "<fb3-body>" + "<div>" * 300 + "</div>" * 300 + "</fb3-body>"}, "nested too deeply"),
])
def test_damaged_books_get_a_plain_message(tmp_path, parts, message):
    book = fb3(tmp_path / "a.fb3", "<section><p>Text</p></section>", parts=parts)
    with pytest.raises(m.ConversionError, match=message):
        m.fb2_source(book)


def test_not_an_archive(tmp_path):
    (tmp_path / "a.fb3").write_text("words")
    with pytest.raises(m.ConversionError):
        m.fb2_source(tmp_path / "a.fb3")


def test_entities_are_not_followed(tmp_path):
    (tmp_path / "secret").write_text("SECRET")
    body = (f'<!DOCTYPE a [<!ENTITY x SYSTEM "{(tmp_path / "secret").as_uri()}">]><fb3-body xmlns="{FB}/body"><section>'
            "<p>Text &x;</p></section></fb3-body>")
    book = fb3(tmp_path / "a.fb3", "", parts={"fb3/body.xml": body})
    try:
        assert "SECRET" not in read(book)[0]
    except m.ConversionError:
        pass  # refused


def test_a_missing_picture_is_told(tmp_path):
    book = fb3(tmp_path / "a.fb3", '<section id="s"><p>Text <img src="gone"/></p></section>', pic=png())
    text, warnings = read(book)
    assert "Text" in text and len(warnings) == 1 and "not stored in the book" in warnings[0]
