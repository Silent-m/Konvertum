"""Web pages and EPUB pages with tags nested hundreds of levels deep (careless pages that open a tag on
every line and never close it): the text is kept, or the report says what is missing.
Run with: python -m pytest"""
import re
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402


def nested(levels, tag="div"):
    return "<p>Start.</p>" + f"<{tag}>x " * levels + "Deep." + f"</{tag}>" * levels + "<p>End.</p>"


def text_of(path):
    return " ".join(re.sub(r"<[^>]+>", " ", Path(path).read_text(encoding="utf-8")).split())


def epub(path, body):
    page = ('<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>T'
            f'</title></head><body>{body}</body></html>')
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/epub+zip")
        z.writestr("META-INF/container.xml", '<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:'
                   'tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="c.opf" media-type="application/'
                   'oebps-package+xml"/></rootfiles></container>')
        z.writestr("c.opf", '<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" '
                   'unique-identifier="id"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T'
                   '</dc:title><dc:identifier id="id">x</dc:identifier><dc:language>en</dc:language></metadata>'
                   '<manifest><item id="p" href="p.xhtml" media-type="application/xhtml+xml"/></manifest>'
                   '<spine><itemref idref="p"/></spine></package>')
        z.writestr("p.xhtml", page)
    return path


@pytest.mark.parametrize("levels", [300, 1000])
@pytest.mark.parametrize("tag", ["div", "font"])
def test_deep_web_page_keeps_all_its_text(tmp_path, levels, tag):
    src = tmp_path / "deep.html"
    src.write_text(f"<html><body>{nested(levels, tag)}</body></html>", encoding="utf-8")
    report = []
    text = text_of(m.convert_file(src, tmp_path / "deep.fb2", report=report))
    assert text.split().count("x") == levels and "Deep. End." in text and not report


def numbered(tag, count=5000, close=False):
    return "".join(f"<{tag}>para{n} here.\n" for n in range(count)) + (f"</{tag}>" * count if close else "")


def numbers(path):
    return [int(n) for n in re.findall(r"para(\d+) here", text_of(path))]


def paragraphs(path):
    return [p for p in ET.parse(path).iter() if p.tag.rsplit("}", 1)[-1] in ("p", "v", "td", "subtitle") and "para" in "".join(p.itertext())]


@pytest.mark.parametrize("close", [False, True])
@pytest.mark.parametrize("tag", ["div", "blockquote", "center", "span", "font", "i", "b", "table", "ul", "ol", "dl",
                                 "h3", "pre", "section", "custom", "a", "sup"])
def test_page_of_thousands_of_open_tags_keeps_all_its_text(tmp_path, tag, close):
    src = tmp_path / "deep.html"
    src.write_text(f"<html><body><p>Start.</p>{numbered(tag, close=close)}<p>End.</p></body></html>", encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / "deep.fb2", report=report)
    assert numbers(out) == list(range(5000)) and "End." in text_of(out) and not report
    if tag in ("div", "blockquote", "center", "section"):
        assert len(paragraphs(out)) == 5000  # each stays a paragraph of its own


@pytest.mark.parametrize("close", [False, True])
@pytest.mark.parametrize("tag", ["div", "blockquote", "font", "i"])
@pytest.mark.parametrize("start", ['<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml">', "<html>"])
def test_epub_page_of_thousands_of_open_tags_keeps_all_its_text(tmp_path, tag, close, start):
    src = epub(tmp_path / "deep.epub", "")
    with zipfile.ZipFile(src) as z:
        files = {name: z.read(name) for name in z.namelist()}
    files["p.xhtml"] = (f'{start}<head><title/></head><body><p>Start.<a id="x"/></p>{numbered(tag, close=close)}'
                        "<p>End.</p></body></html>").encode()
    with zipfile.ZipFile(src, "w") as z:
        for name, data in files.items():
            z.writestr(name, data)
    out = m.convert_file(src, tmp_path / "deep.fb2")
    assert numbers(out) == list(range(5000)) and "End." in text_of(out)


@pytest.mark.parametrize("tag", ["div", "blockquote", "font", "i"])
def test_kindle_page_of_thousands_of_open_tags_keeps_all_its_text(tag):
    import mobi_to_fb2
    notes = []
    page = mobi_to_fb2.xhtml_page(numbered(tag), notes=notes).decode()
    assert [int(n) for n in re.findall(r"para(\d+) here", page)] == list(range(5000)) and not notes


def test_markdown_with_thousands_of_open_tags_keeps_all_its_text(tmp_path):
    src = tmp_path / "deep.md"
    src.write_text("\n\n".join(f"<div>para{n} here." for n in range(5000)), encoding="utf-8")
    assert numbers(m.convert_file(src, tmp_path / "deep.fb2")) == list(range(5000))


def test_what_follows_a_block_that_went_up_comes_after_it():
    import random
    from lxml import etree
    import html_to_fb2
    pick = random.Random(5)
    for _ in range(300):
        root = etree.Element("html")
        spots = [root]
        for n in range(120):
            el = etree.SubElement(pick.choice(spots[-3:]), pick.choice(["div", "p", "i", "a", "table", "tr", "td", "br"]))
            el.text, el.tail = pick.choice([(f"t{n} ", f"u{n} "), (None, f"u{n} "), (f"t{n} ", None)])
            spots.append(el)
        before = "".join(root.itertext())
        html_to_fb2.flatten_deep(root, limit=pick.choice([1, 4, 10]))
        assert "".join(root.itertext()) == before


def test_table_and_link_far_down_stay():
    import html_to_fb2
    root = html_to_fb2.parse_html("<div>x" * 3000 + "<table><tr><td>one</td><td><b>two</b></td></tr></table>"
                                  "<p><i>see <a href='#n'>1</a><img src='p.png'></i> end</p>")
    assert [td.text_content() for td in root.iter("td")] == ["one", "two"] and next(root.iter("a")).get("href") == "#n"
    assert [img.get("src") for img in root.iter("img")] == ["p.png"]


def test_pages_made_to_use_up_time_are_quick():
    import html_to_fb2
    for page in ("<div>" * 300_000, "<div>x" * 200_000 + "</div>y" * 200_000, "<i>x" * 300_000, "<table>x" * 200_000,
                 "<ul><li>x" * 100_000, "<div>" * 3000 + "<b>x</b>" * 200_000, "<div><i>x</div>" * 100_000,
                 "<div>" * 2100 + "<p><i>x</p>" * 100_000):
        start = time.process_time()
        html_to_fb2.parse_html(page)
        assert time.process_time() - start < 20, page[:40]


@pytest.mark.parametrize("ending", ["", "<b>"])
def test_epub_page_of_very_many_levels_is_quick(tmp_path, ending):
    """Also with a version of the parser that builds a tree of any depth."""
    src = epub(tmp_path / "deep.epub", "<div>x " * 30_000 + ending + "</div>" * 30_000)
    start = time.process_time()
    text = text_of(m.convert_file(src, tmp_path / "deep.fb2"))
    assert time.process_time() - start < 60 and text.split().count("x") == 30_000


@pytest.mark.parametrize("levels", [300, 1000])
def test_deep_epub_page_keeps_all_its_text(tmp_path, levels):
    src = epub(tmp_path / "deep.epub", nested(levels))
    report = []
    text = text_of(m.convert_file(src, tmp_path / "deep.fb2", report=report))
    assert text.split().count("x") == levels and "Deep. End." in text and not report


def test_deep_page_becomes_a_word_file(tmp_path):
    src = tmp_path / "deep.html"
    src.write_text(f"<html><body>{nested(1000)}</body></html>", encoding="utf-8")
    from docx import Document
    doc = Document(str(m.convert_file(src, tmp_path / "deep.docx")))
    text = " ".join(p.text for p in doc.paragraphs)
    assert text.split().count("x") == 1000 and "End." in text


def test_many_deep_tags_side_by_side_are_quick(tmp_path):
    words = "".join(f"<b>word{i} </b>" for i in range(100_000))
    src = tmp_path / "wide.html"
    src.write_text(f"<html><body>{'<div>' * 120}<p>{words}</p>{'</div>' * 120}</body></html>", encoding="utf-8")
    start = time.monotonic()
    m.convert_file(src, tmp_path / "wide.fb2")
    assert time.monotonic() - start < 30
    text = text_of(tmp_path / "wide.fb2")
    assert "word0 " in text and "word99999" in text


def test_deep_tags_keep_text_tails_and_comments_in_order():
    from lxml import etree
    import html_to_fb2
    root = etree.fromstring("<r>A<a>B<b>C<c>D</c>E<!--x-->F</b>G</a>H<a>I</a>J</r>")
    assert html_to_fb2.flatten_deep(root, limit=1) == 2  # b and c
    assert etree.tostring(root, method="html") == b"<r>A<a>BCDE<!--x-->FG</a>H<a>I</a>J</r>"


@pytest.mark.parametrize("tag", ["dd", "dt", "p", "li", "div", "blockquote", "center", "span", "font", "i", "td", "table"])
def test_twelve_thousand_paragraphs_up_to_the_last(tmp_path, tag):
    src = tmp_path / "long.html"
    lines = numbered(tag, 12000)
    around = {"dd": "dl", "dt": "dl", "li": "ul", "td": "table"}.get(tag, "div")
    src.write_text(f"<html><body><{around}>{lines}</{around}><p>End.</p></body></html>", encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / "long.fb2", report=report)
    found = numbers(out)
    assert found[-1] == 11999 and found == list(range(12000)) and text_of(out).endswith("End.") and not report


@pytest.mark.parametrize("given, wanted", [
    ("<table>loose<tr><td>cell</td></tr></table>", ["loose", "cell"]),
    ("<table>a<table>b<table>c", ["a", "b", "c"]),
    ("<table><form><tr><td>one<td>two</form></table>", ["one", "two"]),
    ("<table><td>one<td>two</table>", ["one", "two"]),
    ("<table><tr>row<td>one</table>", ["row", "one"]),
])
def test_text_outside_the_cells_of_a_table_stays(tmp_path, given, wanted):
    src = tmp_path / "table.html"
    src.write_text(f"<html><body><p>Start.</p>{given}</body></html>", encoding="utf-8")
    assert text_of(m.convert_file(src, tmp_path / "table.fb2")).split()[-len(wanted):] == wanted


def test_text_after_an_open_br_in_a_damaged_epub_page_stays(tmp_path):
    src = epub(tmp_path / "br.epub", "<p>One<br>two<img src='x.png'>three</p><hr class='a'><p>Four</p>")
    text = text_of(m.convert_file(src, tmp_path / "br.fb2"))
    assert all(word in text for word in ("One", "two", "three", "Four"))


def test_random_pages_lose_no_text(tmp_path):
    import random
    import html_to_fb2
    tags = ("div p span i b a font table tr td th tbody caption ul ol li dl dt dd blockquote center h2 h3 pre section label "
            "sup code q details custom br hr").split()
    for seed in range(400):
        pick, parts, still_open = random.Random(seed), [], []
        for n in range(pick.randint(5, 60)):
            if pick.random() < 0.6 or not still_open:
                still_open.append(pick.choice(tags))
                parts.append(f"<{still_open[-1]}>")
            else:
                parts.append(f"</{still_open.pop(pick.randrange(len(still_open)))}>")
            parts.append(f" para{n} here ")
        src = tmp_path / "random.html"
        src.write_text("<html><body>" + "".join(parts) + "</body></html>", encoding="utf-8")
        root, _ = html_to_fb2.html_book(src)
        text = " ".join(root.itertext())
        assert not [part for part in parts if part.startswith(" para") and part.strip() not in " ".join(text.split())], seed


def test_long_page_whose_paragraphs_start_with_dd(tmp_path):
    # Old library pages start each paragraph with <dd> and never close it.
    src = tmp_path / "long.html"
    src.write_text("<html><head><title>Long</title></head><body><h2>One</h2>" + "".join(
        f"<dd>&nbsp;&nbsp; Paragraph {n} ends here.\n" for n in range(5000)) + "</body></html>", encoding="utf-8")
    report = []
    m.convert_file(src, tmp_path / "long.fb2", report=report)
    lines = ["".join(p.itertext()).strip() for p in ET.parse(tmp_path / "long.fb2").iter() if p.tag.endswith("}p")]
    assert [line for line in lines if line.startswith("Paragraph")] == [f"Paragraph {n} ends here." for n in range(5000)]
    assert not any("levels" in line for line in report)


def test_dd_that_is_left_open():
    import html_to_fb2
    end = html_to_fb2.end_descriptions
    assert end("<dl><dt>a<dd>b<dd>c</dl>") == "<dl><dt>a</dt><dd>b</dd><dd>c</dl>"
    assert end("<dd><i>a<dd>b</i><dd>c") == "<dd><i>a</i></dd><dd><i>b</i></dd><dd>c"
    for same in ("<i><dl><dd>a</dd></dl></i>", "<dl><dd>a<dl><dd>b</dd></dl></dd><dd>c</dd></dl>",
                 "<dd>a<!-- <dd> --><script>'<dd>'</script>", "<p>no such tag</p>"):
        assert end(same) == same
