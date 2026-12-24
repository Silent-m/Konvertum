"""Pages of EPUB books as different publishers and programs write them: named character codes in a page with a document
type, notes marked {1}, a chapter laid out in a table, styles of whole kinds of elements and lists of pictures."""
import time
import zipfile

import pytest

pytest.importorskip("docx")

import epub_to_fb2 as e  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from test_book_layouts import FB, epub, read, texts  # noqa: E402

DOCTYPE = '<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.1//EN" "http://www.w3.org/TR/xhtml11/DTD/xhtml11.dtd"{}>'


def with_doctype(path, own="", encoding="utf-8"):
    """The book path with a document type at the top of every page and of its contents."""
    out = path.with_name("typed.epub")
    with zipfile.ZipFile(path) as old, zipfile.ZipFile(out, "w") as new:
        for name in old.namelist():
            data = old.read(name)
            if name.endswith((".xhtml", ".ncx")):
                text = data.decode()
                data = (f'<?xml version="1.0" encoding="{encoding}"?>' + DOCTYPE.format(own) + text).encode(encoding)
            new.writestr(name, data)
    return out


@pytest.mark.parametrize("encoding", ["utf-8", "utf-16"])
def test_named_codes_in_a_page_with_a_document_type(tmp_path, encoding):
    page = "<p>L&rsquo;air &ndash; <i>&laquo;&nbsp;d&rsquo;ici&nbsp;&raquo;</i>&hellip; A &amp; B &lt;1&gt;</p>"
    book = with_doctype(epub(tmp_path / "b.epub", [page]), encoding=encoding)
    assert "".join(read(book).find(f".//{FB}p").itertext()) == "L’air – «\xa0d’ici\xa0»… A & B <1>"


def test_very_many_named_codes_are_quick(tmp_path):
    book = with_doctype(epub(tmp_path / "b.epub", ["<p>" + "it&rsquo;s <i>so</i> " * 40000 + "</p>"]), encoding="utf-16")
    start = time.monotonic()
    assert "".join(read(book).find(f".//{FB}p").itertext()).split() == ["it’s", "so"] * 40000
    assert time.monotonic() - start < 15


def test_named_codes_in_the_contents_give_the_chapters(tmp_path):
    pages = ["<p>I. &ndash; L&rsquo;aube</p><p>One.</p><p>II. &ndash; L&rsquo;ombre</p><p>Two.</p>"]
    pages[0] = pages[0].replace("<p>I.", '<p id="a">I.').replace("<p>II.", '<p id="b">II.')
    toc = [("I. &ndash; L&rsquo;aube", "p0.xhtml#a"), ("II. &ndash; L&rsquo;ombre", "p0.xhtml#b")]
    body = read(with_doctype(epub(tmp_path / "b.epub", pages, toc=toc)))
    assert texts(body, "title")[-2:] == ["I. – L’aube", "II. – L’ombre"]


def test_codes_that_a_page_makes_itself_are_not_unfolded(tmp_path):
    own = ' [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;"><!ENTITY f SYSTEM "file:///etc/passwd">]'
    body = read(with_doctype(epub(tmp_path / "b.epub", ["<p>x&b;y&f;z&rsquo;</p>"]), own=own))
    text = "".join(body.itertext())
    assert "aaaa" not in text and "root:" not in text and "x&b;y&f;z’" in text


def test_notes_marked_with_curly_brackets(tmp_path):
    text = "".join(f'<p>Word {n}<a id="r{n}" href="p1.xhtml#n{n}">{{{n}}}</a> goes on.</p>' for n in (1, 2, 3))
    notes = "".join(f'<p><a id="n{n}" href="p0.xhtml#r{n}">{{{n}}}</a> Note text {n}.</p>' for n in (1, 2, 3))
    out = m.convert_file(epub(tmp_path / "b.epub", [text, notes]), tmp_path / "out.fb2")
    data = out.read_text(encoding="utf-8")
    assert data.count('type="note"') == 3 and data.count("<p>Note text ") == 3 and "{" not in data.split("notes")[-1]


def test_a_chapter_laid_out_in_a_table_is_no_table(tmp_path):
    long = "<p>" + "A sentence of the chapter. " * 80 + "</p>"
    page = f"<table><tr><td><h2>First</h2>{long}<table><tr><td>a</td><td>b</td></tr></table><h2>Second</h2>{long}</td>"
    body = read(epub(tmp_path / "b.epub", [page + "</tr></table>"]))
    assert [t for t in texts(body, "title") if t in ("First", "Second")] == ["First", "Second"]
    assert len(list(body.iter(FB + "table"))) == 1 and texts(body, "td") == ["a", "b"]
    short = "<table><tr><td><h3>Left</h3><p>x</p><h3>Under</h3></td><td>y</td></tr></table>"
    assert len(list(read(epub(tmp_path / "c.epub", [short])).iter(FB + "table"))) == 1


def test_styles_of_whole_kinds_of_elements(tmp_path):
    css = "dfn { font-style: normal } em { font-style: normal; letter-spacing: 2px }"
    page = "<p><dfn>plain</dfn> <cite>title</cite> <em>stress</em> <i>slanted</i></p>"
    assert texts(read(epub(tmp_path / "b.epub", [page], css)), "emphasis") == ["title", "stress", "slanted"]


def test_a_list_of_pictures_stays(tmp_path):
    links = "".join(f'<p><a href="p1.xhtml#i{n}">Picture {n}</a></p>' for n in range(5))
    places = "<h2>Chapter</h2>" + "".join(f'<p id="i{n}">Place {n}.</p>' for n in range(5))
    for title, kept in (("ILLUSTRATIONS", True), ("List of figures", True), ("Contents", False)):
        body = read(epub(tmp_path / "b.epub", [f"<h2>{title}</h2>{links}", places]))
        assert ("Picture 3" in "".join(body.itertext())) == kept
    assert e.LIST_TITLE.match("Список иллюстраций") and not e.LIST_TITLE.match("Table des matières")
