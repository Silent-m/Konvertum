"""EPUB books: text that the book does not show is left out, but nothing that a reader could see is lost."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from test_packed_limits import epub, text_of  # noqa: E402

SHOWN = "<p>Shown before.</p>{}<p>Shown after.</p>"


def words_of(tmp_path, body, css="", to="fb2", more=()):
    head = f"<style>{css}</style>" if css else ""
    src = epub(tmp_path / "a.epub", [("one.xhtml", head + SHOWN.format(body)), *more])
    from lxml import etree
    text = text_of(etree.parse(str(m.convert_file(src, tmp_path / ("a." + to)))).getroot())
    assert "Shown before." in text and "Shown after." in text
    return text


@pytest.mark.parametrize("body, css", [
    ('<p class="secret">SECRET</p>', ".secret { display: none }"),
    ('<p class="a secret b">SECRET</p>', "p.x, p.secret { color: red; display:none !important; }"),
    ('<div id="secret"><p>SECRET</p></div>', "/* } */ #secret { DISPLAY : NONE }"),
    ('<p style="display:none">SECRET</p>', ""),
    ('<p hidden="hidden">SECRET</p>', ""),
    ('<p style="visibility: hidden">SECRET</p>', ""),
    ('<div style="display:none"><div style="display:none"><p>SECRET</p></div><p>SECRET</p></div>', ""),
    ('<p style="display: block; visibility: hidden">SECRET</p>', ""),
    ('<p class="secret">SECRET</p>', ".secret { display: block; visibility: hidden }"),
    ('<p class="secret">SECRET</p>', ".secret { visibility: hidden } .secret { display: block }"),
    ('<p class="secret" style="display: block">SECRET</p>', ".secret { visibility: hidden }"),
    ('<div style="visibility: hidden"><p style="display: block">SECRET</p></div>', ""),
    ('<p style="display: none; visibility: visible">SECRET</p>', ""),
    ('<p style="display: block; display: none">SECRET</p>', ""),
])
def test_hidden_text_is_left_out(tmp_path, body, css):
    assert "SECRET" not in words_of(tmp_path, body, css)


def test_the_text_round_a_hidden_word_stays(tmp_path):
    text = words_of(tmp_path, '<p>One <b>two</b> <span style="display:none">SECRET</span> three, '
                              '<span style="display:none">SECRET</span>four.</p>')
    assert "SECRET" not in text and "One two three, four." in text


@pytest.mark.parametrize("body, css", [
    ('<p>Word<a href="#n1">1</a></p><div class="secret" id="n1"><p>KEPT</p></div>', ".secret { display: none }"),
    ('<p>Word<a href="#n1">1</a></p><div class="secret"><p><a name="n1"/>KEPT</p></div>', ".secret { display: none }"),
    ('<aside xmlns:e="http://www.idpf.org/2007/ops" e:type="footnote" class="secret"><p>KEPT</p></aside>',
     ".secret { display: none }"),
    ('<div class="secret"><h2>KEPT</h2></div>', ".secret { display: none }"),
    ('<p class="secret">KEPT</p>', "@media amzn-mobi { .secret { display: none } }"),
    ('<p class="secret">KEPT</p>', ".secret { display: none } @media amzn-kf8 { .secret { display: block } }"),
    ('<p class="secret">KEPT</p>', ".secret { display: none } .button:checked ~ .secret { display: block }"),
    ('<p class="secret" id="x">KEPT</p>', ".secret { display: none } #x { display: block }"),
    ('<p class="secret">KEPT</p>', ".menu .secret { display: none }"),
    ('<p class="secret">KEPT</p>', ".secret:empty { display: none }"),
    ('<p class="secret" style="display: block">KEPT</p>', ".secret { display: none }"),
    ('<p onclick="show()">Click</p><p class="secret">KEPT</p>', ".secret { display: none }"),
    ('<script src="show.js"></script><p class="secret">KEPT</p>', ".secret { display: none }"),
    ('<p class="secret">KEPT</p>', ".secret { display: inline }"),
])
def test_text_that_a_reader_may_show_stays(tmp_path, body, css):
    assert "KEPT" in words_of(tmp_path, body, css)


def test_a_note_in_another_file_that_a_link_opens_stays(tmp_path):
    text = words_of(tmp_path, '<p>Word<a href="two.xhtml#n1">1</a></p>',
                    more=[("two.xhtml", '<div style="display:none" id="n1"><p>KEPT</p></div>')])
    assert "KEPT" in text


def test_a_style_sheet_that_would_hide_the_book_is_not_believed(tmp_path):
    assert "KEPT" in words_of(tmp_path, '<p class="text">KEPT</p>' + '<p class="text">Words of the book.</p>' * 300,
                              ".text { display: none }")


def test_the_program_of_a_shop_does_not_count(tmp_path):
    assert "SECRET" not in words_of(tmp_path, '<script src="kobo.js"/><p style="display:none">SECRET</p>')


def linked(tmp_path, link, sheet=".secret { display: none }", body='<p class="secret">KEPT</p>', second=""):
    """The text of a book whose first page has the link in its head, and whose style sheet is a file of the book."""
    import zipfile
    page = ('<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>t</title>{}</head>'
            '<body>{}</body></html>')
    src = tmp_path / "a.epub"
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", '<?xml version="1.0"?><container version="1.0" '
                    'xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="content.opf" '
                    'media-type="application/oebps-package+xml"/></rootfiles></container>')
        zf.writestr("content.opf", '<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="2.0">'
                    '<metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></metadata><manifest>'
                    '<item id="a" href="one.xhtml" media-type="application/xhtml+xml"/>'
                    '<item id="b" href="two.xhtml" media-type="application/xhtml+xml"/>'
                    '<item id="c" href="look.css" media-type="text/css"/></manifest>'
                    '<spine><itemref idref="a"/><itemref idref="b"/></spine></package>')
        zf.writestr("one.xhtml", page.format(link, SHOWN.format(body)))
        zf.writestr("two.xhtml", page.format(second, "<p>Second page.</p>"))
        zf.writestr("look.css", sheet)
    from lxml import etree
    return text_of(etree.parse(str(m.convert_file(src, tmp_path / "a.fb2"))).getroot())


def test_a_style_sheet_that_the_page_follows_hides_text(tmp_path):
    assert "KEPT" not in linked(tmp_path, '<link rel="stylesheet" type="text/css" href="look.css"/>')
    assert "KEPT" not in linked(tmp_path, '<link rel="stylesheet" href="look.css" media="all"/>')


@pytest.mark.parametrize("link, second", [
    ("", ""),  # a style sheet that no page follows
    ("", '<link rel="stylesheet" href="look.css"/>'),  # only another page follows it
    ('<link rel="stylesheet" href="look.css" media="amzn-kf8"/>', ""),
    ('<link rel="stylesheet" href="look.css" media="print"/>', ""),
    ('<link rel="alternate stylesheet" title="Night" href="look.css"/>', ""),
    ('<style media="print">.secret { display: none }</style>', ""),
])
def test_a_style_sheet_for_other_pages_or_some_readers_hides_nothing(tmp_path, link, second):
    assert "KEPT" in linked(tmp_path, link, second=second)


@pytest.mark.parametrize("body, css", [
    ('<p class="secret">KEPT</p>', ".secret { display: none; display: block }"),
    ('<div style="visibility: hidden"><p style="visibility: visible">KEPT</p></div>', ""),
    ('<p hidden="until-found">KEPT</p>', ""),
    ('<p class="secret">KEPT</p>', ".secret { display: block; visibility: hidden } .secret { visibility: visible }"),
    ('<p style="display: block !important; display: none">KEPT</p>', ""),
    ('<p class="secret" hidden="hidden">KEPT</p>', ".secret { display: block }"),
    ('<style>.secret { display: block }</style><p class="secret">KEPT</p>', ".secret { display: none }"),
])
def test_text_shown_after_all_stays(tmp_path, body, css):
    assert "KEPT" in words_of(tmp_path, body, css)


def test_a_list_of_names_with_links_into_the_book_is_no_table_of_contents(tmp_path):
    """Its links lead to and fro in the book, those of a table of contents follow the order of the book."""
    chapters = [(f"c{n}.xhtml", f"<h1>Chapter {n}</h1><p>" + "Words of the chapter. " * 40 + "</p>") for n in range(4)]
    names = ["Abel", "Bohr", "Curie", "Dirac", "Euler", "Fermi", "Gauss", "Hertz", "Ising", "Joule"]
    index = "<h1>Index</h1>" + "".join(f'<p><a href="c{(7 * n) % 4}.xhtml">{name}</a></p>' for n, name in enumerate(names))
    from lxml import etree
    text = text_of(etree.parse(str(m.convert_file(epub(tmp_path / "a.epub", chapters + [("index.xhtml", index)]),
                                                  tmp_path / "a.fb2"))).getroot())
    assert all(name in text for name in names) and "Index" in text
    contents = "<h1>Chapters</h1>" + "".join(f'<p><a href="c{n}.xhtml">Chapter {n}, as listed</a></p>' for n in range(4))
    text = text_of(etree.parse(str(m.convert_file(epub(tmp_path / "b.epub", [("list.xhtml", contents)] + chapters),
                                                  tmp_path / "b.fb2"))).getroot())
    assert "as listed" not in text and "Words of the chapter." in text


def test_a_list_of_figures_under_a_bold_line_stays(tmp_path):
    chapters = [(f"c{n}.xhtml", f"<h1>Chapter {n}</h1><p>" + "Words of the chapter. " * 40 + "</p>") for n in range(4)]
    figures = "<p><b>List of figures</b></p>" + "".join(f'<p><a href="c{n}.xhtml">Figure {n}: a drawn thing</a></p>' for n in range(4))
    from lxml import etree
    text = text_of(etree.parse(str(m.convert_file(epub(tmp_path / "a.epub", [("list.xhtml", figures)] + chapters),
                                                  tmp_path / "a.fb2"))).getroot())
    assert "List of figures" in text and "Figure 3: a drawn thing" in text
