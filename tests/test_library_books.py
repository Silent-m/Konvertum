"""Books as open libraries keep them: plain texts with control characters around their headings, web pages that are a
typed text inside <pre>, poems with every line in a block of its own, and handbooks written with old programs."""
import re
import zipfile

import pytest

pytest.importorskip("docx")

import fb2_to_docx as m  # noqa: E402
import html_to_fb2  # noqa: E402
from test_book_layouts import FB, epub, read, texts  # noqa: E402

PROSE = ("     The first paragraph of the book is set in by some spaces and goes on over\n"
         "several lines, each of them broken at the same width, as a typewriter does it, so\n"
         "that only the space at the start of a line tells where a new paragraph be-\n"
         "gins in the typed book, and an empty line does not have to stand between them.\n")


def book(tmp_path, name, data):
    path = tmp_path / name
    path.write_bytes(data)
    return read(path)


def test_a_text_with_control_characters_and_marked_headings(tmp_path):
    text = ("\x14Anna Petrova. The Lake\x15\r\n\r\n     \x14The boat\x15\r\n\r\n     One\x02 day.\r\n"
            "     \x14The shore\x15\r\n     Two.\x1a")
    body = book(tmp_path, "b.txt", text.encode("ascii"))
    assert [t for t in texts(body, "title") if "Lake" not in t] == ["The boat", "The shore"]
    assert "One day." in texts(body, "p") and "Two." in texts(body, "p")


def test_a_file_that_is_no_text_is_refused(tmp_path):
    (tmp_path / "b.txt").write_bytes(b"MZ\x00\x01\x02\x00text\x00\x03")
    with pytest.raises(Exception, match="not a valid text file"):
        m.convert_file(tmp_path / "b.txt", tmp_path / "out.fb2")


def test_verse_in_a_text_keeps_its_lines(tmp_path):
    verse = "\n".join(f"A line of the poem that is as long as number {n}," for n in range(10, 40))
    assert len(texts(book(tmp_path, "b.txt", verse.encode()), "p")) == 30


@pytest.mark.parametrize("opened", ["<pre>", "<pre><div>Library</div><pre>"])
def test_a_page_that_is_a_typed_book(tmp_path, opened):
    page = (f"<html><head><title>A book</title></head><body>{opened}<ul><h2>One</h2></ul>\n{PROSE * 4}"
            f"     With <i>slanted</i> words.\n<ul><h2>Two</h2></ul>\n{PROSE * 4}</body></html>")
    body = book(tmp_path, "b.html", page.encode())
    found = texts(body, "p")
    assert texts(body, "title") == ["One", "Two"]
    assert sum(t.startswith("The first paragraph") and t.endswith("between them.") for t in found) == 8
    assert any("where a new paragraph begins in" in t for t in found) and "With slanted words." in found
    assert texts(body, "emphasis") == ["slanted"]


def test_a_typed_page_keeps_its_text_under_a_heading_that_is_the_title(tmp_path):
    lines = "".join(f"     Line {n} of the play.\n" for n in range(60))
    page = f"<html><head><title>The play</title></head><body><pre><ul><h2>The play</h2></ul>\n{lines}</body></html>"
    found = texts(book(tmp_path, "b.html", page.encode()), "p")
    assert "Line 0 of the play." in found and "Line 59 of the play." in found


def test_a_listing_on_a_page_keeps_its_lines(tmp_path):
    code = "".join(f"for i in range({n}):\n    print(i)\n" for n in range(150))
    root = html_to_fb2.parse_html(f"<html><body><pre>{code}</pre></body></html>")
    html_to_fb2.typed_pages(root.find("body"), f"<pre>{code}</pre>", "page")
    assert root.find("body")[0].tag == "pre" and "".join(root.itertext()).count("\n") >= 299


def test_text_beside_the_title_is_no_title_page(tmp_path):
    body = read(epub(tmp_path / "b.epub", ["<h2>Sample</h2>The whole text stands in no paragraph.", "<p>More.</p>"]))
    assert "The whole text stands in no paragraph." in texts(body, "p")


def test_every_line_of_a_poem_in_a_block_of_its_own(tmp_path):
    def stanza(*lines):
        return '<div class="stanza">' + "".join(f'<div class="verse">{line}</div>' for line in lines) + "</div>"
    page = ("<h2>Poem</h2>" + stanza("One,", 'says <em class="book-title">The Name</em>!') +
            '<div class="stanza-spacer">\xa0</div>' + stanza("Three,", "four.") + "<p>After it.</p>")
    body = read(epub(tmp_path / "b.epub", [page]))
    poems = list(body.iter(FB + "poem"))
    assert len(poems) == 1 and [len(s) for s in poems[0].iter(FB + "stanza")] == [2, 2]
    assert texts(poems[0], "v") == ["One,", "says The Name!", "Three,", "four."] and poems[0].find(FB + "title") is None


def test_text_before_the_contents_with_a_link_to_the_internet(tmp_path):
    links = "".join(f'<li><a href="p{n}.xhtml">Chapter number {n} of this long handbook for everybody</a></li>'
                    for n in (1, 2, 3))
    first = ('<h1>Handbook</h1><p>By <a href="mailto:a@example.org">the team</a></p><p>Copyright 2020 the team.</p>'
             f"<p>If you want to print this, use the other version of the book.</p><ul>{links}</ul>")
    body = read(epub(tmp_path / "b.epub", [first] + [f"<h1>C{n}</h1><p>x</p>" for n in (1, 2, 3)]))
    found = texts(body, "p")
    assert "By the team" in found and "Copyright 2020 the team." in found and any("print this" in t for t in found)
    assert not any("Chapter number" in t for t in found)


def test_one_warning_for_a_picture_shown_twice(tmp_path):
    src = epub(tmp_path / "b.epub", ['<p>a <img src="no.png"/> b <img src="no.png"/></p>'] * 2)
    from epub_to_fb2 import epub_book
    assert len([w for w in epub_book(src)[1] if "no.png" in w]) == 1


def odt(path, content, pictures=()):
    names = {p: f"urn:oasis:names:tc:opendocument:xmlns:{p}:1.0" for p in ("office", "text", "drawing")}
    root = (f'<o:document-content xmlns:o="{names["office"]}" xmlns:t="{names["text"]}" xmlns:d="{names["drawing"]}" '
            f'xmlns:x="http://www.w3.org/1999/xlink"><o:body><o:text>{content}</o:text></o:body></o:document-content>')
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        zf.writestr("content.xml", root)
        for name in pictures:
            zf.writestr(name, b"VCLMTF")
    return path


def test_an_odt_file_with_numbers_as_names_of_places(tmp_path):
    src = odt(tmp_path / "b.odt",
              '<t:list xml:id="123"><t:list-item><t:p>One</t:p></t:list-item></t:list><t:p>Two</t:p>')
    assert "Two" in texts(read(src), "p") and any("One" in t for t in texts(read(src), "p"))
    with pytest.raises(Exception, match="not a valid ODT file"):
        m.convert_file(odt(tmp_path / "c.odt", '<t:list xml:id="123"/><t:p>One</t:q>'), tmp_path / "c.fb2")


def test_a_picture_of_an_unknown_kind_in_an_odt_file_is_counted_once(tmp_path):
    from odt_to_fb2 import odt_book
    frame = '<t:p>a<d:frame><d:image x:href="Pictures/1.svm"/></d:frame></t:p>'
    warnings = " ".join(odt_book(odt(tmp_path / "b.odt", frame, ["Pictures/1.svm"]))[1])
    assert re.findall(r"(\d+) picture", warnings) == ["1"]


def test_the_rest_of_a_long_line_of_verse_goes_with_it(tmp_path):
    verse = ("  The keeper counts the boats that pass and writes the hour of each in\n      his book,\n  He lights the lamp,\n"
             "    And looks at the sea,\n  The wind is cold and the stones are wet and every gull has gone to its\n"
             "      Northern nest,\n  He shuts the door,\n") * 6
    lines = texts(book(tmp_path, "b.txt", verse.encode()), "p")
    assert lines[:5] == ["The keeper counts the boats that pass and writes the hour of each in his book,", "He lights the lamp,",
                         "And looks at the sea,", "The wind is cold and the stones are wet and every gull has gone to its Northern nest,",
                         "He shuts the door,"]
