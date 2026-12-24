"""Books as small free libraries make them: web pages with tags of their own or saved by Word, notes with Roman numbers,
contents with bare chapter numbers, and notes that Calibre writes."""
import pytest

pytest.importorskip("docx")

from test_book_layouts import FB, epub, read, texts  # noqa: E402

import html_to_fb2  # noqa: E402
import mobi_to_fb2  # noqa: E402


def page(tmp_path, body, head="", lang=' lang="en"'):
    path = tmp_path / "b.html"
    path.write_text(f"<html{lang}><head><title>A book</title>{head}</head><body>{body}</body></html>", encoding="utf-8")
    return read(path)


def notes(root):
    found = next((b for b in root.getroottree().getroot().iter(FB + "body") if b.get("name") == "notes"), None)
    return [] if found is None else [" ".join("".join(p.itertext()) for p in s.findall(FB + "p"))
                                     for s in found.iter(FB + "section")]


def test_paragraphs_and_verse_in_tags_of_the_sites_own(tmp_path):
    body = page(tmp_path, "<h1>Lake</h1>\n<z><o></o>One <q1>word</q1> more.</z>\n"
                "<z><o></o>Two.\n<st>A pause.</st>\nThree.</z>\n"
                "<div><pms><pmm>\n<h2>I</h2>\n<z><o></o><v>The water,</v><c></c>\n<v>the <i>shore</i>,</v><c></c></z>\n"
                "<z><o></o><v>the boat,</v><c></c>\n<v>the oar.</v><c></c></z>\n</pmm></pms></div>\n")
    assert [t for t in texts(body, "p") if t not in ("Lake", "I")] == ["One word more.", "Two.", "A pause.", "Three."]
    poem, = body.iter(FB + "poem")
    assert [len(s) for s in poem.iter(FB + "stanza")] == [2, 2]
    assert texts(poem, "v") == ["The water,", "the shore,", "the boat,", "the oar."]
    assert "I" in texts(body, "title")


def test_unknown_tags_inside_a_sentence_stay_in_it(tmp_path):
    body = page(tmp_path, "<h1>Lake</h1><p>The <name>Anna</name> of <place>Lund</place>.</p>"
                "<div>And <name>Per</name>, too.</div>")
    assert "The Anna of Lund." in texts(body, "p") and "And Per, too." in texts(body, "p")


def test_notes_of_a_page_saved_by_word(tmp_path):
    words = "The lake is wide and the boat is slow on the water. " * 3
    body = page(tmp_path, f'<h1>Lake</h1><p>{words}<a href="#_ftn1" name="_ftnref1"><span>[1]</span></a></p>'
                '<h1>Shore</h1>'
                f'<p>{words}</p><div><hr><div id=ftn1><p><a href="#_ftnref1" name="_ftn1">'
                "<span>[1]</span></a> A small lake.</p>"
                "</div></div>")
    assert notes(body) == ["A small lake."]
    assert [a.get("type") for a in body.iter(FB + "a")] == ["note"]


def test_a_link_to_a_named_place_in_an_old_page(tmp_path):
    body = page(tmp_path, '<h1>Lake</h1><p>See <a href="#two">the second part</a>.</p><h2>One</h2><p>x</p>'
                '<h2><a name="two">Two</a></h2><p>y</p>')
    link, = body.iter(FB + "a")
    target = link.get("{http://www.w3.org/1999/xlink}href")[1:]
    assert any(el.get("id") == target for el in body.iter())


@pytest.mark.parametrize("text, lang", [
    ("Le bateau est sur le lac et les enfants ne sont pas dans la maison avec leur mère.", "fr"),
    ("Das Boot ist auf dem See und die Kinder sind nicht in dem Haus mit der Mutter.", "de"),
    ("The boat is on the lake and the children are not in the house with their mother.", "en")])
def test_the_language_of_a_page_that_does_not_name_it(tmp_path, text, lang):
    (tmp_path / "b.html").write_text(f"<h1>1</h1><p>{text}</p>", encoding="utf-8")
    book = html_to_fb2.html_book(tmp_path / "b.html")[0]
    assert next(book.iter(FB + "lang")).text == lang


def test_a_chapter_number_in_the_contents_is_no_note(tmp_path):
    chapters = [f'<div id="ch{n}"><h2>{n}</h2><p>Text of chapter {n}.</p></div>' for n in ("I", "II", "V")]
    contents = "".join(f'<p><a href="p{k}.xhtml#ch{n}">{n}</a>. In which part {n} is told.</p>'
                       for k, n in enumerate(("I", "II", "V")))
    body = read(epub(tmp_path / "b.epub", chapters + [contents]))
    assert notes(body) == []
    assert [t for t in texts(body, "p") if t.startswith("Text of")] == [
        f"Text of chapter {n}." for n in ("I", "II", "V")]


def test_notes_with_roman_numbers(tmp_path):
    marks = ("i", "ii", "iv", "v")
    text = "".join(f'<p>Line {n}<span><a href="p1.xhtml#n{n}" id="r{n}">({n})</a></span>, more.</p>' for n in marks)
    ends = "".join(f'<p><a href="p0.xhtml#r{n}" id="n{n}">{n}</a>&#160;&#160;Note {n} of the book.</p>' for n in marks)
    body = read(epub(tmp_path / "b.epub", ["<h1>One</h1>" + text, ends]))
    assert [n.strip() for n in notes(body)] == [f"Note {n} of the book." for n in marks]


def test_notes_as_calibre_writes_them(tmp_path):
    text = '<h1>One</h1><p>A lake<a class="noteref" href="p1.xhtml#n1" id="r1">1</a>.</p>'
    note = ('<dl id="n1" class="footnote"><dt>[<a href="p0.xhtml#r1">\u21901</a>]</dt>'
            "<dd><p>A small one.</p></dd></dl>")
    assert notes(read(epub(tmp_path / "b.epub", [text, note]))) == ["A small one."]
    note = ('<p id="n1">[<a href="p0.xhtml#r1">\u21901</a>]</p>'
            "<blockquote><blockquote>A small one.</blockquote></blockquote>")
    text = text.replace(' class="noteref"', "")
    assert [n.strip() for n in notes(read(epub(tmp_path / "c.epub", [text, note])))] == ["A small one."]


def test_the_number_of_a_note_in_big_letters_is_no_heading_in_a_kindle_book():
    made = mobi_to_fb2.xhtml_page('<p><font size="4">[</font><a href="#x"><font size="4">\u21906</font></a>'
                                  '<font size="4">]'
                                  "</font></p><blockquote>A note.</blockquote>", find_headings=True)
    assert b"<h" not in made.split(b"<body", 1)[1]
    made = mobi_to_fb2.xhtml_page('<p><font size="5">Six</font></p><p>Text.</p>', find_headings=True)
    assert b"<h" in made.split(b"<body", 1)[1]


def test_a_repeated_sign_does_not_tell_the_language(tmp_path):
    (tmp_path / "b.html").write_text("<h1>1</h1>" + "<p>%e prints the value as 1e5</p><p>e</p>" * 9, encoding="utf-8")
    assert next(html_to_fb2.html_book(tmp_path / "b.html")[0].iter(FB + "lang")).text == "en"
