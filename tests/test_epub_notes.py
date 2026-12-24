"""Links with numbers in EPUB books: which ones lead to notes, and which to pages, figures and other places; and what
stands next to a table of contents."""
import pytest

pytest.importorskip("docx")
from test_book_layouts import FB, epub, read, texts  # noqa: E402

HREF = "{http://www.w3.org/1999/xlink}href"


def notes(tmp_path):
    from lxml import etree
    bodies = etree.parse(str(tmp_path / "out.fb2")).getroot().findall(FB + "body")
    return [texts(s, "p")[1:] for s in bodies[1].findall(FB + "section")] if len(bodies) > 1 else []


def links(body):
    return [("".join(a.itertext()), a.get("type")) for a in body.iter(FB + "a")]


@pytest.mark.parametrize("holder", ['<div class="footnotes">%s</div>', "%s"])
def test_numbers_that_link_to_each_other(tmp_path, holder):
    text = ('<p>First<a href="p1.xhtml#n1" id="r1">[1]</a> and second<a href="p1.xhtml#n2" id="r2">[2]</a> word.</p>'
            '<div><span>A line of verse<a href="p1.xhtml#n3" id="r3">[3]</a></span></div>')
    held = "".join(f'<p><a href="p0.xhtml#r{n}" id="n{n}">[{n}]</a> Note {word}.</p>'
                   for n, word in enumerate(("one", "two", "three"), 1))
    body = read(epub(tmp_path / "a.epub", [text, holder % held]))
    assert [kind for _, kind in links(body)] == ["note"] * 3
    assert notes(tmp_path) == [["Note one."], ["Note two."], ["Note three."]]
    assert texts(body, "p")[0].startswith("First") and not any("Note" in t for t in texts(body, "p"))


@pytest.mark.parametrize("back", ['class="footnote-backref"', 'class="footnote-back"', 'role="doc-backlink"'])
def test_a_note_number_that_begins_a_paragraph(tmp_path, back):
    held = "".join(f'<li id="fn{n}"><p>Note {word}. <a class="footnote" {back} href="#ref{n}">{n}</a></p></li>'.replace(
        'class="footnote" class="', 'class="footnote ') for n, word in enumerate(("one", "two"), 1))
    body = read(epub(tmp_path / "a.epub", [
        '<p id="ref1"><a class="footnote-ref" href="#fn1">1</a> A verse with its number before it.</p>'
        f'<p>Then<a class="footnote-ref" href="#fn2" id="ref2">2</a> another.</p><div class="footnotes"><ol>{held}</ol></div>']))
    assert notes(tmp_path) == [["Note one."], ["Note two."]]
    assert texts(body, "p") == ["[1] A verse with its number before it.", "Then[2] another."]


def test_the_number_of_a_page_is_no_note(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<p>See page <a href="p1.xhtml#page_12">12</a> and figure <a href="p1.xhtml#x5">5</a>, also '
        '<a href="p1.xhtml#middle">7</a>.</p>',
        '<p><a id="page_12"></a>A paragraph of the book.</p><p id="x5">Fig. 5. A machine.</p>'
        '<p>Text before <a id="middle"></a>the place.</p>']))
    assert notes(tmp_path) == []
    found = texts(body, "p")
    assert found[1:] == ["A paragraph of the book.", "Fig. 5. A machine.", "Text before the place."]
    assert len(links(body)) == 3


def test_a_link_to_an_empty_block_leads_to_the_next_paragraph(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        '<p>Look <a href="#there">there</a>.</p><div><a id="there"></a></div><p>Here it is.</p>']))
    link = next(body.iter(FB + "a"))
    target = next(p for p in body.iter(FB + "p") if "".join(p.itertext()) == "Here it is.")
    assert link.get(HREF) == "#" + target.get("id")


def test_lines_next_to_a_table_of_contents(tmp_path):
    entries = "".join(f'<p><a href="p{n}.xhtml">The chapter number {n}</a></p>' for n in (1, 2, 3, 4))
    body = read(epub(tmp_path / "a.epub", [
        f"<div><p>Printed by Smith.</p><h2>Contents</h2><div>{entries}</div><p>Second edition.</p></div>",
        *(f"<h2>The chapter number {n}</h2><p>Text {n}.</p>" for n in (1, 2, 3, 4))]))
    found = texts(body, "p")
    assert "Printed by Smith." in found and "Second edition." in found
    assert found.count("The chapter number 1") == 1 and "Contents" not in found


def test_a_picture_among_notes_is_kept(tmp_path):
    import zipfile
    from io import BytesIO
    from PIL import Image
    data = BytesIO()
    Image.new("RGB", (30, 30), "red").save(data, "PNG")
    path = epub(tmp_path / "a.epub", [
        '<p>Word<a href="p1.xhtml#n1">1</a>.</p>',
        '<h2>Other</h2><p>Text.</p><div><p id="n1">1. A note.</p><img src="a.png" alt=""/></div>'])
    with zipfile.ZipFile(path, "a") as zf:
        zf.writestr("a.png", data.getvalue())
    assert len(list(read(path).iter(FB + "image"))) == 1


def test_a_formula_that_is_a_drawing_leaves_its_description(tmp_path):
    import zipfile
    path = epub(tmp_path / "a.epub", ['<p>Let <img src="a.svg" alt="x + 1"/> be a number.</p>'])
    with zipfile.ZipFile(path, "a") as zf:
        zf.writestr("a.svg", '<svg xmlns="http://www.w3.org/2000/svg"/>')
    assert texts(read(path), "p") == ["Let x + 1 be a number."]


def test_a_list_whose_items_bring_their_bullets(tmp_path):
    assert texts(read(epub(tmp_path / "a.epub", ["<ul><li>• one</li><li>two</li></ul>"])), "p") == ["• one", "• two"]
