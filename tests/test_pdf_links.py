"""Links inside a PDF file: they lead to the same place in the converted book, in every format."""
import re
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

pytest.importorskip("pypdfium2")
import pdf_to_fb2  # noqa: E402
from test_pdf_reading import WORDS, drawn, paragraphs  # noqa: E402

HREF = "{http://www.w3.org/1999/xlink}href"


def filled(page, x, y, count, size=11, width=440, step=13.5):
    """Lines of plain text from y down; gives the height of the next line."""
    page.setFont("Helvetica", size)
    n = 0
    for _ in range(count):
        line = ""
        while page.stringWidth(line + " " + WORDS[(n * 7) % len(WORDS)], "Helvetica", size) < width:
            line = f"{line} {WORDS[(n * 7) % len(WORDS)]}".strip()
            n += 1
        page.drawString(x, y, line)
        y -= step
    page.drawString(x, y, "and so it ends.")
    return y - 2 * step


def linked(page, x, y, before, text, name, after="", size=11):
    """A line of which a part is a link to the place called name."""
    page.setFont("Helvetica", size)
    page.drawString(x, y, before + text + after)
    a = x + page.stringWidth(before, "Helvetica", size)
    page.linkRect("", name, (a, y - 2, a + page.stringWidth(text, "Helvetica", size), y + size - 1), relative=1)


def links(root):
    """[(text of a link, text of the place it leads to)]"""
    places = {el.get("id"): el for el in root.iter() if el.get("id")}
    return [("".join(a.itertext()), " ".join(" ".join(places[a.get(HREF)[1:]].itertext()).split()) or places[a.get(HREF)[1:]].tag)
            for a in root.iter("{*}a") if a.get(HREF).startswith("#") and a.get("type") != "note"]


def example(tmp_path):
    def first(page):
        page.setFont("Helvetica-Bold", 18)
        page.drawString(70, 760, "Beginning")
        linked(page, 70, 720, "As the list says ", "[2", "two", ", 3], the river is long.")
        linked(page, 70, 692, "Look at ", "Stars", "chapter", " for the sky, and at the web.")
        filled(page, 70, 660, 6)

    def second(page):
        page.setFont("Helvetica-Bold", 18)
        page.bookmarkHorizontalAbsolute("chapter", 780)
        page.drawString(70, 760, "Stars")
        y = filled(page, 70, 720, 8)
        page.setFont("Helvetica-Bold", 18)
        page.drawString(70, y, "Literature")
        page.setFont("Helvetica", 11)
        for n, line in enumerate(("[1] Alder, On rivers, 1901.", "[2] Birch, On stars, 1902.", "[3] Cedar, On hills, 1903.")):
            page.bookmarkPage(("one", "two", "three")[n], "XYZ", left=70, top=y - 19 - 14 * n)
            page.drawString(70, y - 30 - 14 * n, line)
    return drawn(tmp_path / "links.pdf", [first, second])


def test_links_lead_to_their_place(tmp_path):
    root = m.fb2_source(example(tmp_path))[0]
    found = dict(links(root))
    assert found["[2"] == "[2] Birch, On stars, 1902."
    assert found["Stars"].startswith("Stars")
    # The list stays in the book as it is and does not become notes; no word is lost around the links.
    assert "[3] Cedar, On hills, 1903." in paragraphs(root)
    assert "As the list says [2, 3], the river is long." in " ".join(paragraphs(root))
    assert len(root.findall("{*}body")) == 1


@pytest.mark.parametrize("ending", ["docx", "odt", "rtf", "epub", "html", "md"])
def test_links_stay_in_every_format(tmp_path, ending):
    out = tmp_path / f"book.{ending}"
    m.convert_file(example(tmp_path), out)
    if ending == "docx":
        text = zipfile.ZipFile(out).read("word/document.xml").decode()
        names = re.findall(r'<w:hyperlink w:anchor="(_Fb2Link_\d+)"', text)
        assert len(set(names)) == 3 and all(f'w:name="{name}"' in text for name in names)
    elif ending == "odt":
        text = zipfile.ZipFile(out).read("content.xml").decode()
        names = re.findall(r'xlink:href="#(_Fb2Link_\d+)"', text)
        assert len(set(names)) == 3 and all(f'text:name="{name}"' in text for name in names)
    elif ending == "rtf":
        text = out.read_text("ascii")
        names = re.findall(r'\\\\l "(_Fb2Link_\d+)"', text)
        assert len(set(names)) == 3 and all(rf"\bkmkstart {name}" in text for name in names)
    elif ending == "epub":
        book = zipfile.ZipFile(out)
        text = "".join(book.read(n).decode() for n in book.namelist() if n.endswith(".xhtml"))
        assert re.search(r'<a href="[^"]*#([^"]+)">\[2</a>.*id="\1"', text, re.S)
    elif ending == "html":
        text = out.read_text("utf-8")
        assert re.search(r'<a href="#([^"]+)">\[2</a>.*id="\1"', text, re.S)
    elif ending == "md":
        assert re.search(r'\]\(#([\w-]+)\).*<a id="\1"></a>', out.read_text("utf-8"), re.S)


def test_the_mark_of_a_note_is_known_by_its_link(tmp_path):
    def draw(page):
        filled(page, 70, 760, 5)
        page.setFont("Helvetica", 11)
        page.drawString(70, 640, "Ten to the power")
        linked(page, 70 + page.stringWidth("Ten to the power", "Helvetica", 11), 644, "", "1", "source", size=7)  # this one leads to a list of literature
        page.setFont("Helvetica", 11)
        page.drawString(160, 640, "is as much as the river")
        linked(page, 160 + page.stringWidth("is as much as the river", "Helvetica", 11), 644, "", "1", "note", size=7)
        page.setFont("Helvetica", 11)
        page.drawString(285, 640, "carries away.")
        y = filled(page, 70, 610, 12)
        page.bookmarkPage("source", "XYZ", left=70, top=y + 10)
        page.drawString(70, y, "1. Alder, On rivers, 1901.")
        page.line(70, 120, 200, 120)
        page.bookmarkPage("note", "XYZ", left=70, top=112)
        page.setFont("Helvetica", 6)
        page.drawString(70, 107, "1")
        page.setFont("Helvetica", 8.5)
        page.drawString(75, 104, "Measured in the spring of the same year.")
    root = m.fb2_source(drawn(tmp_path / "notes.pdf", [draw]))[0]
    line = next(p for p in root.iter("{*}p") if "Ten to the power" in "".join(p.itertext()))
    assert [a.get("type") for a in line.iter("{*}a")] == [None, "note"]
    assert paragraphs(root, 1)[-1] == "Measured in the spring of the same year."
    assert ("1", "1. Alder, On rivers, 1901.") in links(root)


def test_two_columns_and_turned_pages(tmp_path):
    def draw(page):
        linked(page, 60, 780, "The last entry is ", "Cedar", "right", " and the first one Alder.")
        page.linkRect("", "right", (60, 700, 260, 760), relative=0)
        for x, words in ((60, ("Left one is here.", "Left two is here.")), (320, ("Right one is here.", "Cedar is here."))):
            y = 700
            for n in range(2):
                page.setFont("Helvetica", 10)
                page.drawString(x, y, words[n])
                if words[n].startswith("Cedar"):
                    page.bookmarkPage("right", "XYZ", left=312, top=y + 11)
                y = filled(page, x, y - 26, 12, size=10, width=210, step=12)
    root = m.fb2_source(drawn(tmp_path / "columns.pdf", [draw]))[0]
    assert dict(links(root))["Cedar"].startswith("Cedar is here.")

    def turned(page):
        page.setPageRotation(90)
        page.rotate(90)
        page.translate(0, -595)
        linked(page, 60, 500, "The end is at ", "Birch", "end", " far away.")
        y = filled(page, 60, 470, 8, width=600)
        page.bookmarkPage("end", "XYZ", left=595 - y - 11, top=60)  # as it lies in the file
        page.drawString(60, y, "Birch is the end.")
    root = m.fb2_source(drawn(tmp_path / "turned.pdf", [turned]))[0]
    assert links(root) == [("Birch", "Birch is the end.")]


def test_a_link_covers_only_its_own_letters():
    word = pdf_to_fb2.Word("[12,13]", 100, 135, 500, 10, False, False, False, False)
    word.edges = [2.5 + 5 * n for n in range(7)]
    for x0, x1, target in ((105, 115, "a"), (120, 130, "b")):
        pdf_to_fb2.link_words(word, *pdf_to_fb2.link_part(word, x0, x1), target)
    assert word.link == [(1, 3, "a"), (4, 6, "b")]
    whole = pdf_to_fb2.Word("river", 100, 125, 500, 10, False, False, False, False)
    whole.edges = [2.5 + 5 * n for n in range(5)]
    assert pdf_to_fb2.link_part(whole, 99, 126) == (0, 5) and pdf_to_fb2.link_part(whole, 200, 210) == (0, 0)


def test_places_without_number_end_do_no_harm(tmp_path):
    """Links to pages without text, to places outside the page and to nothing."""
    def draw(page):
        page.bookmarkPage("outside", "XYZ", left=-5000, top=-9000)
        page.bookmarkPage("above", "XYZ", left=70, top=99999)
        linked(page, 70, 700, "It leads ", "outside", "outside", " of the page.")
        linked(page, 70, 660, "It leads ", "above", "above", " of the page.")
        linked(page, 70, 620, "It leads ", "empty", "empty", " of the page.")
    src = drawn(tmp_path / "odd.pdf", [draw, lambda page: page.bookmarkPage("empty")])
    assert "It leads empty of the page." in " ".join(paragraphs(m.fb2_source(src)[0]))


def test_notes_with_small_digits_of_their_own_letters(tmp_path):
    """The mark ² is a letter in some files; the notes stand under text of about their own size."""
    def draw(page):
        filled(page, 70, 760, 5)
        linked(page, 70, 640, "He came from the river", "¹", "first", ", and he stayed.")
        linked(page, 70, 612, "She came from the hills", "²", "second", ".")
        filled(page, 70, 584, 5)
        for name, y, lines in (("first", 480, ["¹River — the long one in the north,", "not the one in the south."]),
                               ("second", 461, ["²Hills — quiet ones."])):
            page.bookmarkPage(name, "XYZ", left=85, top=y + 9)
            page.setFont("Helvetica", 9)
            for n, line in enumerate(lines):
                page.drawString(82 if n == 0 else 70, y - 9.5 * n, line)
    root = m.fb2_source(drawn(tmp_path / "small.pdf", [draw]))[0]
    assert [a.get("type") for a in root.iter("{*}a")] == ["note", "note"]
    assert paragraphs(root, 1) == ["Notes", "1", "River — the long one in the north, not the one in the south.",
                                   "2", "Hills — quiet ones."]


def test_two_names_for_one_place(tmp_path):
    """A picture and the line under it: links to both are kept, and each leads to its own."""
    from html_to_fb2 import Pictures, page_book
    from lxml import etree
    page = etree.fromstring('<body><p><a href="#p-1">One</a>, <a href="#p-2">two</a> and <a href="#p-3">three</a>.</p>'
                            '<p id="p-1"><img src="images/0.png"/></p><p id="p-3"></p><p id="p-2">Under it.</p>'
                            '<table id="p-4"><tr><td>A</td></tr></table><p>See <a href="#p-4">four</a>.</p></body>')
    pictures = Pictures()
    import base64
    name = pictures.add(base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="), "dot")
    page.find(".//img").set("src", name)
    root = page_book("x.pdf", page, {"title": "T"}, pictures)[0]
    assert [place for _, place in links(root)] == ["{http://www.gribuser.ru/xml/fictionbook/2.0}image", "Under it.", "Under it.", "A"]
