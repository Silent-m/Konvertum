"""There and back: real books are converted to every format the program writes and read back into FB2;
the chapters, notes, tables, links and text must come back as they were. Run with: python -m pytest

The real books are kept in tests/sample-books on the developer's computer only (see SOURCES.md there),
not in the repository: without that folder, the tests that need them are skipped. They come from two
publishing tools: a poetry book with endnotes, a play whose dialogue is set in tables, a novel, a long poem
with many notes, and an anthology with the printed book's page numbers marked in its text. The small
tests at the end need no books.
"""
import sys
from functools import lru_cache
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

BOOKS = Path(__file__).resolve().parent / "sample-books"
FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
HREF = "{http://www.w3.org/1999/xlink}href"
TEXT_HOLDERS = {f"{FB}{name}" for name in ("p", "v", "subtitle", "text-author", "td", "th")}
FORMATS = ("docx", "odt", "rtf", "epub", "html", "md", "txt")

# What each format cannot carry, so that it is not there when the book is read back. Everything else
# in summary() must come back unchanged.
# - Word and ODT files carry everything: the program marks poems, lines of verse and subtitles there with
#   its own paragraph styles ("Verse", "Poem Title", "Text Author", "Section Subtitle").
# - RTF files have no marks for poems and subtitles: their lines come back as paragraphs (with the same
#   text). Bold and italics may be split or joined differently.
# - Markdown has no marks for poems and subtitles either, and a link to a place inside the book that is
#   not a chapter comes back as plain text.
# - A plain text file keeps only the text, the notes, the title and the authors.
LOST = {
    "docx": set(),
    "odt": set(),
    "rtf": {"poems", "verses", "subtitles", "paragraphs", "emphasis", "strong"},
    "epub": set(),
    "html": set(),
    "md": {"poems", "verses", "subtitles", "paragraphs", "emphasis", "strong", "inner_links"},
    "txt": {"poems", "verses", "subtitles", "paragraphs", "emphasis", "strong", "inner_links", "sections",
            "tables", "links", "pictures", "epigraphs", "cites", "text"},
}


def text(el):
    """The text of el, each paragraph (or verse, or table cell) its own piece, all spaces made single."""
    parts = []
    for block in el.iter(*TEXT_HOLDERS):
        if not any(a.tag in TEXT_HOLDERS for a in block.iterancestors()):
            parts.append("".join(block.itertext()))
    if not parts:
        parts = ["".join(el.itertext())]
    return " ".join(" ".join(parts).split())


def summary(path):
    """What a reader sees of the FB2 book at path: its details, chapters, notes, poems, tables, pictures,
    links and text."""
    root = etree.parse(str(path)).getroot()
    info = root.find(f"{FB}description/{FB}title-info")
    bodies = root.findall(f"{FB}body")
    main = bodies[0]
    notes = {s.get("id"): text(s) for b in bodies[1:] for s in b.iter(f"{FB}section") if s.get("id")}
    links = [a for a in main.iter(f"{FB}a")]
    note_links = [a for a in links if a.get("type") == "note"]
    other = [a.get(HREF) or "" for a in links if a.get("type") != "note"]
    sections = list(main.iter(f"{FB}section"))
    return {
        "title": info.findtext(f"{FB}book-title"),
        "authors": [" ".join(text(a).split()) for a in info.findall(f"{FB}author")],
        "sections": [text(s.find(f"{FB}title")) for s in sections if s.find(f"{FB}title") is not None],
        "notes": sorted(notes.get(a.get(HREF, "").lstrip("#"), "(missing)") for a in note_links),
        "poems": len(list(main.iter(f"{FB}poem"))),
        "verses": [text(v) for v in main.iter(f"{FB}v")],
        "tables": [[[text(c) for c in row] for row in table.iter(f"{FB}tr")] for table in main.iter(f"{FB}table")],
        "pictures": len(root.findall(f"{FB}binary")),
        "links": [h for h in other if not h.startswith("#")],
        "inner_links": len([h for h in other if h.startswith("#")]),
        "emphasis": len(list(main.iter(f"{FB}emphasis"))),
        "strong": len(list(main.iter(f"{FB}strong"))),
        "epigraphs": len(list(main.iter(f"{FB}epigraph"))),
        "cites": len(list(main.iter(f"{FB}cite"))),
        "subtitles": [text(s) for s in main.iter(f"{FB}subtitle")],
        "paragraphs": sum(len(list(s.iter(f"{FB}p"))) for s in main if s.tag == f"{FB}section"),
        # The book's text; the title the program writes at the top of the book (an FB2 body title) is
        # not part of it.
        "text": " ".join(text(s) for s in main if s.tag == f"{FB}section"),
    }


def words_with_drawings(path):
    """The words of the FB2 book at path in their order, with what it says of its drawings, as a text file shows them."""
    root = etree.parse(str(path)).getroot()
    for image in root.iter(f"{FB}image"):
        if image.get("alt") and image.get(HREF, "").startswith("#drawing"):
            image.text = f" {image.get('alt')} "
            if not any(a.tag in TEXT_HOLDERS for a in image.iterancestors()):
                image.tag = f"{FB}p"
    return " ".join(text(s) for s in root.find(f"{FB}body") if s.tag == f"{FB}section").split()


@pytest.fixture(scope="module")
def work(tmp_path_factory):
    return tmp_path_factory.mktemp("round-trips")


@lru_cache(maxsize=None)
def as_fb2(book, folder):
    """The sample book, read into FB2 once for all tests."""
    if not (BOOKS / book).is_file():
        pytest.skip(f"the sample book {book} is not on this computer")
    return m.convert_file(BOOKS / book, Path(folder) / f"{Path(book).stem}.fb2", options=m.Options())


def there_and_back(fb2, fmt, name):
    out = m.convert_file(fb2, fb2.with_name(f"{name}.{fmt}"), options=m.Options())
    return m.convert_file(out, fb2.with_name(f"{name}-from-{fmt}.fb2"), options=m.Options())


@lru_cache(maxsize=None)
def round_trip(book, fmt, folder):
    return there_and_back(as_fb2(book, folder), fmt, f"{Path(book).stem}-1")


SAMPLES = ["anthology-with-page-numbers.epub", "novel-with-endnote.epub", "play-with-dialogue-tables.epub",
           "poem-with-many-notes.epub", "poems-with-endnotes.epub"]


def test_poems_with_endnotes(work):
    got = summary(as_fb2("poems-with-endnotes.epub", work))
    assert got["authors"] == ["Phillis Wheatley"]  # the author has four roles in the book's details
    assert got["poems"] >= 40  # Standard Ebooks marks poems with epub:type="z3998:poem"
    assert "To Maecenas" in got["sections"]  # a poem with its own heading stays a chapter
    assert got["sections"].count("I") >= 3  # and so do the numbered parts of longer poems
    assert "Maecenas, you, beneath the myrtle shade," in got["verses"]
    assert len(got["notes"]) == 7 and "(missing)" not in got["notes"]


def test_play_with_dialogue_tables(work):
    got = summary(as_fb2("play-with-dialogue-tables.epub", work))
    assert got["authors"] == ["Oscar Wilde"]
    assert len(got["tables"]) == 3
    rows = [row for table in got["tables"] for row in table]
    assert ["Lane", "I didn’t think it polite to listen, sir."] in rows
    assert ["", "Enter Lane."] in rows  # no space crept in before the full stop
    assert "Act I" in got["sections"]


def test_novel_with_endnote(work):
    got = summary(as_fb2("novel-with-endnote.epub", work))
    assert got["authors"] == ["H. G. Wells"]
    assert [s for s in got["sections"] if s in ("I", "XII", "Epilogue")] == ["I", "XII", "Epilogue"]
    assert len(got["notes"]) == 1 and "(missing)" not in got["notes"]


def test_poem_with_many_notes(work):
    got = summary(as_fb2("poem-with-many-notes.epub", work))
    assert got["authors"] == ["T.S. Eliot"]
    assert len(got["notes"]) == 50 and "(missing)" not in got["notes"]
    assert "I. THE BURIAL OF THE DEAD" in got["sections"]
    assert got["pictures"] == 1  # the cover


def test_page_numbers_of_the_printed_book_are_left_out(work):
    got = summary(as_fb2("anthology-with-page-numbers.epub", work))
    assert got["authors"] == ["Charles Madison Curry", "Erle Elsworth Clippinger"]
    assert "solely to comply with the Divine command" in got["text"]  # was "comply 175 with"
    assert "marching along the high road" in got["text"]  # was "along 173 the"
    assert not any(word.isdigit() and 169 <= int(word) <= 180 for word in got["text"].split()
                   if word.isdigit())


# ---------- there and back ----------
@pytest.mark.parametrize("fmt", FORMATS)
@pytest.mark.parametrize("book", SAMPLES)
def test_round_trip(work, book, fmt):
    before = summary(as_fb2(book, work))
    after = summary(round_trip(book, fmt, work))
    for key in before:
        if key not in LOST[fmt]:
            assert after[key] == before[key], (book, fmt, key)
    if fmt == "txt":  # the text is all there, without its table frames
        assert [w for w in after["text"].split() if w != "|"] == words_with_drawings(as_fb2(book, work))
    else:  # lines of verse come back as paragraphs with the same words
        assert after["text"] == before["text"]


@pytest.mark.parametrize("fmt", FORMATS)
@pytest.mark.parametrize("book", SAMPLES)
def test_second_round_trip_changes_nothing(work, book, fmt):
    once = round_trip(book, fmt, work)
    twice = there_and_back(once, fmt, f"{Path(book).stem}-2")
    assert summary(twice) == summary(once), (book, fmt)


# ---------- the same, in small ----------
SMALL = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
         'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><author><first-name>Anna</first-name>'
         '<last-name>Petrova</last-name></author><book-title>Small</book-title><lang>en</lang></title-info>'
         '</description><body>{}</body><body name="notes"><section id="n1"><title><p>1</p></title>'
         '<p><a l:href="https://example.org">Line 20.</a> See the <a l:href="https://example.org/2">list</a></p>'
         '<cite><p>Quoted in a note.</p></cite></section></body></FictionBook>')
CHAPTERS = "".join(f"<section><title><p>{n}</p></title><p>Text {n}.</p></section>" for n in ("I", "II", "III", "IV"))


@pytest.mark.parametrize("fmt", FORMATS)
def test_spaces_next_to_links_and_bold_words_stay(tmp_path, fmt):
    src = tmp_path / "small.fb2"
    src.write_text(SMALL.format('<section><title><p>One</p></title><table><tr><td><emphasis>Enter </emphasis>'
                                '<strong>Lane</strong><emphasis>.</emphasis></td></tr></table>'
                                '<p>A note<a l:href="#n1" type="note">[1]</a> here.</p></section>' + CHAPTERS),
                   encoding="utf-8")
    got = summary(there_and_back(src, fmt, "small"))
    assert len(got["notes"]) == 1  # no space lost next to the links:
    assert got["notes"][0].endswith("Line 20. See the list Quoted in a note."), got["notes"]
    if fmt != "txt":
        assert got["tables"] == [[["Enter Lane."]]]  # no space before the full stop
        assert got["sections"] == ["One", "I", "II", "III", "IV"]  # the table of contents is not a chapter


POEMS = ('<section><title><p>One</p></title>'
         '<epigraph><poem><stanza><v>Quoted line one</v><v>Quoted line two</v></stanza></poem>'
         '<text-author>Somebody Else</text-author></epigraph>'
         '<p>Prose before.</p><subtitle>A subtitle</subtitle>'
         '<poem><title><p>The Poem</p></title><stanza><v>First line, <emphasis>soft</emphasis></v>'
         '<v>Second line</v></stanza><stanza><v>Third line</v><v>Fourth line</v></stanza>'
         '<text-author>Anna Petrova</text-author></poem>'
         '<p>Prose after.</p><poem><stanza><v>Untitled one</v><v>Untitled two</v></stanza></poem>'
         '<cite><p>A quote.</p><poem><stanza><v>Cited a</v><v>Cited b</v></stanza></poem></cite>'
         '<p>End.</p></section>')


@pytest.mark.parametrize("fmt", ("docx", "odt"))
def test_poems_stay_poems_in_word_and_odt(tmp_path, fmt):
    src = tmp_path / "poems.fb2"
    src.write_text(SMALL.format(POEMS), encoding="utf-8")
    back = etree.parse(str(there_and_back(src, fmt, "poems"))).getroot()
    sec = back.find(f"{FB}body/{FB}section")
    shape = [(etree.QName(c).localname, text(c)) for c in sec if etree.QName(c).localname != "title"]
    assert shape == [("epigraph", "Quoted line one Quoted line two Somebody Else"), ("p", "Prose before."),
                     ("subtitle", "A subtitle"),
                     ("poem", "The Poem First line, soft Second line Third line Fourth line Anna Petrova"),
                     ("p", "Prose after."), ("poem", "Untitled one Untitled two"),
                     ("cite", "A quote. Cited a Cited b"), ("p", "End.")]
    poems = sec.findall(f"{FB}poem")
    assert [len(p.findall(f"{FB}stanza")) for p in poems] == [2, 1]
    assert text(poems[0].find(f"{FB}title")) == "The Poem"
    assert poems[0].find(f"{FB}title/{FB}p/{FB}strong") is None  # not made bold by its look
    assert text(poems[0].find(f"{FB}text-author")) == "Anna Petrova"
    assert poems[0].find(f"{FB}text-author/{FB}emphasis") is None  # not made italic by its look
    assert poems[0].find(f"{FB}stanza/{FB}v/{FB}emphasis") is not None  # the poem's own italics stay
    assert sec.find(f"{FB}epigraph/{FB}poem/{FB}stanza") is not None
    assert sec.find(f"{FB}cite/{FB}poem/{FB}stanza") is not None
