"""Books as libraries of several countries make them: notes marked n9, parts that number their notes again, chapters
without headings, plain texts in other languages and encodings, and reports with page headers."""
import zipfile

import pytest

pytest.importorskip("docx")

from test_book_layouts import FB, epub, read, texts  # noqa: E402
from test_kindle import kf8_book  # noqa: E402
from test_more_library_books import notes, page  # noqa: E402

import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import html_to_fb2  # noqa: E402
import txt_to_fb2  # noqa: E402

WORDS = "The lake is wide and the boat is slow on the water today. " * 3


def text_book(tmp_path, text, encoding="utf-8"):
    src = tmp_path / "b.txt"
    src.write_bytes(text.encode(encoding))
    return txt_to_fb2.txt_book(src)[0]


def marks(root):
    return [("".join(a.itertext()), a.get("type")) for a in root.iter(FB + "a")]


# EPUB and Kindle

def test_notes_marked_with_a_letter_and_a_number(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        f'<h1>Lake</h1><p>{WORDS}<a id="r1" href="p1.xhtml#n1">n1</a> and <a id="r2" href="p1.xhtml#n2">n2</a>.</p>',
        '<h1>Notes</h1><p id="n1"><a href="p0.xhtml#r1">n1</a> A small lake.</p>'
        '<p id="n2"><a href="p0.xhtml#r2">n2</a> An old boat.</p>']))
    assert [kind for _, kind in marks(body)] == ["note", "note"]
    assert [n.split(" ", 1)[-1] if n.startswith("n") else n for n in notes(body)] == ["A small lake.", "An old boat."]


def test_a_letter_and_a_number_without_a_way_back_is_a_link(tmp_path):
    body = read(epub(tmp_path / "a.epub", [
        f'<h1>Lake</h1><p>{WORDS}See map <a href="p1.xhtml#m1">A4</a>.</p>',
        '<h1>Maps</h1><p id="m1">The map of the lake.</p>']))
    assert not notes(body) and "The map of the lake." in texts(body, "p")


def test_parts_that_use_the_same_places_for_their_notes(tmp_path):
    part = ('<h1>{0}</h1><p>' + WORDS + '<a id="r1" href="p2.xhtml#n1">[1]</a></p>')
    body = read(epub(tmp_path / "a.epub", [
        part.format("One"), part.format("Two"),
        '<h1>Notes</h1><p id="n1"><a href="p0.xhtml#r1">[1]</a> Of part one.</p>'
        '<p><a href="p0.xhtml#r1">[1]</a> Of part two.</p>']))
    assert notes(body) == ["Of part one.", "Of part two."]
    assert len({a.get("{http://www.w3.org/1999/xlink}href") for a in body.iter(FB + "a")}) == 2


def test_chapters_known_only_from_links(tmp_path):
    names = ("The lake", "The boat", "The shore")
    body = read(epub(tmp_path / "a.epub", [
        "".join(f'<p><a href="p1.xhtml#c{n}">{name}</a></p>' for n, name in enumerate(names)),
        "".join(f'<p id="c{n}"><b>{name}</b></p><p>{WORDS}</p>' for n, name in enumerate(names))]))
    assert [t for t in texts(body, "title") if t in names] == list(names)


def test_drawings_in_a_newer_kindle_book_leave_their_description(tmp_path):
    data, _ = kf8_book(drawing=b'<svg xmlns="http://www.w3.org/2000/svg" width="9" height="9"><path d="M0 0h9"/></svg>')
    src = tmp_path / "b.azw3"
    src.write_bytes(data)
    found = [" ".join(t.strip("[]").replace("[", "").replace("]", "").split()) for t in texts(read(src), "p")]
    assert "Here a + b is a sum." in found


# Web pages

@pytest.mark.parametrize("encoding, text", [
    ("cp932", "これは湖の話です。水はとても静かで、舟はゆっくり進みます。" * 6),
    ("euc_jp", "これは湖の話です。水はとても静かで、舟はゆっくり進みます。" * 6),
    ("cp949", "이것은 호수의 이야기이다. 물은 조용하고 배는 천천히 간다. 아이는 집에 있다." * 6),
    ("gb18030", "这是一个湖的故事。水上的人不多，他说我们来了，大船在湖上走着。" * 6),
    ("cp950", "這是一個湖的故事。水上的人不多，他說我們來了，大船在湖上走著。" * 6)])
def test_texts_of_east_asia_without_a_named_encoding(encoding, text):
    assert html_to_fb2.eastern_encoding(text.encode(encoding)) == encoding


@pytest.mark.parametrize("encoding", ["cp1251", "koi8_r", "cp866", "cp1252"])
def test_other_texts_are_not_taken_for_asian(encoding):
    text = "Över sjön går båten åt öster. " if encoding == "cp1252" else "Озеро было широкое, и лодка медленно плыла. "
    assert html_to_fb2.eastern_encoding((text * 20).encode(encoding)) is None


def test_hungarian_text_without_a_named_encoding(tmp_path):
    text = "A tó széles volt, és a hajó lassan ment, de nem volt már senki ott, csak egy erdő, meg egy kis nő. "
    book = text_book(tmp_path, "\n\n".join([text * 3] * 4), "cp1250")
    assert "erdő" in "".join(book.itertext())
    assert next(book.iter(FB + "lang")).text == "hu"


def test_contents_name_headings_that_are_plain_paragraphs(tmp_path):
    parts = ("First act", "Second act", "Third act")
    body = page(tmp_path, "<h1>A play</h1><h2>Contents</h2><ul>"
                + "".join(f'<li><a href="#a{n}">{p}</a></li>' for n, p in enumerate(parts)) + "</ul>"
                + "".join(f'<p id="a{n}">{p.upper()}.</p><p>{WORDS}</p>' for n, p in enumerate(parts)))
    assert [t for t in texts(body, "title") if "ACT" in t] == ["FIRST ACT.", "SECOND ACT.", "THIRD ACT."]


def test_title_and_author_of_a_gutenberg_page(tmp_path):
    (tmp_path / "b.html").write_text("<html><head><title>The Project Gutenberg eBook of The Lake, by Anna de Lund"
                                     "</title></head><body><p>Text.</p></body></html>", encoding="utf-8")
    book = html_to_fb2.html_book(tmp_path / "b.html")[0]
    assert texts(book, "book-title")[0] == "The Lake"
    assert texts(book, "last-name")[0].endswith("Lund")


# Plain texts

def heads(book):
    return texts(book.find(FB + "body"), "title")


@pytest.mark.parametrize("names", [
    ("Canto Primeiro", "Canto Sétimo", "Canto Oitavo", "Canto Nono"),
    ("Capítulo primero. De la barca", "Capítulo II. Del lago", "Capítulo III. De la casa"),
    ("Ensimmäinen runo", "Toinen runo", "Kolmas runo"),
    ("Erster Aufzug", "Zweiter Aufzug", "Dritter Aufzug"),
    ("Действие первое", "Действие второе", "Действие третье")])
def test_chapter_words_of_other_languages(tmp_path, names):
    found = heads(text_book(tmp_path, "\n\n\n".join(f"{n}\n\n{WORDS}\n\n{WORDS}" for n in names)))
    assert [t for t in found if t in names] == list(names)


def test_a_paragraph_that_begins_with_a_chapter_word_stays_one(tmp_path):
    text = "Parte de la gente estaba\nen el lago y parte de la gente estaba en la casa.\n\n"
    assert not [t for t in heads(text_book(tmp_path, "Chapter 1\n\n" + text * 5)) if "gente" in t]


def test_headings_named_by_the_contents_of_a_text(tmp_path):
    names = ("The lake", "The boat", "The shore", "The house", "The night", "The way home")
    book = text_book(tmp_path, "CONTENTS\n" + "\n".join(names) + "\n\n\n\n"
                     + "".join(f"*** {n} +++\n\n\n{WORDS}\n\n{WORDS}\n\n\n" for n in names))
    assert [t for t in heads(book) if t in names] == list(names)


def test_numbered_parts_and_page_headers_of_a_report(tmp_path):
    parts = ["1. Introduction", "1.1. Scope", "1.2. Words", "2. Rules", "2.1. Boats", "2.2. Lakes"]
    pages = [f"Smith                 A Report on Boats                 May 1990\n\n\n{p}\n\n   The boat is slow on the "
             f"water of\n   the lake, and it is old.\n\n   The lake is wide here.\n\n\n\nSmith{'[Page %d]' % n:>50}\n"
             for n, p in enumerate(parts, 1)]
    book = text_book(tmp_path, "\f\n".join(pages))
    text = "".join(book.find(FB + "body").itertext())
    assert "[Page 2]" not in text and text.count("A Report on Boats") <= 1
    assert [t for t in heads(book) if t in parts] == parts


def test_details_at_the_top_of_a_text(tmp_path):
    book = text_book(tmp_path, "Title: The Lake\n\nAuthor: Anna Lund\n\nLanguage: Swedish\n\n\n"
                     "*** START OF THE PROJECT GUTENBERG EBOOK THE LAKE ***\n\n\nCHAPTER I\n\n" + WORDS)
    assert texts(book, "book-title")[0] == "The Lake"
    assert texts(book, "last-name")[0] == "Lund" and next(book.iter(FB + "lang")).text == "sv"


def all_text(root):
    return [" ".join("".join(p.itertext()).split()) for p in root.iter(FB + "p")]


def test_details_at_the_top_do_not_stay_in_the_text(tmp_path):
    book = text_book(tmp_path, "The Project Gutenberg eBook of The Lake\n\nTitle: The Lake\n        A Story of the North\n\n"
                     "Author: Anna Lund\n        Karl Berg\n\nTranslator: Eva Holm\n\nRelease date: May 1, 2005\n\nLanguage: Swedish\n\n\n"
                     "*** START OF THE PROJECT GUTENBERG EBOOK THE LAKE ***\n\n\n\n" + WORDS + "\n\n" + WORDS)
    assert texts(book, "book-title")[0] == "The Lake A Story of the North"
    assert texts(book, "last-name")[:2] == ["Lund", "Berg"]
    found = all_text(book)
    assert not [t for t in found if t.startswith(("Title:", "Author:", "Language:", "***", "A Story", "Karl"))]
    assert "Translator: Eva Holm" in found and "Release date: May 1, 2005" in found  # the details do not hold these


def test_only_what_the_details_hold_is_taken_out(tmp_path):
    book = text_book(tmp_path, "Title: The Lake\nAuthor: Anna Lund\n\n\n" + WORDS + "\n\n" + WORDS)
    assert texts(book, "last-name")[0] == "Lund" and not [t for t in all_text(book) if t.startswith(("Title:", "Author:"))]
    for head in ("Title: The Lake\nAuthor: Various\nLanguage: Swedish\n\n\n", "Title: The Lake\nDate: 1905\nAuthor: Anna Lund\n\n\n",
                 "Title: The Lake\nAuthor: Anna Lund\nLanguage: Elvish\n\n\n", "A letter came.\n\nTitle: The Lake\n\nAuthor: Anna Lund\n\n\n"):
        found = " ".join(all_text(text_book(tmp_path, head + WORDS + "\n\n" + WORDS)))
        assert all(line in found for line in head.split("\n") if line)


def test_title_and_author_above_a_title_page(tmp_path):
    book = text_book(tmp_path, "The Lake\nAnna Lund\n\n\nThe Lake\n\nBy Anna Lund.\n\n\n" + WORDS + "\n\n" + WORDS)
    assert texts(book, "book-title")[0] == "The Lake" and texts(book, "last-name")[0] == "Lund"


def test_a_list_of_acts_is_no_heading(tmp_path):
    book = text_book(tmp_path, "The Scenes of the Play\n\nAct I: The garden at the old house near the lake, Lund.\n"
                     "Act II: The boat.\nAct III: The shore.\n\n\nAct I\n\n" + WORDS + "\n\n\nAct II\n\n" + WORDS)
    assert [t for t in heads(book) if t.startswith("Act")] == ["Act I", "Act II"]


# ---------- web reports, texts set in, Japanese readings, several texts in an archive ----------
def typed_page(number, *parts):
    out = ["Hill                    Notes on Harbours                  May 1998", "", ""]
    for part in parts:
        out += [part, ""] if isinstance(part, str) else [*("   " + line for line in part), ""]
    return "\n".join([*out, f"Hill                                                     [Page {number}]"])


def test_a_report_typed_page_by_page_inside_pre(tmp_path):
    first = ("The boats of the small harbour stay on the shore until the", "wind is lower, and the keeper of the bridge writes down how",
             "high the water stands on every single day of the year.")
    broken = ("Every morning the keeper looks at the river, and when the", "water is too high he goes to the miller, who closes the")
    rest = ("gates of the brook until the evening comes and the rain is", "over in the whole of the valley.")
    pages = [typed_page(1, "1. Introduction", first, "2. The bridge", "2.1 The keeper", broken), typed_page(2, rest, "2.2 The mill", first),
             typed_page(3, "2.3 The market", first, "3. The end", first)]
    src = tmp_path / "report.html"
    src.write_text("<html><head><title>Notes</title></head><body><pre>" + "</pre>\n<hr>\n<pre>".join(pages) + "</pre></body></html>",
                   encoding="utf-8")
    root = m.fb2_source(src)[0]
    whole = ["".join(p.itertext()).strip() for p in root.iter("{*}p")]
    titles = ["".join(t.itertext()).strip() for t in root.iter("{*}title")]
    assert [t for t in ("1. Introduction", "2. The bridge", "2.1 The keeper", "2.2 The mill", "2.3 The market", "3. The end") if t not in titles] == []
    assert " ".join(broken + rest) in whole and whole.count(" ".join(first)) == 4
    assert not [p for p in whole if "Page" in p or "May 1998" in p]


def test_a_text_that_begins_some_spaces_from_the_edge(tmp_path):
    parts = [("The boats of the small harbour stay on the shore until the", "wind is lower, and the keeper of the bridge writes down how",
              f"high the water stood on day {n}.") for n in range(1, 9)]
    src = tmp_path / "t.txt"
    src.write_text("\n\n".join("\n".join("     " + line for line in part) for part in parts), encoding="utf-8")
    whole = ["".join(p.itertext()).strip() for p in m.fb2_source(src)[0].iter("{*}p")]
    assert [p for p in (" ".join(part) for part in parts) if p not in whole] == []


def test_readings_in_a_japanese_text(tmp_path):
    src = tmp_path / "t.txt"
    src.write_text("吾輩《わがはい》は猫である。名前はまだ無い。\n　どこで生れたか頓《とん》と見当《けんとう》がつかぬ。一番｜獰悪《どうあく》な種族であった。\n", encoding="utf-8")
    text = "".join(m.fb2_source(src)[0].itertext())
    assert "吾輩（わがはい）は猫である" in text and "頓（とん）と見当（けんとう）がつかぬ" in text
    assert "一番獰悪（どうあく）な" in text


def test_marks_around_titles_stay(tmp_path):
    src = tmp_path / "t.txt"
    line = "他读了《红楼梦》、《三国演义》和《西游记》。"
    src.write_text(line + "\n", encoding="utf-8")
    assert line in "".join(m.fb2_source(src)[0].itertext())


def test_an_archive_with_several_texts_says_what_to_do(tmp_path, monkeypatch):
    src = tmp_path / "texts.zip"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("a.txt", "One.")
        z.writestr("b.txt", "Two.")
    with pytest.raises(m.ConversionError, match="several texts or web pages and no book. Unpack the archive") as caught:
        m.load_book(src)
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "Распакуйте архив" in fb2_i18n.message(str(caught.value))
