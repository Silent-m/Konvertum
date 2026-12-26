"""Long chapters in several EPUB pages, the way back from notes without a title, authors and titles taken
from file names such as "Author - Title", and genres written as names and read from words."""
import re
import sys
import zipfile
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_epub  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from fb2_genres import genre_codes, genre_name  # noqa: E402

HEAD = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
        'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><genre>{genre}</genre><author>'
        '<first-name>Анна</first-name><last-name>Иванова</last-name></author><book-title>Книга</book-title>'
        '<lang>{lang}</lang></title-info></description>')


def fb2(tmp_path, body, genre="prose_classic", lang="ru", name="book.fb2"):
    path = tmp_path / name
    path.write_text(HEAD.format(genre=genre, lang=lang) + body + "</FictionBook>", encoding="utf-8")
    return path


def to_epub(tmp_path, src):
    out = tmp_path / (src.stem + ".epub")
    m.convert_file(src, out)
    return zipfile.ZipFile(out)


def pages(zf):
    return {n: zf.read(n).decode() for n in zf.namelist() if n.endswith(".xhtml")}


def links_resolve(zf):
    """Every link inside the book leads to a page that exists and an id in it."""
    found = pages(zf)
    ids = {n: set(re.findall(r' id="([^"]+)"', t)) for n, t in found.items()}
    for name, text in found.items():
        for href in re.findall(r'href="([^"]*)"', text):
            page, _, fragment = href.partition("#")
            if ":" in page or (page and not page.endswith(".xhtml")):
                continue  # a web address or the style sheet
            target = "OEBPS/" + page if page else name
            assert target in found, (name, href)
            if fragment:
                assert fragment in ids[target], (name, href)


# ---------- long chapters ----------
def long_book(tmp_path, paragraphs=4000, notes=True):
    text = "".join(f'<p>Абзац {i}: немного слов, чтобы страница стала тяжёлой, и ещё немного слов.'
                   + (f'<a l:href="#n{i}" type="note">[{i}]</a>' if notes else "") + "</p>" for i in range(paragraphs))
    note_body = "".join(f'<section id="n{i}"><title><p>{i}</p></title><p>Сноска {i}, тоже не самая короткая.</p>'
                        "</section>" for i in range(paragraphs)) if notes else ""
    body = (f'<body><section id="all"><title><p>Одна глава</p></title>{text}<p><a l:href="#all">В начало</a></p>'
            "</section></body>" + (f'<body name="notes">{note_body}</body>' if notes else ""))
    return fb2(tmp_path, body)


def test_long_chapter_is_put_into_pages_small_enough_for_old_readers(tmp_path):
    zf = to_epub(tmp_path, long_book(tmp_path))
    found = pages(zf)
    assert max(len(t.encode()) for t in found.values()) < 300_000
    assert sum(1 for n in found if "/text" in n) > 1 and sum(1 for n in found if "/notes" in n) > 1
    text = "".join(found[n] for n in sorted(found, key=lambda n: (len(n), n)) if "/text" in n)
    assert all(text.count(f"Абзац {i}:") == 1 for i in range(4000))
    assert text.count("<h1") == 1  # the title stays on the first page only
    links_resolve(zf)
    nav = found["OEBPS/nav.xhtml"]
    assert "Одна глава" in nav


def test_long_part_with_chapters_gets_a_page_for_each_chapter(tmp_path):
    chapter = "".join(f"<p>Строка {i} главы, достаточно длинная, чтобы глава весила побольше.</p>" for i in range(900))
    body = ('<body><section><title><p>Часть первая</p></title><p>Вступление к части.</p>'
            + "".join(f"<section><title><p>Глава {n}</p></title>{chapter}</section>" for n in range(1, 4))
            + "</section></body>")
    zf = to_epub(tmp_path, fb2(tmp_path, body))
    found = pages(zf)
    texts = [found[n] for n in sorted(n for n in found if "/text" in n)]
    assert len(texts) == 4 and "Часть первая" in texts[0] and "Вступление" in texts[0]
    assert all(f"Глава {n}" in texts[n] for n in range(1, 4))
    assert "<h2" in texts[1]  # the chapters stay one level below the part
    nav = found["OEBPS/nav.xhtml"]
    assert all(f"Глава {n}" in nav for n in range(1, 4))
    links_resolve(zf)


def test_book_without_chapters_is_cut_between_paragraphs(tmp_path):
    body = "<body>" + "".join(f"<p>Абзац {i} без всяких глав, но с текстом подлиннее.</p>" for i in range(8000)) + "</body>"
    zf = to_epub(tmp_path, fb2(tmp_path, body))
    found = pages(zf)
    assert sum(1 for n in found if "/text" in n) > 1
    assert max(len(t.encode()) for t in found.values()) < 300_000
    assert sum(t.count("Абзац ") for t in found.values()) == 8000


def test_ordinary_book_keeps_one_page_per_chapter(tmp_path):
    body = "<body>" + "".join(f"<section><title><p>Глава {n}</p></title><p>Текст.</p></section>" for n in range(3)) + "</body>"
    zf = to_epub(tmp_path, fb2(tmp_path, body))
    assert sorted(n for n in zf.namelist() if "/text" in n) == ["OEBPS/text0.xhtml", "OEBPS/text1.xhtml", "OEBPS/text2.xhtml"]


def test_runs_never_cut_an_element_and_keep_empty_input_whole():
    assert fb2_epub.runs([]) == [[]]
    el = m.ET.fromstring("<p>" + "x" * 300_000 + "</p>")
    assert fb2_epub.runs([el, el], limit=1000) == [[el], [el]]


# ---------- notes without a title ----------
def test_note_without_title_gets_the_mark_of_its_reference_as_the_way_back(tmp_path):
    body = ('<body><section><p>Текст<a l:href="#n1">[1]</a> и ещё<a l:href="#n2" type="note">*</a>.</p></section></body>'
            '<body name="notes"><section id="n1"><p>Без заголовка.</p></section>'
            '<section id="n2"><p>Со звёздочкой.</p></section></body>')
    zf = to_epub(tmp_path, fb2(tmp_path, body))
    notes = zf.read("OEBPS/notes1.xhtml").decode()
    assert re.search(r'<aside [^>]*><p><strong><a href="text0\.xhtml#[^"]+">1</a></strong></p><p>Без заголовка', notes)
    assert re.search(r'<a href="text0\.xhtml#[^"]+">↩</a></strong></p><p>Со звёздочкой', notes)
    links_resolve(zf)


# ---------- authors and title from the file name ----------
def test_names_in_file_names():
    assert m.authors_in("Лев Толстой") == ["Лев Толстой"]
    assert m.authors_in("Толстой Лев") == ["Лев Толстой"]
    assert m.authors_in("Толстой Лев Николаевич") == ["Лев Николаевич Толстой"]
    assert m.authors_in("Ахматова Анна") == ["Анна Ахматова"]
    assert m.authors_in("Doyle, Arthur Conan") == ["Arthur Conan Doyle"]
    assert m.authors_in("Ильф И., Петров Е.") == ["И. Ильф", "Е. Петров"]
    assert m.authors_in("Стругацкий Аркадий; Стругацкий Борис") == ["Аркадий Стругацкий", "Борис Стругацкий"]
    for not_names in ("Глава 1", "Отчёт", "Пушкин", "annual report", "Том 2", "Война и мир"):
        assert m.authors_in(not_names) == [], not_names


def word_file(path, title=None):
    doc = Document()
    doc.add_paragraph("Жили-были дед да баба.")
    if title:
        doc.core_properties.title = title
    doc.save(path)
    return path


def title_info(path):
    text = path.read_text(encoding="utf-8")
    return text[text.index("<title-info>"):text.index("</title-info>")]


def test_author_and_title_come_from_the_file_name(tmp_path):
    src = word_file(tmp_path / "Толстой Лев - Анна Каренина.docx")
    out = tmp_path / "out.fb2"
    m.convert_file(src, out)
    info = title_info(out)
    assert "<first-name>Лев</first-name>" in info and "<last-name>Толстой</last-name>" in info
    assert "<book-title>Анна Каренина</book-title>" in info and "Unknown" not in info
    txt = tmp_path / "Arthur Conan Doyle - The Lost World.txt"
    txt.write_text("It was a dark night.\n\nThe end.\n", encoding="utf-8")
    m.convert_file(txt, out)
    info = title_info(out)
    assert "<last-name>Doyle</last-name>" in info and "The Lost World" in info


def test_file_name_is_left_alone_when_it_holds_no_names_or_the_file_has_a_title(tmp_path):
    out = tmp_path / "out.fb2"
    m.convert_file(word_file(tmp_path / "Глава 1 - Введение.docx"), out)
    assert "<book-title>Глава 1 - Введение</book-title>" in title_info(out)
    m.convert_file(word_file(tmp_path / "Лев Толстой - Анна Каренина.docx", title="Своё название"), out)
    info = title_info(out)
    assert "Своё название" in info and "Толстой" not in info


# ---------- genres ----------
def test_genre_codes_from_subject_words():
    assert genre_codes(["Science fiction", "Mars (Planet) -- Fiction"]) == ["sf"]
    assert genre_codes(["Russia -- History -- 1801-1917 -- Fiction"]) == ["prose_classic"]  # a novel, not history
    assert genre_codes(["Historical fiction", "War stories"]) == ["prose_history", "prose_military"]
    assert genre_codes(["Детектив"]) == ["detective"]
    assert genre_codes(["Фэнтези", "sf_fantasy"]) == ["sf_fantasy"]
    assert genre_codes(["Fairy tales"]) == ["child_tale"]
    assert genre_codes(["prose"]) == ["prose_classic"]  # a library's own code becomes one of the FB2 list
    assert genre_codes(["Paris (France) -- Description and travel"]) == []


def test_genre_names_in_the_books_language():
    assert genre_name("sf_fantasy", "ru") == "Фэнтези"
    assert genre_name("sf_fantasy", "en") == "Fantasy"
    assert genre_name("det_classic", "fr") == "Classic mystery"
    assert genre_name("some_code", "ru") == "some_code"


def test_fb2_genre_becomes_a_readable_subject_and_comes_back_as_its_code(tmp_path):
    src = fb2(tmp_path, "<body><section><p>Текст.</p></section></body>", genre="sf_fantasy")
    out = tmp_path / "book.epub"
    m.convert_file(src, out)
    assert "<dc:subject>Фэнтези</dc:subject>" in zipfile.ZipFile(out).read("OEBPS/content.opf").decode()
    back = tmp_path / "back.fb2"
    m.convert_file(out, back)
    assert "<genre>sf_fantasy</genre>" in back.read_text(encoding="utf-8")


# ---------- table of contents and labels ----------
def test_contents_whose_first_entries_stand_lower_still_make_one_list(tmp_path):
    body = ('<body><title><p>Книга</p></title><section><section><title><p>Глава 1</p></title><p>а</p></section>'
            '<section><title><p>Глава 2</p></title><p>б</p></section></section></body>'
            '<body name="notes"><section id="n1"><p>Сноска.</p></section></body>')
    zf = to_epub(tmp_path, fb2(tmp_path, body))
    nav = zf.read("OEBPS/nav.xhtml").decode()
    assert nav.count("<ol>") == 1 and "Глава 2" in nav and "Примечания" in nav
    assert fb2_epub.depths([2, 2, 1]) == [1, 1, 1] and fb2_epub.depths([1, 3, 3, 2, 1]) == [1, 2, 2, 2, 1]


def test_contents_and_notes_headings_in_the_books_language(tmp_path):
    body = ('<body><section><title><p>Chapitre 1</p></title><p>Texte<a l:href="#n1" type="note">[1]</a>.</p></section>'
            '<section><title><p>Chapitre 2</p></title><p>Suite.</p></section></body>'
            '<body name="notes"><section id="n1"><title><p>1</p></title><p>Note.</p></section></body>')
    zf = to_epub(tmp_path, fb2(tmp_path, body, lang="fr"))
    assert "Table des matières" in zf.read("OEBPS/nav.xhtml").decode()
    assert "<h1>Notes</h1>" in zf.read("OEBPS/notes1.xhtml").decode()
    src = fb2(tmp_path, body, lang="de", name="de.fb2")
    out = tmp_path / "de.epub"
    m.convert_file(src, out)
    assert "Anmerkungen" in zipfile.ZipFile(out).read("OEBPS/notes1.xhtml").decode()


def test_heading_of_a_long_part_is_not_left_alone_on_a_page(tmp_path):
    chapter = "".join(f"<p>Строка {i} главы, достаточно длинная, чтобы глава весила побольше.</p>" for i in range(900))
    body = ('<body><section><title><p>Часть первая</p></title>'
            + "".join(f"<section><title><p>Глава {n}</p></title>{chapter}</section>" for n in range(1, 4))
            + "</section></body>")
    zf = to_epub(tmp_path, fb2(tmp_path, body))
    found = pages(zf)
    texts = [found[n] for n in sorted(n for n in found if "/text" in n)]
    assert len(texts) == 3 and "Часть первая" in texts[0] and "Глава 1" in texts[0]
    back = m.convert_file(tmp_path / "book.epub", tmp_path / "back.fb2", options=m.Options())
    assert "Часть первая" in back.read_text(encoding="utf-8")
    links_resolve(zf)
