"""Tests for reading web pages, Markdown, plain text and RTF files (0.16.0). Run with: python -m pytest"""
import base64
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from test_fb2_to_docx import png  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
BOOK = f'''<?xml version="1.0" encoding="utf-8"?>
<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
<description><title-info><genre>prose</genre><author><first-name>Анна</first-name><last-name>Образцова</last-name>
</author><book-title>Сказка о сносках</book-title><coverpage><image l:href="#cover.png"/></coverpage><lang>ru</lang>
</title-info></description>
<body><section><title><p>Часть первая</p></title>
<section><title><p>Глава 1. Начало</p></title><p>Первый абзац<a l:href="#n1" type="note">[1]</a> с <strong>жирным</strong>
и <emphasis>курсивом</emphasis>.</p><p>Второй абзац<a l:href="#n2" type="note">[2]</a>.</p>
<image l:href="#pic.png"/><cite><p>Цитата.</p></cite></section>
<section><title><p>Глава 2. Таблица</p></title><table><tr><th colspan="2">Общая</th></tr><tr><td>1</td><td>2</td></tr>
</table><p>Конец главы.</p></section></section>
<section><title><p>Часть вторая</p></title><p>Последний абзац книги.</p></section></body>
<body name="notes"><section id="n1"><title><p>1</p></title><p>Первая сноска.</p></section>
<section id="n2"><title><p>2</p></title><p>Вторая сноска.</p></section></body>
<binary id="cover.png" content-type="image/png">{base64.b64encode(png(6, 8)).decode()}</binary>
<binary id="pic.png" content-type="image/png">{base64.b64encode(png(4, 3)).decode()}</binary>
</FictionBook>'''


def text(el):
    return " ".join(" ".join(el.itertext()).split())


def summary(root):
    """Title, authors, section titles, notes and picture count of an FB2 tree."""
    root = etree.fromstring(etree.tostring(root))
    info = root.find(f"{FB}description/{FB}title-info")
    bodies = root.findall(f"{FB}body")
    return {
        "title": info.findtext(f"{FB}book-title"),
        "authors": [text(a) for a in info.findall(f"{FB}author")],
        "titles": [text(t) for t in bodies[0].iter(f"{FB}title") if t.getparent().tag == f"{FB}section"],
        "notes": [text(s.find(f"{FB}p")) for s in bodies[1].findall(f"{FB}section")] if len(bodies) > 1 else [],
        "pictures": len(root.findall(f"{FB}binary")),
        "text": text(bodies[0]),
    }


def read(path):
    root, warnings = m.fb2_source(path)
    return summary(root), warnings


@pytest.fixture
def book(tmp_path):
    src = tmp_path / "Сказка.fb2"
    src.write_text(BOOK, encoding="utf-8")
    return src


TITLES = ["Часть первая", "Глава 1. Начало", "Глава 2. Таблица", "Часть вторая"]


# ---------- the program reads back what it writes ----------
@pytest.mark.parametrize("fmt, pictures", [("html", 2), ("md", 2), ("rtf", 2), ("txt", 0)])
def test_round_trip(tmp_path, book, fmt, pictures):
    out = m.convert_file(book, tmp_path / f"out.{fmt}", options=m.Options())
    got, warnings = read(out)
    assert got["title"] == "Сказка о сносках"
    assert got["authors"] == ["Анна Образцова"]
    assert got["titles"] == TITLES
    assert got["notes"] == ["Первая сноска.", "Вторая сноска."]
    assert got["pictures"] == pictures
    assert "Последний абзац книги." in got["text"]
    assert "Содержание" not in got["text"]  # the table of contents is left out
    assert not warnings


@pytest.mark.parametrize("fmt", ["html", "md", "txt", "rtf"])
def test_documents_become_every_other_format(tmp_path, book, fmt):
    doc = m.convert_file(book, tmp_path / f"doc.{fmt}", options=m.Options())
    assert m.formats_for(doc) == tuple(f for f in m.ALL_FORMATS if f != fmt)
    assert m.default_output(doc) == tmp_path / "doc.fb2"
    for target in ("fb2", "docx", "epub"):
        out = m.convert_file(doc, tmp_path / f"again-{fmt}.{target}", options=m.Options())
        assert out.stat().st_size > 0
    with pytest.raises(m.ConversionError, match="can be converted to FB2"):
        m.convert_file(doc, tmp_path / f"same.{fmt}")


def test_word_file_to_pdf_and_epub(tmp_path, book):
    docx = m.convert_file(book, tmp_path / "book.docx", options=m.Options())
    for fmt in ("pdf", "epub", "txt"):
        assert m.convert_file(docx, tmp_path / f"from-word.{fmt}", options=m.Options()).stat().st_size > 0
    got, _ = read(tmp_path / "from-word.txt")
    assert "Последний абзац книги." in got["text"]


# ---------- web pages ----------
def test_saved_web_page(tmp_path):
    files = tmp_path / "page_files"
    files.mkdir()
    (files / "photo.png").write_bytes(png(5, 5))
    (tmp_path.parent / "secret.png").write_bytes(png(2, 2))
    page = ('<!DOCTYPE html><html lang="en"><head><meta charset="windows-1251"><title>Site: The Story</title>'
            '<meta name="author" content="Jane Doe"><script>alert(1)</script><style>p{}</style></head><body>'
            '<nav><a href="/">Home</a> <a href="/news">News</a></nav><header>Big site menu</header>'
            '<article><h1>The Story</h1><h2>One</h2><p>Text with a picture <img src="page_files/photo.png">.</p>'
            '<p>A secret <img src="../secret.png"> and a web one <img src="https://example.org/x.png">.</p>'
            '<h2>Two</h2><p>\xc0 \xe1\xf3\xea\xe2\xe0 \xe8 \xf1\xeb\xee\xe2\xee.</p><form><input></form></article>'
            '<footer>Copyright</footer></body></html>')
    src = tmp_path / "page.html"
    src.write_bytes(page.encode("latin-1"))
    got, warnings = read(src)
    assert got["title"] == "The Story"
    assert got["authors"] == ["Jane Doe"]
    assert got["titles"] == ["One", "Two"]
    assert "А буква и слово." in got["text"]  # Windows-1251, as the page says
    for gone in ("Home", "Big site menu", "Copyright", "alert"):
        assert gone not in got["text"]
    assert got["pictures"] == 1
    assert any("on the internet" in w for w in warnings)
    assert any("not found next to the file" in w and "secret.png" in w for w in warnings)


def test_web_page_encoding_is_guessed(tmp_path):
    src = tmp_path / "old.htm"
    src.write_bytes("<html><body><h1>Глава первая</h1><p>Жили-были дед да баба.</p></body></html>"
                    .encode("cp1251"))
    got, _ = read(src)
    assert "Жили-были дед да баба." in got["text"]


def test_web_page_with_notes(tmp_path):
    src = tmp_path / "notes.html"
    src.write_text('<html><body><h1>A</h1><p>Text<a href="#fn1" class="footnote-ref">1</a>.</p>'
                   '<hr><ol class="footnotes"><li id="fn1"><p>The note. <a href="#r1">↩</a></p></li></ol>'
                   '</body></html>', encoding="utf-8")
    got, _ = read(src)
    assert got["notes"] == ["The note."]


# ---------- Markdown ----------
def test_markdown(tmp_path):
    (tmp_path / "img").mkdir()
    (tmp_path / "img" / "a.png").write_bytes(png(3, 3))
    src = tmp_path / "notes.md"
    src.write_text("---\ntitle: Заметки\nauthor:\n- Иван Петров\nlang: ru\n---\n\n"
                   "# Глава 1\n\nТекст со сноской[^1] и ~~зачёркнутым~~, H~2~O и x^2^.\n\n"
                   "Строка один\\\nстрока два\n\n![рисунок](img/a.png)\n\n"
                   "| А | Б |\n|---|---|\n| 1 | 2 |\n\n# Глава 2\n\nАбзац.\n\n> Цитата.\n\n"
                   "[^1]: Сноска.\n", encoding="utf-8")
    root, _ = m.fb2_source(src)
    got = summary(root)
    assert got["title"] == "Заметки"
    assert got["authors"] == ["Иван Петров"]
    assert got["titles"] == ["Глава 1", "Глава 2"]
    assert got["notes"] == ["Сноска."]
    assert got["pictures"] == 1
    xml = etree.tostring(root, encoding="unicode")
    for piece in ("<strikethrough>зачёркнутым</strikethrough>", "H<sub>2</sub>O", "x<sup>2</sup>",
                  "<p>Строка один</p><p>строка два</p>", "<table>", "<cite><p>Цитата.</p></cite>"):
        assert piece in xml


# ---------- plain text ----------
@pytest.mark.parametrize("codec", ["utf-8", "utf-8-sig", "cp1251", "koi8_r", "utf-16", "cp866"])
def test_text_encodings(tmp_path, codec):
    src = tmp_path / "book.txt"
    src.write_bytes("Глава 1\n\nЖили-были дед да баба, и была у них курочка Ряба.\n".encode(codec))
    got, _ = read(src)
    assert got["titles"] == ["Глава 1"]
    assert "Жили-были дед да баба, и была у них курочка Ряба." in got["text"]


def test_western_text(tmp_path):
    src = tmp_path / "book.txt"
    src.write_bytes("Chapter 1\n\nCafé crème à la façon de Noël.\n".encode("cp1252"))
    got, _ = read(src)
    assert "Café crème à la façon de Noël." in got["text"]


def test_text_with_indented_paragraphs(tmp_path):
    lines = ["Лев Толстой", "Детство", "", "", "Глава I", ""]
    for n in range(3):
        lines += ["     Первая строка абзаца номер %d, которая продолжается дальше и дальше и" % n,
                  "доходит до края строки, а потом переносится на следующую строку текста,",
                  "и кончается здесь."]
    lines += ["", "Глава II", "", "     Короткий абзац."]
    src = tmp_path / "detstvo.txt"
    src.write_bytes("\r\n".join(lines).encode("cp1251"))
    got, _ = read(src)
    assert got["title"] == "Детство"
    assert got["authors"] == ["Лев Толстой"]
    assert got["titles"] == ["Глава I", "Глава II"]
    root, _ = m.fb2_source(src)
    paragraphs = [text(p) for p in root.iter(f"{FB}p")]
    assert ("Первая строка абзаца номер 1, которая продолжается дальше и дальше и доходит до края строки, а потом "
            "переносится на следующую строку текста, и кончается здесь.") in paragraphs


def test_text_with_blank_lines_and_notes_at_the_end(tmp_path):
    body = ("This paragraph is broken at a fixed width, as many old text files are, so the\n"
            "lines inside it are nearly equally long, and the reader joins them again into\n"
            "one paragraph[1].\n\n")
    src = tmp_path / "story.txt"
    src.write_text("The Story\n\nChapter One\n\n" + body * 3 + "Chapter Two\n\n" + body +
                   "\n[1] The only note.\n", encoding="utf-8")
    got, _ = read(src)
    assert got["title"] == "The Story"
    assert got["titles"] == ["Chapter One", "Chapter Two"]
    assert got["notes"] == ["The only note."]
    assert "nearly equally long, and the reader joins them again into one paragraph" in got["text"]


def test_empty_text_file(tmp_path):
    src = tmp_path / "empty.txt"
    src.write_text("  \n\n", encoding="utf-8")
    with pytest.raises(m.ConversionError, match="no text"):
        m.convert_file(src, tmp_path / "empty.fb2")


def test_zipped_text_file(tmp_path):
    src = tmp_path / "book.zip"
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("book.txt", "Глава 1\n\nТекст из архива.\n".encode("cp1251"))
    assert m.is_document(src) and m.document_kind(src) == "txt"
    assert m.default_output(src) == tmp_path / "book.fb2"
    got, _ = read(src)
    assert "Текст из архива." in got["text"]
    # A zip archive with an FB2 book and a text file next to it is still that one book.
    other = tmp_path / "fb2.zip"
    with zipfile.ZipFile(other, "w") as zf:
        zf.writestr("book.fb2", BOOK)
        zf.writestr("readme.txt", "Downloaded from a library.")
    assert not m.is_other(other) and not m.holds_books(other)


# ---------- RTF ----------
RTF = (r"{\rtf1\ansi\ansicpg1251\deff0{\fonttbl{\f0\froman\fcharset204 Times New Roman;}}"
       r"{\stylesheet{\s0 Normal;}{\s1\outlinelevel0 heading 1;}{\s2 Title;}{\s3 toc 1;}}"
       r"{\info{\title \'d1\'ea\'e0\'e7\'ea\'e0}{\author \u1048?\u1074?\u1072?\u1085? \u1055?\u1077?\u1090?\u1088?\u1086?\u1074?}}"
       r"\pard\s2 \'d1\'ea\'e0\'e7\'ea\'e0\par"
       r"{\field{\*\fldinst TOC \\o}{\fldrslt \pard\s3 \'c3\'eb\'e0\'e2\'e0 1\par}}\pard\par"
       r"\pard\s1 {\b \'c3\'eb\'e0\'e2\'e0 1}\par"
       r"\pard \'d2\'e5\'ea\'f1\'f2 {\b \'e6\'e8\'f0\'ed\'fb\'e9} {\i \'ea\'f3\'f0\'f1\'e8\'e2}"
       r"{\super\chftn}{\footnote\pard{\super\chftn} \'d1\'ed\'ee\'f1\'ea\'e0.}, "
       r"{\field{\*\fldinst HYPERLINK \"https://example.org/\"}{\fldrslt \'f1\'f1\'fb\'eb\'ea\'e0}}.\par"
       r"\trowd\cellx2000\cellx4000\pard\intbl A\cell B\cell\row"
       r"\trowd\cellx4000\pard\intbl {\qc AB}\cell\row"
       r"\pard\li720 \'d6\'e8\'f2\'e0\'f2\'e0.\par"
       r"{\pict\pngblip " + png(2, 2).hex() + r"}\par"
       r"{\pict\wmetafile8 0102}\par}")


def test_rtf(tmp_path):
    src = tmp_path / "skazka.rtf"
    src.write_text(RTF, encoding="latin-1")
    root, warnings = m.fb2_source(src)
    got = summary(root)
    assert got["title"] == "Сказка"
    assert got["authors"] == ["Иван Петров"]
    assert got["titles"] == ["Глава 1"]  # the table of contents and the title line are left out
    assert got["notes"] == ["Сноска."]
    assert got["pictures"] == 1
    assert any("format that cannot be converted" in w for w in warnings)
    xml = etree.tostring(root, encoding="unicode")
    for piece in ("<strong>жирный</strong>", "<emphasis>курсив</emphasis>",
                  '<a l:href="https://example.org/">ссылка</a>', "<td>A</td><td>B</td>",
                  '<td colspan="2">AB</td>', "<cite><p>Цитата.</p></cite>"):
        assert piece in xml


def test_not_an_rtf_file(tmp_path):
    src = tmp_path / "fake.rtf"
    src.write_text("just text", encoding="utf-8")
    with pytest.raises(m.ConversionError, match="not an RTF file"):
        m.convert_file(src, tmp_path / "fake.fb2")


def test_rtf_nested_too_deeply(tmp_path):
    src = tmp_path / "deep.rtf"
    src.write_text(r"{\rtf1 " + "{" * 5000 + "x" + "}" * 5000 + "}", encoding="latin-1")
    with pytest.raises(m.ConversionError):
        m.convert_file(src, tmp_path / "deep.fb2")


# ---------- comic books ----------
def test_comic_book(tmp_path):
    src = tmp_path / "comic.cbz"
    with zipfile.ZipFile(src, "w") as zf:
        for n in (10, 2, 1):  # stored out of order: the pages are sorted by number
            zf.writestr(f"pages/p{n}.png", png(n, 3))
        zf.writestr("ComicInfo.xml", "<ComicInfo><Series>Приключения</Series><Number>3</Number>"
                                     "<Writer>Иван Петров</Writer><LanguageISO>ru</LanguageISO></ComicInfo>")
        zf.writestr("notes.txt", "not a page")
    assert m.formats_for(src) == m.ALL_FORMATS
    assert m.default_output(src) == tmp_path / "comic.fb2"
    root, _ = m.fb2_source(src)
    got = summary(root)
    assert got["title"] == "Приключения 3"
    assert got["authors"] == ["Иван Петров"]
    assert got["pictures"] == 3
    root = etree.fromstring(etree.tostring(root))
    widths = {b.get("id"): b.text for b in root.iter(f"{FB}binary")}
    cover = root.find(f".//{FB}coverpage/{FB}image").get("{http://www.w3.org/1999/xlink}href")[1:]
    assert base64.b64decode(widths[cover]) == png(1, 3)  # page 1 is the cover
    pages = [i.get("{http://www.w3.org/1999/xlink}href")[1:] for i in root.find(f"{FB}body").iter(f"{FB}image")]
    assert [base64.b64decode(widths[p]) for p in pages] == [png(2, 3), png(10, 3)]
    assert m.convert_file(src, tmp_path / "comic.pdf", options=m.Options()).stat().st_size > 0


def test_comic_without_pictures(tmp_path):
    src = tmp_path / "empty.cbz"
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("readme.txt", "x")
    with pytest.raises(m.ConversionError, match="no pictures"):
        m.convert_file(src, tmp_path / "empty.fb2")


# ---------- the window ----------
def test_window_texts_for_new_files_in_russian():
    pytest.importorskip("tkinter")
    import fb2_gui
    import fb2_i18n
    for line in fb2_gui.READY.values():
        assert line in fb2_i18n.RU
    for label in ("All books and documents", "Web pages", "Markdown files", "Text files", "RTF files", "Comic books",
                  "Word files", "Choose one or more books or documents"):
        assert label in fb2_i18n.RU


MIXED = ("Князь Андрей сказал: «Je vous connais, mon cher, ça m'étonne» — и улыбнулся. "
         "Ёлка, щётка, їжак, ґанок, cœur, Noël, Straße, 𝔄 и 😀.")


@pytest.mark.parametrize("fmt", ["docx", "odt", "epub", "html", "md", "rtf", "txt"])
def test_mixed_letters_survive_repeated_conversions(tmp_path, fmt):
    src = tmp_path / "mixed.fb2"
    src.write_text(BOOK.replace("Последний абзац книги.", MIXED), encoding="utf-8")
    for turn in range(3):  # there and back three times: nothing may change on the way
        out = m.convert_file(src, tmp_path / f"turn{turn}.{fmt}", options=m.Options())
        src = m.convert_file(out, tmp_path / f"turn{turn}.fb2", options=m.Options())
        assert MIXED in " ".join(m.load_book(src).itertext()), (turn, fmt)
