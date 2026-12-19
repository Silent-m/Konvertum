"""Passages in another language than the book's are marked with their own language."""
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_lang  # noqa: E402
import fb2_to_docx as m  # noqa: E402

FRENCH = "Eh bien, mon prince. Gênes et Lucques ne sont plus que des apanages"


def fb2(body, lang="ru"):
    return (f'<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
            'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>T</book-title>'
            f'<lang>{lang}</lang></title-info></description><body><section>{body}</section></body></FictionBook>')


def convert(tmp_path, body, fmt, lang="ru"):
    src = tmp_path / "a.fb2"
    src.write_text(fb2(body, lang), encoding="utf-8")
    return m.convert_file(src, tmp_path / f"a.{fmt}")


@pytest.mark.parametrize("text, lang, expected", [
    (f"— {FRENCH}, — сказала Анна Павловна.", "ru", [(FRENCH, "fr")]),
    ("Он сказал: Hello world, how are you?", "ru", [("Hello world, how are you", "en")]),
    ("Mein Gott, was ist das, — подумал он.", "ru", [("Mein Gott, was ist das", "de")]),
    ("He said «Здравствуйте, князь» and left.", "en", [("Здравствуйте, князь", "ru")]),
    ("Він сказав «Добрий вечір, пане» і пішов.", "en", [("Він сказав «Добрий вечір, пане» і пішов", "uk")]),
    ("Князь Василий Buonaparte пришёл.", "ru", []),  # a name alone
    ("Это Microsoft Windows.", "ru", []),  # no common words: language unclear
    ("H2O, E = mc2", "ru", []),  # too short
    ("Le prince est arrivé.", "fr", []),  # the book's own language
    ("Le prince est arrivé.", "", []),  # a book without a language
])
def test_passages(text, lang, expected):
    assert [(text[a:b], code) for a, b, code in fb2_lang.passages(text, lang)] == expected


def test_word_marks_the_french_passage(tmp_path):
    out = convert(tmp_path, f"<p>— {FRENCH}, — сказала она.</p>", "docx")
    xml = zipfile.ZipFile(out).read("word/document.xml").decode("utf-8")
    assert f'<w:lang w:val="fr-FR"/></w:rPr><w:t>{FRENCH}</w:t>' in xml
    assert xml.count("<w:lang ") == 1  # the Russian text keeps the book's language


@pytest.mark.parametrize("fmt", ["odt", "rtf"])
def test_odt_and_rtf_mark_the_french_passage(tmp_path, fmt):
    out = convert(tmp_path, f"<p>— {FRENCH}, — сказала она.</p>", fmt)
    if fmt == "odt":
        assert 'fo:language="fr"' in zipfile.ZipFile(out).read("content.xml").decode("utf-8")
    else:
        assert r"\lang1036" in out.read_text(encoding="ascii", errors="replace")


@pytest.mark.parametrize("fmt", ["epub", "html"])
def test_epub_and_html_mark_the_french_passage(tmp_path, fmt):
    out = convert(tmp_path, f"<p>— {FRENCH}, — сказала она.</p>", fmt)
    if fmt == "epub":
        text = "".join(zipfile.ZipFile(out).read(n).decode("utf-8") for n in zipfile.ZipFile(out).namelist()
                       if n.endswith(".xhtml"))
    else:
        text = out.read_text(encoding="utf-8")
    assert f'<span lang="fr" xml:lang="fr">{FRENCH}</span>' in text


def test_the_books_own_language_marks_are_used(tmp_path):
    body = ('<p xml:lang="fr">Dieu, quelle virulente sortie!</p>'
            '<p>Он сказал: <emphasis xml:lang="en">Hello</emphasis>.</p>'
            '<cite xml:lang="de"><p>Ein Wort.</p></cite>')
    xml = zipfile.ZipFile(convert(tmp_path, body, "docx")).read("word/document.xml").decode("utf-8")
    for tag, text in (("fr-FR", "Dieu, quelle virulente sortie!"), ("en-US", "Hello"), ("de-DE", "Ein Wort.")):
        assert f'<w:lang w:val="{tag}"/></w:rPr><w:t>{text}</w:t>' in xml
    epub = convert(tmp_path, body, "epub")
    text = "".join(zipfile.ZipFile(epub).read(n).decode("utf-8") for n in zipfile.ZipFile(epub).namelist()
                   if n.endswith(".xhtml"))
    assert '<span lang="fr" xml:lang="fr">Dieu, quelle virulente sortie!</span>' in text
    assert '<span lang="en" xml:lang="en">Hello</span>' in text
    assert '<p lang="de" xml:lang="de">Ein Wort.</p>' in text


def test_a_book_in_one_language_is_unchanged(tmp_path):
    xml = zipfile.ZipFile(convert(tmp_path, "<p>Обычный русский текст, Microsoft и Windows.</p>", "docx")) \
        .read("word/document.xml").decode("utf-8")
    assert "<w:lang " not in xml
