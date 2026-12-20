"""Text files in many encodings: the letters come out exactly, letters that cannot be read are counted
in the report, and an encoding chosen in the settings is used. Run with: python -m pytest"""
import sys
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_encoding  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import html_to_fb2  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
RUSSIAN = ("Война и мир. Лев Николаевич Толстой написал эту книгу о войне, мире, любви и семье. "
           "Ещё раз: «Ну, князь, Генуя и Лукка стали не больше как поместьями фамилии Бонапарте».")
TEXTS = {
    "russian": RUSSIAN,
    "ukrainian": "Привіт, світе! Ґанок, їжак, єнот і жовта груша. Слава Україні, ще раз привіт.",
    "belarusian": "Прывітанне, свет! Ўсё будзе добра. Беларуская мова мае літару ў і апостраф.",
    "mixed": "Hello, мир! Version 2.0 вышла 19.12.2026 — «Konvertum» works; 3 + 4 = 7.",
    "english": "Hello, world! This is plain English text, with numbers 1, 2, 3 and (brackets).",
}


def paragraphs(path):
    root = etree.parse(str(path)).getroot()
    return [" ".join("".join(p.itertext()).split()) for p in root.iter(f"{FB}p")]


def fb2_of(tmp_path, name, raw, encoding=""):
    """(paragraphs, report) of the file name with the bytes raw, read as an FB2 book."""
    src = tmp_path / name
    src.write_bytes(raw)
    report = []
    options = m.Options(input_encoding=encoding)
    if src.suffix == ".fb2":  # an FB2 book is not converted to FB2 again: its text file is looked at
        out = m.convert_file(src, tmp_path / (src.stem + "-out.txt"), report=report, options=options)
        lines = [" ".join(line.split()) for line in out.read_text(encoding="utf-8").splitlines()]
        return [line for line in lines if line], report
    out = m.convert_file(src, tmp_path / (src.stem + "-out.fb2"), report=report, options=options)
    return paragraphs(out), report


@pytest.mark.parametrize("codec", ["utf-8", "utf-8-sig", "utf-16", "utf-16-le", "utf-16-be"])
@pytest.mark.parametrize("kind", sorted(TEXTS))
def test_unicode_text_files_with_and_without_a_byte_order_mark(tmp_path, codec, kind):
    text = TEXTS[kind]
    found, report = fb2_of(tmp_path, "t.txt", text.encode(codec))
    assert text in found
    assert not report


@pytest.mark.parametrize("codec", ["utf-16-le", "utf-16-be"])
def test_russian_utf16_without_mark_is_not_taken_for_utf8(codec):
    raw = "Привет".encode(codec)
    raw.decode("utf-8")  # these bytes are also valid UTF-8 ...
    assert html_to_fb2.guess_encoding(raw) == codec  # ... but they are Russian in UTF-16


@pytest.mark.parametrize("codec", ["cp1251", "koi8_r", "cp866"])
def test_russian_one_byte_encodings(tmp_path, codec):
    text = RUSSIAN.replace("«", '"').replace("»", '"')  # not in KOI8-R and DOS 866
    found, report = fb2_of(tmp_path, "t.txt", text.encode(codec))
    assert text in found and not report


def test_letters_that_cannot_be_read_are_counted(tmp_path):
    raw = "Начало текста, ".encode("utf-8") + b"\xff\xfe\xfd" + " и конец текста.".encode("utf-8") * 30
    found, report = fb2_of(tmp_path, "t.txt", raw, "utf-8")
    assert "\ufffd" in found[0]
    assert any("3 character(s) could not be read as UTF-8" in line for line in report)


def test_the_sign_written_on_purpose_is_not_counted(tmp_path):
    found, report = fb2_of(tmp_path, "t.txt", "Знак \ufffd в тексте.".encode("utf-8"))
    assert found == ["Знак \ufffd в тексте."] and not report


def test_a_doubtful_guess_is_reported():
    _, codec, notes = html_to_fb2.decode_text("Мир".encode("koi8_r"))
    assert notes and "Settings" in notes[0]
    assert not html_to_fb2.decode_text(RUSSIAN.encode("cp1251"))[2]  # a whole sentence leaves no doubt


def test_the_chosen_encoding_is_used(tmp_path):
    raw = "Да".encode("koi8_r")
    found, report = fb2_of(tmp_path, "auto.txt", raw)
    assert found == ["дБ"]  # two letters are too few to tell KOI8-R from Windows-1251 ...
    assert any("not certain" in line for line in report)  # ... and the report says so
    found, report = fb2_of(tmp_path, "chosen.txt", raw, "koi8-r")
    assert found == ["Да"] and not report


def test_a_byte_order_mark_wins_over_the_chosen_encoding(tmp_path):
    found, _ = fb2_of(tmp_path, "t.txt", "\ufeffПривет, мир.".encode("utf-8"), "windows-1251")
    assert found == ["Привет, мир."]


def test_chosen_encoding_for_markdown_and_web_pages(tmp_path):
    found, _ = fb2_of(tmp_path, "t.md", "# Глава\n\nМир.".encode("koi8_r"), "koi8-r")
    assert "Мир." in found
    page = '<html><head><meta charset="windows-1251"></head><body><p>Мир.</p></body></html>'.encode("koi8_r")
    found, _ = fb2_of(tmp_path, "t.html", page, "koi8-r")
    assert "Мир." in found


BOOK = ('<?xml version="1.0" encoding="windows-1251"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
        '<description><title-info><book-title>Книга</book-title><lang>ru</lang></title-info></description>'
        '<body><section><p>Мир.</p></section></body></FictionBook>')


def test_chosen_encoding_for_an_fb2_book_that_claims_another(tmp_path):
    raw = BOOK.encode("koi8_r")
    found, report = fb2_of(tmp_path, "b.fb2", raw)
    assert found[-1] != "Мир."  # read as the file claims
    found, report = fb2_of(tmp_path, "b.fb2", raw, "koi8-r")
    assert found[-1] == "Мир."
    assert any("as chosen in Settings" in line and "Windows-1251" in line for line in report)


def test_fb2_book_in_the_encoding_it_claims_has_no_note(tmp_path):
    found, report = fb2_of(tmp_path, "b.fb2", BOOK.encode("cp1251"), "windows-1251")
    assert found[-1] == "Мир." and not report


def test_rtf_letters_that_cannot_be_read_are_counted(tmp_path):
    raw = rb"{\rtf1\ansi\ansicpg1251\deff0{\fonttbl{\f0\fcharset204 Arial;}}\f0 \'cc\'e8\'f0 \'98.\par}"
    found, report = fb2_of(tmp_path, "t.rtf", raw)
    assert "Мир \ufffd." in found
    assert any("1 character(s) could not be read" in line for line in report)


def test_settings_accept_only_known_encodings():
    with pytest.raises(ValueError):
        m.Options(input_encoding="martian")
    for codec in fb2_encoding.INPUT_ENCODINGS:
        m.Options(input_encoding=codec)
        if codec:
            "Мир".encode("utf-8").decode(codec, errors="replace")  # a name Python knows


@pytest.mark.parametrize("raw", ["Сё".encode("cp1251"), "Я»".encode("cp1251"), "сноска".encode("cp866")])
def test_a_few_letters_that_only_happen_to_be_utf8_are_reported(raw):
    raw.decode("utf-8")  # these bytes are valid UTF-8 ...
    codec, sure = html_to_fb2.guess(raw)
    assert codec == "utf-8" and not sure  # ... but read as rare signs, so the guess is not certain


@pytest.mark.parametrize("text", ["Café", "Всё", "«Ça va ?» — oui", "Привет, мир", "日本語", "🙂"])
def test_usual_utf8_text_leaves_no_doubt(text):
    assert html_to_fb2.guess(text.encode("utf-8")) == ("utf-8", True)


def test_mixed_french_and_russian_text_is_read(tmp_path):
    text = "Князь Андрей сказал: «Je vous connais, mon cher, ça m'étonne» — и улыбнулся. Ёлка, щётка, cœur, Noël."
    for codec in ("utf-8", "utf-16-le"):
        found, report = fb2_of(tmp_path, f"m-{codec}.txt", text.encode(codec))
        assert found == [text] and not report


def test_letters_beyond_the_first_unicode_pages_are_kept(tmp_path):
    text = "Знаки 𝔄𝔅 и 😀 и 𠀋 в книге."
    found, report = fb2_of(tmp_path, "s.txt", text.encode("utf-8"))
    assert found == [text] and not report


@pytest.mark.parametrize("raw,lost", [(b"ok\xff\xfe\x80 x", 3), (b"a\xe2\x82 b", 1),
                                      (b"\xf0\x9f\x98 c \xef\xbf\xbd d", 1), (b"\xc3", 1), (b"\xef\xbf\xbd", 0)])
def test_damaged_utf8_letters_are_counted_exactly(raw, lost):
    assert fb2_encoding.decode(raw, "utf-8")[1] == lost
