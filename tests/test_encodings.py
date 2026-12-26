"""Text files in many encodings: the letters come out exactly, letters that cannot be read are counted
in the report, and an encoding chosen in the settings is used. Run with: python -m pytest"""
import ast
import re
import sys
import unicodedata
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_encoding  # noqa: E402
import fb2_i18n  # noqa: E402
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


JAPANESE = "吾輩は猫である。名前はまだ無い。"
SAMPLES = {  # a sentence that each choice for one language or region must bring back
    "windows-1251": "Мир и война.", "koi8-r": "Мир и война.", "koi8-u": "Їжак і єнот.", "cp866": "Мир и война.",
    "iso-8859-5": "Мир и война.", "mac-cyrillic": "Мир и война.",
    "windows-1252": "Où êtes-vous, cœur ?", "cp850": "Où êtes-vous, garçon ?",
    "windows-1250": "Zażółć gęślą jaźń.", "iso-8859-2": "Příliš žluťoučký kůň.", "cp852": "Zażółć gęślą jaźń.",
    "windows-1257": "Įlinkdama fechtuotojo špaga; glāžšķūņu rūķīši.", "windows-1253": "Ξεσκεπάζω την ψυχοφθόρα βδελυγμία.",
    "windows-1255": "מלחמה ושלום.", "iso-8859-8": "מלחמה ושלום.", "windows-1256": "الحرب والسلم؛ جنگ و صلح.",
    "windows-1254": "Işığı ılık süt içen çocuğa şöyle dedi.", "windows-1258": "Tiếng Việt rất đẹp, một quyển sách ở đây.",
    "shift-jis": JAPANESE + "①～", "euc-jp": JAPANESE, "gb18030": "一个人在湖上，他说：我们来了。",
    "big5": "這裏是一個湖，恒久不變。", "euc-kr": "이것은 똠방각하의 책이다.",
}


def encoded(text, choice):
    if choice == "windows-1258":  # there the tone mark is a sign of its own, after its letter
        apart = "".join(ch if len(unicodedata.normalize("NFD", ch)) == 1 or ch in "âêôăơưđÂÊÔĂƠƯĐ" else
                        unicodedata.normalize("NFC", unicodedata.normalize("NFD", ch).translate(TONES))
                        + "".join(c for c in unicodedata.normalize("NFD", ch) if ord(c) in TONES) for ch in text)
        assert unicodedata.normalize("NFC", apart) == text and apart != text
        text = apart
    return text.encode(fb2_encoding.CODECS.get(choice, choice))


TONES = dict.fromkeys((0x300, 0x301, 0x303, 0x309, 0x323))


def test_every_choice_has_a_sample():
    assert set(SAMPLES) == {c for c in fb2_encoding.INPUT_ENCODINGS if c and not c.startswith("utf")}


@pytest.mark.parametrize("kind", ["txt", "md", "html", "fb2"])
@pytest.mark.parametrize("choice", sorted(SAMPLES))
def test_every_chosen_encoding_for_every_kind_of_text_file(tmp_path, choice, kind):
    text = SAMPLES[choice]
    file = {"txt": "{}", "md": "# 1\n\n{}\n", "fb2": BOOK.replace("Книга", "1").replace("Мир.", "{}"),
            "html": '<html><head><meta charset="utf-8"></head><body><p>{}</p></body></html>'}[kind].format(text)
    found, report = fb2_of(tmp_path, f"t.{kind}", encoded(file, choice), choice)
    assert text in found
    assert not any("could not be read" in line for line in report)


@pytest.mark.parametrize("declared,choice", [("Shift_JIS", "shift-jis"), ("euc-kr", "euc-kr"), ("Big5", "big5"),
                                             ("ISO-8859-2", "iso-8859-2"), ("cp1254", "windows-1254")])
def test_no_note_when_the_book_names_the_chosen_encoding_itself(tmp_path, declared, choice):
    book = BOOK.replace("windows-1251", declared).replace("Книга", "1").replace("Мир.", SAMPLES[choice])
    found, report = fb2_of(tmp_path, "b.fb2", encoded(book, choice), choice)
    assert found[-1] == SAMPLES[choice] and not report


def test_taiwanese_text_with_signs_that_windows_added_is_recognised():
    text = "這是一個湖的故事。水上的人不多，他說我們來了，這裏很好。" * 3
    assert html_to_fb2.decode_text(text.encode("cp950")) == (text, "cp950", [])


def test_window_and_command_line_offer_the_same_encodings():
    source = (Path(m.__file__).parent / "fb2_gui.py").read_text(encoding="utf-8")
    block = re.search(r"INPUT_ENCODING_CHOICES = (\{.*?\n\})", source, re.S).group(1)
    offered = ast.literal_eval(block)
    assert tuple(offered.values()) == fb2_encoding.INPUT_ENCODINGS
    same = {"UTF-8", "UTF-16 LE", "UTF-16 BE"}
    assert all(label in same or fb2_i18n.RU.get(label, label) != label for label in offered)
