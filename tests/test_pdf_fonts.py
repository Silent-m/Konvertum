"""PDF files: characters that the main font does not have are taken from other fonts."""
import sys
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_pdf  # noqa: E402
import fb2_to_docx as m  # noqa: E402

CHINESE = "春天来了，花儿开了。小猫在树下睡觉，小狗在院子里跑来跑去。"


def has_font(*chars):
    asian, others = fb2_pdf.extra_families(set(chars), "")
    return any(fb2_pdf.coverage(f, chars) == len(chars) for f in asian + others)


def writer(body, lang="en"):
    root = etree.fromstring(
        f'<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
        f'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>T</book-title>'
        f'<lang>{lang}</lang></title-info></description><body>{body}</body></FictionBook>')
    return fb2_pdf.PdfWriter(root, m.Options())


def made(tmp_path, body, lang="en"):
    w = writer(body, lang)
    warnings = w.write(tmp_path / "o.pdf")
    assert (tmp_path / "o.pdf").read_bytes().startswith(b"%PDF")
    return w, warnings


def test_ordinary_book_uses_no_other_font(tmp_path):
    w, warnings = made(tmp_path, "<section><p>Ordinary text, обычный текст.</p></section>")
    assert w.extra == {} and warnings == []
    assert w.with_fonts("<b>text</b>", "FbBody") == "<b>text</b>"


@pytest.mark.skipif(not has_font(*"春天"), reason="no font with Chinese characters")
def test_chinese_everywhere(tmp_path):
    body = (f"<title><p>书 book</p></title><section><title><p>第一章</p></title><p>{CHINESE * 5}</p>"
            f'<p>A <strong>天 word</strong> and <code>天</code><a l:href="#n" type="note">1</a></p>'
            f"<table><tr><th>天</th><td>{CHINESE}</td></tr></table></section></body>"
            f'<body name="notes"><section id="n"><title><p>1</p></title><p>{CHINESE}</p></section>')
    w, warnings = made(tmp_path, body)
    assert warnings == []
    assert set("春天来第章书") <= set(w.extra)
    assert w.note_pages  # the note is a footnote as in any other book


@pytest.mark.skipif(not has_font(*"春天"), reason="no font with Chinese characters")
def test_only_the_missing_characters_change_font(tmp_path):
    w, _ = made(tmp_path, "<section><p>天</p></section>")
    font = w.extra["天"]
    assert w.with_fonts("a &amp; 天 b", "FbBody") == f'a &amp; <font face="{font}">天</font> b'
    assert w.with_fonts("<b>天</b>", "FbBody") == f'<b><font face="{font}-B">天</font></b>'
    assert w.with_fonts("天", "FbHead-BI") == f'<font face="{font}-BI">天</font>'
    once = w.with_fonts('<font face="FbMono">x 天</font> 天', "FbBody")
    assert w.with_fonts(once, "FbBody") == once


@pytest.mark.skipif(not has_font(*"春天"), reason="no font with Chinese characters")
def test_lines_break_between_chinese_characters(tmp_path):
    w, _ = made(tmp_path, f"<section><p>{CHINESE}</p></section>")
    long = w.paragraph(CHINESE * 4, w.st["p"])
    long.wrap(w.text_w, 1e6)
    assert len(long.blPara.lines) > 1 and long.style.wordWrap == "CJK"
    # A few Chinese characters in an English paragraph leave its layout as it is.
    assert w.paragraph("The word 春天 means spring in the Chinese language.", w.st["p"]).style is w.st["p"]


@pytest.mark.skipif(not has_font("ℝ"), reason="no font with this sign")
def test_sign_does_not_change_the_main_font(tmp_path):
    plain, _ = made(tmp_path, "<section><p>Text</p></section>")
    signs, warnings = made(tmp_path, "<section><p>Text ℝ ∇</p></section>")
    assert signs.fonts == plain.fonts and warnings == []


def test_letter_goes_with_its_mark(tmp_path):
    w, _ = made(tmp_path, "<section><p>Text</p></section>")
    w.extra = {"\u20d7": "FbBody"}  # any registered font that has the letter
    known = {ord(c) for c in "ab "}
    assert w.token_with_fonts("ab\u20d7 a", known, "") == 'a<font face="FbBody">b\u20d7</font> a'


def test_character_of_no_font_is_reported(tmp_path, monkeypatch):
    monkeypatch.setattr(fb2_pdf, "extra_families", lambda chars, lang: ([], []))
    _, warnings = made(tmp_path, "<section><p>Text \U00013000</p></section>")
    assert len(warnings) == 1 and "empty boxes" in warnings[0]


@pytest.mark.parametrize("lang, chars, first", [
    ("en", "天", "Microsoft YaHei"), ("zh-tw", "天", "Microsoft JhengHei"), ("ja", "天", "Yu Gothic"),
    ("en", "天の", "Yu Gothic"), ("ko", "天", "Malgun Gothic")])
def test_font_follows_the_language(lang, chars, first):
    asian, others = fb2_pdf.extra_families(set(chars), lang)
    assert asian[0] == first and len(set(asian)) == len(asian) and "Cambria Math" in others
