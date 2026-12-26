"""Text written from right to left: Hebrew, Arabic, Persian and Urdu in every format, and PDF files read back."""
import re
import sys
import unicodedata
import zipfile
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_bidi  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from tests.test_pdf_reading import paragraphs  # noqa: E402

HEBREW = ("הספר הזה נכתב בשנת 1948 על ידי סופר ידוע (John Smith) בעיר תל אביב, והוא מכיל 12-15 פרקים.",
          "בְּרֵאשִׁית בָּרָא אֱלֹהִים אֵת הַשָּׁמַיִם וְאֵת הָאָרֶץ.", "This paragraph is entirely English, with (brackets) and so on.")
ARABIC = ("كتب هذا الكتاب في سنة 1948 كاتب معروف (John Smith) في مدينة القاهرة، وفيه 12 فصلا.", "لا إله في هذه القصة، بل رجل وبحر.",
          "This paragraph is entirely English, with (brackets) and so on.")
BOOKS = {"he": ("ספר עברי", "פרק ראשון", HEBREW), "ar": ("كتاب عربي", "الفصل الأول", ARABIC)}


LONG = {"he": " ".join(["מילים רבות בעברית נמצאות כאן ללא כל משמעות מיוחדת,"] * 6) + " סוף.",
        "ar": " ".join(["كلمات كثيرة تقف هنا بلا معنى خاص،"] * 9) + " النهاية."}


def book(tmp_path, code):
    title, chapter, text = BOOKS[code]
    src = tmp_path / f"{code}.fb2"
    src.write_text('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
                   f'<description><title-info><book-title>{title}</book-title><lang>{code}</lang></title-info></description><body>'
                   + "".join(f"<section><title><p>{chapter} {n}</p></title>" + "".join(f"<p>{p}</p>" for p in text for p in (p, LONG[code])) + "</section>"
                             for n in (1, 2)) + "</body></FictionBook>", encoding="utf-8")
    return src


def made(tmp_path, code, fmt):
    out = tmp_path / f"{code}.{fmt}"
    m.convert_file(book(tmp_path, code), out)
    return out


# ---------- the order of the letters ----------
def shown(text, rtl):
    levels = fb2_bidi.levels(text, rtl)
    return "".join(text[n] for n in fb2_bidi.visual_order(levels, int(rtl)))


@pytest.mark.parametrize("text, rtl, wanted", [
    ("abc def", False, "abc def"),
    ("אבג דהו", True, "והד גבא"),
    ("אבג 123 דהו", True, "והד 123 גבא"),  # figures run from left to right
    ("אבג abc def דהו", True, "והד abc def גבא"),
    ("abc אבג דהו def", False, "abc והד גבא def"),
    ("אבג.", True, ".גבא"),  # the full stop comes last, at the left
    ("سنة ١٩٤٨", True, "١٩٤٨ ةنس"),
])
def test_order_of_the_letters_on_the_page(text, rtl, wanted):
    assert shown(text, rtl) == wanted


def test_direction_of_a_paragraph_and_of_a_book():
    assert fb2_bidi.is_rtl(HEBREW[0], True) and fb2_bidi.is_rtl(ARABIC[0], True)
    assert not fb2_bidi.is_rtl(HEBREW[2], True)
    assert not fb2_bidi.is_rtl("Der Fall.", False)
    assert fb2_bidi.book_is_rtl(HEBREW) and not fb2_bidi.book_is_rtl(["A word: שלום.", "Many other words follow here."])


def test_arabic_letters_are_joined():
    forms, _ = fb2_bidi.joined("بيت")
    assert [ord(c) for c in forms] == [0xFE91, 0xFEF4, 0xFE96]  # first, middle and last form


# ---------- every format ----------
@pytest.mark.parametrize("code", ["he", "ar"])
def test_word_files_start_at_the_right(tmp_path, code):
    with zipfile.ZipFile(made(tmp_path, code, "docx")) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    sides = {"".join(p.itertext(w + "t")): p.find(f"{w}pPr/{w}bidi") is not None for p in root.iter(w + "p")}
    text = BOOKS[code][2]
    assert sides[text[0]] and sides[text[1]] and not sides[text[2]]


@pytest.mark.parametrize("code", ["he", "ar"])
def test_other_formats_name_the_direction(tmp_path, code):
    page = made(tmp_path, code, "html").read_text(encoding="utf-8")
    assert re.search(r'<html[^>]*\bdir="rtl"', page) and re.search(r'<p[^>]*\bdir="ltr"[^>]*>This paragraph', page)
    assert r"\rtlpar" in made(tmp_path, code, "rtf").read_text(encoding="latin-1")
    with zipfile.ZipFile(made(tmp_path, code, "odt")) as z:
        assert b'style:writing-mode="rl-tb"' in z.read("content.xml")
    with zipfile.ZipFile(made(tmp_path, code, "epub")) as z:
        opf = next(n for n in z.namelist() if n.endswith(".opf"))
        assert b'page-progression-direction="rtl"' in z.read(opf)


@pytest.mark.parametrize("fmt", ["docx", "rtf", "odt", "html", "epub", "azw3", "txt", "md"])
@pytest.mark.parametrize("code", ["he", "ar"])
def test_there_and_back(tmp_path, code, fmt):
    found = paragraphs(m.fb2_source(made(tmp_path, code, fmt))[0])
    assert [p for p in BOOKS[code][2] if p not in found] == []


@pytest.mark.parametrize("fmt", ["docx", "rtf", "odt", "html", "epub"])
def test_a_book_from_left_to_right_has_no_marks(tmp_path, fmt):
    src = tmp_path / "en.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><book-title>Book'
                   "</book-title><lang>en</lang></title-info></description><body><section><p>Some words.</p></section></body>"
                   "</FictionBook>", encoding="utf-8")
    out = tmp_path / f"en.{fmt}"
    m.convert_file(src, out)
    if zipfile.is_zipfile(out):
        with zipfile.ZipFile(out) as z:
            data = b"".join(z.read(n) for n in ("word/document.xml", "content.xml", "OEBPS/content.opf", "OEBPS/text1.xhtml") if n in z.namelist())
    else:
        data = out.read_bytes()
    assert not re.search(rb'w:bidi|w:rtl|\\rtlpar|\\rtlch|writing-mode="rl|dir="rtl"|direction="rtl"', data)


# ---------- PDF ----------
@pytest.mark.parametrize("code", ["he", "ar"])
def test_a_pdf_file_is_read_back(tmp_path, code):
    pytest.importorskip("pypdfium2")
    out = made(tmp_path, code, "pdf")
    root, _ = m.fb2_source(out)
    found = paragraphs(root)
    if not any(fb2_bidi.RTL.search(p) for p in found):
        pytest.skip("no font on this computer has these letters")
    text = BOOKS[code][2]
    found = [unicodedata.normalize("NFD", p) for p in found]  # the marks of one letter can come in another order
    assert [p for p in (*text, LONG[code]) if unicodedata.normalize("NFD", p) not in found] == []
    titles = ["".join(t.itertext()).strip() for t in root.iter("{*}title")]
    assert f"{BOOKS[code][1]} 1" in titles


def test_lines_of_a_hebrew_pdf_file_begin_at_the_right(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    out = made(tmp_path, "he", "pdf")
    doc = pdfium.PdfDocument(out)
    try:
        ends = []
        for n in range(len(doc)):
            page = doc[n]
            text = page.get_textpage()
            if "1948" not in text.get_text_bounded():
                continue
            boxes = [text.get_charbox(k) for k in range(text.count_chars()) if "\u05d0" <= text.get_text_range(k, 1) <= "\u05ea"]
            lines = {}
            for left, bottom, right, _ in boxes:
                lines.setdefault(round(bottom / 12), []).append((left, right))
            ends += [max(r for _, r in line) for line in lines.values() if len(line) > 25]
            width = page.get_width()
        if not ends:
            pytest.skip("no font on this computer has these letters")
        assert max(ends) - sorted(ends)[len(ends) // 2] < 40 and max(ends) > 0.75 * width
    finally:
        doc.close()


# ---------- the language ----------
@pytest.mark.parametrize("text, code", [
    (ARABIC[0], "ar"), ("این کتاب در سال ۱۳۲۷ نوشته شده است و درباره یک مرد و دریا است که می‌گوید چرا باید رفت.", "fa"),
    ("یہ کتاب ایک مشہور ادیب نے لکھی ہے اور اس میں بارہ باب ہیں جو بہت دلچسپ ہیں۔", "ur"), (HEBREW[0], "he")])
def test_language_of_a_plain_text(tmp_path, text, code):
    src = tmp_path / "t.txt"
    src.write_text("\n\n".join([text] * 5), encoding="utf-8")
    assert m.fb2_source(src)[0].find(".//{*}lang").text == code


@pytest.mark.parametrize("fmt, lang, title", [("html", "he", "תוכן"), ("html", "ar", "المحتويات")])
def test_contents_are_named_in_the_language_of_the_book(tmp_path, fmt, lang, title):
    assert title in made(tmp_path, lang, fmt).read_text(encoding="utf-8")


def test_two_names_for_one_font_file_in_one_pdf(tmp_path):
    """A book's main font and the font chosen for its Arabic text can be the same file; so can a regular style
    that stands in for a missing italic. Both names in one PDF must not stop the PDF from being made."""
    import fb2_pdf
    from reportlab.pdfgen import canvas
    index = fb2_pdf.font_index()
    family = next((f for f in index if (False, False) in index[f]), None)
    if family is None:
        pytest.skip("no font on this computer")
    path, face = index[family][(False, False)]
    fb2_pdf.register_file("FbTestOne", path, face)
    fb2_pdf.register_file("FbTestTwo", path, face)
    sheet = canvas.Canvas(str(tmp_path / "two.pdf"))
    for name in ("FbTestOne", "FbTestTwo"):
        sheet.setFont(name, 12)
        sheet.drawString(72, 72, "Text")
    sheet.save()
    assert (tmp_path / "two.pdf").stat().st_size > 0
