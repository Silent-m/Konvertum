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
                             for n in (1, 2, 3)) + "</body></FictionBook>", encoding="utf-8")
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


def test_only_letters_decide_the_direction():
    assert fb2_bidi.counts("\u05e6\u05d4\u05f4\u05dc \u05f41984\u05f4 abc") == (3, 3)  # not the quotation marks
    assert not fb2_bidi.is_rtl("abcde \u05f4\u05e9\u05dc\u05d5\u05dd\u05f4", False)
    assert not fb2_bidi.is_rtl("abcd \u078b\u07a8\u0788\u07ac\u0780\u07a8", False)  # each letter has a vowel mark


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


MIXED = {"he": ("פגשתי את John Smith בשנת 1984 והוא אמר Hello world ואז הלך.", "English begins, ואז עברית רבה מאוד עד הסוף, end."),
         "ar": ("قابلت John Smith في لندن عام 1984 وقال Hello world ثم ذهب.", "The start, ثم كلمات عربية كثيرة حتى النهاية, end.")}


@pytest.mark.parametrize("code", ["he", "ar"])
def test_word_marks_each_part_of_a_mixed_text(tmp_path, code):
    src = tmp_path / "mixed.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><book-title>B</book-title>'
                   f"<lang>{code}</lang></title-info></description><body><section>" + "".join(f"<p>{p}</p>" for p in MIXED[code]) +
                   "</section></body></FictionBook>", encoding="utf-8")
    out = tmp_path / "mixed.docx"
    m.convert_file(src, out)
    with zipfile.ZipFile(out) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    lines = {"".join(p.itertext(w + "t")): p for p in root.iter(w + "p")}
    for text in MIXED[code]:
        parts = [("".join(r.itertext(w + "t")), r.find(f"{w}rPr/{w}rtl") is not None) for r in lines[text].iter(w + "r")]
        assert len(parts) > 2
        assert all(right == bool(fb2_bidi.RTL.search(part)) for part, right in parts if any(map(str.isalpha, part)))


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


def test_an_english_sentence_with_a_hebrew_word_in_a_hebrew_pdf_file(tmp_path):
    pytest.importorskip("pypdfium2")
    english = "In English, the word שלום means peace and appears 3 times."
    long = "A longer paragraph in English stands here " * 4 + "with the word שלום in the middle of a line, " + \
        "and it goes on after that for a while " * 3 + "until its end."
    src = book(tmp_path, "he")
    src.write_text(src.read_text(encoding="utf-8").replace(f"<p>{HEBREW[2]}</p>", f"<p>{english}</p><p>{LONG['he']}</p><p>{long}</p>"),
                   encoding="utf-8")
    out = tmp_path / "he.pdf"
    m.convert_file(src, out)
    found = paragraphs(m.fb2_source(out)[0])
    if not any(fb2_bidi.RTL.search(p) for p in found):
        pytest.skip("no font on this computer has these letters")
    assert english in found and long in found and LONG["he"] in found


def test_the_title_of_the_contents_has_all_its_letters_in_pdf_files(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    src = tmp_path / "ar.fb2"  # no letter of the text is the third one of the title
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><book-title>كتاب</book-title>'
                   "<lang>ar</lang></title-info></description><body>" + "<section><title><p>رجل</p></title><p>كتاب</p></section>" * 3 + "</body>"
                   "</FictionBook>", encoding="utf-8")
    out = tmp_path / "ar.pdf"
    m.convert_file(src, out)
    doc = pdfium.PdfDocument(out)
    try:
        page = doc[0].get_textpage()
        text = unicodedata.normalize("NFKC", "".join(page.get_text_range(n, 1) for n in range(page.count_chars())))
    finally:
        doc.close()
    if "ك" not in text:
        pytest.skip("no font on this computer has these letters")
    assert "ح" in text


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


SHORT = {"he": ["פגשתי את John Smith בשנת 1984 והוא אמר Hello world ואז הלך.", "הגרסה Windows יצאה בשנה שעברה.",
                "In English, the word שלום means peace and appears 3 times.", "a אב b גד c הו 1 זח 2 d"],
         "ar": ["قابلت John Smith في لندن عام 1984 وقال Hello world ثم ذهب.", "صدر Windows في العام الماضي.",
                "كَتَبَ الطَّالِبُ رسالةً إلى Microsoft Corporation في 3 أيام.", "The Arabic word سلام means peace and appears 3 times."]}


@pytest.mark.parametrize("code", ["he", "ar"])
def test_short_paragraphs_of_both_directions_stay_apart_in_pdf_files(tmp_path, code):
    """A paragraph of one line ends where the next word would have had room: at the left for a line from right to left,
    at the right for a line from left to right, whichever way the page as a whole runs."""
    pytest.importorskip("pypdfium2")
    src = tmp_path / f"{code}.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><book-title>B</book-title>'
                   f"<lang>{code}</lang></title-info></description><body><section>" + "".join(f"<p>{p}</p>" for p in SHORT[code]) +
                   "</section></body></FictionBook>", encoding="utf-8")
    out = tmp_path / f"{code}.pdf"
    m.convert_file(src, out)
    found = paragraphs(m.fb2_source(out)[0])
    if not any(fb2_bidi.RTL.search(p) for p in found):
        pytest.skip("no font on this computer has these letters")
    found = [unicodedata.normalize("NFC", p) for p in found]
    assert all(unicodedata.normalize("NFC", p) in found for p in SHORT[code]), found


WORDS = {"he": "מילים רבות בעברית נמצאות כאן ללא כל משמעות מיוחדת ספר עיר בית ילד אור ים שמש ירח דרך".split(),
         "ar": "كلمات كثيرة بالعربية موجودة هنا بلا معنى خاص كتاب مدينة بيت ولد نور بحر شمس قمر طريق".split()}


def filled_book(path, code, before, english):
    """A book with paragraphs of the language, English paragraphs after the first before of them, and one more."""
    import random
    chance = random.Random(before)
    paragraphs_ = [" ".join(chance.choice(WORDS[code]) for _ in range(40 + n % 7)) + "." for n in range(before + 1)]
    body = "".join(f"<p>{p}</p>" for p in paragraphs_[:before]) + "".join(f"<p>{p}</p>" for p in english) + \
        f"<p>{paragraphs_[-1]}</p>"
    path.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info>'
                    f"<book-title>B</book-title><lang>{code}</lang></title-info></description><body><section><title>"
                    f"<p>{WORDS[code][0]}</p></title>{body}</section></body></FictionBook>", encoding="utf-8")
    return paragraphs_


def page_ends_with_a_full_line(path, size):
    """True if the last line of a page but the last one reaches from edge to edge, as the lines above it do."""
    pdf = pytest.importorskip("pypdfium2").PdfDocument(path)
    for page in list(pdf)[:-1]:
        text = page.get_textpage()
        boxes = [text.get_charbox(n) for n in range(text.count_chars()) if text.get_text_range(n, 1).strip()]
        boxes = [box for box in boxes if box[1] > 45]  # without the number of the page
        low = min(box[1] for box in boxes)
        last = [box for box in boxes if box[1] < low + 0.8 * size]
        if min(box[0] for box in last) - min(box[0] for box in boxes) < 0.7 * size and \
                max(box[2] for box in boxes) - max(box[2] for box in last) < 0.7 * size:
            return True
    return False


@pytest.mark.parametrize("code", ["he", "ar"])
@pytest.mark.parametrize("before", [20, 21, 22, 23])
@pytest.mark.parametrize("font, size", [("", 11), ("FreeSerif", 10.5)])
def test_english_paragraphs_across_a_page_break_in_a_right_to_left_pdf_file(tmp_path, code, before, font, size):
    """Where the page ends inside an English paragraph, or after its first or last line, every paragraph is read in
    its own order, whichever way the page runs and whatever font draws the letters."""
    pytest.importorskip("pypdfium2")
    word = {"he": "שלום", "ar": "سلام"}[code]
    english = [f"In English, the word {word} means peace.",
               " ".join(["A longer paragraph in English stands here"] * 2 + [f"with the word {word} in the middle of a line,"] +
                        ["and it goes on after that for a while"] * 4) + " until its end."]
    src = tmp_path / f"{code}.fb2"
    own = filled_book(src, code, before, english)
    out = tmp_path / f"{code}.pdf"
    m.convert_file(src, out, options=m.Options(font=font, font_size=size))
    found = [unicodedata.normalize("NFC", p) for p in paragraphs(m.fb2_source(out)[0])]
    if not any(fb2_bidi.RTL.search(p) for p in found):
        pytest.skip("no font on this computer has these letters")
    missing = [p for p in [*own[:-1], *english, own[-1]] if unicodedata.normalize("NFC", p) not in found]
    if len(missing) == 2 and page_ends_with_a_full_line(out, size):  # nothing shows there that a paragraph ends
        assert unicodedata.normalize("NFC", " ".join(missing)) in found
    else:
        assert missing == []


@pytest.mark.parametrize("code", ["he", "ar"])
def test_a_paragraph_split_over_two_pages_keeps_its_spaces_in_pdf_files(tmp_path, code):
    """The part of a paragraph on the next page is laid out again; the space where a line was broken stays."""
    pdfium = pytest.importorskip("pypdfium2")
    text = " ".join(["and it goes on after that for a while"] * 30) + " until its end."
    words = set(text.split())
    for before in range(18, 30, 2):
        src = tmp_path / f"{code}{before}.fb2"
        filled_book(src, code, before, [text])
        out = tmp_path / f"{code}{before}.pdf"
        m.convert_file(src, out)
        document = pdfium.PdfDocument(str(out))
        try:
            found = " ".join(document[n].get_textpage().get_text_range() for n in range(len(document))).split()
        finally:
            document.close()
        assert [w for w in found if w.isascii() and w.isalpha() and w not in words and w != "B"] == []


def test_foreign_names_and_brackets_in_a_hebrew_pdf_file(tmp_path):
    pytest.importorskip("pypdfium2")
    words = ["הספר על מגפת COVID-19 ועל מטוס F-16 יצא לאור בשנת 2020 (ראו MP3) ובו עוד כמה פרקים.",
             "הוא כתב לנו מכתב ארוך על הים ועל הספינות (וגם על הנמל), ומאז לא שמענו ממנו."]
    src = tmp_path / "he.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><book-title>ספר</book-title>'
                   "<lang>he</lang></title-info></description><body><section>" + "".join(f"<p>{w}</p>" for w in words * 3) +
                   "</section></body></FictionBook>", encoding="utf-8")
    out = tmp_path / "he.pdf"
    m.convert_file(src, out)
    found = " ".join(paragraphs(m.fb2_source(out)[0]))
    if not fb2_bidi.RTL.search(found):
        pytest.skip("no font on this computer has these letters")
    assert all(w in found for w in words)


def test_letters_drawn_as_one_keep_their_order_on_a_right_to_left_page():
    import pdf_rtl
    signs = [pdf_rtl.Sign(n, c, x, x + 5, 700, 10) for n, (c, x) in enumerate(zip("Offi", (0, 5, 5, 5)))]
    for s in signs:  # the mirrored page
        s.x0, s.x1 = 100 - s.x1, 100 - s.x0
    (line,) = pdf_rtl.rows(signs, True)
    pdf_rtl.settle([line], True)
    assert "".join(s.char for s in line) == "Offi"
