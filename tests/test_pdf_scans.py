"""Scanned pages with recognised text, slides, and the small things of printed articles in PDF files."""
import io
import random
import re

import pytest

pytest.importorskip("pypdfium2")
canvas = pytest.importorskip("reportlab.pdfgen.canvas")
from PIL import Image, ImageDraw  # noqa: E402
from reportlab.lib.utils import ImageReader  # noqa: E402

import pdf_scans  # noqa: E402
from pdf_to_fb2 import PdfReader, Word  # noqa: E402

WIDTH, HEIGHT = 420, 595
WORDS = "the house stood near a river and every morning light came through small windows while people walked along".split()


def sentence(seed, count=9):
    chosen = random.Random(seed)
    return " ".join(chosen.choice(WORDS) for _ in range(count)).capitalize() + "."


def book(path, pages, size=(WIDTH, HEIGHT)):
    """pages: functions that draw a page on the canvas."""
    c = canvas.Canvas(str(path), pagesize=size)
    for draw in pages:
        draw(c)
        c.showPage()
    c.save()
    reader = PdfReader(path.name, path.read_bytes())
    body = reader.read()[0]
    return reader, body, [" ".join("".join(el.itertext()).split()) for el in body if el.tag in ("p", "h1", "h2", "h3", "h4", "li")]


def put(c, x, y, text, size=10, font="Times-Roman"):
    c.setFont(font, size)
    c.drawString(x, y, text)


def lines(c, seed, top=500, last=100, x=60, step=14, size=10):
    for n, y in enumerate(range(top, last, -step)):
        put(c, x, y, sentence(seed * 50 + n), size)


# ---------- articles ----------
def test_a_large_first_letter_beside_two_lines(tmp_path):
    def page(c):
        put(c, 60, 487, "R", 30)
        put(c, 82, 500, "ADAR measures the distance of a target from the")
        put(c, 82, 488, "antenna and its speed along the line of sight to it,")
        lines(c, 1, 476, 100, step=12)
    _, _, text = book(tmp_path / "a.pdf", [page])
    assert text[0].startswith("RADAR measures the distance of a target from the antenna")


def small_capitals(c, y, text):
    """Each word with a large first letter, in the middle of the page."""
    width = sum(c.stringWidth(w[0], "Times-Roman", 10) + c.stringWidth(w[1:], "Times-Roman", 8) + 3 for w in text.split())
    x = (WIDTH - width) / 2
    for w in text.split():
        put(c, x, y, w[0], 10)
        x += c.stringWidth(w[0], "Times-Roman", 10) + 0.3
        put(c, x, y, w[1:], 8) if w[1:] else None
        x += c.stringWidth(w[1:], "Times-Roman", 8) + 2.7


def test_headings_in_small_capitals_and_italics(tmp_path):
    def page(c):
        for y in range(540, 420, -12):
            put(c, 60, y, "the house stood near a river and every morning light came through small windows")
        small_capitals(c, 395, "II. MEASUREMENT OF THE DISTANCE AND OF THE")
        small_capitals(c, 383, "SPEED OF TARGETS")
        put(c, 60, 360, "A. Signals and Noise of the Receivers on the Northern Bank", 10, "Times-Italic")
        for y in range(345, 100, -12):
            put(c, 60, y, "the house stood near a river and every morning light came through small windows")
    _, body, _ = book(tmp_path / "a.pdf", [page] * 2)
    heads = [(el.tag, " ".join("".join(el.itertext()).split())) for el in body if re.fullmatch("h[1-6]", el.tag)]
    assert heads[0][1] == "II. MEASUREMENT OF THE DISTANCE AND OF THE SPEED OF TARGETS"
    assert heads[1][1] == "A. Signals and Noise of the Receivers on the Northern Bank" and heads[1][0] > heads[0][0]


def test_an_accent_printed_apart_over_a_capital(tmp_path):
    def page(c):
        lines(c, 1, 540, 400)
        put(c, 60, 390, "A la fin du jour, les maisons du village sont calmes.", 12)
        put(c, 62.3, 393, "`", 12)
        lines(c, 2, 370, 100)
    _, _, text = book(tmp_path / "a.pdf", [page])
    assert any("\xc0 la fin du jour" in t for t in text) and not any("`" in t for t in text)


def word(text, x0, x1, y, size=10):
    return Word(text, x0, x1, y, size, False, False, False, False)


def test_raised_marks_hardly_smaller_than_the_text():
    made = PdfReader.lines([word("Flux", 50, 70, 100), word("density", 73, 103, 100), word("c", 103.2, 107, 103, 9), word("Date", 200, 220, 100),
                            word("12", 220.1, 230, 103, 10)], 0)
    assert len(made) == 1 and [w.raised for w in made[0].words] == ["", "", "sup", "", "sup"]
    # a line of its own a little higher, in the next column, stays one
    assert len(PdfReader.lines([word("Flux", 50, 70, 100), word("c", 90, 94, 103, 9)], 0)) == 2


def test_raised_quotation_marks_of_old_french_files():
    made = PdfReader.lines([word("dit", 50, 62, 100, 12), word("≪", 65, 71, 103, 6), word("arc", 74, 90, 100, 12), word("≫", 93, 99, 103, 6)], 0)
    assert made[0].text == "dit « arc »"
    assert PdfReader.lines([word("a", 50, 56, 100, 12), word("≪", 60, 68, 100, 12), word("b", 72, 78, 100, 12)], 0)[0].text == "a ≪ b"


def test_a_fraction_in_a_line_keeps_its_size(tmp_path, monkeypatch):
    read = PdfReader.read_words

    def read_words(self, *args):
        words = read(self, *args)
        for w in words:
            w.math = w.size == 7  # as if they were in a font of formulas
        return words
    monkeypatch.setattr(PdfReader, "read_words", read_words)

    def page(c):
        lines(c, 1, 540, 400)
        put(c, 60, 380, "The value of the ratio")
        put(c, 158, 385, "1250", 7)
        c.line(157, 382.5, 173, 382.5)
        put(c, 158, 375, "3475", 7)
        put(c, 177, 380, "is the same in all the cases that we have seen.")
        lines(c, 2, 355, 100)
    reader, body, _ = book(tmp_path / "a.pdf", [page])
    images = list(body.iter("img"))
    assert len(images) == 1
    style = dict(part.split(":") for part in images[0].get("style").replace(" ", "").split(";"))
    assert 12 < float(style["width"][:-2]) < 32 and 8 < float(style["height"][:-2]) < 26 and -10 < float(style["vertical-align"][:-2]) < -2


# ---------- footnotes ----------
def test_notes_of_the_usual_size_with_a_number_apart(tmp_path):
    def page(c):
        lines(c, 1, 540, 300)
        put(c, 60, 290, "The bridge was built in the same year")
        put(c, 60 + c.stringWidth("The bridge was built in the same year", "Times-Roman", 10), 294, "7", 6.5)
        c.line(60, 200, 180, 200)
        put(c, 60, 187.5, "7", 6.5)
        put(c, 68, 185, "This is told in the letters of the builder.")
    reader, _, text = book(tmp_path / "a.pdf", [page])
    assert len(reader.notes) == 1 and "7" not in text


def test_notes_that_fill_most_of_the_page(tmp_path):
    def page(c):
        lines(c, 1, 540, 480)
        put(c, 60, 470, "The bridge was built in the same year")
        x = 60 + c.stringWidth("The bridge was built in the same year", "Times-Roman", 10)
        put(c, x, 474, "8", 6.5)
        c.line(60, 450, 200, 450)
        put(c, 60, 437.5, "8", 6.5)
        put(c, 64, 435, "This is told in the letters of the builder.")
        lines(c, 2, 421, 100)
    reader, _, _ = book(tmp_path / "a.pdf", [page, lambda c: lines(c, 3)])
    assert len(reader.notes) == 1


# ---------- slides ----------
def colour(c, rgb, x, y, w, h, size=(1, 1)):
    c.drawImage(ImageReader(Image.new("RGB", size, rgb)), x, y, w, h)


SLIDE = (420, 300)


def test_a_slide_on_a_coloured_ground_stays_text(tmp_path):
    ground = Image.new("RGB", (400, 300), "white")
    ImageDraw.Draw(ground).rectangle((0, 0, 20, 300), fill="orange")

    def slide(draw):
        def page(c):
            draw(c)
            put(c, 120, 200, "A model of waves", 20)
            put(c, 120, 150, "Institute of Physics", 12)
        return page
    for draw in (lambda c: colour(c, "ivory", 0, 0, *SLIDE), lambda c: c.drawImage(ImageReader(ground), 0, 0, *SLIDE)):
        _, body, text = book(tmp_path / "a.pdf", [slide(draw)], SLIDE)
        assert "A model of waves" in text and "Institute of Physics" in text and not list(body.iter("img"))


def test_a_photograph_behind_a_title_is_kept(tmp_path):
    noise = Image.effect_noise((200, 150), 90).convert("RGB")

    def page(c):
        c.drawImage(ImageReader(noise), 0, 0, *SLIDE)
        put(c, 120, 200, "A model of waves", 20)
    _, body, _ = book(tmp_path / "a.pdf", [page], SLIDE)
    assert len(list(body.iter("img"))) == 1


ENTRIES = ["weak waves", "random phases", "a large basin", "no wind"]


@pytest.mark.parametrize("kind", ["drawn", "picture"])
def test_signs_drawn_before_the_entries_of_a_list(tmp_path, kind):
    def page(c):
        for n, text in enumerate(ENTRIES):
            y = 220 - 18 * n
            if kind == "picture":
                colour(c, "orange", 60, y, 5, 5)
            else:
                c.setFillColorRGB(1, .6, 0)
                c.rect(60, y, 5, 5, stroke=0, fill=1)
                c.setFillColorRGB(0, 0, 0)
            put(c, 74, y, text, 12)
    _, _, text = book(tmp_path / "a.pdf", [page], SLIDE)
    assert text == ["▪ " + entry for entry in ENTRIES]


def test_the_key_of_a_chart_is_no_list():
    words = [word(t, 74, 120, 200 - 18 * n, 12) for n, t in enumerate(ENTRIES)]
    from pdf_shapes import list_signs
    dots = [((60, 200 - 18 * n, 65, 205 - 18 * n), ((n, 0, 0, 255), 5), True) for n in range(4)]
    assert not list_signs(dots, words, set())
    assert len(list_signs([(box, ((9, 0, 0, 255), 5), square) for box, _, square in dots], words, set())) == 4


# ---------- scans ----------
def scan(c, rows, photo=None, under=False):
    """A sheet as a picture, with the recognised words over it unseen, or under it. rows: [(x, y, size, text, font)]."""
    sheet = Image.new("L", (WIDTH * 2, HEIGHT * 2), 250)
    pen = ImageDraw.Draw(sheet)
    for x, y, size, text, _ in rows:  # the letters as strokes
        for n in range(int(c.stringWidth(text, "Times-Roman", size) / 5)):
            pen.rectangle((2 * x + 10 * n, 2 * (HEIGHT - y) - 10, 2 * x + 10 * n + 5, 2 * (HEIGHT - y)), fill=20)
    if photo:
        x0, y0, x1, y1 = photo
        noise = Image.effect_noise((2 * (x1 - x0), 2 * (y1 - y0)), 60).point(lambda v: v // 2)
        sheet.paste(noise, (2 * x0, 2 * (HEIGHT - y1)))
    data = io.BytesIO()
    sheet.save(data, "PNG")
    if not under:
        c.drawImage(ImageReader(data), 0, 0, WIDTH, HEIGHT)
    for x, y, size, text, font in rows:
        t = c.beginText(x, y)
        t.setFont(font, size)
        t.setTextRenderMode(0 if under else 3)
        t.textOut(text)
        c.drawText(t)
    if under:
        c.drawImage(ImageReader(data), 0, 0, WIDTH, HEIGHT)


def prose(seed, top=500, last=90):
    return [(60, y, 10, sentence(seed * 50 + n), "Times-Roman") for n, y in enumerate(range(top, last, -14))]


@pytest.mark.parametrize("under", [False, True])
def test_a_photograph_on_a_scan_with_recognised_text(tmp_path, under):
    rows = prose(1, 500, 380) + prose(2, 180, 90)
    reader, body, text = book(tmp_path / "a.pdf", [lambda c: scan(c, rows, (100, 210, 320, 350), under)])
    images = list(body.iter("img"))
    assert len(images) == 1 and sum(len(t) for t in text) > 300
    picture = Image.open(io.BytesIO(reader.pictures.data[images[0].get("src")[4:]])) if hasattr(reader.pictures, "data") else None
    assert picture is None or 1.2 < picture.width / picture.height < 2.1


def test_a_scan_of_text_alone_has_no_picture(tmp_path):
    _, body, _ = book(tmp_path / "a.pdf", [lambda c: scan(c, prose(1))])
    assert not list(body.iter("img"))


def test_headers_of_scans_that_were_recognised_differently(tmp_path):
    heads = ["xii A HISTORY OF THE NORTHERN RAILWAY_", "A HlSTORY OF THE N0RTHERN RAILWAY 13", "14 A HISTORY 0F THE NORTHERN RAlLWAY", "A H/STORY OF THE NORTHERN RA1LWAY 15",
             "I6 A HISTORY OF THE NORTHEKN RAILWAY", "A HISTORY OF TIIE NORTHERN RAILWAY 17", "18 A HISTORV OF THE NORTHERN RAILWAY."]
    pages = [lambda c, n=n, head=head: scan(c, [(60, 545 + 5 * (n % 3), 9, head, "Times-Roman"), *prose(n)]) for n, head in enumerate(heads)]
    _, _, text = book(tmp_path / "a.pdf", pages)
    assert not [t for t in text if "RA" in t and "WAY" in t]
    words = " ".join(text).split()
    assert len(words) >= sum(len(row[3].split()) for n in range(len(heads)) for row in prose(n))


def test_bold_that_changes_from_word_to_word_is_no_bold():
    words = [Word("word", 60 + 30 * n, 85 + 30 * n, 500 - 14 * row, 10, (n + row) % 3 == 0, False, False, False) for row in range(12) for n in range(9)]
    pdf_scans.even_type(words)
    assert not any(w.bold for w in words)
    words = [Word("word", 60 + 30 * n, 85 + 30 * n, 500 - 14 * row, 10, row == 0, False, False, False) for row in range(12) for n in range(9)]
    pdf_scans.even_type(words)
    assert sum(w.bold for w in words) == 9


def test_a_very_large_sheet_is_looked_at_in_less_detail():
    sheet = Image.new("L", (600, 800), 255)
    ImageDraw.Draw(sheet).rectangle((100, 150, 300, 350), fill=60)
    row = [word("words", 700 + 80 * n, 770 + 80 * n, 1300, 20) for n in range(6)]
    found = pdf_scans.pictures(sheet, row, 1600, 0.5)  # the sheet has 1200 by 1600 points
    assert len(found) == 1 and all(abs(a - b) < 15 for a, b in zip(found[0], (200, 900, 600, 1300)))
    same = pdf_scans.pictures(sheet.resize((1200, 1600)), row, 1600)
    assert len(same) == 1 and all(abs(a - b) < 15 for a, b in zip(same[0], found[0]))


def test_many_large_letters_are_no_first_letters():
    words = [word("Ab" if n % 3 == 0 else "word", 20 + 30 * (n % 20), 40 + 30 * (n % 20), 700 - 12 * (n // 20), 14 if n % 3 == 0 else 7) for n in range(600)]
    assert PdfReader.initials(words, 7) == set()
