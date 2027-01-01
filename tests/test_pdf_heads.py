"""Headers, footers, page numbers and headings of PDF files."""
import random
import re
import zipfile

import pytest

pytest.importorskip("pypdfium2")
canvas = pytest.importorskip("reportlab.pdfgen.canvas")

import fb2_to_docx  # noqa: E402
import pdf_process  # noqa: E402
from pdf_to_fb2 import PdfReader  # noqa: E402

WIDTH, HEIGHT = 420, 595
WORDS = "the house stood near a river and every morning light came through small windows while people walked along".split()


def sentence(seed, count=9):
    chosen = random.Random(seed)
    return " ".join(chosen.choice(WORDS) for _ in range(count)).capitalize() + "."


def make(path, pages, marks=()):
    """pages: [[(x, y, size, text)]]; x < 0: the text ends at that distance from the right edge. marks: [(title, page, level)]."""
    c = canvas.Canvas(str(path), pagesize=(WIDTH, HEIGHT))
    for number, page in enumerate(pages):
        for title, at, level in marks:
            if at == number:
                c.bookmarkPage(title)
                c.addOutlineEntry(title, title, level)
        for x, y, size, text in page:
            c.setFont("Helvetica", size)
            if x < 0:
                c.drawRightString(WIDTH + x, y, text)
            else:
                c.drawString(x, y, text)
        c.showPage()
    c.save()
    return path


def text_of(seed, top=510, last=70):
    return [(60, y, 10, sentence(seed * 50 + n)) for n, y in enumerate(range(top, last, -14))]


def read(path, pages=""):
    reader = PdfReader(path.name, path.read_bytes(), pages=pages)
    body = reader.read()[0]
    return reader, body, [(el.tag, "".join(el.itertext())) for el in body if re.fullmatch("h[1-6]", el.tag)]


def book(path):
    pages = [[(150, 400, 24, "The River")]]
    for chapter, name in enumerate(("Morning", "Letters", "Winter", "Home"), 1):
        title = f"Chapter {chapter}. {name}"
        for n in range(5):
            number, odd = len(pages) + 1, len(pages) % 2 == 0
            if n == 0:
                pages.append([(60, 520, 18, title), *text_of(number, 480), (205, 30, 9, str(number))])
                continue
            head = (-60, 560, 9, title) if odd else (60, 560, 9, "The River")
            pages.append([head, *text_of(number), (-60 if odd else 60, 30, 9, str(number))])
    return make(path, pages)


def test_a_book_keeps_its_headers_and_chapters(tmp_path):
    reader, _, heads = read(book(tmp_path / "book.pdf"))
    assert [text for _, text in heads][1:] == ["Chapter 1. Morning", "Chapter 2. Letters", "Chapter 3. Winter", "Chapter 4. Home"]
    assert [part["at"] for part in reader.parts] == [0, 6, 11, 16]
    second = {(kind, page): lines for kind, page, lines in reader.parts[1]["heads"]}
    assert second["header", "default"] == (("right", ("Chapter 2. Letters",)),)
    assert second["header", "even"] == (("", ("The River",)),)
    assert second["footer", "default"] == (("right", (("page",),)),)
    assert second["header", "first"] == ()  # the first page of a chapter has only its number
    assert not reader.heads_lost


@pytest.mark.parametrize("kind", ["docx", "odt", "rtf", "txt"])
def test_the_result_has_the_headers_itself(tmp_path, kind):
    out, report = tmp_path / f"book.{kind}", []
    fb2_to_docx.convert_file(book(tmp_path / "book.pdf"), out, report=report)
    assert (pdf_process.HEADS_LEFT_OUT in report) == (kind == "txt")
    if kind == "docx":
        with zipfile.ZipFile(out) as packed:
            heads = " ".join(packed.read(name).decode() for name in packed.namelist() if re.search("header|footer", name))
        assert "Chapter 3. Winter" in heads and "The River" in heads and "PAGE" in heads


def test_lines_of_the_text_at_the_edge_of_a_page_stay(tmp_path):
    pages = []
    for n in range(40):
        first = "Note:" if n % 4 == 0 else sentence(n * 50)
        last = f"See the picture on page {n + 1}" if n % 3 == 0 else sentence(n * 50 + 44)
        pages.append([(60, 560, 9, "A manual"), (60, 530, 10, first), *text_of(n, 516, 80), (60, 70, 10, last), (-60, 30, 9, str(n + 1))])
    reader, body, _ = read(make(tmp_path / "manual.pdf", pages))
    text = " ".join("".join(body.itertext()).split())
    assert text.count("Note:") == 10
    assert text.count("See the picture on page") == 14
    assert "A manual" not in text and reader.dropped == 80


@pytest.mark.parametrize("said", ["Page {} of 6", "{} / 6"])
def test_the_number_of_all_pages(tmp_path, said):
    pages = [[*text_of(n), (-60, 30, 9, said.format(n + 1))] for n in range(6)]
    reader, *_ = read(make(tmp_path / "report.pdf", pages))
    (part,) = reader.parts
    pieces = next(lines for kind, page, lines in part["heads"] if (kind, page) == ("footer", "default"))[0][1]
    assert ("page",) in pieces and ("pages",) in pieces


def footers(reader):
    """[(first page, how the numbers begin, pieces of the footer)] of the parts."""
    return [(part["at"], part["start"], next(lines for kind, page, lines in part["heads"] if (kind, page) == ("footer", "default"))[0][1])
            for part in reader.parts]


@pytest.mark.parametrize("chosen, starts", [
    ("5-20", [(0, 5)]), ("5-60", [(0, 5)]), ("50", [(0, 50)]), ("1-69", [(0, None)]), ("1, 3, 10-15", [(0, None), (1, 3), (2, 10)])])
def test_page_numbers_of_chosen_pages(tmp_path, chosen, starts):
    pages = [[*text_of(n), (-60, 30, 9, f"Page {n + 1} of 70")] for n in range(70)]
    reader, body, _ = read(make(tmp_path / "report.pdf", pages), chosen)
    assert footers(reader) == [(at, start, ("Page ", ("page",), " of 70")) for at, start in starts]
    assert not reader.heads_lost and "of 70" not in "".join(body.itertext())


def test_single_chosen_pages_keep_their_numbers(tmp_path):
    pages = [[*text_of(n), (-60, 30, 9, str(n + 1))] for n in range(30)]
    reader, *_ = read(make(tmp_path / "report.pdf", pages), "2, 9, 25")
    assert footers(reader) == [(0, 2, (("page",),)), (1, 9, (("page",),)), (2, 25, (("page",),))]


def test_pages_in_front_that_are_not_counted(tmp_path):
    pages = [text_of(n) for n in range(8)] + [[*text_of(n), (-60, 30, 9, f"Page {n - 7} of 40")] for n in range(8, 48)]
    reader, *_ = read(make(tmp_path / "report.pdf", pages))
    assert not reader.heads_lost
    assert [pieces for *_, pieces in footers(reader)] == [("Page ", ("page",), " of 40")]


def test_the_second_page_of_a_letter(tmp_path):
    reader, _, heads = read(make(tmp_path / "letter.pdf", [
        text_of(1), [(60, 560, 10, "Anna Berg"), (-60, 560, 10, "Page 2"), *text_of(2)]]))
    assert reader.dropped and not heads
    assert ("header", "first", ()) in reader.parts[0]["heads"]


def test_numbers_change_from_roman_to_arabic(tmp_path):
    pages = [[*text_of(n), (-60, 30, 9, ("i", "ii", "iii", "iv")[n])] for n in range(4)]
    pages += [[(60, 560, 18, "The beginning"), *text_of(9), (-60, 30, 9, "1")]]
    pages += [[*text_of(10 + n), (-60, 30, 9, str(n + 2))] for n in range(6)]
    reader, *_ = read(make(tmp_path / "numbers.pdf", pages))
    assert [(part["at"], part["form"], part["start"]) for part in reader.parts] == [(0, "lowerRoman", None), (4, "", 1)]


def test_bookmarks_name_the_headings(tmp_path):
    pages, marks = [], []
    for n in range(12):
        marks.append((f"{n + 1} Part {WORDS[n]}", n, 0))
        pages.append([(60, 540, 16, marks[-1][0]), *text_of(n, 510, 300), (60, 270, 10, "THE GOODS ARE SOLD AS THEY ARE"),
                      *text_of(n + 20, 240, 70)])
    _, _, heads = read(make(tmp_path / "marks.pdf", pages, marks))
    assert heads == [("h1", title) for title, *_ in marks]


def test_lists_of_figures_stay(tmp_path):
    names = ["Morning", "Letters", "Winter", "Home"]
    dots = " " + "." * 60 + " "
    pages = [[(60, 540, 18, "Contents"), *((60, 500 - 16 * n, 10, name + dots + str(n + 3)) for n, name in enumerate(names))],
             [(60, 540, 18, "List of Figures"), *((60, 500 - 16 * n, 10, f"Figure {n + 1}: A {name.lower()} view{dots}{n + 3}")
                                                   for n, name in enumerate(names))]]
    pages += [[(60, 540, 18, name), *text_of(n)] for n, name in enumerate(names)]
    reader, body, heads = read(make(tmp_path / "lists.pdf", pages))
    assert reader.contents == 4
    assert [text for _, text in heads] == ["List of Figures", *names]
    assert [el.text for el in body.findall("p") if (el.text or "").startswith("Figure")] == [
        f"Figure {n + 1}: A {name.lower()} view" for n, name in enumerate(names)]


def test_a_sentence_goes_on_after_the_signs_of_a_picture(tmp_path):
    from PIL import Image
    picture = tmp_path / "chart.png"
    Image.effect_noise((300, 200), 60).save(picture)
    c = canvas.Canvas(str(tmp_path / "article.pdf"), pagesize=(WIDTH, HEIGHT))
    for n, y in enumerate(range(510, 70, -14)):
        c.setFont("Helvetica", 10)
        c.drawString(60, y, "Every morning the light came through the small windows of the house by the" if y > 84 else
                     "river, and the people who walked along it saw that the old house was still")
    c.showPage()
    c.setFont("Helvetica", 8)
    for x, sign in ((80, "1 h"), (160, "3 h"), (240, "6 h")):
        c.drawString(x, 524, sign)
    c.drawImage(str(picture), 70, 380, 300, 140)
    c.setFont("Helvetica", 10)
    c.drawString(60, 350, "standing near the water, as it had stood there for many years before them.")
    for n, y in enumerate(range(336, 70, -14)):
        c.drawString(60, y, sentence(n))
    c.showPage()
    c.save()
    _, body, _ = read(tmp_path / "article.pdf")
    texts = [" ".join("".join(el.itertext()).split()) for el in body]
    assert any("old house was still standing near the water" in text for text in texts)
    assert "1 h 3 h 6 h" in texts


def test_page_numbers_in_capital_roman_figures(tmp_path):
    romans = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII"]
    pages = [[*text_of(n, 540), (205, 30, 9, roman)] for n, roman in enumerate(romans)]
    pages += [[*text_of(n + 20, 540), (205, 30, 9, str(n + 1))] for n in range(6)]
    reader, body, _ = read(make(tmp_path / "roman.pdf", pages))
    texts = ["".join(p.itertext()) for p in body]
    assert not any(roman in texts for roman in romans)
    assert reader.parts[0]["form"] == "upperRoman"


def test_chapters_that_begin_alike_keep_their_text(tmp_path):
    def paragraphs(chapter, first, count, top):
        out = []
        for n in range(count):
            y = top - 34 * n
            out += [(40, y, 10, f"Paragraph {first + n} of chapter {chapter} tells a story that is long enough to fill the line"),
                    (40, y - 13, 10, "and then some more.")]
        return out
    pages = [[(40, 540, 14, "Contents")] + [(40, 510 - 14 * n, 10, f"Chapter {n + 1}") for n in range(7)]]
    for chapter in range(1, 8):
        pages.append([(40, 540, 14, f"Chapter {chapter}")] + paragraphs(chapter, 0, 14, 515))
        pages.append(paragraphs(chapter, 14, 15, 540))
    _, body, heads = read(make(tmp_path / "a.pdf", pages))
    text = " ".join("".join(el.itertext()) for el in body)
    assert [name for _, name in heads] == [f"Chapter {n}" for n in range(1, 8)]
    assert all(f"Paragraph {n} of chapter {chapter} tells" in text for chapter in range(1, 8) for n in range(29))
    assert text.count("and then some more.") == 7 * 29
