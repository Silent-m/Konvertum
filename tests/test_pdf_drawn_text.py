"""PDF files whose text is drawn as shapes, without letters that could be read."""
import io
import sys
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("pypdfium2")
from docx import Document
from PIL import Image
from reportlab.pdfgen import canvas

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_i18n  # noqa: E402
import pdf_to_fb2  # noqa: E402
from fb2_to_docx import ConversionError, Options, convert_file, print_notes  # noqa: E402

LETTERS = [  # outlines in a square of 1 by 1
    [(0, 0), (0, 1), (.2, 1), (.2, .6), (.8, .6), (.8, 1), (1, 1), (1, 0), (.8, 0), (.8, .4), (.2, .4), (.2, 0)],
    [(0, 0), (.4, 1), (.6, 1), (1, 0), (.8, 0), (.5, .8), (.2, 0)],
    [(0, 0), (0, 1), (1, 1), (1, .8), (.2, .8), (.2, 0)],
    [(0, 0), (0, 1), (1, 1), (1, 0), (.8, 0), (.8, .8), (.2, .8), (.2, 0)],
    [(0, .8), (0, 1), (1, 1), (1, .8), (.6, .8), (.6, 0), (.4, 0), (.4, .8)],
]
LINE = "abcde cabed bda ecabd acbde "


def draw(c, text, x, y, size=6, whole=False):
    """Write with shapes; whole: a line is one shape."""
    path = c.beginPath()
    for sign in text:
        if sign != " ":
            points = [(x + a * size * .8, y + b * size) for a, b in LETTERS["abcde".index(sign)]]
            path.moveTo(*points[0])
            for point in points[1:]:
                path.lineTo(*point)
            path.close()
            if not whole:
                c.drawPath(path, stroke=0, fill=1)
                path = c.beginPath()
        x += size
    if whole:
        c.drawPath(path, stroke=0, fill=1)


def pdf(path, pages, size=(400, 600)):
    c = canvas.Canvas(str(path), pagesize=size)
    for page in pages:
        page(c)
        c.showPage()
    c.save()
    return path


def drawn_page(c, whole=False):
    for n in range(12):
        draw(c, LINE, 50, 540 - 12 * n, whole=whole)


def picture_page(c):
    c.circle(200, 300, 60)
    c.circle(200, 300, 30)
    c.line(100, 100, 300, 500)


def read(path):
    reader = pdf_to_fb2.PdfReader(path.name, path.read_bytes())
    return reader, *reader.read()


@pytest.mark.parametrize("whole", [False, True])
def test_pages_of_drawn_text_stay_whole(tmp_path, whole):
    src = pdf(tmp_path / "a.pdf", [lambda c: drawn_page(c, whole), lambda c: None, picture_page])
    reader, body, _, pictures, warnings = read(src)
    assert len(body.findall("p")) == len(pictures.files) == 2  # the empty page is left out
    (_, _, first), (_, _, second) = reader.sheets
    assert first[0] == second[0] <= 50 and first[3] == second[3] >= 545 and first[1] <= 540 - 12 * 11
    assert len(warnings) == 1 and warnings[0].startswith("This PDF file holds no letters: its text is only drawn as shapes.")


def test_word_file_has_the_same_pages(tmp_path):
    src, out = pdf(tmp_path / "a.pdf", [drawn_page, drawn_page, picture_page]), tmp_path / "a.docx"
    convert_file(src, out, Options())
    doc = Document(out)
    section = doc.sections[0]
    assert (section.page_width.pt, section.page_height.pt) == (400, 600)
    assert abs(section.left_margin.pt - 50) < 2
    assert [round(s.width.pt / 10) for s in doc.inline_shapes] == [round(doc.inline_shapes[0].width.pt / 10)] * 3
    with zipfile.ZipFile(out) as zf:
        assert zf.read("word/document.xml").count(b"<w:pageBreakBefore/>") == 2
        name = next(n for n in zf.namelist() if n.startswith("word/media/"))
        image = Image.open(io.BytesIO(zf.read(name)))
    assert abs(image.width / doc.inline_shapes[0].width.pt - 3) < 0.1  # sharp enough to be read


@pytest.mark.parametrize("ending", ["odt", "rtf", "epub", "fb2", "html", "md"])
def test_other_results(tmp_path, ending):
    out = tmp_path / f"a.{ending}"
    convert_file(pdf(tmp_path / "a.pdf", [drawn_page, drawn_page]), out, Options())
    assert out.stat().st_size


def test_drawn_text_among_letters_is_kept(tmp_path):
    def page(c):
        for n in range(10):
            c.drawString(50, 540 - 14 * n, "These words are stored as letters and are read as usual here.")
        for n in range(4):
            draw(c, LINE, 50, 300 - 12 * n)
    reader, body, _, pictures, warnings = read(pdf(tmp_path / "a.pdf", [page]))
    assert "".join(body.itertext()).count("stored as letters") == 10
    assert len(body.findall(".//img")) == 1 and reader.sheets is None
    assert any(w.startswith("Page(s) with some text that is drawn") and w.endswith(": 1.") for w in warnings)


def test_words_at_a_chart_belong_to_it(tmp_path):
    def page(c):
        for n in range(10):
            c.drawString(50, 540 - 14 * n, "These words are stored as letters and are read as usual here.")
        for n in range(8):
            c.bezier(100, 250, 150, 250 + 10 * n, 200, 350 - 10 * n, 300, 330)
        draw(c, "abcde cabde", 150, 228)
    reader, body, *_ = read(pdf(tmp_path / "a.pdf", [page]))
    picture, = [i for i in reader.pages[0].items if isinstance(i, pdf_to_fb2.Area)]
    assert picture.bottom < 229 and picture.top > 320 and not reader.drawn_parts


def test_patterns_are_no_text(tmp_path):
    def page(c):
        for y in range(20):
            for x in range(40):
                c.rect(60 + 7 * x, 100 + 7 * y, 4, 4, stroke=0, fill=1)
    reader = read(pdf(tmp_path / "a.pdf", [page]))[0]
    assert not reader.drawn_rows and not reader.drawn_pages


def test_messages_are_in_russian(monkeypatch):
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    for text in ("Page(s) whose text is drawn as shapes and not stored as letters are kept as pictures: 1, 2.",
                 "Page(s) with some text that is drawn as shapes and not stored as letters; it is kept as pictures: 3."):
        assert "в виде контуров" in fb2_i18n.message(text)


def scan(path, pages=3, kind="jpg", size=(400, 600), strips=1, extra=None):
    """A PDF file whose pages are pictures, each in so many strips."""
    image = Image.effect_noise((800, 1200), 60) if kind == "jpg" else Image.new("1", (800, 1200), 1)
    image.paste(0, (100, 100, 700, 140))
    parts = []
    for n in range(strips):
        name = path.with_name(f"{path.stem}{n}.{kind}")
        image.crop((0, 1200 * n // strips, 800, 1200 * (n + 1) // strips)).save(name)
        parts.append(str(name))

    def page(c):
        high = size[1] / strips
        for n, name in enumerate(parts):
            c.drawImage(name, 0, size[1] - high * (n + 1), size[0], high)
        c.setFont("Helvetica", 8)
        c.drawString(20, 10, "Stamp 12")
    return pdf(path, [page] * pages + [extra] * bool(extra), size)


@pytest.mark.parametrize("kind, strips, pages", [("jpg", 1, 3), ("png", 1, 3), ("png", 4, 3), ("png", 1, 40)])
def test_scanned_pages_are_kept_as_pictures(tmp_path, kind, strips, pages):
    out, report = tmp_path / "a.docx", []
    convert_file(scan(tmp_path / "a.pdf", kind=kind, strips=strips, pages=pages), out, Options(), report=report)
    doc = Document(out)
    assert len(doc.inline_shapes) == pages  # a stamp on each page changes nothing
    assert (doc.sections[0].page_width.pt, doc.sections[0].page_height.pt) == (400, 600)
    shape = doc.inline_shapes[0]
    assert 580 < shape.height.pt <= 588 and abs(shape.width.pt / shape.height.pt - 2 / 3) < 0.01
    assert len(report) == 1 and report[0].startswith("This PDF file is a scan: ") and f"({pages})" in report[0]


def test_one_page_of_text_among_scans_stays_text(tmp_path):
    def page(c):
        for n in range(10):
            c.drawString(50, 540 - 14 * n, "These words are stored as letters and are read as usual here.")
    reader, body, _, _, warnings = read(scan(tmp_path / "a.pdf", 12, extra=page))
    assert "".join(body.itertext()).count("stored as letters") == 10 and len(body.findall(".//img")) == 12
    assert any(w.startswith("12 page(s) are only pictures") for w in warnings)


def test_a_scan_cannot_become_plain_text(tmp_path):
    for src in scan(tmp_path / "a.pdf"), pdf(tmp_path / "b.pdf", [drawn_page]):
        with pytest.raises(ConversionError, match="cannot be saved as TXT"):
            convert_file(src, tmp_path / "a.txt", Options())
    assert not (tmp_path / "a.txt").exists()


def notes_of(path):
    report = []
    convert_file(path, path.with_suffix(".docx"), Options(), report=report)
    return report


def test_the_warning_is_clear(tmp_path, monkeypatch, capsys):
    notes = notes_of(scan(tmp_path / "a.pdf")) + notes_of(pdf(tmp_path / "b.pdf", [drawn_page]))
    print_notes(["Another note."] + notes[:1])
    assert capsys.readouterr().err.startswith("Warning: This PDF file is a scan")
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(notes[0]).startswith("Этот файл PDF — скан")
    assert fb2_i18n.message(notes[1]).startswith("В этом файле PDF нет букв")


def test_the_warning_in_the_dialog_box(tmp_path, monkeypatch):
    gui = pytest.importorskip("fb2_gui", exc_type=ImportError)
    monkeypatch.setattr(fb2_i18n, "language", "en")
    notes = notes_of(scan(tmp_path / "a.pdf"))
    assert gui.report_text(notes + ["Another note."]).startswith("Warning: the result has no text, only pictures of the pages.")
    lost, other = gui.batch_report([("x/a.pdf", notes), ("x/b.pdf", ["Another note."])])
    assert lost[0].startswith("Warning: ") and lost[1] == "• a.pdf" and any("b.pdf" in line for line in other)


def page_picture(tmp_path, draw):
    """The picture that is made of a page drawn by draw(a PIL drawing), as a grey picture; and the picture as it is."""
    from PIL import ImageDraw
    from reportlab.lib.utils import ImageReader
    page = Image.new("L", (1240, 1754), 255)
    draw(ImageDraw.Draw(page))
    path = tmp_path / "scan.pdf"
    c = canvas.Canvas(str(path), pagesize=(595.2, 841.9))
    c.drawImage(ImageReader(page), 0, 0, 595.2, 841.9)
    c.showPage()
    c.save()
    *_, pictures, _ = pdf_to_fb2.PdfReader("scan.pdf", path.read_bytes()).read()
    (data, _), = pictures.files.values()
    made = Image.open(io.BytesIO(data))
    return made.convert("L"), made


def writing(draw):
    for n in range(60):
        draw.line((150, 150 + 24 * n, 1000, 158 + 24 * n), fill=0, width=3)


def test_a_page_of_text_gets_few_greys(tmp_path):
    grey, made = page_picture(tmp_path, writing)
    assert made.format == "PNG" and len(grey.getcolors()) <= 5


def test_grey_areas_and_faint_marks_stay(tmp_path):
    def area(draw):
        writing(draw)
        draw.rectangle((100, 1600, 1100, 1700), fill=214)
    grey, _ = page_picture(tmp_path, area)
    assert abs(grey.getpixel((grey.width // 2, round(grey.height * 1650 / 1754))) - 214) < 3

    def faint(draw):
        writing(draw)
        for n in range(40):
            draw.rectangle((100 + 20 * n, 1610, 110 + 20 * n, 1630), fill=222 + n % 12)
    grey, _ = page_picture(tmp_path, faint)
    assert grey.getpixel((round(grey.width * 105 / 1240), round(grey.height * 1620 / 1754))) < 250


def test_a_shaded_page_is_no_drawing(tmp_path):
    def shade(draw):
        for y in range(1754):
            draw.line((0, y, 1240, y), fill=40 + y // 9)
    _, made = page_picture(tmp_path, shade)
    assert made.format == "JPEG"
