"""Comments, form entries and marks that stand on the pages of a PDF file."""
import re
import zipfile

import pytest

pytest.importorskip("pypdfium2")
import fb2_to_docx as m  # noqa: E402
import pdf_to_fb2  # noqa: E402
from tests.test_pdf_layouts import lines, tables  # noqa: E402
from tests.test_pdf_reading import drawn, paragraphs, raw_pdf, text  # noqa: E402

TEXT = b"BT /F1 12 Tf 72 700 Td (The harbour was closed in winter) Tj 0 -40 Td (Ships came back in the spring of the year) Tj ET"


def annotated(path, annots, contents=TEXT, more=()):
    """One page with annotations; objects start at number 6."""
    names = b" ".join(b"%d 0 R" % (6 + n) for n in range(len(annots)))
    return raw_pdf(path, contents, b"/Font<</F1 4 0 R>>>>/Annots[" + names + b"]/More<<", [*annots, *more])


def note(kind, box, words, more=b""):
    x0, y0, x1, y1 = box
    quads = b"/QuadPoints[%d %d %d %d %d %d %d %d]" % (x0, y1, x1, y1, x0, y0, x1, y0) if kind != b"Text" else b""
    return b"<</Type/Annot/Subtype/" + kind + b"/Rect[%d %d %d %d]" % box + quads + b"/Contents(" + words + \
        b")/T(Ann)/M(D:20240305101112Z)" + more + b">>"


def comments_of(path):
    with zipfile.ZipFile(path) as z:
        found = z.read("word/comments.xml").decode() if "word/comments.xml" in z.namelist() else ""
    return re.findall(r'<w:comment [^>]*w:author="([^"]*)"[^>]*>(.*?)</w:comment>', found, re.S)


def test_a_comment_goes_into_the_word_file(tmp_path):
    src = annotated(tmp_path / "a.pdf", [note(b"Highlight", (72, 696, 145, 712), b"Which harbour?")])
    m.convert_file(src, tmp_path / "a.docx")
    (author, inside), = comments_of(tmp_path / "a.docx")
    assert author == "Ann" and "Which harbour?" in inside
    with zipfile.ZipFile(tmp_path / "a.docx") as z:
        body = z.read("word/document.xml").decode()
    marked = body[body.index("commentRangeStart"):body.index("commentRangeEnd")]
    assert "harbour" in marked and "winter" not in marked and "2024-03-05" in inside + "".join(comments_xml(tmp_path / "a.docx"))


def comments_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/comments.xml").decode()


def test_answers_to_a_comment_and_hidden_ones(tmp_path):
    src = annotated(tmp_path / "a.pdf", [
        note(b"Highlight", (72, 696, 145, 712), b"Which harbour?"),
        note(b"Text", (72, 696, 90, 712), b"The old one", b"/IRT 6 0 R"),
        note(b"Text", (72, 656, 90, 672), b"Not to be seen", b"/F 2")])
    m.convert_file(src, tmp_path / "a.docx")
    said = comments_xml(tmp_path / "a.docx")
    assert "Which harbour?" in said and "The old one" in said and "Not to be seen" not in said


def test_a_format_without_comments_gets_a_message(tmp_path):
    root, warnings = m.fb2_source(annotated(tmp_path / "a.pdf", [note(b"Highlight", (72, 696, 145, 712), b"Which harbour?")]))
    assert "The harbour was closed in winter" in paragraphs(root)[0]
    assert "Which" not in "".join(root.itertext()) and any("comment" in w for w in warnings)


def test_words_crossed_out_and_underlined_with_marks(tmp_path):
    root, _ = m.fb2_source(annotated(tmp_path / "a.pdf", [note(b"StrikeOut", (72, 696, 145, 712), b"")]))
    assert "harbour" in "".join("".join(s.itertext()) for s in root.iter("{*}strikethrough"))


def form(p):
    p.setFont("Helvetica", 12)
    p.drawString(72, 645, "Name of the guest")
    p.acroForm.textfield(name="name", value="Maria Lopez", x=200, y=638, width=160, height=20)
    p.acroForm.textfield(name="town", value="", x=200, y=600, width=160, height=20, tooltip="Write the town here")
    p.drawString(72, 700, "All about the ship")
    p.linkURL("https://example.org/ship", (70, 695, 300, 715))


def test_what_was_typed_into_a_form_is_read(tmp_path):
    root = m.fb2_source(drawn(tmp_path / "a.pdf", [form]))[0]
    found = " ".join(paragraphs(root))
    assert "Name of the guest Maria Lopez" in found and "Write the town" not in found
    assert "https://example.org/ship" in [v for a in root.iter("{*}a") for v in a.attrib.values()]


def test_lines_under_and_through_words(tmp_path):
    def page(p):
        p.setFont("Helvetica", 12)
        p.drawString(72, 700, "The harbour was closed in winter and the ships stayed away")
        for word, y in (("harbour", 698.5), ("winter", 703.8)):
            before = "The harbour was closed in winter"
            x = 72 + p.stringWidth(before[:before.index(word)], "Helvetica", 12)
            p.line(x, y, x + p.stringWidth(word, "Helvetica", 12), y)
    body = pdf_to_fb2.PdfReader("a.pdf", drawn(tmp_path / "a.pdf", [page]).read_bytes()).read()[0]
    assert ["".join(e.itertext()).strip() for e in body.iter("u")] == ["harbour"]
    assert ["".join(e.itertext()).strip() for e in body.iter("s")] == ["winter"]


def test_two_columns_that_stand_very_close(tmp_path):
    def page(p):
        p.setFont("Courier", 10)
        for n in range(30):
            left = f"left{n:02d} " + "abcd efghi " * 3 + "jkl mnop"
            p.drawString(60, 760 - 12 * n, left[:39].ljust(39, "x"))
            p.drawString(60 + 39 * 6 + 11, 760 - 12 * n, (f"right{n:02d} " + "qrstu vwx " * 3 + "yz abcd")[:39])
    found = " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "a.pdf", [page]))[0]))
    assert found.index("left29") < found.index("right00")


def test_the_title_and_the_note_of_a_table_printed_sideways(tmp_path):
    def page(p):
        lines(p, text(1), 60, 780)
        p.saveState()
        p.translate(300, 100)
        p.rotate(90)
        p.setFont("Helvetica-Bold", 10)
        p.drawString(0, 84, "Table 1. Warmth of the air at five places")
        p.setFont("Helvetica", 10)
        p.line(0, 76, 420, 76)
        for r in range(14):
            for c in range(4):
                p.drawString(110 * c, 64 - 14 * r, ("Station", "Winter", "Summer", "Mean")[c] if not r else f"Place {r}" if not c else f"{r}.{c}")
        p.line(0, 60, 420, 60)
        p.line(0, -124, 420, -124)
        p.drawString(0, -136, "Measured at noon every day by the keeper of the lighthouse.")
        p.restoreState()
    root = m.fb2_source(drawn(tmp_path / "a.pdf", [page]))[0]
    assert len(tables(root)) == 1 and len(tables(root)[0]) == 14
    found = " ".join(paragraphs(root))
    assert "Table 1. Warmth of the air" in found and "Measured at noon" in found


HEAD = ["Name of the station", "Winter", "Summer", "Mean"]


def ruled(p, y, rows, foot):
    p.line(60, y + 12, 500, y + 12)
    for n, row in enumerate(rows):
        for cell, x in zip(row, (60, 300, 370, 440)):
            p.drawString(x, y - 14 * n, cell)
        if not n:
            p.line(60, y - 4, 500, y - 4)
    if foot:
        p.line(60, y - 14 * len(rows) + 9, 500, y - 14 * len(rows) + 9)


def test_a_table_that_is_open_at_the_foot(tmp_path):
    rows = [HEAD] + [[f"Station number {n} by the sea", f"{n}.5", f"{n + 14}.1", f"{n + 7}.3"] for n in range(8)]

    def page(p):
        y = lines(p, text(1), 60, 780)
        p.setFont("Helvetica", 10)
        ruled(p, y - 30, rows, False)
    assert tables(m.fb2_source(drawn(tmp_path / "a.pdf", [page]))[0]) == [rows]


def test_a_table_with_sentences_beside_its_figures(tmp_path):
    rows = [HEAD] + [[f"The station {n} was open to all who came", f"{n}.5", f"{n + 14}.1", f"{n + 7}.3"] for n in range(8)]

    def page(p):
        y = lines(p, text(1), 60, 780)
        p.setFont("Helvetica", 10)
        ruled(p, y - 30, rows, True)
        lines(p, text(2), 60, y - 200)
    root = m.fb2_source(drawn(tmp_path / "a.pdf", [page]))[0]
    assert tables(root) == [rows] and text(2) in paragraphs(root)


def test_ranges_in_brackets_stand_under_their_figures(tmp_path):
    def page(p):
        p.setFont("Helvetica", 10)
        for y in (762, 746, 600):
            p.line(60, y, 500, y)
        for x, cell in zip((60, 300, 420), HEAD):
            p.drawString(x, 750, cell)
        for n in range(5):
            p.drawString(60, 732 - 28 * n, f"Station {n}" if n != 2 else "Station 2, which is open to the")
            if n == 2:
                p.drawString(60, 720 - 28 * n, "sea on three sides")
            for x in (300, 420):
                p.drawString(x, 732 - 28 * n, f"-{n}.5")
                p.drawString(x, 720 - 28 * n, f"({n}.1 to {n}.9)")
    (table,) = tables(m.fb2_source(drawn(tmp_path / "a.pdf", [page]))[0])
    assert table[1:] == [[f"Station {n}" + ", which is open to the sea on three sides" * (n == 2)] + [f"-{n}.5 ({n}.1 to {n}.9)"] * 2 for n in range(5)]


def test_the_hidden_part_of_a_drawing_put_into_the_page(tmp_path):
    inside = b"BT /F1 12 Tf 10 10 Td (Seen by everybody) Tj 0 300 Td (Never seen on the page) Tj ET"
    form = b"<</Type/XObject/Subtype/Form/BBox[0 0 600 600]/Resources<</Font<</F1 4 0 R>>>>/Length %d>>stream\n" % len(inside) + inside + b"\nendstream"
    outer = b"q 0 0 300 60 re W n /X1 Do Q"
    whole = b"<</Type/XObject/Subtype/Form/BBox[0 0 600 600]/Resources<</XObject<</X1 6 0 R>>>>/Length %d>>stream\n" % len(outer) + outer + b"\nendstream"
    src = raw_pdf(tmp_path / "a.pdf", b"q 1 0 0 1 60 300 cm /X2 Do Q " + TEXT, b"/Font<</F1 4 0 R>>/XObject<</X2 7 0 R>>", [form, whole])
    found = " ".join(paragraphs(m.fb2_source(src)[0]))
    assert "Seen by everybody" in found and "Never seen" not in found


def test_marks_with_very_many_places_do_not_stop_the_reading(tmp_path):
    import time
    contents = b"BT /F1 6 Tf " + b" ".join(b"1 0 0 1 20 %d Tm (%s) Tj" % (780 - 7 * n, b" ".join([b"word"] * 40)) for n in range(100)) + b" ET"
    places = b" ".join(b"20 %d 500 %d 20 %d 500 %d" % (786 - 7 * n, 786 - 7 * n, 780 - 7 * n, 780 - 7 * n) for n in range(100)) * 20
    marks = [b"<</Type/Annot/Subtype/Highlight/Rect[20 80 500 790]/QuadPoints[" + places + b"]>>"] * 60
    start = time.monotonic()
    root, _ = m.fb2_source(annotated(tmp_path / "a.pdf", marks, contents))
    assert time.monotonic() - start < 20 and "word word" in " ".join(paragraphs(root))
