"""Reading PDF files: tables with and without lines, letters and forms, formulas inside a line, letters in disguise."""
import math
import re
import sys
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from tests.test_pdf_reading import drawn, paragraphs, raw_pdf, text  # noqa: E402

pytest.importorskip("pypdfium2")
SYMBOL = b"/Font<</F1 4 0 R/F2 <</Type/Font/Subtype/Type1/BaseFont/Symbol>>/F3 <</Type/Font/Subtype/Type1/BaseFont/Times-Italic>>>>"


def lines(page, words, x, y, size=11, width=70, step=13.5):
    """Text set in lines of at most width letters; gives the height under it."""
    page.setFont("Helvetica", size)
    line = ""
    for word in words.split() + [None]:
        if word is None or len(line) + len(word) > width:
            page.drawString(x, y, line.strip())
            y, line = y - step, ""
        line += " " + (word or "")
    return y


def tables(root):
    return [[["".join(cell.itertext()).strip() for cell in row] for row in table.iter("{*}tr")] for table in root.iter("{*}table")]


ROWS = [["Station", "Winter", "Summer", "Mean"], ["Hill", "-3.5", "17.2", "6.9"], ["Harbour", "1.4", "19.8", "10.7"],
        ["Meadow", "-0.8", "21.0", "10.1"], ["Lake", "0.3", "18.6", "9.5"]]


def test_a_table_without_lines(tmp_path):
    def page(p):
        y = lines(p, text(1), 60, 780)
        for row in ROWS:
            y -= 14
            for cell, x in zip(row, (60, 200, 300, 400)):
                p.drawString(x, y, cell)
        lines(p, text(2), 60, y - 40)
    root = m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]
    assert tables(root) == [ROWS]
    assert text(1) in paragraphs(root) and text(2) in paragraphs(root)


def test_two_columns_of_words_are_no_table(tmp_path):
    def page(p):
        y = lines(p, text(3), 60, 780)
        for n in range(8):
            y -= 14
            p.drawString(60, y, f"The first part of remark {n} goes on")
            p.drawString(330, y, f"while the second part {n} is not short")
    assert tables(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]) == []


def test_a_table_printed_sideways(tmp_path):
    def page(p):
        p.translate(595, 0)
        p.rotate(90)
        y = 500
        for n in range(12):
            row = ROWS[0] if n == 0 else [f"Place {n}", f"{n}.25", f"{n + 9}.75", f"{n + 4}.5"]
            for cell, x in zip(row, (80, 250, 400, 550)):
                p.drawString(x, y, cell)
            p.drawString(700, y, f"with {n + 20} days")
            y -= 20
    root, warnings = m.fb2_source(drawn(tmp_path / "t.pdf", [lambda p: lines(p, text(1), 60, 780), page]))
    found = tables(root)
    assert len(found) == 1 and found[0][3][:4] == ["Place 3", "3.25", "12.75", "7.5"]
    assert not any("sideways" in w for w in warnings)


def test_a_table_of_framed_cells(tmp_path):
    """Every cell has a frame of its own, one cell is as high as two rows."""
    def page(p):
        lines(p, text(1), 60, 780)
        for x, y, w, h, words in ((60, 600, 150, 24, "From"), (210, 600, 100, 24, "Hour"), (310, 600, 120, 24, "Train"),
                                  (60, 576, 150, 24, "Old Town"), (210, 576, 100, 24, "8:15"),
                                  (60, 552, 150, 24, "New Bridge"), (210, 552, 100, 24, "9:40"), (310, 552, 120, 48, "Local 12")):
            frame = p.beginPath()
            frame.moveTo(x, y)
            for a, b in ((x + w, y), (x + w, y + h), (x, y + h), (x, y)):
                frame.lineTo(a, b)
                frame.curveTo(a, b, a, b, a, b)  # corners rounded by nothing, as some programs write them
            p.drawPath(frame)
            p.drawString(x + 8, y + h / 2 - 4, words)
    found = tables(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0])
    assert [[cell for cell in row if cell] for row in found[0]] == [["From", "Hour", "Train"], ["Old Town", "8:15", "Local 12"], ["New Bridge", "9:40"]]


def test_a_note_in_the_frame_of_a_table_stays_text(tmp_path):
    def page(p):
        y = lines(p, text(1), 60, 780) - 20
        p.line(60, y, 460, y)
        for name, price in (("Bread", "2,40"), ("Honey", "7,15"), ("Together", "9,55")):
            p.drawString(66, y - 14, name)
            p.drawRightString(450, y - 14, price)
            y -= 20
            p.line(60, y, 460, y)
        lines(p, "Prices of the market in the old town, seen on a day in May, for one person and one week.", 66, y - 14, 9, 80, 11)
        p.line(60, y - 34, 460, y - 34)
    root = m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]
    assert tables(root) == [[["Bread", "2,40"], ["Honey", "7,15"], ["Together", "9,55"]]]
    assert any(p.startswith("Prices of the market") and p.endswith("one week.") for p in paragraphs(root))


def test_blocks_side_by_side_are_read_one_after_the_other(tmp_path):
    def page(p):
        lines(p, "The Office of Rivers and Lakes answers letters on every working day of the week", 60, 780, 10, 26, 12)
        lines(p, "To the Friends of the Lighthouse, Harbour Street 5, upper floor, Northern Bay", 330, 771, 10, 30, 14)
        lines(p, text(4), 60, 640)
    found = " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]))
    assert "The Office of Rivers and Lakes answers letters on every working day of the week" in found
    assert "To the Friends of the Lighthouse, Harbour Street 5, upper floor, Northern Bay" in found


def test_text_and_pictures_inside_one_large_frame(tmp_path):
    def page(p):
        p.rect(40, 300, 515, 510)
        y = 780
        for n in range(5):
            y = lines(p, text(n), 100, y, 11, 60) - 20
            p.setFillColorRGB(0.8, 0, 0.4)
            p.circle(65, y + 40, 14, fill=1)
            p.setFillColorRGB(0, 0, 0)
    found = paragraphs(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0])
    assert [n for n in range(5) if text(n) not in found] == []


def formula(root):
    """The first paragraph with <sub> as _{} and <sup> as ^{}."""
    out = ""
    for p in root.find("{*}body").iter("{*}p"):
        def go(e):
            mark = {"sub": "_{%s}", "sup": "^{%s}"}.get(e.tag.split("}")[1], "%s")
            return mark % ((e.text or "") + "".join(go(c) + (c.tail or "") for c in e))
        out += go(p)
    return out


def test_indices_and_powers_stay_text(tmp_path):
    """Index and power stand above each other at one letter; the Greek letter is pushed over to look italic."""
    words = b"/F1 11 Tf 1 0 0 1 50 700 Tm (The radar measured the value ) Tj "
    signs = (b"/F2 11 Tf 1 0 .2 1 200 700 Tm (s) Tj /F1 7 Tf 1 0 0 1 207 704.5 Tm (0) Tj /F3 7 Tf 1 0 0 1 207 697 Tm (pq) Tj "
             b"/F1 11 Tf 1 0 0 1 218 700 Tm (of the field at 25) Tj /F2 7 Tf 1 0 0 1 306 704 Tm (\\260) Tj /F1 11 Tf 1 0 0 1 310 700 Tm (C.) Tj ")
    root = m.fb2_source(raw_pdf(tmp_path / "f.pdf", b"BT " + words + signs + b"ET", SYMBOL))[0]
    assert formula(root) == "The radar measured the value σ_{pq}^{0} of the field at 25 °C."


def test_accents_and_strokes_over_signs(tmp_path):
    marks = (b"/F1 11 Tf 1 0 0 1 50 700 Tm (The mean ) Tj /F3 11 Tf 1 0 0 1 101 700 Tm (x) Tj /F1 11 Tf 1 0 0 1 101 700.5 Tm (\\257) Tj "
             b"1 0 0 1 112 700 Tm (is known.) Tj ")
    root = m.fb2_source(raw_pdf(tmp_path / "f.pdf", b"BT " + marks + b"ET", b"/Font<</F1 <</Type/Font/Subtype/Type1/BaseFont/"
                                b"Helvetica/Encoding/WinAnsiEncoding>>/F3 <</Type/Font/Subtype/Type1/BaseFont/Times-Italic>>>>"))[0]
    assert "The mean x̄ is known." in " ".join(paragraphs(root))


def test_an_index_of_an_index_becomes_a_picture(tmp_path):
    words = (b"/F1 11 Tf 1 0 0 1 50 700 Tm (Here the exponent ) Tj /F2 11 Tf 1 0 0 1 145 700 Tm (e) Tj /F2 7.5 Tf 1 0 0 1 150 704 Tm (a) Tj "
             b"/F2 5 Tf 1 0 0 1 155 702.5 Tm (b) Tj /F1 11 Tf 1 0 0 1 162 700 Tm (stands in the line.) Tj ")
    root = m.fb2_source(raw_pdf(tmp_path / "f.pdf", b"BT " + words + b"ET", SYMBOL))[0]
    line = next(p for p in root.iter("{*}p") if "exponent" in "".join(p.itertext()))
    assert len(line.findall("{*}image")) == 1 and "".join(line.itertext()).split() == "Here the exponent stands in the line.".split()


def test_text_cut_off_from_view_is_left_out(tmp_path):
    def page(p):
        lines(p, text(1), 60, 780)
        p.saveState()
        window = p.beginPath()
        window.rect(60, 300, 200, 40)
        p.clipPath(window, stroke=0)
        p.drawString(62, 310, "Seen by everybody")
        p.drawString(62, 500, "Never seen on the page")
        p.restoreState()
    found = " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]))
    assert "Seen by everybody" in found and "Never seen" not in found


@pytest.mark.parametrize("left, right, whole", [("a health", "related question", "health-related"), ("an impor", "tant question", "important")])
def test_a_hyphen_of_the_word_itself_stays(tmp_path, left, right, whole):
    def page(p):
        p.setFont("Helvetica", 11)
        for n, line in enumerate(("Our health is the first subject of this long page and", f"it is without any doubt for all of us {left}-",
                                  f"{right} that every reader of the book may ask here", "and the answer is given in the next chapter.")):
            p.drawString(60, 780 - 14 * n, line)
    assert whole in " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]))


@pytest.mark.parametrize("sign", "€βΣ∂≤+")
def test_signs_are_told_by_their_shape(sign):
    import reportlab
    from PIL import Image, ImageDraw, ImageFont

    from sign_shapes import closest
    font = ImageFont.truetype(str(Path(reportlab.__file__).parent / "fonts" / "Vera.ttf"), 60)
    if font.getmask(sign).getbbox() == font.getmask("\uffff").getbbox():
        pytest.skip("not in this font")
    image = Image.new("L", (120, 120), 255)
    ImageDraw.Draw(image).text((30, 80), sign, font=font, fill=0, anchor="ls")
    assert sign in [found for _, found in closest(image, 60, 80)[:3]]


def test_names_of_files_are_no_titles(tmp_path):
    def page(p):
        p.setTitle("JOB_4711_out")
        p.setAuthor("Registered to: OFFICE 7")
        lines(p, text(1), 60, 780)
    root = m.fb2_source(drawn(tmp_path / "letter.pdf", [page]))[0]
    assert "4711" not in "".join(root.find(".//{*}title-info").itertext())
    assert "OFFICE" not in "".join(root.find(".//{*}title-info").itertext())


def test_the_line_under_a_table_is_no_fraction_bar(tmp_path):
    def page(p):
        y = lines(p, text(1), 60, 780) - 30
        p.setFont("Helvetica", 9)
        for row in ROWS + [["Shore", "0.84", "0.95", "0.91"]]:
            p.line(60, y + 10, 500, y + 10)
            for cell, x in zip(row, (62, 200, 300, 400)):
                p.setFont("Helvetica", 9)
                p.drawString(x, y, cell)
            y -= 13
        for x0, x1 in ((60, 102), (102, 298), (298, 398), (398, 500)):  # the last line is drawn in pieces
            p.line(x0, y + 10, x1, y + 10)
        p.setFont("Symbol", 9)
        p.drawString(62, y, "β")
        p.setFont("Helvetica", 9)
        p.drawString(70, y, "height")
        lines(p, text(2), 60, y - 40)
    root = m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]
    assert tables(root)[0][:6] == ROWS + [["Shore", "0.84", "0.95", "0.91"]]
    assert not list(root.iter("{*}image"))


def test_the_next_block_begins_a_new_paragraph(tmp_path):
    def page(p):
        for n in range(4):
            p.drawString(50, 780 - 13 * n, f"Sender line {n} of the letter")
            p.drawString(330, 776 - 13 * n, f"Reader line {n} of the letter")
        lines(p, text(1), 50, 690)
    found = paragraphs(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0])
    assert any(q.startswith("Reader line 0") for q in found)


def grid(p, rows, places, y, step=14, size=9):
    """Rows of cells set at the places of the columns; gives the height under them."""
    p.setFont("Helvetica", size)
    for row in rows:
        for cell, x in zip(row, places):
            if cell:
                p.drawString(x, y, cell)
        y -= step
    return y


def test_a_cell_beside_several_rows_is_joined_downwards(tmp_path):
    def page(p):
        y = lines(p, text(1), 60, 780) - 20
        p.line(60, y + 11, 420, y + 11)
        y = grid(p, [["Place", "Test", "Winter", "Summer"]], (62, 160, 260, 340), y)
        for name in ("Hill", "Lake"):
            p.line(60, y + 11, 420, y + 11)
            y = grid(p, [["", "first", "1.5", "17.2"], [name, "second", "2.5", "18.2"], ["", "third", "3.5", "19.2"]], (62, 160, 260, 340), y)
        p.line(60, y + 11, 420, y + 11)
        lines(p, text(2), 60, y - 30)
    root = m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]
    found = tables(root)[0]
    assert found[1] == ["Hill", "first", "1.5", "17.2"] and found[2] == ["second", "2.5", "18.2"] and found[4][0] == "Lake"
    assert [cell.get("rowspan") for cell in root.iter("{*}td") if cell.get("rowspan")] == ["3", "3"]


def test_the_set_in_lines_of_a_cell_stay_in_its_row(tmp_path):
    def page(p):
        y = lines(p, text(1), 60, 780) - 20
        p.line(60, y + 11, 480, y + 11)
        y = grid(p, [["Sign", "Meaning", "Range"]], (62, 160, 400), y, 15)
        p.line(60, y + 11, 480, y + 11)
        for n in range(5):
            y = grid(p, [[f"sign {n}", f"the first words about value {n}", f"[0,{n + 1}]"], ["", "   and what follows them", ""]], (62, 160, 400), y, 15)
        p.line(60, y + 11, 480, y + 11)
        lines(p, text(2), 60, y - 30)
    found = tables(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0])[0]
    assert len(found) == 6 and found[2] == ["sign 1", "the first words about value 1 and what follows them", "[0,2]"]


@pytest.mark.parametrize("left, right, whole", [("high", "frequency", "high-frequency"), ("DNA", "binding", "DNA-binding"),
                                                ("more", "over", "moreover"), ("twenty", "eight", "twenty-eight")])
def test_two_words_at_a_hyphen_stay_two(tmp_path, left, right, whole):
    def page(p):
        p.setFont("Helvetica", 11)
        for n, line in enumerate(("The frequency of the waves is high and the binding is weak in", f"this case, and over all the years we have seen the {left}-",
                                  f"{right} part of the signal in more than half of the cases that", "were studied for the book and for the report of the school.")):
            p.drawString(60, 780 - 14 * n, line)
    assert whole in " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]))


def test_the_words_in_a_diagram_are_no_table(tmp_path):
    def page(p):
        y = lines(p, text(1), 60, 780) - 30
        for n in range(4):
            for k, x in enumerate((100, 220, 340)):
                p.setFont("Helvetica", 9)
                p.drawString(x, y - 40 * n, f"part {n}{k}")
                p.bezier(x, y - 40 * n - 5, x + 30, y - 40 * n - 25, x + 60, y - 40 * n + 15, x + 100, y - 40 * n - 8)
        lines(p, text(2), 60, y - 200)
    root = m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0]
    assert tables(root) == [] and text(1) in paragraphs(root) and text(2) in paragraphs(root)


def test_a_sentence_goes_on_under_a_picture(tmp_path):
    from PIL import Image
    from reportlab.lib.utils import ImageReader
    above = ["Nobody in the village could say when the old mill by the river was built,", "but everybody knew the miller and his three sons, who had worked there",
             "since the days when the first half of this long sentence was written and"]
    under = ["its second half was written much later, under the picture and its caption,", "by a reader who had found the first half in a book of the village school.",
             "The reader was pleased with it."]

    def page(p):
        y = grid(p, [[line] for line in above], (60,), 780, 14, 11)
        p.drawImage(ImageReader(Image.linear_gradient("L").convert("RGB")), 150, y - 90, 200, 80)
        p.drawString(60, y - 110, "Figure 3. A grey picture.")
        grid(p, [[line] for line in under], (60,), y - 140, 14, 11)
    found = paragraphs(m.fb2_source(drawn(tmp_path / "t.pdf", [page]))[0])
    assert " ".join(above + under) in found and "Figure 3. A grey picture." in found


def leaning(degrees, x, y, words):
    """A line of text turned by so many degrees, as a piece of a page."""
    turn = math.radians(degrees)
    return b"BT /F1 11 Tf %.5f %.5f %.5f %.5f %d %d Tm (%s) Tj ET\n" % (
        math.cos(turn), math.sin(turn), -math.sin(turn), math.cos(turn), x, y, words)


def test_lines_that_lean_are_read(tmp_path):
    src = raw_pdf(tmp_path / "lean.pdf", b"BT /F1 11 Tf 72 740 Td (A straight line of ordinary words.) Tj ET\n" +
                  leaning(5, 72, 640, b"This line climbs by five degrees.") +
                  leaning(-5, 72, 500, b"This line falls by five degrees.") +
                  leaning(20, 72, 300, b"This line climbs by twenty degrees."), b"/Font<</F1 4 0 R>>")
    root, warnings = m.fb2_source(src)
    assert paragraphs(root) == ["A straight line of ordinary words.", "This line climbs by five degrees.",
                                "This line falls by five degrees.", "This line climbs by twenty degrees."]
    assert not any("sideways" in w for w in warnings)


def test_a_page_that_leans_as_a_whole(tmp_path):
    turn = math.radians(2)
    rows = [b"The first paragraph of a page that was put", b"a little askew into its file, as scanned pages",
            b"often are, and that is read all the same.", b"   A second paragraph begins here and goes on",
            b"for three lines, so that the lines must be", b"joined again in the right order."]
    text_lines = b"".join(b"BT /F1 11 Tf %d %d Td (%s) Tj ET\n" % (72, 700 - 30 * n, row) for n, row in enumerate(rows))
    src = raw_pdf(tmp_path / "askew.pdf", b"q %.5f %.5f %.5f %.5f 20 -10 cm\n" % (
        math.cos(turn), math.sin(turn), -math.sin(turn), math.cos(turn)) + text_lines + b"Q\n", b"/Font<</F1 4 0 R>>")
    said = " ".join(paragraphs(m.fb2_source(src)[0]))
    assert "put a little askew into its file, as scanned pages often are, and that is read all the same." in said
    assert "begins here and goes on for three lines, so that the lines must be joined again in the right order." in said


def test_a_page_of_very_many_short_lines_is_read_quickly(tmp_path):
    import pdf_to_fb2
    count = 12000
    contents = b"".join(b"BT /F1 2.1 Tf 50 %.2f Td (ab) Tj 30 0 Td (cd) Tj ET\n" % (10 + n * 0.6) for n in range(count))
    src = raw_pdf(tmp_path / "many.pdf", contents, b"/Font<</F1 4 0 R>>")
    src.write_bytes(src.read_bytes().replace(b"/MediaBox[0 0 612 792]", b"/MediaBox[0 0 612 7400]"))
    reader = pdf_to_fb2.PdfReader("many.pdf", src.read_bytes())
    begin = time.monotonic()
    reader.read_page(0)
    assert time.monotonic() - begin < 20  # it took minutes when every word was compared with every line
    found = [i for i in reader.pages[0].items if isinstance(i, pdf_to_fb2.Line)]
    assert len(found) > 0.9 * count and all(line.text.split() == ["ab", "cd"] for line in found)


def test_a_raised_sign_in_a_very_long_line(tmp_path):
    contents = b"".join(b"BT /F1 10 Tf %d 300 Td (x) Tj ET BT /F1 6 Tf %d 304 Td (%d) Tj ET\n" % (20 + n * 14, 26 + n * 14, n % 10)
                        for n in range(40))
    root, _ = m.fb2_source(raw_pdf(tmp_path / "powers.pdf", contents, b"/Font<</F1 4 0 R>>"))
    assert len(root.findall(".//{*}sup")) == 40


def test_words_of_other_languages_are_known_as_words():
    from collections import Counter

    from pdf_to_fb2 import like_words
    polish = ("Stary latarnik mieszkał na małej wyspie daleko od brzegu i każdego wieczoru zapalał wielkie światło dla statków, "
              "które płynęły przez ciemne morze do portu. Rano schodził po krętych schodach, karmił mewy okruchami chleba i "
              "zapisywał w grubym zeszycie pogodę, kierunek wiatru oraz nazwy łodzi widzianych na horyzoncie. Zimą burze "
              "trwały długo, fale uderzały o skały, a wiatr gwizdał w szczelinach starych okien wieży. Wtedy siadał przy "
              "piecu, czytał listy od córki z miasta i odpowiadał na nie powoli, starannym pismem.")
    greek = ("Ο γέρος φαροφύλακας ζούσε σε ένα μικρό νησί μακριά από την ακτή και κάθε βράδυ άναβε το μεγάλο φως για τα πλοία "
             "που περνούσαν τη σκοτεινή θάλασσα προς το λιμάνι. Το πρωί κατέβαινε τη στριφογυριστή σκάλα, τάιζε τους γλάρους "
             "με ψίχουλα και έγραφε σε ένα χοντρό τετράδιο τον καιρό, την κατεύθυνση του ανέμου και τα ονόματα των σκαφών "
             "στον ορίζοντα. Τον χειμώνα οι καταιγίδες κρατούσαν πολύ, τα κύματα χτυπούσαν τους βράχους και ο άνεμος "
             "σφύριζε στις χαραμάδες των παλιών παραθύρων.")
    for words in (polish, greek):
        counted = Counter(re.findall(r"[^\W\d_]+", (words * 4).lower()))
        assert like_words(counted)
        moved = Counter({"".join(chr(ord(c) + 30) for c in word): times for word, times in counted.items()})
        assert not like_words(moved)  # the same letters under wrong numbers
    assert not like_words(Counter({"brzdk": 90, "grmpf": 90, "tszcz": 90}))


def test_more_links_or_drawn_parts_than_are_read_get_a_message(tmp_path, monkeypatch):
    import pdf_to_fb2

    def draw(page):
        for n in range(6):
            page.drawString(72, 700 - 20 * n, f"address{n}")
            page.linkURL(f"https://example.org/{n}", (70, 698 - 20 * n, 130, 710 - 20 * n))
            page.rect(300, 700 - 20 * n, 40, 10)
    src = drawn(tmp_path / "links.pdf", [draw])
    reader = pdf_to_fb2.PdfReader("links.pdf", src.read_bytes())
    body, _, _, warnings = reader.read()
    assert len(body.findall(".//{*}a")) == 6 and not any("too many" in w for w in warnings)
    monkeypatch.setattr(pdf_to_fb2, "MAX_PAGE_LINKS", 3)
    monkeypatch.setattr(pdf_to_fb2, "MAX_PAGE_OBJECTS", 4)
    body, _, _, warnings = pdf_to_fb2.PdfReader("links.pdf", src.read_bytes()).read()
    assert len(body.findall(".//{*}a")) == 3
    assert any("too many links" in w and w.endswith(": 1.") for w in warnings)
    assert any("too many drawn parts" in w and w.endswith(": 1.") for w in warnings)
