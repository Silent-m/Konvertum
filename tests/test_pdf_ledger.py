"""Statements and bills in PDF files: every entry keeps its own row, and each amount its column. All names and numbers are made up."""
import re
import zlib
from types import SimpleNamespace

import pytest

pytest.importorskip("pypdfium2")
pytest.importorskip("reportlab.pdfgen.canvas")

from docx.oxml.ns import qn  # noqa: E402

import pdf_look  # noqa: E402
from pdf_to_fb2 import PdfReader, SimpleFont  # noqa: E402
from test_pdf_look import convert, draw, picture, sentence, texts, write  # noqa: E402

PAPER = 595, 842
ENTRIES = [("02/03", "Salary of the theatre", None, "1 250,00"), ("04/03", "Card baker", "3,20", None), ("04/03", "Card baker", "4,10", None),
           ("07/03", "Card bookshop\nOrder 5512 of 28/02\nTwo novels", "31,90", None), ("09/03", "Card baker", "3,20", None),
           ("12/03", "Cheque 000017", "120,00", None), ("15/03", "Refund of the railway", None, "18,40")]


def right(c, x, y, text, size=7):
    c.setFont("Helvetica", size)
    c.drawRightString(x, y, text)


def entries(c, top, rows):
    for x, name in ((120, "Date"), (150, "Details")):
        write(c, x, top, name, 7)
    right(c, 490, top, "Paid out"), right(c, 568, top, "Paid in")
    y = top - 14
    for date, words, out, into in rows:
        write(c, 120, y, date, 7)
        for n, line in enumerate(words.split("\n")):
            write(c, 150, y - 8 * n, line, 7)
        for x, amount in ((490, out), (568, into)):
            if amount:
                right(c, x, y, amount)
        y -= 8 * words.count("\n") + 12
    return y


def rows_of(table):
    return [[re.sub(r"\s+", " ", cell.text).strip() for cell in row.cells] for row in table.rows]


def wanted(rows):
    return [["Date", "Details", "Paid out", "Paid in"]] + [[d, w.replace("\n", " "), a or "", b or ""] for d, w, a, b in rows]


def ledgers(doc):
    return [t for t in doc.tables if t.rows[0].cells[0].text == "Date"]


def test_each_entry_has_its_row_and_each_amount_its_column(tmp_path):
    def page(c):
        write(c, 120, 780, "Account of the reading club", 12, "Helvetica-Bold")
        entries(c, 740, ENTRIES)
        write(c, 120, 200, sentence(3, 9), 8)
    doc = convert(draw(tmp_path / "a.pdf", [page], PAPER), tmp_path / "a.docx")
    table, = ledgers(doc)
    assert rows_of(table) == wanted(ENTRIES)
    amount = table.cell(2, 2).paragraphs[0]
    assert amount.alignment is not None and amount.alignment.name == "RIGHT"


def test_a_column_that_is_empty_on_a_page_stays(tmp_path):
    only = [entry for entry in ENTRIES if entry[2]]

    def first(c):
        entries(c, 740, ENTRIES)

    def second(c):
        entries(c, 740, only)
    doc = convert(draw(tmp_path / "a.pdf", [first, second], PAPER), tmp_path / "a.docx")
    assert [row for t in ledgers(doc) for row in rows_of(t) if row[0] != "Date"] == wanted(ENTRIES)[1:] + wanted(only)[1:]
    assert all(len(t.columns) == 4 for t in ledgers(doc))


def test_a_list_of_accounts_without_names_of_columns(tmp_path):
    accounts = [("Current account", "No 100 200", "on 31/03", "+12,40"), ("Savings", "No 100 201", "on 31/03", "+2 300,00"),
                ("Holiday fund", "No 100 202", "on 31/03", "-15,00")]

    def page(c):
        write(c, 60, 780, "The club at a glance", 12, "Helvetica-Bold")
        for n, (name, number, day, amount) in enumerate(accounts):
            write(c, 60, 740 - 11 * n, name, 7), write(c, 200, 740 - 11 * n, number, 7), write(c, 340, 740 - 11 * n, day, 7)
            right(c, 500, 740 - 11 * n, amount)
        write(c, 60, 600, sentence(5, 9), 8)
    doc = convert(draw(tmp_path / "a.pdf", [page], PAPER), tmp_path / "a.docx")
    assert [tuple(row) for row in rows_of(doc.tables[0])] == accounts


def test_names_of_several_lines_do_not_join_two_amounts(tmp_path):
    def page(c):
        for x, one, two in ((60, "", "Day"), (110, "", "Kind of help"), (330, "amount", "paid"), (380, "base of", "the refund"), (470, "amount", "given")):
            write(c, x, 740, one, 7), write(c, x, 731, two, 7)
        for n in range(5):
            y = 710 - 12 * n
            write(c, 60, y, f"0{n + 1}/03", 7), write(c, 110, y, sentence(n, 3), 7)
            right(c, 356, y, f"{20 + n},50"), right(c, 410, y, f"{10 + n},25"), right(c, 495, y, f"{5 + n},10")
    doc = convert(draw(tmp_path / "a.pdf", [page], PAPER), tmp_path / "a.docx")
    words = [p.text for t in doc.tables for row in t.rows for cell in row.cells for p in cell.paragraphs] + texts(doc)
    assert not any(re.search(r"\d,50\s*\d+,25", text) for text in words)
    assert all(any(f"{20 + n},50" in text for text in words) for n in range(5))


def letter(c):
    for n, line in enumerate(("Reading club", "4 Mill Lane", "Monday 9-12", "Tuesday 14-17", "Telephone 555 0100", "Your contact: A. Reader")):
        write(c, 40, 790 - 12 * n, line, 8)
    for n, line in enumerate(("B. Example", "Flat 2", "17 Harbour Street", "Smalltown")):
        write(c, 330, 766 - 14 * n, line, 11)
    for y in range(600, 400, -12):
        write(c, 40, y, sentence(y, 16), 9)


def test_sender_and_address_stand_side_by_side(tmp_path):
    doc = convert(draw(tmp_path / "a.pdf", [letter], PAPER), tmp_path / "a.docx")
    table = doc.tables[0]
    left, address = ([p.text for p in cell.paragraphs if p.text.strip()] for cell in table.rows[0].cells)
    assert left == ["Reading club", "4 Mill Lane", "Monday 9-12", "Tuesday 14-17", "Telephone 555 0100", "Your contact: A. Reader"]
    assert address == ["B. Example", "Flat 2", "17 Harbour Street", "Smalltown"]


@pytest.mark.parametrize("kind", ["docx", "odt", "rtf"])
def test_coloured_bars_in_the_margin_stay_there(tmp_path, kind):
    def page(c):
        picture(c, 4, 300, 10, 200, "red"), picture(c, 581, 400, 10, 200, "blue")
        entries(c, 740, ENTRIES * 4)
    out = convert(draw(tmp_path / "a.pdf", [page], PAPER), tmp_path / ("a." + kind))
    if kind != "docx":
        assert out.stat().st_size > 2000
        return
    table, = ledgers(out)
    assert rows_of(table) == wanted(ENTRIES * 4)
    assert not out.element.body.findall(".//" + qn("w:drawing"))
    header = out.sections[0].header if not out.sections[0].different_first_page_header_footer else out.sections[0].first_page_header
    assert len(header._element.findall(".//" + qn("wp:anchor"))) == 2


@pytest.mark.parametrize("kind, place", [("odt", r'table-properties fo:margin-left="2\.\d+cm"'), ("rtf", r"\\trleft1[0-9]{3}\b")])
def test_a_table_keeps_its_distance_from_the_margin(tmp_path, kind, place):
    import zipfile

    def page(c):
        for y in range(790, 740, -12):
            write(c, 40, y, sentence(y, 17), 9)
        entries(c, 700, ENTRIES)
    out = convert(draw(tmp_path / "a.pdf", [page], PAPER), tmp_path / ("a." + kind))
    if kind == "odt":
        with zipfile.ZipFile(out) as z:
            text = z.read("content.xml").decode("utf-8")
    else:
        text = out.read_text(encoding="latin-1")
    assert re.search(place, text)


def drawn_font_pdf(path, lines, glyphs, known):
    """A PDF file whose letters are small drawings (a font of type 3 without a name). lines: [(x, y, text)]; glyphs: letter -> drawing;
    known: the letters of which the file says what they are."""
    used = sorted({a for _, _, text in lines for a in text})
    content = "\n".join(f"BT /F1 10 Tf {x} {y} Td <{text.encode('latin-1').hex()}> Tj ET" for x, y, text in lines)
    chars = "".join(f"<{ord(a):02x}> <{ord(a):04x}>\n" for a in used if a in known)
    cmap = f"begincmap\n1 begincodespacerange <00> <ff> endcodespacerange\n{chars.count(chr(10))} beginbfchar\n{chars}endbfchar\nendcmap"
    objects = ["<</Type/Catalog/Pages 2 0 R>>", "<</Type/Pages/Kids[3 0 R]/Count 1>>",
               "<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>", content]
    first = 7
    procs = " ".join(f"/g{ord(a)} {first + n} 0 R" for n, a in enumerate(used))
    differences = " ".join(f"{ord(a)} /g{ord(a)}" for a in used)
    low, high = ord(used[0]), ord(used[-1])
    widths = " ".join("600" if chr(k) in used else "0" for k in range(low, high + 1))
    objects.append(f"<</Type/Font/Subtype/Type3/FontBBox[0 0 600 800]/FontMatrix[.001 0 0 .001 0 0]/FirstChar {low}/LastChar {high}/Widths[{widths}]"
                   f"/CharProcs<<{procs}>>/Encoding<</Type/Encoding/Differences[{differences}]>>/ToUnicode 6 0 R/Resources<<>>>>")
    objects.append(cmap)
    objects += [f"600 0 0 0 600 800 d1 {glyphs(a)}" for a in used]
    out, places = b"%PDF-1.4\n", []
    for n, text in enumerate(objects, 1):
        places.append(len(out))
        data = text.encode("latin-1")
        if not text.startswith("<<"):
            data = zlib.compress(data)
            data = f"<</Length {len(data)}/Filter/FlateDecode>>stream\n".encode() + data + b"\nendstream"
        out += f"{n} 0 obj\n".encode() + data + b"\nendobj\n"
    at = len(out)
    out += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode() + b"".join(f"{p:010d} 00000 n \n".encode() for p in places)
    path.write_bytes(out + f"trailer<</Size {len(objects) + 1}/Root 1 0 R>>\nstartxref\n{at}\n%%EOF".encode())
    return path


def stroke(a):
    """A simple shape for a letter, another one for each."""
    if not a.strip():
        return "0 0 0 0 re f"
    k = ord(a) % 32
    return f"60 0 90 700 re {150 + 12 * k} {20 * k} 90 {100 + 10 * k} re f"


def test_spaces_that_are_drawn_are_spaces(tmp_path):
    letters = set("abcdefghijklmnopqrstuvwxyz")
    lines = [(60, 760 - 14 * n, sentence(n, 8).lower().rstrip(".")) for n in range(12)]
    doc = convert(drawn_font_pdf(tmp_path / "a.pdf", lines, stroke, letters), tmp_path / "a.docx")
    text = " ".join(texts(doc))
    assert "\ufffd" not in text and not doc.element.body.findall(".//" + qn("w:drawing"))
    assert lines[0][2] in text and lines[5][2] in text


def test_a_bar_code_of_a_font_without_a_name_is_a_picture(tmp_path):
    codes = "\xf0\xf3\xf6\xf2\xf1\xf5\xf8\xf4\xf0\xf6"

    def glyph(a):
        if a in codes:
            k = ord(a) - 0xf0
            return f"0 0 60 800 re {120 + 20 * (k % 4)} 0 {40 + 10 * (k % 3)} 800 re 300 0 90 800 re {450 + 10 * (k % 5)} 0 50 800 re f"
        return stroke(a)
    lines = [(60, 760 - 14 * n, sentence(n, 8).lower().rstrip(".")) for n in range(6)] + [(200, 600, codes)]
    doc = convert(drawn_font_pdf(tmp_path / "a.pdf", lines, glyph, set("abcdefghijklmnopqrstuvwxyz ") | set(codes)), tmp_path / "a.docx")
    assert not any(a in codes for a in "".join(texts(doc)))
    assert len(doc.element.body.findall(".//" + qn("w:drawing"))) == 1


def test_joined_letters_of_a_slanted_font_do_not_cut_the_word():
    font = SimpleFont("Roman-Italic", False, True, False, False)
    font.steps_of.update({letter: [0.28] * 9 for letter in "i"}, **{letter: [0.5] * 9 for letter in "aeldn"})
    run, x = [], 100.0
    for letter in "ield":
        wide = 7.1 if letter == "i" else 5.2  # the sign "fi", of which the "f" ends the run before
        run.append((letter, x, x + wide, 700.0))
        x += 6.6 if letter == "i" else 5.0
    assert [w.text for w in PdfReader.split_run(run, font, 10)] != ["ield"]
    font.pairs = {run[0][1:]}
    assert [w.text for w in PdfReader.split_run(run, font, 10)] == ["ield"]


def test_a_dot_before_the_dots_of_the_contents(tmp_path):
    def page(c):
        write(c, 72, 780, "Contents", 14, "Helvetica-Bold")
        for n, name in enumerate(("The lamps (Miller et al. (2014)).", "The wires", "The glass")):
            x = 72
            for part in name.split() + ["."] * 3 + [str(n + 11)]:
                write(c, x, 740 - 16 * n, part, 10)
                x += c.stringWidth(part, "Helvetica", 10) + 2.8
    doc = convert(draw(tmp_path / "a.pdf", [page], PAPER), tmp_path / "a.docx")
    text = re.sub(r"\s+", "", "".join(texts(doc)))
    assert "(Milleretal.(2014))" in text and "11" in text


@pytest.mark.parametrize("left, right, apart", [
    (["Lamps and their light", "Wires"], ["5", "14"], False),
    (["Foreword", "Preface"], ["iii", "v"], False),
    (["E = mc", "dm + dn"], ["(2.1.3)"], False),
    (["i = 1"], ["i < j"], False),
    (["309", "310"], ["The first line", "and the second"], True),
    (["Invoice number", "Date"], ["551200", "12/03/2026"], True)])
def test_page_numbers_and_formulas_are_no_blocks(left, right, apart):
    def side(lines):
        return [SimpleNamespace(kind="line", words=[SimpleNamespace(text=w) for w in line.split()]) for line in lines]
    assert pdf_look.are_blocks(side(left), side(right)) == apart
