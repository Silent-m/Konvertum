"""Reading PDF files: narrow columns, tables over several pages, lists of literature, notes at the end, poems in prose."""
import re
import sys
import time
from collections import Counter
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from tests.test_pdf_layouts import lines, tables  # noqa: E402
from tests.test_pdf_reading import drawn, paragraphs, text  # noqa: E402

pytest.importorskip("pypdfium2")


def read(tmp_path, *pages):
    return m.fb2_source(drawn(tmp_path / "t.pdf", pages))


def columns(count, parts, title=""):
    """A page that draws the paragraphs in columns one after the other."""
    def page(p):
        width = (595 - 80 - 14 * (count - 1)) / count
        if title:
            p.setFont("Helvetica-Bold", 18)
            p.drawString(40, 790, title)
        x, y, top = 40, 760, 760
        p.setFont("Helvetica", 8)
        for part in parts:
            line, start = "", 9
            for word in part.split() + [None]:
                if word is None or p.stringWidth(line + word, "Helvetica", 8) + start > width:
                    p.drawString(x + start, y, line.strip())
                    y, line, start = y - 10, "", 0
                    if y < 380:
                        x, y = x + width + 14, top
                line += " " + (word or "")
    return page


@pytest.mark.parametrize("count", [3, 4])
def test_narrow_columns_are_read_one_after_the_other(tmp_path, count):
    parts = [text(n, 45) for n in range(1, 11 if count == 3 else 9)]
    root = read(tmp_path, columns(count, parts, "News of the quiet harbour"))[0]
    found = [p for p in paragraphs(root) if p.startswith("Paragraph")]
    assert found == parts
    assert not list(root.iter("{*}table")) and not list(root.iter("{*}image"))


def test_a_page_with_very_many_columns_does_not_take_long(tmp_path):
    def page(p):
        p.setPageSize((1500, 800))
        p.setFont("Helvetica", 6)
        for row in range(80):
            for k in range(45):
                p.drawString(20 + k * 32, 780 - row * 8, f"abcdef{row * k % 97:02d}")
    start = time.time()
    read(tmp_path, page)
    assert time.time() - start < 40


HEAD = ["Station", "Winter", "Summer", "Mean"]


def table_page(first, last, title, foot=""):
    def page(p):
        p.setFont("Helvetica", 10)
        p.drawString(60, 790, title)
        y = 770
        p.line(60, y + 12, 480, y + 12)
        for row in [HEAD] + [[f"Place {n}", f"{n}.25", f"{n + 9}.75", f"{n + 4}.5"] for n in range(first, last)]:
            p.setFont("Helvetica-Bold" if row is HEAD else "Helvetica", 10)
            for cell, x in zip(row, (60, 200, 300, 400)):
                p.drawString(x, y, cell)
            y -= 14
            if row is HEAD:
                p.line(60, y + 10, 480, y + 10)
        p.line(60, y + 10, 480, y + 10)
        if foot:
            lines(p, foot, 60, y - 30)
    return page


def test_a_table_over_three_pages_is_one_table(tmp_path):
    root = read(tmp_path, table_page(1, 49, "Table 1. Warmth at the stations"), table_page(49, 97, "Table 1 (continued)"),
                table_page(97, 110, "Table 1 (continued)", text(5)))[0]
    found = tables(root)
    assert len(found) == 1
    assert [row[0] for row in found[0]] == ["Station"] + [f"Place {n}" for n in range(1, 110)]
    assert text(5) in paragraphs(root)
    assert "continued" not in " ".join(paragraphs(root))


def test_two_tables_one_after_the_other_stay_two(tmp_path):
    root = read(tmp_path, table_page(1, 49, "Table 1. Warmth at the stations"), table_page(1, 30, "Table 2. Warmth in the year after"))[0]
    assert [len(table) for table in tables(root)] == [49, 30]


def marked(p, x, y, words, number, size=11):
    """A line with a raised number at its end."""
    p.setFont("Helvetica", size)
    p.drawString(x, y, words)
    x += p.stringWidth(words, "Helvetica", size)
    p.setFont("Helvetica", 7)
    p.drawString(x, y + 4, str(number))


def test_numbers_in_the_text_lead_to_the_literature(tmp_path):
    def page(p):
        y = 780
        for n in range(1, 13):
            y = lines(p, f"Remark {n} was made by others before us and is found again here [{n}]. " + text(n, 12), 60, y) - 4

    def literature(p):
        p.setFont("Helvetica-Bold", 13)
        p.drawString(60, 780, "References")
        p.setFont("Helvetica", 10)
        for n in range(1, 13):
            p.drawString(60, 770 - 16 * n, f"[{n}] Author {n}. On the boats of harbour {n}. Quiet Press, 19{n + 60}.")
    root = read(tmp_path, page, literature)[0]
    assert len(root.findall("{*}body")) == 1  # a list of literature stays a list
    places = {e.get("id"): " ".join("".join(e.itertext()).split()) for e in root.iter() if e.get("id")}
    links = [("".join(a.itertext()), next(v for k, v in a.attrib.items() if k.endswith("href"))[1:]) for a in root.iter("{*}a")]
    assert [re.sub(r"\D", "", label) for label, _ in links] == [str(n) for n in range(1, 13)]
    for label, goal in links:
        assert f"Author {re.sub(chr(92) + 'D', '', label)}." in places[goal]


def test_notes_at_the_end_of_the_book_become_notes(tmp_path):
    def page(first):
        def draw(p):
            y = 780
            for n in range(first, first + 6):
                y = lines(p, text(n, 40), 60, y)
                marked(p, 60, y, f"Here the teller smiles for the time {n}.", n)
                y -= 30
        return draw

    def notes(p):
        p.setFont("Helvetica-Bold", 16)
        p.drawString(60, 780, "Notes")
        for n in range(1, 13):
            p.setFont("Helvetica", 10)
            p.drawString(60, 765 - 16 * n, f"{n}. The teller of harbour {n} was an old man.")
    root = read(tmp_path, page(1), page(7), notes)[0]
    assert len(root.findall("{*}body")) == 2
    assert [p for p in paragraphs(root, 1) if "teller" in p] == [f"The teller of harbour {n} was an old man." for n in range(1, 13)]
    assert len(list(root.iter("{*}a"))) == 12


def test_numbered_steps_are_not_taken_for_notes(tmp_path):
    def page(p):
        y = lines(p, "The boat is made ready in 3 steps, and 2 people do it. " + text(1), 60, 780) - 6
        for n in range(1, 9):
            p.drawString(60, y, f"{n}. Take rope number {n} and lay it on the deck.")
            y -= 15
    root = read(tmp_path, page)[0]
    assert len(root.findall("{*}body")) == 1 and not list(root.iter("{*}a"))


BRIDGES = ["Made of oak.", "It stood until the flood came.", "A gift of the miller.", "Painted red in spring.", "Nobody crossed there at night.",
           "Sold for a silver coin.", "The longest of all.", "Named after a horse.", "Lost in the great fire."]


def test_digits_of_a_note_mark_written_one_by_one(tmp_path):
    def raised(p, x, y, number):
        p.setFont("Helvetica", 7)
        for digit in str(number):
            p.drawString(x, y + 4, digit)
            x += p.stringWidth(digit, "Helvetica", 7) + 0.001
            p.setFont("Helvetica-Bold" if digit == "0" else "Helvetica", 7)
        return x

    def page(first):
        def draw(p):
            y = lines(p, text(first), 60, 780)
            for n in range(first, first + 3):
                words = f"The bridge {n} was built in one winter"
                p.setFont("Helvetica", 11)
                p.drawString(60, y, words)
                raised(p, 60 + p.stringWidth(words, "Helvetica", 11), y, n)
                y -= 30
            for n in range(first, first + 3):
                x = raised(p, 60, 120 - 14 * (n - first), n)
                p.setFont("Helvetica", 9)
                p.drawString(x + 3, 120 - 14 * (n - first), BRIDGES[n % 9])
        return draw
    root = read(tmp_path, page(8), page(11), page(104))[0]
    assert [p for p in paragraphs(root, 1) if p in BRIDGES] == [BRIDGES[n % 9] for n in (8, 9, 10, 11, 12, 13, 104, 105, 106)]


def test_a_poem_in_a_prose_book_keeps_its_lines(tmp_path):
    poem = ["O river, carry me away", "beyond the quiet hill,", "where every boat of yesterday", "is sailing, sailing still;",
            "and when the lamps are burning low", "and all the streets are dim,", "I hear the songs of long ago", "beyond the river's rim."]

    def page(p):
        y = lines(p, text(1), 60, 780) - 14
        for line in poem:
            p.drawString(120, y, line)
            y -= 13.5
        lines(p, text(2), 60, y - 14)

    def prose(n):
        return lambda p: lines(p, text(n, 200), 60, 780)
    root = read(tmp_path, prose(3), page, prose(4), prose(5))[0]
    whole = ["".join(e.itertext()).strip() for e in root.iter("{*}p", "{*}v")]
    at = whole.index(poem[0])
    assert whole[at:at + 8] == poem
    assert text(1) in whole and text(2) in whole and text(3, 200) in whole


def test_a_caption_does_not_cut_a_paragraph(tmp_path):
    words = text(7, 60).split()

    def first(p):
        y = lines(p, text(1), 60, 780) - 10
        y = lines(p, " ".join(words[:34]), 60, y)
        p.rect(100, 200, 300, 200, fill=1)
        p.setFont("Helvetica", 9)
        p.drawString(60, 180, "Figure 1. The harbour before the storm of that year.")

    def second(p):
        y = lines(p, " ".join(words[34:]), 60, 780) - 10
        lines(p, text(2), 60, y)
    found = paragraphs(read(tmp_path, first, second)[0])
    assert "Figure 1. The harbour before the storm of that year." in found
    assert not [p for p in found if "Figure 1" in p and "Paragraph" in p]
    assert text(1) in found and text(2) in found


def test_a_hyphen_that_belongs_to_the_word_stays_at_a_line_end(tmp_path):
    def page(p):
        p.setFont("Helvetica", 11)
        y = 780
        for n in range(4):
            for line in ("They came back to the harbour with a well-", "known captain, and all the merchants of the neigh-",
                         "bourhood came to the water to look at the boat."):
                p.drawString(60, y, line)
                y -= 13.5
            y -= 14
    found = " ".join(paragraphs(read(tmp_path, page)[0]))
    assert "a well-known captain" in found and "the neighbourhood came" in found


def test_a_sign_at_the_foot_of_every_page_is_left_out(tmp_path):
    from PIL import Image
    Image.new("RGB", (60, 20), (200, 30, 30)).save(tmp_path / "sign.png")
    Image.new("RGB", (60, 40), (30, 30, 200)).save(tmp_path / "boat.png")

    def page(n):
        def draw(p):
            y = lines(p, text(n), 60, 780)
            p.drawImage(str(tmp_path / "sign.png"), 480, 20, 60, 20)
            if n == 2:
                p.drawImage(str(tmp_path / "boat.png"), 200, y - 200, 180, 120)
        return draw
    root = read(tmp_path, *[page(n) for n in range(1, 6)])[0]
    assert Counter(e.tag.split("}")[1] for e in root.iter() if isinstance(e.tag, str))["image"] == 1


def test_an_empty_packed_part_is_no_damage():
    import pdf_to_fb2
    whole = b"%PDF-1.4\n1 0 obj\n<</Length 0/Filter/FlateDecode>>\nstream\n\nendstream\nendobj\ntrailer<<>>\n%%EOF"
    assert not pdf_to_fb2.damaged(whole)
    assert pdf_to_fb2.damaged(whole.replace(b"/Length 0", b"/Length 9").replace(b"stream\n\nend", b"stream\nx\x9c\x01\x02\x03\x04\x05\x06\x07\nend"))


def test_a_list_goes_on_under_the_text_of_the_next_column(tmp_path):
    def words(p):
        y = 780
        for n in range(1, 11):
            y = lines(p, f"Remark {n} is found again in an older book [{n}], as we said. " + text(n, 14), 60, y) - 6

    def both(p):
        for column, (x, entries) in enumerate(((50, range(1, 6)), (310, range(6, 11)))):
            y = lines(p, text(20 + column, 150), x, 780, 10, 44, 12) - 16
            for n in entries:
                y = lines(p, f"[{n}] Author {n}, On the boats of harbour {n} and the men who built them, Quiet Press, 19{n + 60}.", x, y, 8, 52, 10)
    root = read(tmp_path, words, both)[0]
    links = [re.sub(r"\D", "", "".join(a.itertext())) for a in root.iter("{*}a")]
    assert links == [str(n) for n in range(1, 11)]


def test_axes_of_drawings_side_by_side_are_no_table(tmp_path):
    def page(p):
        y = lines(p, text(1), 60, 780) - 30
        for n in range(6):
            p.setFont("Helvetica", 9)
            for x in (80, 200, 320, 440):
                p.drawString(x, y - 14 * n, f"{1 - n / 5:.1f}")
        lines(p, text(2), 60, y - 200)
    assert tables(read(tmp_path, page)[0]) == []
