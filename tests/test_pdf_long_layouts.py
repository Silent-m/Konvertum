"""Reading PDF files: narrow columns, tables over several pages, lists of literature, notes at the end, poems in prose."""
import re
import sys
import time
from collections import Counter
from pathlib import Path
from types import SimpleNamespace

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
import pdf_tables  # noqa: E402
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


def plain_page(rows, bold=(), rules=()):
    """A page with nothing but a table: rows of words, those with the numbers in bold set in bold, a line under those in rules."""
    def page(p):
        y = 790
        p.line(60, y + 12, 430, y + 12)
        for n, row in enumerate(rows):
            p.setFont("Helvetica-Bold" if n in bold else "Helvetica", 10)
            for cell, x in zip(row, (60, 200, 300, 400)):
                p.drawString(x, y, cell)
            y -= 14
            if n in rules or n == len(rows) - 1:
                p.line(60, y + 10, 430, y + 10)
    return page


def places(first, last):
    return [[f"Place {n}", f"{n}.25", f"{n + 9}.75", f"{n + 4}.5"] for n in range(first, last)]


def names(first, last):
    kinds = ["calm", "windy", "rainy", "clear", "misty"]
    return [["Place " + chr(65 + n // 26) + chr(97 + n % 26)] + [kinds[(n + k) % 5] for k in range(3)] for n in range(first, last)]


BOATS = ["Boat", "Length", "Weight", "Crew"]


@pytest.mark.parametrize("first, second", [
    (plain_page([HEAD] + places(1, 52), (0,), (0,)), plain_page([BOATS] + places(1, 20))),  # numbers under words
    (plain_page([HEAD] + names(1, 52), (), (0,)), plain_page([BOATS] + names(1, 20), (), (0,))),  # a line under the head
    (plain_page([HEAD] + names(1, 52), (0,), (0,)), plain_page([BOATS] + names(1, 20), (0,))),  # a bold head
    (plain_page([HEAD] + places(1, 20), (0,), (0,)), plain_page([HEAD] + places(60, 80), (0,), (0,))),  # half a page empty
    (plain_page([HEAD] + places(1, 20), (0,), (0,)), plain_page(places(60, 80)))])
def test_two_tables_without_titles_stay_two(tmp_path, first, second):
    found = tables(read(tmp_path, first, second)[0])
    assert len(found) == 2
    assert found[0][0] == HEAD and len(found[0]) in (20, 52)


@pytest.mark.parametrize("rows", [places, names])
@pytest.mark.parametrize("bold", [(), (0,)])
def test_a_table_that_goes_on_without_a_head_stays_one(tmp_path, rows, bold):
    root = read(tmp_path, plain_page([HEAD] + rows(1, 52), bold, (0,)), plain_page(rows(52, 104)), plain_page(rows(104, 110)))[0]
    assert tables(root) == [[HEAD] + rows(1, 110)]


def test_a_title_inside_the_table_tells_if_it_goes_on():
    def table(*rows):
        cells = [{k: [1, [SimpleNamespace(text=w, y=700 - 14 * n, bold=False) for w in text.split()]] for k, text in enumerate(row)}
                 for n, row in enumerate(rows)]
        return SimpleNamespace(rows=(4, cells), x0=60, x1=430)
    first = table(["Table 1 Places"], HEAD, *places(1, 20))
    for title, new in (("Table 2 Boats", True), ("Table 1 Places", False), ("Table 1 continued", False), ("Table 1", False)):
        assert pdf_tables.begins_anew(first, table([title], HEAD, *places(20, 30)), [], []) is new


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


def test_short_stanzas_and_poems_in_small_letters_keep_their_lines(tmp_path):
    poem = ["How does the little lantern", "Make bright its golden light,", "And send its rays so gently", "Across the silent night!",
            "How cheerfully it glimmers,", "How neatly burns its flame,", "And welcomes little sailors", "Who call it by its name!"]

    def page(p):
        y = lines(p, text(1), 60, 780) - 10
        p.setFont("Helvetica", 9)
        for n, line in enumerate(poem):
            p.drawString(84, y, line)
            y -= 21 if n == 3 else 11
        lines(p, text(2), 60, y - 10)

    def full(p):  # a page that holds hardly anything but verse
        p.setFont("Helvetica", 9)
        for n, line in enumerate(poem * 2):
            p.drawString(84, 780 - 11 * n - 10 * (n // 4), line.replace("little", "small"))
    root = read(tmp_path, *[lambda p, n=n: lines(p, text(n, 200), 60, 780) for n in (3, 4)], page, full,
                *[lambda p, n=n: lines(p, text(n, 200), 60, 780) for n in (5, 6)])[0]
    whole = ["".join(e.itertext()).strip() for e in root.iter("{*}p", "{*}v")]
    at = whole.index(poem[0])
    assert whole[at:at + 8] == poem
    assert whole.count("And send its rays so gently") == 3
    assert text(1) in whole and text(2) in whole


def test_names_that_follow_each_other_are_no_poem(tmp_path):
    names = ("Idea: Anna Berg, Karl Lund, Eva Holm. Text: Karl Lund, Olaf Dahl. Drawings: Eva Holm, Anna Berg, Ivar Moe, Nils Aas. "
             "Proofs: Olaf Dahl, Anna Berg, Karl Lund. Printing: Ivar Moe, Nils Aas, Eva Holm.")

    def page(p):
        y = lines(p, text(1), 60, 780) - 14
        lines(p, names, 60, y)
    assert names in paragraphs(read(tmp_path, page, lambda p: lines(p, text(3, 200), 60, 780))[0])


def test_a_table_with_much_text_does_not_end_after_its_head(tmp_path):
    rows = [("Harbour", "The boats stay in the harbour until the wind is lower", "Every day in winter", "None"),
            ("Bridge", "The keeper of the bridge looks at the river and writes it down", "Once in a week", "Two keepers"),
            ("Mill", "The mill stands still when there is no water in the brook", "In a dry summer", "The miller"),
            ("Market", "Bread and fish are sold here from morning until noon", "On Saturday", "All of them")]

    def page(p):
        y = lines(p, text(1), 60, 780) - 14
        p.setFont("Helvetica", 8)
        for a in (y + 11, y - 5, y - 108):
            p.line(60, a, 530, a)
        for row in [("Place", "What happens there", "When", "Who")] + rows:
            for x, cell in zip((60, 130, 330, 440), row):
                words, k = cell.split(), 7
                p.drawString(x, y, " ".join(words[:k]))
                p.drawString(x, y - 9, " ".join(words[k:]))
            y -= 16 if row[0] == "Place" else 24
        lines(p, text(2), 60, y - 20)
    root = read(tmp_path, page)[0]
    found = [["".join(c.itertext()).strip() for c in tr] for tr in next(root.iter("{*}table")).iter("{*}tr")]
    assert found[1:] == [list(row) for row in rows]


def test_rows_of_figures_between_two_lines_stay_apart(tmp_path):
    groups = [[(name, kind, str(a + k), f"{b + k}.5") for k, kind in enumerate(("first", "second", "third"))]
              for name, a, b in (("Alder", 12, 31), ("Birch", 25, 47), ("Cedar", 38, 59))]

    def page(p):
        y = lines(p, text(1), 60, 780) - 14
        p.setFont("Helvetica", 9)
        p.line(60, y + 12, 500, y + 12)
        for x, cell in zip((60, 160, 300, 400), ("Tree", "Kind", "Number", "Height")):
            p.drawString(x, y, cell)
        y -= 6
        for group in groups:
            p.line(60, y, 500, y)
            for n, row in enumerate(group):
                y -= 12
                for x, cell in zip((60, 160, 300, 400), row):
                    if x > 60 or not n:
                        p.drawString(x, y, cell)
            y -= 5
        p.line(60, y, 500, y)
        lines(p, text(2), 60, y - 30)
    root = read(tmp_path, page)[0]
    found = [["".join(c.itertext()).strip() for c in tr] for tr in next(root.iter("{*}table")).iter("{*}tr")]
    assert [row[-2:] for row in found[1:]] == [list(row[2:]) for group in groups for row in group]


def test_a_contents_page_in_two_centred_columns(tmp_path):
    names = ("The quiet harbour", "A letter from home", "The old bridge", "Snow in the valley", "The last train", "A light at night",
             "The miller's son", "Across the river")

    def page(p):
        p.setFont("Helvetica-Bold", 16)
        p.drawCentredString(297, 780, "CONTENTS")
        for n, name in enumerate(names):
            x, y = (170, 420)[n // 4], 730 - 60 * (n % 4)
            p.setFont("Helvetica", 11)
            p.drawCentredString(x, y, ("I.", "II.", "III.", "IV.", "V.", "VI.", "VII.", "VIII.")[n])
            p.drawCentredString(x, y - 16, name)
    root = read(tmp_path, page, *[lambda p, n=n: lines(p, text(n, 200), 60, 780) for n in (3, 4)])[0]
    whole = " ".join(paragraphs(root))
    places = [whole.index(name) for name in names]
    assert places == sorted(places)


@pytest.mark.parametrize("count", [5])
def test_five_columns(tmp_path, count):
    parts = [text(n, 30) for n in range(1, 16)]
    found = [p for p in paragraphs(read(tmp_path, columns(count, parts, "News of the quiet harbour"))[0]) if p.startswith("Paragraph")]
    assert found == parts
