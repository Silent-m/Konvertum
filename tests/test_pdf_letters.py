"""Letters that a PDF file names in an unusual way, and spaces and hyphens that it does not tell clearly."""
import zlib
from pathlib import Path

import pytest
import reportlab
from PIL import Image, ImageDraw, ImageFont
from test_pdf_reading import WORDS, drawn, paragraphs, raw_pdf

import fb2_to_docx as m

pytest.importorskip("pypdfium2")


def table(changes):
    """A table (ToUnicode) that tells the letters of a font, with changes {code: number of the letter}."""
    codes = {code: code for code in range(32, 127)} | changes
    lines = "\n".join(f"<{code:02x}> <{number if isinstance(number, str) else f'{number:04x}'}>" for code, number in codes.items())
    data = ("/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapType 2 def 1 begincodespacerange <00> <ff> endcodespacerange "
            f"{len(codes)} beginbfchar\n{lines}\nendbfchar endcmap end end").encode()
    packed = zlib.compress(data)
    return b"<</Filter/FlateDecode/Length %d>>stream\n" % len(packed) + packed + b"\nendstream"


def told(tmp_path, lines, changes):
    """The paragraphs of a page in Helvetica whose letters have other names."""
    contents = b"BT /F1 12 Tf 72 700 Td 15 TL " + b" ".join(b"(" + line + b") Tj T*" for line in lines) + b" ET"
    font = b"<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding/ToUnicode 7 0 R>>"
    path = raw_pdf(tmp_path / "letters.pdf", contents, b"/Font<</F1 6 0 R>>", [font, table(changes)])
    root, _, warnings = (*m.fb2_source(path), None, None)[:3]
    return " ".join(paragraphs(root)), warnings


def test_figures_of_the_old_style_and_small_capitals(tmp_path):
    changes = {ord(c): 0xF700 + ord(c) for c in "0123456789"} | {ord(c): 0xF720 + ord(c) for c in "ABCDEFGHIJKLMNOPQRSTUVWXYZ"}
    found, _ = told(tmp_path, [b"the town was built in 1847 by LARS and his six sons", b"and it had 2360 houses when the harbour froze"], changes)
    assert "built in 1847 by lars and" in found and "had 2360 houses" in found


def test_joined_letters_of_junicode(tmp_path):
    contents = b"BT /F1 12 Tf 72 700 Td 15 TL (der Lehrer war sehr %omm und fein und dankte jeden Morgen) Tj T* (@r den Tag und @r das Brot, das man o# teilte) Tj ET"
    widths = b" ".join(b"900" if c in b"%@#" else b"280" if c in b" fijlt.," else b"500" for c in range(32, 127))
    font = (b"<</Type/Font/Subtype/Type1/BaseFont/JunicodeWL-Regular/Encoding/WinAnsiEncoding/FirstChar 32/LastChar 126/Widths[" +
            widths + b"]/ToUnicode 7 0 R>>")
    path = raw_pdf(tmp_path / "joined.pdf", contents, b"/Font<</F1 6 0 R>>",
                   [font, table({ord("%"): 0xEECA, ord("@"): 0xEECC, ord("#"): 0xEECB})])
    found = " ".join(paragraphs(m.fb2_source(path)[0]))
    assert "sehr fromm und fein" in found and "für den Tag und für das Brot, das man oft teilte" in found


def test_a_letter_that_the_file_calls_a_space(tmp_path):
    found, _ = told(tmp_path, [b"the keeper of the lamp wrote the hour in his book", b"and the boats came home before the storm"], {ord("m"): 32})
    assert "the keeper of the lamp" in found and "in his book and" in found


def test_spaces_before_letters_with_a_long_tail(tmp_path):
    def draw(page):
        page.setFont("Times-Italic", 12)
        for n in range(6):
            x = 72
            for word in ("they", "had", "found", "the", "old", "jar", "of", "fine", "jam", "and", "full", "jugs", WORDS[n]):
                page.drawString(x, 700 - 15 * n, word)
                x += page.stringWidth(word) + 2.6
    found = " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "gaps.pdf", [draw]))[0]))
    assert found.count("they had found the old jar of fine jam and full jugs") == 6


@pytest.mark.parametrize("first, second", [("quarante-", "cinq ans plus tard"), ("quatre-", "vingts personnes"), ("répondez-", "moi sans attendre"),
                                           ("un chef-", "d'œuvre oublié"), ("cet après-", "midi, il pleut"), ("où va-t-", "il ce soir")])
def test_compounds_keep_their_hyphen_at_a_line_end(tmp_path, first, second):
    def draw(page):
        page.setFont("Helvetica", 11)
        page.drawString(72, 700, "La lampe du phare brillait tous les soirs, " + first)
        page.drawString(72, 687, second + " et le gardien notait l'heure dans son livre.")
    found = " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "h.pdf", [draw]))[0]))
    assert (first + second).split()[-3 if first.startswith("un") else 0] in found and first + second in found


def drawn_font(codes):
    """A font of drawn letters without a name, as TeX makes them: every letter is a small picture, 100 dots high."""
    names = b" ".join(b"%d/a%d" % (c, c) for c in codes)
    letters = ImageFont.truetype(str(Path(reportlab.__file__).parent / "fonts" / "Vera.ttf"), 100)
    widths, shapes = [0] * 256, []
    for n, c in enumerate(codes):
        letter = "\xb4" if c == 19 else chr(c)
        whole = Image.new("L", (300, 300), 0)
        ImageDraw.Draw(whole).text((100, 200), letter, 255, letters, "ls")
        box = whole.point(lambda v: 255 * (v > 127)).getbbox()
        left, top, right, bottom = box[0] - 100, box[1] - 200, box[2] - 100, box[3] - 200
        width, height = right - left, bottom - top
        picture = whole.crop(box).point(lambda v: 255 * (v <= 127)).convert("1")
        widths[c] = round(letters.getlength(letter))
        proc = (b"%d 0 %d %d %d %d d1 q %d 0 0 %d %d %d cm BI /W %d /H %d /IM true /BPC 1 /D[0 1] ID " %
                (widths[c], left, -bottom, right, -top, width, height, left, -bottom, width, height)) + picture.tobytes() + b" EI Q"
        shapes.append(b"<</Length %d>>stream\n" % len(proc) + proc + b"\nendstream")
    font = (b"<</Type/Font/Subtype/Type3/FontBBox[0 -30 100 100]/FontMatrix[.01 0 0 .01 0 0]/FirstChar 0/LastChar 255/Widths[" +
            b" ".join(b"%d" % w for w in widths) + b"]/CharProcs<<" + b" ".join(b"/a%d %d 0 R" % (c, 7 + n) for n, c in enumerate(codes)) +
            b">>/Encoding<</Type/Encoding/Differences[" + names + b"]>>/Resources<<>>>>")
    return [font, *shapes], widths


def test_accents_of_a_font_without_a_name(tmp_path):
    lines = ["the old house of the town and the caf\x13e by the sea", "is not in the list that was made for the king of the land"]
    codes = sorted({ord(c) for line in lines for c in line if c != " "})
    objects, widths = drawn_font(codes)
    parts = b"".join(b"1 0 0 1 72 %d Tm [" % (700 - 15 * n) + b" ".join(
        b"-300" if c == " " else b"<%02x>" % ord(c) + (b" %d" % (10 * widths[19] + 60) if c < " " else b"") for c in line) + b"] TJ " for n, line in enumerate(lines))
    path = raw_pdf(tmp_path / "accents.pdf", b"BT /F3 12 Tf " + parts + b"ET", b"/Font<</F3 6 0 R>>", objects)
    assert "the café by the sea" in " ".join(paragraphs(m.fb2_source(path)[0]))


def test_long_lines_of_verse_stay_apart(tmp_path):
    verse = ["The lamp was lit above the bay,", "And every sail that passed that way in autumn or in early May", "Was written down in blue,",
             "The keeper kept his little book,", "He had no need to stand and look, for by the sound the waters took", "He told them, one from two."]

    def draw(page):
        page.setFont("Helvetica", 11)
        for n in range(30):
            page.drawString(72, 760 - 14 * n - 10 * (n // 6), verse[n % 6])
    found = paragraphs(m.fb2_source(drawn(tmp_path / "verse.pdf", [draw]))[0])
    assert [line for line in found if line in verse] == verse * 5
