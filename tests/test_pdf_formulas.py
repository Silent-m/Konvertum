"""Formulas are drawn as formulas in PDF files, and written as text in one line where that is not possible."""
import re
import sys
import time
from pathlib import Path

import pytest

pytest.importorskip("reportlab")
HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent))
import fb2_formula  # noqa: E402
import fb2_pdf  # noqa: E402
import fb2_to_docx as m  # noqa: E402

FRACTION = "<mfrac><mrow><mi>a</mi><mo>+</mo><mn>1</mn></mrow><mi>b</mi></mfrac>"
KINDS = {
    "fraction": FRACTION,
    "root": "<msqrt><mi>x</mi></msqrt><mroot><mi>y</mi><mn>3</mn></mroot>",
    "raised": "<msup><mi>x</mi><mn>2</mn></msup><msub><mi>x</mi><mi>i</mi></msub><msubsup><mi>x</mi><mi>i</mi><mn>2</mn></msubsup>",
    "sum": "<munderover><mo>∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow><mi>n</mi></munderover><msub><mi>x</mi><mi>i</mi></msub>",
    "integral": "<msubsup><mo>∫</mo><mn>0</mn><mi>∞</mi></msubsup><mi>f</mi><mo>d</mo><mi>x</mi>",
    "brackets": f"<mo>(</mo>{FRACTION}<mo>)</mo><mo>[</mo>{FRACTION}<mo>]</mo><mo>{{</mo>{FRACTION}<mo>}}</mo>",
    "matrix": "<mo>(</mo><mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr><mtr><mtd><mn>3</mn></mtd></mtr></mtable><mo>)</mo>",
    "accents": "<mover accent='true'><mi>v</mi><mo>→</mo></mover><mover accent='true'><mi>x</mi><mo>^</mo></mover>",
    "strokes": "<msup><mi>f</mi><mo>′</mo></msup><mi>g″</mi>",
}

BLOCK = 'display="block"'


def math(inside, more=""):
    return f'<math xmlns="http://www.w3.org/1998/Math/MathML" {more}>{inside}</math>'


def made(tmp_path, monkeypatch, html):
    """Convert html to PDF. Returns (signs drawn in formulas, one entry for each piece; messages)."""
    pieces = []
    draw = fb2_formula.draw
    monkeypatch.setattr(fb2_formula, "draw", lambda *args, **more: (pieces.append(args[2]), draw(*args, **more))[1])
    src, report = tmp_path / "page.html", []
    src.write_text(f"<html><head><meta charset='utf-8'><title>T</title></head><body>{html}</body></html>", encoding="utf-8")
    m.convert_file(src, tmp_path / "page.pdf", report=report)
    assert (tmp_path / "page.pdf").read_bytes().startswith(b"%PDF")
    return pieces, report


@pytest.mark.parametrize("kind", KINDS)
def test_formula_is_drawn(tmp_path, monkeypatch, kind):
    pieces, report = made(tmp_path, monkeypatch, f"<p>before {math(KINDS[kind])} after</p><p>{math(KINDS[kind], BLOCK)}</p>")
    assert len(pieces) >= 2 and not report


def test_formulas_everywhere(tmp_path, monkeypatch):
    one = math(FRACTION)
    pieces, report = made(tmp_path, monkeypatch, f"<h1>Title {one}</h1><ul><li>item {one}</li></ul><table><tr><td>{one}</td>"
                          f"<td>cell {one} end</td></tr></table><blockquote><p>{one}</p></blockquote>")
    assert len(pieces) >= 5 and not report


def test_long_formula_is_broken_at_its_signs(tmp_path, monkeypatch):
    long = "<mo>+</mo>".join(f"<msub><mi>a</mi><mn>{n}</mn></msub>" for n in range(60))
    pieces, report = made(tmp_path, monkeypatch, f"<p>{math(long, BLOCK)}</p>")
    assert len(pieces) > 2 and not report


def test_what_cannot_be_drawn_is_written_as_text(tmp_path, monkeypatch):
    wide = math(f"<msqrt>{'<mi>x</mi><mo>+</mo>' * 200}<mi>x</mi></msqrt>")
    pieces, report = made(tmp_path, monkeypatch, f"<p>before {wide} after</p>")
    assert not pieces and len(report) == 1 and "formula" in report[0]


@pytest.mark.parametrize("inside", [
    "<mrow>" * 3000 + "<mi>x</mi>" + "</mrow>" * 3000,
    "<mfrac>" * 150 + "<mi>x</mi><mi>y</mi></mfrac>" + "<mi>z</mi></mfrac>" * 149,
    "<msup><mi>x</mi>" * 300 + "<mn>2</mn>" + "</msup>" * 300,
    "<mtable>" + ("<mtr>" + "<mtd><mn>1</mn></mtd>" * 200 + "</mtr>") * 200 + "</mtable>",
    "<mo>(</mo>" * 20000,
    "<mi>" + "x" * 200000 + "</mi>",
    "<mspace width='1e300em'/><mi>x</mi><mspace width='-1e300em' height='nanem'/>",
    "<mi>x" + "′" * 5000 + "</mi>",
    "<mfrac/><msup/><mover/><msqrt/><mtable/><mtr/><mmultiscripts/>",
], ids=["rows", "fractions", "raised", "matrix", "brackets", "long word", "spaces", "strokes", "empty"])
def test_formula_made_to_do_harm(tmp_path, monkeypatch, inside):
    start = time.monotonic()
    made(tmp_path, monkeypatch, f"<p>before {math(inside)} after</p>")
    assert time.monotonic() - start < 90  # the matrix takes 10 to 25 seconds, depending on the computer


def test_formula_can_be_searched(tmp_path, monkeypatch):
    pypdf = pytest.importorskip("pypdf")
    made(tmp_path, monkeypatch, f"<p>before {math('<mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup>')} after</p>")
    text = "".join(page.extract_text() for page in pypdf.PdfReader(tmp_path / "page.pdf").pages)
    assert re.search(r"E\s*=\s*mc\s*2", text)


def test_number_of_an_equation_stands_at_the_margin(tmp_path, monkeypatch):
    numbers = []
    draw = fb2_pdf.FormulaParagraph.draw
    monkeypatch.setattr(fb2_pdf.FormulaParagraph, "draw", lambda self: (numbers.append(self.number), draw(self))[1])
    label = "<mtable><mlabeledtr><mtd><mtext>(2.1)</mtext></mtd><mtd><mi>x</mi></mtd></mlabeledtr></mtable>"
    word = "<mtable><mtr><mtd><mi>y</mi><mo>#</mo><mrow><mo>(</mo><mn>7</mn><mo>)</mo></mrow></mtd></mtr></mtable>"
    pieces, report = made(tmp_path, monkeypatch, f"<p>{math(label, BLOCK)}</p><p>{math(word, BLOCK)}</p><p>{math('<mi>z</mi>', BLOCK)} (3)</p>")
    assert numbers == ["(2.1)", "(7)", ""] and len(pieces) == 3 and not report


def test_short_line_stays_with_its_formula(tmp_path, monkeypatch):
    pages = []
    draw = fb2_pdf.FormulaParagraph.draw
    monkeypatch.setattr(fb2_pdf.FormulaParagraph, "draw", lambda self: (pages.append(self.canv.getPageNumber()), draw(self))[1])
    pypdf = pytest.importorskip("pypdf")
    for lines in range(20, 46):
        pages.clear()
        made(tmp_path, monkeypatch, "<p>Line</p>" * lines + f"<p>It follows that:</p><p>{math(FRACTION, BLOCK)}</p>")
        text = [page.extract_text() for page in pypdf.PdfReader(tmp_path / "page.pdf").pages]
        assert "It follows" in text[pages[-1] - 1]
        if pages[-1] > 1:
            return
    raise AssertionError("no second page")


def test_formulas_of_a_whole_book_are_limited(tmp_path, monkeypatch):
    page = "".join(f"<p>Line {n} {math(FRACTION.replace('1', str(n + 10)))}</p>" for n in range(30))
    pieces, warnings = made(tmp_path, monkeypatch, page)
    whole = len(pieces)
    assert whole >= 30 and not any("one line" in w for w in warnings)
    for name, most in (("MAX_BOOK_PARTS", 50), ("MAX_BOOK_SIZE", 2000)):
        with monkeypatch.context() as patch:
            patch.setattr(fb2_formula, name, most)
            pieces, warnings = made(tmp_path, monkeypatch, page)
            assert 0 < len(pieces) < whole and any("formula(s) were written in one line" in w for w in warnings)


def test_a_paragraph_with_a_formula_keeps_its_spaces_on_the_next_page(tmp_path, monkeypatch):
    """The part of the paragraph on the next page is laid out again; the space where a line was broken stays."""
    pdfium = pytest.importorskip("pypdfium2")
    import random
    names = "alpha beta gamma delta epsilon zeta theta iota kappa".split()
    text = f"Formula {math('<msup><mi>x</mi><mn>2</mn></msup>')} here " + " ".join(["and it goes on after that for a while"] * 30)
    for count in (18, 28, 38):
        chance = random.Random(count)
        before = [" ".join(chance.choice(names) for _ in range(60)) + "." for _ in range(count)]
        made(tmp_path, monkeypatch, "".join(f"<p>{p}</p>" for p in before) + f"<p>{text} until its end.</p>")
        document = pdfium.PdfDocument(str(tmp_path / "page.pdf"))
        try:
            found = " ".join(document[n].get_textpage().get_text_range() for n in range(len(document))).split()
        finally:
            document.close()
        known = set(" ".join(before).split()) | set("Formula and it goes on after that for a while until its end.".split())
        assert [w for w in found if w.isalpha() and len(w) > 5 and w not in known and w != "Unknown"] == []
