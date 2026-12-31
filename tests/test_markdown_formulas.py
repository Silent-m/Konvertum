"""Markdown: formulas between $ signs, prices and code that hold such signs, and the empty lines inside program code."""
import re
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
import tex_math  # noqa: E402

CODE = "def a():\n    x = 1\n\n    y = 2\n\n    z = 3"


def made(tmp_path, text, to="html"):
    src, out = tmp_path / "a.md", tmp_path / ("a." + to)
    src.write_text(text, encoding="utf-8")
    m.convert_file(src, out, report=[])
    return out


def page(tmp_path, text):
    return made(tmp_path, text).read_text(encoding="utf-8").partition("<body")[2]


@pytest.mark.parametrize("text", [
    "It costs $5 and $10.", "Pay 5$ or 10$ now.", "From US$5 to US$10 (US$).", "$5 (US$)", "$5-$10, $5/$10", "Set $HOME and $PATH, or $HOME/$PATH.",
    "He paid $20 and got 5$.", "One sign: $x", "$ x $ and $ y$", "a$x$b", "$5 or 10$", "The names $first name$ here", "$x\n\ny$", r"$\nosuchcommand{x}$",
    "$x^2^3$", "$\\frac{1$", "$$$", "$$", "$$ $$", "$}$", "$x_$",
])
def test_what_is_no_formula_stays_as_it_is_typed(tmp_path, text):
    html = page(tmp_path, "Start.\n\n" + text + "\n\nEnd.")
    assert "<math" not in html
    assert re.sub(r"<[^>]+>", "", html).count("$") == text.count("$")


@pytest.mark.parametrize("text, inside", [
    ("$E=mc^2$", "<msup><mi>c</mi><mn>2</mn></msup>"),
    ("$x$", "<mi>x</mi>"), ("$5$", "<mn>5</mn>"), ("$dx$", "<mi>d</mi><mi>x</mi>"),
    ("$a_i*b_j*c$", "<msub><mi>b</mi><mi>j</mi></msub>"),
    (r"$\frac12$", "<mfrac><mn>1</mn><mn>2</mn></mfrac>"),
    (r"$\sqrt[3]{x+1}$", "<mroot>"), (r"$\{1, 2\}$", "<mo>{</mo>"),
    (r"$\sum_{i=1}^n i$", "<munderover><mo>∑</mo>"), (r"$\int_0^1$", "<msubsup><mo>∫</mo>"),
    (r"$f'(x)$", "<msup><mi>f</mi><mo>′</mo></msup>"), (r"$\hat{T}_B$", '<mover accent="true">'),
    (r"$\mathbb{R}$", "<mi>ℝ</mi>"), (r"$\mathrm{K}$", '<mi mathvariant="normal">K</mi>'),
    (r"$x \text{ if } y$", "<mtext>"), (r"$a \not= b$", "<mo>≠</mo>"),
    (r"$\begin{pmatrix} a & b \\ c & d \end{pmatrix}$", "<mtr><mtd><mi>c</mi></mtd><mtd><mi>d</mi></mtd></mtr>"),
    (r"$$\left( \frac{a}{b} \right)$$", 'display="block"'),
    ("$$\na < b\n$$", "<mo>&lt;</mo>"), ("text\n$$\n- a\n= b\n$$\ntext", "<mo>−</mo><mi>a</mi><mo>=</mo>"),
    ("- item\n\n  $$x$$", "<mi>x</mi>"), ("> $x$", "<mi>x</mi>"), ("| a |\n|---|\n| $x$ |", "<td><math"), ("# On $x$", "<mi>x</mi>"),
])
def test_formulas(tmp_path, text, inside):
    html = page(tmp_path, "Start.\n\n" + text)
    assert inside in html and "$" not in html and "\ufdd0" not in html


def test_code_and_escaped_signs(tmp_path):
    html = page(tmp_path, "`$x^2$` and \\$y\\$\n\n```\n$z^2$\n```\n")
    assert "<math" not in html and "$x^2$" in html and "$y$" in html and "$z^2$" in html


def test_a_formula_as_text_and_a_formula_like_text_there_and_back(tmp_path):
    out = made(tmp_path, r"Is $\frac{a}{b} = c_1$ so." + "\n\n$$\\begin{aligned} a &= b \\\\ c &= 1 \\end{aligned}$$", "fb2").read_text(encoding="utf-8")
    assert "a/b=c<sub>1</sub>" in out and "a=b; c=1" in out
    src = tmp_path / "b.txt"
    src.write_text("The sign $x$ and $5 stay.\n", encoding="utf-8")
    m.convert_file(src, tmp_path / "b.md", report=[])
    m.convert_file(tmp_path / "b.md", tmp_path / "c.txt", report=[])
    assert "The sign $x$ and $5 stay." in (tmp_path / "c.txt").read_text(encoding="utf-8")


@pytest.mark.parametrize("text", ["{" * 5000, "$$a\n" * 5000, "\\frac" * 5000, "\\left(" * 5000, "\\hat" * 3000 + "x"],
                         ids=["groups", "signs", "fractions", "brackets", "accents"])
def test_deep_and_endless_formulas(text):
    assert tex_math.block(text) is None


@pytest.mark.parametrize("fmt", ["fb2", "epub", "docx", "odt", "rtf", "html"])
def test_empty_lines_inside_code_stay(tmp_path, fmt):
    out = made(tmp_path, f"# T\n\n```\n{CODE}\n```\n\nEnd.\n", fmt)
    m.convert_file(out, tmp_path / "back.md", report=[])
    assert f"```\n{CODE}\n```" in (tmp_path / "back.md").read_text(encoding="utf-8")


def test_empty_lines_of_code_in_a_list_do_not_end_the_list(tmp_path):
    html = page(tmp_path, "1. one\n\n   ```\n   a\n\n   b\n   ```\n\n2. two\n")
    assert html.count("<ol") == 1 and "empty-line" in html
