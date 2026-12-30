"""Tests for lists, tables and program code in Markdown files, for the spaces of program code in all results, for numbered
headings in RTF files, for signs such as emoji in old Word files and for joined letters in PDF files."""
import re
import sys
import time
import zipfile
from pathlib import Path

import pytest
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import doc_to_fb2  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import html_to_fb2  # noqa: E402
import md_blocks  # noqa: E402
from test_fb2_to_docx import fb2  # noqa: E402
from test_pdf_letters import paragraphs, raw_pdf, table  # noqa: E402

HERE = Path(__file__).resolve().parent


# ---------- Markdown ----------
def shape(text):
    """The parts of a Markdown text as (depth, kind, own words)."""
    text, codes = md_blocks.for_library(text)
    root = html_to_fb2.parse_html(f"<html><body>{html_to_fb2.markdown_html(text, codes)}</body></html>", [], "a.md")
    found = []

    def own(el):
        return (el.text or "") + "".join(("" if child.tag in ("ul", "ol", "pre") else own(child)) + (child.tail or "") for child in el)

    def walk(el, depth):
        for child in el:
            if child.tag == "pre":
                found.append((depth, "pre", child.text_content().strip("\n")))
            elif child.tag in ("li", "table", "blockquote", "h1", "h2"):
                kind = el.tag + (el.get("start") or "") if child.tag == "li" else child.tag
                found.append((depth, kind, " ".join(own(child).split())))
                walk(child, depth + 1)
            else:
                walk(child, depth)
    walk(root.find("body"), 0)
    return found


@pytest.mark.parametrize("room", ["  ", "   ", "    ", "\t"])
def test_lists_in_lists(room):
    text = f"1. First\n{room}- one\n{room}- two\n2. Second\n{room}- three\n"
    assert shape(text) == [(0, "ol", "First"), (1, "ul", "one"), (1, "ul", "two"), (0, "ol", "Second"), (1, "ul", "three")]


def test_three_levels_and_wrapped_lines():
    text = "- a\n  goes on\n  - b\ngoes on too\n    - c\n- d\n\n  second paragraph\n- e\n"
    assert shape(text) == [(0, "ul", "a goes on"), (1, "ul", "b goes on too"), (2, "ul", "c"), (0, "ul", "d second paragraph"),
                           (0, "ul", "e")]


def test_lists_and_tables_after_a_line_of_text():
    assert shape("Text:\n- a\n- b\n") == [(0, "ul", "a"), (0, "ul", "b")]
    assert shape("Text:\n1) a\n2) b\n") == [(0, "ol", "a"), (0, "ol", "b")]
    assert [part[1] for part in shape("Text:\n| A | B |\n|---|:-:|\n| 1 | 2 |\n")] == ["table"]


def test_ordinary_text_is_no_list_or_table():
    for text in ("It was in\n1986. A year later", "a * b\n* * *\nc", "one | two\nthree | four", "see\n#12 there"):
        assert shape(text) == []


def test_a_list_goes_on_with_its_number_and_two_kinds_are_two_lists():
    assert shape("1. a\n\nText\n\n4. b\n5. c\n\n- d\n") == [(0, "ol", "a"), (0, "ol4", "b"), (0, "ol4", "c"), (0, "ul", "d")]


def test_code_in_lists_and_quotes():
    text = "1. Run:\n   ```python\n   if x:\n       - y < 1\n\n   z\n   ```\n2. End\n\n> Said\n> ```\n>   a\n> ```\n"
    assert shape(text) == [(0, "ol", "Run:"), (1, "pre", "if x:\n    - y < 1\n\nz"), (0, "ol", "End"), (0, "blockquote", "Said"),
                           (1, "pre", "  a")]


def test_every_line_of_an_item_is_set_in(tmp_path):
    (tmp_path / "a.md").write_text("1. Save:\n\n   Second paragraph\n   ```\n   a\n     b\n   ```\n2. Run\n\nEnd\n", encoding="utf-8")
    m.convert_file(tmp_path / "a.md", tmp_path / "a.docx")
    places = {p.text: p.style.name == "List Paragraph" for p in Document(tmp_path / "a.docx").paragraphs}
    assert {text: places[text] for text in ("Save:", "Second paragraph", "a", "  b", "Run", "End")} == {
        "Save:": True, "Second paragraph": True, "a": True, "  b": True, "Run": True, "End": False}


def test_code_and_html_stay_as_they_are():
    assert shape("``` js {title=x}\n- a\n  - b\n```\n") == [(0, "pre", "- a\n  - b")]
    assert shape("<pre>\n- a\n  - b\n</pre>\n") == [(0, "pre", "- a\n  - b")]
    assert shape("<details>\n<summary>S</summary>\n\n```\n<b>\n```\n</details>\n") == [(0, "pre", "<b>")]
    assert shape("```\nnot closed\n- a\n") == [(0, "ul", "a")]


@pytest.mark.parametrize("text, author, kept", [
    ("# Changes\n\n**New**\n- one thing\n- two\n", "", True),
    ("# Changes\n\n**New**\n\n- one thing\n- two\n", "", True),
    ("# Prices\n\n**In euros**\n\n| a | b |\n|---|---|\n| 1 | 2 |\n", "", True),
    ("# War\n\n**Leo Tolstoy**\n\nThe text.\n\n- a list\n", "Tolstoy", False),
    ("# War\n\n**Leo Tolstoy**\n\n- [One](#one)\n- [Two](#two)\n\n## One\n\ntext\n\n## Two\n\ntext\n", "Tolstoy", False),
])
def test_the_heading_of_a_list_is_not_the_author(tmp_path, text, author, kept):
    (tmp_path / "a.md").write_text(text, encoding="utf-8")
    m.convert_file(tmp_path / "a.md", tmp_path / "a.fb2")
    book = (tmp_path / "a.fb2").read_text(encoding="utf-8")
    assert (f"<last-name>{author}</last-name>" in book) == bool(author)
    assert ("<strong>" in book) == kept


def test_very_deep_lists_are_read_quickly():
    for text in ("> " * 20_000 + "a", "- " * 20_000 + "a", "\n".join(" " * 2 * n + "- a" for n in range(300)), "<!--\n" * 20_000):
        md_blocks.for_library(text)


# ---------- program code ----------
CODE = ("<p><code>def f(x):</code></p><p><code>    if x:  # two</code></p><empty-line/><p><code>\treturn 1</code></p>"
        "<p>Text  with <code>a   b</code>.</p>")
LINES = ["def f(x):", "    if x:  # two", "    return 1", "Text with a   b."]


@pytest.fixture
def book(tmp_path):
    src = tmp_path / "code.fb2"
    src.write_text(fb2(f"<section><title><p>One</p></title>{CODE}</section>"), encoding="utf-8")
    return src


def test_word_files_keep_the_spaces_of_code(book, tmp_path):
    m.convert_file(book, tmp_path / "a.docx")
    lines = [p.text for p in Document(tmp_path / "a.docx").paragraphs]
    assert [line for line in lines if line in LINES] == LINES


def test_text_files_keep_the_spaces_of_code(book, tmp_path):
    m.convert_file(book, tmp_path / "a.txt")
    text = (tmp_path / "a.txt").read_text(encoding="utf-8")
    assert "def f(x):\n    if x:  # two\n\n    return 1\nText with a   b.\n" in text


def test_markdown_files_keep_the_spaces_of_code(book, tmp_path):
    m.convert_file(book, tmp_path / "a.md")
    assert "```\ndef f(x):\n    if x:  # two\n\n    return 1\n```\n" in (tmp_path / "a.md").read_text(encoding="utf-8")


def test_odt_and_rtf_files_keep_the_spaces_of_code(book, tmp_path):
    for name in ("a.odt", "a.rtf"):
        m.convert_file(book, tmp_path / name)
    with zipfile.ZipFile(tmp_path / "a.odt") as z:
        assert '<text:s/><text:s text:c="3"/>if x: <text:s/># two' in z.read("content.xml").decode("utf-8")
    assert "    if x:  # two}" in (tmp_path / "a.rtf").read_text(encoding="ascii")


def test_pdf_files_set_code_in(book, tmp_path):
    import pypdfium2
    m.convert_file(book, tmp_path / "a.pdf")
    pdf = pypdfium2.PdfDocument(tmp_path / "a.pdf")
    left = {}
    for page in pdf:
        words = page.get_textpage()
        for word in ("def", "if x", "return", "Text"):
            at = words.search(word).get_next()
            if at:
                left[word] = words.get_charbox(at[0])[0]
    pdf.close()
    assert left["if x"] == pytest.approx(left["return"], abs=2) and left["if x"] > left["def"] + 20


def test_a_very_long_row_of_spaces_in_code_is_read_quickly(tmp_path):
    from book_extras import clean_code
    assert clean_code("a \t\r\n  b\tc  \n") == "a b    c "
    src = tmp_path / "spaces.fb2"
    src.write_text(fb2(f"<section><p><code>x{' ' * 400_000}y</code></p></section>"), encoding="utf-8")
    started = time.monotonic()
    for name in ("a.docx", "a.txt", "a.md", "a.epub"):
        m.convert_file(src, tmp_path / name)
    assert time.monotonic() - started < 20  # it took a quarter of an hour for each


@pytest.mark.parametrize("name", ["a.docx", "a.epub", "a.kepub.epub", "a.azw3", "a.html", "a.md"])
def test_code_comes_back_with_its_spaces(book, tmp_path, name):
    m.convert_file(book, tmp_path / name)
    m.convert_file(tmp_path / name, tmp_path / "back.fb2")
    text = (tmp_path / "back.fb2").read_text(encoding="utf-8")
    assert "<code>    if x:  # two</code>" in text and "<code>    return 1</code>" in text


# ---------- RTF ----------
@pytest.mark.parametrize("fmt", ["fb2", "docx"])
def test_a_numbered_heading_written_by_libreoffice(tmp_path, fmt):
    src = tmp_path / "a.rtf"
    src.write_text(r"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1\outlinelevel0 heading 1;}}"
                   r"\pard\plain \s1\b{\listtext\pard\plain  Chapter 1.\tab}\ilvl0\ls7 Alpha\par"
                   r"\pard\plain \s0 Text of the chapter.\par}", encoding="ascii")
    m.convert_file(src, tmp_path / f"b.{fmt}")
    if fmt == "docx":
        found = [p.text for p in Document(tmp_path / "b.docx").paragraphs if p.style.name == "Heading 1"]
    else:
        found = re.findall(r"<title>\s*<p>(.*?)</p>", (tmp_path / "b.fb2").read_text(encoding="utf-8"))
    assert found == ["Chapter 1. Alpha"]


# ---------- old Word files ----------
def test_text_after_an_emoji_in_an_old_word_file(tmp_path):
    m.convert_file(HERE / "word97-emoji.doc", tmp_path / "a.fb2")
    text = (tmp_path / "a.fb2").read_text(encoding="utf-8")
    assert "<p>Smile 😀 here.</p>" in text and "Second <strong>bold</strong> word." in text
    assert "Third <emphasis>italic</emphasis> end." in text and text.count("<tr>") == 2


def test_signs_of_two_characters():
    text = "a😀\U0010ffff𐀀b"
    assert len(doc_to_fb2.halves(text)) == 8 and doc_to_fb2.whole(doc_to_fb2.halves(text)) == text
    assert doc_to_fb2.whole("x\ud83d y\ude00") == "x\ufffd y\ufffd"


# ---------- PDF ----------
def test_joined_letters_and_raised_figures_beside_a_hebrew_word(tmp_path):
    contents = (b"BT /F1 12 Tf 72 700 Td 15 TL (We %nd the end of the %rst of all @# words here) Tj T* "
                b"(and the area is x) Tj /F1 7 Tf 5 Ts (2) Tj /F1 12 Tf 0 Ts ( and no more of it.) Tj ET")
    widths = b" ".join(b"500" if c not in b" fijlt.," else b"280" for c in range(32, 127))
    font = (b"<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding/FirstChar 32/LastChar 126/Widths[" +
            widths + b"]/ToUnicode 7 0 R>>")
    letters = table({ord("%"): "00660069", ord("@"): 0x05D1, ord("#"): 0x05D0})
    path = raw_pdf(tmp_path / "joined.pdf", contents, b"/Font<</F1 6 0 R>>", [font, letters])
    root = m.fb2_source(path)[0]
    assert "We find the end of the first of all" in " ".join(paragraphs(root))
    raised = next(el for el in root.iter() if m.local(el.tag) == "sup")
    assert raised.text == "2" and raised.getparent().xpath("string()").endswith("is x2 and no more of it.")
