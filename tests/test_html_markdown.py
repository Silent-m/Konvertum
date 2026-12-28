"""Tests for HTML and Markdown output and for cancelling a conversion. Run with: python -m pytest"""
import base64
import re
import sys
import threading
import time
from html.parser import HTMLParser
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from test_fb2_to_docx import fb2, png  # noqa: E402

BODY = ('<title><p>Иван Петров</p><p>Сказка</p></title>'
        '<epigraph><p>Эпиграф.</p><text-author>Автор</text-author></epigraph>'
        '<section><title><p>Глава 1</p></title>'
        '<p>Первый абзац<a l:href="#n1" type="note">[1]</a> с <strong>жирным</strong> и <emphasis>курсивом</emphasis>.</p>'
        '<p>- 1. # * _ [ссылка] &lt;тег&gt; | ~</p>'
        '<p><a l:href="https://example.org/a b">сайт</a> и <a l:href="https://example.org/">ещё</a>.</p>'
        '<image l:href="#pic.png"/>'
        '<poem><stanza><v>Строка один</v><v>Строка два</v></stanza></poem>'
        '<section><title><p>Раздел 1.1</p></title><p>Текст.</p></section></section>'
        '<section><title><p>Глава 2</p></title>'
        '<table><tr><th>А</th><th>Б</th></tr><tr><td>1</td><td>2</td></tr></table>'
        '<table><tr><td colspan="2">общая</td></tr><tr><td>x</td><td>y</td></tr></table>'
        '</section>')
NOTES = '<section id="n1"><title><p>1</p></title><p>Текст сноски.</p><p>Второй абзац.</p></section>'
PICTURE = f'<binary id="pic.png" content-type="image/png">{base64.b64encode(png(4, 3)).decode()}</binary>'


def book(tmp_path, fmt, **options):
    src = tmp_path / "Сказка.fb2"
    src.write_text(fb2(BODY, NOTES, extra=PICTURE), encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / f"Сказка.{fmt}", report=report, options=m.Options(**options))
    return out, report


class Checker(HTMLParser):
    """Collects ids, links and open/close balance of an HTML page."""
    VOID = {"meta", "img", "br", "link"}

    def __init__(self):
        super().__init__()
        self.ids, self.links, self.stack, self.images = set(), [], [], []

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if "id" in attrs:
            assert attrs["id"] not in self.ids
            self.ids.add(attrs["id"])
        if tag == "a" and "href" in attrs:
            self.links.append(attrs["href"])
        if tag == "img":
            self.images.append(attrs["src"])
        if tag not in self.VOID:
            self.stack.append(tag)

    def handle_endtag(self, tag):
        if tag in self.VOID:
            return
        assert self.stack and self.stack.pop() == tag


def test_formats_offered():
    assert "html" in m.FORMATS and "md" in m.FORMATS
    assert "html" in m.EPUB_FORMATS and "md" in m.EPUB_FORMATS
    assert m.default_output("книга.fb2.zip", "md").name == "книга.md"


def test_html(tmp_path):
    out, report = book(tmp_path, "html")
    assert report == []
    text = out.read_text(encoding="utf-8")
    assert text.startswith("<!DOCTYPE html>") and '<html lang="ru">' in text
    page = Checker()
    page.feed(text)
    assert page.stack == []
    for link in page.links:  # every link inside the page leads somewhere
        assert link.startswith("https://") or link[1:] in page.ids, link
    assert any(link.startswith("https://example.org/a") for link in page.links)
    assert len(page.images) == 1 and page.images[0].startswith("data:image/png;base64,")
    assert "epub:" not in text and ".xhtml" not in text
    assert text.index("Содержание") < text.index("Глава 1</h1>")
    assert text.index("Сказка</h1>") < text.index("Содержание")  # contents after the title
    assert "Текст сноски." in text and "Примечания" in text
    assert 'colspan="2"' in text
    assert list(tmp_path.glob("~*")) == []


def test_html_settings(tmp_path):
    out, _ = book(tmp_path, "html", toc=False, pictures=False, title_page=False, font="Georgia",
                  font_size=14, page_breaks=1, blue_links=True)
    text = out.read_text(encoding="utf-8")
    assert "Содержание" not in text and "<img" not in text and "Иван Петров" not in text
    assert 'font-family: "Georgia"' in text and "font-size: 14pt" in text
    assert "break-before: page" in text


def test_markdown(tmp_path):
    out, report = book(tmp_path, "md")
    assert report == []
    text = out.read_text(encoding="utf-8")
    assert out.read_bytes().count(b"\r\n") == text.count("\n")  # Windows line ends
    lines = text.splitlines()
    assert "# Иван Петров<br>Сказка" in lines
    assert "> Эпиграф." in lines and "> *Автор*" in lines
    assert "# Глава 1" in lines and "## Раздел 1.1" in lines
    assert "- [Глава 1](#глава-1)" in lines and "    - [Раздел 1.1](#раздел-11)" in lines
    assert text.index("# Содержание") > text.index("Сказка")
    assert "Первый абзац[^1] с **жирным** и *курсивом*." in lines
    assert "[^1]: Текст сноски." in lines and "    Второй абзац." in lines
    assert r"\- 1. # \* \_ \[ссылка\] \<тег\> \| \~" in lines
    assert "[ещё](<https://example.org/>)" in text
    assert "сайт и" in text  # a link with a space cannot be written; its text stays
    assert "Строка один\\" in lines and "Строка два" in lines
    assert "| А | Б |" in lines and "|---|---|" in lines
    assert '<tr><td colspan="2">общая</td></tr>' in lines
    assert "![](<Сказка_files/img1.png>)" in lines
    assert (tmp_path / "Сказка_files" / "img1.png").read_bytes().startswith(b"\x89PNG")
    assert list(tmp_path.glob("~*")) == []


def test_markdown_replaces_only_its_own_pictures(tmp_path):
    folder = tmp_path / "Сказка_files"
    folder.mkdir()
    (folder / "img1.png").write_bytes(b"old")
    (folder / "mine.txt").write_text("keep me")
    book(tmp_path, "md")
    assert (folder / "img1.png").read_bytes().startswith(b"\x89PNG")
    assert (folder / "mine.txt").read_text() == "keep me"


def test_markdown_without_pictures_makes_no_folder(tmp_path):
    book(tmp_path, "md", pictures=False)
    assert not (tmp_path / "Сказка_files").exists()
    assert sorted(p.name for p in tmp_path.iterdir()) == ["Сказка.fb2", "Сказка.md"]


def test_epub_to_html_and_markdown(tmp_path):
    from test_fb2_to_docx import HAND_PAGES, make_epub
    src = make_epub(tmp_path / "tale.epub", HAND_PAGES)
    assert "Глава первая" in m.convert_file(src, tmp_path / "tale.html").read_text(encoding="utf-8")
    assert "# Глава первая" in m.convert_file(src, tmp_path / "tale.md").read_text(encoding="utf-8")


@pytest.fixture
def cancel_request():
    m.fb2_cancel.REQUEST.clear()
    yield m.fb2_cancel.REQUEST
    m.fb2_cancel.REQUEST.clear()


def test_cancel_stops_conversion_and_leaves_nothing(tmp_path, monkeypatch, cancel_request):
    src = tmp_path / "book.fb2"
    src.write_text(fb2(BODY, NOTES, extra=PICTURE), encoding="utf-8")
    out = tmp_path / "book.md"
    started = threading.Event()
    real = m.write_result

    def slow(src, part, *args, **kwargs):
        real(src, part, *args, **kwargs)  # the temporary result is written ...
        started.set()
        while True:  # ... and the conversion "takes very long", until Cancel
            m.fb2_cancel.check()
            time.sleep(0.01)
    monkeypatch.setattr(m, "write_result", slow)
    result = []

    def work():
        try:
            m.convert_file(src, out)
        except m.Cancelled:
            result.append("cancelled")
    worker = threading.Thread(target=work, daemon=True)
    worker.start()
    assert started.wait(10)
    assert any(p.name.startswith("~") for p in tmp_path.iterdir())
    m.fb2_cancel.REQUEST.set()
    worker.join(10)
    assert result == ["cancelled"] and not out.exists()
    assert [p.name for p in tmp_path.iterdir()] == ["book.fb2"]  # temporary file and pictures removed
    assert not m.IN_PROGRESS


def test_cancel_many_keeps_books_done(tmp_path, monkeypatch, cancel_request):
    for n in range(3):
        (tmp_path / f"b{n}.fb2").write_text(fb2(BODY), encoding="utf-8")
    plan = m.plan_batch(m.find_books([tmp_path]), tmp_path / "out", "txt")
    second = threading.Event()
    real = m.convert_file

    def convert(src, out, **kwargs):
        if src.name == "b1.fb2":
            second.set()
            while True:
                m.fb2_cancel.check()
                time.sleep(0.01)
        return real(src, out, **kwargs)
    monkeypatch.setattr(m, "convert_file", convert)
    outcome = ([], [], [])
    caught = []

    def work():
        try:
            m.convert_many(plan, outcome=outcome)
        except m.Cancelled:
            caught.append(True)
    worker = threading.Thread(target=work, daemon=True)
    worker.start()
    assert second.wait(10)
    m.fb2_cancel.REQUEST.set()
    worker.join(10)
    assert caught == [True]
    assert [src.name for src, _ in outcome[0]] == ["b0.fb2"] and outcome[2] == []
    assert sorted(p.name for p in (tmp_path / "out").iterdir()) == ["b0.txt"]


def test_window_texts_in_russian():
    import fb2_i18n
    source = (Path(m.__file__).parent / "fb2_gui.py").read_text(encoding="utf-8")
    for key in ("Cancel", "Cancelling…", "Cancelled. Nothing was saved.", "Markdown text",
                "Cancelled: {done} converted, {kept} skipped, {failed} failed, {left} left unprocessed.",
                "The conversion was cancelled. Files left unprocessed: {count}."):
        assert key in fb2_i18n.RU and f'"{key}"' in source, key
    assert re.search(r"HTML or Markdown file", source)


# ---------- Markdown files that are hard for the Markdown library ----------
def test_markdown_paragraph_with_thousands_of_links_is_quick(tmp_path):
    src = tmp_path / "links.md"
    src.write_text("[link](http://example.com/a) " * 4000, encoding="utf-8")
    start = time.monotonic()
    m.convert_file(src, tmp_path / "links.fb2")
    assert time.monotonic() - start < 20
    assert (tmp_path / "links.fb2").read_text(encoding="utf-8").count('l:href="http://example.com/a"') == 4000


def test_markdown_links_never_closed_are_quick_and_shown_as_written(tmp_path):
    src = tmp_path / "open.md"
    src.write_text("[a](" * 20000 + "end", encoding="utf-8")
    start = time.monotonic()
    m.convert_file(src, tmp_path / "open.txt")
    assert time.monotonic() - start < 20
    assert "[a](" * 20000 + "end" in (tmp_path / "open.txt").read_text(encoding="utf-8")


def markdown_text(tmp_path, text):
    (tmp_path / "x.md").write_text(text, encoding="utf-8")
    return m.convert_file(tmp_path / "x.md", tmp_path / "x.txt").read_text(encoding="utf-8")


def test_a_few_open_links_are_left_to_the_markdown_library(tmp_path):
    assert "Text [a](b and c and (e)." in markdown_text(tmp_path, "Text [a](b and [c](d) and (e).")


def test_links_among_many_open_ones_are_still_links():
    import html_to_fb2
    html = html_to_fb2.markdown_html("[x](y " * 60 + "[good](there) " + "[x](y " * 60 + "\n\n" + "[x](y " * 60 + "[one](two)")
    assert html.count("<a ") == 2 and html.count("[x](y") == 180 and "\\" not in html


@pytest.mark.parametrize("before, after", [("```\n", "```\n"), ("~~~\n", "~~~\n"), ("<pre>\n", "</pre>\n"), ("    ", "")])
def test_code_in_markdown_stays_as_it_is(tmp_path, before, after):
    lines = ["x = a[i](b"] * 60 + ["gcc a.c \\", "-o b", "::: x", "end"]
    code = "".join(f"    {line}\n" for line in lines) if not after else before + "\n".join(lines) + "\n" + after
    found = [line.strip() for line in markdown_text(tmp_path, f"Text.\n\n{code}\nMore.").splitlines()]
    assert [line for line in found if line in lines] == lines


def test_code_inside_a_markdown_paragraph_stays_as_it_is(tmp_path):
    assert markdown_text(tmp_path, "See `a[i](b` " * 60).count("a[i](b") == 60


def test_a_backslash_at_the_end_of_a_markdown_line_begins_a_new_line():
    import html_to_fb2
    html = html_to_fb2.markdown_html("One\\\ntwo\\\\\nthree\n\n::: note\nFour.\n:::\n")
    assert re.sub(r"\s+", " ", html).strip() == "<p>One<br> two\\ three</p> <p>Four.</p>"


def test_markdown_nested_far_too_deep_is_refused_at_once(tmp_path):
    src = tmp_path / "deep.md"
    src.write_text("".join("\t" * i + "- x\n" for i in range(2000)), encoding="utf-8")
    start = time.monotonic()
    with pytest.raises(m.ConversionError, match="nested too deeply"):
        m.convert_file(src, tmp_path / "deep.fb2")
    assert time.monotonic() - start < 10


def test_markdown_paragraph_with_far_too_many_marks_is_refused(tmp_path):
    src = tmp_path / "marks.md"
    src.write_text("*a* " * 40000, encoding="utf-8")
    with pytest.raises(m.ConversionError, match="too many marks"):
        m.convert_file(src, tmp_path / "marks.fb2")


def test_long_markdown_lists_and_books_are_not_refused():
    import html_to_fb2
    html_to_fb2.check_markdown_size("- [a](b) *c*\n" * 100_000, "list.md")  # each line is read on its own
    html_to_fb2.check_markdown_size("Line *one* here.\nAnother _line_.\n\n" * 50_000, "book.md")
    html_to_fb2.check_markdown_size("Text.\n\n" + "        code\n" * 50_000, "code.md")  # indented code
