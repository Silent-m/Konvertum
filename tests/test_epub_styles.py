"""EPUB books: poems, quotes, epigraphs, subtitles and signatures marked by the names of their styles."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import epub_to_fb2  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from test_packed_limits import epub  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def book(tmp_path, body):
    src = epub(tmp_path / "a.epub", [("one.xhtml", body)])
    out = m.convert_file(src, tmp_path / "a.fb2")
    from lxml import etree
    return etree.parse(str(out)).getroot()


def tags(root, name):
    return list(root.iter(FB + name))


def text(el):
    return " ".join("".join(el.itertext()).split())


@pytest.mark.parametrize("classes", ["poem", "poem1", "stihi", "verse", "poetry2"])
def test_poem_blocks_with_numbered_class_names(tmp_path, classes):
    root = book(tmp_path, f'<div class="{classes}"><div class="stanza1"><p>Строка один</p><p>Строка два</p></div>'
                          f'<div class="stanza1"><p>Строка три</p></div><p class="text-author">Автор</p></div>')
    poem = tags(root, "poem")
    assert len(poem) == 1 and len(tags(poem[0], "stanza")) == 2 and len(tags(poem[0], "v")) == 3
    assert text(tags(poem[0], "text-author")[0]) == "Автор"


def test_lines_of_verse_one_by_one_become_a_poem(tmp_path):
    root = book(tmp_path, '<p>Перед стихами.</p><p class="v">Мороз и солнце;</p><p class="v">день чудесный!</p>'
                          '<p class="empty-line"> </p><p class="v1">Ещё ты дремлешь,</p><p class="v1">друг прелестный</p>'
                          '<p>После стихов.</p>')
    poem = tags(root, "poem")
    assert len(poem) == 1
    assert [[text(v) for v in tags(s, "v")] for s in tags(poem[0], "stanza")] == [
        ["Мороз и солнце;", "день чудесный!"], ["Ещё ты дремлешь,", "друг прелестный"]]
    paragraphs = [text(p) for p in tags(root, "p") if p.getparent().tag == FB + "section"]
    assert paragraphs == ["Перед стихами.", "После стихов."]


def test_a_single_line_marked_as_verse_stays_a_paragraph(tmp_path):
    root = book(tmp_path, '<p class="v">Одна строка.</p><p>Текст.</p>')
    assert not tags(root, "poem") and [text(p) for p in tags(root, "p")][-2:] == ["Одна строка.", "Текст."]


@pytest.mark.parametrize("cls, kind", [("epigraph2", "cite"), ("epigraph-text", "cite"), ("citation", "cite"),
                                       ("quote1", "cite"), ("subtitle1", "subtitle"), ("subhead", "subtitle")])
def test_quotes_epigraphs_and_subtitles_with_other_class_names(tmp_path, cls, kind):
    root = book(tmp_path, f'<p>Начало.</p><p class="{cls}">Особый абзац.</p><p>Конец.</p>')
    assert any(text(el) == "Особый абзац." for el in tags(root, kind))


def test_class_names_and_their_roles():
    assert epub_to_fb2.roles("body-text12 poem2") == {"poem"}
    assert epub_to_fb2.roles("v") == {"v"} and epub_to_fb2.roles("verse-line") == {"v"}
    assert epub_to_fb2.roles("version poems-list avatar") == set()  # words that only look alike
    assert epub_to_fb2.roles("text-author") == {"text-author"}
