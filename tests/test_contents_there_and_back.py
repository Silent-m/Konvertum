"""The table of contents in documents, and what becomes of it when a file that Konvertum made is converted once more."""
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

TEXT = "# One\n\nFirst words.\n\n# Two\n\nSecond words.\n\n# Three\n\nThird words.\n"
BOOK = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info>'
        "<book-title>T</book-title><lang>ru</lang></title-info></description><body>"
        + "".join(f"<section><title><p>Глава {n}</p></title><p>Слова главы {n}.</p></section>" for n in (1, 2, 3)) + "</body></FictionBook>")


def source(tmp_path, kind):
    src = tmp_path / ("a." + kind)
    src.write_text(TEXT if kind == "md" else BOOK, encoding="utf-8")
    return src


def breaks(path):
    return sum(br.get(qn("w:type")) == "page" for br in Document(str(path)).element.body.iter(qn("w:br")))


def test_no_page_break_after_the_contents_of_a_document_but_of_a_book(tmp_path):
    options = m.Options(title_page=False)
    for kind, count in (("md", 0), ("fb2", 1)):
        m.convert_file(source(tmp_path, kind), tmp_path / "out.docx", options=options, report=[])
        assert breaks(tmp_path / "out.docx") == count, kind


@pytest.mark.parametrize("kind, name", [("md", "Contents"), ("fb2", "Содержание")])
@pytest.mark.parametrize("middle", ["docx", "odt", "rtf"])
@pytest.mark.parametrize("last", ["fb2", "txt", "md"])
def test_the_heading_goes_with_the_old_contents(tmp_path, kind, name, middle, last):
    m.convert_file(source(tmp_path, kind), tmp_path / f"b.{middle}", report=[])
    m.convert_file(tmp_path / f"b.{middle}", tmp_path / f"c.{last}", report=[])
    text = (tmp_path / f"c.{last}").read_text(encoding="utf-8")
    assert text.count(name) == (last == "md" and kind == "fb2")  # a Markdown file has a list of its own, if the file had one
    assert ("Third words." if kind == "md" else "Слова главы 3.") in text


def test_a_chapter_called_contents_stays(tmp_path):
    src = tmp_path / "a.md"
    src.write_text(TEXT + "\n# Contents\n\nWhat the box holds.\n", encoding="utf-8")
    m.convert_file(src, tmp_path / "b.rtf", report=[])
    m.convert_file(tmp_path / "b.rtf", tmp_path / "c.fb2", report=[])
    text = (tmp_path / "c.fb2").read_text(encoding="utf-8")
    assert text.count("Contents") == 1 and "What the box holds." in text


def test_what_follows_the_old_contents_is_no_author(tmp_path):
    src = Path(__file__).resolve().parent / "word97-figures.doc"
    m.convert_file(src, tmp_path / "a.fb2", report=[])
    assert "List of figures" in (tmp_path / "a.fb2").read_text(encoding="utf-8")
