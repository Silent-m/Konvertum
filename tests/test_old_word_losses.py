"""Old Word files: rows of headings, letters struck out twice, note marks from a font of signs, lists whose level only their
style tells, templates, and empty lines inside program code."""
import struct
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import book_extras as extras  # noqa: E402
import doc_to_fb2  # noqa: E402
import fb2_to_docx as m  # noqa: E402


def sprm(code, data):
    return struct.pack("<H", code) + data


def test_letters_struck_out_twice():
    assert doc_to_fb2.char_props(sprm(0x2A53, b"\1")).get("ss") is True
    assert doc_to_fb2.char_props(sprm(0x2A53, b"\0")).get("ss") is False


def test_a_row_of_headings():
    assert doc_to_fb2.para_props(sprm(0x3404, b"\1")).get("heads") is True


def test_a_note_mark_from_a_font_of_signs():
    class Doc:
        text = ""
    builder = doc_to_fb2.Builder.__new__(doc_to_fb2.Builder)
    builder.font = lambda number: "Wingdings"
    assert builder.sign_of("(", {"sign": (1, 0xF0AB)}) == "★"
    assert builder.sign_of("\uf0ab", {"font": 1}) == "★"
    assert builder.sign_of("*", {"font": 1}) == "*"


def test_the_level_of_a_list_from_the_name_of_its_style():
    assert extras.level_by_name(["List Bullet 2"]) == 1 and extras.level_by_name(["list number 5", "Normal"]) == 4
    assert extras.level_by_name(["List Bullet"]) == extras.level_by_name(["Body"]) == extras.level_by_name([]) == 0


def test_templates_are_read_like_documents():
    assert m.kind_of(Path("a.dot")) == "doc" and "docx" in m.formats_for(Path("a.dot"))


@pytest.mark.parametrize("kind", ["PAGE", "COLUMN"])
def test_a_page_break_amid_a_paragraph_parts_the_words(tmp_path, kind):
    from docx import Document
    from docx.enum.text import WD_BREAK
    doc = Document()
    par = doc.add_paragraph("before")
    par.add_run().add_break(getattr(WD_BREAK, kind))
    par.add_run("after")
    doc.save(str(tmp_path / "a.docx"))
    for fmt in ("fb2", "md", "txt"):
        m.convert_file(tmp_path / "a.docx", tmp_path / f"a.{fmt}", report=[])
        assert "beforeafter" not in (tmp_path / f"a.{fmt}").read_text(encoding="utf-8")
