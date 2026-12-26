"""Text in unusual places of a book stays in the results."""
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent))
sys.path.insert(0, str(HERE))
import fb2_to_docx as m  # noqa: E402
from test_kept_parts import fb2_of, lines, odt  # noqa: E402

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
MESSAGE = "Text outside the paragraphs of the book was put into paragraphs of its own."


@pytest.mark.parametrize("before, after", [
    ("<section>a<strong>b</strong> c<p>d</p>e</section>",
     "<section><p>a<strong>b</strong> c</p><p>d</p><p>e</p></section>"),
    ("<section><p>a</p><image /><td>1</td><th>2</th></section>",
     "<section><p>a</p><image /><table><tr><td>1</td><th>2</th></tr></table></section>"),
    ("<section><tr><td>1</td></tr><tr><td>2</td></tr></section>",
     "<section><table><tr><td>1</td></tr><tr><td>2</td></tr></table></section>"),
    ("<table>x<tr>y<td>1</td></tr><td>2</td></table>",
     "<table><tr><td>x</td></tr><tr><td>y</td><td>1</td></tr><tr><td>2</td></tr></table>"),
    ("<poem>a<stanza>b<v>c</v></stanza></poem>",
     "<poem><stanza><v>a</v></stanza><stanza><v>b</v><v>c</v></stanza></poem>"),
])
def test_text_outside_the_paragraphs_of_an_fb2_book(before, after):
    root = m.ET.fromstring(f"<F><body>{before}</body></F>")
    assert m.tidy_blocks(root) == [MESSAGE]
    assert m.ET.tostring(root, encoding="unicode") == f"<F><body>{after}</body></F>"
    assert m.tidy_blocks(root) == []


def test_verses_and_subtitles_of_stanzas_in_markdown(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><body><section><v>alone</v><poem>'
                   "<stanza><subtitle>name</subtitle><v>line</v></stanza></poem></section></body></FictionBook>")
    m.convert_file(src, tmp_path / "a.md")
    assert "alone" in (tmp_path / "a.md").read_text() and "**name**\\\nline" in (tmp_path / "a.md").read_text()


def test_only_a_nickname_is_the_author_in_word(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><author>'
                   "<nickname>Nick</nickname></author><book-title>T</book-title></title-info></description>"
                   "<body><section><p>x</p></section></body></FictionBook>")
    m.convert_file(src, tmp_path / "a.docx")
    assert Document(tmp_path / "a.docx").core_properties.author == "Nick"


def page(tmp_path, body):
    src = tmp_path / "a.html"
    src.write_text(f"<html><body><p>first</p>{body}</body></html>", encoding="utf-8")
    return lines(fb2_of(src))


def test_lists_and_captions_of_web_pages(tmp_path):
    assert page(tmp_path, "<ul>a<li>b</li>c<p>d</p>e</ul><menu><li>f</li></menu>") == \
        ["first", "a", "• b", "c", "d", "e", "• f"]
    assert page(tmp_path, "<table><caption>name</caption><tr><td>1</td></tr></table>") == ["first", "name", "1"]


def test_a_page_inside_a_form_is_read(tmp_path):
    assert page(tmp_path, "<form><p>text</p><input value=x><button>go</button></form>") == ["first", "text"]
    assert page(tmp_path, "<form><label>Search</label><input value=x></form>") == ["first"]


def test_rows_and_cells_in_content_controls(tmp_path):
    def cell(text):
        return f"<w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>"

    def control(content):
        return f"<w:sdt><w:sdtContent>{content}</w:sdtContent></w:sdt>"
    doc = Document()
    doc.add_paragraph("first")
    doc.element.body.insert(1, parse_xml(
        f"<w:tbl {W}><w:tblGrid/>" + control(f"<w:tr>{cell(1)}{control(cell(2))}</w:tr>") + "</w:tbl>"))
    doc.element.body.insert(2, parse_xml(
        f"<w:p {W}><w:r><w:ruby><w:rt><w:r><w:t>small</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r>"
        "</w:rubyBase></w:ruby></w:r></w:p>"))
    doc.save(tmp_path / "a.docx")
    assert lines(fb2_of(tmp_path / "a.docx")) == ["first", "1", "2", "base (small)"]


def test_last_row_of_an_rtf_table_without_its_end(tmp_path):
    src = tmp_path / "a.rtf"
    src.write_text(r"{\rtf1\ansi a\par\trowd\cellx100\pard\intbl b\cell\pard c\par}")
    assert lines(fb2_of(src)) == ["a", "b", "c"]


def test_shapes_fields_and_bibliography_of_odt(tmp_path):
    odt(tmp_path / "a.odt",
        '<text:p>a<text:bibliography-mark>[1]</text:bibliography-mark><!-- no --><text:page-number>7</text:page-number>'
        '</text:p><text:p><draw:custom-shape><text:p>b</text:p></draw:custom-shape></text:p>'
        '<draw:g><draw:rect><text:p>c</text:p></draw:rect><draw:rect><text:p/></draw:rect></draw:g>'
        '<text:bibliography><text:bibliography-source/><text:index-body><text:index-title><text:p>d</text:p>'
        '</text:index-title><text:p>e</text:p></text:index-body></text:bibliography>')
    assert lines(fb2_of(tmp_path / "a.odt")) == ["a[1]", "b", "c", "d", "e"]
