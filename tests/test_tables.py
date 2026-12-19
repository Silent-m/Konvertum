"""Tests for tables with cells joined over whole rows and tables inside table cells, and for
EPUB pages whose broken markup leaves the text outside the body. Run with: python -m pytest"""
import sys
import zipfile
from pathlib import Path

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def fb2_table(path):
    root = etree.parse(str(path)).getroot()
    table = root.find(f".//{FB}table")
    return [[("".join(td.itertext()).split(), td.get("rowspan"), td.get("colspan")) for td in tr]
            for tr in table]


def word_table(path):
    """A Word file with a 4 x 3 table: column 1 joined over rows 1 to 3, a block of 2 x 2 cells at
    the top right (so the second row has no cells of its own), and a table inside the last cell."""
    from docx import Document
    doc = Document()
    doc.add_paragraph("Before")
    table = doc.add_table(rows=4, cols=3)
    for r in range(4):
        for c in range(3):
            table.cell(r, c).text = f"r{r}c{c}"
    table.cell(0, 0).merge(table.cell(2, 0)).text = "V3"
    table.cell(0, 1).merge(table.cell(1, 2)).text = "BLOCK"
    cell = table.cell(3, 2)
    cell.text = "intro"
    inner = cell.add_table(rows=2, cols=2)
    for r in range(2):
        for c in range(2):
            inner.cell(r, c).text = f"in{r}{c}"
    cell.add_paragraph("outro")
    doc.add_paragraph("After")
    doc.save(path)


def test_word_row_without_cells_of_its_own(tmp_path):
    word_table(tmp_path / "t.docx")
    out = m.convert_file(tmp_path / "t.docx", tmp_path / "t.fb2")
    assert fb2_table(out) == [
        [(["V3"], "2", None), (["BLOCK"], None, "2")],
        [(["r2c1"], None, None), (["r2c2"], None, None)],
        [(["r3c0"], None, None), (["r3c1"], None, None), (["intro", "in00", "in01", "in10", "in11", "outro"], None, None)],
    ]
    m.convert_file(out, tmp_path / "back.docx")  # the table can be made again


def test_web_page_row_without_cells_of_its_own(tmp_path):
    src = tmp_path / "t.html"
    src.write_text("<html><body><table><tr><td rowspan='3'>V</td><td rowspan='2'>B</td></tr><tr></tr>"
                   "<tr><td>x</td></tr></table></body></html>", encoding="utf-8")
    out = m.convert_file(src, tmp_path / "t.fb2")
    assert fb2_table(out) == [[(["V"], "2", None), (["B"], None, None)], [(["x"], None, None)]]


def test_rtf_table_inside_a_table_cell(tmp_path):
    src = tmp_path / "t.rtf"
    src.write_text(r"{\rtf1\ansi\pard Before\par"
                   r"\trowd\cellx2000\cellx4000\pard\intbl A\cell\pard\intbl outer\par"
                   r"\pard\intbl\itap2 in1\nestcell in2\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}"
                   r"{\nonesttables\par}\pard\intbl\itap1 last\cell\row\pard After\par}", encoding="ascii")
    out = m.convert_file(src, tmp_path / "t.fb2")
    assert fb2_table(out) == [[(["A"], None, None), (["outer", "in1", "in2", "last"], None, None)]]


def test_rtf_row_without_cells_of_its_own(tmp_path):
    src = tmp_path / "t.rtf"
    row = r"\trowd\clvmgf\cellx2000\clvmgf\cellx4000\pard\intbl {}\cell\pard\intbl {}\cell\row"
    cont = r"\trowd\clvmrg\cellx2000\clvmrg\cellx4000\pard\intbl\cell\pard\intbl\cell\row"
    last = r"\trowd\clvmrg\cellx2000\cellx4000\pard\intbl\cell\pard\intbl x\cell\row"
    src.write_text(r"{\rtf1\ansi\pard Before\par" + row.replace("{}", "V", 1).replace("{}", "B", 1) + cont + last
                   + r"\pard After\par}", encoding="ascii")
    out = m.convert_file(src, tmp_path / "t.fb2")
    assert fb2_table(out) == [[(["V"], "2", None), (["B"], None, None)], [(["x"], None, None)]]


def test_epub_page_with_text_outside_its_body(tmp_path):
    book = tmp_path / "book.fb2"
    book.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info>'
                    '<book-title>T</book-title><lang>en</lang></title-info></description><body>'
                    '<section><title><p>One</p></title><p>First chapter text.</p></section>'
                    '<section><title><p>Two</p></title><p>Second chapter text.</p></section></body></FictionBook>',
                    encoding="utf-8")
    epub = m.convert_file(book, tmp_path / "book.epub")
    broken = tmp_path / "broken.epub"
    with zipfile.ZipFile(epub) as zin, zipfile.ZipFile(broken, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info)
            if b"Second chapter text" in data:
                data = data.replace(b"<body", b"<body <<", 1)  # the body tag is broken
            zout.writestr(info, data)
    report = []
    out = m.convert_file(broken, tmp_path / "broken.txt", report=report)
    assert "Second chapter text." in out.read_text(encoding="utf-8")
    assert any("has errors; it was read as far as possible" in line for line in report)


MD_BOOK = ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">'
           '<description><title-info><book-title>T</book-title><lang>en</lang></title-info></description>'
           '<body><section><title><p>One</p></title><p>Text.</p>{}</section></body></FictionBook>')


def markdown_of(tmp_path, table):
    src = tmp_path / "t.fb2"
    src.write_text(MD_BOOK.format(table), encoding="utf-8")
    out = m.convert_file(src, tmp_path / "t.md")
    return out, out.read_text(encoding="utf-8")


def test_markdown_joined_cells_keep_their_formatting(tmp_path):
    out, text = markdown_of(tmp_path, '<table><tr><th colspan="2"><strong>Bold</strong> head</th></tr>'
                                      '<tr><td>A | B &amp; <emphasis>C</emphasis></td>'
                                      '<td><a l:href="https://example.org/">site</a></td></tr></table>')
    assert '<th colspan="2"><strong>Bold</strong> head</th>' in text
    assert "<td>A | B &amp; <em>C</em></td>" in text
    assert '<a href="https://example.org/">site</a>' in text
    assert "**" not in text.split("<table>")[1] and "\\|" not in text


def test_markdown_table_without_header_row(tmp_path):
    out, text = markdown_of(tmp_path, "<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>")
    assert "|---|" not in text and "<tr><td>a</td><td>b</td></tr>" in text
    back = m.convert_file(out, tmp_path / "back.fb2")
    assert fb2_table(back) == [[(["a"], None, None), (["b"], None, None)], [(["c"], None, None), (["d"], None, None)]]
    root = etree.parse(str(back)).getroot()
    assert not root.findall(f".//{FB}th")


def test_markdown_table_with_header_row(tmp_path):
    out, text = markdown_of(tmp_path, "<table><tr><th>h1</th><th>h2</th></tr><tr><td>c</td><td>d</td></tr></table>")
    assert "| h1 | h2 |" in text and "|---|---|" in text and "<table>" not in text
    root = etree.parse(str(m.convert_file(out, tmp_path / "back.fb2"))).getroot()
    assert [c.tag.split("}")[1] for c in root.find(f".//{FB}table").iter() if c.tag.split("}")[1] in ("th", "td")] \
        == ["th", "th", "td", "td"]


def test_paragraphs_and_tables_inside_an_fb2_table_cell(tmp_path):
    """Not allowed in FB2, but found in some books: the text is kept in order, with spaces, in every format."""
    src = tmp_path / "t.fb2"
    src.write_text(MD_BOOK.format('<table><tr><td>A</td><td><p>First</p><p><strong>Second</strong></p>'
                                  '<table><tr><td>in1</td><td>in2</td></tr></table>last</td></tr></table>'),
                   encoding="utf-8")
    html = m.convert_file(src, tmp_path / "t.html").read_text(encoding="utf-8")
    assert "<td>First <strong>Second</strong> in1 in2 last</td>" in html
    back = m.convert_file(m.convert_file(src, tmp_path / "t.docx"), tmp_path / "back.fb2")
    assert fb2_table(back) == [[(["A"], None, None), (["First", "Second", "in1", "in2", "last"], None, None)]]


def wide_row(cells, first=""):
    return "<table><tr>" + first + "".join(f"<td>c{i}</td>" for i in range(cells)) + "</tr></table>"


def test_table_layout_keeps_at_most_63_columns():
    for cells in (62, 63, 64, 100, 3000):
        rows = list(etree.fromstring(wide_row(cells)))
        places, cols = m.table_layout(rows)
        assert cols == min(cells, m.MAX_COLUMNS)
        assert all(c < m.MAX_COLUMNS for _, _, c, _, cs in places)
        assert len({(r, c) for _, r, c, _, _ in places}) == len(places)  # one cell per place
        text = " ".join("".join(cell.itertext()) for cell, *_ in places).split()
        assert text == [f"c{i}" for i in range(cells)]  # nothing lost, in order


def test_table_layout_with_joined_cells_keeps_at_most_63_columns():
    rows = list(etree.fromstring(wide_row(100, '<td colspan="5">wide</td>')
                                 .replace("<tr>", '<tr><td rowspan="2">tall</td>', 1)
                                 .replace("</table>", "<tr>" + "<td>x</td>" * 80 + "</tr></table>")))
    places, cols = m.table_layout(rows)
    assert cols == m.MAX_COLUMNS
    assert all(c + cs <= m.MAX_COLUMNS for _, _, c, _, cs in places)
    assert len({(r, c) for _, r, c, _, _ in places}) == len(places)
    assert "".join(places[-1][0].itertext()).split().count("x") > 1


def test_a_row_of_100_cells_in_word_pdf_and_html(tmp_path):
    from docx import Document
    src = tmp_path / "wide.fb2"
    src.write_text(MD_BOOK.format(wide_row(100)), encoding="utf-8")
    table = Document(str(m.convert_file(src, tmp_path / "wide.docx"))).tables[0]
    assert len(table.columns) == m.MAX_COLUMNS
    assert table.cell(0, 0).text == "c0" and table.cell(0, 62).text.split() == [f"c{i}" for i in range(62, 100)]
    assert m.convert_file(src, tmp_path / "wide.pdf").stat().st_size > 0
    html = m.convert_file(src, tmp_path / "wide.html").read_text(encoding="utf-8")
    assert "<td>c99</td>" in html  # web pages have no such limit
