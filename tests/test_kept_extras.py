"""What a document has beyond FB2 stays in results that can show it: formulas, underlining, alignment, indents, lists,
table cells, picture sizes, comments, headers and footers and, if chosen, colours, fonts and text sizes."""
import io
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import parse_xml
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from PIL import Image

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent))
import book_extras as extras  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import office_math  # noqa: E402

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
NS = f'xmlns:w="{W[1:-1]}" xmlns:m="{M[1:-1]}"'
ROUTES = ("odt", "rtf", "epub", "html")


def text_run(text):
    return f"<m:r><m:t>{text}</m:t></m:r>"


FORMULA = (f'<m:oMath {NS}><m:f><m:num>{text_run("a+1")}</m:num><m:den>{text_run("b")}</m:den></m:f>{text_run("=")}'
           f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{text_run("x")}</m:e></m:rad></m:oMath>')


def numbering(doc, levels):
    """A new list in doc; levels: [(format, text, first number)]. Returns its number."""
    root = doc.part.numbering_part.element
    abstract, num = 700 + len(root), 700 + len(root)
    inner = "".join(f'<w:lvl w:ilvl="{n}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/>'
                    f'<w:pPr><w:ind w:left="{720 * (n + 1)}" w:hanging="360"/></w:pPr></w:lvl>'
                    for n, (fmt, text, start) in enumerate(levels))
    first = next(el for el in root if el.tag == W + "num")
    first.addprevious(parse_xml(f'<w:abstractNum {NS} w:abstractNumId="{abstract}">{inner}</w:abstractNum>'))
    root.append(parse_xml(f'<w:num {NS} w:numId="{num}"><w:abstractNumId w:val="{abstract}"/></w:num>'))
    return num


def item(holder, text, num, level=0):
    p = holder.add_paragraph(text)
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:numPr {NS}><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr>'))
    return p


@pytest.fixture(scope="module")
def source(tmp_path_factory):
    doc = Document()
    doc.core_properties.title = "Everything"
    doc.styles["Normal"].font.name = "Georgia"
    doc.styles["Normal"].font.size = Pt(12)
    doc.add_heading("First", 1)
    p = doc.add_paragraph("Plain and ")
    p.add_run("under").underline = True
    p.add_run(" lined.")
    doc.add_paragraph("In the middle").alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("On the right").alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p = doc.add_paragraph("Set in by two centimetres.")
    p.paragraph_format.left_indent = Cm(2)
    p = doc.add_paragraph("Only the first line is set in.")
    p.paragraph_format.first_line_indent = Cm(1)
    p = doc.add_paragraph()
    p.add_run("red").font.color.rgb = RGBColor(0xC0, 0, 0)
    p.add_run(" marked").font.highlight_color = WD_COLOR_INDEX.YELLOW
    p.add_run(" large").font.size = Pt(20)
    p.add_run(" other").font.name = "Arial"
    p.add_run(" small").font.small_caps = True
    ordered = numbering(doc, [("decimal", "%1.", 1), ("lowerLetter", "%2)", 1)])
    item(doc, "one", ordered)
    item(doc, "one a", ordered, 1)
    item(doc, "one b", ordered, 1)
    item(doc, "two", ordered)
    later = numbering(doc, [("decimal", "%1.", 5)])
    root = doc.part.numbering_part.element
    root[-1].append(parse_xml(f'<w:lvlOverride {NS} w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>'))
    item(doc, "plain between", numbering(doc, [("bullet", "\u2022", 1)]))
    item(doc, "five", later)
    doc.add_paragraph("Formula ")._p.append(parse_xml(FORMULA))
    p = doc.add_paragraph("Text with ")
    doc.add_comment(p.add_run("a place"), text="First line\nSecond line", author="Ann Other", initials="AO")
    p.add_run(" and an end.")
    table = doc.add_table(2, 2)
    cell = table.cell(0, 0)
    cell.text = "top one"
    cell.add_paragraph("top two").alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {NS} w:val="clear" w:color="auto" w:fill="CCFFCC"/>'))
    table.cell(0, 1).text = "in list:"
    item(table.cell(0, 1), "cell item", numbering(doc, [("bullet", "\u2022", 1)]))
    table.cell(1, 0).text = "outer"
    inner = table.cell(1, 0).add_table(1, 2)
    inner.cell(0, 0).text, inner.cell(0, 1).text = "inner one", "inner two"
    table.cell(1, 1).text = "last"
    data = io.BytesIO()
    Image.new("RGB", (400, 200), (200, 60, 60)).save(data, "PNG")
    shape = doc.add_paragraph().add_run().add_picture(io.BytesIO(data.getvalue()), width=Cm(4))
    shape._inline.docPr.set("descr", 'A red "field" & more')
    section = doc.sections[0]
    section.different_first_page_header_footer = True
    section.header.paragraphs[0].text = "Running head"
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("Page ")
    p._p.append(parse_xml(f'<w:fldSimple {NS} w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'))
    path = tmp_path_factory.mktemp("extras") / "source.docx"
    doc.save(path)
    return path


@pytest.fixture(scope="module")
def results(source):
    """{route: the Word document that the source has become by way of another format}."""
    options = m.Options(text_look=True)
    found = {}
    for route in ROUTES:
        between = source.with_name(f"between.{route}")
        m.convert_file(source, between, options=options, report=[])
        m.convert_file(between, source.with_name(f"by-{route}.docx"), options=options, report=[])
        found[route] = Document(source.with_name(f"by-{route}.docx"))
    return found


def para(doc, text):
    return next(p for p in doc.element.body.iter(W + "p") if "".join(t.text or "" for t in p.iter(W + "t")).strip() == text)


def run(doc, text):
    from docx.text.run import Run
    return Run(next(r for r in doc.element.body.iter(W + "r")
                    if "".join(t.text or "" for t in r.iter(W + "t")).strip() == text), None)


def prop(p, *path):
    return p.find("/".join(W + name for name in ("pPr",) + path))


@pytest.mark.parametrize("route", ROUTES)
def test_underlining_alignment_and_indents(results, route):
    doc = results[route]
    assert run(doc, "under").underline
    assert not run(doc, "lined.").underline
    assert prop(para(doc, "In the middle"), "jc").get(W + "val") == "center"
    assert prop(para(doc, "On the right"), "jc").get(W + "val") == "right"
    left = int(prop(para(doc, "Set in by two centimetres."), "ind").get(W + "left"))
    assert abs(left - 1134) < 20
    if route != "epub":  # e-books set in the first line of every paragraph by themselves
        first = int(prop(para(doc, "Only the first line is set in."), "ind").get(W + "firstLine"))
        assert abs(first - 567) < 20


@pytest.mark.parametrize("route", ROUTES)
def test_colours_fonts_and_sizes_when_chosen(results, route):
    doc = results[route]
    assert str(run(doc, "red").font.color.rgb) == "C00000"
    assert run(doc, "marked").font.highlight_color == WD_COLOR_INDEX.YELLOW
    # An e-book gives sizes as parts of the reader's own size, 11 points here and 12 in the source.
    assert abs(run(doc, "large").font.size.pt - (20 * 11 / 12 if route == "epub" else 20)) <= 0.5
    assert run(doc, "other").font.name == "Arial"
    assert run(doc, "small").font.small_caps
    assert run(doc, "lined.").font.name is None  # ordinary text has the look of the whole document
    assert "Georgia" in etree.tostring(doc.styles.element, encoding="unicode") or route == "epub"


@pytest.mark.parametrize("route", ROUTES)
def test_lists_are_real(results, route, tmp_path):
    doc = results[route]
    numbers = {}
    for text in ("one", "one a", "one b", "two", "plain between", "five", "cell item"):
        p = para(doc, text)  # the number is no part of the text
        numbers[text] = (prop(p, "numPr", "numId").get(W + "val"), prop(p, "numPr", "ilvl").get(W + "val"))
    assert numbers["one"] == numbers["two"]
    assert numbers["one a"] == numbers["one b"] and numbers["one a"][1] == "1"
    doc.save(tmp_path / "again.docx")
    m.convert_file(tmp_path / "again.docx", tmp_path / "again.txt")
    text = (tmp_path / "again.txt").read_text(encoding="utf-8")
    for line in ("1. one", "a) one a", "b) one b", "2. two", "\u2022 plain between", "5. five"):
        assert line in text


@pytest.mark.parametrize("route", ROUTES)
def test_table_cells(results, route):
    doc = results[route]
    one, two = para(doc, "top one"), para(doc, "top two")
    assert one.getparent() is two.getparent()
    assert prop(two, "jc").get(W + "val") == "center"
    assert one.getparent().find(f"{W}tcPr/{W}shd").get(W + "fill") == "CCFFCC"
    inner = para(doc, "inner one")
    assert sum(1 for _ in inner.iterancestors(W + "tbl")) == 2
    for tc in doc.element.body.iter(W + "tc"):
        assert tc[-1].tag == W + "p"  # Word asks for it


@pytest.mark.parametrize("route", ROUTES)
def test_picture_size_and_description(results, route):
    shape = results[route].inline_shapes[0]
    assert abs(shape.width - Cm(4)) < Cm(0.05) and abs(shape.height - Cm(2)) < Cm(0.05)
    assert shape._inline.docPr.get("descr") == 'A red "field" & more'


@pytest.mark.parametrize("route", ("odt", "epub", "html"))
def test_formula_stays_a_formula(results, route):
    math = results[route].element.body.find(f".//{M}oMath")
    assert math.find(M + "f") is not None and math.find(M + "rad") is not None
    assert "".join(t.text for t in math.iter(M + "t")) == "a+1b=x"


@pytest.mark.parametrize("route", ("odt", "rtf"))
def test_comments_headers_and_footers(results, route):
    doc = results[route]
    comment = next(iter(doc.comments))
    assert comment.author == "Ann Other"
    assert [p.text for p in comment.paragraphs] == ["First line", "Second line"]
    marks = [el.tag[len(W):] for el in doc.element.body.iter() if isinstance(el.tag, str) and "comment" in el.tag]
    assert marks == ["commentRangeStart", "commentRangeEnd", "commentReference"]
    between = para(doc, "Text with a place and an end.")
    inside = False
    text = ""
    for el in between.iter():
        inside = el.tag == W + "commentRangeStart" or inside and el.tag != W + "commentRangeEnd"
        text += el.text or "" if inside and el.tag == W + "t" else ""
    assert text == "a place"
    section = doc.sections[0]
    assert section.header.paragraphs[0].text == "Running head"
    footer = section.footer.paragraphs[0]
    assert footer.text.startswith("Page ") and footer.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert "PAGE" in etree.tostring(footer._p, encoding="unicode")
    assert section.different_first_page_header_footer


def test_comments_and_headers_in_the_packed_program(source, tmp_path, monkeypatch):
    import docx.parts.comments
    import docx.parts.hdrftr
    for part in (docx.parts.comments, docx.parts.hdrftr):  # the packed program has no folder docx/parts
        monkeypatch.setattr(part, "__file__", str(tmp_path / "parts" / "x.py"))
    m.convert_file(source, tmp_path / "x.odt", report=[])
    m.convert_file(tmp_path / "x.odt", tmp_path / "x.docx", report=[])
    doc = Document(tmp_path / "x.docx")
    assert len(list(doc.comments)) == 1 and doc.sections[0].header.paragraphs[0].text == "Running head"


@pytest.mark.parametrize("route", ("epub", "html"))
def test_comments_are_named_where_they_cannot_be_kept(source, tmp_path, route):
    report = []
    m.convert_file(source, tmp_path / f"x.{route}", report=report)
    assert any("1 comment(s)" in line for line in report)
    assert not any("formula" in line for line in report)


@pytest.mark.parametrize("kind", ("docx", "odt", "rtf", "epub", "html"))
def test_colours_fonts_and_sizes_are_left_out_if_chosen(source, tmp_path, kind):
    between = source if kind == "docx" else tmp_path / f"b.{kind}"
    if kind != "docx":
        m.convert_file(source, between, options=m.Options(text_look=True), report=[])
    out = tmp_path / ("x.html" if kind != "html" else "x.epub")
    m.convert_file(between, out, options=m.Options(text_look="never"), report=[])
    text = out.read_text(encoding="utf-8") if kind != "html" else "".join(
        z.read(n).decode() for z in [zipfile.ZipFile(out)] for n in z.namelist() if n.startswith("OEBPS/text"))
    body = text.split("</style>")[-1]
    assert not re.search(r"color:|font-family|font-size|small-caps|Arial|Georgia", body)
    assert "<u>under</u>" in body and "text-align:center" in body and "<ol>" in body


@pytest.mark.parametrize("fmt", ("fb2", "txt", "md"))
def test_formats_without_a_place_for_them_have_none_of_it(source, tmp_path, fmt):
    out = tmp_path / f"x.{fmt}"
    m.convert_file(source, out, options=m.Options(text_look=True), report=[])
    text = out.read_text(encoding="utf-8")
    assert "konvertum:extras" not in text and "C00000" not in text.upper()
    assert "one a" in text and "(a+1)/b" in text


def test_pdf_shows_them(source, tmp_path):
    pytest.importorskip("reportlab")
    report = []
    m.convert_file(source, tmp_path / "x.pdf", options=m.Options(text_look=True), report=report)
    assert (tmp_path / "x.pdf").stat().st_size > 5000
    assert not any("comment" in line or "formula" in line for line in report)


def test_fb2_file_cannot_bring_additions(tmp_path):
    src = tmp_path / "x.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:k="urn:konvertum:extras" '
                   'k:font="Evil"><description><title-info><book-title>T</book-title></title-info></description><body>'
                   '<section><p k:style="text-align:center" k:list="decimal 0 7 . x">one <k:look style="color:#ff0000">two'
                   '</k:look> <k:math mathml="&lt;math/&gt;">three</k:math></p></section></body>'
                   '<k:head kind="header" page="default"><k:line>Evil</k:line></k:head></FictionBook>', encoding="utf-8")
    for fmt in ("docx", "odt", "rtf", "epub", "html", "pdf"):
        m.convert_file(src, tmp_path / f"x.{fmt}", options=m.Options(text_look=True), report=[])
    html = (tmp_path / "x.html").read_text(encoding="utf-8")
    assert "<p>one two three</p>" in html
    assert "Evil" not in etree.tostring(Document(tmp_path / "x.docx").element, encoding="unicode")


def test_only_safe_values_are_used():
    assert extras.looks('color:#ff0000;color:red"onload=x;font-family:a"b;font-size:9999999pt;x:y') == {"color": "#ff0000"}
    assert extras.css({"font-family": "Times New Roman", "color": "url(x)"}) == "font-family:Times New Roman"
    assert extras.color("rgb(1,2,3)") == "#010203" and extras.color("rgba(1,2,3,0)") is None
    for bad in ("decimal 0 1 . a b", "decimal 9999999 1 . a", "x 0 1 . a", "decimal 0 1 <b> a", ""):
        assert extras.list_item(bad) is None
    assert office_math.from_text("no xml") is None
    made = office_math.from_text('<math xmlns="http://www.w3.org/1998/Math/MathML"><mi onclick="x" href="y">a</mi>'
                                 "<script>1</script></math>")
    text = etree.tostring(made, encoding="unicode")
    assert "onclick" not in text and "href" not in text and "script" not in text


@pytest.mark.parametrize("item, label", [
    (extras.Item("bullet", 0), "\u2022"), (extras.Item("decimal", 0, 12), "12."),
    (extras.Item("lower-alpha", 1, 3, ")"), "c)"), (extras.Item("upper-roman", 0, 14), "XIV."),
])
def test_list_labels(item, label):
    assert extras.label_text(item) == label
    if item.kind != "bullet":
        found = extras.from_label(label, item.level, "x")
        assert (found.kind, found.number, found.sign) == (item.kind, item.number, item.sign)
