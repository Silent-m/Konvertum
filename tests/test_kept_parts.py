"""Signs of symbol fonts, text boxes and pictures in notes stay in the results."""
import io
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml
from lxml import etree
from PIL import Image

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent))
import fb2_to_docx as m  # noqa: E402
import office_math  # noqa: E402
import symbol_fonts  # noqa: E402

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def png():
    out = io.BytesIO()
    Image.new("RGB", (60, 40), "red").save(out, "PNG")
    return out.getvalue()


def fb2_of(path, report=None):
    out = path.with_suffix(".made.fb2")
    m.convert_file(path, out, report=[] if report is None else report)
    return etree.parse(str(out)).getroot()


def lines(root):
    return ["".join(p.itertext()) for p in root.find(FB + "body").iter(FB + "p", FB + "th", FB + "td")]


def test_signs_of_symbol_fonts():
    assert symbol_fonts.sign("Symbol", 0xF061) == symbol_fonts.sign("Symbol", 0x61) == "α"
    assert symbol_fonts.sign("Wingdings", 0xF0E0) == "→"
    assert not symbol_fonts.is_one("Times New Roman")


def test_inserted_signs_in_word(tmp_path):
    doc = Document()
    p = doc.add_paragraph("")
    for font, code in (("Wingdings", "F0E0"), ("Symbol", "F061"), ("Calibri", "2665"), ("Odd font", "F041"), ("Symbol", "zz")):
        p._p.append(parse_xml(f'<w:r {W}><w:sym w:font="{font}" w:char="{code}"/></w:r>'))
        p.add_run("/")
    p.add_run("ab").font.name = "Symbol"
    doc.save(tmp_path / "x.docx")
    report = []
    text = "".join(lines(fb2_of(tmp_path / "x.docx", report)))
    assert text.startswith("→/α/♥/") and text.endswith("αβ")
    assert len(report) == 1


def test_rtf_signs_boxes_and_pictures(tmp_path):
    picture = r"{\pict\pngblip " + png().hex() + "}"
    (tmp_path / "x.rtf").write_text(
        r"{\rtf1\ansi\deff0{\fonttbl{\f0 Times New Roman;}{\f1\fcharset2 Symbol;}{\f2\fcharset2 Wingdings;}}"
        r"\pard Greek {\f1 ab} arrow {\f2\'e0} end\par"
        r"\pard Anchor{\shp{\*\shpinst{\shptxt\pard Box one\par\pard Box two\par}}{\shprslt{\*\do{\dptxbxtext\pard OLD\par}}}} goes on\par"
        r"\pard Floating{\shp{\*\shpinst{\sp{\sn pib}{\sv " + picture + r"}}}} here\par"
        r"\trowd\cellx3000\cellx6000\pard\intbl One{\shp{\*\shpinst{\shptxt\pard In cell\par}}}\cell Two\cell\row\pard End\par}")
    root = fb2_of(tmp_path / "x.rtf")
    text = lines(root)
    assert text[0] == "Greek αβ arrow → end"
    assert [line for line in text if "Box" in line] == ["Box one", "Box two"] and "Anchor goes on" in text
    assert "OLD" not in "".join(text) and "In cell" in "".join(text) and text[-1] == "End"
    assert len(root.findall(FB + "binary")) == 1 and len(list(root.find(FB + "body").iter(FB + "image"))) == 1


@pytest.mark.parametrize("inside", [
    r"{\shp{\*\shpinst{\shptxt x" * 3000, r"{\shp{\*\shpinst{\shptxt x\par}}}" * 5000, r"{\shp{\*\shpinst{\shptxt\trowd\cellx9\intbl a{\shp" * 300,
    r"\trowd\cellx9\intbl{\shp{\*\shpinst{\shptxt\cell\row}}}}\cell\row", r"{\shptxt\shptxt}}}{\shpinst{\sp{\sn pib}{\sv {\pict zz}}}"],
    ids=["boxes in boxes", "many boxes", "tables in boxes", "no end", "stray"])
def test_odd_rtf_boxes(tmp_path, inside):
    (tmp_path / "x.rtf").write_text(r"{\rtf1\ansi\pard Start\par " + inside + r"\pard End\par}")
    try:
        assert "Start" in "".join(lines(fb2_of(tmp_path / "x.rtf")))
    except m.ConversionError as exc:
        assert "nested too deeply" in str(exc)


def odt(path, body, styles=""):
    names = "office text table draw style xlink"
    ns = " ".join(f'xmlns:{n}="urn:oasis:names:tc:opendocument:xmlns:{ {"draw": "drawing"}.get(n, n) }:1.0"'
                  for n in names.split() if n != "xlink")
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", f'<office:document-content {ns} xmlns:xlink="http://www.w3.org/1999/xlink" '
                   'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">'
                   f"<office:automatic-styles>{styles}</office:automatic-styles>"
                   f"<office:body><office:text>{body}</office:text></office:body></office:document-content>")


def test_odt_boxes_with_lists_and_tables(tmp_path):
    odt(tmp_path / "x.odt", "<text:p>Before<draw:frame><draw:text-box><text:p>In box</text:p><text:list><text:list-item>"
        "<text:p>item A</text:p></text:list-item></text:list><table:table><table:table-row><table:table-cell><text:p>cell B"
        "</text:p></table:table-cell></table:table-row></table:table></draw:text-box></draw:frame> after</text:p>"
        "<text:p>Next</text:p>")
    root = fb2_of(tmp_path / "x.odt")
    text = lines(root)
    assert text[0] == "Before after" and text[1] == "In box" and "item A" in text[2] and text[3:] == ["cell B", "Next"]
    assert root.find(".//" + FB + "table") is not None


def test_odt_signs(tmp_path):
    odt(tmp_path / "x.odt", '<text:p>A<text:span text:style-name="S">\uf0e0<text:span text:style-name="N">\uf0e0</text:span></text:span>B</text:p>',
        '<style:style style:name="S" style:family="text"><style:text-properties fo:font-family="Wingdings"/></style:style>'
        '<style:style style:name="N" style:family="text"><style:text-properties fo:font-family="Symbol"/></style:style>')
    assert lines(fb2_of(tmp_path / "x.odt")) == ["A→" + symbol_fonts.sign("Symbol", 0xE0) + "B"]


def test_formula_paragraph_in_word_has_the_right_name(tmp_path):
    html = ('<html><body><p><math display="block" xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi><mo>=</mo><mn>1</mn>'
            "</math></p></body></html>")
    (tmp_path / "x.html").write_text(html)
    m.convert_file(tmp_path / "x.html", tmp_path / "x.docx", report=[])
    found = [el.tag for el in Document(tmp_path / "x.docx").element.iter() if str(el.tag).endswith("}oMathPara")]
    assert found == [office_math.o("oMathPara").tag]


@pytest.mark.parametrize("fmt", ["docx", "odt", "rtf", "pdf"])
def test_pictures_in_notes(tmp_path, fmt):
    (tmp_path / "r.png").write_bytes(png())
    (tmp_path / "x.html").write_text('<html><body><h1>N</h1><p>Text<a href="#n1" epub:type="noteref">1</a> more</p>'
                                     '<aside id="n1" epub:type="footnote"><p>Note <img src="r.png"/> end</p>'
                                     '<p><img src="r.png"/></p></aside></body></html>')
    report, out = [], tmp_path / f"x.{fmt}"
    m.convert_file(tmp_path / "x.html", out, report=report)
    assert not report
    if fmt == "pdf":
        assert b"/Subtype /Image" in out.read_bytes()
        return
    notes = fb2_of(out).findall(FB + "body")[1]
    assert len(list(notes.iter(FB + "image"))) == 2


def test_table_in_a_note_in_pdf(tmp_path):
    pypdf = pytest.importorskip("pypdf")
    (tmp_path / "x.fb2").write_text(
        '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"><description>'
        '<title-info><book-title>T</book-title></title-info></description><body><section><p>x<a l:href="#n1" type="note">1</a>'
        '</p></section></body><body name="notes"><section id="n1"><p>First</p><table><tr><td>In a cell</td></tr></table>'
        "<p>Last</p></section></body></FictionBook>", encoding="utf-8")
    m.convert_file(tmp_path / "x.fb2", tmp_path / "x.pdf", report=[])
    text = "".join(page.extract_text() for page in pypdf.PdfReader(tmp_path / "x.pdf").pages)
    assert "First" in text and "In a cell" in text and "Last" in text


def test_names_of_functions_stay_upright_in_word():
    math = etree.fromstring("<math><munder><mo>lim</mo><mi>x</mi></munder><mo>+</mo></math>")
    made = etree.tostring(office_math.mathml_to_word(math), encoding="unicode")
    assert made.count('sty m:val="p"') == 1
