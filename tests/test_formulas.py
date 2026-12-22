"""Formulas and comments of Word, web pages, EPUB and ODT files, and the details of EPUB books that FB2 has no
place of its own for."""
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_i18n  # noqa: E402
import fb2_math  # noqa: E402
import fb2_to_docx as m  # noqa: E402

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
M = f'xmlns:m="{fb2_math.M}"'


def marked(pieces):
    return "".join({"sup": "^{%s}", "sub": "_{%s}"}.get(level, "%s") % text for text, level in pieces)


def r(text):
    return f"<m:r><m:t>{text}</m:t></m:r>"


def frac(a, b, props=""):
    return f"<m:f>{props}<m:num>{a}</m:num><m:den>{b}</m:den></m:f>"


def sup(a, b):
    return f"<m:sSup><m:e>{a}</m:e><m:sup>{b}</m:sup></m:sSup>"


def matrix(*rows):
    return "<m:m>%s</m:m>" % "".join(
        "<m:mr>%s</m:mr>" % "".join(f"<m:e>{r(c)}</m:e>" for c in row) for row in rows)


@pytest.mark.parametrize("formula, text", [
    (frac(r("a"), r("b")), "a/b"),
    (frac(r("a+b"), r("2c")), "(a+b)/(2c)"),
    (frac(r("a"), r("b")) + r("c"), "(a/b)c"),
    (frac(r("a"), r("b")) + r("+c"), "a/b+c"),
    (frac(r("1"), frac(r("a"), r("b"))), "1/(a/b)"),
    (frac(r("n"), r("k"), '<m:fPr><m:type m:val="noBar"/></m:fPr>'), "n ¦ k"),
    (sup(r("c"), r("2")), "c^{2}"),
    (sup(r("a+b"), r("2")), "(a+b)^{2}"),
    (sup(sup(r("x"), r("2")), r("3")), "(x^{2})^{3}"),
    (sup(r("e"), r("-") + sup(r("x"), r("2"))), "e^{-}^{x}^{^2}"),
    (f"<m:sSubSup><m:e>{r('x')}</m:e><m:sub>{r('i')}</m:sub><m:sup>{r('2')}</m:sup></m:sSubSup>", "x_{i}^{2}"),
    (f"<m:rad><m:radPr><m:degHide m:val='1'/></m:radPr><m:deg/><m:e>{r('x+1')}</m:e></m:rad>", "√(x+1)"),
    (f"<m:rad><m:deg>{r('3')}</m:deg><m:e>{r('x')}</m:e></m:rad>", "∛x"),
    (f"<m:rad><m:deg>{r('n')}</m:deg><m:e>{r('x')}</m:e></m:rad>", "^{n}√x"),
    (f"<m:nary><m:sub>{r('0')}</m:sub><m:sup>{r('1')}</m:sup><m:e>{r('f dx')}</m:e></m:nary>", "∫_{0}^{1} f dx"),
    (f"<m:nary><m:naryPr><m:chr m:val='∑'/><m:supHide m:val='1'/></m:naryPr><m:sub>{r('n')}</m:sub><m:sup/>"
     f"<m:e>{r('a')}</m:e></m:nary>", "∑_{n} a"),
    (f"<m:d><m:e>{r('a')}</m:e><m:e>{r('b')}</m:e></m:d>", "(a|b)"),
    (f"<m:d><m:dPr><m:begChr m:val='{{'/><m:endChr m:val=''/></m:dPr><m:e><m:eqArr><m:e>{r('x&amp;=1')}</m:e>"
     f"<m:e>{r('y&amp;=2')}</m:e></m:eqArr></m:e></m:d>", "{x=1; y=2"),
    (matrix("12", "34"), "[1, 2; 3, 4]"),
    (f"<m:d><m:e>{matrix('12', '34')}</m:e></m:d>", "(1, 2; 3, 4)"),
    (f"<m:acc><m:accPr><m:chr m:val='\u20d7'/></m:accPr><m:e>{r('E')}</m:e></m:acc>", "E\u20d7"),
    (f"<m:func><m:fName>{r('sin')}</m:fName><m:e>{r('x')}</m:e></m:func>", "sin x"),
    (f"<m:func><m:fName><m:limLow><m:e>{r('lim')}</m:e><m:lim>{r('n→∞')}</m:lim></m:limLow></m:fName>"
     f"<m:e>{r('a')}</m:e></m:func>", "lim_{n→∞} a"),
    (r("∇·E=ρ/ε"), "∇·E=ρ/ε"),
])
def test_word_formulas(formula, text):
    assert marked(fb2_math.formula(etree.fromstring(f"<m:oMath {M}>{formula}</m:oMath>"))) == text


@pytest.mark.parametrize("formula, text", [
    ("<mfrac><mi>a</mi><mrow><mn>2</mn><mi>b</mi></mrow></mfrac>", "a/(2b)"),
    ("<mfrac><mi>a</mi><mi>b</mi></mfrac><mi>c</mi>", "(a/b)c"),
    ("<mfrac linethickness='0'><mi>n</mi><mi>k</mi></mfrac>", "n ¦ k"),
    ("<mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup>", "E=mc^{2}"),
    ("<msqrt><mi>x</mi><mo>+</mo><mn>1</mn></msqrt>", "√(x+1)"),
    ("<mroot><mi>x</mi><mn>3</mn></mroot>", "∛x"),
    ("<munderover><mo>∑</mo><mrow><mi>n</mi><mo>=</mo><mn>1</mn></mrow><mi>N</mi></munderover><mi>a</mi>",
     "∑_{n}_{=}_{1}^{N}a"),
    ("<mover><mi>E</mi><mo>→</mo></mover>", "E\u20d7"),
    ("<mi>sin</mi><mo>&#x2061;</mo><mi>x</mi>", "sin x"),
    ("<mo>(</mo><mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr><mtr><mtd><mn>3</mn></mtd>"
     "<mtd><mn>4</mn></mtd></mtr></mtable><mo>)</mo>", "(1, 2; 3, 4)"),
    ("<mfenced><mi>a</mi><mi>b</mi></mfenced>", "(a, b)"),
    ("<semantics><mi>x</mi><annotation>TeX</annotation></semantics>", "x"),
    ("<mmultiscripts><mi>C</mi><mprescripts/><mn>6</mn><mn>14</mn></mmultiscripts>", "_{6}^{14}C"),
])
def test_mathml_formulas(formula, text):
    root = etree.fromstring(f'<math xmlns="http://www.w3.org/1998/Math/MathML">{formula}</math>')
    assert marked(fb2_math.row(root)) == text


def convert(tmp_path, name, data=None, out="b.fb2"):
    if data is not None:
        (tmp_path / name).write_bytes(data)
    report = []
    m.convert_file(str(tmp_path / name), str(tmp_path / out), report=report)
    return tmp_path / out, report


def test_word_file_with_a_formula_and_a_comment(tmp_path):
    doc = Document()
    p = doc.add_paragraph("Value ")
    p._p.append(parse_xml(f"<m:oMath {W} {M}>{frac(r('a'), r('b'))}{r('=')}{sup(r('c'), r('2'))}</m:oMath>"))
    doc.add_comment(p.add_run(" end"), text="A remark", author="X", initials="X")
    doc.save(tmp_path / "b.docx")
    out, report = convert(tmp_path, "b.docx")
    assert "<p>Value a/b=c<sup>2</sup> end</p>" in out.read_text("utf-8")
    assert report[0] == "The document has 1 comment(s) in the margin. They were left out."
    assert report[1].startswith("1 formula(s) were written in one line")


MATH = ('<math xmlns="http://www.w3.org/1998/Math/MathML"><mfrac><mi>a</mi><mi>b</mi></mfrac><mo>+</mo>'
        '<msup><mi>x</mi><mn>2</mn></msup></math>')


def test_web_page_with_a_formula(tmp_path):
    out, report = convert(tmp_path, "b.html", f"<html><body><p>So {MATH} is</p></body></html>".encode())
    assert "So a/b+x<sup>2</sup> is" in out.read_text("utf-8")
    assert len(report) == 1 and report[0].startswith("1 formula(s)")


def test_odt_file_with_a_formula_and_a_comment(tmp_path):
    names = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{u}:1.0"' for p, u in
                     (("office", "office"), ("text", "text"), ("draw", "drawing")))
    text = ('<text:p>So <draw:frame><draw:object xlink:href="./Object 1"/><draw:image xlink:href="./Repl/Object 1"/>'
            '</draw:frame> is<office:annotation><text:p>A remark</text:p></office:annotation></text:p>')
    with zipfile.ZipFile(tmp_path / "b.odt", "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("Object 1/content.xml", MATH)
        z.writestr("Repl/Object 1", b"a drawing")
        z.writestr("content.xml", f'<office:document-content {names} xmlns:xlink="http://www.w3.org/1999/xlink">'
                                  f"<office:body><office:text>{text}</office:text></office:body></office:document-content>")
    out, report = convert(tmp_path, "b.odt")
    found = out.read_text("utf-8")
    assert "So a/b+x<sup>2</sup> is" in found and "remark" not in found
    assert [n.split("(")[0] for n in report] == ["The document has 1 comment", "1 formula"]


def test_rtf_file_with_a_formula_and_a_comment(tmp_path):
    out, report = convert(tmp_path, "b.rtf", rb"{\rtf1 One {\*\annotation remark}two {\mmath{\*\moMath {\mr x}}}three\par}")
    assert "One two three" in out.read_text("utf-8")
    assert "1 formula(s) could not be read and were left out." in report
    assert "The document has 1 comment(s) in the margin. They were left out." in report


def test_messages_in_russian():
    for text in ["The document has 3 comment(s) in the margin. They were left out.",
                 "2 formula(s) could not be read and were left out.", *fb2_math.formula_note(4)]:
        assert any(re.fullmatch(pattern, text) for pattern, _ in fb2_i18n.ERRORS), text


def test_epub_details_come_back(tmp_path):
    meta = ('<dc:title id="t">Main</dc:title><meta refines="#t" property="title-type">main</meta>'
            '<dc:title id="s">A Tale</dc:title><meta refines="#s" property="title-type">subtitle</meta>'
            '<dc:creator id="a">Ann Writer</dc:creator><dc:contributor id="e">Ed Hand</dc:contributor>'
            '<meta refines="#e" property="role">edt</meta><dc:contributor id="i">Ida Draw</dc:contributor>'
            '<meta refines="#i" property="role">ill</meta><dc:rights>Free &amp; open</dc:rights>'
            '<dc:subject>Travel</dc:subject><dc:subject>Sea</dc:subject><dc:language>en</dc:language>')
    with zipfile.ZipFile(tmp_path / "b.epub", "w") as z:
        z.writestr("mimetype", "application/epub+zip")
        z.writestr("META-INF/container.xml", '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
                   '<rootfiles><rootfile full-path="o.opf"/></rootfiles></container>')
        z.writestr("o.opf", '<package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata '
                   f'xmlns:dc="http://purl.org/dc/elements/1.1/">{meta}</metadata><manifest><item id="c" href="c.xhtml" '
                   'media-type="application/xhtml+xml"/></manifest><spine><itemref idref="c"/></spine></package>')
        z.writestr("c.xhtml", f'<html xmlns="http://www.w3.org/1999/xhtml"><body><p>Hi {MATH}</p></body></html>')
    out, report = convert(tmp_path, "b.epub")
    first = out.read_text("utf-8")
    assert "Hi a/b+x<sup>2</sup>" in first and len(report) == 1
    convert(tmp_path, "b.fb2", out="c.epub")
    convert(tmp_path, "c.epub", out="d.fb2")
    second = (tmp_path / "d.fb2").read_text("utf-8")
    for text in (first, second):
        assert "<book-title>Main</book-title>" in text and "<keywords>Travel, Sea</keywords>" in text
        assert re.findall(r'<custom-info info-type="(\w+)">([^<]*)<', text) == [
            ("subtitle", "A Tale"), ("editor", "Ed Hand"), ("illustrator", "Ida Draw"), ("rights", "Free &amp; open")]
