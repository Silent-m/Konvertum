"""Formulas of the Equation Editor and of MathType, and formulas in RTF files made by the program."""
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from lxml import etree

sys.path.insert(0, str(Path(__file__).parent.parent))
import doc_to_fb2  # noqa: E402
import fb2_math  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import old_formulas  # noqa: E402

HERE = Path(__file__).parent
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
SHOWN = ["(a+1)/b", "∑{i=1}[n] x[2]", "√(x+y)=∛z", "[1, 2; 3, 4]", "{x,x≥0; −x,x<0", "v\u20d7·w\u0305sinα", "lim{n→∞}a{n}"]


def marked(el):
    """The formula in one line: {below} and [above]."""
    text = "".join(f"{{{t}}}" if level == "sub" else f"[{t}]" if level == "sup" else t for t, level in fb2_math.formula(el))
    return text.replace("}{", "").replace("][", "").replace("\u2005", "")


def native(version, *records):
    """The stream of a formula: a header of 28 bytes, that of its version, and the records."""
    head = bytes([3, 1, 1, 3, 0]) if version == 3 else bytes([5, 1, 0, 6, 9]) + b"DSMT6\0\0"
    return bytes([28]) + bytes(27) + head + b"".join(records)


def char(version, text, kind=3):
    code = ord(text)
    return bytes([2] if version == 3 else [2, 0]) + bytes([128 + kind, code & 255, code >> 8])


def line(version, *records):
    return bytes([1] if version == 3 else [1, 0]) + b"".join(records) + b"\0"


def template(version, number, variation, *records):
    return bytes([3] if version == 3 else [3, 0]) + bytes([number, variation, 0]) + b"".join(records) + b"\0"


NOTHING = {3: b"\x11", 5: b"\x01\x01"}  # an empty line


# ---------- the records ----------
def test_formulas_of_an_old_word_file_one_by_one():
    ole = doc_to_fb2.Compound((HERE / "word97-formulas.doc").read_bytes(), "x")
    found = [ole.inside("ObjectPool", name, old_formulas.STREAM) for name, kind, *_ in ole.entries if name.startswith("_")]
    assert sorted(marked(old_formulas.formula(data)) for data in found) == sorted(SHOWN)


@pytest.mark.parametrize("v, fraction, root, script, fence", [(3, 14, 13, 15, 1), (5, 11, 10, 29, 1)])
def test_both_versions(v, fraction, root, script, fence):
    a, b, n = char(v, "a"), char(v, "b"), char(v, "2", 8)
    both = 0 if v == 3 else 3
    data = native(v, line(v, template(v, fraction, 0, line(v, a), line(v, b)), char(v, "+", 6),
                          template(v, root, 1, line(v, a), line(v, char(v, "3", 8))),
                          b, template(v, script, 2 if v == 3 else 0, line(v, a), line(v, n)),
                          template(v, fence, both, line(v, a), char(v, "(", 22), char(v, ")", 22))), b"\0")
    assert marked(old_formulas.formula(data)) == "a/b+∛ab{a}[2](a)"


def test_indexes_before_and_numbers():
    v = 5
    before = template(v, 29, 1, line(v, char(v, "2", 8)), line(v, char(v, "4", 8)))
    data = native(v, line(v, before, char(v, "H", 1), char(v, "e", 1), char(v, "1", 8), char(v, "2", 8),
                          template(v, 28, 0, NOTHING[5], line(v, char(v, "n")))), b"\0")
    el = old_formulas.formula(data)
    assert marked(el) == "{2}[4]He12[n]" and el[0].tag == M + "sPre"
    assert "".join(el.find(M + "sSup").find(M + "e").itertext()) == "12"


def test_integrals_sums_and_limits():
    v = 5
    x, a, b = (line(v, char(v, letter)) for letter in "xab")
    data = native(v, line(v, template(v, 15, 0x32, x, a, b), template(v, 15, 0x05, x, NOTHING[5], NOTHING[5]),
                          template(v, 16, 0x70, x, a, b, char(v, "∑", 6)),
                          template(v, 23, 0x10, line(v, char(v, "l", 2), char(v, "i", 2), char(v, "m", 2)), a, NOTHING[5])), b"\0")
    el = old_formulas.formula(data)
    assert marked(el) == "∬{a}[b] x∮ x∑{a}[b] xlim{a}"
    assert [n.find(f"{M}naryPr/{M}limLoc").get(M + "val") for n in el.iter(M + "nary")] == ["subSup", "subSup", "undOvr"]


@pytest.mark.parametrize("data", [
    b"", b"\x1c", bytes(40), native(4, b"\0"), native(3, b"\x01" * 500), native(5, b"\x03\x00\x0b\x00\x00" * 200),
    native(3, line(3, char(3, "x")))[:-2], native(5, b"\x07"), native(3, b"\0")])
def test_damaged_formulas(data):
    assert old_formulas.formula(data) is None


# ---------- whole files ----------
@pytest.fixture
def old_file(tmp_path):
    (tmp_path / "x.doc").write_bytes((HERE / "word97-formulas.doc").read_bytes())
    return tmp_path / "x.doc"


@pytest.mark.parametrize("to, tag", [("docx", "m:oMath"), ("rtf", r"{\*\moMath"), ("odt", "draw:object"), ("html", "math")])
def test_formulas_of_an_old_word_file(old_file, to, tag):
    out, report = old_file.with_name(f"z.{to}"), []
    m.convert_file(old_file, out, report=report)
    if to in ("docx", "odt"):
        with zipfile.ZipFile(out) as z:
            text = z.read("word/document.xml" if to == "docx" else "content.xml").decode()
    else:
        text = out.read_text(encoding="utf-8", errors="replace")
    count = text.count(tag) if to == "rtf" else len(re.findall(f"<{tag}[ >]", text))
    assert count == 7 and not report


def test_formulas_as_text(old_file):
    report = []
    text = m.convert_file(old_file, old_file.with_name("z.txt"), report=report).read_text(encoding="utf-8")
    assert "(a+1)/b" in text and "In a line [1, 2; 3, 4] and on." in text
    assert any("formula(s) were written in one line of text" in note for note in report)


def embedded(tmp_path, kind):
    """A file with the word Let, an embedded formula and the word be."""
    data = (HERE / "equation.bin").read_bytes()
    src = tmp_path / f"x.{kind}"
    if kind == "rtf":
        lines = "\n".join(data.hex()[i:i + 128] for i in range(0, 2 * len(data), 128))
        src.write_text(r"{\rtf1\ansi Let {\object\objemb{\*\objclass Equation.3}{\*\objdata 0105000002000000" + lines
                       + r"}{\result a picture}} be.\par}", encoding="ascii")
    else:
        doc = Document()
        p = doc.add_paragraph("Let ")
        part = Part(PackURI("/word/embeddings/oleObject1.bin"), "application/vnd.openxmlformats-officedocument.oleObject",
                    data, doc.part.package)
        rid = doc.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject")
        p.add_run()._r.append(parse_xml(
            '<w:object xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:o="urn:schemas-microsoft-com:'
            'office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><o:OLEObject '
            f'Type="Embed" ProgID="Equation.3" ShapeID="x" DrawAspect="Content" ObjectID="_1" r:id="{rid}"/></w:object>'))
        p.add_run(" be.")
        doc.save(src)
    return src


@pytest.mark.parametrize("kind", ["docx", "rtf"])
def test_embedded_formulas(tmp_path, kind):
    src = embedded(tmp_path, kind)
    assert re.search(r"Let \(a\+1\)/b be\.", m.convert_file(src, tmp_path / "z.txt").read_text(encoding="utf-8"))
    assert "<mfrac" in m.convert_file(src, tmp_path / "z.html").read_text(encoding="utf-8")


def test_formulas_in_an_rtf_file_and_back(old_file):
    """Word reads the formula itself; a program that does not know formulas shows the line of text."""
    rtf = m.convert_file(old_file, old_file.with_name("y.rtf"))
    text = rtf.read_text(encoding="ascii")
    assert r"{\mf{\mnum" in text and r"{\mmathPict (a+1)/b}" in text and r"{\mchr \u8721?}" in text
    with zipfile.ZipFile(m.convert_file(rtf, old_file.with_name("z.docx"))) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    assert [marked(el) for el in root.iter(M + "oMath")] == SHOWN


def test_sign_with_far_too_many_accents_is_not_read():
    def dressed(count):
        return native(3, line(3, bytes([0x22, 128 + 3, ord("x"), 0]) + bytes([6, 2]) * count + b"\0"))
    assert marked(old_formulas.formula(dressed(2))) and old_formulas.formula(dressed(5000)) is None
