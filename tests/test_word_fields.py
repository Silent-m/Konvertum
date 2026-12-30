"""Large first letters, form fields, automatic fields, the index and repeated note marks of Word, RTF and ODT files."""
import re
import sys
import zipfile
from pathlib import Path

import docx
import pytest
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_to_docx as m  # noqa: E402
import word_fields  # noqa: E402

NS = nsdecls("w")
RELATION = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
FOOTNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
CAP = '<w:keepNext/><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>'


def run(text, look=""):
    return f'<w:r><w:rPr>{look}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


def field(instruction, result=None, form=""):
    begin = f"<w:ffData>{form}</w:ffData>" if form else ""
    shown = "" if result is None else f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}'
    return (f'<w:r><w:fldChar w:fldCharType="begin">{begin}</w:fldChar></w:r><w:r><w:instrText xml:space="preserve">'
            f' {instruction} </w:instrText></w:r>{shown}<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def par(inner, look=""):
    return f"<w:p {NS}><w:pPr>{look}</w:pPr>{inner}</w:p>"


def word(path, *paragraphs):
    """A Word file with these paragraphs, an index style and one footnote (number 2)."""
    doc = docx.Document()
    for level in (1, 2):
        doc.styles.add_style(f"index {level}", 1).element.set(qn("w:styleId"), f"Index{level}")
    body = doc.element.body
    for inner in paragraphs:
        body.insert(len(body) - 1, parse_xml(inner))
    part = Part(PackURI("/word/footnotes.xml"), FOOTNOTES,
                f'<w:footnotes {NS}><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>{run(" The note.")}</w:p>'
                f"</w:footnote></w:footnotes>".encode(), doc.part.package)
    doc.part.relate_to(part, RELATION)
    doc.save(path)
    return path


def body_of(src, tmp_path):
    out = tmp_path / "out.fb2"
    m.convert_file(src, out)
    text = re.sub(r">\s*\n\s*<", "><", out.read_text(encoding="utf-8"))
    return text[text.index("<body>"):text.index("</body>")]


CHECK = "<w:name w:val='c'/><w:enabled/><w:checkBox><w:sizeAuto/><w:default w:val='0'/>%s</w:checkBox>"
LIST = "<w:name w:val='d'/><w:ddList><w:result w:val='1'/><w:listEntry w:val='red'/><w:listEntry w:val='green'/></w:ddList>"
INDEX = (
    par(run("Whales", "<w:i/>") + run(" swim.") + field('XE "Whales"') + field('XE "Whales:blue"')),
    par(run("More of them.") + field('XE "Whales"')),
    par(field('INDEX \\e ", "', run("Eels, 9")).rsplit("<w:r><w:fldChar", 1)[0], '<w:pStyle w:val="Index1"/>'),
    par(run("Whales, 77, 78"), '<w:pStyle w:val="Index1"/>'),
    par(run("blue, 77") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>', '<w:pStyle w:val="Index2"/>'))
NOTED = par(run("Noted") + '<w:bookmarkStart w:id="7" w:name="_Ref77"/><w:r><w:footnoteReference w:id="2"/></w:r>'
            '<w:bookmarkEnd w:id="7"/>' + run(" and again") + field("NOTEREF _Ref77 \\f \\h", run("1")) + run(", see note ")
            + field("NOTEREF _Ref77 \\h", run("1")) + run("."))


def test_large_first_letter_of_a_word_file(tmp_path):
    src = word(tmp_path / "a.docx", par(run("O", '<w:sz w:val="120"/>'), CAP), par(run("nce upon a time")))
    assert "<p>Once upon a time</p>" in body_of(src, tmp_path)


def test_form_fields_of_a_word_file(tmp_path):
    src = word(tmp_path / "a.docx", par(
        field("FORMCHECKBOX", form=CHECK % "<w:checked/>") + run(" or ") + field("FORMCHECKBOX", "", CHECK % "") + run(", ")
        + field("FORMDROPDOWN", form=LIST) + run(", ") + field("FORMTEXT", run("Ann"), "<w:name w:val='t'/><w:textInput/>")))
    assert "<p>☒ or ☐, green, Ann</p>" in body_of(src, tmp_path)


def test_fields_without_a_result_in_a_word_file(tmp_path):
    src = word(tmp_path / "a.docx", par(field("AUTONUM") + run(" First")), par(field("AUTONUM") + run(" Second")),
               par(field("EQ \\f(1,2)") + run(" and ") + field('SYMBOL 254 \\f "Wingdings"') + run(" and ")
                   + field("MACROBUTTON NoMacro [Click here]")))
    body = body_of(src, tmp_path)
    assert "<p>1. First</p><p>2. Second</p>" in body
    assert "<p>1/2 and ☑ and [Click here]</p>" in body


def test_index_of_a_word_file_has_links(tmp_path):
    body = body_of(word(tmp_path / "a.docx", *INDEX), tmp_path)
    first, second = re.findall(r'<p id="(b\d+)">', body)
    assert f'<p>Whales (<a l:href="#{first}">1</a>, <a l:href="#{second}">2</a>)</p>' in body
    assert f'<p><a l:href="#{first}">blue</a></p>' in body
    assert "<p>Eels, 9</p>" in body  # its place is not known


def test_second_mark_of_a_note_in_a_word_file(tmp_path):
    body = body_of(word(tmp_path / "a.docx", NOTED), tmp_path)
    mark = '<a l:href="#n1" type="note">[1]</a>'
    assert f"<p>Noted{mark} and again{mark}, see note 1.</p>" in body


RTF = r"""{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0 Times New Roman;}}{\stylesheet{\s0 Normal;}{\s11 index 1;}{\s12 index 2;}}
\pard\plain\dropcapli3\dropcapt1 {\b\fs120 O}\par
\pard\plain nce upon{\xe {\v Whales}} a time{\xe {\v Whales\:blue}}.\par
{\field{\*\fldinst { FORMCHECKBOX {\*\formfield{\fftype1\ffres25\ffdefres1}}}}{\fldrslt }} or {\field{\*\fldinst { FORMCHECKBOX {\*\formfield{\fftype1\ffres0\ffdefres1}}}}{\fldrslt }}, {\field{\*\fldinst { FORMDROPDOWN {\*\formfield{\fftype2\ffres1{\*\ffl red}{\*\ffl gr\'fcn}}}}}{\fldrslt }}\par
{\field{\*\fldinst AUTONUM }{\fldrslt }} First{\xe {\v Whales}}\par
Noted{\*\bkmkstart _Ref77}{\super \chftn{\footnote \pard\plain{\super\chftn} The note.}}{\*\bkmkend _Ref77} and again{\field{\*\fldinst NOTEREF _Ref77 \\f \\h}{\fldrslt {\super 1}}}\par
\pard\plain\s11 {\field{\*\fldinst  INDEX \\c "2" }{\fldrslt Eels, 9\par
\pard\plain\s11 Whales, 77, 78\par
\pard\plain\s12 blue, 77\par}}
\pard\plain End.\par}"""


def test_the_same_in_an_rtf_file(tmp_path):
    (tmp_path / "a.rtf").write_text(RTF, encoding="ascii")
    body = body_of(tmp_path / "a.rtf", tmp_path)
    first, second = re.findall(r'<p id="(b\d+)">', body)
    assert "<strong>O</strong>nce upon a time." in body
    assert "<p>☒ or ☐, grün</p>" in body and "1. First</p>" in body
    assert body.count('<a l:href="#n1" type="note">[1]</a>') == 2
    assert f'Whales (<a l:href="#{first}">1</a>, <a l:href="#{second}">2</a>)' in body and f'<a l:href="#{first}">blue</a>' in body


FB2 = ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"><description>'
       "<title-info><book-title>T</book-title><lang>en</lang></title-info></description><body><section><p>One"
       '<a l:href="#n" type="note">1</a> and two<a l:href="#n" type="note">1</a>.</p></section></body><body name="notes">'
       '<section id="n"><title><p>1</p></title><p>The note.</p></section></body></FictionBook>')


@pytest.mark.parametrize("kind", ("docx", "rtf", "odt"))
def test_repeated_note_goes_there_and_back(tmp_path, kind):
    (tmp_path / "a.fb2").write_text(FB2, encoding="utf-8")
    m.convert_file(tmp_path / "a.fb2", tmp_path / f"a.{kind}")
    body = body_of(tmp_path / f"a.{kind}", tmp_path)
    assert len(re.findall(r'<a l:href="#n1" type="note">\[1\]</a>', body)) == 2


def test_what_is_no_field_is_left_alone():
    shown = word_fields.Shown()
    assert shown.parts("EQ \\a\\co" + "9" * 4400 + "(1,2)", None, 0)  # more figures than Python makes a number of
    assert shown.parts("EQ \\f(((((1", None, 0)  # a damaged formula is read as far as it goes
    assert not shown.parts("PAGE", None, 0) and not shown.parts("", None, 0)
