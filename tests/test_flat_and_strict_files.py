"""Flat OpenDocument files (.fodt) and Word files saved as "Strict Open XML Document"."""
import base64
import io
import re
import sys
import zipfile
from pathlib import Path

import docx
import pytest
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_to_docx as m  # noqa: E402

SPACES = " ".join(f'xmlns:{name}="urn:oasis:names:tc:opendocument:xmlns:{space}:1.0"' for name, space in (
    ("office", "office"), ("text", "text"), ("style", "style"), ("draw", "drawing"), ("fo", "xsl-fo-compatible"),
    ("svg", "svg-compatible"), ("meta", "meta"))) + ' xmlns:dc="http://purl.org/dc/elements/1.1/"'


def picture():
    out = io.BytesIO()
    Image.new("RGB", (4, 4), "red").save(out, "PNG")
    return base64.b64encode(out.getvalue()).decode()


def flat(kind="text", head='<?xml version="1.0" encoding="UTF-8"?>\n'):
    return f"""{head}<office:document {SPACES} office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.{kind}">
<office:meta><dc:title>Flat book</dc:title><meta:initial-creator>Ann Smith</meta:initial-creator></office:meta>
<office:styles><style:style style:name="Loud" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style></office:styles>
<office:automatic-styles><style:style style:name="T1" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>
</office:automatic-styles><office:body><office:text><text:h text:outline-level="1">One</text:h>
<text:p>Some <text:span text:style-name="T1">slanted</text:span> and <text:span text:style-name="Loud">loud</text:span> words.</text:p>
<text:p><draw:frame svg:width="2cm" svg:height="2cm"><draw:image><office:binary-data>{picture()}</office:binary-data></draw:image>
</draw:frame></text:p></office:text></office:body></office:document>"""


def test_flat_file_is_read_like_an_odt_file(tmp_path):
    (tmp_path / "a.fodt").write_text(flat(), encoding="utf-8")
    m.convert_file(tmp_path / "a.fodt", tmp_path / "a.fb2")
    book = (tmp_path / "a.fb2").read_text(encoding="utf-8")
    assert "Some <emphasis>slanted</emphasis> and <strong>loud</strong> words." in book
    assert "<book-title>Flat book</book-title>" in book and "<last-name>Smith</last-name>" in book
    assert book.count("<binary") == 1
    assert m.default_output(tmp_path / "a.fodt", "docx") == tmp_path / "a.docx"
    assert m.find_books([tmp_path], ("odt",)) == [tmp_path / "a.fodt"]


def test_flat_file_alone_in_a_zip_archive(tmp_path):
    with zipfile.ZipFile(tmp_path / "a.zip", "w") as zf:
        zf.writestr("a.fodt", flat(head=""))
    m.convert_file(tmp_path / "a.zip", tmp_path / "a.txt")
    assert "Some slanted and loud words." in (tmp_path / "a.txt").read_text(encoding="utf-8")


@pytest.mark.parametrize("data, words", (
    (flat("spreadsheet"), "not a text document"),
    (flat(head='<?xml version="1.0"?><!DOCTYPE a [<!ENTITY b "c">]>'), "refused for safety"),
    ("<office:document>", "not a valid ODT file"), ("just words", "not a valid ODT file"), ("", "not a valid ODT file")))
def test_other_files_with_that_name_are_refused(tmp_path, data, words):
    (tmp_path / "a.fodt").write_text(data, encoding="utf-8")
    with pytest.raises(m.ConversionError, match=words):
        m.convert_file(tmp_path / "a.fodt", tmp_path / "a.fb2")


def strict(src, out):
    """Make a "Strict Open XML" file of an ordinary Word file: other addresses, sides called start and end, sizes with units."""
    with zipfile.ZipFile(src) as old, zipfile.ZipFile(out, "w") as new:
        for info in old.infolist():
            data = old.read(info)
            if info.filename != "[Content_Types].xml" and info.filename.endswith((".xml", ".rels")):
                data = data.replace(b"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                                    b"http://purl.oclc.org/ooxml/officeDocument/relationships/metadata/core-properties")
                data = re.sub(rb"http://schemas\.openxmlformats\.org/(wordprocessingml|drawingml|officeDocument)/2006/",
                              rb"http://purl.oclc.org/ooxml/\1/", data).replace(b"extended-properties", b"extendedProperties")
                if info.filename.startswith("word/"):
                    data = re.sub(rb'w:(w|h|top|bottom|left|right|before|after|line|hanging|firstLine)="(-?\d+)"',
                                  lambda found: b'w:%s="%gpt"' % (found[1], int(found[2]) / 20), data)
                    data = re.sub(rb"(<w:ind[^>]*)w:left=", rb"\1w:start=", data)
                    data = data.replace(b'<w:jc w:val="right"', b'<w:jc w:val="end"')
            new.writestr(info, data)


def test_strict_word_file_is_read_like_an_ordinary_one(tmp_path):
    (tmp_path / "one").mkdir()
    (tmp_path / "two").mkdir()
    doc = docx.Document()
    doc.add_heading("Chapter", 1)
    doc.add_paragraph("Set in").paragraph_format.left_indent = Pt(36)
    doc.add_paragraph("On the right").alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_table(2, 2).cell(0, 0).text = "In a table"
    out = io.BytesIO(base64.b64decode(picture()))
    doc.add_picture(out, Pt(40))
    doc.sections[0].page_width = Pt(400)
    doc.save(tmp_path / "one" / "a.docx")
    strict(tmp_path / "one" / "a.docx", tmp_path / "two" / "a.docx")
    results = []
    for folder in ("one", "two"):
        made = tmp_path / folder / "b.odt"
        m.convert_file(tmp_path / folder / "a.docx", made, options=m.Options(document_page=True, text_look=True))
        with zipfile.ZipFile(made) as zf:
            results.append((zf.read("content.xml"), zf.read("styles.xml")))
    assert results[0] == results[1]
    assert b"In a table" in results[1][0] and b"On the right" in results[1][0]
