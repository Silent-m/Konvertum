"""Tests that Word files with macros are read without the macros, with a message that says so.
Run with: python -m pytest"""
import io
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from docx_to_fb2 import CT_WITH_MACROS, MACROS_MESSAGE  # noqa: E402

MACRO_TYPE = "application/vnd.ms-office.vbaProject"
MACRO_LINK = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"


def word_file(path, macros=True, document_type=CT_WITH_MACROS):
    """A Word file with one paragraph, and a macro part unless macros is False."""
    plain = io.BytesIO()
    doc = Document()
    doc.add_paragraph("The text of the document.")
    doc.save(plain)
    with zipfile.ZipFile(plain) as old, zipfile.ZipFile(path, "w") as new:
        for name in old.namelist():
            data = old.read(name)
            if macros and name == "[Content_Types].xml":
                data = data.replace(b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                                    document_type.encode())
                data = data.replace(b"</Types>", f'<Override PartName="/word/vbaProject.bin" '
                                                 f'ContentType="{MACRO_TYPE}"/></Types>'.encode())
            if macros and name == "word/_rels/document.xml.rels":
                data = data.replace(b"</Relationships>", f'<Relationship Id="rId99" Type="{MACRO_LINK}" '
                                                         f'Target="vbaProject.bin"/></Relationships>'.encode())
            new.writestr(name, data)
        if macros:
            new.writestr("word/vbaProject.bin", b"SECRET MACRO CODE")
    return path


def converted(src, out):
    report = []
    m.convert_file(str(src), str(out), report=report)
    return out.read_bytes(), report


@pytest.mark.parametrize("name", ["letter.docm", "LETTER.DOCM", "letter.docx"])
def test_word_file_with_macros(tmp_path, name):
    data, report = converted(word_file(tmp_path / name), tmp_path / "out.fb2")
    assert b"The text of the document." in data
    assert b"SECRET" not in data
    assert report.count(MACROS_MESSAGE) == 1


def test_macro_part_in_an_ordinary_word_file(tmp_path):
    ordinary = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    src = word_file(tmp_path / "letter.docx", document_type=ordinary)
    assert MACROS_MESSAGE in converted(src, tmp_path / "out.txt")[1]


def test_no_message_without_macros(tmp_path):
    assert MACROS_MESSAGE not in converted(word_file(tmp_path / "a.docx", macros=False), tmp_path / "a.fb2")[1]
    assert MACROS_MESSAGE not in converted(HERE / "word97.doc", tmp_path / "b.fb2")[1]


def test_old_word_file_with_macros(tmp_path):
    data = (HERE / "word97.doc").read_bytes()
    name = "\x05DocumentSummaryInformation".encode("utf-16-le")
    at = data.index(name)  # an entry of the root folder that the reader does not need becomes the macro folder
    new_name = "Macros".encode("utf-16-le")
    entry = bytearray(data[at:at + 128])
    entry[:64] = new_name.ljust(64, b"\0")
    entry[64:66] = (len(new_name) + 2).to_bytes(2, "little")
    entry[66] = 1  # a folder
    src = tmp_path / "old.doc"
    src.write_bytes(data[:at] + bytes(entry) + data[at + 128:])
    result, report = converted(src, tmp_path / "out.fb2")
    assert report.count(MACROS_MESSAGE) == 1
    assert result.count(b"<p") == converted(HERE / "word97.doc", tmp_path / "plain.fb2")[0].count(b"<p")


def test_word_file_with_macros_is_known_everywhere(tmp_path):
    src = word_file(tmp_path / "letter.docm")
    assert m.default_output(src).name == "letter.fb2"
    assert "docx" in m.formats_for(src)  # the same without the macros
    assert src in m.find_books([tmp_path], kinds=tuple(m.FILE_KINDS))


def test_message_in_russian(monkeypatch):
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "макросы" in fb2_i18n.message(MACROS_MESSAGE)
