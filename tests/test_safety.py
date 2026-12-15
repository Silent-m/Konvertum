"""Checks for damaged or hostile book files."""
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import docx_to_fb2  # noqa: E402
import fb2_to_docx as m  # noqa: E402

ENTITY_BOOK = '<!DOCTYPE a [<!ENTITY x "secret">]><a>&x;</a>'


@pytest.mark.parametrize("encoding", ["utf-8", "utf-16", "utf-16-le", "utf-16-be"])
def test_entities_are_refused_in_any_encoding(encoding):
    with pytest.raises(ET.ParseError):
        m.parse_fb2(ENTITY_BOOK.encode(encoding))


def test_word_parser_expands_no_entities():
    root = etree.fromstring(ENTITY_BOOK.encode(), docx_to_fb2.safe_parser())
    assert "secret" not in (root.text or "")


def test_damaged_zip_is_reported(tmp_path):
    src = tmp_path / "book.fb2.zip"
    book = "<FictionBook><body><section><p>" + "text " * 500 + "</p></section></body></FictionBook>"
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("book.fb2", book)
    data = bytearray(src.read_bytes())
    start = 30 + int.from_bytes(data[26:28], "little") + int.from_bytes(data[28:30], "little")
    data[start:start + 8] = b"\xff" * 8  # spoil the packed text; the zip's list of files stays whole
    src.write_bytes(bytes(data))
    with pytest.raises(m.ConversionError):
        m.load_book(src)


def test_multi_byte_encoding_is_read():
    raw = '<?xml version="1.0" encoding="shift_jis"?><a>本</a>'.encode("shift_jis")
    assert m.parse_fb2(raw).text == "本"
