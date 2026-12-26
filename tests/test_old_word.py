"""Tests for reading old Word documents (.doc, Word 97 to 2003). Run with: python -m pytest"""
import shutil
import sys
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_to_docx as m  # noqa: E402

HERE = Path(__file__).resolve().parent
FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def fb2_root(path):
    return etree.parse(str(path)).getroot()


def test_old_word_document_can_become_every_format(tmp_path):
    assert m.formats_for(tmp_path / "a.doc") == ("fb2", "docx", "odt", "rtf", "pdf", "epub", "kepub", "azw3", "txt",
                                                "html", "md")
    assert m.default_output(tmp_path / "a.doc", "docx") == tmp_path / "a.docx"
    assert m.kind_of(tmp_path / "a.doc") == "doc"


def test_folder_of_every_kind_finds_old_word_documents(tmp_path, monkeypatch):
    for name in ("a.fb2", "c.doc", "h.png"):
        (tmp_path / name).write_bytes(b"x")
    assert [p.name for p in m.find_books([tmp_path], kinds=tuple(m.FILE_KINDS))] == ["a.fb2", "c.doc"]
    shutil.copy(HERE / "word97.doc", tmp_path / "word97.doc")
    (tmp_path / "a.fb2").unlink(), (tmp_path / "c.doc").unlink()
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", str(tmp_path), "-f", "odt", "--all-kinds"])
    m.main()
    assert (tmp_path / "word97.odt").exists()


def test_old_word_document_is_read(tmp_path):
    out = tmp_path / "word97.fb2"
    report = []
    m.convert_file(HERE / "word97.doc", out, report=report)
    root = fb2_root(out)
    titles = ["".join(t.itertext()).strip() for t in root.find(FB + "body").iter(FB + "title")]
    assert titles == ["Глава первая", "Глава вторая"]  # the table of contents is left out
    assert [t.text for t in root.iter(FB + "strong") if t.getparent().tag == FB + "p"] == ["жирный"]
    assert root.find(f".//{FB}emphasis").text == "курсив" and root.find(f".//{FB}sup").text == "2"
    notes = root.findall(FB + "body")[1]
    assert "Текст сноски." in "".join(notes.itertext())
    assert len(root.findall(FB + "binary")) == 1 and root.find(f".//{FB}body/{FB}section/{FB}image") is not None
    assert [[c.text or "".join(c.itertext()) for c in tr] for tr in root.iter(FB + "tr")] == \
        [["Город", "Год"], ["Киев", "1897"]]
    assert report == []


def test_old_word_document_with_links_and_headings(tmp_path):
    out = tmp_path / "links.fb2"
    m.convert_file(HERE / "word97-links.doc", out)
    root = fb2_root(out)
    assert root.find(f".//{FB}book-title").text == "Rich Document"
    assert root.find(f".//{FB}a").get("{http://www.w3.org/1999/xlink}href") == "https://example.org/"
    titles = ["".join(t.itertext()).strip() for t in root.iter(FB + "title")]
    assert titles == ["Chapter One", "Section 1.1", "Chapter Two"]


def test_old_word_document_becomes_docx(tmp_path):
    out = tmp_path / "word97.docx"
    m.convert_file(HERE / "word97.doc", out)
    from docx import Document
    assert "Последний абзац." in [p.text for p in Document(out).paragraphs]


def test_old_word_problems_are_reported(tmp_path):
    data = (HERE / "word97.doc").read_bytes()
    src = tmp_path / "x.doc"
    for raw, message in [
        (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600, "damaged"),
        (b"just text", r"is not an old Word document \(\.doc\)"),
        (b"PK\x03\x04rest", r"is a new Word document \(\.docx\) with the wrong name"),
    ]:
        src.write_bytes(raw)
        with pytest.raises(m.ConversionError, match=message):
            m.convert_file(src, tmp_path / "x.fb2")
    import doc_to_fb2
    word = doc_to_fb2.Compound(data, "x").top["WordDocument"]
    assert word  # the WordDocument stream is found in the root folder
    src.write_text(r"{\rtf1\ansi Hello from RTF.\par}", encoding="ascii")  # an RTF file named .doc
    m.convert_file(src, tmp_path / "x.fb2")
    assert "Hello from RTF." in "".join(fb2_root(tmp_path / "x.fb2").itertext())


def test_password_protected_word_document(tmp_path, monkeypatch):
    import doc_to_fb2
    real = doc_to_fb2.Compound.stream

    def stream(self, name):
        data = real(self, name)
        if name == "WordDocument":
            data = bytearray(data)
            data[0x0B] |= 0x01  # the "encrypted" flag
            data = bytes(data)
        return data
    monkeypatch.setattr(doc_to_fb2.Compound, "stream", stream)
    with pytest.raises(m.ConversionError, match="protected with a password"):
        m.convert_file(HERE / "word97.doc", tmp_path / "x.fb2")



def test_old_word_lists_keep_their_bullets_and_numbers(tmp_path):
    out = tmp_path / "lists.fb2"
    m.convert_file(HERE / "word97-lists.doc", out)
    root = fb2_root(out)
    texts = ["".join(p.itertext()) for p in root.find(FB + "body").iter(FB + "p") if p.getparent().tag == FB + "section"]
    assert texts == ["1. Chapter", "1. sub a", "2. sub b", "2. Second", "3. sub again", "• bullet inner"]


def test_old_word_joined_cells_stay_joined(tmp_path):
    out = tmp_path / "lists.fb2"
    m.convert_file(HERE / "word97-lists.doc", out)
    rows = [[(td.text, td.get("colspan"), td.get("rowspan")) for td in tr] for tr in fb2_root(out).iter(FB + "tr")]
    assert rows == [[("tall", None, "2"), ("B", None, None), ("C", None, None)],
                    [("E", None, None), ("F", None, None)],
                    [("wide", "3", None)]]


@pytest.mark.parametrize("number, nfc, text", [
    (4, 0, "4"), (4, 1, "IV"), (14, 2, "xiv"), (28, 3, "AB"), (2, 4, "b"), (7, 22, "07"), (3, 23, "")])
def test_list_numbers_are_written_as_word_shows_them(number, nfc, text):
    import doc_to_fb2
    assert doc_to_fb2.list_number(number, nfc) == text
