"""Tests for ODT output and input (fb2_odt, odt_to_fb2) and the folder search for every kind of file. Run with: python -m pytest"""
import base64
import io
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from test_fb2_to_docx import fb2, png  # noqa: E402

HERE = Path(__file__).resolve().parent
FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
BOOK = ("<section><title><p>Глава 1</p></title>"
        "<p>Обычный <strong>жирный</strong> и <emphasis>курсив</emphasis>, x<sup>2</sup>"
        '<a l:href="#n1" type="note">[1]</a>.</p><image l:href="#pic.png"/>'
        '<table><tr><th rowspan="2">Город</th><th colspan="2">Год</th></tr>'
        "<tr><td>1897</td><td>1926</td></tr><tr><td>Киев</td><td>1</td><td>2</td></tr></table></section>"
        "<section><title><p>Глава 2</p></title><p>Конец.</p></section>")
NOTE = '<section id="n1"><title><p>1</p></title><p>Текст сноски.</p></section>'
PICTURE = f'<binary id="pic.png" content-type="image/png">{base64.b64encode(png(40, 20)).decode()}</binary>'


def make_odt(tmp_path, more="", **options):
    src = tmp_path / "book.fb2"
    src.write_text(fb2(BOOK + more, NOTE, extra=PICTURE), encoding="utf-8")
    out = tmp_path / "book.odt"
    m.convert_file(src, out, options=m.Options(**options))
    return out


def fb2_root(path):
    return etree.parse(str(path)).getroot()


# ---------- ODT output ----------
def test_odt_is_a_valid_opendocument_file(tmp_path):
    out = make_odt(tmp_path, more='<section><title><p>Глава 3</p></title><p>Конец.</p></section>')
    with zipfile.ZipFile(out) as z:
        first = z.infolist()[0]
        assert first.filename == "mimetype" and first.compress_type == zipfile.ZIP_STORED
        assert z.read("mimetype") == b"application/vnd.oasis.opendocument.text"
        for name in ("content.xml", "styles.xml", "meta.xml", "META-INF/manifest.xml"):
            etree.fromstring(z.read(name))  # well-formed
        content = etree.fromstring(z.read("content.xml"))
        meta = z.read("meta.xml").decode()
        pictures = [n for n in z.namelist() if n.startswith("Pictures/")]
    headings = [("".join(h.itertext()), h.get(TEXT + "outline-level")) for h in content.iter(TEXT + "h")]
    assert ("Глава 1", "1") in headings and ("Глава 2", "1") in headings
    assert len(list(content.iter(TEXT + "note"))) == 1
    assert content.find(f".//{TEXT}table-of-content") is not None  # the table of contents, as LibreOffice's own
    cells = list(content.iter(TABLE + "table-cell"))
    assert any(c.get(TABLE + "number-rows-spanned") == "2" for c in cells)
    assert any(c.get(TABLE + "number-columns-spanned") == "2" for c in cells)
    assert "<dc:title>Book</dc:title>" in meta and pictures == ["Pictures/0001.png"]


def test_odt_settings(tmp_path):
    out = make_odt(tmp_path, font="Times New Roman", font_size=14, paper="a5", margins=1.5, page_breaks=1,
                   pictures=False, toc=False)
    with zipfile.ZipFile(out) as z:
        styles = z.read("styles.xml").decode()
        content = z.read("content.xml").decode()
        assert not [n for n in z.namelist() if n.startswith("Pictures/")]
    assert 'fo:page-width="14.799cm"' in styles and 'fo:margin-left="1.499cm"' in styles
    assert "Times New Roman" in styles and "Calibri" not in styles + content and 'fo:font-size="14pt"' in styles
    assert 'fo:break-before="page"' in content and "table-of-content" not in content


def test_odt_round_trip(tmp_path):
    out = make_odt(tmp_path)
    back = tmp_path / "back.fb2"
    m.convert_file(out, back)
    root = fb2_root(back)
    titles = ["".join(t.itertext()).strip() for t in root.iter(FB + "title")]
    assert "Глава 1" in titles and "Глава 2" in titles and "Содержание" not in "".join(root.itertext())
    assert root.find(f".//{FB}book-title").text == "Book"
    assert root.find(f".//{FB}a[@type='note']") is not None
    td = [t.attrib for t in root.iter(FB + "td")]
    assert {"rowspan": "2"} in td and {"colspan": "2"} in td
    assert len(root.findall(FB + "binary")) == 1


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice is not installed")
def test_odt_opens_in_libreoffice(tmp_path):
    out = make_odt(tmp_path)
    profile = f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}"
    subprocess.run(["soffice", profile, "--headless", "--convert-to", "txt:Text (encoded):UTF8",
                    "--outdir", str(tmp_path), str(out)], check=True, capture_output=True, timeout=120)
    text = (tmp_path / "book.txt").read_text(encoding="utf-8-sig")
    assert "Глава 2" in text and "Обычный жирный и курсив, x2" in text and "Конец." in text


def test_odt_text_with_spaces_and_tabs():
    import fb2_odt
    assert fb2_odt.odf_text("a  b   c\td") == 'a <text:s/>b <text:s text:c="2"/>c<text:tab/>d'
    assert fb2_odt.odf_text(" x<y") == "<text:s/>x&lt;y"


def test_odt_is_offered_for_every_kind_of_file(tmp_path):
    assert "odt" in m.FORMATS and "odt" in m.formats_for(tmp_path / "a.epub")
    assert "odt" not in m.formats_for(tmp_path / "a.odt")
    assert m.default_output(tmp_path / "a.odt") == tmp_path / "a.fb2"


# ---------- ODT input ----------
def test_libreoffice_odt_is_read(tmp_path):
    out = tmp_path / "rich.fb2"
    m.convert_file(HERE / "libreoffice.odt", out)
    root = fb2_root(out)
    text = "".join(root.itertext())
    assert root.find(f".//{FB}book-title").text == "Rich Document"
    assert root.find(f".//{FB}author/{FB}last-name").text == "Petrov"
    assert root.find(f".//{FB}lang").text == "en"
    assert [t.text for t in root.iter(FB + "strong")] == ["bold"] and root.find(f".//{FB}sup").text == "2"
    assert root.find(f".//{FB}a").get("{http://www.w3.org/1999/xlink}href") == "https://example.org/"
    assert "First bullet" in text and "A quotation here." in "".join(root.find(f".//{FB}cite").itertext())
    assert root.find(f".//{FB}td").get("colspan") == "2"


def odt_bytes(content, mimetype=b"application/vnd.oasis.opendocument.text"):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("mimetype", mimetype)
        z.writestr("content.xml", content)
    return buf.getvalue()


def test_odt_problems_are_reported(tmp_path):
    cases = [
        (b"not a zip", "is not a valid ODT file"),
        (odt_bytes("<x/>", b"application/vnd.oasis.opendocument.spreadsheet"), "OpenDocument spreadsheet"),
        (odt_bytes('<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "b">]><x/>'), "refused for safety"),
        (odt_bytes('<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>'),
         "has no text to convert"),
    ]
    for data, message in cases:
        src = tmp_path / "x.odt"
        src.write_bytes(data)
        with pytest.raises(m.ConversionError, match=message):
            m.convert_file(src, tmp_path / "x.fb2")
    bomb = io.BytesIO()
    with zipfile.ZipFile(bomb, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", b"<a>" + b" " * 50_000_000 + b"</a>")
    (tmp_path / "x.odt").write_bytes(bomb.getvalue())
    with pytest.raises(m.ConversionError, match="refused for safety"):
        m.convert_file(tmp_path / "x.odt", tmp_path / "x.fb2")


# ---------- Folder… and every kind of file ----------
def test_folder_finds_fb2_books_only_by_default(tmp_path):
    for name in ("a.fb2", "b.docx", "c.doc", "d.odt", "e.epub", "f.txt", "g.mobi", "~$lock.docx",
                 "~0123abcd.part.docx", "h.png"):
        (tmp_path / name).write_bytes(b"x")
    assert [p.name for p in m.find_books([tmp_path])] == ["a.fb2"]
    found = [p.name for p in m.find_books([tmp_path], kinds=tuple(m.FILE_KINDS))]
    assert found == ["a.fb2", "b.docx", "c.doc", "d.odt", "e.epub", "f.txt", "g.mobi"]


def test_folder_of_every_kind_from_the_command_line(tmp_path, monkeypatch, capsys):
    shutil.copy(HERE / "libreoffice.odt", tmp_path / "document.odt")
    (tmp_path / "book.fb2").write_text(fb2(BOOK, NOTE, extra=PICTURE), encoding="utf-8")
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", str(tmp_path), "-f", "docx", "--all-kinds"])
    m.main()
    assert (tmp_path / "book.docx").exists() and (tmp_path / "document.docx").exists()
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", str(tmp_path / "document.odt")])
    m.main()
    assert (tmp_path / "document.fb2").exists()


def test_long_annotation_with_the_book_page(tmp_path):
    text = fb2(BOOK).replace("<lang>ru</lang>", "<lang>ru</lang><annotation><p>" + "слово " * 200
                             + "</p></annotation>")
    src = tmp_path / "book.fb2"
    src.write_text(text, encoding="utf-8")
    for fmt in ("docx", "odt", "rtf"):
        m.convert_file(src, tmp_path / f"book.{fmt}", options=m.Options(info_page=True))
    from docx import Document
    comments = Document(tmp_path / "book.docx").core_properties.comments
    assert len(comments) <= 255 and comments.endswith("…")
