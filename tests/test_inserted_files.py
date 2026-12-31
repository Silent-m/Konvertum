"""Whole files inside a Word document (altChunk), and Word templates."""
import io
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import word_inserted  # noqa: E402

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WORD = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
TEMPLATES = {".dotx": "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
             ".dotm": "application/vnd.ms-word.template.macroEnabledTemplate.main+xml"}
PAGE = "<html><head><title>Tab</title></head><body><h1>Web heading</h1><p>Web <b>words</b> żółć</p></body></html>"
RTF = rb"{\rtf1\ansi Rtf words.{\super\chftn}{\footnote\pard Rtf note.}\par}"


def png(size=(8, 8)):
    out = io.BytesIO()
    Image.new("RGB", size, "red").save(out, "PNG")
    return out.getvalue()


def mail():
    import base64
    return ("MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=XX\r\n\r\n--XX\r\n"
            "Content-Type: text/html; charset=\"windows-1251\"\r\nContent-Transfer-Encoding: quoted-printable\r\n"
            "Content-Location: file:///C:/made/page.html\r\n\r\n<html><body><p>=CF=F0=E8=E2=E5=F2 long=\r\n line "
            "<img src=3D\"p/a.png\"></p></body></html>\r\n--XX\r\nContent-Location: file:///C:/made/p/a.png\r\n"
            "Content-Transfer-Encoding: base64\r\nContent-Type: image/png\r\n\r\n" + base64.b64encode(png()).decode()
            + "\r\n--XX--\r\n").encode()


def insert(doc, data, kind, ending="dat", where=None):
    number = len(doc.part.rels) + 1
    part = Part(PackURI(f"/word/afchunk{number}.{ending}"), kind, data, doc.part.package)
    el = etree.Element(W + "altChunk")
    el.set("{%s}id" % R, doc.part.relate_to(part, R + "/aFChunk"))
    if where is not None:
        where.append(el)
    else:
        doc.element.body[-1].addprevious(el)  # before the last section's properties


def saved(doc):
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def inner():
    doc = Document()
    doc.add_heading("Inner heading", 1)
    doc.add_paragraph("Inner words.")
    doc.add_picture(io.BytesIO(png()))
    return saved(doc)


def around(*files):
    doc = Document()
    doc.add_heading("Outer heading", 1)
    doc.add_paragraph("Before.")
    for data, kind in files:
        insert(doc, data, kind)
    doc.add_paragraph("After.")
    return doc


def converted(doc, tmp_path, fmt="md"):
    src, out, report = tmp_path / "letter.docx", tmp_path / ("out" + m.ending(fmt)), []
    doc.save(src)
    m.convert_file(src, out, options=m.Options(), report=report)
    return out, report


def lines(path):
    return [line for line in path.read_text("utf-8").splitlines() if line.strip()]


@pytest.mark.parametrize("data, kind, shown", [
    (inner(), WORD, ["# Inner heading", "Inner words."]),
    (PAGE.encode(), "text/html", ["# Web heading", "Web **words** żółć"]),
    (PAGE.encode("utf-16"), "application/xhtml+xml", ["# Web heading", "Web **words** żółć"]),
    (RTF, "application/rtf", ["Rtf words.[^1]"]),
    ("Plain żółć.\nSecond.".encode(), "text/plain", ["Plain żółć.", "Second."]),
    (mail(), "message/rfc822", ["Привет long line ![](<out_files/img1.png>)"])])
def test_the_text_stands_at_its_place(tmp_path, data, kind, shown):
    out, report = converted(around((data, kind)), tmp_path)
    found = lines(out)
    assert not report
    at = found.index("Before.")
    assert found[at + 1:at + 1 + len(shown)] == shown
    assert found.index("After.") > at


@pytest.mark.parametrize("fmt", m.ALL_FORMATS)
def test_every_result(tmp_path, fmt):
    doc = around((inner(), WORD), (PAGE.encode(), "text/html"), (RTF, "text/rtf"), (mail(), "message/rfc822"))
    if fmt == "docx":
        fmt = "odt"
    out, report = converted(doc, tmp_path, fmt)
    assert out.stat().st_size and not report
    if fmt != "txt":
        back = tmp_path / "back.txt"
        m.convert_file(out, back, options=m.Options(), report=[])
        out = back
    text = out.read_text("utf-8")
    places = [text.index(word) for word in ("Before.", "Inner words", "Web words", "Rtf words", "Привет", "After.")]
    assert places == sorted(places) and "Rtf note" in text


def test_a_document_that_is_only_one_web_page(tmp_path):
    doc = Document()
    insert(doc, PAGE.encode(), "text/html")
    out, report = converted(doc, tmp_path)
    assert lines(out) == ["# Web heading", "Web **words** żółć"] and not report


def test_pictures_and_notes_of_two_files_stay_apart(tmp_path):
    doc = Document()
    for word, size in (("First", (8, 8)), ("Second", (9, 9))):
        one = Document()
        one.add_paragraph(word)
        one.add_picture(io.BytesIO(png(size)))
        insert(doc, saved(one), WORD)
        insert(doc, RTF.replace(b"Rtf note", word.encode() + b" note"), "text/rtf")
    out, _ = converted(doc, tmp_path, "fb2")
    root = etree.parse(out).getroot()
    pictures = [el.get("id") for el in root.iter("{*}binary")]
    assert len(set(pictures)) == 2
    assert [el.get(m.HREF) if hasattr(m, "HREF") else el.values()[0] for el in root.iter("{*}image")] == ["#" + p for p in pictures]
    notes = ["".join(s.itertext()).split() for s in root.iter("{*}section") if (s.get("id") or "").startswith("n")]
    assert notes == [["1", "First", "note."], ["2", "Second", "note."]]
    assert [a.text for a in root.iter("{*}a")] == ["[1]", "[2]"]


@pytest.mark.parametrize("fmt", ["docx", "html", "fb2"])
def test_in_a_table_cell(tmp_path, fmt):
    doc = Document()
    cell = doc.add_table(1, 1).cell(0, 0)
    cell.text = "Start"
    insert(doc, PAGE.replace("</body>", "<table><tr><td>in it</td></tr></table></body>").encode(), "text/html", where=cell._tc)
    src, out = tmp_path / "a.docm", tmp_path / f"out.{fmt}"
    doc.save(src)
    m.convert_file(src, out, options=m.Options(), report=[])
    m.convert_file(out, tmp_path / "back.txt", options=m.Options(), report=[])
    text = " ".join((tmp_path / "back.txt").read_text("utf-8").split())
    assert text.index("Start") < text.index("Web heading") < text.index("Web words żółć") < text.index("in it")
    if fmt == "fb2":
        assert b"urn:konvertum" not in out.read_bytes()


@pytest.mark.parametrize("data, kind", [(b"PK\x03\x04 damaged", WORD), (b"\1\2\0\0", "application/octet-stream"), (b"", "text/plain"),
                                        (b"<html><body></body></html>", "text/html")])
def test_a_file_that_cannot_be_read_is_told(tmp_path, monkeypatch, data, kind):
    out, report = converted(around((data, kind)), tmp_path)
    assert [line for line in lines(out)] == ["# Outer heading", "Before.", "After."]
    assert len(report) == 1 and "could not be read, so it was left out" in report[0]
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "пропущен" in fb2_i18n.message(report[0])


def test_a_file_that_is_not_there(tmp_path):
    doc = around()
    etree.SubElement(doc.element.body, W + "altChunk").set("{%s}id" % R, "rId999")
    out, report = converted(doc, tmp_path)
    assert "After." in lines(out) and len(report) == 1 and "is not stored in it" in report[0]


def test_files_inside_each_other_have_an_end(tmp_path):
    data = inner()
    for _ in range(6):
        doc = Document()
        doc.add_paragraph("Level.")
        insert(doc, data, WORD)
        data = saved(doc)
    (tmp_path / "deep.docx").write_bytes(data)
    report = []
    m.convert_file(tmp_path / "deep.docx", tmp_path / "out.md", options=m.Options(), report=report)
    assert lines(tmp_path / "out.md") == ["Level."] * (word_inserted.MAX_DEPTH + 1)
    assert len(report) == 1


def test_all_the_files_are_measured_together(tmp_path, monkeypatch):
    monkeypatch.setattr(word_inserted, "MAX_ELEMENTS", 100)
    page = ("<html><body>" + "<p>a</p>" * 60 + "</body></html>").encode()
    with pytest.raises(m.ConversionError, match="too many elements"):
        converted(around((page, "text/html"), (page, "text/html")), tmp_path)


def test_a_packed_bomb_inside_is_refused(tmp_path):
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(inner())) as zf, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as copy:
        for info in zf.infolist():
            copy.writestr(info.filename, zf.read(info))
        copy.writestr("word/more.xml", b" " * 50_000_000)
    _, report = converted(around((out.getvalue(), WORD)), tmp_path)
    assert len(report) == 1 and "left out" in report[0]


def test_an_inserted_page_reads_no_file_of_the_computer(tmp_path):
    (tmp_path / "secret.png").write_bytes(png())
    page = b'<html><body><p>Words <img src="secret.png"></p></body></html>'
    out, _ = converted(around((page, "text/html")), tmp_path, "fb2")
    assert b"<binary" not in out.read_bytes()


@pytest.mark.parametrize("ending", TEMPLATES)
def test_templates(tmp_path, ending):
    src = tmp_path / f"letter{ending}"
    with zipfile.ZipFile(io.BytesIO(inner())) as zf, zipfile.ZipFile(src, "w") as copy:
        for info in zf.infolist():
            copy.writestr(info, zf.read(info).replace(WORD.encode(), TEMPLATES[ending].encode()))
    for fmt in ("docx", "md"):
        m.convert_file(src, tmp_path / f"out.{fmt}", options=m.Options(), report=[])
    assert lines(tmp_path / "out.md")[:2] == ["# Inner heading", "Inner words."]
