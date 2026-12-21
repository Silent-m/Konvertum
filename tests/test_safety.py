"""Checks for damaged or hostile book files."""
import sys
import types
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


FB2 = ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
       'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>T</book-title>'
       '<lang>en</lang></title-info></description><body><section>{}</section></body></FictionBook>')


def word_file(path, link=None, extra=None):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    doc = Document()
    par = doc.add_paragraph("text ")
    if link:
        rid = doc.part.relate_to(link, "http://schemas.openxmlformats.org/officeDocument/2006/"
                                       "relationships/hyperlink", is_external=True)
        el = OxmlElement("w:hyperlink")
        el.set(qn("r:id"), rid)
        el.append(par.add_run("link")._r)
        par._p.append(el)
    doc.save(path)
    if extra:
        with zipfile.ZipFile(path, "a", zipfile.ZIP_DEFLATED) as zf:
            with zf.open("word/media/zeros.bin", "w", force_zip64=True) as f:
                for _ in range(extra):
                    f.write(b"\0" * (1 << 20))


def test_word_zip_bomb_is_refused(tmp_path, monkeypatch):
    monkeypatch.setattr(docx_to_fb2, "MAX_DOCX_SIZE", 8 * 1024 * 1024)
    src = tmp_path / "bomb.docx"
    word_file(src, extra=16)  # 16 MB of zeros packed into a few kilobytes
    assert src.stat().st_size < 1024 * 1024
    with pytest.raises(m.ConversionError, match="too large"):
        m.convert_file(src, tmp_path / "bomb.fb2")


@pytest.mark.parametrize("link,kept", [("file:///C:/Windows/win.ini", False), (r"\\server\share\x", False),
                                       ("javascript:alert(1)", False), ("https://example.com/", True)])
def test_word_links_to_files_are_not_carried_over(tmp_path, link, kept):
    src = tmp_path / "links.docx"
    word_file(src, link=link)
    out = m.convert_file(src, tmp_path / "links.fb2")
    text = out.read_text(encoding="utf-8")
    assert (link in text) == kept
    assert "link" in text  # the words stay, only the link goes


def test_failed_conversion_keeps_existing_file(tmp_path):
    src = tmp_path / "broken.fb2"
    src.write_text("<FictionBook><body>not closed", encoding="utf-8")
    out = tmp_path / "broken.docx"
    out.write_bytes(b"an older result")
    with pytest.raises(m.ConversionError):
        m.convert_file(src, out)
    assert out.read_bytes() == b"an older result"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["broken.docx", "broken.fb2"]


def test_failure_while_writing_keeps_existing_file(tmp_path, monkeypatch):
    import fb2_text

    def half_written(root, out, options):
        Path(out).write_text("half", encoding="utf-8")
        raise m.ConversionError("the disk is full")

    monkeypatch.setattr(fb2_text, "write_text", half_written)
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    out = tmp_path / "book.txt"
    out.write_text("an older result", encoding="utf-8")
    with pytest.raises(m.ConversionError):
        m.convert_file(src, out)
    assert out.read_text(encoding="utf-8") == "an older result"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.fb2", "book.txt"]


def test_successful_conversion_leaves_no_temporary_file(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    for fmt in ("docx", "rtf", "epub", "txt"):
        m.convert_file(src, tmp_path / f"book.{fmt}")
    assert not [p for p in tmp_path.iterdir() if ".part" in p.name]


def test_many_books_never_write_over_a_book(tmp_path):
    book = tmp_path / "a.fb2"
    book.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    epub = m.convert_file(book, tmp_path / "made.epub")
    with zipfile.ZipFile(tmp_path / "a.zip", "w") as zf:  # an EPUB book in a zip becomes a.fb2 ...
        zf.write(epub, "a.epub")
    plan = m.plan_batch([book, tmp_path / "a.zip"], None, "fb2")  # ... next to the FB2 book a.fb2
    outs = {src.name: out for src, out, error in plan}
    assert outs["a.zip"].name == "a (2).fb2"
    assert outs["a.fb2"].name == "a.docx"


def test_pdf_with_very_many_columns(tmp_path):
    pytest.importorskip("reportlab")
    cells = '<td colspan="99999">x</td>'
    src = tmp_path / "wide.fb2"
    src.write_text(FB2.format(f"<table><tr>{cells}</tr><tr>" + "<td>y</td>" * 70 + "</tr></table>"),
                   encoding="utf-8")
    assert m.convert_file(src, tmp_path / "wide.pdf").stat().st_size > 0


def test_libreoffice_is_not_taken_from_the_current_folder(tmp_path, monkeypatch):
    fake = tmp_path / ("soffice.exe" if m.os.name == "nt" else "soffice")
    fake.write_text("")
    fake.chmod(0o755)
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv("PATH", ".")
    found = m.find_soffice()
    assert found is None or Path(found).resolve() != fake.resolve()


def test_result_is_copied_in_when_it_cannot_be_renamed(tmp_path, monkeypatch):
    def refused(a, b):
        raise PermissionError("held open by another program")

    monkeypatch.setattr(m.os, "replace", refused)
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    out = tmp_path / "book.txt"
    out.write_text("an older result", encoding="utf-8")
    m.convert_file(src, out)
    assert "Hello" in out.read_text(encoding="utf-8")
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.fb2", "book.txt"]


def test_result_replaces_a_link_and_leaves_the_linked_file_alone(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    elsewhere = tmp_path / "elsewhere.txt"
    elsewhere.write_text("keep me", encoding="utf-8")
    out = tmp_path / "book.txt"
    try:
        out.symlink_to(elsewhere)
    except OSError:  # Windows makes links only in developer mode
        pytest.skip("links cannot be made here")
    m.convert_file(src, out)
    assert not out.is_symlink() and "Hello" in out.read_text(encoding="utf-8")
    assert elsewhere.read_text(encoding="utf-8") == "keep me"


def test_result_is_never_copied_through_a_link(tmp_path, monkeypatch):
    def refused(a, b):
        raise PermissionError("held open by another program")

    monkeypatch.setattr(m.os, "replace", refused)
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    elsewhere = tmp_path / "elsewhere.txt"
    elsewhere.write_text("keep me", encoding="utf-8")
    out = tmp_path / "book.txt"
    try:
        out.symlink_to(elsewhere)
    except OSError:  # Windows makes links only in developer mode
        pytest.skip("links cannot be made here")
    with pytest.raises(m.ConversionError, match="is a link to another file"):
        m.convert_file(src, out)
    assert out.is_symlink() and elsewhere.read_text(encoding="utf-8") == "keep me"


def test_failed_copy_puts_the_earlier_result_back(tmp_path, monkeypatch):
    """When the result can only be copied in and the copy breaks off half way (a full disk), the
    file that was there keeps its earlier contents and no temporary file is left."""
    real_copy = m.shutil.copyfile

    def refused(a, b):
        raise PermissionError("held open by another program")

    def breaks_off(a, b):
        if ".part" in Path(a).name:
            Path(b).write_text("half", encoding="utf-8")
            raise OSError("the disk is full")
        return real_copy(a, b)

    monkeypatch.setattr(m.os, "replace", refused)
    monkeypatch.setattr(m.shutil, "copyfile", breaks_off)
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    out = tmp_path / "book.txt"
    out.write_text("an older result", encoding="utf-8")
    with pytest.raises(m.ConversionError, match="could not be saved"):
        m.convert_file(src, out)
    assert out.read_text(encoding="utf-8") == "an older result"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.fb2", "book.txt"]


def test_cancel_while_the_result_is_put_in_place(tmp_path, monkeypatch):
    """Cancel that comes while the finished result is being given its name: the result is
    completed and reported as saved, never left half in place."""
    real_replace = m.os.replace
    calls = []

    def cancelled_once(a, b):
        real_replace(a, b)
        calls.append(b)
        if len(calls) == 1:
            raise m.Cancelled

    monkeypatch.setattr(m.os, "replace", cancelled_once)
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    out = tmp_path / "book.txt"
    out.write_text("an older result", encoding="utf-8")
    assert m.convert_file(src, out) == out
    assert "Hello" in out.read_text(encoding="utf-8")
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.fb2", "book.txt"]


def markdown_book(tmp_path, count):
    from test_fb2_to_docx import png
    import base64
    pictures = "".join(f'<image l:href="#p{i}.png"/>' for i in range(count))
    binaries = "".join(f'<binary id="p{i}.png" content-type="image/png">{base64.b64encode(png(4, 4 + i)).decode()}</binary>'
                       for i in range(count))
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format(f"<p>Hello</p>{pictures}").replace("</FictionBook>", binaries + "</FictionBook>"),
                   encoding="utf-8")
    return src


def test_cancel_while_markdown_pictures_are_put_in_place(tmp_path, monkeypatch):
    src = markdown_book(tmp_path, 3)
    real_replace = m.os.replace
    calls = []

    def cancelled_once(a, b):
        real_replace(a, b)
        calls.append(b)
        if len(calls) == 1:
            raise m.Cancelled

    monkeypatch.setattr(m.os, "replace", cancelled_once)
    out = m.convert_file(src, tmp_path / "book.md")
    assert sorted(p.name for p in (tmp_path / "book_files").iterdir()) == ["img1.png", "img2.png", "img3.png"]
    assert "img3.png" in out.read_text(encoding="utf-8")
    assert not [p for p in tmp_path.iterdir() if p.name.startswith("~")]


def test_markdown_file_is_replaced_only_after_its_pictures(tmp_path, monkeypatch):
    src = markdown_book(tmp_path, 2)
    out = tmp_path / "book.md"
    out.write_text("an older result", encoding="utf-8")
    real_replace = m.os.replace

    def picture_refused(a, b):
        if Path(b).suffix == ".png":
            raise OSError("the picture is held open by another program")
        real_replace(a, b)

    monkeypatch.setattr(m.os, "replace", picture_refused)
    with pytest.raises(m.ConversionError, match="could not be saved"):
        m.convert_file(src, out)
    assert out.read_text(encoding="utf-8") == "an older result"


def test_settings_file_is_never_left_half_written(tmp_path, monkeypatch):
    import os
    import fb2_i18n
    monkeypatch.setenv("APPDATA", str(tmp_path))
    assert fb2_i18n.save_settings(language="ru", font="Arial")
    path = tmp_path / "Konvertum" / "settings.json"
    before = path.read_bytes()

    def power_cut(fd):  # the new text is written but has not reached the disk yet
        raise OSError("power cut")
    monkeypatch.setattr(os, "fsync", power_cut)
    assert not fb2_i18n.save_settings(font="Times New Roman")
    assert path.read_bytes() == before  # the earlier settings are whole
    assert [p.name for p in path.parent.iterdir()] == ["settings.json"]  # no part file left over
    monkeypatch.undo()
    monkeypatch.setenv("APPDATA", str(tmp_path))
    assert fb2_i18n.save_settings(font="Times New Roman")
    assert fb2_i18n.load_settings()["font"] == "Times New Roman"


def test_libreoffice_is_found_where_windows_records_its_install(tmp_path, monkeypatch):
    folder = tmp_path / "Office" / "program"
    folder.mkdir(parents=True)
    (folder / "soffice.exe").write_text("")
    records = {("HKCU", r"SOFTWARE\LibreOffice\UNO\InstallPath"): str(folder)}

    class Key:
        def __init__(self, root, key):
            if (root, key) not in records:
                raise OSError("no such key")
            self.value = records[(root, key)]

        def __enter__(self):
            return self

        def __exit__(self, *args):
            return False

    fake = types.SimpleNamespace(HKEY_LOCAL_MACHINE="HKLM", HKEY_CURRENT_USER="HKCU", OpenKey=Key,
                                 QueryValueEx=lambda key, name: (key.value, 1))
    monkeypatch.setitem(sys.modules, "winreg", fake)
    assert m.registry_soffice() == str(folder / "soffice.exe")
    records[("HKCU", r"SOFTWARE\LibreOffice\UNO\InstallPath")] = str(tmp_path / "gone")
    assert m.registry_soffice() is None  # a recorded install that was removed is not used


def test_a_leftover_work_folder_is_named_once(tmp_path, monkeypatch):
    import fb2_i18n
    monkeypatch.setattr(m, "NOTED_LEFTOVERS", set())
    src = tmp_path / "a.fb2"
    src.write_text(FB2.format("<p>Text</p>"), encoding="utf-8")
    left = tmp_path / "~konvertum-abc123"
    left.mkdir()
    (left / "earlier.docx").write_text("x")
    old = m.time.time() - 3600
    m.os.utime(left, (old, old))
    fresh = tmp_path / "~konvertum-now456"  # may belong to a conversion that is running
    fresh.mkdir()
    report = []
    m.convert_file(src, tmp_path / "a.txt", report=report)
    assert len(report) == 1 and '"~konvertum-abc123"' in report[0] and "now456" not in report[0]
    assert left.exists() and fresh.exists()  # named, never removed
    report = []
    m.convert_file(src, tmp_path / "b.txt", report=report)
    assert report == []
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(f'An unfinished conversion (for example during a power cut) left the folder '
                            f'"~konvertum-abc" in {tmp_path}. It may hold an earlier version of a result: look '
                            f'inside, keep what you need, then delete the folder.').startswith(
        "Незавершённое конвертирование (например, при отключении питания) оставило папку «~konvertum-abc»")


def test_a_leftover_work_folder_is_named_after_many_books(tmp_path, monkeypatch):
    monkeypatch.setattr(m, "NOTED_LEFTOVERS", set())
    for name in ("a", "b"):
        (tmp_path / f"{name}.fb2").write_text(FB2.format("<p>Text</p>"), encoding="utf-8")
    out = tmp_path / "out"
    left = out / "~konvertum-xyz"
    left.mkdir(parents=True)
    old = m.time.time() - 3600
    m.os.utime(left, (old, old))
    done, _, _ = m.convert_many(m.plan_batch(m.find_books([tmp_path]), out, "txt"))
    notes = m.batch_notes(done)
    assert len(done) == 2 and len(notes) == 1 and "~konvertum-xyz" in notes[0]
