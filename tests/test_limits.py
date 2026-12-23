"""Checks for the findings of the outside review of 0.18.0: archives listing very many files, deeply
nested ODT files, pictures far too large, memory use, links in folders and putting results in place.
Run with: python -m pytest"""
import base64
import io
import os
import struct
import sys
import tracemalloc
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
import zip_limits  # noqa: E402
from test_safety import FB2, markdown_book  # noqa: E402

ODT_NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
          'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
          'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
          'xmlns:xlink="http://www.w3.org/1999/xlink"')


def odt(path, body, files=()):
    content = (f'<?xml version="1.0"?><office:document-content {ODT_NS}><office:body><office:text>'
               f'{body}</office:text></office:body></office:document-content>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", content)
        for name, data in files:
            z.writestr(name, data)
    return path


def many_files_zip(path, count, first=("mimetype", "application/epub+zip")):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as z:
        z.writestr(*first)
        for i in range(count):
            z.writestr(f"{i:06d}", b"")
    return path


def huge_jpeg():
    """A small JPEG whose header says 65000 x 65000 pixels."""
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (8, 8), "red").save(buf, "JPEG")
    data = bytearray(buf.getvalue())
    i = data.index(b"\xff\xc0")
    data[i + 5:i + 9] = struct.pack(">HH", 65000, 65000)
    return bytes(data)


# ---------- archives that list very many files (review points 4 and 7) ----------
@pytest.mark.parametrize("suffix", [".epub", ".docx", ".odt", ".cbz", ".zip"])
def test_archive_with_too_many_files_is_refused_before_it_is_opened(tmp_path, monkeypatch, suffix):
    monkeypatch.setattr(zip_limits, "MAX_ZIP_ENTRIES", 50)
    src = many_files_zip(tmp_path / f"many{suffix}", 60)
    opened = []
    real = zipfile.ZipFile.__init__

    def spy(self, file, *args, **kwargs):
        opened.append(file)
        real(self, file, *args, **kwargs)
    monkeypatch.setattr(zipfile.ZipFile, "__init__", spy)
    with pytest.raises(m.ConversionError, match="too many files"):
        m.convert_file(src, tmp_path / "out.fb2" if suffix != ".zip" else tmp_path / "out.docx")
    assert not [f for f in opened if str(f) == str(src)]  # zipfile never read its list of files


def test_archive_whose_list_of_files_is_too_large(tmp_path):
    src = many_files_zip(tmp_path / "a.epub", 3)
    data = bytearray(src.read_bytes())
    end = data.rindex(b"PK\x05\x06")
    struct.pack_into("<I", data, end + 12, zip_limits.MAX_ZIP_DIRECTORY + 1)  # the size it claims
    src.write_bytes(bytes(data))
    with pytest.raises(zipfile.BadZipFile, match="too many files"):
        zip_limits.check_zip(src)


def test_zip64_archive_is_measured(tmp_path):
    src = many_files_zip(tmp_path / "big.zip", 70_000)  # over 65535 files: zipfile writes ZIP64 records
    with open(src, "rb") as fp:
        assert zip_limits.directory_size(fp)[0] == 70_001
    zip_limits.check_zip(src)  # still allowed


def test_ordinary_archives_still_open(tmp_path):
    src = many_files_zip(tmp_path / "few.zip", 10)
    with zip_limits.open_zip(src) as zf:
        assert len(zf.namelist()) == 11
    with zip_limits.open_zip(io.BytesIO(src.read_bytes())) as zf:
        assert len(zf.namelist()) == 11


# ---------- ODT (review points 1, 2, 3 and 10) ----------
def test_deeply_nested_odt_sections_stop_at_the_depth_limit(tmp_path):
    deep = "<text:section>" * 230 + "<text:p>deep</text:p>" + "</text:section>" * 230
    src = odt(tmp_path / "deep.odt", deep)
    with pytest.raises(m.ConversionError, match="nested too deeply"):
        m.convert_file(src, tmp_path / "deep.fb2")


def test_odt_parser_keeps_its_own_limits(tmp_path):
    deep = "<text:span>" * 300 + "x" + "</text:span>" * 300
    src = odt(tmp_path / "deep.odt", f"<text:p>{deep}</text:p>")
    with pytest.raises(m.ConversionError, match="nested too deeply"):
        m.convert_file(src, tmp_path / "deep.fb2")


def test_not_an_odt_file_is_not_read_whole(tmp_path, monkeypatch):
    src = tmp_path / "x.odt"
    src.write_bytes(b"not a zip archive" * 1000)

    def refused(self):
        raise AssertionError("the whole file was read")
    monkeypatch.setattr(Path, "read_bytes", refused)
    with pytest.raises(m.ConversionError, match="not a valid ODT file"):
        m.convert_file(src, tmp_path / "x.fb2")
    src.write_bytes(b"<?xml version='1.0'?><office:document/>")
    with pytest.raises(m.ConversionError, match="flat OpenDocument"):
        m.convert_file(src, tmp_path / "x.fb2")


def test_odt_picture_over_the_limit_is_not_unpacked(tmp_path, monkeypatch):
    import odt_to_fb2
    monkeypatch.setattr(odt_to_fb2, "MAX_PICTURE_SIZE", 1000)
    frame = ('<text:p>Text<draw:frame><draw:image xlink:href="Pictures/big.png"/></draw:frame></text:p>')
    src = odt(tmp_path / "pic.odt", frame, files=[("Pictures/big.png", b"\x89PNG" + b"\0" * 5000)])
    real = zipfile.ZipFile.read

    def spy(self, name, *args):
        if str(getattr(name, "filename", name)).endswith(".png"):
            raise AssertionError("the picture was unpacked")
        return real(self, name, *args)
    monkeypatch.setattr(zipfile.ZipFile, "read", spy)
    report = []
    m.convert_file(src, tmp_path / "pic.fb2", report=report)
    assert any("big.png" in line for line in report)


def test_picture_text_in_a_web_page_is_measured_before_it_is_unpacked(tmp_path, monkeypatch):
    import html_to_fb2
    monkeypatch.setattr(html_to_fb2, "MAX_PICTURE_SIZE", 1000)
    payload = base64.b64encode(b"\x89PNG" + b"\0" * 3000).decode()
    src = tmp_path / "page.html"
    src.write_text(f'<html><body><p>Text</p><img src="data:image/png;base64,{payload}"></body></html>',
                   encoding="utf-8")
    real = html_to_fb2.base64.b64decode
    sizes = []
    monkeypatch.setattr(html_to_fb2.base64, "b64decode", lambda data, *a, **k: sizes.append(len(data)) or real(
        data, *a, **k))
    m.convert_file(src, tmp_path / "page.fb2")
    assert not [n for n in sizes if n > 2000]


# ---------- pictures far too large (review point 5) ----------
@pytest.mark.parametrize("fmt", ["docx", "odt", "rtf", "pdf", "epub", "html", "md"])
def test_jpeg_with_far_too_many_pixels_is_left_out(tmp_path, fmt):
    pytest.importorskip("PIL")
    if fmt == "pdf":
        pytest.importorskip("reportlab")
    data = base64.b64encode(huge_jpeg()).decode()
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format('<p>Text</p><image l:href="#big.jpg"/>').replace(
        "</FictionBook>", f'<binary id="big.jpg" content-type="image/jpeg">{data}</binary></FictionBook>'),
        encoding="utf-8")
    report = []
    m.convert_file(src, tmp_path / f"book.{fmt}", report=report)
    assert report == ['Picture "big.jpg" ' + m.TOO_MANY_PIXELS]


def test_readers_leave_out_jpeg_with_far_too_many_pixels(tmp_path):
    pytest.importorskip("PIL")
    from docx import Document
    big = tmp_path / "big.jpg"
    big.write_bytes(huge_jpeg())
    epub_src = tmp_path / "book.epub"
    with zipfile.ZipFile(epub_src, "w") as z:
        z.writestr("mimetype", "application/epub+zip")
        z.writestr("META-INF/container.xml", '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
                   '<rootfiles><rootfile full-path="c.opf"/></rootfiles></container>')
        z.writestr("c.opf", '<package xmlns="http://www.idpf.org/2007/opf"><metadata/><manifest>'
                   '<item id="p" href="p.xhtml" media-type="application/xhtml+xml"/>'
                   '<item id="i" href="big.jpg" media-type="image/jpeg"/></manifest>'
                   '<spine><itemref idref="p"/></spine></package>')
        z.writestr("p.xhtml", '<html xmlns="http://www.w3.org/1999/xhtml"><body><p>Text</p>'
                   '<img src="big.jpg"/></body></html>')
        z.write(big, "big.jpg")
    report = []
    out = m.convert_file(epub_src, tmp_path / "from-epub.fb2", report=report)
    assert "far too large" in " ".join(report) and b"<binary" not in out.read_bytes()
    doc = Document()
    doc.add_paragraph("Text")
    small = tmp_path / "small.jpg"
    from PIL import Image
    Image.new("RGB", (8, 8)).save(small)
    doc.add_picture(str(small))
    doc.save(tmp_path / "book.docx")
    with zipfile.ZipFile(tmp_path / "book.docx") as z:  # put the far too large picture in its place
        parts = {n: z.read(n) for n in z.namelist()}
    name = next(n for n in parts if n.startswith("word/media/"))
    parts[name] = big.read_bytes()
    with zipfile.ZipFile(tmp_path / "book.docx", "w") as z:
        for n, data in parts.items():
            z.writestr(n, data)
    report = []
    out = m.convert_file(tmp_path / "book.docx", tmp_path / "from-word.fb2", report=report)
    assert "far too large" in " ".join(report) and b"<binary" not in out.read_bytes()


# ---------- memory (review points 6 and 9) ----------
def test_entity_check_makes_no_copy_of_the_book(monkeypatch):
    # A UTF-16 book, 44 MB (half its bytes are zeros); for UTF-8 books there was never a copy.
    raw = ("<FictionBook>" + "<p>text</p>" * 2_000_000 + "</FictionBook>").encode("utf-16")
    monkeypatch.setattr(m.ET, "fromstring", lambda data: None)
    tracemalloc.start()
    try:
        m.parse_fb2(raw)
        peak = tracemalloc.get_traced_memory()[1]
    finally:
        tracemalloc.stop()
    assert peak < 2_000_000


def test_kindle_book_bytes_are_freed_before_the_epub_is_read(tmp_path, monkeypatch):
    import gc
    import mobi_to_fb2
    from test_kindle import mobi6_book
    src = tmp_path / "book.mobi"
    src.write_bytes(mobi6_book())

    kept = []

    def read(src, data=None):
        raw = Path(src).read_bytes()
        kept.append(raw)
        return raw
    real_epub_book = mobi_to_fb2.epub_book

    def epub_book(*args, **kwargs):
        gc.collect()
        holders = sys.getrefcount(kept[0])  # outside the assert, which keeps values of its own
        assert holders == 2  # held only by this test (and the call): the program let go of it
        assert not isinstance(kwargs["data"], bytes)
        return real_epub_book(*args, **kwargs)
    monkeypatch.setattr(mobi_to_fb2, "read_kindle", read)
    monkeypatch.setattr(mobi_to_fb2, "epub_book", epub_book)
    m.convert_file(src, tmp_path / "book.fb2")


# ---------- folders (review point 11) ----------
def test_folder_skips_links_to_files_elsewhere(tmp_path):
    outside = tmp_path / "outside"
    outside.mkdir()
    (outside / "secret.fb2").write_text("x", encoding="utf-8")
    folder = tmp_path / "books"
    folder.mkdir()
    (folder / "own.fb2").write_text("x", encoding="utf-8")
    try:
        (folder / "link.fb2").symlink_to(outside / "secret.fb2")
    except (OSError, NotImplementedError):
        pytest.skip("links cannot be made here")
    assert [p.name for p in m.find_books([folder])] == ["own.fb2"]
    assert [p.name for p in m.find_books([folder / "link.fb2"])] == ["link.fb2"]  # chosen by name: kept


def test_folder_skips_unfinished_results(tmp_path):
    (tmp_path / "a.fb2").write_text("x", encoding="utf-8")
    work = tmp_path / "~konvertum-abc123"
    work.mkdir()
    (work / "result.part.docx").write_bytes(b"x")
    assert [p.name for p in m.find_books([tmp_path], kinds=tuple(m.FILE_KINDS))] == ["a.fb2"]


# ---------- putting results in place (review point 8) ----------
def test_markdown_pictures_never_go_through_a_link(tmp_path):
    src = markdown_book(tmp_path, 2)
    elsewhere = tmp_path / "elsewhere"
    elsewhere.mkdir()
    (elsewhere / "img1.png").write_bytes(b"precious")
    try:
        (tmp_path / "book_files").symlink_to(elsewhere, target_is_directory=True)
    except (OSError, NotImplementedError):
        pytest.skip("links cannot be made here")
    with pytest.raises(m.ConversionError, match="not an ordinary folder"):
        m.convert_file(src, tmp_path / "book.md")
    assert (elsewhere / "img1.png").read_bytes() == b"precious"
    assert not (tmp_path / "book.md").exists()


def test_failed_picture_puts_the_earlier_pictures_back(tmp_path, monkeypatch):
    src = markdown_book(tmp_path, 3)
    out = tmp_path / "book.md"
    out.write_text("an older result", encoding="utf-8")
    folder = tmp_path / "book_files"
    folder.mkdir()
    for name in ("img1.png", "img2.png", "img3.png", "mine.txt"):
        (folder / name).write_bytes(b"old " + name.encode())
    real_replace = m.os.replace

    def third_refused(a, b):
        if Path(b).name == "img3.png" and Path(b).parent == folder and Path(a).parent.name == "result.part_files":
            raise OSError("the picture is held open by another program")
        real_replace(a, b)
    monkeypatch.setattr(m.os, "replace", third_refused)
    with pytest.raises(m.ConversionError, match="could not be saved"):
        m.convert_file(src, out)
    assert out.read_text(encoding="utf-8") == "an older result"
    assert {p.name: p.read_bytes() for p in folder.iterdir()} == {
        n: b"old " + n.encode() for n in ("img1.png", "img2.png", "img3.png", "mine.txt")}
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.fb2", "book.md", "book_files"]


def test_result_is_written_in_a_private_folder(tmp_path, monkeypatch):
    import fb2_text
    seen = []
    real = fb2_text.write_text

    def write(root, out, options):
        seen.append(Path(out))
        return real(root, out, options)
    monkeypatch.setattr(fb2_text, "write_text", write)
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Hello</p>"), encoding="utf-8")
    m.convert_file(src, tmp_path / "book.txt")
    work = seen[0].parent
    assert work.parent == tmp_path and work.name.startswith("~konvertum-")
    if os.name != "nt":
        assert not os.path.exists(work)  # removed afterwards; while in use it was the program's own:
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.fb2", "book.txt"]


def test_private_folder_is_only_for_this_user(tmp_path):
    if os.name == "nt":
        pytest.skip("Windows folders have no such modes")
    import tempfile
    work = Path(tempfile.mkdtemp(prefix=m.WORK_PREFIX, dir=tmp_path))
    assert work.stat().st_mode & 0o777 == 0o700


# ---------- review part 2 ----------
def test_odt_document_type_is_refused_anywhere(tmp_path):
    content = ('<?xml version="1.0"?><!--' + "x" * 5000 + '--><!DOCTYPE x [<!ENTITY a "b">]>'
               f'<office:document-content {ODT_NS}><office:body><office:text><text:p>Hi</text:p>'
               '</office:text></office:body></office:document-content>')
    src = tmp_path / "dtd.odt"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", content)
    with pytest.raises(m.ConversionError, match="refused for safety"):
        m.convert_file(src, tmp_path / "dtd.fb2")


def test_odt_tables_in_tables_count_towards_the_depth_limit(tmp_path, monkeypatch):
    import odt_to_fb2
    monkeypatch.setattr(odt_to_fb2, "MAX_DEPTH", 5)
    ns = ODT_NS + ' xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"'
    inner = "<text:p>deep</text:p>"
    for _ in range(10):
        inner = f"<table:table><table:table-row><table:table-cell>{inner}</table:table-cell></table:table-row></table:table>"
    content = (f'<?xml version="1.0"?><office:document-content {ns}><office:body><office:text>'
               f'<text:p>Top</text:p>{inner}</office:text></office:body></office:document-content>')
    src = tmp_path / "tables.odt"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", content)
    with pytest.raises(m.ConversionError, match="nested too deeply"):
        m.convert_file(src, tmp_path / "tables.fb2")


def test_web_page_is_not_held_in_memory_with_its_pictures(tmp_path):
    import fb2_html
    from test_safety import markdown_book
    src = markdown_book(tmp_path, 2)
    root = m.load_book(src)
    writer = fb2_html.HtmlWriter(root, m.Options())
    assert "base64," not in writer.page()  # the pictures are written straight into the file
    out = m.convert_file(src, tmp_path / "book.html")
    assert out.read_text(encoding="utf-8").count('src="data:image/png;base64,iVBOR') == 2


def test_cut_off_pictures_switch_is_set_right_before_use():
    pytest.importorskip("PIL")
    from PIL import Image, ImageFile
    buf = io.BytesIO()
    Image.new("RGB", (64, 64), "blue").save(buf, "BMP")
    cut = buf.getvalue()[:-2000]
    ImageFile.LOAD_TRUNCATED_IMAGES = True  # as if a cancelled conversion had left it on
    try:
        png, note = m.to_png(cut)
    finally:
        ImageFile.LOAD_TRUNCATED_IMAGES = False
    assert png is not None and note and "cut off" in note
