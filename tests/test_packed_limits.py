"""Checks for files that unpack to far more than they hold, and for books with too many elements
(paragraphs, italics, notes and the like) to be converted safely. Run with: python -m pytest"""
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import zip_limits  # noqa: E402
from test_fb2_to_docx import CONTAINER, XHTML, png  # noqa: E402
from test_kindle import kindle_file  # noqa: E402
from test_limits import odt  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
PACKED = 4 * 1024 * 1024  # bytes of one repeated sign: they pack about a thousand times smaller


def fb2_book(paragraphs):
    body = "".join(f"<p>Paragraph {i}</p>" for i in range(paragraphs))
    return ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
            '<description><title-info><book-title>T</book-title><lang>en</lang></title-info></description>'
            f'<body><section>{body}</section></body></FictionBook>')


def epub(path, pages, extra=()):
    """An EPUB book whose files are packed (deflated); pages are (file name, body)."""
    items = "".join(f'<item id="p{i}" href="{name}" media-type="application/xhtml+xml"/>'
                    for i, (name, _) in enumerate(pages))
    spine = "".join(f'<itemref idref="p{i}"/>' for i in range(len(pages)))
    opf = ('<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="2.0">'
           '<metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title></metadata>'
           f'<manifest>{items}</manifest><spine>{spine}</spine></package>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/container.xml", CONTAINER)
        zf.writestr("OEBPS/content.opf", opf)
        for name, body in pages:
            zf.writestr("OEBPS/" + name, XHTML.format(body))
        for name, data in extra:
            zf.writestr(name, data)
    return path


def text_of(root):
    return "".join(root.itertext())


# ---------- files that unpack to far more than they hold ----------
def test_ratio_check_refuses_only_far_packed_files(tmp_path):
    src = tmp_path / "a.zip"
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("zeros", b"\0" * PACKED)
        zf.writestr("small", b"\0" * 100_000)  # far packed too, but small: always read
        zf.writestr("text.fb2", fb2_book(20_000))  # ordinary text packs some ten times smaller
    with zip_limits.open_zip(src) as zf:
        assert zf.read("small") and zf.read("text.fb2")
        with pytest.raises(zip_limits.ZipTooLarge, match="unpacks to far more than its size"):
            zf.read("zeros")
        with pytest.raises(zip_limits.ZipTooLarge):
            zf.open(zf.getinfo("zeros"))


def test_epub_page_that_unpacks_to_far_more_is_left_out_unread(tmp_path, monkeypatch):
    src = epub(tmp_path / "b.epub", [("one.xhtml", "<p>Kept page</p>"),
                                     ("two.xhtml", "<p>" + "a" * PACKED + "</p>")])
    root, warnings = m.fb2_source(src)
    assert "Kept page" in text_of(root)
    assert 'Page "two.xhtml" unpacks to far more than its size, so it was left out for safety.' in warnings


def white_bmp():
    """A plain white picture that takes 4 MB unpacked and a few kilobytes packed."""
    import io
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (1200, 1200), "white").save(buf, "BMP")
    return buf.getvalue()


def test_epub_picture_that_unpacks_to_far_more_is_left_out(tmp_path):
    bmp = white_bmp()
    src = epub(tmp_path / "c.epub", [("one.xhtml", '<p>Text</p><img src="big.bmp"/>')],
               extra=[("OEBPS/big.bmp", bmp)])
    root, warnings = m.fb2_source(src)
    assert 'Picture "big.bmp" unpacks to far more than its size, so it was left out for safety.' in warnings
    assert root.find(f"{FB}binary") is None


def test_zipped_book_that_unpacks_to_far_more_is_refused(tmp_path):
    src = tmp_path / "d.fb2.zip"
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("d.fb2", fb2_book(1).replace("Paragraph 0", " " * PACKED))
    with pytest.raises(m.ConversionError, match="d.fb2 inside .* unpacks to far more than its size"):
        m.convert_file(src, tmp_path / "d.txt")


def test_comic_page_that_unpacks_to_far_more_is_left_out(tmp_path):
    src = tmp_path / "e.cbz"
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("01.png", png(8, 8))
        zf.writestr("02.bmp", white_bmp())
    root, warnings = m.fb2_source(src)
    assert len(root.findall(f"{FB}binary")) == 1
    assert any("02.bmp" in w for w in warnings)


def test_word_file_part_that_unpacks_to_far_more_is_refused(tmp_path):
    from test_safety import word_file
    src = tmp_path / "f.docx"
    word_file(src, extra=4)  # 4 MB of zeros in a few kilobytes, well under the size limit
    with pytest.raises(m.ConversionError, match="unpacks to far more than its size"):
        m.convert_file(src, tmp_path / "f.fb2")


# ---------- books with too many elements ----------
@pytest.fixture
def small_limit(monkeypatch):
    monkeypatch.setattr(zip_limits, "MAX_ELEMENTS", 1000)


def test_fb2_book_with_too_many_elements_is_refused_before_it_is_read(tmp_path, monkeypatch, small_limit):
    src = tmp_path / "g.fb2"
    src.write_text(fb2_book(1200), encoding="utf-8")
    monkeypatch.setattr(m, "parse_fb2", lambda *a: pytest.fail("the book was read"))
    with pytest.raises(m.ConversionError, match="too many elements"):
        m.convert_file(src, tmp_path / "g.txt")


def test_fb2_book_under_the_limit_is_converted(tmp_path, small_limit):
    src = tmp_path / "h.fb2"
    src.write_text(fb2_book(300), encoding="utf-8")
    m.convert_file(src, tmp_path / "h.txt")
    assert "Paragraph 299" in (tmp_path / "h.txt").read_text(encoding="utf-8")


def test_epub_pages_are_counted_together(tmp_path, small_limit):
    pages = [(f"p{i}.xhtml", "<p>x</p>" * 300) for i in range(3)]  # 300 elements each, 900 together
    m.fb2_source(epub(tmp_path / "i.epub", pages[:2]))
    with pytest.raises(m.ConversionError, match="too many elements"):
        m.fb2_source(epub(tmp_path / "j.epub", pages + [("p3.xhtml", "<p>x</p>" * 300)]))


def test_web_page_with_too_many_elements_is_refused(tmp_path, small_limit):
    src = tmp_path / "k.html"
    src.write_text("<html><body>" + "<p>x</p>" * 1200 + "</body></html>", encoding="utf-8")
    with pytest.raises(m.ConversionError, match="too many elements"):
        m.convert_file(src, tmp_path / "k.fb2")


def test_word_file_with_too_many_elements_is_refused(tmp_path, monkeypatch):
    from docx import Document
    monkeypatch.setattr(zip_limits, "MAX_ELEMENTS", 5000)  # 50,000 markup signs; an empty Word file has 25,000
    doc = Document()
    for i in range(1000):  # a Word paragraph takes several markup signs
        doc.add_paragraph(f"Paragraph {i}")
    doc.save(tmp_path / "l.docx")
    m.convert_file(tmp_path / "l.docx", tmp_path / "l.fb2")
    for i in range(1000, 5000):
        doc.add_paragraph(f"Paragraph {i}")
    doc.save(tmp_path / "l2.docx")
    with pytest.raises(m.ConversionError, match="too many elements"):
        m.convert_file(tmp_path / "l2.docx", tmp_path / "l2.fb2")


def test_odt_file_with_too_many_elements_is_refused(tmp_path, small_limit):
    src = odt(tmp_path / "n.odt", "<text:p>x</text:p>" * 6000)
    with pytest.raises(m.ConversionError, match="too many elements"):
        m.convert_file(src, tmp_path / "n.fb2")


def test_kindle_book_with_too_many_elements_is_refused(tmp_path, small_limit):
    src = tmp_path / "o.mobi"
    src.write_bytes(kindle_file(b"<html><body>" + b"<p>x</p>" * 1200 + b"</body></html>"))
    with pytest.raises(m.ConversionError, match="too many elements"):
        m.convert_file(src, tmp_path / "o.fb2")


def test_text_file_is_counted_after_it_is_read(tmp_path, small_limit):
    src = tmp_path / "p.txt"
    src.write_text("\n\n".join(f"Paragraph {i}" for i in range(1200)), encoding="utf-8")
    with pytest.raises(m.ConversionError, match="too many elements"):
        m.convert_file(src, tmp_path / "p.fb2")


# ---------- messages in Russian ----------
@pytest.mark.parametrize("english,russian", [
    ("Cannot read a.zip: b.fb2 inside a.zip unpacks to far more than its size, so it was refused for safety.",
     "Не удаётся прочитать a.zip: b.fb2 внутри a.zip при распаковке во много раз больше своего размера, "
     "поэтому он отклонён из соображений безопасности."),
    ("x.fb2 has too many elements (paragraphs, italics, notes and the like: more than 1,000,000), "
     "so it was refused for safety.",
     "x.fb2 содержит слишком много элементов (абзацев, выделений, сносок и т. п.: больше 1\u202f000\u202f000), "
     "поэтому он отклонён из соображений безопасности."),
    ("x.epub lists too many files inside (200,000; at most 100,000 can be read), so it was not opened, for safety",
     "x.epub содержит слишком много файлов (200\u202f000; прочитать можно не больше 100\u202f000), "
     "поэтому он отклонён из соображений безопасности"),
    ('Page "p.xhtml" unpacks to far more than its size, so it was left out for safety.',
     "Страница «p.xhtml» при распаковке во много раз больше своего размера, поэтому пропущена из соображений безопасности."),
    ('Picture "a.png" unpacks to far more than its size, so it was left out for safety.',
     "Рисунок «a.png» при распаковке во много раз больше своего размера, поэтому пропущен из соображений безопасности."),
])
def test_messages_in_russian(monkeypatch, english, russian):
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(english) == russian
