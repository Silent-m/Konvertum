"""Pictures that a book shows many times, very wide pictures in a line, and comic books with several descriptions."""
import base64
import io
import re
import sys
import zipfile
from pathlib import Path

import docx
import pypdfium2
import pytest
from PIL import Image
from reportlab.lib.utils import ImageReader

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_i18n  # noqa: E402
import fb2_pdf  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import html_to_fb2  # noqa: E402
import zip_limits  # noqa: E402


def png(width=40, height=30, mode="RGB", color="red"):
    out = io.BytesIO()
    Image.new(mode, (width, height), color).save(out, "PNG")
    return out.getvalue()


def book(path, body, **pictures):
    binaries = "".join(f'<binary id="{name}" content-type="image/png">{base64.b64encode(data).decode()}</binary>'
                       for name, data in pictures.items())
    path.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
                    'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>T</book-title>'
                    f'</title-info></description><body><section>{body}</section></body>{binaries}</FictionBook>',
                    encoding="utf-8")
    return path


@pytest.mark.parametrize("fmt", ["docx", "odt", "rtf"])
def test_a_picture_shown_many_times_is_unpacked_once(tmp_path, monkeypatch, fmt):
    checks, whole = [], m.loads_fully
    monkeypatch.setattr(m, "loads_fully", lambda data: checks.append(1) or whole(data))
    src = book(tmp_path / "b.fb2", '<image l:href="#p"/>' * 20 + '<p>x <image l:href="#p"/></p>', p=png())
    m.convert_file(src, tmp_path / f"b.{fmt}")
    assert len(checks) == 1


def test_a_picture_shown_many_times_in_a_pdf(tmp_path, monkeypatch):
    body = ('<image l:href="#a"/><p>x <image l:href="#b"/> y</p>' * 12)
    src = book(tmp_path / "b.fb2", body, a=png(), b=png(50, 50, "RGBA", (0, 0, 255, 90)))
    unpacked, read = [], ImageReader.getRGBData
    monkeypatch.setattr(ImageReader, "getRGBData", lambda self: unpacked.append(1) or read(self))
    m.convert_file(src, tmp_path / "quick.pdf")
    quick = len(unpacked)
    monkeypatch.setattr(fb2_pdf.BookCanvas, "draw_picture", fb2_pdf.Canvas.drawImage)
    m.convert_file(src, tmp_path / "plain.pdf")
    assert quick < 12 < len(unpacked) - quick

    def pages(name):
        with pypdfium2.PdfDocument(tmp_path / name) as pdf:
            return [page.render().to_pil().tobytes() for page in pdf]
    assert pages("quick.pdf") == pages("plain.pdf")


@pytest.mark.parametrize("fmt", ["rtf", "html"])
def test_a_result_that_would_fill_the_disk_is_refused(tmp_path, monkeypatch, fmt):
    data = png()
    monkeypatch.setattr(zip_limits, "MAX_REPEATED_PICTURES", 5 * len(data))
    src = book(tmp_path / "few.fb2", '<image l:href="#p"/>' * 6, p=data)
    m.convert_file(src, tmp_path / f"few.{fmt}")
    src = book(tmp_path / "many.fb2", '<image l:href="#p"/>' * 7, p=data)
    with pytest.raises(m.ConversionError, match=f"the {fmt.upper()} file would become far too large") as caught:
        m.convert_file(src, tmp_path / f"many.{fmt}")
    assert not (tmp_path / f"many.{fmt}").exists()
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert "Выберите другой формат" in fb2_i18n.message(str(caught.value))
    m.convert_file(src, tmp_path / "many.docx")  # a DOCX file holds the picture once


def test_a_very_wide_picture_in_a_line_stays_on_the_page(tmp_path):
    src = book(tmp_path / "b.fb2", '<p>x <image l:href="#w"/> y <image l:href="#s"/></p>', w=png(6000, 30), s=png())
    m.convert_file(src, tmp_path / "b.docx")
    doc = docx.Document(str(tmp_path / "b.docx"))
    section = doc.sections[0]
    room = section.page_width - section.left_margin - section.right_margin
    wide, small = doc.inline_shapes
    assert wide.width == pytest.approx(room, rel=0.001) and wide.height == pytest.approx(room * 30 / 6000, rel=0.01)
    assert small.height == docx.shared.Inches(0.25)
    m.convert_file(src, tmp_path / "b.rtf")
    goals = re.findall(r"picwgoal(\d+)\\pichgoal(\d+)", (tmp_path / "b.rtf").read_text("latin-1"))
    assert int(goals[0][0]) == pytest.approx(room / 635, rel=0.001) and int(goals[0][1]) > 0
    m.convert_file(src, tmp_path / "b.pdf")
    with pypdfium2.PdfDocument(tmp_path / "b.pdf") as pdf:
        for page in pdf:
            for part in page.get_objects(filter=[pypdfium2.raw.FPDF_PAGEOBJ_IMAGE]):
                left, _, right, _ = part.get_bounds()
                assert left >= 0 and right <= page.get_width()


def test_only_one_description_of_a_comic_book_is_read(tmp_path, monkeypatch):
    src = tmp_path / "c.cbz"
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("1.png", png())
        for n in range(5):
            zf.writestr(f"part{n}/ComicInfo.xml", f"<ComicInfo><Title>Part {n}</Title></ComicInfo>")
        zf.writestr("ComicInfo.xml", "<ComicInfo><Title>Whole</Title></ComicInfo>")
    reads, details = [], html_to_fb2.comic_details
    monkeypatch.setattr(html_to_fb2, "comic_details", lambda xml: reads.append(1) or details(xml))
    root, _ = m.fb2_source(src)
    assert root.findtext(".//{*}book-title") == "Whole" and len(reads) == 1
