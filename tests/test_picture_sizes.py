"""Pictures take little space in the results: photos become JPEG, drawings stay without loss, nothing is held twice."""
import base64
import io
import struct
import threading
import zipfile

import pytest

Image = pytest.importorskip("PIL.Image")
from PIL import ImageChops, ImageDraw, ImageFilter  # noqa: E402

import fb2_cancel  # noqa: E402
import fb2_pictures  # noqa: E402
import fb2_to_docx as m  # noqa: E402


def photo(width=600, height=400):
    """A made-up picture with soft shapes and some grain, as in a photo."""
    parts = []
    for n in range(3):
        shapes = Image.effect_noise((width // 40, height // 40), 120 + 20 * n).resize((width, height), Image.Resampling.BICUBIC)
        parts.append(ImageChops.add(shapes, Image.effect_noise((width, height), 12), 1, -128))
    return Image.merge("RGB", parts).filter(ImageFilter.GaussianBlur(0.6))


def drawing(width=600, height=400):
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    for n in range(12):
        draw.rectangle((n * 45 + 10, 350 - n * 25, n * 45 + 40, 380), fill=(20 * n, 60, 200 - 15 * n))
        draw.line((0, n * 30, width, height - n * 30), fill="black", width=2)
    return image


def saved(image, kind, **how):
    out = io.BytesIO()
    image.save(out, kind, **how)
    return out.getvalue()


def book(pictures, shown):
    body = "".join(f'<p>Text.</p><image l:href="#{name}"/>' for name in shown)
    binaries = "".join(f'<binary id="{name}" content-type="image/png">{base64.b64encode(data).decode()}</binary>'
                       for name, data in pictures)
    return ('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">'
            '<description><title-info><book-title>Book</book-title><lang>en</lang></title-info></description>'
            f'<body><section><title><p>One</p></title>{body}</section></body>{binaries}</FictionBook>')


def opened(data):
    image = Image.open(io.BytesIO(data))
    image.load()
    return image


def same(one, two, mode="RGB"):
    return ImageChops.difference(one.convert(mode), two.convert(mode)).getbbox() is None


# ---------- photos and drawings ----------
@pytest.mark.parametrize("kind, how", [("WEBP", {"quality": 80}), ("WEBP", {"lossless": True}), ("BMP", {}),
                                       ("TIFF", {"compression": "tiff_lzw"})])
def test_a_photo_becomes_a_small_jpeg_that_looks_the_same(kind, how):
    data = saved(photo(), kind, **how)
    packed, note = m.to_png_or_jpeg(data)
    shown = opened(packed)
    assert shown.format == "JPEG" and note is None and shown.size == (600, 400)
    before = opened(data).convert("RGB")
    assert len(packed) * 2 < len(saved(before, "PNG"))
    steps = ImageChops.difference(shown.convert("RGB"), before).convert("L").histogram()
    assert sum(n * count for n, count in enumerate(steps)) / sum(steps) < 4


@pytest.mark.parametrize("kind, how", [("WEBP", {"quality": 80}), ("WEBP", {"lossless": True}), ("BMP", {}),
                                       ("TIFF", {}), ("GIF", {})])
def test_a_drawing_keeps_every_pixel(kind, how):
    data = saved(drawing(), kind, **how)
    packed, _ = m.to_png_or_jpeg(data)
    assert opened(packed).format == "PNG" and same(opened(packed), opened(data))
    assert len(packed) <= len(saved(opened(data).convert("RGB"), "PNG"))


def test_transparent_parts_stay_and_unused_transparency_goes():
    image = photo().convert("RGBA")
    solid = opened(m.to_png_or_jpeg(saved(image, "WEBP", quality=80))[0])
    assert solid.format == "JPEG"
    image.putalpha(Image.linear_gradient("L").resize(image.size))
    data = saved(image, "WEBP", quality=80)
    packed = opened(m.to_png_or_jpeg(data)[0])
    assert packed.format == "PNG" and same(packed, opened(data), "RGBA")


def test_the_colour_profile_is_kept():
    from PIL import ImageCms
    profile = ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()
    for image, kind in ((photo(), "JPEG"), (drawing(), "PNG")):
        packed = opened(m.to_png_or_jpeg(saved(image, "WEBP", quality=80, icc_profile=profile))[0])
        assert packed.format == kind and packed.info["icc_profile"] == profile


def test_a_damaged_webp_header_is_no_photo_by_mistake():
    for data in (b"", b"RIFF", b"RIFF\0\0\0\0WEBPVP8X\xff\xff\xff\xff", b"RIFF\0\0\0\0WEBP" + b"ABCD\0\0\0\0" * 500):
        assert fb2_pictures.webp_is_lossy(data) is False


def test_grey_with_65536_shades_does_not_turn_white():
    image = Image.linear_gradient("L").convert("I").point(lambda value: value * 257).convert("I;16")
    low, high = opened(m.to_png_or_jpeg(saved(image, "TIFF"))[0]).convert("L").getextrema()
    assert low < 5 and high > 250


# ---------- the same size on the page ----------
@pytest.mark.parametrize("kind", ["BMP", "TIFF"])
@pytest.mark.parametrize("dpi", [None, (150, 150)])
def test_bmp_and_tiff_pictures_keep_their_size_in_word_files(tmp_path, kind, dpi):
    from docx import Document
    from docx.image.image import Image as WordImage
    data = saved(photo(300, 200), kind, **({"dpi": dpi} if dpi else {}))
    before = WordImage.from_blob(data)
    src = tmp_path / "book.fb2"
    src.write_text(book([("p", data)], ["p"]), encoding="utf-8")
    out = m.convert_file(src, tmp_path / "book.docx")
    shape, = Document(out).inline_shapes
    assert (shape.width, shape.height) == (before.width, before.height)
    name, = [n for n in zipfile.ZipFile(out).namelist() if n.startswith("word/media/")]
    assert name.endswith((".jpg", ".jpeg"))


# ---------- every format ----------
def test_a_webp_photo_is_small_in_every_format(tmp_path):
    data = saved(photo(), "WEBP", quality=80)
    big = len(saved(opened(data), "PNG"))
    src = tmp_path / "book.fb2"
    src.write_text(book([("p", data)], ["p"]), encoding="utf-8")
    empty = tmp_path / "empty.fb2"
    empty.write_text(book([], []), encoding="utf-8")
    for end, factor in (("docx", 1), ("odt", 1), ("epub", 1), ("kepub.epub", 1), ("azw3", 1), ("pdf", 1), ("rtf", 2),
                        ("html", 4 / 3)):
        report = []
        whole = m.convert_file(src, tmp_path / f"book.{end}", report=report).stat().st_size
        rest = m.convert_file(empty, tmp_path / f"empty.{end}").stat().st_size
        assert not report and len(data) / 2 < whole - rest < big * factor * 0.6, end
        if end in ("docx", "epub", "azw3", "rtf"):
            back = m.convert_file(tmp_path / f"book.{end}", tmp_path / f"back-{end}.fb2")
            assert 'content-type="image/jpeg"' in back.read_text(encoding="utf-8"), end


def test_a_picture_with_several_names_is_kept_once(tmp_path):
    data, other = saved(photo(300, 200), "JPEG", quality=95), saved(drawing(30, 20), "PNG")
    src = tmp_path / "book.fb2"
    src.write_text(book([("a", data), ("b", other), ("c", data), ("d", data)], "abcd"), encoding="utf-8")
    out = m.convert_file(src, tmp_path / "book.epub")
    with zipfile.ZipFile(out) as z:
        assert len([n for n in z.namelist() if "/images/" in n]) == 2
        assert sum(z.read(n).count(b"<img") for n in z.namelist() if n.endswith(".xhtml")) == 4
    assert m.convert_file(src, tmp_path / "book.pdf").read_bytes().count(b"/Subtype /Image") == 2
    back = m.convert_file(out, tmp_path / "back.fb2").read_text(encoding="utf-8")
    assert back.count("<binary") == 2 and back.count("<image") == 4


def test_two_pictures_of_one_name_are_left_as_they_were():
    from lxml import etree
    one, two = saved(drawing(30, 20), "PNG"), saved(drawing(20, 30), "PNG")
    root = etree.fromstring(book([("a", one), ("b", one), ("a", two)], "ab"))
    m.tidy_pictures(root)
    assert [el.get("id") for el in root if m.local(el.tag) == "binary"] == ["a", "b", "a"]
    assert [m.get_href(el) for el in root.iter() if m.local(el.tag) == "image"] == ["a", "b"]


# ---------- PNG pictures in PDF files ----------
def shown_in_pdf(tmp_path, data):
    pdfium = pytest.importorskip("pypdfium2")
    src = tmp_path / "book.fb2"
    src.write_text(book([("p", data)], ["p"]), encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / "book.pdf", report=report)
    assert not report
    doc = pdfium.PdfDocument(out)
    try:
        found = [item.get_bitmap().to_pil().copy() for page in doc for item in page.get_objects() if item.type == 3]
    finally:
        doc.close()
    assert len(found) == 1
    return found[0], out.stat().st_size


def rest_of_pdf(tmp_path):
    """The size of the same PDF file with a picture of one pixel: mostly the fonts, which differ from computer to computer."""
    return shown_in_pdf(tmp_path, saved(Image.new("RGB", (1, 1), "red"), "PNG"))[1]


@pytest.mark.parametrize("make", [
    lambda: photo(), lambda: photo().convert("L"), lambda: photo().quantize(256), lambda: photo().quantize(16),
    lambda: drawing(), lambda: drawing().convert("1"), lambda: Image.new("RGB", (1, 1), "red")])
def test_png_pictures_keep_every_pixel_in_pdf_files(tmp_path, make):
    image = make()
    data = saved(image, "PNG")
    found, size = shown_in_pdf(tmp_path, data)
    assert found.size == image.size and same(found, image)
    assert size < len(data) + rest_of_pdf(tmp_path) + 5_000


def test_badly_packed_png_pictures_are_packed_again_for_pdf_files(tmp_path):
    image = photo()
    found, size = shown_in_pdf(tmp_path, saved(image, "PNG", compress_level=0))
    assert same(found, image) and size < len(saved(image, "PNG")) + rest_of_pdf(tmp_path) + 5_000


def test_transparent_png_pictures_in_pdf_files():
    image = photo().convert("RGBA")
    assert fb2_pictures.png_layers(saved(image, "PNG"))[1] is None  # nothing is transparent
    image.putalpha(Image.linear_gradient("L").resize(image.size))
    colours, clear = fb2_pictures.png_layers(saved(image, "PNG"))
    assert (colours.bands, clear.bands) == (3, 1) and (clear.width, clear.height) == image.size
    listed = drawing().quantize(16)
    assert fb2_pictures.png_layers(saved(listed, "PNG", transparency=0))[1] is not None


def test_a_png_picture_with_too_many_or_too_few_pixels_is_not_taken_as_it_is():
    data = saved(photo(60, 40), "PNG")
    assert fb2_pictures.plain_layer(data) is not None
    for height in (39, 41):
        changed = data[:20] + struct.pack(">L", height) + data[24:]
        assert fb2_pictures.plain_layer(changed) is None
    assert fb2_pictures.plain_layer(data[:60]) is None and fb2_pictures.plain_layer(b"") is None


# ---------- Cancel ----------
@pytest.mark.parametrize("work", [lambda: m.to_png_or_jpeg(saved(photo(), "WEBP", quality=80)),
                                  lambda: fb2_pictures.png_layers(saved(photo(), "PNG"))])
def test_cancel_stops_the_packing_of_a_picture(work):
    fb2_cancel.OWN.stop = threading.Event()
    fb2_cancel.OWN.stop.set()
    try:
        with pytest.raises(fb2_cancel.Cancelled):
            work()
    finally:
        fb2_cancel.OWN.stop = None
