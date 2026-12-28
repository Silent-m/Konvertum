"""The two settings for pictures, both off at first: very large pictures are reduced, and comic books become PDF files
whose pages have the size of the pictures."""
import argparse
import base64
import io
import re
import zipfile

import pytest

Image = pytest.importorskip("PIL.Image")
from PIL import ImageCms, ImageDraw  # noqa: E402

import fb2_cancel  # noqa: E402
import fb2_comic  # noqa: E402
import fb2_pictures  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import fb2_watch  # noqa: E402
from test_picture_sizes import book, drawing, opened, photo, same, saved  # noqa: E402


@pytest.fixture(scope="module")
def large():
    return photo(2400, 1600)


def reduced(data, limit=1200):
    return fb2_pictures.reduced(data, limit, m.resolution(data))


def difference(one, two):
    from PIL import ImageChops, ImageStat
    return max(ImageStat.Stat(ImageChops.difference(one, two)).mean)


@pytest.mark.parametrize("size, expected", [
    ((1200, 800), None), ((800, 1200), None), ((2400, 1600), (1200, 800)), ((1000, 2000), (600, 1200)),
    ((600, 9000), None),  # a strip of a web comic keeps its width
    ((1200, 9000), (600, 4500)), ((9000, 1200), (4500, 600))])
def test_size(size, expected):
    assert fb2_pictures.reduced_size(*size, 1200) == expected


def test_photos(large):
    for data in (saved(large, "JPEG", quality=92), saved(large, "PNG"), saved(large, "TIFF"), saved(large, "BMP"),
                 saved(large, "WEBP", quality=90)):
        small = reduced(data)
        image = opened(small)
        assert image.format == "JPEG" and image.size == (1200, 800) and len(small) < 0.6 * len(data)
        assert difference(large.resize((1200, 800), Image.Resampling.LANCZOS), image.convert("RGB")) < 6


def test_small_pictures_stay_as_they_are():
    data = saved(photo(1200, 800), "PNG")
    assert reduced(data) is None


def test_never_larger():
    picture = drawing(1300, 900)
    data = saved(picture.quantize(16), "PNG", optimize=True)
    small = reduced(data)
    assert small is None or len(small) <= 0.9 * len(data)
    coarse = saved(photo(1250, 800), "JPEG", quality=20)
    assert reduced(coarse) is None


def test_drawings_stay_sharp():
    picture = drawing(2400, 1600)
    data = saved(picture, "BMP")
    image = opened(reduced(data))
    assert image.format == "PNG" and image.size == (1200, 800)
    assert same(image, picture.resize((1200, 800), Image.Resampling.LANCZOS, reducing_gap=3))


def test_black_and_white_scan_gets_grey_edges():
    page = drawing(2400, 1600).convert("L").point(lambda v: 255 if v > 128 else 0).convert("1")
    image = opened(reduced(saved(page, "BMP")))
    assert image.format == "PNG" and 2 < len(image.convert("L").getcolors()) <= 16


def test_transparent_parts(large):
    clear = Image.new("L", large.size, 0)
    ImageDraw.Draw(clear).rectangle((600, 0, 2400, 1600), fill=255)
    picture = large.copy()
    picture.putalpha(clear)
    image = opened(reduced(saved(picture, "PNG")))
    assert image.format == "PNG" and image.mode == "RGBA" and image.size == (1200, 800)
    assert image.getpixel((100, 400))[3] == 0 and image.getpixel((900, 400))[3] == 255


def test_one_transparent_colour():
    picture = drawing(2400, 1600)
    image = opened(reduced(saved(picture, "PNG", transparency=(255, 255, 255), compress_level=0)))
    assert image.convert("RGBA").getpixel((2, 790))[3] == 0


def test_profile_colours_and_resolution_are_kept(large):
    profile = ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()
    image = opened(reduced(saved(large, "JPEG", quality=92, icc_profile=profile, dpi=(300, 300))))
    assert image.info["icc_profile"] == profile and image.info["dpi"] == (150, 150)
    inks = large.convert("CMYK")
    image = opened(reduced(saved(inks, "JPEG", quality=92)))
    assert image.mode == "CMYK"
    assert difference(inks.resize(image.size, Image.Resampling.LANCZOS), image) < 6


def test_moving_and_damaged_pictures_stay(large):
    second = large.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
    assert reduced(saved(large.quantize(8), "GIF", save_all=True, append_images=[second.quantize(8)])) is None
    data = saved(large, "JPEG")
    root = m.parse_fb2(book([("cut", data[:len(data) // 2]), ("none", b"no picture")], ["cut", "none"]).encode())
    before = [el.text for el in root if m.local(el.tag) == "binary"]
    m.reduce_pictures(root, 1200)
    assert [el.text for el in root if m.local(el.tag) == "binary"] == before


def test_photos_of_cameras_that_add_other_pictures(large):
    """Many phones and cameras put a preview or a second view after the photo; no book shows more than the photo."""
    data = io.BytesIO()
    large.save(data, "MPO", save_all=True, append_images=[large.rotate(180)])
    found = opened(reduced(data.getvalue()))
    assert found.format == "JPEG" and found.size == (1200, 800) and difference(found, large.resize((1200, 800))) < 8


def pictures_in(path):
    if path.suffix in (".pdf", ".html", ".fb2", ".rtf"):
        return []
    with zipfile.ZipFile(path) as zf:
        return [opened(zf.read(n)) for n in zf.namelist() if re.search(r"\.(jpe?g|png)$", n) and "thumbnail" not in n.lower()]


@pytest.mark.parametrize("kind", ["docx", "odt", "epub", "rtf", "pdf", "html"])
def test_results(tmp_path, large, kind):
    src = tmp_path / "book.fb2"
    src.write_text(book([("a", saved(large, "JPEG", quality=92, dpi=(600, 600))), ("b", saved(photo(300, 200), "PNG"))],
                        ["a", "b"]), encoding="utf-8")
    usual, small = tmp_path / f"usual.{kind}", tmp_path / f"small.{kind}"
    m.convert_file(src, usual, options=m.Options(epub_spacing="standard"))
    report = []
    m.convert_file(src, small, options=m.Options(picture_limit=1200), report=report)
    assert not report and small.stat().st_size < 0.7 * usual.stat().st_size
    sizes = {image.size for image in pictures_in(small)}
    assert not sizes or sizes == {(1200, 800), (300, 200)}
    if kind == "docx":  # the pictures are as large on the page as before
        def shown(path):
            return [(shape.width, shape.height) for shape in m.Document(path).inline_shapes]
        for one, two in zip(shown(usual), shown(small), strict=True):
            assert one == pytest.approx(two, rel=0.01)


def test_pictures_keep_their_size_on_the_pages_of_a_pdf_file(tmp_path, large):
    """Also when they are reduced to fewer pixels than the page is wide."""
    pdfium = pytest.importorskip("pypdfium2")
    src = tmp_path / "book.fb2"
    src.write_text(book([("a", saved(large, "JPEG", quality=92))], ["a"]), encoding="utf-8")

    def shown(limit):
        out = m.convert_file(src, tmp_path / f"{limit}.pdf", options=m.Options(picture_limit=limit))
        pdf = pdfium.PdfDocument(out)
        try:
            return [[round(side) for side in thing.get_bounds()] for page in pdf for thing in page.get_objects() if thing.type == 3]
        finally:
            pdf.close()
    assert shown(0) == shown(300) and shown(0)


def test_fb2_result(tmp_path, large):
    src = tmp_path / "book.md"
    (tmp_path / "a.png").write_bytes(saved(large, "PNG"))
    src.write_text("# One\n\nText.\n\n![](a.png)\n", encoding="utf-8")
    m.convert_file(src, tmp_path / "book.fb2", options=m.Options(picture_limit=1200))
    binary = next(el for el in m.load_book(tmp_path / "book.fb2") if m.local(el.tag) == "binary")
    assert binary.get("content-type") == "image/jpeg" and opened(base64.b64decode(binary.text)).size == (1200, 800)
    assert set(binary.attrib) == {"id", "content-type"}


def test_cancel(large):
    root = m.parse_fb2(book([("a", saved(large, "JPEG"))], ["a"]).encode())
    fb2_cancel.REQUEST.set()
    try:
        with pytest.raises(m.Cancelled):
            m.reduce_pictures(root, 1200)
    finally:
        fb2_cancel.REQUEST.clear()


def test_time_for_reducing_is_allowed(tmp_path):
    src = tmp_path / "a.cbz"
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("a.jpg", bytes(10_000_000))
    assert fb2_watch.patience(src) == 120 and fb2_watch.patience(src, pictures=True) == 420


def test_options():
    assert m.Options().picture_limit == 0 and not m.Options().comic_pages
    assert m.Options(picture_limit=300) and m.Options(picture_limit=10000)
    for pixels in (299, 10001, -1):
        with pytest.raises(ValueError, match="picture_limit"):
            m.Options(picture_limit=pixels)
    assert m.picture_pixels("2000") == 2000
    for text in ("299", "10001", "abc", "", "-500", "²"):
        with pytest.raises(argparse.ArgumentTypeError, match="300 to 10000"):
            m.picture_pixels(text)


# ---------- comic books ----------
CM = 72 / 2.54


def comic(path, pages):
    with zipfile.ZipFile(path, "w") as zf:
        for n, data in enumerate(pages, 1):
            zf.writestr(f"page{n}.{'jpg' if data[:2] == bytes((255, 216)) else 'png'}", data)
    return path


def pdf_pages(path):
    import pypdfium2
    pdf = pypdfium2.PdfDocument(path)
    try:
        return [(round(w / CM, 1), round(h / CM, 1)) for w, h in (pdf[n].get_size() for n in range(len(pdf)))], \
            [pdf[n].render(scale=1).to_pil().convert("RGB") for n in range(len(pdf))]
    finally:
        pdf.close()


def page(width, height, colour, **how):
    return saved(Image.new("RGB", (width, height), colour), "JPEG", **how)


@pytest.mark.parametrize("limit", [0, 1200])
def test_comic_pages(tmp_path, limit):
    colours = ["red", "green", "blue", "yellow"]
    sizes = [(1000, 1500), (2000, 1500), (1000, 1600), (1000, 1500)]  # the second is a double page
    src = comic(tmp_path / "comic.cbz", [page(*s, c, dpi=(72, 72)) for s, c in zip(sizes, colours)])
    report = []
    m.convert_file(src, tmp_path / "comic.pdf", report=report, options=m.Options(comic_pages=True, picture_limit=limit,
                                                                                 title_page=False))
    shown, pictures = pdf_pages(tmp_path / "comic.pdf")
    assert shown == [(17.3, 26), (34.7, 26), (16.2, 26), (17.3, 26)] and not report
    for image, colour in zip(pictures, colours, strict=True):  # each picture fills its page
        want = Image.new("RGB", (1, 1), colour).getpixel((0, 0))
        for place in ((2, 2), (image.width - 3, 2), (2, image.height - 3), (image.width - 3, image.height - 3)):
            assert max(abs(a - b) for a, b in zip(image.getpixel(place), want)) < 8


def test_only_comics_and_only_when_chosen(tmp_path):
    src = comic(tmp_path / "comic.cbz", [page(1000, 1500, "red"), page(1000, 1500, "blue")])
    m.convert_file(src, tmp_path / "usual.pdf")
    assert set(pdf_pages(tmp_path / "usual.pdf")[0]) == {(21, 29.7)}
    text = tmp_path / "book.fb2"
    text.write_text(book([("a", page(1000, 1500, "red"))], ["a"]), encoding="utf-8")
    m.convert_file(text, tmp_path / "book.pdf", options=m.Options(comic_pages=True))
    assert set(pdf_pages(tmp_path / "book.pdf")[0]) == {(21, 29.7)}


def test_damaged_page_is_named(tmp_path):
    whole = page(1000, 1500, "red")
    broken = saved(photo(1000, 1500), "PNG")[:20]
    src = comic(tmp_path / "comic.cbz", [whole, broken, page(1000, 1500, "blue")])
    report = []
    m.convert_file(src, tmp_path / "comic.pdf", report=report, options=m.Options(comic_pages=True))
    assert len(pdf_pages(tmp_path / "comic.pdf")[0]) == 2 and len(report) == 1


def test_one_picture(tmp_path):
    src = comic(tmp_path / "comic.cbz", [page(1000, 1500, "red")])
    m.convert_file(src, tmp_path / "comic.pdf", options=m.Options(comic_pages=True))
    assert len(pdf_pages(tmp_path / "comic.pdf")[0]) == 1


@pytest.mark.parametrize("pictures, expected", [
    ([(2000, 3000, 300.0)], [(16.9, 25.4)]),  # a scan has the size of its paper
    ([(2000, 3000, 300.0), (1000, 1500, None)], [(16.9, 25.4), (16.9, 25.4)]),  # the others follow the scans
    ([(4000, 6000, 100.0)], [(17.3, 26)]),  # a page of 1.5 metres is not believed
    ([(800, 12000, None)], [(16.9, 253.5)]),  # a strip of a web comic
    ([(800, 80000, None)], [(5.1, 508)]),  # no page can be longer
    ([(1500, 500, None), (1500, 500, None)], [(26, 8.7)] * 2),  # newspaper strips
    ([None, (1000, 1500, None)], [(None, None), (17.3, 26)])])
def test_page_sizes(pictures, expected):
    found = fb2_comic.page_sizes(pictures)
    assert [tuple(v and round(v / CM, 1) for v in size) for size in found] == expected


def test_photo_with_an_unusual_block_is_in_the_pdf(tmp_path):
    data = page(600, 400, "red")
    odd = data[:2] + b"\xff\xe0\x00\x05abc" + data[2:]
    src = tmp_path / "book.fb2"
    src.write_text(book([("a", odd)], ["a"]), encoding="utf-8")
    m.convert_file(src, tmp_path / "book.pdf")
    colours = [n for image in pdf_pages(tmp_path / "book.pdf")[1] for n, (r, g, b) in image.getcolors(1 << 24) if r > 240 and g < 20]
    assert sum(colours) > 1000
