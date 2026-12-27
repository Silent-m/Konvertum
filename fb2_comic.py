"""Writes a comic book as a PDF file that holds only its pictures, each on a page of its own size, without margins.

A picture that states its resolution, as scans do, gets a page of the size of the scanned one. 72 and 96 dots per inch do
not count: programs write them when they know nothing. The other pages get the usual height of the book's scanned pages,
or else that of a printed comic book. So all pages are equally high on the screen, and a double page, which is one picture,
becomes one page twice as wide."""
import base64

import fb2_cancel
from fb2_to_docx import find, get_href, local, open_image

CM = 72 / 2.54  # points
USUAL_HEIGHT = 26 * CM  # of a printed comic book
USUAL_SHAPE = 0.65  # its width divided by its height
LOWEST, HIGHEST = 10 * CM, 50 * CM  # a scanned page outside these is not believed
STRIP = 2.2  # a picture so many times as high as wide is a strip of a web comic, not a page
MAX_SIDE = 14400  # points: PDF files have no larger pages


def comic_pages(root):
    """[(image element, width, height in points)] for the pictures of the comic book root, in their order. A picture that
    cannot be read has no size: (image element, None, None)."""
    cover = find(root, "description", "title-info", "coverpage")
    shown = [el for el in (cover if cover is not None else ()) if local(el.tag) == "image"][:1]
    shown += [el for body in root if local(body.tag) == "body" for el in body.iter() if local(el.tag) == "image"]
    if len(shown) == 2 and get_href(shown[0]) == get_href(shown[1]):
        shown.pop()  # a comic book of one picture, which is its cover too
    binaries = {el.get("id"): el for el in root if local(el.tag) == "binary"}
    known = {}
    for el in shown:
        fb2_cancel.check()
        name = get_href(el)
        if name not in known:
            known[name] = measured(binaries.get(name))
    sizes = [known[get_href(el)] for el in shown]
    return [(el, *size) for el, size in zip(shown, page_sizes(sizes))]


def measured(binary):
    """(width, height in pixels, dots per inch or None) of a picture; None if it cannot be read."""
    try:
        with open_image(base64.b64decode(binary.text)) as image:
            across, down = image.info.get("dpi") or (0, 0)
            believed = across > 96.5 and abs(across - down) < 0.02 * across
            return *image.size, float(across) if believed else None
    except Exception:  # a damaged picture is reported when it is drawn
        return None


def page_sizes(pictures):
    """The (width, height) in points of the pages for pictures as measured() gives them."""
    pages = [p for p in pictures if p and p[1] <= STRIP * p[0]]
    upright = [p for p in pages if p[0] <= p[1]]
    scanned = sorted(p[1] * 72 / p[2] for p in upright if p[2] and LOWEST <= p[1] * 72 / p[2] <= HIGHEST)
    usual = scanned[len(scanned) // 2] if scanned else USUAL_HEIGHT
    lying = len(upright) * 2 < len(pages)  # most pages are wider than high, as in books of newspaper strips
    sizes = []
    for picture in pictures:
        if not picture:
            sizes.append((None, None))
            continue
        width, height, dpi = picture
        side = height * 72 / dpi if dpi else 0
        if height > STRIP * width:
            points = usual * USUAL_SHAPE / width
        elif LOWEST <= side <= HIGHEST:
            points = 72 / dpi
        elif lying and width > height:
            points = usual / width
        else:
            points = min(usual / height, 2 * usual / width)
        points = min(points, MAX_SIDE / max(width, height))
        sizes.append((max(3, width * points), max(3, height * points)))
    return sizes


def write_comic(root, pages, out, options):
    """Write the PDF file; pages as comic_pages() gives them. Returns the warnings, or None if no picture can be shown."""
    from fb2_pdf import PdfWriter
    return PdfWriter(root, options).write_pages(pages, out)
