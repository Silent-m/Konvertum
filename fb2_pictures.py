"""Packs pictures well: photos as JPEG, drawings without loss as PNG, and PNG pictures as they are into PDF files.
Reduces very large pictures, if this is chosen in the settings."""
import io
import math
import struct
import zlib

import fb2_cancel

PNG_START = b"\x89PNG\r\n\x1a\n"
JPEG_START = b"\xff\xd8"
KEPT_KINDS = {"jpeg": "image/jpeg", "png": "image/png"}
COARSE = 900  # sum of the 64 steps in which a JPEG picture stores its brightness: 740 at quality 90, 1,100 at 85
FEW_COLOURS = 4096  # a picture saved without loss that has no more colours stays without loss


def kind_of(data):
    """The media type of a picture that pack() or to_png_or_jpeg() made."""
    return KEPT_KINDS["jpeg" if data[:2] == JPEG_START else "png"]


def pack(image, data, dpi=None):
    """The Pillow picture image, opened from the file data, as the bytes of a JPEG or PNG file. It becomes a JPEG file only if it is a photo
    without transparent parts and this takes less than half the space; everything else is kept without loss."""
    from PIL import Image
    source, lossy = image.format, is_lossy(image, data)
    image, profile = usual_colours(image)
    fb2_cancel.check()
    extra = {"dpi": dpi} if dpi else {}
    if profile:
        extra["icc_profile"] = profile
    photo = image.mode in ("L", "LA", "RGB", "RGBA") and is_photo(image)
    # GIF and PNG pictures hold every pixel as it was drawn, and so do the other kinds unless they say otherwise.
    if photo and image.mode in ("L", "RGB") and source not in ("GIF", "PNG") and (
            lossy or image.mode == "RGB" and image.getcolors(FEW_COLOURS) is None):
        quality = {"quality": 92, "subsampling": 2} if lossy == "half colours" else {"quality": 95, "subsampling": 0}
        jpeg, quick = io.BytesIO(), io.BytesIO()
        try:
            image.save(jpeg, "JPEG", optimize=True, **quality, **extra)
            fb2_cancel.check()
            image.save(quick, "PNG", compress_level=1)  # about as large as the final one, and several times as fast
            if jpeg.tell() * 2 < quick.tell():
                return jpeg.getvalue()
        except (OSError, ValueError, Image.DecompressionBombError):
            pass  # such as a side of more than 65,500 pixels, which JPEG cannot hold
        del jpeg, quick
        fb2_cancel.check()
    return tight_png(image, photo, **extra)


def changed(data, crop=(0, 0, 0, 0), turn=0, flip=(False, False), size=(None, None)):
    """(the picture file data, (width, height) on the page) after what a document does to a picture: crop: the parts, from
    0 to 1, that are cut off at the left, top, right and bottom (less than 0: empty space is added); turn: degrees,
    clockwise; flip: mirrored from side to side, from top to bottom. size: that of the cut picture before it is turned."""
    from fb2_to_docx import open_image, resolution
    crop = [part if math.isfinite(part) and abs(part) < 0.995 else 0 for part in crop]
    turn = turn % 360 if math.isfinite(turn) else 0
    if not any(abs(part) > 0.002 for part in crop) and not any(flip) and not 0.3 < turn < 359.7:
        return data, size
    from PIL import Image
    fb2_cancel.check()
    with open_image(data) as image:
        image.load()
        kind, dpi = image.format, resolution(data)
        profile = image.info.get("icc_profile")
        if image.mode == "P" or "transparency" in image.info:
            image = image.convert("RGBA")
        width, height = image.size
        box = [round(crop[0] * width), round(crop[1] * height), width - round(crop[2] * width), height - round(crop[3] * height)]
        if box[2] - box[0] < 1 or box[3] - box[1] < 1:
            box = [0, 0, width, height]
        if box != [0, 0, width, height]:
            if min(box[0], box[1], width - box[2], height - box[3]) < 0:
                image = image.convert("RGBA")
            image = image.crop(box)
        for wanted, way in zip(flip, (Image.Transpose.FLIP_LEFT_RIGHT, Image.Transpose.FLIP_TOP_BOTTOM)):
            image = image.transpose(way) if wanted else image
        quarter = round(turn / 90)
        if abs(turn - quarter * 90) <= 0.3:
            if quarter % 4:
                image = image.transpose((Image.Transpose.ROTATE_270, Image.Transpose.ROTATE_180, Image.Transpose.ROTATE_90)[quarter % 4 - 1])
                size = size[::-1] if quarter % 2 else size
                dpi = dpi[::-1] if quarter % 2 else dpi
        else:
            across, down = abs(math.cos(math.radians(turn))), abs(math.sin(math.radians(turn)))
            if all(size):  # the points of the picture may not be square on the page
                shape = size[1] / size[0]
                image = image.resize((image.width, max(1, min(round(image.width * shape), 4 * image.height))))
                size = size[0] * across + size[1] * down, size[0] * down + size[1] * across
            image = image.convert("RGBA").rotate(-turn, Image.Resampling.BICUBIC, expand=True)
        out = io.BytesIO()
        if kind == "JPEG" and image.mode in ("L", "RGB", "CMYK"):
            image.save(out, "JPEG", quality=95, subsampling=0, dpi=dpi, **({"icc_profile": profile} if profile else {}))
        else:
            image.format = kind
            if profile and image.mode in ("RGB", "RGBA"):
                image.info["icc_profile"] = profile
            return pack(image, data, dpi), size
        return out.getvalue(), size


def paler(data, gain=1, black=0):
    """The picture file data as a document shows it behind the text: gain: how much of the contrast is left, from 0 to 1;
    black: how much is added to each colour, from -0.5 to 0.5. None if it cannot be changed or looks the same."""
    from fb2_to_docx import open_image, resolution
    if not (0 <= gain <= 1 and -0.5 <= black <= 0.5) or gain > 0.99 and abs(black) < 0.01:
        return None
    try:
        with open_image(data) as image:
            image.load()
            kind, dpi = image.format, resolution(data)
            clear = image.mode in ("RGBA", "LA", "PA") or "transparency" in image.info
            image = image.convert("RGBA" if clear else "RGB")
            look = [max(0, min(255, round(255 * (0.5 + (value / 255 - 0.5) * gain + black)))) for value in range(256)]
            image = image.point(look * 3 + list(range(256)) * clear)
            out = io.BytesIO()
            if kind == "JPEG":
                image.save(out, "JPEG", quality=92, dpi=dpi)
                return out.getvalue()
            image.format = kind
            return pack(image, data, dpi)
    except Exception:  # damaged; Cancel (not an Exception) goes through
        return None


def bitmap(data):
    """The bytes of a BMP file for a bitmap that a document holds without the first 14 bytes of the file."""
    if len(data) < 16:
        return data
    size, = struct.unpack_from("<I", data)
    bits, = struct.unpack_from("<H", data, 10 if size == 12 else 14)
    used = struct.unpack_from("<I", data, 32)[0] if size >= 40 and len(data) >= 40 else 0
    colours = min(used, 256) or (1 << bits if bits <= 8 else 0)
    masks = 12 if size == 40 and struct.unpack_from("<I", data, 16)[0] == 3 else 0
    return b"BM" + struct.pack("<IHHI", len(data) + 14, 0, 0, min(14 + size + masks + colours * (3 if size == 12 else 4), len(data))) + data


def size_of(data):
    """(width, height) of the PNG or JPEG file data in pixels, as a page shows it: upright."""
    from PIL import Image
    with Image.open(io.BytesIO(data)) as image:
        turned = image.format == "JPEG" and image.getexif().get(0x0112, 1) in (5, 6, 7, 8)
        return image.size[::-1] if turned else image.size


def usual_colours(image):
    """(the picture in a kind of colours that a PNG file can hold, its colour profile or None)."""
    profile = image.info.get("icc_profile")
    if image.mode.startswith("I;16"):  # 65,536 shades of grey; just converting them would leave little but white
        image = image.point(lambda value: value / 256).convert("L")
    elif image.mode not in ("1", "L", "LA", "P", "RGB", "RGBA"):
        if image.mode in ("CMYK", "LAB"):
            profile = None  # describes the inks, not the colours of the converted picture
        image = image.convert("RGB" if image.mode in ("CMYK", "LAB", "YCbCr") else "RGBA")
    if image.mode in ("LA", "RGBA") and image.getchannel("A").getextrema() == (255, 255):
        image = image.convert(image.mode[:-1])  # nothing is transparent
    return image, profile


def tight_png(image, photo, **extra):
    """The picture as a PNG file, without loss. photo: whether it is one (see is_photo)."""
    if image.mode == "RGB" and image.getcolors(256) is not None:  # a list of its colours takes less space
        from PIL import Image, ImageChops
        listed = image.quantize(256, dither=Image.Dither.NONE)
        if ImageChops.difference(listed.convert("RGB"), image).getbbox() is None:
            listed.info = {}
            image = listed
    out = io.BytesIO()
    image.save(out, "PNG", **extra)
    packed = out.getvalue()
    if photo or image.mode not in ("L", "LA", "RGB", "RGBA"):
        return packed
    # Pillow stores how each pixel differs from its neighbours. This suits photos; drawings and text are often
    # smaller with the pixels themselves.
    pixels = packed_pixels(image)
    start, end = packed.index(b"IDAT") - 4, len(packed) - 12
    if len(pixels) + 12 >= end - start:
        return packed
    return packed[:start] + chunk(b"IDAT", pixels) + packed[end:]


def chunk(name, body):
    """A part of a PNG file."""
    return struct.pack(">L", len(body)) + name + body + struct.pack(">L", zlib.crc32(name + body))


def packed_pixels(image):
    """The pixels of the picture packed row by row, each row with the mark that it holds the pixels themselves."""
    pixels = memoryview(image.tobytes())
    row, pack_more, found = len(pixels) // image.height, zlib.compressobj(), []
    for n in range(image.height):
        found += pack_more.compress(b"\0"), pack_more.compress(pixels[n * row:(n + 1) * row])
        if n % 64 == 0:
            fb2_cancel.check()
    return b"".join(found) + pack_more.flush()


def is_lossy(image, data):
    """Whether the file data of the picture was saved with loss: "half colours" (as lossy WebP does), "yes" or ""."""
    if image.format == "WEBP":
        return "half colours" if webp_is_lossy(data) else ""
    if image.format == "TIFF":
        return "yes" if image.info.get("compression") in ("jpeg", "tiff_jpeg", "webp") else ""
    return ""


def webp_is_lossy(data):
    """True if the first picture in the WebP file is stored with loss (a chunk "VP8 ", not "VP8L")."""
    place = 12
    for _ in range(100):  # the chunks before the picture are few
        if place + 8 > len(data):
            break
        name, size = struct.unpack("<4sL", data[place:place + 8])
        if name in (b"VP8 ", b"VP8L"):
            return name == b"VP8 "
        place += 8 + (16 if name == b"ANMF" else size + size % 2)  # a frame of a moving picture has chunks of its own
    return False


def is_photo(image):
    """False for drawings, diagrams and pages of text: mostly even areas with sharp edges between them, around which
    JPEG would leave marks."""
    from PIL import ImageChops
    grey = image.convert("L")
    width, height = grey.size
    if width < 2 or height < 2:
        return False
    steps = [0] * 256  # how often neighbouring pixels differ by 0, 1, 2...
    for first, second in (((0, 0, width - 1, height), (1, 0, width, height)), ((0, 0, width, height - 1), (0, 1, width, height))):
        for n, count in enumerate(ImageChops.difference(grey.crop(first), grey.crop(second)).histogram()):
            steps[n] += count
        fb2_cancel.check()
    total, even, sharp = sum(steps), sum(steps[:2]), sum(steps[64:])
    return even <= 0.6 * total or sharp <= 0.04 * (total - even)


# ---------- reducing very large pictures ----------
MOST_JUDGED = 1600  # pixels: of a larger picture, is_photo looks at a part of this width and height in the middle
SMALLER = 0.9  # a reduced picture that takes more than this part of the space is not used


def reduced_size(width, height, limit):
    """The size in pixels of a picture that is reduced to the limit, or None if it is not larger. The limit is for the
    longer side. A long strip, such as a web comic, may be longer: it would become too narrow to be read."""
    scale = limit / max(1, min(max(width, height), 2 * min(width, height)))
    return None if scale >= 1 else (max(1, round(width * scale)), max(1, round(height * scale)))


def reduced(data, limit, dpi=None):
    """The picture file data with fewer pixels (see reduced_size), or None if it stays as it is: it is small enough, a
    moving or damaged picture, or would hardly take less space. dpi: the resolution that programs take the picture to have;
    the new one is lower, so that the picture keeps its size on the page."""
    from PIL import Image
    from fb2_to_docx import open_image
    with open_image(data) as image:
        size = reduced_size(*image.size, limit)
        if size is None or image.format in ("GIF", "PNG", "WEBP") and getattr(image, "is_animated", False):
            return None
        scale, source = size[0] / image.width, image.format
        if source in ("JPEG", "MPO"):
            image.draft(image.mode, (2 * size[0], 2 * size[1]))  # unpacks no more pixels than are needed
        image.load()
        fb2_cancel.check()
        if image.getexif().get(0x0112, 1) != 1:  # a note "turn me", which would be lost
            return None
        # MPO: a JPEG photo with others after it, which no book shows, such as the preview that many phones and cameras add.
        if source in ("JPEG", "MPO") and image.mode in ("L", "RGB", "CMYK"):
            packed = reduced_jpeg(image, size, dpi and tuple(value * scale for value in dpi))
        else:
            packed = reduced_other(image, size, is_lossy(image, data), dpi and tuple(value * scale for value in dpi))
    return packed if len(packed) <= SMALLER * len(data) else None


def looks_like_photo(image):
    """is_photo() of the middle of the picture."""
    left, top = max(0, image.width - MOST_JUDGED) // 2, max(0, image.height - MOST_JUDGED) // 2
    return is_photo(image.crop((left, top, min(image.width, left + MOST_JUDGED), min(image.height, top + MOST_JUDGED))))


def fewer_pixels(image, size):
    from PIL import Image
    small = image.resize(size, Image.Resampling.LANCZOS, reducing_gap=3)
    fb2_cancel.check()
    return small


def reduced_jpeg(image, size, dpi):
    """The JPEG picture image as a smaller JPEG file, in the same kind of colours."""
    from PIL import JpegImagePlugin
    photo = looks_like_photo(image)
    fb2_cancel.check()
    # Each step of quality costs space, and a picture that was saved coarsely does not get better by a fine one.
    coarse = sum(image.quantization.get(0, ())) > COARSE
    colours = JpegImagePlugin.get_sampling(image)
    extra = {key: value for key, value in (("dpi", dpi), ("icc_profile", image.info.get("icc_profile"))) if value}
    small = fewer_pixels(image, size)
    small.info = {}
    out = io.BytesIO()
    small.save(out, "JPEG", quality=(85 if coarse else 90) + (0 if photo else 5),
               subsampling=colours if photo and colours in (0, 1, 2) else 0, optimize=True, **extra)
    return out.getvalue()


def reduced_other(image, size, lossy, dpi):
    """The picture image, which is not a JPEG one, as a smaller file: a photo as JPEG where this takes less than half the
    space, everything else as PNG."""
    from PIL import Image
    listed, clear = image.mode in ("1", "P"), "transparency" in image.info
    image, profile = usual_colours(image)
    if clear and image.mode in ("1", "L", "P", "RGB"):
        image = image.convert("LA" if image.mode in ("1", "L") else "RGBA")
    elif image.mode in ("1", "P"):
        image = image.convert("L" if image.mode == "1" else "RGB")
    fb2_cancel.check()
    photo = looks_like_photo(image)
    fb2_cancel.check()
    small = fewer_pixels(image, size)
    small.info = {}
    extra = {key: value for key, value in (("dpi", dpi), ("icc_profile", profile)) if value}
    jpeg = None
    if photo and (small.mode == "RGB" and small.getcolors(FEW_COLOURS) is None or small.mode == "L" and lossy):
        out = io.BytesIO()
        small.save(out, "JPEG", quality=92, subsampling=2 if lossy == "half colours" else 0, optimize=True, **extra)
        jpeg = out.getvalue()
        fb2_cancel.check()
    elif listed and small.mode in ("L", "RGB"):  # the edges get colours in between: a few of them are enough
        small = small.quantize(16 if small.mode == "L" else 256, dither=Image.Dither.NONE)
    png = tight_png(small, photo, **extra)
    return jpeg if jpeg and len(jpeg) * 2 < len(png) else png


# ---------- pictures in PDF files ----------
def jpeg_for_pdf(data):
    """A JPEG picture that ReportLab can put into a PDF file. It would write an empty place, without a message, for one
    with an unusual block of kind APP0, as some cameras and photo programs write it, or one packed in a rare way."""
    from reportlab.pdfbase.pdfutils import readJPEGInfo

    def readable(data):
        try:
            return bool(readJPEGInfo(io.BytesIO(data)))
        except Exception:  # whatever it raises, it cannot use the picture
            return False
    if readable(data):
        return data
    lean, place = [data[:2]], 2
    while data[place:place + 1] == b"\xff" and data[place + 1:place + 2] != b"\xda" and place + 4 <= len(data):
        end = place + 2 + int.from_bytes(data[place + 2:place + 4], "big")
        if data[place + 1] != 0xE0:
            lean.append(data[place:end])
        place = end
    lean = b"".join(lean) + data[place:]
    if readable(lean):
        return lean
    from fb2_to_docx import open_image
    with open_image(data) as image:
        extra = {"icc_profile": image.info["icc_profile"]} if image.info.get("icc_profile") else {}
        out = io.BytesIO()
        image.save(out, "JPEG", quality=95, subsampling=0, **extra)
    return out.getvalue()


class Layer:
    """The packed pixels of a PNG file, which a PDF file can hold as they are."""

    def __init__(self, width, height, depth, bands, palette, pixels):
        self.width, self.height, self.depth, self.bands, self.palette, self.pixels = width, height, depth, bands, palette, pixels


def png_layers(data):
    """(picture, transparency or None) of a PNG file as Layers, without loss."""
    plain = plain_layer(data)
    if plain is not None and (plain.palette or plain.depth < 8):
        return plain, None
    from fb2_to_docx import open_image
    with open_image(data) as image:
        image.load()
        if image.mode.startswith("I"):
            image = image.point(lambda value: value / 256).convert("L")
        clear = None
        if "A" in image.mode or "transparency" in image.info:
            image = image.convert("LA" if image.mode == "LA" else "RGBA")
            clear = image.getchannel("A")
            if clear.getextrema() == (255, 255):
                clear = None
            image = image.convert(image.mode[:-1])
        elif image.mode not in ("1", "L", "P", "RGB"):
            image = image.convert("RGB")
        fb2_cancel.check()
        photo = image.mode in ("L", "RGB") and is_photo(image)
        if plain is not None and photo:
            return plain, None
        layers = [None, None]
        for n, part in enumerate((image, clear)):
            if part is not None:
                part.info = {}
                layers[n] = plain_layer(tight_png(part, photo and not n), again=False)
                if layers[n] is None:
                    raise ValueError("a PNG picture that cannot be stored")
                fb2_cancel.check()
    if plain is not None and len(plain.pixels) <= len(layers[0].pixels):
        return plain, None
    return tuple(layers)


def plain_layer(data, again=True):
    """The Layer of a PNG file whose pixels a PDF file can hold as they are, or None: the file has transparent or
    interlaced pixels or 16 bits per colour, or (if again) it is packed so badly that packing it again is better."""
    if data[:8] != PNG_START:
        return None
    place, head, palette, pixels = 8, None, None, []
    while place + 12 <= len(data):
        size, name = struct.unpack(">L4s", data[place:place + 8])
        body = data[place + 8:place + 8 + size]
        place += size + 12
        if name == b"IHDR" and size == 13:
            head = struct.unpack(">LLBBBBB", body)
        elif name == b"PLTE":
            palette = body
        elif name == b"tRNS":
            return None
        elif name == b"IDAT":
            pixels.append(body)
        elif name == b"IEND":
            break
    if head is None or not pixels:
        return None
    width, height, depth, colours, _, _, interlaced = head
    if colours not in (0, 2, 3) or depth > 8 or interlaced or not width or not height:
        return None
    if colours == 3 and (not palette or len(palette) % 3 or len(palette) > 768):
        return None
    bands = 3 if colours == 2 else 1
    pixels = b"".join(pixels)
    whole = ((width * depth * bands + 7) // 8 + 1) * height
    if again and len(pixels) > 0.9 * whole and whole > 1000 or unpacked_size(pixels, whole) != whole:
        return None
    return Layer(width, height, depth, bands, palette if colours == 3 else None, pixels)


def unpacked_size(packed, most):
    """How many bytes packed unpacks to, counted up to a little more than most; -1 if it is damaged. Only a small
    part is held in memory at a time."""
    size, unpack, rest = 0, zlib.decompressobj(), packed
    try:
        while size <= most and not unpack.eof:
            part = unpack.decompress(rest, 1 << 20)
            if not part and not unpack.unconsumed_tail:
                return -1  # cut off
            size += len(part)
            rest = unpack.unconsumed_tail
            fb2_cancel.check()
    except zlib.error:
        return -1
    return size
