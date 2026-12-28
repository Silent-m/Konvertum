"""Reads the drawings of Windows and Office, EMF and WMF files, and draws them on a Page (see drawing).

Such a file is a list of the calls with which a program drew the picture: choose a pen, draw a line, write a word.
Player keeps what these calls choose and draws what they draw. Wmf reads the calls of the old kind (16 bits), Emf those
of the newer one. Files that hold only the newest kind of calls (EMF+ without the older ones beside them) are not drawn.
"""
import math
import struct

import drawing
import symbol_fonts
from drawing import SAME, DrawingError, Font, Page, Path, Pen, at, scale_of, shaped, times

BLACK, WHITE = (0.0, 0.0, 0.0), (1.0, 1.0, 1.0)
MAX_OBJECTS = 65_536
MAX_PICTURE = 40_000_000  # pixels of a picture inside the drawing
ONLY_NEWEST = "is an EMF+ drawing of a kind that cannot be converted, so it was left out."
CHARSETS = {0: "cp1252", 77: "mac_roman", 128: "cp932", 129: "cp949", 130: "johab", 134: "gbk", 136: "cp950", 161: "cp1253",
            162: "cp1254", 163: "cp1258", 177: "cp1255", 178: "cp1256", 186: "cp1257", 204: "cp1251", 222: "cp874", 238: "cp1250"}
# Signs of the font of the formula editors that no other font has at these places.
MT_EXTRA = {"K": "…", "L": "⋯", "M": "⋮", "N": "⋰", "O": "⋱", "h": "ℏ", "l": "ℓ", "o": "∘", "I": "∩", "U": "∪", "Q": "∔", "m": "∓"}
SYMBOL_ALIKE = ("symbol", "euclid symbol", "symbol mt", "symbolmt", "symbolps", "standard symbols l")
# How a picture or a filled area is mixed with what is there: for each of the usual codes the way of drawing it.
RASTER = {0x00CC0020: None, 0x008800C6: "multiply", 0x00EE0086: "screen", 0x00660046: "difference", 0x00F00021: "brush",
          0x005A0049: "brush difference", 0x00A000C9: "brush multiply", 0x00000042: "black", 0x00FF0062: "white",
          0x00550009: "turned round", 0x00330008: "negative", 0x00440328: "negative multiply", 0x00BB0226: "negative screen",
          0x00C000CA: None, 0x00E20746: None, 0x00B8074A: None, 0x00AA0029: "nothing"}
PEN_BLENDS = {1: "black", 2: None, 6: "turned round", 7: "difference", 9: "multiply", 11: "nothing", 15: "screen", 16: "white"}
DASHES = {1: (3, 1), 2: (1, 1), 3: (3, 1, 1, 1), 4: (3, 1, 1, 1, 1, 1), 7: (1, 1)}
HATCHES = {0: ((0, 4, 8, 4),), 1: ((4, 0, 4, 8),), 2: ((0, 0, 8, 8),), 3: ((0, 8, 8, 0),),
           4: ((0, 4, 8, 4), (4, 0, 4, 8)), 5: ((0, 0, 8, 8), (0, 8, 8, 0))}


def colour(value):
    """A COLORREF, 0x00bbggrr, as three numbers from 0 to 1."""
    return (value & 255) / 255, (value >> 8 & 255) / 255, (value >> 16 & 255) / 255


class Brush:
    """How areas are filled. paint: a colour, None for nothing; hatch: the kind of its lines; picture: a tile."""

    def __init__(self, paint=None, hatch=None, picture=None):
        self.paint, self.hatch, self.picture = paint, hatch, picture


class Stroke:
    """How lines are drawn. width 0 is the thinnest line; fixed: the width is counted in pixels of the screen."""

    def __init__(self, paint=None, width=0, style=0, fixed=False, dashes=()):
        self.paint, self.width, self.style, self.fixed, self.dashes = paint, abs(width), style, fixed, dashes


class Letters:
    """A font as a drawing asks for it."""

    def __init__(self, height=0, turned=0, weight=0, italic=0, under=0, struck=0, charset=0, name="", width=0):
        self.height, self.turned, self.under, self.struck, self.charset = height, turned, under, struck, charset
        self.name = name.strip().lstrip("@")
        self.width = width
        self.signs = "symbol" if self.name.lower() in SYMBOL_ALIKE else self.name.lower()
        roman = any(part in self.name.lower() for part in ("times", "roman", "serif", "cambria", "garamond", "book", "math", "euclid",
                                                           "mt extra")) and "sans" not in self.name.lower()
        self.font = Font([self.name, "serif" if roman or self.signs == "symbol" else "sans-serif"], weight >= 600, bool(italic))

    def text(self, raw):
        """The text for the bytes raw, in the encoding of the font."""
        if symbol_fonts.is_one(self.signs) or self.charset == 2:
            return self.signed(raw.decode("latin-1"))
        try:
            return self.signed(raw.decode(CHARSETS.get(self.charset, "cp1252"), "replace"))
        except LookupError:
            return raw.decode("cp1252", "replace")

    def signed(self, text):
        """The text with the signs that this font has in the places of letters."""
        if symbol_fonts.is_one(self.signs):
            return symbol_fonts.text(self.signs, text)
        if self.signs in ("mt extra", "euclid extra"):
            return "".join(MT_EXTRA.get(chr(ord(c) & 0xFF), c) for c in text)
        return "".join(chr(ord(c) - 0xF000) if "\uf020" <= c <= "\uf0ff" else c for c in text)

    def signs_for(self, numbers):
        """The text for the numbers that the letters have inside the font."""
        found = self.font.main
        exact = drawing.Face.get(self.name, found.bold, found.italic) if self.name else None
        if exact is not None:
            back = {glyph: code for code, glyph in sorted(exact.glyphs.items(), reverse=True)}
            return "".join(chr(back.get(n, 32)) for n in numbers)
        return "".join(chr(n + 29) if 3 <= n <= 97 else " " for n in numbers)  # as in the usual fonts of Windows


STOCK = {0: Brush(WHITE), 1: Brush((0.75,) * 3), 2: Brush((0.5,) * 3), 3: Brush((0.25,) * 3), 4: Brush(BLACK), 5: Brush(),
         6: Stroke(WHITE), 7: Stroke(BLACK), 8: Stroke(None), 10: Letters(12, name="Courier New"), 11: Letters(12, name="Courier New"),
         12: Letters(12, name="Arial"), 13: Letters(12, name="Arial"), 14: Letters(12, name="Arial"),
         16: Letters(12, name="Courier New"), 17: Letters(12, name="Arial")}


class State:
    """What the calls have chosen."""

    def __init__(self):
        self.pen, self.brush, self.font = Stroke(BLACK), Brush(WHITE), Letters(12, name="Arial")
        self.text_colour, self.back_colour, self.opaque = BLACK, WHITE, True
        self.align, self.even_odd, self.mix, self.limit = 0, True, 13, 10
        self.extra, self.justify = 0, (0, 0)
        self.here = (0, 0)
        self.window, self.window_size = (0, 0), (1, 1)
        self.port, self.port_size = (0, 0), (1, 1)
        self.mode, self.world, self.clockwise = 1, SAME, False
        self.cuts = ()  # [(Path on the page, even_odd)]: only what is inside all of them is seen

    def copy(self):
        new = State.__new__(State)
        new.__dict__.update(self.__dict__)
        return new


class Player:
    def __init__(self, width, height):
        self.page = Page(width, height)
        self.page.on_paper = self.page.stretches = True
        self.now = State()
        self.saved = []
        self.objects = {}
        self.path = None  # the outline that is being put together, on the page
        self.open_path = False
        self.shown = ()  # the cuts that the page has at present
        self.words = []
        self.pixel = 1.0  # points of a pixel of the screen for which the drawing was made
        whole = Path()
        whole.rect(0, 0, width, height)
        self.page.clip(whole)

    # ---------- places ----------
    def matrix(self):
        """From the places of the calls to those on the page."""
        raise NotImplementedError

    def outline(self, points, closed=False):
        """The Path through the points, on the page."""
        matrix, path = self.matrix(), Path()
        for x, y in points:
            path.line(*at(matrix, x, y))
        if closed:
            path.close()
        return path

    def curves(self, points, path=None):
        """The Path of the curves through the points: the first one, and then three for each curve."""
        matrix = self.matrix()
        points = [at(matrix, x, y) for x, y in points]
        path = path or Path()
        path.move(*points[0])
        for n in range(1, len(points) - 2, 3):
            path.curve(*points[n], *points[n + 1], *points[n + 2])
        return path

    # ---------- drawing ----------
    def inside_cuts(self):
        """Have the page show only what is inside the present cuts."""
        if self.shown is self.now.cuts:
            return
        if self.shown:
            self.page.restore()
        self.shown = self.now.cuts
        if self.shown:
            self.page.save()
            for path, even_odd in self.shown:
                self.page.clip(path, even_odd)

    def draw(self, path, fill=False, line=True):
        """Draw the outline with the present pen and brush, or add it to the outline that is being put together."""
        if self.open_path:
            self.path.steps += path.steps
            return
        if not path.steps:
            return
        self.inside_cuts()
        now = self.now
        blend = PEN_BLENDS.get(now.mix)
        if blend == "nothing":
            return
        if blend in ("black", "white", "turned round"):
            paint = BLACK if blend == "black" else WHITE
            with self.page.group(1, blend="difference" if blend == "turned round" else None) as page:
                page.draw(path, paint if fill and now.brush.paint else None, self.pen(paint) if line else None, now.even_odd)
            return
        if blend and (fill and self.has_brush() or line and now.pen.paint):
            with self.page.group(1, blend=blend) as page:
                self.fill(page, path) if fill else None
                page.draw(path, pen=self.pen() if line else None)
            return
        if fill:
            self.fill(self.page, path)
        if line:
            self.page.draw(path, pen=self.pen())

    def has_brush(self):
        brush = self.now.brush
        return brush.paint is not None or brush.picture is not None

    def pen(self, paint=None):
        pen = self.now.pen
        if pen.paint is None:
            return None
        width = pen.width * (self.pixel if pen.fixed else scale_of(self.matrix()))
        width = max(width, 0.6 * min(1, max(self.page.width, self.page.height) / 200))
        kind = pen.style & 0xF
        dashes = pen.dashes and [max(d, 0.5) * (self.pixel if pen.fixed else scale_of(self.matrix())) for d in pen.dashes] or \
            [d * max(width, 1) * (1 if width > 2 else 3) for d in DASHES.get(kind, ())]
        old = not pen.style & 0x10000  # a simple pen has round ends
        cap = {0x100: 2, 0x200: 0}.get(pen.style & 0xF00, 1)
        join = {0x1000: 2, 0x2000: 0}.get(pen.style & 0xF000, 1)
        return Pen(paint or pen.paint, width, 0 if dashes and old else cap, join, self.now.limit, dashes)

    def fill(self, page, path, brush=None):
        brush = brush or self.now.brush
        even_odd = self.now.even_odd
        if brush.picture is not None:
            page.save()
            page.clip(path, even_odd)
            page.paint(tile(brush.picture, self.pixel), 1, path.box())
            page.restore()
        elif brush.hatch is not None and brush.paint is not None:
            if self.now.opaque:
                page.draw(path, self.now.back_colour, even_odd=even_odd)
            page.save()
            page.clip(path, even_odd)
            page.paint(hatched(brush, self.pixel), 1, path.box())
            page.restore()
        elif brush.paint is not None:
            page.draw(path, brush.paint, even_odd=even_odd)

    def polygons(self, lists, closed=True, fill=True):
        path = Path()
        for points in lists:
            path.steps += self.outline(points, closed).steps
        self.draw(path, fill)

    def box_path(self, left, top, right, bottom, rx=0, ry=0):
        path = Path()
        path.rect(min(left, right), min(top, bottom), abs(right - left), abs(bottom - top), abs(rx), abs(ry))
        return path.moved(self.matrix())

    def ellipse(self, left, top, right, bottom):
        path = Path()
        path.ellipse((left + right) / 2, (top + bottom) / 2, abs(right - left) / 2, abs(bottom - top) / 2)
        self.draw(path.moved(self.matrix()), True)

    def arc(self, kind, box, start, end):
        """A part of an ellipse, from the direction of the point start to that of end: "arc", "chord", "pie" or "arc to"."""
        left, top, right, bottom = box
        cx, cy, rx, ry = (left + right) / 2, (top + bottom) / 2, abs(right - left) / 2, abs(bottom - top) / 2
        if not rx or not ry:
            return
        first, last = (math.atan2((y - cy) / ry, (x - cx) / rx) for x, y in (start, end))
        # Which way round is decided on the page: the places of the calls may run upwards.
        a, b, c, d, _, _ = self.matrix()
        clockwise = self.now.clockwise == (a * d - b * c > 0)
        sweep = (last - first) % math.tau if clockwise else -((first - last) % math.tau)
        path = Path()
        path.arc(cx, cy, rx, ry, first, sweep or math.tau)
        if kind == "pie":
            path.line(cx, cy)
        if kind in ("pie", "chord"):
            path.close()
        path = path.moved(self.matrix())
        if kind == "arc to":
            path.steps[0] = "L", *path.steps[0][1:]
            path.steps.insert(0, ("M", *at(self.matrix(), *self.now.here)))
            self.now.here = cx + rx * math.cos(first + sweep), cy + ry * math.sin(first + sweep)
        self.draw(path, kind in ("pie", "chord"))

    def line_to(self, points):
        """A line from the present place through the points."""
        if self.open_path:
            for x, y in points:
                self.path.line(*at(self.matrix(), x, y))
        else:
            self.draw(self.outline([self.now.here, *points]))
        self.now.here = points[-1]

    def curve_to(self, points):
        if self.open_path:
            points = [at(self.matrix(), x, y) for x, y in points]
            for n in range(0, len(points) - 2, 3):
                self.path.curve(*points[n], *points[n + 1], *points[n + 2])
        else:
            self.draw(self.curves([self.now.here, *points]))

    def move_to(self, x, y):
        self.now.here = x, y
        if self.open_path:
            self.path.move(*at(self.matrix(), x, y))

    def pixel_at(self, x, y, paint):
        self.inside_cuts()
        self.page.draw(self.box_path(x, y, x + 1, y + 1), paint)

    # ---------- cuts ----------
    def cut(self, path, even_odd=False, how=1):
        """Change what is seen. how: 1 only what is inside the path too, 5 only the path, 4 all but the path."""
        if how == 5:
            self.now.cuts = ((path, even_odd),)
        elif how == 4:
            whole = Path()
            whole.rect(-1000, -1000, self.page.width + 2000, self.page.height + 2000)
            whole.steps += path.steps
            self.now.cuts = (*self.now.cuts, (whole, True))
        elif how == 2 and self.now.cuts:  # this too
            before, rule = self.now.cuts[-1]
            self.now.cuts = (*self.now.cuts[:-1], (Path(before.steps + path.steps), rule and even_odd))
        elif how == 1:
            self.now.cuts = (*self.now.cuts, (path, even_odd))
        if len(self.now.cuts) > 200:
            raise DrawingError(drawing.TOO_MUCH)

    def save(self):
        if len(self.saved) < 10_000:
            self.saved.append(self.now.copy())

    def restore(self, which):
        """which: -1 for the last saved state, -2 for the one before it, or its number."""
        place = len(self.saved) + which if which < 0 else which - 1
        if 0 <= place < len(self.saved):
            self.now = self.saved[place]
            del self.saved[place:]

    # ---------- objects ----------
    def select(self, thing):
        if isinstance(thing, Stroke):
            self.now.pen = thing
        elif isinstance(thing, Brush):
            self.now.brush = thing
        elif isinstance(thing, Letters):
            self.now.font = thing

    # ---------- text ----------
    def write(self, text, x, y, steps=None, box=None, options=0):
        """Write the text at the place x, y, as the present alignment says. steps: how far it is from each letter to the
        next; box: the area to fill or to cut the text to."""
        now, matrix = self.now, self.matrix()
        letters = now.font
        self.inside_cuts()
        if box and options & 2:  # ETO_OPAQUE
            self.page.draw(self.box_path(*box), now.back_colour)
        if now.align & 1:  # TA_UPDATECP
            x, y = now.here
        text = text.rstrip("\0")
        if not text:
            return
        font, face = letters.font, letters.font.main
        size = -letters.height if letters.height < 0 else letters.height / max(0.5, face.ascent - face.descent) if letters.height else 12
        wider = 1
        if letters.width:
            usual = sum(map(font.width, "abcdefghijklmnopqrstuvwxyz")) / 26 * size
            wider = max(0.2, min(5, abs(letters.width) / usual)) if usual else 1
        if steps is None or len(steps) < len(text):
            steps = [font.width(c) * size * wider + now.extra for c in text]
            shown = shaped(text)
            if shown != text:
                steps, text = [font.width(c) * size * wider + now.extra for c in shown], shown
        wide = sum(steps[:len(text)])
        # In the direction of the text; its line may be turned, and the places of the calls may run upwards.
        a, b, c, d, _, _ = matrix
        up = -1 if a * d - b * c < 0 else 1
        angle = -math.radians(letters.turned / 10) * up
        cos, sin = math.cos(angle), math.sin(angle)
        along = {6: -wide / 2, 2: -wide}.get(now.align & 6, 0)
        down = {24: 0, 8: face.descent * size}.get(now.align & 24, face.ascent * size) * up
        if now.align & 1:
            now.here = (x + (wide * cos if not along else 0), y + (wide * sin if not along else 0))
        turned = cos, sin, -sin * up, cos * up, x + along * cos - down * sin, y + along * sin + down * cos
        place = times(turned, matrix)
        cut = box and options & 4
        self.page.save()
        if cut:
            self.page.clip(self.box_path(*box))
        if now.opaque and not (box and options & 2):
            back = Path()
            back.rect(0, -face.ascent * size, wide, (face.ascent - face.descent) * size)
            self.page.draw(back.moved(place), now.back_colour)
        if self.open_path:
            self.page.restore()
            return
        self.page.transform(place)
        along = 0
        for char, step in zip(text, steps):
            self.page.sign(font, char, size, (wider, 0, 0, 1, along, 0), now.text_colour)
            along += step
        for wanted, height in ((letters.under, 0.12), (letters.struck, -0.28)):
            if wanted:
                line = Path()
                line.rect(0, height * size, wide, size / 15)
                self.page.draw(line, now.text_colour)
        self.page.restore()
        self.words.append(text)

    # ---------- pictures ----------
    def put(self, image, box, code=0x00CC0020, part=None, solid=1, corners=None):
        """Draw the picture (or part of it: x, y, width, height) into the box x, y, width, height, or for corners the
        places of its upper left, upper right and lower left corner. code: how it is mixed with what is there."""
        x, y, width, height = box
        how = RASTER.get(code & 0xFFFFFF, None if image is not None else "brush")
        if how == "nothing" or not width or not height:
            return
        self.inside_cuts()
        area = self.box_path(x, y, x + width, y + height)
        if how in ("black", "white", "turned round"):
            with self.page.group(1, blend="difference" if how == "turned round" else None) as page:
                page.draw(area, BLACK if how == "black" else WHITE)
            return
        if how and how.startswith("brush"):
            blend = how[6:] or None
            if self.has_brush():
                with self.page.group(1, blend=blend) as page:
                    self.fill(page, area)
            return
        if image is None:
            return
        if part and part != (0, 0, *image.size):
            px, py, pw, ph = part
            if pw < 0:
                px, pw, x, width = px + pw, -pw, x + width, -width
            if ph < 0:
                py, ph, y, height = py + ph, -ph, y + height, -height
            left, top, right, bottom = max(0, px), max(0, py), min(image.width, px + pw), min(image.height, py + ph)
            if right <= left or bottom <= top:
                return
            image = image.crop((left, top, right, bottom))
            x, width = x + (left - px) * width / pw, (right - left) * width / pw
            y, height = y + (top - py) * height / ph, (bottom - top) * height / ph
        if how and how.startswith("negative"):
            from PIL import ImageOps
            image, how = ImageOps.invert(image.convert("RGB")), how[9:] or None
        elif how:
            image = image.convert("RGB")
        if corners:
            (ax, ay), (bx, by), (cx, cy) = corners
            matrix = bx - ax, by - ay, cx - ax, cy - ay, ax, ay
        else:
            matrix = width, 0, 0, height, x, y
        self.kept = getattr(self, "kept", [])
        self.kept.append(image)  # the page knows pictures by their place in memory
        if how:
            with self.page.group(1, blend=how) as page:
                page.picture(image, times(matrix, self.matrix()), solid)
        else:
            self.page.picture(image, times(matrix, self.matrix()), solid)

    def finished(self):
        if self.shown:
            self.page.restore()
        if not self.page.shared.parts:
            raise DrawingError(drawing.DRAWN)
        text = " ".join(" ".join(self.words).split())
        return self.page, text[:2000]


def tile(image, pixel):
    size = image.width * pixel, image.height * pixel
    return drawing.Tiles(lambda page: page.picture(image, (size[0], 0, 0, size[1], 0, 0)), 0, 0, *size)


def hatched(brush, pixel):
    def draw(page):
        for x1, y1, x2, y2 in HATCHES.get(brush.hatch, HATCHES[2]):
            page.draw(Path([("M", x1, y1), ("L", x2, y2)]), pen=Pen(brush.paint, 1, 2))
    return drawing.Tiles(draw, 0, 0, 8, 8, (pixel, 0, 0, pixel, 0, 0))


# ---------- pictures inside the drawings ----------
PLAIN_PARTS = struct.pack("<3I", 0xFF0000, 0xFF00, 0xFF)  # where red, green and blue stand in a pixel, as usual


def dib(info, bits, colours=0, now=None, solid_parts=False):
    """The picture of a DIB: info is its head with the list of its colours, bits its pixels; as a Pillow picture or None.
    solid_parts: the fourth byte of each pixel says how solid it is."""
    if len(info) < 12:
        return None
    size, = struct.unpack_from("<I", info)
    if size == 12:
        width, height, planes, depth = struct.unpack_from("<HHHH", info, 4)
        packing, used, entry = 0, 0, 3
    elif 40 <= size <= len(info):
        width, height, planes, depth, packing, _, _, _, used, _ = struct.unpack_from("<iiHHIIiiII", info, 4)
        entry = 4
    else:
        return None
    if packing in (4, 5):  # a JPEG or PNG file
        return drawing.opened(bits)
    if width <= 0 or not height or width * abs(height) > MAX_PICTURE or depth not in (1, 4, 8, 16, 24, 32) or planes > 1:
        return None
    count = min(used or 1 << depth, 1 << depth) if depth <= 8 else 0
    masks = 12 if packing == 3 and size == 40 else 0
    table = info[size + masks:size + masks + count * entry]
    if colours == 1 and count:  # DIB_PAL_COLORS: numbers of colours in a list of the screen
        table = b"".join(bytes((n * 255 // max(1, count - 1),) * 3) + b"\0" for n in range(count))
    row = (width * depth + 31) // 32 * 4
    if packing == 0 and len(bits) < row * abs(height):
        if len(bits) < row:
            return None
        bits = bits + bytes(row * abs(height) - len(bits))
    if depth == 32 and packing == 3 and info[40:52] == PLAIN_PARTS:
        packing = 0
    if depth == 32 and packing == 0:
        from PIL import Image
        if solid_parts:
            image = Image.frombuffer("RGBa", (width, abs(height)), bits, "raw", "BGRa", row, 1 if height < 0 else -1).convert("RGBA")
            return image
        return Image.frombuffer("RGB", (width, abs(height)), bits, "raw", "BGRX", row, 1 if height < 0 else -1).copy()
    if depth == 1 and count and len(table) >= 2 * entry and now is not None and colours == 2:
        table = bytes((*(int(c * 255) for c in reversed(now.text_colour)), 0, *(int(c * 255) for c in reversed(now.back_colour)), 0))
    head = info[:size] + info[size:size + masks]
    start = 14 + len(head) + len(table)
    return drawing.opened(b"BM" + struct.pack("<IHHI", start + len(bits), 0, 0, start) + head + table + bits)


def packed_dib(data, colours=0, now=None):
    """The picture of a DIB whose pixels follow directly after its head and colours."""
    if len(data) < 16:
        return None
    size, = struct.unpack_from("<I", data)
    if size == 12:
        depth, = struct.unpack_from("<H", data, 10)
        start = 12 + (3 << depth if depth <= 8 else 0)
    elif 40 <= size <= len(data):
        depth, packing = struct.unpack_from("<HI", data, 14)
        used, = struct.unpack_from("<I", data, 32)
        start = size + (12 if packing == 3 and size == 40 else 0) + \
            (min(used or 1 << depth, 1 << depth) * (2 if colours == 1 else 4) if depth <= 8 else 0)
    else:
        return None
    return dib(data[:start], data[start:], colours, now)


def plain_bitmap(data):
    """The picture of a bitmap in the oldest form: its size, and then its pixels in rows of whole 16 bits."""
    if len(data) < 10:
        return None
    _, width, height, row, _, depth = struct.unpack_from("<hhhhBB", data)
    bits = data[10:]
    if width <= 0 or height <= 0 or row <= 0 or depth != 1 or len(bits) < row * height or row * 8 < width:
        return None
    from PIL import Image
    return Image.frombuffer("1", (width, height), bits[:row * height], "raw", "1", row, 1).copy()


# ---------- the old kind ----------
class Wmf(Player):
    def __init__(self, data, size=None):
        self.data, start = data, 0
        self.bounds = None
        if data[:4] == b"\xd7\xcd\xc6\x9a" and len(data) > 22:
            left, top, right, bottom, inch = struct.unpack_from("<hhhhH", data, 6)
            start = 22
            if left != right and top != bottom:
                self.bounds = left, top, right, bottom
        self.start = start + 2 * struct.unpack_from("<H", data, start + 2)[0]
        self.free = 0
        window = self.first_window()
        if self.bounds is None:
            self.bounds = window or self.reach()
        left, top, right, bottom = self.bounds
        width, height = abs(right - left), abs(bottom - top)
        if size and all(size) and min(size) > 0:
            width, height = size
        else:
            unit = 72 / inch if start and inch else 72 / 1440
            width, height = width * unit, height * unit
            if not start and max(width, height) < 20:  # its places are not twentieths of a point
                width, height = width * 15, height * 15
        super().__init__(max(width, 1), max(height, 1))
        self.now.window, self.now.window_size = (left, top), (right - left, bottom - top)
        self.now.port_size = self.page.width, self.page.height
        self.pixel = 0.75

    def calls(self):
        """(number of the call, its data) one by one."""
        data, place, count = self.data, self.start, 0
        while place + 6 <= len(data):
            size, kind = struct.unpack_from("<IH", data, place)
            if size < 3 or kind == 0:
                break
            count += 1
            if count > drawing.MAX_PARTS * 2:
                raise DrawingError(drawing.TOO_MUCH)
            yield kind, data[place + 6:place + size * 2]
            place += size * 2

    def first_window(self):
        origin, extent = (0, 0), None
        for kind, body in self.calls():
            if kind == 0x020B and len(body) >= 4:
                origin = struct.unpack_from("<hh", body)[::-1]
            elif kind == 0x020C and len(body) >= 4:
                extent = struct.unpack_from("<hh", body)[::-1]
                if all(extent):
                    break
        return (*origin, origin[0] + extent[0], origin[1] + extent[1]) if extent and all(extent) else None

    def reach(self):
        """The area that the lines and letters take, for a file that does not say it."""
        xs, ys = [0], [0]
        for kind, body in self.calls():
            v = struct.unpack(f"<{len(body) // 2}h", body[:len(body) // 2 * 2])
            if kind in (0x0213, 0x0214) and len(v) >= 2:
                xs.append(v[1])
                ys.append(v[0])
            elif kind in (0x0324, 0x0325):
                xs += v[1::2]
                ys += v[2::2]
            elif kind in (0x041B, 0x0418) and len(v) >= 4:
                xs += v[1:4:2]
                ys += v[0:4:2]
        if max(xs) == min(xs) or max(ys) == min(ys):
            return 0, 0, 1000, 1000
        return min(xs), min(ys), max(xs), max(ys)

    def matrix(self):
        now = self.now
        (ox, oy), (wx, wy), (px, py), (sx, sy) = now.window, now.window_size, now.port, now.port_size
        across, down = sx / (wx or 1), sy / (wy or 1)
        return across, 0, 0, down, px - ox * across, py - oy * down

    def add(self, thing):
        n = self.free  # the lowest number that is free; none below it is
        while n in self.objects:
            n += 1
        if n > MAX_OBJECTS:
            raise DrawingError(drawing.TOO_MUCH)
        self.objects[n] = thing
        self.free = n + 1

    def play(self):
        for kind, body in self.calls():
            v = struct.unpack(f"<{len(body) // 2}h", body[:len(body) // 2 * 2])
            try:
                self.call(kind, body, v)
            except (IndexError, struct.error, ZeroDivisionError, OverflowError):
                continue  # a damaged call; the others are drawn
        return self.finished()

    def call(self, kind, body, v):
        now = self.now
        if kind == 0x020B:
            now.window = v[1], v[0]
        elif kind == 0x020C:
            if v[0] and v[1]:
                now.window_size = v[1], v[0]
        elif kind == 0x020F:
            now.window = now.window[0] + v[1], now.window[1] + v[0]
        elif kind == 0x0410:  # scale the window: y divisor, y factor, x divisor, x factor
            now.window_size = now.window_size[0] * v[3] / v[2], now.window_size[1] * v[1] / v[0]
        elif kind == 0x0412:
            now.port_size = now.port_size[0] * v[3] / v[2], now.port_size[1] * v[1] / v[0]
        elif kind == 0x001E:
            self.save()
        elif kind == 0x0127:
            self.restore(v[0])
        elif kind == 0x0201:
            now.back_colour = colour(struct.unpack_from("<I", body)[0])
        elif kind == 0x0209:
            now.text_colour = colour(struct.unpack_from("<I", body)[0])
        elif kind == 0x0102:
            now.opaque = v[0] == 2
        elif kind == 0x0104:
            now.mix = v[0]
        elif kind == 0x0106:
            now.even_odd = v[0] != 2
        elif kind == 0x012E:
            now.align = v[0]
        elif kind == 0x0108:
            now.extra = v[0]
        elif kind == 0x02FA:  # a pen
            style, width, _, value = struct.unpack_from("<HhhI", body)
            self.add(Stroke(None if style & 0xF == 5 else colour(value), width, style))
        elif kind == 0x02FC:  # a brush
            self.add(brush_of(*struct.unpack_from("<HIH", body)))
        elif kind == 0x02FB:
            height, width, turned, _, weight, italic, under, struck, charset = struct.unpack_from("<hhhhhBBBB", body)
            name = body[18:50].partition(b"\0")[0]
            name = name.decode(CHARSETS.get(charset, "cp1252"), "replace")
            self.add(Letters(height, turned, weight, italic, under, struck, charset, name, width))
        elif kind == 0x0142:  # a brush with a picture
            image = packed_dib(body[4:], v[1], now) if v[0] != 3 else plain_bitmap(body[4:])
            self.add(Brush(WHITE if image is None else None, picture=image))
        elif kind == 0x01F9:
            image = plain_bitmap(body)
            self.add(Brush(WHITE if image is None else None, picture=image))
        elif kind == 0x06FF:
            self.add(self.region(v))
        elif kind == 0x00F7:
            self.add("palette")
        elif kind == 0x012D:
            thing = self.objects.get(v[0])
            if isinstance(thing, Path):
                self.cut(thing, how=5)
            else:
                self.select(thing)
        elif kind == 0x012C:
            thing = self.objects.get(v[0]) if v and v[0] >= 0 else None
            if isinstance(thing, Path):
                self.cut(thing, how=5)
            else:
                now.cuts = ()
        elif kind == 0x01F0:
            self.objects.pop(v[0], None)
            self.free = min(self.free, max(0, v[0]))
        elif kind == 0x0214:
            self.move_to(v[1], v[0])
        elif kind == 0x0213:
            self.line_to([(v[1], v[0])])
        elif kind in (0x0324, 0x0325):
            self.polygons([list(zip(v[1:1 + 2 * v[0]:2], v[2:2 + 2 * v[0]:2]))], kind == 0x0324, kind == 0x0324)
        elif kind == 0x0538:
            lists, place = [], 1 + v[0]
            for n in v[1:1 + v[0]]:
                lists.append(list(zip(v[place:place + 2 * n:2], v[place + 1:place + 1 + 2 * n:2])))
                place += 2 * max(0, n)
            self.polygons(lists)
        elif kind == 0x041B:
            self.draw(self.box_path(v[3], v[2], v[1], v[0]), True)
        elif kind == 0x061C:
            self.draw(self.box_path(v[5], v[4], v[3], v[2], v[1] / 2, v[0] / 2), True)
        elif kind == 0x0418:
            self.ellipse(v[3], v[2], v[1], v[0])
        elif kind in (0x0817, 0x081A, 0x0830):
            self.arc({0x0817: "arc", 0x081A: "pie", 0x0830: "chord"}[kind], (v[7], v[6], v[5], v[4]), (v[3], v[2]), (v[1], v[0]))
        elif kind == 0x041F:
            self.pixel_at(v[3], v[2], colour(struct.unpack_from("<I", body)[0]))
        elif kind == 0x0416:
            self.cut(self.box_path(v[3], v[2], v[1], v[0]))
        elif kind == 0x0415:
            self.cut(self.box_path(v[3], v[2], v[1], v[0]), how=4)
        elif kind in (0x012B, 0x0228):  # paint a region
            thing = self.objects.get(v[0])
            if isinstance(thing, Path):
                self.inside_cuts()
                brush = self.objects.get(v[1]) if kind == 0x0228 else None
                self.fill(self.page, thing, brush if isinstance(brush, Brush) else None)
        elif kind == 0x0521:
            count = v[0] & 0xFFFF
            y, x = struct.unpack_from("<hh", body, 2 + count + count % 2)
            self.write(now.font.text(body[2:2 + count]), x, y)
        elif kind == 0x0A32:
            y, x, count, options = struct.unpack_from("<hhHH", body)
            place, box = 8, None
            if options & 6:
                box, place = struct.unpack_from("<hhhh", body, 8), 16
            raw = body[place:place + count]
            place += count + count % 2
            text = now.font.text(raw)
            steps = struct.unpack_from(f"<{count}h", body, place) if len(body) >= place + 2 * count and count else None
            if steps and len(text) != count:  # letters of two bytes: the way to the next one is that of both
                steps = two_bytes(raw, steps, CHARSETS.get(now.font.charset, "cp1252"))
            self.write(text, x, y, steps, box, options)
        elif kind == 0x061D:
            code, height, width, y, x = struct.unpack_from("<Ihhhh", body)
            self.put(None, (x, y, width, height), code)
        elif kind == 0x0F43:
            code, use, sh, sw, sy, sx, h, w, y, x = struct.unpack_from("<IHhhhhhhhh", body)
            image = packed_dib(body[22:], use, now)
            if image is not None:
                self.put(image, (x, y, w, h), code, self.from_below(image, sx, sy, sw, sh))
        elif kind == 0x0B41:
            code, sh, sw, sy, sx, h, w, y, x = struct.unpack_from("<Ihhhhhhhh", body)
            image = packed_dib(body[20:], 0, now) if len(body) > 24 else None
            self.put(image, (x, y, w, h), code, self.from_below(image, sx, sy, sw, sh))
        elif kind == 0x0940:
            if len(body) > 24:
                code, sy, sx, h, w, y, x = struct.unpack_from("<Ihhhhhh", body)
                image = packed_dib(body[16:], 0, now)
                self.put(image, (x, y, w, h), code, self.from_below(image, sx, sy, w, h))
            else:
                code, _, _, _, h, w, y, x = struct.unpack_from("<Ihhhhhhh", body)
                self.put(None, (x, y, w, h), code)
        elif kind == 0x0D33:
            use, _, _, sy, sx, h, w, y, x = struct.unpack_from("<Hhhhhhhhh", body)
            image = packed_dib(body[18:], use & 0xFF, now)
            if image is not None:
                self.put(image, (x, y, w, h), part=(0, 0, *image.size))
        elif kind in (0x0922, 0x0B23):
            code, *rest = struct.unpack_from("<I8h" if kind == 0x0B23 else "<I6h", body)
            image = plain_bitmap(body[4 + 2 * len(rest):])
            h, w, y, x = rest[-4:]
            if image is not None:
                self.put(image, (x, y, w, h), code)

    @staticmethod
    def from_below(image, x, y, width, height):
        """The part of a picture; WMF counts it from the lower edge for pictures that are stored that way."""
        if image is None:
            return None
        if width == image.width and abs(height) >= image.height:
            return 0, 0, width, image.height if height > 0 else -image.height
        return x, y, width, height

    def region(self, v):
        """The Path of a region: strips, each with the beginnings and ends of its pieces."""
        path, place = Path(), 11
        for _ in range(min(v[5], 100_000)):
            count, top, bottom = v[place:place + 3]
            ends = v[place + 3:place + 3 + count]
            for left, right in zip(ends[::2], ends[1::2]):
                path.steps += self.box_path(left, top, right, bottom).steps
            place += 4 + max(0, count)
        return path


def two_bytes(raw, steps, encoding):
    found, n = [], 0
    while n < len(raw):
        try:
            raw[n:n + 1].decode(encoding)
            wide = 1
        except (UnicodeDecodeError, LookupError):
            wide = 2
        found.append(sum(steps[n:n + wide]))
        n += wide
    return found


def brush_of(style, value, hatch):
    if style == 1:
        return Brush()
    return Brush(colour(value), hatch if style == 2 else None)


# ---------- the newer kind ----------
class Emf(Player):
    def __init__(self, data, size=None):
        self.data = data
        bounds, frame = struct.unpack_from("<iiii", data, 8), struct.unpack_from("<iiii", data, 24)
        device, millimetres = struct.unpack_from("<ii", data, 72), struct.unpack_from("<ii", data, 80)
        if min(*device, *millimetres) <= 0:
            device, millimetres = (1920, 1080), (508, 286)
        self.scale = tuple(mm / px * 72 / 25.4 for mm, px in zip(millimetres, device))  # points of a pixel
        left, top, right, bottom = (value * 72 / 2540 for value in frame)
        if right <= left or bottom <= top:
            left, right = (value * self.scale[0] for value in (bounds[0], bounds[2] + 1))
            top, bottom = (value * self.scale[1] for value in (bounds[1], bounds[3] + 1))
        if right <= left or bottom <= top:
            raise DrawingError(drawing.DRAWN)
        self.start = left, top
        self.device, self.millimetres = device, millimetres
        super().__init__(right - left, bottom - top)
        self.pixel = sum(self.scale) / 2
        self.base = None
        self.only_newest = False

    def calls(self):
        data, place, count = self.data, 0, 0
        while place + 8 <= len(data):
            kind, size = struct.unpack_from("<II", data, place)
            if size < 8 or size % 4 and place + size > len(data):
                break
            count += 1
            if count > drawing.MAX_PARTS * 2:
                raise DrawingError(drawing.TOO_MUCH)
            yield kind, data[place + 8:place + size]
            if kind == 14:
                break
            place += size

    def matrix(self):
        now = self.now
        across, down = self.scale
        ox, oy = now.window
        px, py = now.port
        if now.mode == 1:
            sx = sy = 1
        elif now.mode in (7, 8):
            sx, sy = now.port_size[0] / (now.window_size[0] or 1), now.port_size[1] / (now.window_size[1] or 1)
            if now.mode == 7 and sx and sy:  # the same scale both ways
                low = min(abs(sx) * across, abs(sy) * down)
                sx, sy = math.copysign(low / across, sx), math.copysign(low / down, sy)
        else:
            unit = {2: 0.1, 3: 0.01, 4: 0.254, 5: 0.0254, 6: 25.4 / 1440}.get(now.mode, 0.1) * 72 / 25.4  # points
            sx, sy = unit / across, -unit / down
        found = sx, 0, 0, sy, px - ox * sx, py - oy * sy
        if now.world != SAME:
            found = times(now.world, found)
        return times(found, (across, 0, 0, down, -self.start[0], -self.start[1]))

    def play(self):
        for kind, body in self.calls():
            try:
                self.call(kind, body)
            except (IndexError, struct.error, ZeroDivisionError, OverflowError):
                continue  # a damaged call; the others are drawn
        if self.only_newest and self.page.shared.parts < 2:
            raise DrawingError(ONLY_NEWEST)
        return self.finished()

    @staticmethod
    def points(body, short, place=16):
        """The points of a call that has their number at place."""
        count, = struct.unpack_from("<I", body, place)
        values = struct.unpack_from(f"<{2 * count}{'h' if short else 'i'}", body, place + 4) if count * 2 <= len(body) else ()
        return list(zip(values[::2], values[1::2]))

    @staticmethod
    def lists(body, short):
        """The points of a call with several outlines."""
        parts, count = struct.unpack_from("<II", body, 16)
        if parts * 4 > len(body) or count * 4 > len(body):
            return []
        counts = struct.unpack_from(f"<{parts}I", body, 24)
        values = struct.unpack_from(f"<{2 * count}{'h' if short else 'i'}", body, 24 + 4 * parts)
        points, found, place = list(zip(values[::2], values[1::2])), [], 0
        for n in counts:
            found.append(points[place:place + n])
            place += n
        return found

    def call(self, kind, body):  # noqa: C901
        now = self.now
        if kind in (2, 85):  # curves; the second number is that of the same call with short numbers
            points = self.points(body, kind == 85)
            if points:
                self.draw(self.curves(points))
        elif kind in (3, 86):
            self.polygons([self.points(body, kind == 86)])
        elif kind in (4, 87):
            self.polygons([self.points(body, kind == 87)], False, False)
        elif kind in (5, 88):
            points = self.points(body, kind == 88)
            if points:
                self.curve_to(points)
                now.here = points[-1]
        elif kind in (6, 89):
            points = self.points(body, kind == 89)
            if points:
                self.line_to(points)
        elif kind in (7, 90):
            self.polygons(self.lists(body, kind == 90), False, False)
        elif kind in (8, 91):
            self.polygons(self.lists(body, kind == 91))
        elif kind == 9:
            size = struct.unpack_from("<ii", body)
            now.window_size = size if all(size) else now.window_size
        elif kind == 10:
            now.window = struct.unpack_from("<ii", body)
        elif kind == 11:
            size = struct.unpack_from("<ii", body)
            now.port_size = size if all(size) else now.port_size
        elif kind == 12:
            now.port = struct.unpack_from("<ii", body)
        elif kind == 15:
            x, y, value = struct.unpack_from("<iiI", body)
            self.pixel_at(x, y, colour(value))
        elif kind == 17:
            now.mode, = struct.unpack_from("<I", body)
            if now.mode == 7:
                now.window_size, now.port_size = (self.millimetres[0] * 10, self.millimetres[1] * 10), self.device
        elif kind == 18:
            now.opaque = struct.unpack_from("<I", body)[0] == 2
        elif kind == 19:
            now.even_odd = struct.unpack_from("<I", body)[0] != 2
        elif kind == 20:
            now.mix, = struct.unpack_from("<I", body)
        elif kind == 22:
            now.align, = struct.unpack_from("<I", body)
        elif kind == 24:
            now.text_colour = colour(struct.unpack_from("<I", body)[0])
        elif kind == 25:
            now.back_colour = colour(struct.unpack_from("<I", body)[0])
        elif kind == 26:  # move the cuts
            dx, dy = struct.unpack_from("<ii", body)
            a, b, c, d, _, _ = self.matrix()
            step = 1, 0, 0, 1, a * dx + c * dy, b * dx + d * dy
            now.cuts = tuple((path.moved(step), rule) for path, rule in now.cuts)
        elif kind == 27:
            self.move_to(*struct.unpack_from("<ii", body))
        elif kind in (29, 30):
            left, top, right, bottom = struct.unpack_from("<iiii", body)
            self.cut(self.box_path(left, top, right, bottom), how=4 if kind == 29 else 1)
        elif kind == 31:
            a, b, c, d = struct.unpack_from("<iiii", body)
            now.port_size = now.port_size[0] * a / b, now.port_size[1] * c / d
        elif kind == 32:
            a, b, c, d = struct.unpack_from("<iiii", body)
            now.window_size = now.window_size[0] * a / b, now.window_size[1] * c / d
        elif kind == 33:
            self.save()
        elif kind == 34:
            self.restore(struct.unpack_from("<i", body)[0])
        elif kind == 35:
            now.world = self.finite(struct.unpack_from("<6f", body))
        elif kind == 36:
            matrix, how = self.finite(struct.unpack_from("<6f", body)), struct.unpack_from("<I", body, 24)[0]
            now.world = {1: SAME, 2: times(matrix, now.world), 3: times(now.world, matrix), 4: matrix}.get(how, now.world)
        elif kind == 37:
            n, = struct.unpack_from("<I", body)
            self.select(STOCK.get(n & 0xFF) if n & 0x80000000 else self.objects.get(n))
        elif kind == 38:
            n, style, width, _, value = struct.unpack_from("<IIiiI", body)
            self.keep(n, Stroke(None if style & 0xF == 5 else colour(value), width, style, fixed=not width))
        elif kind == 39:
            n, style, value, hatch = struct.unpack_from("<IIII", body)
            self.keep(n, brush_of(style, value, hatch))
        elif kind == 40:
            self.objects.pop(struct.unpack_from("<I", body)[0], None)
        elif kind == 41:
            x, y, radius, start, sweep = struct.unpack_from("<iiIff", self.checked(body, 12, 2))
            path = Path()
            path.arc(x, y, radius, radius, -math.radians(start), -math.radians(max(-360, min(360, sweep))))
            self.line_to([path.steps[0][1:]])
            path = path.moved(self.matrix())
            self.draw(path) if not self.open_path else self.path.steps.extend(path.steps[1:])
        elif kind == 42:
            self.ellipse(*struct.unpack_from("<iiii", body))
        elif kind == 43:
            self.draw(self.box_path(*struct.unpack_from("<iiii", body)), True)
        elif kind == 44:
            left, top, right, bottom, rx, ry = struct.unpack_from("<6i", body)
            self.draw(self.box_path(left, top, right, bottom, rx / 2, ry / 2), True)
        elif kind in (45, 46, 47, 55):
            v = struct.unpack_from("<8i", body)
            self.arc({45: "arc", 46: "chord", 47: "pie", 55: "arc to"}[kind], v[:4], v[4:6], v[6:8])
        elif kind == 54:
            self.line_to([struct.unpack_from("<ii", body)])
        elif kind in (56, 92):
            self.poly_draw(body, kind == 92)
        elif kind == 57:
            now.clockwise = struct.unpack_from("<I", body)[0] == 2
        elif kind == 58:
            limit, = struct.unpack_from("<I", body)
            now.limit = limit if 1 <= limit < 1000 else 10
        elif kind == 59:
            self.path, self.open_path = Path(), True
        elif kind == 60:
            self.open_path = False
        elif kind == 61:
            if self.path:
                self.path.close()
        elif kind in (62, 63, 64) and self.path is not None:
            path, self.path, self.open_path = self.path, None, False
            self.draw(path, kind != 64, kind != 62)
        elif kind == 67 and self.path is not None:
            how, = struct.unpack_from("<I", body)
            path, self.path, self.open_path = self.path, None, False
            self.cut(path, now.even_odd, how)
        elif kind == 68:
            self.path, self.open_path = None, False
        elif kind == 70:
            self.newest(body)
        elif kind in (71, 74):  # fill or paint a region
            size, = struct.unpack_from("<I", body, 16)
            brush = self.objects.get(struct.unpack_from("<I", body, 20)[0]) if kind == 71 else None
            path = self.region(body[24 if kind == 71 else 20:][:size])
            self.inside_cuts()
            self.fill(self.page, path.moved(self.matrix()), brush if isinstance(brush, Brush) else None)
        elif kind == 75:
            size, how = struct.unpack_from("<II", body)
            if not size:
                now.cuts = () if how == 5 else now.cuts
            else:
                across, down = self.scale
                self.cut(self.region(body[8:8 + size]).moved((across, 0, 0, down, -self.start[0], -self.start[1])), how=how)
        elif kind in (76, 77, 78, 79, 114, 116):
            self.bitmap(kind, body)
        elif kind == 80:  # pixels straight onto the screen
            x, y, sx, sy, sw, sh, a, b, c, d, use = struct.unpack_from("<6i4II", body, 16)
            image = dib(self.part(body, a, b), self.part(body, c, d), use, now)
            if image is not None:
                across, down = self.scale
                a, b, c, d, _, _ = self.matrix()
                self.put(image, (x, y, sw * across / abs(a or across), sh * down / abs(d or down)), part=(sx, image.height - sy - sh, sw, sh))
        elif kind == 81:
            x, y, sx, sy, sw, sh, a, b, c, d, use, code, w, h = struct.unpack_from("<6i4IIIii", body, 16)
            image = dib(self.part(body, a, b), self.part(body, c, d), use, now)
            part = None if image is None else (0, 0, sw, sh) if sw == image.width and abs(sh) == image.height else \
                (sx, image.height - sy - sh, sw, sh)
            self.put(image, (x, y, w, h), code, part)
        elif kind == 82:
            n, height, width, turned, _, weight, italic, under, struck, charset = struct.unpack_from("<IiiiiiBBBB", body)
            name = body[32:96].decode("utf-16-le", "replace").partition("\0")[0]
            self.keep(n, Letters(height, turned, weight, italic, under, struck, charset, name, width))
        elif kind in (83, 84):
            self.text(body, 28, kind == 84)
        elif kind in (96, 97):
            count, = struct.unpack_from("<I", body, 28)
            for n in range(min(count, len(body) // 40)):
                self.text(body, 32 + 40 * n, kind == 97)
        elif kind == 108:
            self.small_text(body)
        elif kind in (93, 94):
            n, use, a, b, c, d = struct.unpack_from("<6I", body)
            image = dib(self.part(body, a, b), self.part(body, c, d), 2 if kind == 93 else use, now)
            self.keep(n, Brush(WHITE if image is None else None, picture=image))
        elif kind == 95:
            n, a, b, c, d, style, width, brush, value, hatch, count = struct.unpack_from("<IIIIIIIIIII", body)
            dashes = struct.unpack_from(f"<{count}I", body, 44) if style & 0xF == 7 and 0 < count <= 64 else ()
            self.keep(n, Stroke(None if style & 0xF == 5 or brush == 1 else colour(value), width, style | 0x10000 * bool(style & 0xFF00),
                                not style & 0x10000 and width <= 1, dashes))
        elif kind == 118:
            self.gradient(body)
        elif kind == 120:
            now.justify = struct.unpack_from("<ii", body)

    @staticmethod
    def checked(body, place, count):
        if not all(map(math.isfinite, struct.unpack_from(f"<{count}f", body, place))):
            raise OverflowError
        return body

    @staticmethod
    def finite(values):
        if not all(map(math.isfinite, values)):
            raise OverflowError
        return values

    def keep(self, n, thing):
        if len(self.objects) < MAX_OBJECTS:
            self.objects[n] = thing

    @staticmethod
    def part(body, place, size):
        """Data that a call has at this place, counted from its beginning."""
        return body[place - 8:place - 8 + size] if place >= 8 else b""

    @staticmethod
    def region(data):
        path = Path()
        if len(data) >= 32:
            count = min(struct.unpack_from("<I", data, 8)[0], (len(data) - 32) // 16)
            for left, top, right, bottom in struct.iter_unpack("<iiii", data[32:32 + 16 * count]):
                path.rect(left, top, right - left, bottom - top)
        return path

    def poly_draw(self, body, short):
        count, = struct.unpack_from("<I", body, 16)
        points = self.points(body, short)
        kinds = body[20 + count * (4 if short else 8):][:count]
        matrix, path, n = self.matrix(), Path(), 0
        path.move(*at(matrix, *self.now.here))
        while n < len(points):
            kind = kinds[n]
            if kind & 6 == 6:
                path.move(*at(matrix, *points[n]))
            elif kind & 6 == 4 and n + 2 < len(points):
                path.curve(*(value for point in points[n:n + 3] for value in at(matrix, *point)))
                n += 2
                kind = kinds[n]
            else:
                path.line(*at(matrix, *points[n]))
            if kind & 1:
                path.close()
            n += 1
        self.now.here = points[-1]
        self.draw(path)

    def text(self, body, place, wide):
        """Write the text whose description stands at place."""
        x, y, count, start, options, left, top, right, bottom, steps_at = struct.unpack_from("<iiIII4iI", body, place)
        raw = self.part(body, start, count * (2 if wide else 1))
        letters = self.now.font
        if options & 0x10:
            text = letters.signs_for(struct.unpack(f"<{len(raw) // 2}H", raw[:len(raw) // 2 * 2]))
        elif wide:
            text = letters.signed(raw.decode("utf-16-le", "replace"))
        else:
            text = letters.text(raw)
        steps = None
        if steps_at >= 8 and count:
            each = 2 if options & 0x2000 else 1
            values = struct.unpack_from(f"<{count * each}i", body, steps_at - 8) if steps_at - 8 + 4 * count * each <= len(body) else ()
            steps = values[::each] if values and any(values) else None
        box = (left, top, right, bottom) if options & 6 and right != left and bottom != top else None
        self.write(text, x, y, steps, box, options)

    def small_text(self, body):
        x, y, count, options = struct.unpack_from("<iiII", body)
        place = 28 if options & 0x100 else 44
        box = None if options & 0x100 else struct.unpack_from("<4i", body, 28)
        letters = self.now.font
        if options & 0x200:
            text = letters.text(body[place:place + count])
        else:
            text = letters.signed(body[place:place + 2 * count].decode("utf-16-le", "replace"))
        self.write(text, x, y, None, box, options & 0xFF)

    def bitmap(self, kind, body):
        """A picture that is drawn into a box."""
        x, y, w, h = struct.unpack_from("<4i", body, 16)
        now, corners, solid, code = self.now, None, 1, 0x00CC0020
        if kind == 79:  # into a slanted box, given by three of its corners
            v = struct.unpack_from("<6i4i", body, 16)
            corners, (sx, sy, sw, sh), w, h = (v[:2], v[2:4], v[4:6]), v[6:10], 1, 1
            x, y, place = *v[:2], 16 + 40 + 28
        else:
            code, sx, sy = struct.unpack_from("<Iii", body, 32)
            sw, sh, place = w, h, 72
        use, a, b, c, d = struct.unpack_from("<5I", body, place)
        if kind in (77, 114, 116):
            sw, sh = struct.unpack_from("<ii", body, 92)
        solid_parts = kind == 114 and bool(code >> 24)
        if kind == 114:
            solid, code = (code >> 16 & 255) / 255, 0x00CC0020
        image = dib(self.part(body, a, b), self.part(body, c, d), use, now, solid_parts) if b else None
        if kind == 116 and image is not None:  # one colour stands for nothing
            from PIL import Image, ImageChops
            clear = tuple(int(c * 255) for c in colour(code))
            image = image.convert("RGB")
            seen = ImageChops.difference(image, Image.new("RGB", image.size, clear)).convert("L").point(lambda value: 255 if value else 0)
            image = image.convert("RGBA")
            image.putalpha(seen)
            code = 0x00CC0020
        if image is None and code & 0xFFFFFF in (0x00CC0020, 0x008800C6, 0x00EE0086):
            return
        self.put(image, (x, y, w, h), code, (sx, sy, sw, sh) if image is not None else None, solid, corners)

    def gradient(self, body):
        """Boxes and triangles in which the colours of the corners pass into each other."""
        count, shapes, how = struct.unpack_from("<III", body, 16)
        if count * 16 > len(body) or shapes * 8 > len(body):
            return
        corners = []
        for n in range(count):
            x, y, r, g, b, _ = struct.unpack_from("<iiHHHH", body, 28 + 16 * n)
            corners.append((*at(self.matrix(), x, y), (r / 65535, g / 65535, b / 65535)))
        self.inside_cuts()
        place = 28 + 16 * count
        for n in range(shapes):
            if how == 2:
                a, b, c = (corners[k] for k in struct.unpack_from("<III", body, place + 12 * n))
                path = Path([("M", *a[:2]), ("L", *b[:2]), ("L", *c[:2]), ("Z",)])
                self.page.draw(path, tuple(sum(part) / 3 for part in zip(a[2], b[2], c[2])))
            else:
                a, b = (corners[k] for k in struct.unpack_from("<II", body, place + 8 * n))
                path = Path([("M", a[0], a[1]), ("L", b[0], a[1]), ("L", b[0], b[1]), ("L", a[0], b[1]), ("Z",)])
                line = (a[0], a[1], a[0], b[1]) if how == 1 else (a[0], a[1], b[0], a[1])
                self.page.draw(path, drawing.Gradient(line, [(0, a[2], 1), (1, b[2], 1)]))

    def newest(self, body):
        """Note calls of the newest kind that have no older ones beside them."""
        if body[4:8] == b"EMF+" and len(body) >= 12 and struct.unpack_from("<H", body, 8)[0] == 0x4001:
            self.only_newest = not body[10] & 1


def read(data, kind, size=None):
    """(the Page with the drawing, the words in it) for the file data; kind: "emf" or "wmf". size: how large it is shown,
    in points, if this is known: old files do not always say it."""
    return (Emf if kind == "emf" else Wmf)(data, size).play()
