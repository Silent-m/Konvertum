"""Drawings made of lines, areas and text (SVG, EMF and WMF pictures) become ordinary pictures, which every result can
show.

svg_drawing and office_drawing read the files and draw on a Page. The Page writes down what is drawn as a small PDF file
in memory, and PDFium, which the program has anyway for reading PDF files, turns it into pixels. PDFium never sees the
file itself: only numbers that the Page has checked, the fonts of this computer and pictures that Pillow has unpacked.
"""
import gzip
import hashlib
import io
import math
import re
import struct
import threading
import zlib

import fb2_cancel

DPI = 300  # of a drawing whose size on the page is kept
SCREEN_DPI = 144  # of a small one in a result that shows pictures by their pixels
MAX_SIDE = 2400  # pixels
LEAST_SIDE = 1200  # pixels of the longer side of a large drawing, whatever its size on the page
LARGE = 200  # points: from this size on a drawing is a picture of its own, not a sign or a formula in a line of text
MAX_DATA = 64 * 1024 ** 2  # bytes of a drawing, unpacked
MAX_PARTS = 400_000  # lines, areas and letters in one drawing
MAX_REPEATED = 1_000_000  # the same, in all the tiles of its patterns together: every tile is drawn anew and takes memory
MAX_WRITTEN = 128 * 1024 ** 2  # bytes of the description that PDFium gets
MAX_PIXELS = 160_000_000  # of all the pictures in one drawing together
MAX_KEPT = 64 * 1024 ** 2  # bytes of the pictures that are kept in case the same drawing comes again
CLEARLY = 1.25  # a picture is made anew for a place that needs so many times its pixels
BIG = 1e6  # no coordinate may be larger
CURVE = 0.5522847498  # how far the handles of a curve stand out that makes a quarter of a circle
DRAWN = "is a drawing that is damaged or empty, so it was left out."
LIGHT = "/S/Transparency/CS/DeviceGray"  # a group whose light parts say where something else is seen
BLENDS = {"multiply": "Multiply", "screen": "Screen", "overlay": "Overlay", "darken": "Darken", "lighten": "Lighten",
          "color-dodge": "ColorDodge", "color-burn": "ColorBurn", "hard-light": "HardLight", "soft-light": "SoftLight",
          "difference": "Difference", "exclusion": "Exclusion", "hue": "Hue", "saturation": "Saturation", "color": "Color",
          "luminosity": "Luminosity"}
TOO_MUCH = "is a drawing with far too many parts, so it was left out for safety."
_LOCK = threading.Lock()  # PDFium does one thing at a time


class DrawingError(Exception):
    """The drawing cannot be shown; the text says why, as the end of a sentence about the picture."""


# ---------- places ----------
SAME = (1, 0, 0, 1, 0, 0)


def times(first, second):
    """The matrix that does first and then second."""
    a, b, c, d, e, f = first
    g, h, i, j, k, l = second  # noqa: E741
    return (a * g + b * i, a * h + b * j, c * g + d * i, c * h + d * j, e * g + f * i + k, e * h + f * j + l)


def at(matrix, x, y):
    a, b, c, d, e, f = matrix
    return a * x + c * y + e, b * x + d * y + f


def inverse(matrix):
    """The matrix that undoes matrix, or None."""
    a, b, c, d, e, f = matrix
    size = a * d - b * c
    if not math.isfinite(size) or abs(size) < 1e-12:
        return None
    return d / size, -b / size, -c / size, a / size, (c * f - d * e) / size, (b * e - a * f) / size


def scale_of(matrix):
    """How much larger things become with this matrix."""
    return math.sqrt(abs(matrix[0] * matrix[3] - matrix[1] * matrix[2]))


def number(value):
    """A number as PDF writes it."""
    if not -BIG < value < BIG:  # also what is no number at all
        value = 0 if value != value else math.copysign(BIG, value)
    return f"{value:.5f}".rstrip("0").rstrip(".") if abs(value) < 100 else f"{value:.2f}"


def numbers(*values):
    return " ".join(map(number, values))


# ---------- outlines ----------
class Path:
    """An outline: steps ("M", x, y), ("L", x, y), ("C", x1, y1, x2, y2, x, y) and ("Z",)."""

    def __init__(self, steps=()):
        self.steps = list(steps)

    def move(self, x, y):
        self.steps.append(("M", x, y))

    def line(self, x, y):
        self.steps.append(("L" if self.steps else "M", x, y))

    def curve(self, x1, y1, x2, y2, x, y):
        self.steps.append(("C", x1, y1, x2, y2, x, y))

    def close(self):
        if self.steps:
            self.steps.append(("Z",))

    def rect(self, x, y, width, height, rx=0, ry=0):
        rx, ry = min(rx, width / 2), min(ry, height / 2)
        if rx <= 0 or ry <= 0:
            self.steps += (("M", x, y), ("L", x + width, y), ("L", x + width, y + height), ("L", x, y + height), ("Z",))
            return
        right, bottom, kx, ky = x + width, y + height, rx * (1 - CURVE), ry * (1 - CURVE)
        self.steps += (
            ("M", x + rx, y), ("L", right - rx, y), ("C", right - kx, y, right, y + ky, right, y + ry),
            ("L", right, bottom - ry), ("C", right, bottom - ky, right - kx, bottom, right - rx, bottom),
            ("L", x + rx, bottom), ("C", x + kx, bottom, x, bottom - ky, x, bottom - ry),
            ("L", x, y + ry), ("C", x, y + ky, x + kx, y, x + rx, y), ("Z",))

    def ellipse(self, cx, cy, rx, ry):
        self.arc(cx, cy, rx, ry, 0, math.tau)
        self.close()

    def arc(self, cx, cy, rx, ry, start, sweep, turned=0, join=False):
        """A part of an ellipse; the angles in radians, clockwise as y grows downwards. join: a line leads to it."""
        cos, sin = math.cos(turned), math.sin(turned)

        def place(x, y):
            return cx + x * rx * cos - y * ry * sin, cy + x * rx * sin + y * ry * cos
        count = max(1, math.ceil(abs(sweep) / (math.pi / 2) - 1e-6))
        step = sweep / count
        out = 4 / 3 * math.tan(step / 4)
        x, y = place(math.cos(start), math.sin(start))
        (self.line if join else self.move)(x, y)
        for n in range(count):
            a, b = start + n * step, start + (n + 1) * step
            self.curve(*place(math.cos(a) - out * math.sin(a), math.sin(a) + out * math.cos(a)),
                       *place(math.cos(b) + out * math.sin(b), math.sin(b) - out * math.cos(b)),
                       *place(math.cos(b), math.sin(b)))

    def moved(self, matrix):
        """The outline with every point put through the matrix."""
        found = []
        for step in self.steps:
            points = []
            for n in range(1, len(step), 2):
                points += at(matrix, step[n], step[n + 1])
            found.append((step[0], *points))
        return Path(found)

    def box(self):
        """(left, top, right, bottom) of the outline, or None if it is empty. Curves count as they are, not their handles."""
        xs, ys, here = [], [], (0, 0)
        for step in self.steps:
            if step[0] == "C":
                for place, values in ((xs, (here[0], step[1], step[3], step[5])), (ys, (here[1], step[2], step[4], step[6]))):
                    place += turns(*values)
            if len(step) > 1:
                here = step[-2:]
                xs.append(here[0])
                ys.append(here[1])
        return (min(xs), min(ys), max(xs), max(ys)) if xs else None

    def written(self):
        out = []
        started = False
        for step in self.steps:
            kind = step[0]
            if kind == "Z":
                out.append("h")
                continue
            if not started and kind != "M":
                out.append(numbers(*step[1:3]) + " m")
            started = True
            out.append(numbers(*step[1:]) + " " + {"M": "m", "L": "l", "C": "c"}[kind])
        return "\n".join(out)


def turns(a, b, c, d):
    """The values where a curve with these four values turns back."""
    p, q, r = d - a + 3 * (b - c), 2 * (a - 2 * b + c), b - a
    places = []
    if abs(p) > 1e-9:
        root = q * q - 4 * p * r
        if root >= 0:
            places = [(-q + math.sqrt(root)) / (2 * p), (-q - math.sqrt(root)) / (2 * p)]
    elif abs(q) > 1e-9:
        places = [-r / q]
    return [(1 - t) ** 3 * a + 3 * (1 - t) ** 2 * t * b + 3 * (1 - t) * t * t * c + t ** 3 * d for t in places if 0 < t < 1]


# ---------- colours ----------
class Gradient:
    """Colours that pass into each other along a line (points: x1, y1, x2, y2) or in circles (x1, y1, r1, x2, y2, r2).
    stops: [(place from 0 to 1, (red, green, blue) from 0 to 1, how solid from 0 to 1)]; matrix: from its own places to
    those of the page; spread: "pad", "reflect" or "repeat"."""

    def __init__(self, points, stops, matrix=SAME, spread="pad"):
        self.points, self.stops, self.matrix, self.spread = points, stops, matrix, spread


class Tiles:
    """A pattern: draw(page) draws one tile, which is repeated every width and height. matrix: as for a Gradient."""

    def __init__(self, draw, left, top, width, height, matrix=SAME):
        self.draw, self.left, self.top, self.width, self.height, self.matrix = draw, left, top, width, height, matrix


class Pen:
    """How a line is drawn. cap: 0 cut off, 1 round, 2 square; join: 0 pointed, 1 round, 2 cut off."""

    def __init__(self, paint, width=1, cap=0, join=0, limit=4, dashes=(), offset=0, solid=1):
        self.paint, self.width, self.cap, self.join, self.limit = paint, width, cap, join, limit
        self.dashes, self.offset, self.solid = dashes, offset, solid


# ---------- fonts ----------
SERIF = ("Times New Roman", "Liberation Serif", "Cambria", "FreeSerif", "DejaVu Serif", "Noto Serif", "Georgia")
SANS = ("Arial", "Liberation Sans", "Helvetica", "Calibri", "Carlito", "DejaVu Sans", "Noto Sans", "Verdana")
MONO = ("Courier New", "Liberation Mono", "Consolas", "DejaVu Sans Mono", "Noto Sans Mono")
CURSIVE = ("Comic Sans MS", "Segoe Script")
GROUPS = {"serif": SERIF, "sans-serif": SANS, "monospace": MONO, "cursive": CURSIVE + SANS, "fantasy": ("Impact",) + SANS,
          "system-ui": ("Segoe UI",) + SANS, "ui-sans-serif": SANS, "ui-serif": SERIF, "ui-monospace": MONO}
# Fonts that a computer may lack, and one that looks much like it, with letters of the same or nearly the same width.
ALIKE = {"arial": "Liberation Sans", "helvetica": "Arial", "times new roman": "Liberation Serif", "times": "Times New Roman",
         "courier new": "Liberation Mono", "courier": "Courier New", "calibri": "Carlito", "cambria": "Caladea",
         "helvetica neue": "Arial", "arialmt": "Arial", "timesnewromanpsmt": "Times New Roman", "ms sans serif": "Arial",
         "ms shell dlg": "Arial", "ms serif": "Times New Roman", "tms rmn": "Times New Roman", "helv": "Arial",
         "microsoft sans serif": "Arial", "system": "Arial"}


class Face:
    """One font of this computer."""
    known = {}  # (path, number in the file) -> Face, or None if it cannot be used

    def __init__(self, path, index, bold, italic):
        from reportlab.pdfbase.ttfonts import TTFontFile
        self.file = TTFontFile(path, subfontIndex=index)
        self.bold, self.italic = bold, italic
        self.heights = {}
        self.glyphs = self.file.charToGlyph
        self.ascent, self.descent = self.file.ascent / 1000, self.file.descent / 1000

    def width(self, char):
        return self.file.charWidths.get(ord(char), self.file.defaultWidth) / 1000

    def height(self, char):
        """(how far the sign reaches above the line, and below it) at size 1."""
        if char not in self.heights:  # read from the font itself: the letters of Pillow are left out of the built program
            font = self.file
            try:
                glyph = font.charToGlyph.get(ord(char), 0)
                above = below = 0.0  # a sign that draws nothing
                if font.glyphPos[glyph + 1] > font.glyphPos[glyph]:
                    _, low, _, high = struct.unpack_from(">4h", font._ttf_data, font.get_table_pos("glyf")[0] + font.glyphPos[glyph] + 2)
                    above, below = max(0, high) / font.unitsPerEm, max(0, -low) / font.unitsPerEm
            except (AttributeError, IndexError, KeyError, struct.error):  # a damaged font
                above, below = self.ascent, -self.descent
            self.heights[char] = above, below
        return self.heights[char]

    @classmethod
    def get(cls, family, bold, italic):
        """The Face of the family that comes nearest to bold and italic, or None."""
        from fb2_pdf import font_index
        styles = font_index().get(family.strip().lower())
        if not styles:
            return None
        place = next(styles[key] for key in ((bold, italic), (bold, False), (False, italic), (False, False), *styles) if key in styles)
        if place not in cls.known:
            found = next(key for key, value in styles.items() if value == place)
            try:
                cls.known[place] = cls(*place, *found)
            except Exception:  # damaged, or its maker does not allow embedding it
                cls.known[place] = None
        return cls.known[place]


class Font:
    """The fonts for a piece of text: the first of the names that this computer has, and others for signs it lacks."""

    def __init__(self, names, bold=False, italic=False):
        self.bold, self.italic = bold, italic
        self.names = []
        for name in names:
            name = name.strip().strip("'\"").strip()
            self.names += GROUPS.get(name.lower(), (name,))
            for _ in range(2):
                if ALIKE.get(name.lower()):
                    name = ALIKE[name.lower()]
                    self.names.append(name)
        self.found = {}  # sign -> Face

    @property
    def main(self):
        return self.face("x")

    def face(self, char):
        if char not in self.found:
            self.found[char] = self.look_for(char)
        return self.found[char]

    def look_for(self, char):
        from fb2_pdf import extra_families
        asian, others = extra_families({char}, "")
        first = None
        for name in dict.fromkeys([*self.names, *SANS, *(asian + others if "\u2e80" <= char <= "\uffef" else others + asian)]):
            face = Face.get(name, self.bold, self.italic)
            if face is not None:
                if ord(char) in face.glyphs:
                    return face
                first = first or face
        if first is None:
            raise DrawingError("has text, but no font was found on this computer, so it was left out.")
        return first

    def width(self, char):
        """How wide the sign is at size 1."""
        return self.face(char).width(char)


def shaped(text):
    """The text in the order and with the letters in which it is shown: Hebrew and Arabic run from right to left."""
    import fb2_bidi
    if not fb2_bidi.RTL.search(text):
        return text
    rtl = fb2_bidi.is_rtl(text)
    text = fb2_bidi.joined(text)[0]
    levels = fb2_bidi.levels(text, rtl)
    return "".join(fb2_bidi.MIRRORED.get(text[n], text[n]) if levels[n] % 2 else text[n]
                   for n in fb2_bidi.visual_order(levels, int(rtl)))


# ---------- the page ----------
class Shared:
    """What all parts of one drawing have in common: the objects of the PDF file, its fonts and pictures."""

    def __init__(self):
        self.objects = []  # bytes, or None for one that is written later
        self.fonts = {}  # Face -> (name, number of the object, {code: place in the font}, [codes])
        self.states = {}
        self.pictures = {}
        self.solids = set()  # the masks that say with their solid parts, not with their light ones, what is seen
        self.parts = self.written = self.pixels = self.repeated = 0

    def add(self, body):
        self.objects.append(body)
        self.written += len(body or b"")
        if self.written > MAX_WRITTEN:
            raise DrawingError(TOO_MUCH)
        return len(self.objects)

    def stream(self, head, data, pack=True):
        if pack:
            data = zlib.compress(data, 1)
            head += "/Filter/FlateDecode"
        return self.add(f"<<{head}/Length {len(data)}>>\nstream\n".encode("ascii") + data + b"\nendstream")

    def spend(self, count=1):
        self.parts += count
        if self.parts > MAX_PARTS:
            raise DrawingError(TOO_MUCH)
        if self.parts % 256 < count:
            fb2_cancel.check()


class Page:
    """What is drawn, in points from the top left corner. A Page inside another one (see group) is drawn as a whole."""

    def __init__(self, width, height, shared=None):
        self.width, self.height = width, height
        self.shared = shared or Shared()
        self.out = [] if shared else [f"1 0 0 -1 0 {number(height)} cm"]
        self.used = {"Font": {}, "XObject": {}, "ExtGState": {}, "Shading": {}}
        self.matrix = SAME
        self.saved = []
        self.on_paper = False  # white is there from the beginning, so that what is mixed with it comes out right
        self.stretches = False  # see Drawn

    # ---------- the place where things are drawn ----------
    def save(self):
        self.out.append("q")
        self.saved.append(self.matrix)

    def restore(self):
        if self.saved:
            self.out.append("Q")
            self.matrix = self.saved.pop()

    def transform(self, matrix):
        self.out.append(numbers(*matrix) + " cm")
        self.matrix = times(matrix, self.matrix)

    def clip(self, path, even_odd=False):
        self.shared.spend(len(path.steps))
        self.out.append((path.written() or "0 0 m") + (" W* n" if even_odd else " W n"))

    # ---------- drawing ----------
    def draw(self, path, fill=None, pen=None, even_odd=False, solid=1):
        """Fill the outline with a colour (red, green, blue from 0 to 1), a Gradient or Tiles, then draw the line."""
        if not path.steps:
            return
        self.shared.spend(len(path.steps))
        if pen is not None and (pen.paint is None or pen.width <= 0 or pen.solid <= 0):
            pen = None
        if fill is not None and solid > 0:
            if isinstance(fill, tuple):
                self.state(solid, 1)
                self.out += (numbers(*fill) + " rg", path.written(), "f*" if even_odd else "f")
            else:
                self.save()
                self.clip(path, even_odd)
                self.paint(fill, solid, path.box())
                self.restore()
        if pen is None:
            return
        paint, box = pen.paint, path.box()
        if not isinstance(paint, tuple):  # the line is where the colours, painted all over, are seen
            mask = Page(self.width, self.height, self.shared)
            mask.matrix = self.matrix
            mask.draw(path, pen=Pen((1, 1, 1), pen.width, pen.cap, pen.join, pen.limit, pen.dashes, pen.offset))
            out = pen.width * max(1, pen.limit if pen.join == 0 else 1)
            whole = Path()
            whole.rect(box[0] - out, box[1] - out, box[2] - box[0] + 2 * out, box[3] - box[1] + 2 * out)
            with self.group(pen.solid, mask.finished(group=LIGHT)) as part:
                part.draw(whole, paint)
            return
        self.state(1, pen.solid)
        dashes = [max(0, d) for d in pen.dashes[:64]]
        if not any(dashes) or sum(dashes) * scale_of(self.matrix) < 0.05:
            dashes = []
        self.out.append(f"{numbers(*paint)} RG {number(pen.width)} w {pen.cap} J {pen.join} j {number(max(1, pen.limit))} M "
                        f"[{numbers(*dashes)}] {number(pen.offset if dashes else 0)} d")
        self.out += (path.written(), "S")

    def state(self, fill, line, mask=None, blend=None):
        """How solid the next things are, from 0 to 1, and how they mix with what is below them (a name in BLENDS)."""
        key = round(max(0, min(1, fill)), 3), round(max(0, min(1, line)), 3), mask, blend
        if key not in self.shared.states:
            soft = f"/SMask<</S/{'Alpha' if mask in self.shared.solids else 'Luminosity'}/G {mask} 0 R>>" if mask else ""
            soft += f"/BM/{BLENDS[blend]}" if blend in BLENDS else ""
            name = f"G{len(self.shared.states)}"
            self.shared.states[key] = name, self.shared.add(f"<</Type/ExtGState/ca {key[0]}/CA {key[1]}{soft}>>".encode("ascii"))
        name, place = self.shared.states[key]
        self.used["ExtGState"][name] = place
        self.out.append(f"/{name} gs")

    def paint(self, fill, solid, box):
        """Fill everything inside the present outline, whose box this is, with a Gradient or Tiles."""
        if box is None:
            return
        if isinstance(fill, Tiles):
            self.tiles(fill, solid, box)
            return
        back = inverse(fill.matrix)
        if back is None or not fill.stops:
            return
        corners = [at(back, x, y) for x in box[::2] for y in box[1::2]]
        stops = repeated(fill, corners)
        if any(part[2] < 1 for part in stops[1]):
            inner = Page(self.width, self.height, self.shared)
            inner.transform(fill.matrix)
            inner.shading(stops[0], [(place, (clear,), 1) for place, _, clear in stops[1]], "/DeviceGray", 1)
            mask = inner.finished(group=LIGHT)
            self.state(solid, 1, mask)
        else:
            self.state(solid, 1)
        self.transform(fill.matrix)
        self.shading(*stops, "/DeviceRGB", 3)

    def shading(self, points, stops, space, parts):
        """Paint colours that pass into each other everywhere."""
        stops = [(max(0, min(1, place)), colour) for place, colour, _ in stops]
        if stops[0][0] > 0:
            stops.insert(0, (0, stops[0][1]))
        if stops[-1][0] < 1:
            stops.append((1, stops[-1][1]))
        steps, bounds = [], []
        for (a, first), (b, second) in zip(stops, stops[1:]):
            if b > a or len(stops) == 2:
                steps.append(f"<</FunctionType 2/Domain[0 1]/N 1/C0[{numbers(*first[:parts])}]/C1[{numbers(*second[:parts])}]>>")
                bounds.append(b)
        joined = steps[0] if len(steps) == 1 else (f"<</FunctionType 3/Domain[0 1]/Functions[{''.join(steps)}]"
                                                   f"/Bounds[{numbers(*bounds[:-1])}]/Encode[{'0 1 ' * len(steps)}]>>")
        kind = 2 if len(points) == 4 else 3
        name = f"S{len(self.shared.objects)}"
        self.used["Shading"][name] = self.shared.add(
            f"<</ShadingType {kind}/ColorSpace{space}/Coords[{numbers(*points)}]/Extend[true true]/Function {joined}>>".encode("ascii"))
        self.out.append(f"/{name} sh")

    def tiles(self, fill, solid, box):
        back = inverse(fill.matrix)
        if back is None or fill.width <= 0 or fill.height <= 0:
            return
        corners = [at(back, x, y) for x in box[::2] for y in box[1::2]]
        left, right = (math.floor((f(c[0] for c in corners) - fill.left) / fill.width) for f in (min, max))
        top, bottom = (math.floor((f(c[1] for c in corners) - fill.top) / fill.height) for f in (min, max))
        if (right - left + 1) * (bottom - top + 1) > 20_000:
            return  # finer than anybody could see
        self.transform(fill.matrix)
        shared = self.shared
        tile = Page(self.width, self.height, shared)
        tile.matrix = self.matrix
        tile.save()
        cut = Path()
        cut.rect(fill.left, fill.top, fill.width, fill.height)
        tile.clip(cut)
        before = shared.parts + shared.repeated
        fill.draw(tile)
        tile.restore()
        # a tile may have a pattern of its own, and that one again: what is drawn then grows very quickly
        work = (shared.parts + shared.repeated - before) * (right - left + 1) * (bottom - top + 1)
        if shared.repeated + work > MAX_REPEATED:
            return  # the area stays without its pattern
        shared.repeated += work
        place = tile.finished()
        with self.group(solid) as inner:
            name = inner.use(place)
            for row in range(top, bottom + 1):
                for column in range(left, right + 1):
                    self.shared.spend()
                    inner.out.append(f"q 1 0 0 1 {numbers(column * fill.width, row * fill.height)} cm /{name} Do Q")

    def use(self, place):
        name = f"X{place}"
        self.used["XObject"][name] = place
        return name

    def group(self, solid=1, mask=None, blend=None):
        """with page.group(0.5) as part: what is drawn on part shows through as a whole. mask: the number of a finished
        Page whose light parts say where part is seen."""
        return Group(self, solid, mask, blend)

    def picture(self, image, matrix=SAME, solid=1):
        """Draw a Pillow picture in the square from 0 to 1, put through the matrix."""
        key = id(image)
        if key not in self.shared.pictures:
            self.shared.pixels += image.width * image.height
            if self.shared.pixels > MAX_PIXELS:
                raise DrawingError("is far too large (more than 80 million pixels), so it was left out for safety.")
            fb2_cancel.check()
            soft = ""
            if image.mode in ("LA", "PA", "RGBA") or "transparency" in image.info:
                image = image.convert("RGBA")
                clear = image.getchannel("A")
                if clear.getextrema() != (255, 255):
                    head = f"/Type/XObject/Subtype/Image/Width {image.width}/Height {image.height}/ColorSpace/DeviceGray/BitsPerComponent 8"
                    soft = f"/SMask {self.shared.stream(head, clear.tobytes())} 0 R"
            kept = image.convert("L" if image.mode in ("1", "L") else "RGB")
            head = (f"/Type/XObject/Subtype/Image/Width {kept.width}/Height {kept.height}/BitsPerComponent 8/Interpolate true"
                    f"/ColorSpace/Device{'Gray' if kept.mode == 'L' else 'RGB'}{soft}")
            self.shared.pictures[key] = self.shared.stream(head, kept.tobytes()), image
        self.shared.spend()
        self.save()
        self.state(solid, 1)
        self.transform(times((1, 0, 0, -1, 0, 1), matrix))
        self.out.append(f"/{self.use(self.shared.pictures[key][0])} Do")
        self.restore()

    def sign(self, font, char, size, matrix, fill=None, pen=None, solid=1):
        """Draw one letter with its beginning on the line at the place 0, 0 of the matrix."""
        if char.isspace() or fill is None and pen is None:
            return
        self.shared.spend()
        face = font.face(char)
        if face not in self.shared.fonts:
            self.shared.fonts[face] = f"F{len(self.shared.fonts)}", self.shared.add(None), {0: 0}, []
        name, place, places, codes = self.shared.fonts[face]
        self.used["Font"][name] = place
        code = ord(char)
        glyph = face.glyphs.get(code, 0)
        if glyph not in places:
            places[glyph] = len(places)
        if code not in codes[-1:] and code not in codes:
            codes.append(code)
        self.save()
        self.transform(matrix)
        lean = 0.21 if font.italic and not face.italic else 0
        if fill is not None and not isinstance(fill, tuple):
            fill, more = middle_colour(fill)
            solid *= more
        thick = font.bold and not face.bold and pen is None and fill is not None
        if thick:  # the font has no bold letters: a line round them
            pen = Pen(fill, size / 40, solid=solid)
        self.state(solid if fill is not None else 1, pen.solid if pen else 1)
        if fill is not None:
            self.out.append(numbers(*fill) + " rg")
        if pen:
            paint = pen.paint if isinstance(pen.paint, tuple) else middle_colour(pen.paint)[0]
            self.out.append(f"{numbers(*paint)} RG {number(pen.width)} w {pen.join} j")
        mode = 2 if pen and fill is not None else 1 if pen else 0
        self.out.append(f"BT /{name} {number(size)} Tf {mode} Tr 1 0 {number(lean)} -1 0 0 Tm <{places[glyph]:04x}> Tj ET")
        self.restore()

    # ---------- the file ----------
    def resources(self):
        return "/Resources<<" + "".join(f"/{kind}<<{''.join(f'/{name} {place} 0 R' for name, place in found.items())}>>"
                                        for kind, found in self.used.items() if found) + ">>"

    def finished(self, group=""):
        """Put what is drawn here into the file as one object; its number."""
        while self.saved:
            self.restore()
        head = (f"/Type/XObject/Subtype/Form/BBox[{number(-BIG)} {number(-BIG)} {number(BIG)} {number(BIG)}]"
                + (f"/Group<<{group}>>" if group else "") + self.resources())
        return self.shared.stream(head, "\n".join(self.out).encode("ascii"))

    def pdf(self):
        """The whole drawing as a PDF file."""
        while self.saved:
            self.restore()
        shared = self.shared
        for face, (_, place, places, codes) in shared.fonts.items():
            shared.objects[place - 1] = font_object(shared, face, places, codes)
        paper = f"1 1 1 rg 0 0 {numbers(self.width, self.height)} re f\n" if self.on_paper else ""
        content = shared.stream("", (paper + "\n".join(self.out)).encode("ascii"))
        count = len(shared.objects)
        shared.add(f"<</Type/Page/Parent {count + 2} 0 R/MediaBox[0 0 {numbers(self.width, self.height)}]/Contents {content} 0 R"
                   f"{self.resources()}>>".encode("ascii"))
        shared.add(f"<</Type/Pages/Kids[{count + 1} 0 R]/Count 1>>".encode("ascii"))
        shared.add(f"<</Type/Catalog/Pages {count + 2} 0 R>>".encode("ascii"))
        out, places = io.BytesIO(), []
        out.write(b"%PDF-1.7\n")
        for n, body in enumerate(shared.objects, 1):
            places.append(out.tell())
            out.write(b"%d 0 obj\n" % n + body + b"\nendobj\n")
        table = out.tell()
        out.write(b"xref\n0 %d\n0000000000 65535 f \n" % (len(places) + 1) + b"".join(b"%010d 00000 n \n" % p for p in places))
        out.write(b"trailer\n<</Size %d/Root %d 0 R>>\nstartxref\n%d\n%%%%EOF\n" % (len(places) + 1, count + 3, table))
        return out.getvalue()

    def pixels(self, scale, clear=False):
        """The drawing as a Pillow picture on white, scale pixels for each point; clear: on nothing."""
        import pypdfium2
        fb2_cancel.check()
        with _LOCK:
            doc = pypdfium2.PdfDocument(self.pdf())
            try:
                if clear:
                    image = doc[0].render(scale=scale, fill_color=(0, 0, 0, 0), force_bitmap_format=4).to_pil().convert("RGBA")
                else:
                    image = doc[0].render(scale=scale).to_pil().convert("RGB")
            finally:
                doc.close()
        fb2_cancel.check()
        return image


class Group:
    """See Page.group."""

    def __init__(self, page, solid, mask, blend):
        self.page, self.solid, self.mask, self.blend = page, solid, mask, blend

    def __enter__(self):
        self.inner = Page(self.page.width, self.page.height, self.page.shared)
        self.inner.matrix = self.page.matrix
        return self.inner

    def __exit__(self, kind, *_):
        if kind is None:
            place = self.inner.finished(group="/S/Transparency")
            self.page.save()
            self.page.state(self.solid, 1, self.mask, self.blend)
            self.page.out.append(f"/{self.page.use(place)} Do")
            self.page.restore()


def middle_colour(paint):
    """(one colour, how solid it is) for a Gradient or Tiles."""
    if not isinstance(paint, Gradient) or not paint.stops:
        return (0.5, 0.5, 0.5), 1
    stops = paint.stops
    return tuple(sum(stop[1][n] for stop in stops) / len(stops) for n in range(3)), sum(stop[2] for stop in stops) / len(stops)


def repeated(fill, corners):
    """(points, stops) of a Gradient: one that repeats is written out as far as the corners of what it fills."""
    points, stops = fill.points, sorted(fill.stops, key=lambda stop: stop[0])
    stops = [(max(0, min(1, stop[0])), *stop[1:]) for stop in stops]
    if fill.spread == "pad":
        return points, stops
    if len(points) == 4:
        x1, y1, x2, y2 = points
        length = (x2 - x1) ** 2 + (y2 - y1) ** 2
        if not length:
            return points, stops
        reach = [((x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)) / length for x, y in corners]
        first, last = math.floor(min(reach)), math.ceil(max(reach))
    else:
        x1, y1, r1, x2, y2, r2 = points
        if r2 <= r1:
            return points, stops
        reach = max(math.hypot(x - x2, y - y2) for x, y in corners) + math.hypot(x2 - x1, y2 - y1)
        first, last = 0, math.ceil((reach - r1) / (r2 - r1)) + 1
    last = max(last, first + 1)
    if last - first > 200:
        return points, stops
    found = []
    for n in range(first, last):
        turn = fill.spread == "reflect" and n % 2
        for place, *rest in reversed(stops) if turn else stops:
            found.append(((n + (1 - place if turn else place) - first) / (last - first), *rest))
    if len(points) == 4:
        return (x1 + (x2 - x1) * first, y1 + (y2 - y1) * first, x1 + (x2 - x1) * last, y1 + (y2 - y1) * last), found
    return (x1, y1, r1, x1 + (x2 - x1) * last, y1 + (y2 - y1) * last, r1 + (r2 - r1) * last), found


def font_object(shared, face, places, codes):
    """The object of a font in the file, which holds only the letters that are used."""
    # makeSubset numbers the letters as they come first in codes, just as places does
    data = face.file.makeSubset(codes)
    program = shared.stream(f"/Length1 {len(data)}", data)
    about = shared.add(b"<</Type/FontDescriptor/FontName/F/Flags 4/FontBBox[-1000 -1000 2000 2000]/ItalicAngle 0/Ascent 800/Descent -200"
                       b"/CapHeight 700/StemV 80/FontFile2 %d 0 R>>" % program)
    inner = shared.add(b"<</Type/Font/Subtype/CIDFontType2/BaseFont/F/CIDSystemInfo<</Registry(Adobe)/Ordering(Identity)/Supplement 0>>"
                       b"/FontDescriptor %d 0 R/CIDToGIDMap/Identity>>" % about)
    return b"<</Type/Font/Subtype/Type0/BaseFont/F/Encoding/Identity-H/DescendantFonts[%d 0 R]>>" % inner


# ---------- pictures inside drawings ----------
def opened(data):
    """The picture data inside a drawing as a Pillow picture, or None."""
    from fb2_to_docx import open_image, too_many_pixels, turned_upright
    try:
        if data.startswith(b"\xff\xd8"):
            if too_many_pixels(data):
                return None
            data = turned_upright(data) or data
        with open_image(data) as image:
            image.load()
            return image.copy()
    except Exception:  # Cancel (not an Exception) goes through
        return None


# ---------- from a file to a picture ----------
def unpacked(data):
    """The data of a drawing, unpacked if it is packed with gzip (.svgz, .emz, .wmz)."""
    if data[:2] != b"\x1f\x8b":
        return data
    try:
        with gzip.GzipFile(fileobj=io.BytesIO(data)) as packed:
            data = packed.read(MAX_DATA + 1)
    except (OSError, EOFError, zlib.error):
        return b""
    return data if len(data) <= MAX_DATA else b""


SVG_START = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?svg[\s>/]")


def kind_of(data):
    """"svg", "emf", "wmf" or None for other data."""
    if data[:2] == b"\x1f\x8b":
        data = unpacked(data)
    if data[:4] == b"\x01\0\0\0" and data[40:44] == b" EMF":
        return "emf"
    if data[:4] == b"\xd7\xcd\xc6\x9a" or data[:4] in (b"\x01\0\x09\0", b"\x02\0\x09\0") and data[4:6] in (b"\0\x03", b"\0\x01"):
        return "wmf"
    head = data[:4096].lstrip(b"\xef\xbb\xbf \t\r\n")
    if head[:2] in (b"\xff\xfe", b"\xfe\xff"):
        head = data[:16384].decode("utf-16", "replace").encode("utf-8").lstrip(b"\xef\xbb\xbf \t\r\n")
    if head.startswith(b"<") and (SVG_START.search(head) or b"<!DOCTYPE svg" in head) and not re.match(rb"<(?:!doctype\s+)?html", head, re.I):
        return "svg"
    return None


class Drawn:
    """A drawing as a picture: data, a PNG or JPEG file; width and height, its size on the page in points; text, what
    it says of itself or the words in it; stretches: whether it fills a place of any shape; pixels: of the longer side; own: the size it has where a page says none."""

    def __init__(self, data, width, height, text="", stretches=False, pixels=MAX_SIDE, own=None):
        self.own = own or (width, height)
        self.data, self.width, self.height, self.text, self.stretches, self.pixels = data, width, height, text, stretches, pixels

    def size(self, width, height):
        """(width, height) on a page that gives it this place, 0 for what the page does not say."""
        return shown_size(*self.own, width, height, self.stretches)

    def is_sharp(self, size):
        """Whether it has pixels enough for a page that shows it in this size (see draw)."""
        return pixels_for(self.size(*lengths(size))) <= CLEARLY * self.pixels


def lengths(size):
    """(width, height) with 0 for what is not known."""
    return tuple(side if side and side > 0 else 0 for side in size or (0, 0))


def pixels_for(shown):
    """How many pixels the longer side of a drawing gets that is as large as shown, in points, on the page."""
    import book_extras
    longer = max(shown)
    wanted = longer / 72 * (SCREEN_DPI if not book_extras.wanted() and longer < LARGE else DPI)
    if longer >= LARGE:
        wanted = max(wanted, LEAST_SIDE)
    return max(1, min(wanted, MAX_SIDE))


def shown_size(own_width, own_height, width, height, stretches):
    if width and height:
        if stretches:
            return width, height
        scale = min(width / own_width, height / own_height)
        return own_width * scale, own_height * scale
    if width or height:
        scale = width / own_width if width else height / own_height
        return own_width * scale, own_height * scale
    return own_width, own_height


def draw(data, size=None, load=None):
    """The Drawn of the file data of an SVG, EMF or WMF picture. size: how large the page shows it, (width, height) in
    points, 0 for what is not known. load(name): the data of a picture file that an SVG file shows, or None. A result that does not know
    how large a picture is, and shows it by its pixels, gets fewer of them. Raises DrawingError."""
    kind, data = kind_of(data), unpacked(data)
    if len(data) > MAX_DATA:
        raise DrawingError(TOO_MUCH)
    fb2_cancel.check()
    try:
        if kind == "svg":
            import svg_drawing
            page, text = svg_drawing.read(data, load)
        elif kind:
            import office_drawing
            page, text = office_drawing.read(data, kind, size)
        else:
            raise DrawingError(DRAWN)
        return finish(page, text, size)
    except DrawingError:
        raise
    except RecursionError:
        raise DrawingError(TOO_MUCH) from None
    except Exception:  # Cancel (not an Exception) goes through
        raise DrawingError(DRAWN) from None


class Memory:
    """Draws the drawings of one document. One that is in it several times, as in files that hold a picture anew wherever they
    show it, is drawn once for each size."""

    def __init__(self):
        self.made, self.space = {}, MAX_KEPT

    def draw(self, data, size=None, load=None, folder=""):
        """See draw. folder: where load looks for the files that the drawing shows."""
        key = hashlib.sha256(data).digest(), lengths(size), folder
        done = self.made.get(key)
        if done is None:
            done = draw(data, size, load)
            if len(done.data) <= self.space:
                self.space -= len(done.data)
                self.made[key] = done
        return done


def finish(page, text="", size=None):
    """The Page as a Drawn."""
    import fb2_pictures
    width, height = page.width, page.height
    if not (0 < width < BIG and 0 < height < BIG):
        raise DrawingError(DRAWN)
    shown = shown_size(width, height, *lengths(size), page.stretches)
    wanted = pixels_for(shown)
    scale = wanted / max(width, height)
    image = page.pixels(scale)
    if all(low == 255 for low, _ in image.getextrema()):
        raise DrawingError(DRAWN)  # white on white: nothing is seen
    from PIL import Image, ImageChops
    grey = image.convert("L")
    if ImageChops.difference(Image.merge("RGB", (grey,) * 3), image).getbbox() is None:  # such as a formula
        image = grey
    image.format = "PNG"
    dpi = tuple(max(1, pixels / points * 72) for pixels, points in zip(image.size, shown))
    return Drawn(fb2_pictures.pack(image, b"", dpi), *shown, text, page.stretches, wanted, (width, height))
