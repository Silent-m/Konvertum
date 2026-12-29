"""Draws the shapes of older versions of Word (VML), alone and in groups, as office_shapes does with the newer ones."""
import math
import re

import drawing
import fb2_cancel
import shape_outlines
from book_extras import points
from drawing import DrawingError, Page, Path, Pen
from office_shapes import MAX_LEVELS, MAX_SHAPES, NAMED, Letters, Par, R, Run, Theme, Words, child, name_of, rgb, sharp_picture

V = "urn:schemas-microsoft-com:vml"
SHAPES = {"shape", "rect", "roundrect", "oval", "line", "polyline", "arc", "curve", "image"}
TOKEN = re.compile(r"[a-z]{1,2}|@\d+|#\d+|-?\d+(?:\.\d+)?|,")
MAX_TOKENS = 100_000
USUAL_COLOURS = {**{name.lower(): value for name, value in NAMED.items()}, "silver": "C0C0C0", "maroon": "800000", "olive": "808000", "lime": "00FF00",
                 "aqua": "00FFFF", "teal": "008080", "fuchsia": "FF00FF", "window": "FFFFFF", "windowtext": "000000", "buttonface": "F0F0F0"}


def styled(el):
    found = {}
    for part in (el.get("style") or "").split(";")[:200]:
        name, _, value = part.partition(":")
        found[name.strip().lower()] = value.strip().strip("\"'")
    return found


def pair(text, usual):
    found = re.findall(r"-?\d+(?:\.\d+)?", text or "")
    return (float(found[0]), float(found[1])) if len(found) >= 2 else usual


def off(value):
    return (value or "").lower() in ("f", "false", "0", "no", "off")


def fraction(value, usual=0.0):
    """0.5, 50% or 32768f as a part of one."""
    m = re.fullmatch(r"\s*(-?(?:\d+(?:\.\d*)?|\.\d+))\s*(f|%)?\s*", value or "")
    return float(m[1]) / {"f": 65536, "%": 100, None: 1}[m[2]] if m else usual


def colour(text, usual, base=None):
    text = (text or "").strip().lower()
    m = re.match(r"#([0-9a-f]{6}|[0-9a-f]{3})\b", text)
    if m:
        return rgb(m[1] if len(m[1]) == 6 else "".join(c * 2 for c in m[1]))
    word = re.match(r"[a-z]+", text)
    if word and word[0] == "fill" and base:
        m = re.search(r"(darken|lighten)\((\d+)\)", text)
        much = int(m[2]) / 255 if m else 1
        return tuple(c * much + (0 if m and m[1] == "darken" else 1 - much) for c in base)
    return rgb(USUAL_COLOURS[word[0]]) if word and word[0] in USUAL_COLOURS else usual


class Values:
    """The numbers of a shape: its adjustments (#0) and formulas (@0)."""

    def __init__(self, kind, el, size):
        said = [part.strip() for part in (el.get("adj") or "").split(",")]
        usual = [part.strip() for part in ((kind.get("adj") if kind is not None else "") or "").split(",")]
        self.adjust = [self.number(said[n] if n < len(said) and said[n] else usual[n] if n < len(usual) else "0") for n in range(max(len(said), len(usual), 8))]
        self.size, self.found = size, []
        source = child(el, "formulas")
        source = source if source is not None else child(kind, "formulas") if kind is not None else None
        for f in list(source)[:1000] if source is not None else ():
            self.found.append(self.formula((f.get("eqn") or "").lower().split()) if isinstance(f.tag, str) else 0)

    @staticmethod
    def number(text):
        try:
            value = float(text)
        except ValueError:
            return 0
        return value if abs(value) < 1e9 else 0

    def of(self, text):
        if text.startswith(("@", "#")) and text[1:].isdecimal():
            values, n = self.found if text[0] == "@" else self.adjust, int(text[1:4])
            return values[n] if n < len(values) else 0
        named = {"width": self.size[0], "height": self.size[1], "xcenter": self.size[0] / 2, "ycenter": self.size[1] / 2,
                 "pixelwidth": self.size[0], "pixelheight": self.size[1], "pixellinewidth": 1, "linedrawn": 1}
        return named[text] if text in named else self.number(text)

    def formula(self, parts):
        a, b, c = ([self.of(part) for part in parts[1:4]] + [0, 0, 0])[:3]

        def angle(value):
            return math.radians(value / 65536)
        try:
            found = {"val": lambda: a, "sum": lambda: a + b - c, "prod": lambda: a * b / c if c else 0, "mid": lambda: (a + b) / 2, "abs": lambda: abs(a),
                     "min": lambda: min(a, b), "max": lambda: max(a, b), "if": lambda: b if a > 0 else c, "sqrt": lambda: math.sqrt(max(a, 0)),
                     "mod": lambda: math.sqrt(a * a + b * b + c * c), "sin": lambda: a * math.sin(angle(b)), "cos": lambda: a * math.cos(angle(b)),
                     "tan": lambda: a * math.tan(angle(b)), "atan2": lambda: math.degrees(math.atan2(b, a)) * 65536,
                     "sinatan2": lambda: a * math.sin(math.atan2(c, b)), "cosatan2": lambda: a * math.cos(math.atan2(c, b)),
                     "sumangle": lambda: a + b * 65536 - c * 65536, "ellipse": lambda: c * math.sqrt(max(0, 1 - (a / b) ** 2)) if b else 0}[parts[0]]()
        except (KeyError, IndexError, OverflowError, ValueError):
            return 0
        return found if math.isfinite(found) and abs(found) < 1e12 else 0


def outlines(text, values):  # noqa: C901
    """[(Path, filled, its line drawn)] of the path of a shape, in its own units."""
    tokens = TOKEN.findall((text or "").lower())
    if len(tokens) > MAX_TOKENS:
        raise DrawingError(drawing.TOO_MUCH)
    found, path, filled, line = [], Path(), True, True
    here = (0.0, 0.0)
    place = 0

    def arguments():
        """The numbers after a command; an empty place between two commas is 0."""
        nonlocal place
        numbers, empty = [], True
        while place < len(tokens) and (tokens[place] == "," or not tokens[place][0].isalpha()):
            if tokens[place] == ",":
                if empty:
                    numbers.append(0)
                empty = True
            else:
                numbers.append(values.of(tokens[place]))
                empty = False
            place += 1
        if empty and numbers and tokens[place - 1] == ",":
            numbers.append(0)
        return numbers
    while place < len(tokens):
        command = tokens[place]
        place += 1
        if not command[0].isalpha():
            continue
        numbers = arguments()
        pairs = list(zip(numbers[::2], numbers[1::2]))
        x, y = here
        if command in ("m", "t"):
            for dx, dy in pairs[:1]:
                here = (dx, dy) if command == "m" else (x + dx, y + dy)
                path.move(*here)
        elif command in ("l", "r"):
            for a, b in pairs:
                here = (a, b) if command == "l" else (here[0] + a, here[1] + b)
                path.line(*here)
        elif command in ("c", "v"):
            for n in range(0, len(pairs) - 2, 3):
                x, y = here if command == "v" else (0, 0)
                three = [(x + a, y + b) for a, b in pairs[n:n + 3]]
                path.curve(*three[0], *three[1], *three[2])
                here = three[2]
        elif command in ("qx", "qy"):
            across = command == "qx"
            for a, b in pairs:
                x, y = here
                k = drawing.CURVE
                if across:
                    path.curve(x + (a - x) * k, y, a, b - (b - y) * k, a, b)
                else:
                    path.curve(x, y + (b - y) * k, a - (a - x) * k, b, a, b)
                here, across = (a, b), not across
        elif command == "qb":
            for n in range(len(pairs) - 1):
                (a, b), last = pairs[n], pairs[n + 1]
                end = last if n == len(pairs) - 2 else ((a + last[0]) / 2, (b + last[1]) / 2)
                x, y = here
                path.curve(x + (a - x) * 2 / 3, y + (b - y) * 2 / 3, end[0] + (a - end[0]) * 2 / 3, end[1] + (b - end[1]) * 2 / 3, *end)
                here = end
        elif command in ("ae", "al"):
            for n in range(0, len(numbers) - 5, 6):
                cx, cy, rx, ry, start, sweep = numbers[n:n + 6]
                if rx and ry:
                    a, b = -math.radians(start / 65536), -math.radians(max(-360, min(360, sweep / 65536)))
                    path.arc(cx, cy, abs(rx), abs(ry), a, b, join=command == "ae" and bool(path.steps))
                    here = path.steps[-1][-2:]
        elif command in ("at", "ar", "wa", "wr"):
            for n in range(0, len(numbers) - 7, 8):
                l, t, r, b, x1, y1, x2, y2 = numbers[n:n + 8]
                cx, cy, rx, ry = (l + r) / 2, (t + b) / 2, abs(r - l) / 2, abs(b - t) / 2
                if not rx or not ry:
                    continue
                start, end = (math.atan2((py - cy) / ry, (px - cx) / rx) for px, py in ((x1, y1), (x2, y2)))
                sweep = (end - start) % math.tau if command[0] == "w" else -((start - end) % math.tau)
                path.arc(cx, cy, rx, ry, start, sweep or math.tau, join=command in ("at", "wa") and bool(path.steps))
                here = path.steps[-1][-2:]
        elif command == "x":
            path.close()
        elif command == "nf":
            filled = False
        elif command == "ns":
            line = False
        elif command == "e":
            if path.steps:
                found.append((path, filled, line))
            path, filled, line = Path(), True, True
        elif command[0] == "x" and len(command) == 2:  # "xe" and the like
            path.close()
            place -= 1
            tokens[place] = command[1]
    if path.steps:
        found.append((path, filled, line))
    return found


class Old:
    """Draws the shapes on a page. picture(rid): the file data of a picture, or None."""

    def __init__(self, page, kinds, theme=None, picture=None, words=None):
        self.page, self.kinds, self.picture = page, kinds, picture or (lambda rid: None)
        self.words = words or Words(theme or Theme())
        self.said, self.count, self.kept = [], 0, {}  # as in office_shapes.Shapes

    def draw(self, el, box, scale=1, level=0):
        """Draw the shape or group el into the box. scale: how many points a unit of its lines has."""
        self.count += 1
        if self.count > MAX_SHAPES or level > MAX_LEVELS:
            raise DrawingError(drawing.TOO_MUCH)
        if self.count % 50 == 0:
            fb2_cancel.check()
        style = styled(el)
        if style.get("visibility") == "hidden":
            return
        x, y, w, h = box
        page = self.page
        page.save()
        flip = style.get("flip", "").lower()
        turn = turn_of(style)
        if flip or turn:
            cos, sin = math.cos(math.radians(turn)), math.sin(math.radians(turn))
            across, down = -1 if "x" in flip else 1, -1 if "y" in flip else 1
            cx, cy = x + w / 2, y + h / 2
            page.transform((cos * across, sin * across, -sin * down, cos * down, cx - cos * across * cx + sin * down * cy, cy - sin * across * cx - cos * down * cy))
        if name_of(el) == "group":
            size, start = pair(el.get("coordsize"), (1000, 1000)), pair(el.get("coordorigin"), (0, 0))
            if size[0] and size[1]:
                kx, ky = w / size[0], h / size[1]
                for part in el:
                    if name_of(part) in SHAPES or name_of(part) == "group":
                        place = self.place(part)
                        if place:
                            a, b, c, d = place
                            self.draw(part, (x + (a - start[0]) * kx, y + (b - start[1]) * ky, c * kx, d * ky), scale, level + 1)
        else:
            self.shape(el, box, style, flip)
        page.restore()

    @staticmethod
    def place(el):
        """The box of a part of a group, in the units of the group."""
        if name_of(el) == "line":
            (a, b), (c, d) = pair(el.get("from"), (0, 0)), pair(el.get("to"), (0, 0))
            return min(a, c), min(b, d), abs(c - a), abs(d - b)
        style = styled(el)

        def of(name):
            m = re.match(r"-?\d+(?:\.\d+)?", style.get(name, ""))
            return float(m[0]) if m else 0
        return of("left"), of("top"), max(0, of("width")), max(0, of("height"))

    def shape(self, el, box, style, flip):
        x, y, w, h = box
        page, name = self.page, name_of(el)
        kind = self.kinds.get((el.get("type") or "").lstrip("#"))
        look = [part for part in (el, kind) if part is not None]

        def said(key):
            return next((part.get(key) for part in look if part.get(key) is not None), None)

        def part(key):
            return next((child(source, key) for source in look if child(source, key) is not None), None)
        inside, line = part("fill"), part("stroke")
        fore = colour(said("fillcolor") or (inside.get("color") if inside is not None else None), (1, 1, 1))
        filled = not off(said("filled")) and not (inside is not None and off(inside.get("on"))) and name not in ("line", "arc", "curve")
        solid = max(0, min(1, fraction(inside.get("opacity"), 1))) if inside is not None else 1
        paint = fore
        if inside is not None and (inside.get("type") or "").startswith("gradient"):
            back = colour(inside.get("color2"), (1, 1, 1), fore)
            angle = math.radians(fraction(inside.get("angle")))
            dx, dy = abs(math.sin(angle)) * w / 2, abs(math.cos(angle)) * h / 2
            focus = fraction(inside.get("focus")) if inside.get("focus") else 0
            stops = [(0, back, 1), (abs(focus), fore, 1), (1, back, 1)] if 0 < abs(focus) < 1 else [(0, back, 1), (1, fore, 1)] if focus else [(0, fore, 1), (1, back, 1)]
            paint = drawing.Gradient((w / 2 - dx, h / 2 - dy, w / 2 + dx, h / 2 + dy), stops)
        pen = None
        if not off(said("stroked")) and not (line is not None and off(line.get("on"))):
            width = points(said("strokeweight") or (line.get("weight") if line is not None else "") or "0.75pt") or 0.75
            dashes = {"dash": (4, 3), "1 1": (1, 1), "3 1": (3, 1), "longdash": (8, 3), "dashdot": (4, 3, 1, 3), "longdashdot": (8, 3, 1, 3), "dot": (1, 3),
                      "shortdash": (3, 1), "shortdot": (1, 1)}.get((line.get("dashstyle") or "").lower() if line is not None else "", ())
            pen = Pen(colour(said("strokecolor") or (line.get("color") if line is not None else None), (0, 0, 0), fore), max(0.25, min(width, 100)),
                      dashes=tuple(d * width for d in dashes))
        image = child(el, "imagedata")
        letters = part("textpath")
        page.save()
        page.transform((1, 0, 0, 1, x, y))
        parts = [] if image is not None else self.outline(el, kind, name, w, h, said)
        if letters is not None and letters.get("string") is None:
            letters = child(el, "textpath")
        if letters is not None and letters.get("string"):
            self.big_letters(letters, w, h, paint if filled else None, pen, solid)
            parts = []
        for path, full, edge in parts:
            page.draw(path, paint if filled and full else None, pen if edge else None, even_odd=True, solid=solid)
            if line is not None and pen is not None and len(path.steps) > 1:
                self.ends(path, pen, line)
        if image is not None:
            self.photo(image, w, h)
            if pen is not None and said("stroked") and not off(said("stroked")):
                page.draw(shape_outlines.polygon((0, 0), (w, 0), (w, h), (0, h)), pen=pen)
        page.restore()
        body = child(el, "textbox", "txbxContent")
        drawn = "" if letters is None else (letters.get("string") or "")
        if body is not None and not (drawn and "".join(el.text or "" for el in body.iter("{*}t")).split() == drawn.split()):  # not the same words twice
            pars = self.words.of_word(body, (0, 0, 0))
            inset = (child(el, "textbox").get("inset") or "").split(",")
            edges = [points(inset[n]) if n < len(inset) and points(inset[n]) is not None else usual for n, usual in enumerate((7.2, 3.6, 7.2, 3.6))]
            block = Letters(pars, max(1, w - edges[0] - edges[2]))
            over = h - edges[1] - edges[3] - block.height
            anchor = style.get("v-text-anchor", "")
            top = y + edges[1] + (over / 2 if anchor.startswith("middle") else over if anchor.startswith("bottom") else 0)
            page.save()
            if flip:
                page.transform((-1 if "x" in flip else 1, 0, 0, -1 if "y" in flip else 1, 2 * x + w if "x" in flip else 0, 2 * y + h if "y" in flip else 0))
            block.draw(page, x + edges[0], top, max(1, w - edges[0] - edges[2]), self.said)
            page.restore()

    def outline(self, el, kind, name, w, h, said):
        if name == "rect" or name == "image":
            return [(shape_outlines.polygon((0, 0), (w, 0), (w, h), (0, h)), True, True)]
        if name == "roundrect":
            r = min(w, h) * max(0, min(0.5, fraction(el.get("arcsize"), 0.2)))
            return [(shape_outlines.rounded(w, h, (r,) * 4), True, True)]
        if name == "oval":
            return [(shape_outlines.oval(0, 0, w, h), True, True)]
        if name == "line":
            (a, b), (c, d) = pair(el.get("from"), (0, 0)), pair(el.get("to"), (1, 1))
            return [(shape_outlines.polygon((0 if a <= c else w, 0 if b <= d else h), (w if a <= c else 0, h if b <= d else 0), closed=False), False, True)]
        if name in ("polyline", "curve"):
            numbers = [points(part) or 0 for part in re.split(r"[\s,]+", el.get("points") or "")[:MAX_TOKENS] if part]
            pairs = list(zip(numbers[::2], numbers[1::2]))
            if not pairs:
                return []
            left, top = min(p[0] for p in pairs), min(p[1] for p in pairs)
            wide, high = max(p[0] for p in pairs) - left or 1, max(p[1] for p in pairs) - top or 1
            closed = pairs[0] == pairs[-1]
            return [(shape_outlines.polygon(*(((a - left) / wide * w, (b - top) / high * h) for a, b in pairs), closed=closed), closed, True)]
        if name == "arc":
            start, end = fraction(el.get("startangle"), 0), fraction(el.get("endangle"), 90)
            return [(shape_outlines.arc(w, h, start - 90, end - 90), False, True)]
        size = pair(said("coordsize"), (1000, 1000))
        start = pair(said("coordorigin"), (0, 0))
        text = said("path")
        if not text or not size[0] or not size[1]:
            return [(shape_outlines.polygon((0, 0), (w, 0), (w, h), (0, h)), True, True)] if child(el, "textpath") is None else []
        matrix = w / size[0], 0, 0, h / size[1], -start[0] * w / size[0], -start[1] * h / size[1]
        return [(path.moved(matrix), full, edge) for path, full, edge in outlines(text, Values(kind, el, size))]

    def ends(self, path, pen, line):
        from lxml import etree
        from office_shapes import Shapes
        ends = []
        for side in ("start", "end"):
            kind = (line.get(side + "arrow") or "none").lower()
            kind = {"block": "triangle", "classic": "stealth", "open": "arrow"}.get(kind, kind)
            sizes = {"narrow": "sm", "short": "sm", "wide": "lg", "long": "lg"}
            ends.append(None if kind == "none" else etree.Element("end", type=kind, w=sizes.get(line.get(side + "arrowwidth"), "med"),
                                                                  len=sizes.get(line.get(side + "arrowlength"), "med")))
        Shapes(self.page).arrow_heads(path, pen, ends)

    def big_letters(self, letters, w, h, paint, pen, solid=1):
        """WordArt: letters that fill the shape."""
        style = styled(letters)
        text = letters.get("string")[:1000]
        font = self.words.font(style.get("font-family", "").split(",")[0].strip("\"' ") or None, style.get("font-weight") in ("bold", "700"), style.get("font-style") == "italic")
        lines = [drawing.shaped(line) for line in text.split("\n")]
        wide = max(sum(map(font.width, line)) for line in lines) or 1
        face = font.main
        above, below = (max((font.face(char).height(char)[k] for char in line if not char.isspace()), default=1 - k) for k, line in enumerate(
            (lines[0], lines[-1])))
        pitch = face.ascent - face.descent
        high = max(0.1, pitch * (len(lines) - 1) + above + below)
        size = 100
        self.page.save()
        across, down = w / wide / size, h / high / size
        down = min(down, 4 * across)  # not stretched beyond recognition
        self.page.transform((across, 0, 0, down, 0, (h - down * high * size) / 2))
        if pen is not None:  # as wide as it is said, though the letters are stretched
            pen = Pen(pen.paint, pen.width / max(1e-6, across, down))
        if paint is None and pen is None:
            paint = 0, 0, 0
        for n, line in enumerate(lines):
            x = (wide - sum(map(font.width, line))) / 2
            for char in line:
                fill = paint if paint is None or isinstance(paint, tuple) else drawing.middle_colour(paint)[0]
                self.page.sign(font, char, size, (1, 0, 0, 1, x * size, (n * pitch + above) * size), fill, pen, solid)
                x += font.width(char)
        self.page.restore()
        self.said.append(" ".join(text.split()))

    def photo(self, image, w, h):
        rid = image.get("{%s}id" % R) or image.get("{urn:schemas-microsoft-com:office:office}relid")
        crop = tuple(fraction(image.get("crop" + side)) for side in ("left", "top", "right", "bottom"))
        found = sharp_picture(self.kept.setdefault((rid, crop), []), self.page, lambda: self.picture(rid), crop, (0, 0, w, h)) if rid else None
        if found is not None and w and h:
            self.page.picture(found, (w, 0, 0, h, 0, 0))


def size_of(el):
    """(width, height) in points of a shape or group that stands on the page, or None."""
    if name_of(el) == "line":
        ends = [[points(part) or 0 for part in (el.get(name) or "").split(",")[:2]] for name in ("from", "to")]
        return (abs(ends[1][0] - ends[0][0]), abs(ends[1][1] - ends[0][1])) if all(len(end) == 2 for end in ends) else None
    style = styled(el)
    width, height = points(style.get("width")), points(style.get("height"))
    if name_of(el) in ("polyline", "curve") and not (width and height):
        numbers = [points(part) or 0 for part in re.split(r"[\s,]+", el.get("points") or "")[:MAX_TOKENS] if part]
        if len(numbers) >= 4:
            return max(numbers[::2]) - min(numbers[::2]), max(numbers[1::2]) - min(numbers[1::2])
    return (width, height) if width and height else None


def page_box(el):
    """(left, top, width, height) in points of a shape that hangs on a paragraph, or None."""
    style = styled(el)
    if style.get("position") != "absolute" or style.get("mso-position-horizontal-relative", "text") not in ("text", "char") or \
            style.get("mso-position-vertical-relative", "text") not in ("text", "line") or style.get("mso-position-horizontal", "absolute") != "absolute":
        return None
    if name_of(el) == "line":
        ends = [[points(part) or 0 for part in (el.get(name) or "").split(",")[:2]] for name in ("from", "to")]
        if not all(len(end) == 2 for end in ends):
            return None
        return min(ends[0][0], ends[1][0]), min(ends[0][1], ends[1][1]), abs(ends[1][0] - ends[0][0]), abs(ends[1][1] - ends[0][1])
    found = [points(style.get(name) or style.get(other) or "0") for name, other in (("margin-left", "left"), ("margin-top", "top"), ("width", ""), ("height", ""))]
    return tuple(found) if None not in found else None


def turned_size(el, size):
    """The room that the shape el with this size takes on the page when it is turned."""
    turn = math.radians(turn_of(styled(el)))
    cos, sin = abs(math.cos(turn)), abs(math.sin(turn))
    return size[0] * cos + size[1] * sin, size[0] * sin + size[1] * cos


def turn_of(style):
    """How far a shape with this style is turned, in degrees."""
    turn = style.get("rotation", "")
    return fraction(turn[:-2]) / 65536 if turn.endswith("fd") else fraction(turn)


def word_art(words, size, turn=0, font=None, fill=None, solid=1, line=None, bold=False, italic=False):
    """The drawing.Drawn of old WordArt: words that fill the size (width, height) in points. fill, line: colours such as
    "#c0c0c0", or None for none. solid: 1 for letters that nothing shines through."""
    from lxml import etree
    el = etree.Element("{%s}shape" % V, filled="t" if fill else "f", fillcolor=fill or "", stroked="t" if line else "f", strokecolor=line or "",
                       style=f"width:{size[0]:g}pt;height:{size[1]:g}pt;rotation:{turn:g}")
    etree.SubElement(el, "{%s}fill" % V, opacity=f"{solid:.4f}")
    look = "font-family:'" + re.sub(r"['\";:]", "", font or "") + "'" + ";font-weight:bold" * bold + ";font-style:italic" * italic
    etree.SubElement(el, "{%s}textpath" % V, string=words, style=look)
    return draw_old(el, {})


def draw_old(el, kinds, theme=None, picture=None, words=None):
    """The drawing.Drawn of the shape or group el. kinds: the <v:shapetype> elements by their names."""
    size = size_of(el)
    if not size or not max(size) or max(size) > 5000:
        raise DrawingError(drawing.DRAWN)
    edge = 2
    room = turned_size(el, size) if child(el, "textpath") is not None else size
    page = Page(max(room[0], 1) + 2 * edge, max(room[1], 1) + 2 * edge)
    page.stretches = True
    page.transform((1, 0, 0, 1, edge + (room[0] - size[0]) / 2, edge + (room[1] - size[1]) / 2))
    old = Old(page, kinds, theme, picture, words)
    old.draw(el, (0, 0, *size))
    if not page.shared.parts:
        raise DrawingError(drawing.DRAWN)
    return drawing.finish(page, " ".join(" ".join(old.said).split())[:2000])
