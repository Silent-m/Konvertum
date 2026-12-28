"""Reads SVG drawings and draws them on a Page (see drawing).

Kept are outlines, basic shapes, text (also along a line), style sheets, colours that pass into each other, patterns, cut-outs,
masks, arrow heads, pictures and parts that are used several times. Not kept are effects such as blurred
shadows (the thing itself is drawn without them), animations and scripts. Nothing is fetched from the internet.
"""
import base64
import binascii
import functools
import math
import re
from urllib.parse import unquote

from lxml import etree

import drawing
import fb2_cancel
from drawing import SAME, DrawingError, Font, Gradient, Page, Path, Pen, Tiles, at, inverse, scale_of, shaped, times
from zip_limits import check_elements

SVG = "http://www.w3.org/2000/svg"
XLINK = "http://www.w3.org/1999/xlink"
XHTML = "http://www.w3.org/1999/xhtml"
MAX_DEPTH = 60  # groups inside each other
MAX_INSIDE = 3  # SVG pictures inside each other
MAX_RULES = 5000
MAX_SELECTIONS = 3_000_000  # how often a rule of a style sheet is compared with an element
MAX_NUMBER = 64  # signs of a number with its unit
MAX_VALUE = 4000  # signs of the value of a property, except an outline
MAX_SELECTOR = 500  # signs
NUMBER = r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?"
NUMBERS = re.compile(NUMBER)
LENGTH = re.compile(rf"\s*({NUMBER})\s*(%|[a-zA-Z]{{1,4}})?\s*$")
UNITS = {"px": 1, "pt": 4 / 3, "pc": 16, "in": 96, "cm": 96 / 2.54, "mm": 96 / 25.4, "q": 96 / 101.6}
FONT_SIZES = {"xx-small": 9, "x-small": 10, "small": 13, "medium": 16, "large": 18, "x-large": 24, "xx-large": 32}
PASSED_ON = {  # what an element takes from the one around it
    "color": "black", "fill": "black", "fill-opacity": "1", "fill-rule": "nonzero", "stroke": "none", "stroke-width": "1",
    "stroke-opacity": "1", "stroke-linecap": "butt", "stroke-linejoin": "miter", "stroke-miterlimit": "4", "stroke-dasharray": "none",
    "stroke-dashoffset": "0", "font-family": "", "font-size": "16", "font-weight": "400", "font-style": "normal",
    "text-anchor": "start", "letter-spacing": "0", "word-spacing": "0", "visibility": "visible", "clip-rule": "nonzero",
    "marker-start": "none", "marker-mid": "none", "marker-end": "none", "paint-order": "normal", "white-space": "normal",
    "writing-mode": "horizontal-tb", "text-align": "start", "line-height": "normal", "direction": "ltr", "font-variant": "normal",
}
OWN = {"opacity": "1", "clip-path": "none", "mask": "none", "display": "inline", "stop-color": "black", "stop-opacity": "1",
       "text-decoration": "none", "baseline-shift": "baseline", "dominant-baseline": "auto", "transform": None, "overflow": None, "x": None,
       "y": None, "width": None, "height": None, "rx": None, "ry": None, "cx": None, "cy": None, "r": None, "d": None,
       "transform-origin": None, "mix-blend-mode": None, "filter": None, "mask-type": None, "alignment-baseline": None, "background-color": None, "font": None, "marker": None}
SHAPES = {"path", "rect", "circle", "ellipse", "line", "polyline", "polygon"}
UNSEEN = {"defs", "symbol", "clipPath", "mask", "marker", "pattern", "linearGradient", "radialGradient", "filter", "style",
          "script", "title", "desc", "metadata", "font", "cursor", "view", "animate", "animateTransform", "set"}


def tag(el):
    """The name of an SVG element; "" for anything else."""
    if not isinstance(el.tag, str):
        return ""
    space, _, name = el.tag.rpartition("}")
    return name if space in ("{" + SVG, "") else ""


def link(el):
    return (el.get("href") or el.get("{%s}href" % XLINK) or "").strip()


def size_of(value, whole=0, em=16):
    """A length in the units of the drawing, or None. whole: what % is a part of."""
    m = LENGTH.match(value) if value and len(value) <= MAX_NUMBER else None
    if not m:
        return None
    found, unit = float(m[1]), (m[2] or "px").lower()
    if not math.isfinite(found):
        return None
    if unit == "%":
        return found * whole / 100
    if unit in ("em", "rem"):
        return found * em
    if unit in ("ex", "ch"):
        return found * em / 2
    return found * UNITS[unit] if unit in UNITS else None


def part_of_one(value, usual=1.0):
    """A number from 0 to 1, or a percentage of it."""
    m = LENGTH.match(value) if value and len(value) <= MAX_NUMBER else None
    if not m or m[2] not in (None, "%"):
        return usual
    return max(0.0, min(1.0, float(m[1]) / (100 if m[2] else 1)))


def colour(value):
    """(the colour as three numbers from 0 to 1, how solid it is), or None."""
    value = (value or "").strip().lower().partition(" icc-color")[0]
    if len(value) > 300:
        return None
    if value == "transparent":
        return (0, 0, 0), 0
    m = re.fullmatch(r"(rgb|hsl)a?\(([^)]*)\)", value)
    try:
        if m:
            parts = [p for p in re.split(r"[\s,/]+", m[2].strip()) if p]
            solid = part_of_one(parts[3]) if len(parts) > 3 else 1
            if m[1] == "rgb":
                found = [float(p.rstrip("%")) / (100 if p.endswith("%") else 255) for p in parts[:3]]
            else:
                import colorsys
                h, s, l = float(parts[0].removesuffix("deg")) / 360, *(float(p.rstrip("%")) / 100 for p in parts[1:3])  # noqa: E741
                found = colorsys.hls_to_rgb(h % 1, max(0, min(1, l)), max(0, min(1, s)))
            return (tuple(max(0.0, min(1.0, p)) for p in found), solid) if len(found) == 3 else None
        from PIL import ImageColor
        found = ImageColor.getrgb(value)
    except (ValueError, IndexError, OverflowError):
        return None
    return tuple(p / 255 for p in found[:3]), found[3] / 255 if len(found) > 3 else 1


def matrix_of(text):
    """The matrix of a transform attribute."""
    found = SAME
    for part in (text or "").split(")", 200)[:-1]:  # name(numbers), one after another
        before, _, inside = part.partition("(")
        before = before.rstrip()
        start = len(before)
        while start and before[start - 1].isascii() and before[start - 1].isalpha():
            start -= 1
        name = before[start:]
        v = [float(n) for n in NUMBERS.findall(re.sub(r"(?<=\d)(px|deg)", "", inside))]
        if not v:
            continue
        if name == "matrix" and len(v) == 6:
            step = tuple(v)
        elif name == "translate":
            step = 1, 0, 0, 1, v[0], v[1] if len(v) > 1 else 0
        elif name in ("translateX", "translateY"):
            step = 1, 0, 0, 1, v[0] if name[-1] == "X" else 0, v[0] if name[-1] == "Y" else 0
        elif name == "scale":
            step = v[0], 0, 0, v[1] if len(v) > 1 else v[0], 0, 0
        elif name in ("scaleX", "scaleY"):
            step = v[0] if name[-1] == "X" else 1, 0, 0, v[0] if name[-1] == "Y" else 1, 0, 0
        elif name == "rotate":
            cos, sin = math.cos(math.radians(v[0])), math.sin(math.radians(v[0]))
            step = cos, sin, -sin, cos, 0, 0
            if len(v) >= 3:
                step = times(times((1, 0, 0, 1, -v[1], -v[2]), step), (1, 0, 0, 1, v[1], v[2]))
        elif name == "skewX":
            step = 1, 0, math.tan(math.radians(v[0])), 1, 0, 0
        elif name == "skewY":
            step = 1, math.tan(math.radians(v[0])), 0, 1, 0, 0
        else:
            continue
        found = times(step, found)
    return found


# ---------- outlines ----------
def outline(text):
    """The Path of the d attribute text."""
    return Path(short_outline(text) if text and len(text) < 3000 else read_outline(text).steps)


@functools.lru_cache(maxsize=1000)
def short_outline(text):
    """The steps of a short outline: the letters of formulas come back in one drawing after another."""
    return tuple(read_outline(text).steps)


def read_outline(text):
    """The Path of the d attribute; what comes after a mistake in it is left out, as browsers do."""
    path = Path()
    if not text or text.strip() == "none":
        return path
    place, length = 0, len(text)
    skip = re.compile(r"[\s,]*")
    x = y = left = top = 0.0
    last, handle = "", (0.0, 0.0)
    command = ""

    def read(flag=False):
        nonlocal place
        place = skip.match(text, place).end()
        if flag:
            if text[place:place + 1] not in ("0", "1"):
                raise ValueError
            place += 1
            return text[place - 1] == "1"
        m = NUMBERS.match(text, place)
        if not m:
            raise ValueError
        place = m.end()
        return float(m[0])
    try:
        while True:
            place = skip.match(text, place).end()
            if place >= length:
                break
            if text[place].isalpha():
                command = text[place]
                place += 1
                if not path.steps and command not in "Mm":
                    raise ValueError
            elif command in ("", "Z", "z"):
                raise ValueError
            kind, own = command.upper(), command.islower()
            dx, dy = (x, y) if own else (0, 0)
            if kind == "Z":
                path.close()
                x, y = left, top
            elif kind == "M":
                x, y = read() + dx, read() + dy
                left, top = x, y
                path.move(x, y)
                command = "l" if own else "L"
            elif kind in "LHV" and last == "Z" or kind in "CSQTA" and last == "Z":
                path.move(x, y)
            if kind == "L":
                x, y = read() + dx, read() + dy
                path.line(x, y)
            elif kind == "H":
                x = read() + dx
                path.line(x, y)
            elif kind == "V":
                y = read() + dy
                path.line(x, y)
            elif kind in "CS":
                if kind == "C":
                    x1, y1 = read() + dx, read() + dy
                else:
                    x1, y1 = (2 * x - handle[0], 2 * y - handle[1]) if last in ("C", "S") else (x, y)
                x2, y2, x, y = read() + dx, read() + dy, read() + dx, read() + dy
                path.curve(x1, y1, x2, y2, x, y)
                handle = x2, y2
            elif kind in "QT":
                if kind == "Q":
                    handle = read() + dx, read() + dy
                else:
                    handle = (2 * x - handle[0], 2 * y - handle[1]) if last in ("Q", "T") else (x, y)
                to_x, to_y = read() + dx, read() + dy
                quadratic(path, x, y, *handle, to_x, to_y)
                x, y = to_x, to_y
            elif kind == "A":
                rx, ry, turned = read(), read(), read()
                large, sweep = read(True), read(True)
                to_x, to_y = read() + dx, read() + dy
                arc(path, x, y, rx, ry, turned, large, sweep, to_x, to_y)
                x, y = to_x, to_y
            elif kind not in "ZMLHV":
                raise ValueError
            last = kind
            if len(path.steps) > drawing.MAX_PARTS:
                raise DrawingError(drawing.TOO_MUCH)
    except ValueError:
        pass
    return path


def quadratic(path, x, y, hx, hy, to_x, to_y):
    path.curve(x + 2 / 3 * (hx - x), y + 2 / 3 * (hy - y), to_x + 2 / 3 * (hx - to_x), to_y + 2 / 3 * (hy - to_y), to_x, to_y)


def arc(path, x, y, rx, ry, turned, large, sweep, to_x, to_y):
    """The part of an ellipse from x, y to to_x, to_y (the way of counting is that of the SVG standard, appendix B.2.4)."""
    rx, ry = abs(rx), abs(ry)
    if (x, y) == (to_x, to_y):
        return
    if not rx or not ry:
        path.line(to_x, to_y)
        return
    turned = math.radians(turned % 360)
    cos, sin = math.cos(turned), math.sin(turned)
    mx, my = (x - to_x) / 2, (y - to_y) / 2
    a, b = cos * mx + sin * my, -sin * mx + cos * my
    small = (a / rx) ** 2 + (b / ry) ** 2
    if small > 1:
        rx, ry = rx * math.sqrt(small), ry * math.sqrt(small)
    below = (rx * b) ** 2 + (ry * a) ** 2
    root = math.sqrt(max(0, (rx * ry) ** 2 / below - 1)) if below else 0
    root = -root if large == sweep else root
    cx, cy = root * rx * b / ry, -root * ry * a / rx
    start = math.atan2((b - cy) / ry, (a - cx) / rx)
    around = (math.atan2((-b - cy) / ry, (-a - cx) / rx) - start) % math.tau
    if not sweep:
        around -= math.tau
    path.arc(cos * cx - sin * cy + (x + to_x) / 2, sin * cx + cos * cy + (y + to_y) / 2, rx, ry, start, around, turned, join=True)


# ---------- style sheets ----------
class Rules:
    """The style sheets of a drawing."""
    PART = re.compile(r"([\w-]+|\*)|#([\w-]+)|\.([\w-]+)|\[\s*([\w:-]+)\s*(?:([~|^$*]?=)\s*[\"']?([^\"'\]]*)[\"']?\s*)?\]|(:first-child)")

    BRACE = re.compile(r"[{}]")

    def __init__(self):
        self.rules = []  # (weight, number, [(how it follows, [test])], {property: value})
        self.by_test = {}  # a test that an element must pass, of its id, class or name if there is one -> the rules
        self.compared = 0

    def add(self, text):
        text = without_comments(text[:drawing.MAX_DATA // 16]).replace("<!--", " ").replace("-->", " ")
        place = 0
        while len(self.rules) < MAX_RULES:
            start = text.find("{", place)
            if start < 0:
                break
            selectors = text[place:start]
            if "@" in selectors:  # @import and the like end with ";"
                selectors = selectors.rpartition(";")[2]
            if selectors.lstrip().startswith("@"):  # @media, @font-face and the like: all of it is passed over
                depth, place = 1, len(text)
                for m in self.BRACE.finditer(text, start + 1):
                    depth += 1 if m[0] == "{" else -1
                    if not depth:
                        place = m.end()
                        break
                continue
            end = text.find("}", start)
            if end < 0:
                break
            place = end + 1
            last = text.rfind("{", start, end)
            if last > start:  # a brace too many: the rule begins after it
                selectors, start = text[start + 1:last].rpartition("{")[2], last
            looks = declarations(text[start + 1:end])
            for selector in selectors.split(",", MAX_RULES)[:MAX_RULES] if looks else ():
                selector = selector.strip()
                found = self.read(selector) if len(selector) <= MAX_SELECTOR else None
                if found and len(self.rules) < MAX_RULES:
                    rule = found[0], len(self.rules), found[1], looks
                    self.rules.append(rule)
                    tests = found[1][-1][1]
                    first = next((test for kind in ("id", "class", "tag") for test in tests if test[0] == kind and test[1] != "*"), None)
                    self.by_test.setdefault(first, []).append(rule)

    def read(self, selector):
        """(weight, steps) of a selector, or None for one that is not known."""
        steps, weight = [], [0, 0, 0]
        for joint, part in re.findall(r"(^|\s*>\s*|\s*\+\s*|\s+)((?:[^\s>+\[]|\[[^\]]*\])+)", selector):
            tests, place = [], 0
            while place < len(part):
                m = self.PART.match(part, place)
                if not m:
                    return None
                place = m.end()
                if m[1]:
                    weight[2] += m[1] != "*"
                    tests.append(("tag", m[1]))
                elif m[2]:
                    weight[0] += 1
                    tests.append(("id", m[2]))
                elif m[7]:
                    weight[1] += 1
                    tests.append(("first", ""))
                else:
                    weight[1] += 1
                    tests.append(("class", m[3]) if m[3] else ("attribute", m[4], m[5], m[6]))
            steps.append((joint.strip(), tests))
        return (tuple(weight), steps) if steps else None

    def looks(self, el):
        """The properties that the style sheets give the element; those marked as important come in a second dictionary."""
        tests = [None, ("tag", el.tag.rpartition("}")[2]), ("id", el.get("id")), *(("class", name) for name in set((el.get("class") or "").split()))]
        found = [rule for test in tests for rule in self.by_test.get(test, ()) if self.fits(el, rule[2])]
        usual, strong = {}, {}
        for _, _, _, looks in sorted(found, key=lambda rule: rule[:2]):
            for name, (value, important) in looks.items():
                (strong if important else usual)[name] = value
        return usual, strong

    def fits(self, el, steps):
        self.compared += 1
        if self.compared > MAX_SELECTIONS:
            raise DrawingError(drawing.TOO_MUCH)
        if not self.one(el, steps[-1][1]):
            return False
        joint = steps[-1][0]
        for n in range(len(steps) - 2, -1, -1):
            if joint == "+":
                el = el.getprevious()
            else:
                el = el.getparent()
                while joint == "" and el is not None and not self.one(el, steps[n][1]):
                    el = el.getparent()
            if el is None or not self.one(el, steps[n][1]):
                return False
            joint = steps[n][0]
        return True

    @staticmethod
    def one(el, tests):
        for kind, value, *more in tests:
            if kind == "tag":
                good = value == "*" or isinstance(el.tag, str) and el.tag.rpartition("}")[2] == value
            elif kind == "id":
                good = el.get("id") == value
            elif kind == "class":
                good = value in (el.get("class") or "").split()
            elif kind == "first":
                good = el.getprevious() is None
            else:
                there, sign, wanted = el.get(value), *more
                good = there is not None and (
                    not sign or sign == "=" and there == wanted or sign == "~=" and wanted in there.split()
                    or sign == "|=" and (there == wanted or there.startswith(wanted + "-"))
                    or bool(wanted) and (sign == "^=" and there.startswith(wanted) or sign == "$=" and there.endswith(wanted)
                                         or sign == "*=" and wanted in there))
            if not good:
                return False
        return True


def without_comments(text):
    """The text of a style sheet without its comments; one that has no end goes on to the end of the text."""
    if "/*" not in text:
        return text
    found, place = [], 0
    while True:
        start = text.find("/*", place)
        end = text.find("*/", start + 2) if start >= 0 else -1
        if end < 0:
            found.append(text[place:] if start < 0 else text[place:start])
            return " ".join(found)
        found.append(text[place:start])
        place = end + 2


SEPARATE = re.compile(r"[;()]")


def separate(text):
    """The declarations of a style: they end with ";", but not with one in brackets, as in the address of a picture."""
    if "(" not in text:
        return text.split(";")
    found, depth, start = [], 0, 0
    for m in SEPARATE.finditer(text):
        if m[0] == "(":
            depth += 1
        elif m[0] == ")":
            depth = max(0, depth - 1)
        elif not depth:
            found.append(text[start:m.start()])
            start = m.end()
    found.append(text[start:])
    return found


def declarations(text):
    """{property: (value, important)} of a style attribute or a rule."""
    found = {}
    for part in separate(without_comments(text or "")):
        name, colon, value = part.partition(":")
        name, value = name.strip().lower(), value.strip()
        if colon and name in PASSED_ON or name in OWN:
            important = value.lower().endswith("important") and "!" in value
            found[name] = value.rpartition("!")[0].strip() if important else value, important
            if name == "font" and len(value) <= 300:
                m = re.match(r"(.*?)([\d.]+(?:px|pt|em|%)?|\w+-?small|medium|\w*-?large)(?:/\S+)?\s+(.+)$", value)
                if m:
                    found["font-size"], found["font-family"] = (m[2], important), (m[3], important)
                    for word in m[1].split():
                        name = "font-style" if word in ("italic", "oblique") else "font-weight" if word[:4] in ("bold", "ligh") or \
                            word.isdigit() else None
                        if name:
                            found[name] = word, important
            elif name == "marker":
                for end in ("start", "mid", "end"):
                    found["marker-" + end] = value, important
    return found


class Look(dict):
    """The properties of an element. size: that of its letters; em lengths are counted in it."""
    size = 16.0
    clipping = False  # it only says where something else is seen: everything is white, and there are no lines

    def length(self, name, whole=0):
        return size_of(self.get(name), whole, self.size) or 0


# ---------- the drawing ----------
def parse(data):
    """The root element of the SVG file data. Only names that the file itself explains are put in; nothing is fetched."""
    check_elements(data, "The drawing")
    parser = etree.XMLParser(resolve_entities="internal", no_network=True, load_dtd=False, huge_tree=False, recover=True,
                             remove_comments=True, remove_pis=True)
    try:
        root = etree.fromstring(data, parser)
    except (etree.XMLSyntaxError, ValueError):
        root = None
    if root is None:
        raise DrawingError(drawing.DRAWN)
    if tag(root) != "svg":  # around it stands something else
        root = next((el for el in root.iter() if tag(el) == "svg"), None)
        if root is None:
            raise DrawingError(drawing.DRAWN)
    return root


def read(data, load=None, inside=0):
    """(the Page with the drawing, its text) for the SVG file data; load: see drawing.draw."""
    reader = Reader(parse(data), load, inside)
    return reader.page(), reader.words()


def box_numbers(el, name="viewBox"):
    """The four numbers of a viewBox, or None."""
    found = [float(n) for n in NUMBERS.findall(el.get(name) or "")]
    return found if len(found) == 4 and found[2] > 0 and found[3] > 0 and all(map(math.isfinite, found)) else None


def natural_size(root):
    """(width, height) of the drawing in its own units, 96 to the inch."""
    view = box_numbers(root)
    style = declarations(root.get("style"))
    found = []
    for name in ("width", "height"):
        value = style[name][0] if name in style else root.get(name) or ""
        found.append(None if "%" in value else size_of(value))
    width, height = (value if value and value > 0 else None for value in found)
    if view:
        if width and not height:
            height = width * view[3] / view[2]
        elif height and not width:
            width = height * view[2] / view[3]
        elif not width:
            width, height = view[2], view[3]
    return width, height


def fitted(el, view, x, y, width, height):
    """The matrix that puts the box view into the place x, y, width, height, as preserveAspectRatio says."""
    how = (el.get("preserveAspectRatio") or "xMidYMid meet").replace("defer", "").split() or ["xMidYMid"]
    across, down = width / view[2], height / view[3]
    if how[0] != "none":
        across = down = max(across, down) if "slice" in how[1:] else min(across, down)
        x += (width - view[2] * across) * {"xMin": 0, "xMax": 1}.get(how[0][:4], 0.5)
        y += (height - view[3] * down) * {"YMin": 0, "YMax": 1}.get(how[0][4:], 0.5)
    return across, 0, 0, down, x - view[0] * across, y - view[1] * down


class Reader:
    def __init__(self, root, load, inside=0):
        self.root, self.load, self.inside = root, load, inside
        self.rules = Rules()
        self.ids = {}
        for el in root.iter():
            if el.get("id"):
                self.ids.setdefault(el.get("id"), el)
            if tag(el) == "style" and el.text and "css" in (el.get("type") or "css"):
                self.rules.add("".join(el.itertext()))
        self.using = []  # elements being drawn that others lead to: they must not lead back to themselves
        self.pictures = {}
        self.context = {}  # the paints of the line whose arrow head is being drawn
        self.view = (100.0, 100.0)
        self.depth = 0
        self.usual = Look({name: value for name, value in {**PASSED_ON, **OWN}.items()})

    def words(self):
        """What the drawing says of itself, or else the words in it."""
        for name in ("title", "desc"):
            for el in self.root:
                if tag(el) == name and "".join(el.itertext()).strip():
                    return " ".join("".join(el.itertext()).split())[:2000]
        found, count = [], 0
        for el in self.root.iter():
            text = " ".join("".join(el.itertext()).split()) if tag(el) == "text" else ""
            if text:
                found.append(text)
                count += len(text)
                if count > 2000:
                    break
        return " ".join(found)[:2000]

    def page(self):
        width, height = natural_size(self.root)
        if not width or not height:  # neither a size nor a box: as large as what it shows
            self.view = 300.0, 150.0
            box = self.extent()
            if box is None:
                raise DrawingError(drawing.DRAWN)
            width, height = width or max(box[2], 1), height or max(box[3], 1)
        page = Page(width * 0.75, height * 0.75)
        page.stretches = (self.root.get("preserveAspectRatio") or "").strip().startswith("none") or box_numbers(self.root) is None
        page.transform((0.75, 0, 0, 0.75, 0, 0))
        self.root.attrib.pop("transform", None) if self.inside else None
        self.svg(page, self.root, self.usual, (0, 0, width, height))
        if not page.shared.parts:
            raise DrawingError(drawing.DRAWN)
        return page

    def extent(self):
        """The box of the whole drawing, in its own units."""
        found = None
        look = self.look(self.root, self.usual)
        for el in self.root:
            found = around(found, self.box(el, look))
        return found

    # ---------- looks ----------
    def own_look(self, el):
        """The properties of an element that something else leads to, such as a gradient: it takes over those of the
        elements around it, not of what leads to it."""
        look = self.usual
        for part in [*reversed(list(el.iterancestors())), el][-MAX_DEPTH:]:
            look = self.look(part, look)
        return look

    def look(self, el, parent):
        """The properties of the element, which stands in one with the properties parent."""
        look = Look(parent)
        look.size, look.clipping = parent.size, parent.clipping
        for name, value in OWN.items():
            look[name] = value
        given = {name: el.get(name) for name in el.attrib if name in PASSED_ON or name in OWN}
        usual, strong = self.rules.looks(el) if self.rules.rules else ({}, {})
        given.update(usual)
        for name, (value, important) in declarations(el.get("style")).items():
            (strong if important and name not in strong else given)[name] = value
        given.update(strong)
        for name, value in given.items():
            value = value.strip()
            if len(value) > MAX_VALUE and name != "d":
                continue
            if name in ("fill", "stroke") and not self.is_paint(value):
                continue  # a mistake, which browsers pass over
            if value == "inherit":
                value = parent.get(name, value)
            elif value in ("initial", "unset"):
                value = {**PASSED_ON, **OWN}[name]
            look[name] = value
        if "font-size" in given:
            value = look["font-size"]
            size = FONT_SIZES.get(value) or (parent.size / 1.2 if value == "smaller" else parent.size * 1.2 if value == "larger" else
                                             size_of(value, parent.size, parent.size))
            look.size = max(0, size if size is not None else parent.size)
        if look["color"].lower() == "currentcolor":
            look["color"] = parent["color"]
        if look.clipping:
            look.update({"fill": "white", "stroke": "none", "fill-opacity": "1", "opacity": "1", "fill-rule": look["clip-rule"],
                         "mask": "none", "filter": None, "marker-start": "none", "marker-mid": "none", "marker-end": "none"})
        weight = given.get("font-weight")
        if weight in ("bolder", "lighter"):
            look["font-weight"] = "700" if weight == "bolder" else "400"
        return look

    @staticmethod
    def is_paint(value):
        value = value.lower()
        return value.startswith("url(") or value in ("none", "currentcolor", "context-fill", "context-stroke", "inherit", "initial",
                                                     "unset") or colour(value) is not None

    def paint(self, look, name, box, page):
        """The paint for "fill" or "stroke" and how solid it is; (None, 0) for none."""
        value = (look[name] or "none").strip()
        solid = part_of_one(look[name + "-opacity"])
        if value in ("context-fill", "context-stroke"):
            found, more = self.context.get(value, (None, 0))
            return found, solid * more
        m = re.match(r"url\(\s*[\"']?#([^\"')\s]+)[\"']?\s*\)\s*(.*)$", value)
        if m:
            server = self.ids.get(m[1])
            found = self.server(server, look, box, page) if server is not None else None
            if found == "none" and not m[2]:
                return None, 0
            if found == "none":
                found = None
            if found is not None:
                return found if isinstance(found, tuple) and len(found) == 2 else (found, solid)
            value = m[2] or ("none" if server is None else "none")
        if value.lower() in ("none", ""):
            return None, 0
        found = colour(look["color"] if value.lower() == "currentcolor" else value)
        return (found[0], solid * found[1]) if found else (None, 0)

    def chain(self, el):
        """The element and those that it leads to for what it does not say itself."""
        found = []
        while el is not None and el not in found and len(found) < 20:
            found.append(el)
            el = self.ids.get(link(el)[1:]) if link(el).startswith("#") else None
        return found

    def server(self, el, look, box, page):
        """The Gradient or Tiles of the element; "none" if nothing is to be painted; None if it cannot be used."""
        kind = tag(el)
        chain = [part for part in self.chain(el) if tag(part) in (("pattern",) if kind == "pattern" else
                                                                  ("linearGradient", "radialGradient"))]

        def said(name):
            return next((part.get(name) for part in chain if part.get(name) is not None and (tag(part) == kind or len(name) > 2)), None)
        if not chain:
            return None
        if kind == "pattern":
            return self.pattern(el, chain, said, look, box)
        stops = next(([s for s in part if tag(s) == "stop"] for part in chain if any(tag(s) == "stop" for s in part)), [])
        found, last = [], 0.0
        for stop in stops[:1000]:
            its = self.own_look(stop)
            shade = colour(its["color"] if its["stop-color"].lower() == "currentcolor" else its["stop-color"]) or ((0, 0, 0), 1)
            last = max(last, part_of_one(stop.get("offset"), 0.0))
            found.append((last, shade[0], shade[1] * part_of_one(its["stop-opacity"])))
        if not found:
            return "none"
        if len(found) == 1:
            return found[0][1], found[0][2] * part_of_one(look["fill-opacity"])
        own_box = said("gradientUnits") != "userSpaceOnUse"
        matrix = matrix_of(said("gradientTransform"))
        if own_box:
            if box is None or box[2] - box[0] <= 0 or box[3] - box[1] <= 0:
                return found[-1][1], found[-1][2]
            matrix = times(matrix, (box[2] - box[0], 0, 0, box[3] - box[1], box[0], box[1]))
        width, height = (1, 1) if own_box else self.view

        def place(name, usual, whole):
            value = size_of(said(name), whole, look.size)
            return value if value is not None else size_of(usual, whole)
        if kind == "linearGradient":
            points = place("x1", "0%", width), place("y1", "0%", height), place("x2", "100%", width), place("y2", "0%", height)
            if points[:2] == points[2:]:
                return found[-1][1], found[-1][2]
        else:
            both = math.hypot(width, height) / math.sqrt(2)
            cx, cy, r = place("cx", "50%", width), place("cy", "50%", height), place("r", "50%", both)
            if r <= 0:
                return found[-1][1], found[-1][2]
            fx, fy = place("fx", str(cx), width), place("fy", str(cy), height)
            away = math.hypot(fx - cx, fy - cy)
            if away > r * 0.999:
                fx, fy = cx + (fx - cx) * r * 0.999 / away, cy + (fy - cy) * r * 0.999 / away
            points = fx, fy, min(max(0, place("fr", "0%", both)), r * 0.999), cx, cy, r
        if inverse(matrix) is None:
            return "none"
        return Gradient(points, found, matrix, said("spreadMethod") or "pad")

    def pattern(self, el, chain, said, look, box):
        holder = next((part for part in chain if any(tag(child) for child in part)), None)
        if holder is None or el in self.using:
            return "none"
        own_box = said("patternUnits") != "userSpaceOnUse"
        width, height = (1, 1) if own_box else self.view
        x, y, w, h = (size_of(said(name), whole, look.size) or 0 for name, whole in
                      (("x", width), ("y", height), ("width", width), ("height", height)))
        if own_box:
            if box is None:
                return "none"
            bw, bh = box[2] - box[0], box[3] - box[1]
            x, y, w, h = box[0] + x * bw, box[1] + y * bh, w * bw, h * bh
        if w <= 0 or h <= 0:
            return "none"
        view = next((box_numbers(part) for part in chain if part.get("viewBox")), None)
        if view:
            inner = fitted(next(part for part in chain if part.get("viewBox")), view, x, y, w, h)
        elif said("patternContentUnits") == "objectBoundingBox":
            if box is None:
                return "none"
            inner = box[2] - box[0], 0, 0, box[3] - box[1], x, y
        else:
            inner = 1, 0, 0, 1, x, y

        def draw(page):
            self.using.append(el)
            page.transform(inner)
            self.children(page, holder, self.own_look(holder))
            self.using.pop()
        return Tiles(draw, x, y, w, h, matrix_of(said("patternTransform")))

    # ---------- elements ----------
    def children(self, page, el, look):
        for child in el:
            self.element(page, child, look)

    def element(self, page, el, parent):
        name = tag(el)
        if not name or name in UNSEEN:
            return
        page.shared.spend()
        look = self.look(el, parent)
        if look["display"] == "none" or self.depth >= MAX_DEPTH:
            return
        solid = part_of_one(look["opacity"])
        if solid <= 0:
            return
        page.save()
        self.depth += 1
        matrix = self.matrix(el, look, name)
        if matrix != SAME:
            page.transform(matrix)
        if inverse(matrix) is not None:
            masks = self.masks(page, el, look)
            if masks is not None:
                self.behind(page, el, look, name, solid, masks)
        self.depth -= 1
        page.restore()

    def behind(self, page, el, look, name, solid, masks):
        """Draw the element, which is seen only where all the masks are light."""
        blend = look["mix-blend-mode"] if look["mix-blend-mode"] in drawing.BLENDS else None
        blurred = self.blur(look)
        if masks[1:]:
            with page.group(1, masks[0]) as part:
                self.behind(part, el, look, name, solid, masks[1:])
        elif masks or blend or solid < 1 and (name not in SHAPES or look["stroke"] != "none" and look["fill"] != "none"):
            with page.group(solid, masks[0] if masks else None, blend) as part:
                (self.soft if blurred else self.one)(part, el, look, name)
        else:
            (self.soft if blurred else self.one)(page, el, look, name, solid)

    def blur(self, look):
        """How far the effect of the element spreads it, if it only blurs it, as for a shadow; else 0."""
        m = re.match(r"url\(\s*[\"']?#([^\"')\s]+)|blur\(([^)]*)\)", look["filter"] or "")
        if not m:
            return 0
        if m[2] is not None:
            return size_of(m[2], 0, look.size) or 0
        el = self.ids.get(m[1])
        steps = [tag(step) for step in el] if el is not None and tag(el) == "filter" else []
        if "feGaussianBlur" not in steps or set(steps) - {"feGaussianBlur", "feFlood", "feColorMatrix", "feComponentTransfer", "feBlend"} or \
                any((step.get("in2") or step.get("in") or "SourceGraphic").startswith("Source") and tag(step) == "feBlend" and
                    n and len(steps) > 3 for n, step in enumerate(el)):
            return 0
        step = next(step for step in el if tag(step) == "feGaussianBlur")
        found = [float(n) for n in NUMBERS.findall(step.get("stdDeviation") or "")]
        if (step.get("in") or "SourceGraphic").startswith("Source") and found and \
                el.get("primitiveUnits") != "objectBoundingBox":
            return max(found)
        return 0

    def soft(self, page, el, look, name, solid=1):
        """Draw the element blurred."""
        from PIL import ImageFilter
        size = self.blur(look) * scale_of(page.matrix)  # in points
        whole = max(page.width, page.height)
        scale = min(3, 1000 / whole, 8 / max(size, 0.01))
        apart = Page(page.width, page.height)
        apart.shared.parts = page.shared.parts
        apart.transform(page.matrix)
        self.one(apart, el, look, name, solid)
        page.shared.parts = apart.shared.parts
        image = apart.pixels(scale, clear=True)
        if size * scale > 0.3:
            image = image.convert("RGBa").filter(ImageFilter.GaussianBlur(size * scale)).convert("RGBA")
        back = inverse(page.matrix)
        page.save()
        page.transform(back)
        page.picture(image, (image.width / scale, 0, 0, image.height / scale, 0, 0))
        page.restore()

    def matrix(self, el, look, name):
        text = look["transform"] if look["transform"] not in (None, "none") else ""
        matrix = matrix_of(text)
        if matrix != SAME and look["transform-origin"]:
            words = {"left": "0%", "top": "0%", "center": "50%", "right": "100%", "bottom": "100%"}
            parts = [words.get(part, part) for part in look["transform-origin"].split()][:2]
            if look["transform-origin"].split()[0] in ("top", "bottom"):
                parts.reverse()
            x, y = (size_of(part, whole, look.size) or 0 for part, whole in zip((parts + ["50%"])[:2], self.view))
            matrix = times(times((1, 0, 0, 1, -x, -y), matrix), (1, 0, 0, 1, x, y))
        return matrix

    def one(self, page, el, look, name, solid=1):
        if name in SHAPES:
            if look["visibility"] == "visible":
                self.shape(page, el, look, self.outline(el, look, name), solid)
        elif name in ("g", "a"):
            self.children(page, el, look)
        elif name == "switch":
            for child in el:
                if tag(child) and not child.get("requiredExtensions") and not child.get("requiredFeatures", "").strip().endswith(
                        "Extensibility") and self.spoken(child.get("systemLanguage")):
                    self.element(page, child, look)
                    break
        elif name == "svg":
            width = look.length("width", self.view[0]) if el.get("width") or look["width"] else self.view[0]
            height = look.length("height", self.view[1]) if el.get("height") or look["height"] else self.view[1]
            self.svg(page, el, None, (look.length("x", self.view[0]), look.length("y", self.view[1]), width, height), look)
        elif name == "use":
            self.use(page, el, look)
        elif name == "text":
            Text(self, el, look).draw(page)
        elif name == "image":
            self.image(page, el, look)
        elif name == "foreignObject":
            self.foreign(page, el, look)

    @staticmethod
    def spoken(languages):
        return languages is None or any(part.strip().lower().startswith("en") for part in languages.split(","))

    def svg(self, page, el, parent, place, look=None):
        x, y, width, height = place
        if width <= 0 or height <= 0:
            return
        look = look or self.look(el, parent)
        page.save()
        if el is self.root and el.get("transform"):
            page.transform(matrix_of(el.get("transform")))
        back = colour(look["background-color"]) if look["background-color"] else None
        cut = Path()
        cut.rect(x, y, width, height)
        if back and back[1] and el is self.root:
            page.draw(cut, back[0], solid=back[1])
        if look["overflow"] not in ("visible", "auto") or el is self.root:
            page.clip(cut)
        view, before = box_numbers(el), self.view
        page.transform(fitted(el, view, *place) if view else (1, 0, 0, 1, x, y))
        self.view = (view[2], view[3]) if view else (width, height)
        self.children(page, el, look)
        self.view = before
        page.restore()

    def used(self, el):
        """The element that a <use> shows, or None."""
        target = self.ids.get(link(el)[1:]) if link(el).startswith("#") else None
        return None if target is None or target in self.using or target in el.iterancestors() or not tag(target) else target

    def use(self, page, el, look):
        target = self.used(el)
        if target is None:
            return
        self.using.append(target)
        before = self.context
        box = self.inner_box(el, look) if "url(" in (look["fill"] or "") + (look["stroke"] or "") else None
        self.context = {"context-" + name: self.paint(look, name, box, page) for name in ("fill", "stroke")}
        x, y = look.length("x", self.view[0]), look.length("y", self.view[1])
        width, height = (look.length(name, whole) if el.get(name) else None for name, whole in zip(("width", "height"), self.view))
        if tag(target) in ("symbol", "svg"):
            its = self.look(target, look)
            box = [size if size is not None else its.length(name, whole) if its[name] else whole
                   for size, name, whole in zip((width, height), ("width", "height"), self.view)]
            if tag(target) == "svg":
                x, y = x + its.length("x", self.view[0]), y + its.length("y", self.view[1])
            if its["display"] != "none":
                if its["transform"]:
                    page.transform(times(matrix_of(its["transform"]), (1, 0, 0, 1, x, y)))
                    x = y = 0
                with_group = part_of_one(its["opacity"])
                if with_group < 1:
                    with page.group(with_group) as part:
                        self.svg(part, target, None, (x, y, *box), its)
                else:
                    self.svg(page, target, None, (x, y, *box), its)
        else:
            page.transform((1, 0, 0, 1, x, y))
            self.element(page, target, look)
        self.using.pop()
        self.context = before

    # ---------- shapes ----------
    def outline(self, el, look, name):
        path, (wide, high) = Path(), self.view
        if name == "path":
            value = look["d"] or ""
            m = re.match(r"path\(\s*[\"'](.*)[\"']\s*\)", value, re.S)
            return outline(m[1] if m else value)
        if name == "rect":
            width, height = look.length("width", wide), look.length("height", high)
            rx, ry = (size_of(look[key], whole, look.size) for key, whole in (("rx", wide), ("ry", high)))
            rx, ry = (rx if rx is not None and rx >= 0 else ry), (ry if ry is not None and ry >= 0 else rx)
            if width > 0 and height > 0:
                path.rect(look.length("x", wide), look.length("y", high), width, height, max(rx or 0, 0), max(ry or 0, 0))
        elif name in ("circle", "ellipse"):
            if name == "circle":
                rx = ry = look.length("r", math.hypot(wide, high) / math.sqrt(2))
            else:
                rx, ry = (size_of(look[key], whole, look.size) for key, whole in (("rx", wide), ("ry", high)))
                rx, ry = rx if rx is not None else ry, ry if ry is not None else rx
            if rx and ry and rx > 0 and ry > 0:
                path.ellipse(look.length("cx", wide), look.length("cy", high), rx, ry)
        elif name == "line":
            x1, y1, x2, y2 = (size_of(el.get(key), whole, look.size) or 0 for key, whole in
                              (("x1", wide), ("y1", high), ("x2", wide), ("y2", high)))
            path.move(x1, y1)
            path.line(x2, y2)
        else:
            found = [float(n) for n in NUMBERS.findall(el.get("points") or "")]
            for x, y in zip(found[::2], found[1::2]):
                path.line(x, y)
            if name == "polygon":
                path.close()
        return path

    def pen(self, look, box, page, solid=1):
        paint, more = self.paint(look, "stroke", box, page)
        both = math.hypot(*self.view) / math.sqrt(2)
        width = size_of(look["stroke-width"], both, look.size)
        width = 1 if width is None else width
        if paint is None or width <= 0:
            return None
        dashes = [size_of(part, both, look.size) for part in re.split(r"[\s,]+", look["stroke-dasharray"].strip())[:64]]
        if None in dashes or min(dashes, default=0) < 0:
            dashes = []
        dashes *= 1 + len(dashes) % 2
        limit = size_of(look["stroke-miterlimit"])
        return Pen(paint, width, {"round": 1, "square": 2}.get(look["stroke-linecap"], 0),
                   {"round": 1, "bevel": 2}.get(look["stroke-linejoin"], 0), 4 if limit is None else limit, dashes,
                   size_of(look["stroke-dashoffset"], both, look.size) or 0, more * solid)

    def shape(self, page, el, look, path, solid=1):
        if not path.steps:
            return
        box = path.box()
        fill, more = self.paint(look, "fill", box, page)
        pen = self.pen(look, box, page, solid)
        rule = look["fill-rule"] == "evenodd"
        if look["paint-order"].split()[:1] == ["stroke"] and pen:
            page.draw(path, pen=pen)
            page.draw(path, fill, even_odd=rule, solid=more * solid)
        else:
            page.draw(path, fill, pen, rule, more * solid)
        if tag(el) in ("path", "line", "polyline", "polygon"):
            self.markers(page, look, path, solid)

    def markers(self, page, look, path, solid):
        """The arrow heads and other signs at the ends and corners of a line."""
        named = [re.match(r"url\(\s*[\"']?#([^\"')]+)", look["marker-" + end] or "") for end in ("start", "mid", "end")]
        marks = [self.ids.get(m[1]) if m else None for m in named]
        if not any(m is not None and tag(m) == "marker" for m in marks):
            return
        places = corners(path)
        width = size_of(look["stroke-width"], math.hypot(*self.view) / math.sqrt(2), look.size)
        for n, (x, y, coming, going) in enumerate(places):
            for which, el in enumerate(marks):
                if el is None or tag(el) != "marker" or el in self.using or not (
                        which == 0 and n == 0 or which == 1 and 0 < n < len(places) - 1 or which == 2 and n == len(places) - 1):
                    continue
                before, box = self.context, path.box()
                self.context = {"context-" + name: self.paint(look, name, box, page) for name in ("fill", "stroke")}
                self.context = {name: ((paint, more) if isinstance(paint, tuple) or paint is None else drawing.middle_colour(paint))
                                for name, (paint, more) in self.context.items()}
                self.marker(page, el, x, y, coming, going, 1 if width is None else width, n == 0, solid)
                self.context = before

    def marker(self, page, el, x, y, coming, going, width, first, solid):
        its = self.own_look(el)
        orient = (el.get("orient") or "0").strip()
        if orient in ("auto", "auto-start-reverse"):
            if coming is None or going is None:
                angle = coming if going is None else going
                angle = 0 if angle is None else angle
            else:
                angle = math.atan2(math.sin(coming) + math.sin(going), math.cos(coming) + math.cos(going))
            angle = math.degrees(angle) + (180 if first and orient != "auto" else 0)
        else:
            m = NUMBERS.match(orient)
            angle = float(m[0]) if m else 0
            unit = orient[m.end():].strip() if m else ""
            angle *= {"rad": 180 / math.pi, "turn": 360, "grad": 0.9}.get(unit, 1)
        scale = 1 if el.get("markerUnits") == "userSpaceOnUse" else width
        wide, high = (size_of(el.get(name) or "3", whole) or 0 for name, whole in zip(("markerWidth", "markerHeight"), self.view))
        view = box_numbers(el)
        if wide <= 0 or high <= 0 or scale <= 0 or el.get("viewBox") and view is None:
            return
        fit = fitted(el, view, 0, 0, wide, high) if view else SAME
        words = {"left": 0, "top": 0, "center": 0.5, "right": 1, "bottom": 1}
        ref = []
        for name, n in (("refX", 0), ("refY", 1)):
            value = el.get(name) or "0"
            ref.append((view[n] + view[n + 2] * words[value] if view else 0) if value in words else size_of(value, (view or (0, 0, 0, 0))[n + 2]) or 0)
        ref = at(fit, *ref)
        page.save()
        self.using.append(el)
        page.transform(times(times((1, 0, 0, 1, -ref[0], -ref[1]), (scale, 0, 0, scale, 0, 0)),
                             times(matrix_of(f"rotate({angle})"), (1, 0, 0, 1, x, y))))
        if its["overflow"] not in ("visible", "auto"):
            cut = Path()
            cut.rect(0, 0, wide, high)
            page.clip(cut)
        page.transform(fit)
        before, self.view = self.view, (view[2], view[3]) if view else (wide, high)
        if solid < 1 or part_of_one(its["opacity"]) < 1:
            with page.group(solid * part_of_one(its["opacity"])) as part:
                self.children(part, el, its)
        else:
            self.children(page, el, its)
        self.view = before
        self.using.pop()
        page.restore()

    # ---------- the parts of a drawing as outlines ----------
    def box(self, el, parent, depth=0):
        """(left, top, right, bottom) of what the element shows, without its lines, in the places of the element around it."""
        name = tag(el)
        if not name or name in UNSEEN or depth > MAX_DEPTH:
            return None
        look = self.look(el, parent)
        if look["display"] == "none":
            return None
        found = self.inner_box(el, look, name, depth)
        matrix = self.matrix(el, look, name)
        return moved_box(found, matrix)

    def inner_box(self, el, look, name=None, depth=0):
        """The box of the element in its own places."""
        name = name or tag(el)
        if name in SHAPES:
            return self.outline(el, look, name).box()
        if name in ("image", "foreignObject"):
            x, y = look.length("x", self.view[0]), look.length("y", self.view[1])
            return x, y, x + look.length("width", self.view[0]), y + look.length("height", self.view[1])
        if name == "text":
            return Text(self, el, look).box()
        found = None
        if name == "use":
            target = self.used(el)
            if target is not None:
                self.using.append(target)
                if tag(target) in ("symbol", "svg"):
                    for child in target:
                        found = around(found, self.box(child, look, depth + 1))
                else:
                    found = self.box(target, look, depth + 1)
                self.using.pop()
            return moved_box(found, (1, 0, 0, 1, look.length("x", self.view[0]), look.length("y", self.view[1])))
        for child in el:
            found = around(found, self.box(child, look, depth + 1))
        return found

    def named(self, look, name, kind):
        """The element that a property such as clip-path="url(#a)" names; None if it names none, "" if it is missing."""
        value = look[name] or "none"
        if value == "none":
            return None
        m = re.match(r"url\(\s*[\"']?#([^\"')]+)[\"']?\s*\)", value)
        found = self.ids.get(m[1]) if m else None
        return found if found is not None and tag(found) == kind and found not in self.using else None if found is None else ""

    def masks(self, page, el, look):
        """Cut the page as the clip-path of the element says, or give a mask for what an outline cannot say. The masks of
        the element, each a finished Page; None if nothing of it is seen."""
        found = []
        if look["clip-path"] not in ("none", None):
            clip = self.named(look, "clip-path", "clipPath")
            cut = clip is None if clip is None or isinstance(clip, str) else self.cut(page, el, look, clip)
            if not cut:
                return None
            if cut is not True:
                found.append(cut)
        if look["mask"] not in ("none", None):
            mask = self.mask(page, el, look)
            if mask == "nothing":
                return None
            if mask:
                found.append(mask)
        return found

    def cut(self, page, el, look, clip):
        """Cut the page as the clipPath element clip says: True if this is done, False if nothing is left, or the mask that
        does it."""
        its = self.own_look(clip)
        matrix = self.matrix(clip, its, "clipPath")
        if clip.get("clipPathUnits") == "objectBoundingBox":
            box = self.inner_box(el, look)
            if box is None or box[2] <= box[0] or box[3] <= box[1]:
                return False
            matrix = times((box[2] - box[0], 0, 0, box[3] - box[1], box[0], box[1]), matrix)
        self.using.append(clip)
        parts, simple = [], its["clip-path"] in ("none", None)
        for child in clip:
            name = tag(child)
            if not name or name in UNSEEN:
                continue
            inner, turned = self.look(child, its), self.matrix(child, self.look(child, its), name)
            if name == "use" and self.used(child) is not None:
                target = self.used(child)
                simple = simple and inner["clip-path"] in ("none", None)
                turned = times((1, 0, 0, 1, inner.length("x", self.view[0]), inner.length("y", self.view[1])), turned)
                inner = self.look(target, inner)
                child, name = target, tag(target)
                turned = times(self.matrix(child, inner, name), turned)
            if inner["display"] == "none" or inner["visibility"] != "visible":
                continue
            if name in SHAPES:
                path = self.outline(child, inner, name)
                if len(path.steps) > 1:
                    parts.append((path.moved(times(turned, matrix)), inner["clip-rule"] == "evenodd"))
            simple = simple and name in SHAPES and inner["clip-path"] in ("none", None)
        if simple and (len(parts) < 2 or not any(rule for _, rule in parts)):
            whole = Path()
            for path, _ in parts:
                whole.steps += path.steps
            if whole.steps:
                page.clip(whole, bool(parts[0][1]))
        else:
            mask = Page(page.width, page.height, page.shared)
            mask.matrix = page.matrix
            mask.transform(matrix)
            masks = self.masks(mask, clip, its)
            if masks is not None:
                white = Look(its)
                white.size, white.clipping = its.size, True
                for child in clip:
                    if tag(child) in SHAPES or tag(child) in ("use", "text"):
                        self.element(mask, child, white)
            whole = None
        self.using.pop()
        if whole is not None:
            return bool(whole.steps)
        return mask.finished(group=drawing.LIGHT) if masks is not None else False

    def mask(self, page, el, look):
        """The finished Page that says where the element is seen; None if there is none, "nothing" if it hides all."""
        mask = self.named(look, "mask", "mask")
        if mask is None:
            return None
        if mask == "":
            return "nothing"
        its = self.own_look(mask)
        own_box = mask.get("maskUnits") != "userSpaceOnUse"
        box = self.inner_box(el, look) if own_box or mask.get("maskContentUnits") == "objectBoundingBox" else None
        if box is None and own_box or box and (box[2] <= box[0] or box[3] <= box[1]):
            return "nothing"
        width, height = (1, 1) if own_box else self.view
        x, y, w, h = (size_of(its[name] or usual, whole, look.size) or 0 for name, usual, whole in
                      (("x", "-10%", width), ("y", "-10%", height), ("width", "120%", width), ("height", "120%", height)))
        if own_box:
            bw, bh = box[2] - box[0], box[3] - box[1]
            x, y, w, h = box[0] + x * bw, box[1] + y * bh, w * bw, h * bh
        if w <= 0 or h <= 0:
            return "nothing"
        self.using.append(mask)
        inner = Page(page.width, page.height, page.shared)
        inner.matrix = page.matrix
        cut = Path()
        cut.rect(x, y, w, h)
        inner.clip(cut)
        if mask.get("maskContentUnits") == "objectBoundingBox":
            inner.transform((box[2] - box[0], 0, 0, box[3] - box[1], box[0], box[1]))
        self.children(inner, mask, its)
        self.using.pop()
        done = inner.finished(group=drawing.LIGHT)
        if its["mask-type"] == "alpha":  # what counts is how solid it is, not how light
            page.shared.solids.add(done)
        return done

    # ---------- pictures ----------
    def picture(self, name):
        """What the address of a picture leads to: a Pillow picture, the Page of an SVG drawing, or None."""
        if name in self.pictures:
            return self.pictures[name]
        self.pictures[name] = found = None
        if name[:5].lower() == "data:":
            head, _, text = name.partition(",")
            try:
                data = base64.b64decode("".join(unquote(text).split()) + "===") if ";base64" in head.lower() else unquote(text).encode("utf-8")
            except (binascii.Error, ValueError):
                data = b""
        else:
            data = self.load(name) if self.load and name and not name.startswith("#") else None
        if data:
            kind = drawing.kind_of(data)
            if kind == "svg":
                if self.inside < MAX_INSIDE:
                    try:
                        found = Reader(parse(drawing.unpacked(data)), None, self.inside + 1)
                    except DrawingError:
                        found = None
            elif kind is None:
                found = drawing.opened(data)
        self.pictures[name] = found
        return found

    def image(self, page, el, look):
        fb2_cancel.check()
        found = self.picture(link(el))
        if found is None or look["visibility"] != "visible":
            return
        if isinstance(found, Reader):
            size = natural_size(found.root)
            size = size if all(size) else (100, 100)
        else:
            size = found.size
        x, y = look.length("x", self.view[0]), look.length("y", self.view[1])
        width, height = (size_of(look[name], whole, look.size) for name, whole in zip(("width", "height"), self.view))
        if width is None:
            width = height * size[0] / size[1] if height is not None else size[0]
        if height is None:
            height = width * size[1] / size[0]
        if width <= 0 or height <= 0:
            return
        fit = fitted(el, (0, 0, *size), x, y, width, height)
        page.save()
        cut = Path()
        cut.rect(x, y, width, height)
        page.clip(cut)
        if isinstance(found, Reader):
            page.transform(fit)
            found.svg(page, found.root, found.usual, (0, 0, *size))
        else:
            page.picture(found, times((size[0], 0, 0, size[1], 0, 0), fit))
        page.restore()

    def foreign(self, page, el, look):
        """A piece of a web page inside the drawing, as programs for diagrams write their labels: its words, in lines that
        fit its width, in the middle if it says so."""
        x, y = look.length("x", self.view[0]), look.length("y", self.view[1])
        width, height = look.length("width", self.view[0]), look.length("height", self.view[1])
        lines, here, innermost = [], [], None

        def go(part, depth=0):
            nonlocal innermost
            if not isinstance(part.tag, str) or depth > MAX_DEPTH:
                return
            name = part.tag.rpartition("}")[2]
            if name in ("style", "script"):
                return
            if name in ("br", "p", "div", "li", "tr") and here:
                lines.append("".join(here))
                here.clear()
            if (part.text or "").strip():
                innermost = innermost if innermost is not None else part
                here.append(part.text)
            for child in part:
                go(child, depth + 1)
                here.append(child.tail or "")
        go(el)
        lines.append("".join(here))
        lines = [" ".join(line.split()) for line in lines]
        if innermost is None:
            return
        around_it = []
        while innermost is not el:
            around_it.insert(0, innermost)
            innermost = innermost.getparent()
        middle = False
        for part in around_it:
            look = self.look(part, look)
            style = (part.get("style") or "").replace(" ", "")
            middle = middle or "text-align:center" in style or "justify-content:center" in style or look["text-align"] == "center" or \
                part.get("align") == "center"
        font, size = font_of(look), look.size
        paint = (colour(look["color"]) or ((0, 0, 0), 1))[0]
        written = []
        for line in filter(None, lines):
            row = ""
            for word in line.split():
                longer = f"{row} {word}".strip()
                if row and width > size and sum(map(font.width, longer)) * size > width * 1.05:
                    written.append(row)
                    row = word
                else:
                    row = longer
            written.append(row)
        step = size * 1.2
        top = y + max(0, (height - step * len(written)) / 2) if height > 1 else y
        for n, row in enumerate(written):
            row = shaped(row)
            wide = sum(map(font.width, row)) * size
            place = x + (width - wide) / 2 if middle else x
            for char in row:
                page.sign(font, char, size, (1, 0, 0, 1, place, top + n * step + size * 0.93), paint)
                place += font.width(char) * size


def around(first, second):
    """The box around two boxes; None is no box."""
    if first is None or second is None:
        return first or second
    return min(first[0], second[0]), min(first[1], second[1]), max(first[2], second[2]), max(first[3], second[3])


def moved_box(box, matrix):
    if box is None or matrix == SAME:
        return box
    places = [at(matrix, x, y) for x in box[::2] for y in box[1::2]]
    return min(p[0] for p in places), min(p[1] for p in places), max(p[0] for p in places), max(p[1] for p in places)


def corners(path):
    """[(x, y, the direction in which the line comes to this corner, that in which it goes on)]; a direction may be None."""
    found, start, here = [], None, None

    def direction(points):
        for (a, b), (c, d) in zip(points, points[1:]):
            if math.hypot(c - a, d - b) > 1e-9:
                return math.atan2(d - b, c - a)
        return None

    def go_on(points, end):
        if found:
            found[-1][3] = direction(points)
        back = direction(points[::-1])
        found.append([*end, None if back is None else back + math.pi, None])
    for step in path.steps:
        if step[0] == "M":
            here = start = step[1:]
            found.append([*here, None, None])
            begin = len(found) - 1
        elif step[0] == "Z":
            if here != start:
                go_on([here, start], start)
            elif found:
                found.append([*start, found[-1][2], None])
            found[-1][3] = found[begin][3]
            found[begin][2] = found[-1][2]
            here = start
        else:
            points = [here, *zip(step[1::2], step[2::2])]
            go_on(points, points[-1])
            here = points[-1]
    return found


def font_of(look):
    weight = look["font-weight"]
    bold = weight == "bold" or weight.isdigit() and int(weight[:4]) >= 600
    names = [name for name in look["font-family"].split(",") if name.strip()]
    return Font(names[:20] or ["Times New Roman"], bold, look["font-style"].split()[:1] in (["italic"], ["oblique"]))


# ---------- text ----------
class Text:
    """A <text> element: every letter with its place."""

    def __init__(self, reader, el, look):
        self.reader, self.el, self.look = reader, el, look
        self.letters = []  # [sign, look, font, x, y, how far it is turned, its width]
        self.chunks = []  # numbers of the letters that begin at a place of their own, each with its look
        self.fonts = {}
        self.x = self.y = 0.0
        self.last_space = True
        self.lines = []  # (first letter, last letter, look, element) of text that is underlined and the like
        self.ways = []  # (first letter, last letter, path, where on it the text begins)
        self.wider = 1  # how much wider than usual the letters are
        self.upright = look["writing-mode"] in ("tb", "tb-rl", "vertical-rl", "vertical-lr")
        self.go(el, look, 0)
        while self.letters and self.letters[-1][0] == " " and look["white-space"] != "pre":
            self.letters.pop()
        self.set_out()

    def font(self, look):
        key = look["font-family"], look["font-weight"], look["font-style"]
        if key not in self.fonts:
            self.fonts[key] = font_of(look)
        return self.fonts[key]

    def go(self, el, look, rise, given=None, depth=0):
        """Read the element; given: lists of places that elements around it have for its letters."""
        reader = self.reader
        reader_space = el.get("{http://www.w3.org/XML/1998/namespace}space")
        if reader_space:
            look["white-space"] = "pre" if reader_space == "preserve" else "normal"
        wide, high = reader.view
        lists = {}
        for name, whole in (("x", wide), ("y", high), ("dx", wide), ("dy", high), ("rotate", 0)):
            values = [size_of(part, whole, look.size) for part in re.split(r"[\s,]+", (el.get(name) or "").strip()) if part]
            lists[name] = [value for value in values[:100_000] if value is not None]
        places = Places(lists, given)
        shift = look["baseline-shift"]
        rise += {"sub": look.size * 0.2, "super": -look.size * 0.4}.get(shift, -(size_of(shift, look.size, look.size) or 0))
        first, path, start = len(self.letters), None, 0
        if tag(el) == "textPath":
            target = reader.ids.get(link(el)[1:])
            if target is None or tag(target) not in SHAPES:
                return
            its = reader.own_look(target)
            path = outline_points(reader.outline(target, its, tag(target)).moved(reader.matrix(target, its, "path")))
            if len(path) < 2:
                return
            start = size_of(el.get("startOffset"), path[-1][2], look.size) or 0
            self.last_space = True
        self.write(el.text, look, rise, places)
        for child in el:
            name = tag(child)
            if name in ("tspan", "textPath", "a", "tref") and depth < MAX_DEPTH:
                its = reader.look(child, look)
                if its["display"] != "none":
                    self.go(child, its, rise, places, depth + 1)
            self.write(child.tail, look, rise, places)
        if path:
            self.ways.append((first, len(self.letters), path, start))
        if look["text-decoration"] not in ("none", None, ""):
            self.lines.append((first, len(self.letters), look))

    def write(self, text, look, rise, places):
        if not text:
            return
        kept = look["white-space"] in ("pre", "pre-wrap", "break-spaces")
        text = re.sub(r"[\t\r\n]", " ", text) if kept else re.sub(r"\s+", " ", text)
        if not kept and self.last_space and text.startswith(" "):
            text = text[1:]
        if not text:
            return
        self.last_space = text.endswith(" ") and not kept
        if look["font-variant"] == "small-caps":
            text = text.upper()
        font = self.font(look)
        for char in shaped(text):
            self.reader_spend()
            x, y, dx, dy, turned = places.next()
            if x is not None or y is not None or not self.letters:
                self.chunks.append((len(self.letters), look))
            self.letters.append([char, look, font, (x, dx, rise), (y, dy), turned or 0, 0])

    def reader_spend(self):
        if len(self.letters) > 100_000:
            raise DrawingError(drawing.TOO_MUCH)

    def set_out(self):
        """Give every letter its place."""
        x = y = 0.0
        for letter in self.letters:
            char, look, font, (own_x, dx, rise), (own_y, dy), _, _ = letter
            x, y = (own_x if own_x is not None else x) + (dx or 0), (own_y if own_y is not None else y) + (dy or 0)
            width = font.width(char) * look.size if look.size else 0
            if self.upright:
                letter[3], letter[4], letter[6] = x + rise, y, width
                y += width + look.length("letter-spacing", look.size) + (look.length("word-spacing", look.size) if char == " " else 0)
                continue
            letter[3], letter[4], letter[6] = x, y + rise + self.base(look, font), width
            x += width + look.length("letter-spacing", look.size) + (look.length("word-spacing", look.size) if char == " " else 0)
        ends = [n for n, _ in self.chunks[1:]] + [len(self.letters)]
        self.stretch()
        for (first, look), end in zip(self.chunks, ends):
            part = self.letters[first:end]
            anchor = {"middle": 0.5, "end": 1}.get(look["text-anchor"], 0)
            if part and anchor:
                place = 4 if self.upright else 3
                wide = part[-1][place] + part[-1][6] - part[0][place]
                for letter in part:
                    letter[place] -= wide * anchor
        gone = set()
        for first, end, path, start in self.ways:
            start -= self.letters[first][3] if first < len(self.letters) else 0
            for n in range(first, min(end, len(self.letters))):
                letter = self.letters[n]
                middle = start + letter[3] + letter[6] / 2
                place = place_on(path, middle)
                if place is None:
                    gone.add(n)
                    continue
                px, py, angle = place
                away = letter[4]
                letter[3] = px - math.cos(angle) * letter[6] / 2 - math.sin(angle) * away
                letter[4] = py - math.sin(angle) * letter[6] / 2 + math.cos(angle) * away
                letter[5] += math.degrees(angle)
        for n in gone:
            self.letters[n][0] = " "

    def stretch(self):
        """Give the text the length that the drawing says (textLength): programs write it because other computers may have
        letters of other widths."""
        length = size_of(self.el.get("textLength"), self.reader.view[0], self.look.size)
        if not length or length <= 0 or len(self.letters) < 2 or len(self.chunks) > 1 or self.upright or self.ways:
            return
        start = self.letters[0][3]
        wide = self.letters[-1][3] + self.letters[-1][6] - start
        if wide <= 0:
            return
        if self.el.get("lengthAdjust") == "spacingAndGlyphs":
            self.wider = length / wide
            for letter in self.letters:
                letter[3], letter[6] = start + (letter[3] - start) * self.wider, letter[6] * self.wider
        else:
            for n, letter in enumerate(self.letters):
                letter[3] += (length - wide) * n / (len(self.letters) - 1)

    @staticmethod
    def base(look, font):
        """How far below the given place the line of the letters is."""
        where = look["alignment-baseline"] or look["dominant-baseline"]
        if where in ("middle", "central"):
            return look.size * (0.27 if where == "middle" else 0.35)
        if where in ("hanging", "text-before-edge", "text-top"):
            return look.size * (0.75 if where == "hanging" else font.main.ascent)
        if where in ("text-after-edge", "ideographic", "text-bottom"):
            return look.size * font.main.descent
        return 0

    def box(self):
        found = None
        for char, look, font, x, y, _, width in self.letters:
            face = font.main
            if self.upright:
                found = around(found, (x - look.size / 2, y, x + look.size / 2, y + width))
            else:
                found = around(found, (x, y - face.ascent * look.size, x + width, y - face.descent * look.size))
        return found

    def draw(self, page):
        if not self.letters:
            return
        reader, paints = self.reader, {}
        box = self.box()
        for char, look, font, x, y, turned, _ in self.letters:
            if look["visibility"] != "visible" or not look.size:
                continue
            if id(look) not in paints:
                paints[id(look)] = *reader.paint(look, "fill", box, page), reader.pen(look, box, page)
            fill, solid, pen = paints[id(look)]
            angle = turned + (90 if self.upright else 0)
            cos, sin = math.cos(math.radians(angle)), math.sin(math.radians(angle))
            if self.upright:
                x -= look.size * 0.35
            own = min(1, solid)
            if isinstance(fill, Gradient):  # a letter gets the colour that its place has
                fill, more = colour_at(fill, x, y - look.size / 3)
                own *= more
            place = cos * self.wider, sin * self.wider, -sin, cos, x, y
            if pen and fill is not None and look["paint-order"].startswith("stroke"):
                page.sign(font, char, look.size, place, None, pen)
                page.sign(font, char, look.size, place, fill, None, own)
            else:
                page.sign(font, char, look.size, place, fill, pen, own)
        for first, end, look in self.lines:
            for name, height in (("underline", 0.1), ("overline", -0.75), ("line-through", -0.28)):
                part = [letter for letter in self.letters[first:end]]
                if name not in look["text-decoration"] or not part or self.upright:
                    continue
                fill, solid = reader.paint(look, "fill", box, page)
                n = 0
                while n < len(part):  # a line under each piece of text on the same height
                    last = n
                    while last + 1 < len(part) and abs(part[last + 1][4] - part[n][4]) < 0.01 and part[last + 1][3] >= part[last][3]:
                        last += 1
                    if isinstance(fill, tuple) and not part[n][5]:
                        path = Path()
                        path.rect(part[n][3], part[n][4] + height * look.size, part[last][3] + part[last][6] - part[n][3], look.size / 15)
                        page.draw(path, fill, solid=solid)
                    n = last + 1


class Places:
    """The places that a text element gives its letters, one after the other; what it does not say, those around it may."""

    def __init__(self, lists, outer):
        self.lists, self.outer, self.n = lists, outer, 0

    def next(self):
        outer = self.outer.next() if self.outer else (None,) * 5
        found = []
        for name, usual in zip(("x", "y", "dx", "dy", "rotate"), outer):
            values = self.lists[name]
            value = values[self.n] if self.n < len(values) else values[-1] if values and name == "rotate" else None
            found.append(usual if value is None else value)
        self.n += 1
        return found


def colour_at(fill, x, y):
    """(the colour of a Gradient at this place, how solid it is)."""
    back = inverse(fill.matrix)
    x, y = at(back, x, y) if back else (x, y)
    if len(fill.points) == 4:
        x1, y1, x2, y2 = fill.points
        length = (x2 - x1) ** 2 + (y2 - y1) ** 2
        place = ((x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)) / length if length else 1
    else:
        place = math.hypot(x - fill.points[3], y - fill.points[4]) / fill.points[5]
    place = max(0, min(1, place))
    before = after = fill.stops[0]
    for stop in fill.stops:
        after = stop
        if stop[0] >= place:
            break
        before = stop
    part = (place - before[0]) / (after[0] - before[0]) if after[0] > before[0] else 1
    part = max(0, min(1, part))
    return tuple(a + (b - a) * part for a, b in zip(before[1], after[1])), before[2] + (after[2] - before[2]) * part


def outline_points(path):
    """[(x, y, how long the way to this point is)] along the outline."""
    found, here = [], None

    def add(x, y, jump=False):
        way = 0 if not found else found[-1][2] + (0 if jump else math.hypot(x - found[-1][0], y - found[-1][1]))
        found.append((x, y, way))
    start = (0, 0)
    for step in path.steps:
        if step[0] == "M":
            start = step[1:]
            add(*start, jump=True)
        elif step[0] == "L":
            add(*step[1:])
        elif step[0] == "Z":
            add(*start)
        else:
            x0, y0 = here
            _, x1, y1, x2, y2, x3, y3 = step
            for n in range(1, 33):
                t = n / 32
                a, b, c, d = (1 - t) ** 3, 3 * (1 - t) ** 2 * t, 3 * (1 - t) * t * t, t ** 3
                add(a * x0 + b * x1 + c * x2 + d * x3, a * y0 + b * y1 + c * y2 + d * y3)
        here = found[-1][:2]
        if len(found) > drawing.MAX_PARTS:
            raise DrawingError(drawing.TOO_MUCH)
    return found


def place_on(path, way):
    """(x, y, direction) at the distance way along the points of outline_points, or None beyond its ends."""
    from bisect import bisect_left
    if way < 0 or way > path[-1][2]:
        return None
    n = max(1, min(len(path) - 1, bisect_left(path, way, key=lambda point: point[2])))
    (x1, y1, a), (x2, y2, b) = path[n - 1], path[n]
    part = (way - a) / (b - a) if b > a else 0
    return x1 + (x2 - x1) * part, y1 + (y2 - y1) * part, math.atan2(y2 - y1, x2 - x1)
