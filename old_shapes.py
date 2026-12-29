"""The shapes drawn in old Word documents (.doc) and RTF files, as pictures. Both keep a shape as its kind, a number, and
its numbered properties. Here a shape becomes the element that a .docx file has for it, and office_shapes draws that."""
import re
import struct

from lxml import etree

import drawing
import office_shapes
from book_extras import holds, is_rule, points
from drawing import DrawingError
from office_shapes import EMU, A, R, W, child
from word_drawing import MOST_HEIGHT, MOST_LETTERS, Drawings

MOST_SHAPES = 5000  # in one drawing
MOST_LEVELS = 20  # groups in groups
MOST_POINTS = 20_000  # of an outline drawn by hand
# Numbers of properties.
TURNED, PICTURE, BOLD = 0x04, 0x104, 0x105
LETTERS, LETTERS_SIZE, LETTERS_FONT, ART = 0xC0, 0xC3, 0xC5, 0xFF
LEFT, TOP, RIGHT, BOTTOM, CORNERS, STEPS, FIRST_CHANGE, GUIDES = 0x140, 0x141, 0x142, 0x143, 0x145, 0x146, 0x147, 0x156
FILL_KIND, FILL, FILL_SOLID, FILL_BACK, FILL_PICTURE, FILLED = 0x180, 0x181, 0x182, 0x183, 0x186, 0x1BF
LINE, LINE_SOLID, LINE_WIDTH, DASHES, START, END, DRAWN = 0x1C0, 0x1C1, 0x1CB, 0x1CE, 0x1D0, 0x1D1, 0x1FF
MARGINS, ANCHOR, FLAGS = (0x81, 0x82, 0x83, 0x84), 0x87, 0x3BF
KINDS = dict(enumerate("""rect roundRect ellipse diamond triangle rtTriangle parallelogram trapezoid hexagon octagon plus star5
rightArrow rightArrow homePlate cube wedgeRoundRectCallout star16 arc line plaque can donut rect rect rect rect rect rect rect rect
straightConnector1 bentConnector2 bentConnector3 bentConnector4 bentConnector5 curvedConnector2 curvedConnector3 curvedConnector4
curvedConnector5 callout1 callout2 callout3 accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2 borderCallout3
accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 ribbon ribbon2 chevron pentagon noSmoking star8 star16 star32
wedgeRectCallout wedgeRoundRectCallout wedgeEllipseCallout wave foldedCorner leftArrow downArrow upArrow leftRightArrow upDownArrow
irregularSeal1 irregularSeal2 lightningBolt heart rect quadArrow leftArrowCallout rightArrowCallout upArrowCallout downArrowCallout
leftRightArrowCallout upDownArrowCallout quadArrowCallout bevel leftBracket rightBracket leftBrace rightBrace leftUpArrow bentUpArrow
bentArrow star24 stripedRightArrow notchedRightArrow blockArc smileyFace verticalScroll horizontalScroll circularArrow circularArrow
uturnArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow cloudCallout ellipseRibbon ellipseRibbon2 flowChartProcess
flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage flowChartDocument flowChartMultidocument
flowChartTerminator flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector flowChartPunchedCard
flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort flowChartExtract flowChartMerge
flowChartOfflineStorage flowChartOnlineStorage flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay
flowChartDelay""".split(), 1))
KINDS.update({176: "flowChartAlternateProcess", 177: "flowChartOffpageConnector", 183: "sun", 184: "moon", 185: "bracketPair",
              186: "bracePair", 187: "star4", 188: "doubleWave", 201: "rect", 202: "rect"})
KINDS.update({number: "actionButtonBlank" for number in range(189, 201)})
WITHOUT_INSIDE = {"line", "arc", "straightConnector1", "leftBracket", "rightBracket", "leftBrace", "rightBrace", "bracketPair", "bracePair"}
NAMES = {  # of the properties, in RTF files
    "rotation": TURNED, "pib": PICTURE, "cropFromTop": 0x100, "cropFromBottom": 0x101, "cropFromLeft": 0x102, "cropFromRight": 0x103,
    "gtextUNICODE": LETTERS, "gtextSize": LETTERS_SIZE, "gtextFont": LETTERS_FONT, "geoLeft": LEFT, "geoTop": TOP,
    "geoRight": RIGHT, "geoBottom": BOTTOM, "pVerticies": CORNERS, "pSegmentInfo": STEPS, "fillType": FILL_KIND, "fillColor": FILL,
    "fillOpacity": FILL_SOLID, "fillBackColor": FILL_BACK, "lineColor": LINE, "lineOpacity": LINE_SOLID,
    "lineWidth": LINE_WIDTH, "lineDashing": DASHES, "lineStartArrowhead": START, "lineEndArrowhead": END, "dxTextLeft": 0x81,
    "dyTextTop": 0x82, "dxTextRight": 0x83, "dyTextBottom": 0x84, "anchorText": ANCHOR,
    **{f"adjust{'' if n == 1 else n}Value": FIRST_CHANGE + n - 1 for n in range(1, 9)}}


SWITCHES = {"gtextFBold": (ART, 5), "gtextFItalic": (ART, 4), "fFilled": (FILLED, 4), "fLine": (DRAWN, 3),
            "fHidden": (FLAGS, 1), "fBehindDocument": (FLAGS, 5)}
PLACES = {f"{word}{edge}": (which, k) for word, which in (("rel", "place"), ("group", "room"))
          for k, edge in enumerate(("Left", "Top", "Right", "Bottom"))}


class Shape:
    """One shape or, with inside, a group. place: its left, top, right and bottom edge, in points or in the units of the
    group around it, whose own edges in these units are room. text: the paragraphs (HTML elements) in it."""

    def __init__(self, kind=0, props=None, place=(0, 0, 0, 0), room=None, flip=(False, False), inside=None, name=None):
        self.kind, self.props, self.place, self.room, self.flip, self.inside = kind, props or {}, place, room, flip, inside
        self.name, self.text = name, []

    def all(self):
        """The shapes in it, or itself."""
        if self.inside is None:
            yield self
        else:
            for part in self.inside:
                yield from part.all()

    def on(self, name, bit, usual=True):
        """Whether the switch bit of the property is on; it counts only if a second bit says so."""
        value = self.props.get(name, 0)
        return bool(value & 1 << bit) if isinstance(value, int) and value & 1 << bit + 16 else usual

    @property
    def hidden(self):
        return self.on(FLAGS, 1, False)

    def look(self):
        """Read the properties of a shape of an RTF file, which are words."""
        props, self.props = self.props, {}
        for name, value in props.items():
            if not isinstance(name, str):
                self.props[name] = value
                continue
            whole = int(value) if re.fullmatch(r"\s*[+-]?\d{1,10}\s*", value) else 0
            if name in ("pVerticies", "pSegmentInfo", "gtextUNICODE", "gtextFont"):
                self.props[NAMES[name]] = value.strip()
            elif name in NAMES:
                self.props[NAMES[name]] = whole & 0xFFFFFFFF
            elif name in SWITCHES:
                number, bit = SWITCHES[name]
                self.props[number] = self.props.get(number, 0) | 1 << bit + 16 | (whole == 1) << bit
            elif name == "shapeType":
                self.kind = whole
            elif name in ("fFlipH", "fFlipV"):
                self.flip = (whole == 1, self.flip[1]) if name == "fFlipH" else (self.flip[0], whole == 1)
            elif name in PLACES:
                which, k = PLACES[name]
                edges = list(getattr(self, which) or (0, 0, 0, 0))
                edges[k] = whole
                setattr(self, which, edges)
        for part in self.inside or ():
            part.look()

    @property
    def said(self):
        """The words of old WordArt."""
        return " ".join(written(self.props.get(LETTERS)).split())[:1000]


def written(value):
    return value if isinstance(value, str) else value.decode("utf-16-le", "replace").rstrip("\0") if isinstance(value, bytes) else ""


# ---------- the shapes of a .doc file ----------
def tree(data, start, end, level=0, budget=None):
    """The shapes (Shape) in the records from start to end."""
    budget = budget if budget is not None else [MOST_SHAPES]
    found, at = [], start
    while at + 8 <= end and level < MOST_LEVELS and budget[0] > 0:
        head, kind, size = struct.unpack_from("<HHI", data, at)
        body, at = at + 8, at + 8 + size
        if at > end:
            break
        if kind == 0xF004:
            budget[0] -= 1
            found.append(one(data, body, at))
        elif kind == 0xF003:
            inside = tree(data, body, at, level + 1, budget)
            if inside:
                inside[0].inside = inside[1:]
                found.append(inside[0])
        elif head & 15 == 15:
            found += tree(data, body, at, level + 1, budget)
    return found


LISTS = {0x145, 0x146, 0x151, 0x152, 0x155, 0x156, 0x157, 0x197, 0x1CF, 0x383}  # properties that hold a list of numbers


def one(data, start, end):
    shape, at = Shape(), start
    while at + 8 <= end:
        head, kind, size = struct.unpack_from("<HHI", data, at)
        at += 8
        if at + size > end:
            break
        if kind == 0xF00A and size >= 8:
            shape.kind = head >> 4
            shape.name, flags = struct.unpack_from("<II", data, at)
            shape.flip = bool(flags & 0x40), bool(flags & 0x80)
        elif kind == 0xF009 and size >= 16:
            shape.room = struct.unpack_from("<4i", data, at)
        elif kind == 0xF00F and size >= 16:
            shape.place = struct.unpack_from("<4i", data, at)
        elif kind in (0xF00B, 0xF121, 0xF122):
            count = min(head >> 4, size // 6)
            more = at + count * 6
            for k in range(count):
                name, value = struct.unpack_from("<HI", data, at + k * 6)
                if name & 0x8000:  # what it is stands after the list
                    if name & 0x3FFF in LISTS and value and more + 6 <= at + size:
                        many, _, each = struct.unpack_from("<3H", data, more)
                        if many * (4 if each == 0xFFF0 else each) == value:  # LibreOffice does not count its beginning
                            value += 6
                    if more + value <= at + size:
                        shape.props[name & 0x3FFF] = data[more:more + value]
                    more += value
                else:
                    shape.props[name & 0x3FFF] = value
        at += size
    return shape


# ---------- as in a .docx file ----------
def make(parent, name, /, **said):
    return etree.SubElement(parent, "{%s}%s" % (A, name), {key: str(value) for key, value in said.items()})


def number(shape, name, usual=0):
    value = shape.props.get(name, usual)
    if not isinstance(value, int):
        return usual
    return value - (1 << 32) if value >= 1 << 31 else value


def coloured(parent, shape, name, solid, usual):
    value = shape.props.get(name, usual)
    value = value if isinstance(value, int) and not value >> 24 & 0xFF else usual  # colours of the computer it was made on
    paint = make(make(parent, "solidFill"), "srgbClr", val="%02X%02X%02X" % (value & 255, value >> 8 & 255, value >> 16 & 255))
    much = number(shape, solid, 65536) / 65536
    if 0 <= much < 1:
        make(paint, "alpha", val=round(much * 100000))


def element(shape, box, pictures=None, level=0):
    """The element for the shape in the box (left, top, width, height) in points."""
    group = shape.inside is not None
    picture = number(shape, PICTURE) if not group and pictures and pictures(number(shape, PICTURE)) else 0
    el = etree.Element("grpSp" if group else "pic" if picture else "sp")
    props = make(el, "grpSpPr" if group else "spPr")
    at = make(props, "xfrm", rot=round(turned(shape) * 60000), flipH=int(shape.flip[0]), flipV=int(shape.flip[1]))
    x, y, w, h = box
    if sideways(shape):  # the place is that of the turned shape
        x, y, w, h = x + (w - h) / 2, y + (h - w) / 2, h, w
    make(at, "off", x=round(x * EMU), y=round(y * EMU))
    make(at, "ext", cx=round(w * EMU), cy=round(h * EMU))
    if group:
        make(at, "chOff", x=round(x * EMU), y=round(y * EMU))
        make(at, "chExt", cx=round(w * EMU), cy=round(h * EMU))
        room = shape.room or (0, 0, 1, 1)
        across, down = w / ((room[2] - room[0]) or 1), h / ((room[3] - room[1]) or 1)
        for part in shape.inside if level < MOST_LEVELS else ():
            if not part.hidden:
                l, r = sorted(x + (edge - room[0]) * across for edge in part.place[::2])
                t, b = sorted(y + (edge - room[1]) * down for edge in part.place[1::2])
                el.append(element(part, (l, t, r - l, b - t), pictures, level + 1))
        return el
    crop = tuple(number(shape, name) / 65536 for name in (0x102, 0x100, 0x103, 0x101))
    if picture:
        fill = make(el, "blipFill")
        make(fill, "blip").set("{%s}embed" % R, str(picture))
        make(fill, "srcRect", **{side: round(part * 100000) for side, part in zip("ltrb", crop)})
    name = KINDS.get(shape.kind, "rect")
    if isinstance(shape.props.get(CORNERS), (bytes, str)) and own_outline(props, shape):
        name = "own"
    else:
        values = make(make(props, "prstGeom", prst=name), "avLst")
        if name == "roundRect":
            make(values, "gd", name="adj", fmla=f"val {round(min(10800, max(0, number(shape, FIRST_CHANGE, 3600))) / 21600 * 100000)}")
        elif name in ("bentConnector3", "curvedConnector3"):
            make(values, "gd", name="adj1", fmla=f"val {round(number(shape, FIRST_CHANGE, 10800) / 21600 * 100000)}")
    art = bool(shape.said) or 136 <= shape.kind <= 175
    if picture or art or not shape.on(FILLED, 4) or name in WITHOUT_INSIDE or "onnector" in name:
        make(props, "noFill")
    elif shape.props.get(FILL_KIND) == 3 and pictures and pictures(number(shape, FILL_PICTURE)):
        make(make(props, "blipFill"), "blip").set("{%s}embed" % R, str(number(shape, FILL_PICTURE)))
    elif number(shape, FILL_KIND) in (4, 5, 6, 7):
        stops = make(make(props, "gradFill"), "gsLst")
        for place, colour in ((0, FILL), (100000, FILL_BACK)):
            stop = make(stops, "gs", pos=place)
            coloured(stop, shape, colour, FILL_SOLID, 0xFFFFFF)
            stop[:] = stop[0][:]
        make(stops.getparent(), "lin", ang=5400000)
    else:
        coloured(props, shape, FILL, FILL_SOLID, 0xFFFFFF)
    line = make(props, "ln", w=max(0, min(1_000_000, number(shape, LINE_WIDTH, 9525))))
    if not shape.on(DRAWN, 3, not picture) or art:
        make(line, "noFill")
    else:
        coloured(line, shape, LINE, LINE_SOLID, 0)
        dash = {1: "sysDash", 2: "sysDot", 3: "sysDashDot", 4: "sysDashDotDot", 5: "dot", 6: "dash", 7: "lgDash", 8: "dashDot",
                9: "lgDashDot", 10: "lgDashDotDot"}.get(number(shape, DASHES))
        if dash:
            make(line, "prstDash", val=dash)
        for name, end in ((START, "headEnd"), (END, "tailEnd")):
            tip = {1: "triangle", 2: "stealth", 3: "diamond", 4: "oval", 5: "arrow"}.get(number(shape, name))
            if tip:
                make(line, end, type=tip)
    if art and not shape.text:
        letters(el, shape, w, h)
    elif shape.text:
        texts(el, shape)
    return el


def turned(shape):
    """How far the shape is turned, in degrees."""
    return number(shape, TURNED) / 65536 % 360


def changes(shape):
    """What is done to the picture of the shape, as html_to_fb2.Pictures.placed takes it: the parts that are cut off, how
    far it is turned, how it is mirrored."""
    return tuple(number(shape, name) / 65536 for name in (0x102, 0x100, 0x103, 0x101)), turned(shape), shape.flip


def is_scheme(kinds, rules=False):
    """Whether loose shapes of these kinds are a scheme, such as boxes with lines between them. rules: all are lines across
    the page."""
    lines = sum(kind == "line" or "onnector" in kind for kind in kinds)
    return lines == len(kinds) and not rules or lines < len(kinds) and (lines > 0 or sum(kind != "rect" for kind in kinds) > 1)


def is_line(shape):
    kind = KINDS.get(shape.kind, "")
    return kind == "line" or "onnector" in kind


def sideways(shape):
    return 45 <= turned(shape) < 135 or 225 <= turned(shape) < 315


def numbers_of(value, pair):
    """The numbers, or pairs of them, in a list of an outline drawn by hand."""
    if isinstance(value, str):  # in RTF: the size of one, how many there are, and each of them
        parts = value.split(";")[2:][:MOST_POINTS]
        if pair:
            found = [re.findall(r"-?\d{1,9}", part) for part in parts]
            return [(int(part[0]), int(part[1])) for part in found if len(part) == 2]
        return [int(part) & 0xFFFF for part in parts if re.fullmatch(r"\s*\d{1,9}\s*", part)]
    if len(value) < 6:
        return []
    count, _, size = struct.unpack_from("<3H", value)
    size = 4 if size == 0xFFF0 else size
    form = {4: "<2h", 8: "<2i"}.get(size) if pair else {2: "<H"}.get(size)
    if form is None:
        return []
    count = min(count, (len(value) - 6) // size, MOST_POINTS)
    found = [struct.unpack_from(form, value, 6 + k * size) for k in range(count)]
    return found if pair else [part[0] for part in found]


def worked_out(value):
    """The results of the formulas of an outline, if each of them is only a sum of numbers; else None."""
    if not isinstance(value, bytes) or len(value) < 6 or struct.unpack_from("<H", value, 4)[0] != 8:
        return None
    count = min(struct.unpack_from("<H", value)[0], (len(value) - 6) // 8, MOST_POINTS)
    found = [struct.unpack_from("<H3h", value, 6 + k * 8) for k in range(count)]
    return None if any(way for way, *_ in found) else [a + b - c for _, a, b, c in found]


def own_outline(props, shape):
    """Put the outline of a shape drawn by hand into props; False if it has none that is understood."""
    corners = numbers_of(shape.props[CORNERS], True)
    steps = numbers_of(shape.props[STEPS], False) if isinstance(shape.props.get(STEPS), (bytes, str)) else []
    left, top = number(shape, LEFT), number(shape, TOP)
    wide, high = number(shape, RIGHT, 21600) - left, number(shape, BOTTOM, 21600) - top
    if any(min(corner) < -0x7FFF0000 for corner in corners):  # LibreOffice writes them as formulas, of one number each
        said = worked_out(shape.props.get(GUIDES))
        if said is None or any(value < -0x7FFF0000 and value & 0xFFFF >= len(said) for corner in corners for value in corner):
            return False
        corners = [tuple(said[value & 0xFFFF] if value < -0x7FFF0000 else value for value in corner) for corner in corners]
        wide, high = wide or max(x for x, _ in corners) - left, high or max(y for _, y in corners) - top
        wide, high = max(wide, 1), max(high, 1)
    if len(corners) < 2 or wide <= 0 or high <= 0:
        return False
    steps = steps or [0x4000] + [len(corners) - 1]
    path = etree.Element("{%s}path" % A, w=str(wide), h=str(high))
    at = 0

    def step(name, count):
        nonlocal at
        if at + count > len(corners):
            raise IndexError
        el = make(path, name)
        for x, y in corners[at:at + count]:
            make(el, "pt", x=x - left, y=y - top)
        at += count
    try:
        for part in steps:
            kind, count = part >> 13, part & 0x1FFF
            if kind == 0:
                for _ in range(count or 1):
                    step("lnTo", 1)
            elif kind == 1:
                for _ in range(count or 1):
                    step("cubicBezTo", 3)
            elif kind == 2:
                step("moveTo", 1)
            elif kind == 3:
                make(path, "close")
            elif kind == 5 and part >> 8 in (0xAA, 0xAB):  # no inside, no line
                path.set("fill" if part >> 8 == 0xAA else "stroke", "none" if part >> 8 == 0xAA else "0")
            elif kind == 5 and not 0xA7 <= part >> 8 <= 0xBF or kind > 5:
                return False  # arcs of ellipses and the like
    except IndexError:
        pass
    if len(path) < 2:
        return False
    make(make(props, "custGeom"), "pathLst").append(path)
    return True


def letters(el, shape, width, height):
    """Old WordArt, as text that fills the shape."""
    said = shape.said
    if not said:
        return
    name = written(shape.props.get(LETTERS_FONT)) or None
    font = office_shapes.Words(office_shapes.Theme()).font(name)
    size = max(4, min(400, height * 0.8, width / max(0.1, sum(map(font.width, said)))))
    body = make(el, "txBody")
    make(body, "bodyPr", wrap="none", anchor="ctr", lIns=0, tIns=0, rIns=0, bIns=0)
    par = make(body, "p")
    make(par, "pPr", algn="ctr")
    run = make(par, "r")
    look = make(run, "rPr", sz=round(size * 100))
    coloured(look, shape, FILL, FILL_SOLID, 0)
    if name:
        make(look, "latin", typeface=name)
    make(run, "t").text = said


def word_art(shape, size):
    """The drawing.Drawn of old WordArt that stands by itself."""
    import vml_shapes
    colours = []
    for name, shown, usual in ((FILL, shape.on(FILLED, 4), 0xFFFFFF), (LINE, shape.on(DRAWN, 3), 0)):
        value = shape.props.get(name, usual)
        value = value if isinstance(value, int) and not value >> 24 & 0xFF else usual
        colours.append("#%02x%02x%02x" % (value & 255, value >> 8 & 255, value >> 16 & 255) if shown else None)
    lines = re.split(r"[\r\n\x0b]+", written(shape.props.get(LETTERS)).strip())
    return vml_shapes.word_art("\n".join(" ".join(line.split()) for line in lines)[:1000], size[::-1] if sideways(shape) else size, turned(shape),
                               written(shape.props.get(LETTERS_FONT)), colours[0], max(0, min(1, number(shape, FILL_SOLID, 65536) / 65536)),
                               colours[1], shape.on(ART, 5, False), shape.on(ART, 4, False))


def word(parent, name, value=None, attribute="val"):
    el = etree.SubElement(parent, "{%s}%s" % (W, name))
    if value is not None:
        el.set("{%s}%s" % (W, attribute), str(value))
    return el


def texts(el, shape):
    """The paragraphs in the shape."""
    body = word(etree.SubElement(el, "txbx"), "txbxContent")
    usual = dict(zip(MARGINS, (91440, 45720, 91440, 45720)))
    make(el, "bodyPr", **{side: number(shape, name, usual[name]) for side, name in zip(("lIns", "tIns", "rIns", "bIns"), MARGINS)},
         anchor={1: "ctr", 2: "b", 4: "ctr", 5: "b"}.get(number(shape, ANCHOR), "t"))
    for source in shape.text:
        for p in [source] if source.tag in ("p", "h1", "h2", "h3", "h4", "h5", "h6") else source.iter("p", "li"):
            look = p.get("style") or ""
            par = word(body, "p")
            align = re.search(r"text-align:\s*(center|right|justify)", look)
            if align:
                word(word(par, "pPr"), "jc", {"justify": "both"}.get(align[1], align[1]))
            pieces(par, p, {"b": p.tag != "p"})


def pieces(par, el, look):
    look = dict(look)
    key = {"b": "b", "strong": "b", "i": "i", "em": "i", "u": "u", "s": "strike", "del": "strike"}.get(el.tag)
    if key:
        look[key] = True
    if el.tag in ("sup", "sub"):
        look["vertAlign"] = "superscript" if el.tag == "sup" else "subscript"
    style = el.get("style") or ""
    size = re.search(r"font-size:\s*([\d.]+pt)", style)
    if size:
        look["sz"] = round((points(size[1]) or 10) * 2)
    colour = re.search(r"(?:^|[;\s])color:\s*#([0-9a-fA-F]{6})", style)
    if colour:
        look["color"] = colour[1]
    family = re.search(r"font-family:\s*'?([^;']+)", style)
    if family:
        look["font"] = family[1].strip()

    def run(text):
        if not text:
            return
        r = word(par, "r")
        props = word(r, "rPr")
        for name, value in look.items():
            if name == "font":
                word(props, "rFonts", value, "ascii")
            elif value is True:
                word(props, name, "single" if name == "u" else None)
            elif value:
                word(props, name, value)
        for k, part in enumerate(text.split("\n")):
            if k:
                word(r, "br")
            word(r, "t").text = part
    run(el.text)
    for part in el:
        if part.tag == "br":
            run("\n")
        elif isinstance(part.tag, str):
            pieces(par, part, look)
        run(part.tail)


# ---------- what becomes of a drawing ----------
def is_wanted(shape, el, height):
    """Whether the drawing shape, with its element el, is kept as a picture; else its texts and pictures are kept one by
    one. The same rules as for .docx files."""
    parts = [part for part in shape.all() if not part.hidden]
    if not parts or sum(len(p.text_content()) for part in parts for p in part.text) > MOST_LETTERS:
        return False
    if any(next(p.iter("table", "img"), None) is not None for part in parts for p in part.text):
        return False
    said = any(part.text for part in parts)
    if shape.inside is None:
        return not said and not number(shape, PICTURE) and height <= MOST_HEIGHT and not shape.on(FLAGS, 5, False)
    return (said or height <= MOST_HEIGHT or any(number(part, PICTURE) for part in parts)) and group_wanted(el, said)


def group_wanted(el, said):
    """The same for the element of a group; said: whether there is text in it."""
    shapes, photos = [part for part in el.iter("sp")], [part for part in el.iter("pic")]
    plain = [part for part in shapes if Drawings.is_caption(part) or child(part, "spPr", "noFill") is not None
             and child(part, "spPr", "ln", "noFill") is not None]
    return not (len(photos) == 1 and len(plain) == len(shapes) or said and not photos and not Drawings.is_scheme(shapes)
                or not said and not shapes and len(photos) == 1)


def draw(shape, size, pictures=None, rules=False):
    """See drawn; what cannot be understood raises DrawingError."""
    try:
        return drawn(shape, size, pictures, rules)
    except DrawingError:
        raise
    except (ArithmeticError, AttributeError, LookupError, TypeError, ValueError, RecursionError, struct.error):  # damaged
        raise DrawingError(drawing.DRAWN) from None


def drawn(shape, size, pictures, rules):
    """The drawing.Drawn of the shape or group in the size (width, height) in points, or None if it is better kept as its
    texts and pictures. pictures(number): the file data of a picture that shapes show, or None. rules: lines across the page are drawn as
    well, which are found elsewhere in the text. Raises DrawingError."""
    if min(size) < 0 or max(size) < 4 or min(size) < 0.5 and shape.inside is None and not is_line(shape) and CORNERS not in shape.props or shape.hidden:
        return None
    if shape.said and shape.inside is None:
        return word_art(shape, size) if holds("heads") else None  # e-books and plain texts have its words
    if shape.inside is None and (is_rule(*size) and not rules or not shape.kind and CORNERS not in shape.props):
        return None
    el = element(shape, (0, 0, *size), pictures=pictures)
    if not is_wanted(shape, el, size[1]):
        return None
    if sideways(shape):
        raise DrawingError(drawing.DRAWN)
    return office_shapes.draw_shapes(el, size, None, lambda rid: pictures(int(rid)) if pictures else None, office_shapes.Words(office_shapes.Theme(), 10))
