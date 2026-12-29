"""Charts and drawn shapes of OpenDocument files (ODT). Each becomes the element that a .docx file has for it, which
office_chart and office_shapes draw."""
import math
import re

from lxml import etree

import drawing
import office_shapes
import old_shapes
import svg_drawing
from book_extras import holds, is_rule, points
from drawing import DrawingError
from old_shapes import EMU, KINDS, A, make, texts
from office_shapes import child
from word_drawing import MOST_HEIGHT, MOST_LETTERS

DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
CHART = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0"
STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
XLINK = "http://www.w3.org/1999/xlink"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MOST_CELLS = 100_000  # of the table that belongs to a chart
MOST_PARTS = 2000  # shapes in one drawing
OTHER_KINDS = {
    "rectangle": "rect", "round-rectangle": "roundRect", "isosceles-triangle": "triangle", "right-triangle": "rtTriangle", "cross": "plus",
    "ring": "donut", "paper": "foldedCorner", "smiley": "smileyFace", "forbidden": "noSmoking", "pentagon-right": "homePlate",
    "flowchart-data": "flowChartInputOutput", "flowchart-card": "flowChartPunchedCard", "flowchart-or": "flowChartOr",
    "flowchart-stored-data": "flowChartOnlineStorage", "flowchart-sequential-access": "flowChartMagneticTape",
    "flowchart-direct-access-storage": "flowChartMagneticDrum", "rectangular-callout": "wedgeRectCallout",
    "round-rectangular-callout": "wedgeRoundRectCallout", "round-callout": "wedgeEllipseCallout", "cloud-callout": "cloudCallout",
    "bang": "irregularSeal1", "circular-arrow": "circularArrow", "lightning": "lightningBolt", "block-arc": "blockArc", "star12": "star12"}


def q(ns, name):
    return f"{{{ns}}}{name}"


# ---------- charts ----------
class ChartFile:
    """A chart of an OpenDocument file as the XML of a chart in a .docx file."""

    def __init__(self, root):
        self.root = root
        self.chart = next(root.iter(q(CHART, "chart")), None)
        self.styles = {el.get(q(STYLE, "name")): el for el in root.iter(q(STYLE, "style"))}
        self.rows = []
        cells = 0
        table = self.chart.find(q(TABLE, "table")) if self.chart is not None else None
        for row in table.iter(q(TABLE, "table-row")) if table is not None else ():
            found = []
            for cell in row:
                if cell.tag in (q(TABLE, "table-cell"), q(TABLE, "covered-table-cell")):
                    value = cell.get(q(OFFICE, "value")) or "", " ".join("".join(cell.itertext()).split())
                    times = min(1000, whole(cell.get(q(TABLE, "number-columns-repeated")), 1))
                    cells += times
                    if cells > MOST_CELLS:
                        return
                    found += [value] * times
            self.rows += [found] * min(1000, whole(row.get(q(TABLE, "number-rows-repeated")), 1))
            if len(self.rows) > MOST_CELLS:
                return

    def cells(self, address):
        """The cells, as (value, text), of an address such as "local-table.$B$2:.$B$5"."""
        found = []
        for part in (address or "").split()[:50]:
            ends = re.findall(r"\$?([A-Z]{1,3})\$?(\d{1,6})(?=[:\s]|$)", part)
            if not ends:
                continue
            (left, top), (right, bottom) = ((column(letters), int(row) - 1) for letters, row in (ends[0], ends[-1]))
            for row in range(max(0, top), min(bottom + 1, len(self.rows))):
                found += [self.rows[row][k] if k < len(self.rows[row]) else ("", "") for k in range(left, min(right, left + 5000) + 1)]
        return found[:MOST_CELLS]

    def said(self, el, name, usual=None):
        """A property of the style of the element."""
        style = self.styles.get(el.get(q(CHART, "style-name"))) if el is not None else None
        for props in style if style is not None else ():
            for key, value in props.attrib.items():
                if key.rsplit("}", 1)[-1] == name:
                    return value
        return usual

    def look(self, parent, el, line):
        """The colours of the element, as <c:spPr>."""
        props = part(parent, "spPr")
        fill, stroke = self.said(el, "fill", "solid"), self.said(el, "stroke", "solid")
        colour = self.said(el, "stroke-color" if line else "fill-color")
        if fill == "none" and not line:
            make(props, "noFill")
        elif not line:
            painted(props, colour)
        if line or stroke != "none":
            pen = make(props, "ln", w=round(max(points(self.said(el, "stroke-width")) or 0, 0.75 if not line else 1.5) * EMU))
            if line and stroke == "none":
                make(pen, "noFill")
            else:
                painted(pen, self.said(el, "stroke-color"))
        else:
            make(make(props, "ln"), "noFill")
        return props

    def xml(self):
        chart = self.chart
        area = chart.find(q(CHART, "plot-area")) if chart is not None else None
        if area is None:
            return None
        root = etree.Element(q(C, "chartSpace"), nsmap={"c": C, "a": A})
        whole_chart = part(root, "chart")
        title = chart.find(q(CHART, "title"))
        if title is not None:
            self.words(part(whole_chart, "title"), title)
        part(whole_chart, "autoTitleDeleted", 0 if title is not None else 1)
        plot = part(whole_chart, "plotArea")
        kind = (chart.get(q(CHART, "class")) or "").rpartition(":")[2]
        axes = area.findall(q(CHART, "axis"))
        names = next((axis for axis in axes if axis.get(q(CHART, "dimension")) == "x"), None)
        numbers = next((axis for axis in axes if axis.get(q(CHART, "dimension")) == "y"), None)
        labels = names.find(q(CHART, "categories")) if names is not None else None
        labels = [text or value for value, text in self.cells(labels.get(q(TABLE, "cell-range-address")))] if labels is not None else []
        across = self.said(area, "vertical") == "true"
        together = "percentStacked" if self.said(area, "percentage") == "true" else "stacked" if self.said(area, "stacked") == "true" else ""
        groups = {}
        for n, series in enumerate(area.findall(q(CHART, "series"))[:200]):
            own = (series.get(q(CHART, "class")) or "").rpartition(":")[2] or kind
            made = {"bar": "barChart", "line": "lineChart", "area": "areaChart", "circle": "pieChart", "ring": "doughnutChart",
                    "scatter": "scatterChart", "bubble": "bubbleChart", "radar": "radarChart", "filled-radar": "radarChart", "stock": "lineChart"}.get(own)
            if made is None:
                return None
            if made not in groups:
                group = groups[made] = part(plot, made)
                if made == "barChart":
                    part(group, "barDir", "bar" if across else "col")
                if made in ("barChart", "lineChart", "areaChart"):
                    part(group, "grouping", together or ("clustered" if made == "barChart" else "standard"))
                    if together and made == "barChart":
                        part(group, "overlap", 100)
                if made == "radarChart":
                    part(group, "radarStyle", "filled" if own == "filled-radar" else "marker")
            self.series(groups[made], n, series, made, labels)
        for made, group in groups.items():
            if made in ("pieChart", "doughnutChart"):
                continue
            for number in (1, 2):
                part(group, "axId", number)
        if not groups:
            return None
        points_only = "scatterChart" in groups or "bubbleChart" in groups
        for number, axis, usual in ((1, names, "valAx" if points_only else "catAx"), (2, numbers, "valAx")):
            el = part(plot, usual)
            part(el, "axId", number)
            scale = part(el, "scaling")
            part(scale, "orientation", "maxMin" if self.said(axis, "reverse-direction") == "true" else "minMax")
            for end, name in (("max", "maximum"), ("min", "minimum")):
                if re.fullmatch(r"-?\d{1,15}(\.\d{1,15})?", self.said(axis, name) or ""):
                    part(scale, end, self.said(axis, name))
            part(el, "delete", 1 if axis is None or self.said(axis, "display-label") == "false" else 0)
            part(el, "axPos", ("b" if number == 1 else "l") if not across else ("l" if number == 1 else "b"))
            if axis is not None and any(grid.get(q(CHART, "class"), "major") == "major" for grid in axis.findall(q(CHART, "grid"))):
                part(el, "majorGridlines")
            named = axis.find(q(CHART, "title")) if axis is not None else None
            if named is not None:
                self.words(part(el, "title"), named)
            part(el, "crossAx", 3 - number)
        legend = chart.find(q(CHART, "legend"))
        if legend is not None:
            place = legend.get(q(CHART, "legend-position")) or "end"
            part(part(whole_chart, "legend"), "legendPos", {"bottom": "b", "top": "t", "start": "l"}.get(place, "r"))
        return etree.tostring(root)

    def words(self, parent, title):
        text = part(part(parent, "tx"), "rich")
        for p in title.iter(q(TEXT, "p")):
            run = make(make(text, "p"), "r")
            size = points(self.said(title, "font-size"))
            look = make(run, "rPr", sz=round((size or 13) * 100), b=int(self.said(title, "font-weight") == "bold"))
            painted(look, self.said(title, "color", "#595959"))
            make(run, "t").text = " ".join("".join(p.itertext()).split())[:500]

    def series(self, group, n, series, kind, labels):
        el = part(group, "ser")
        part(el, "idx", n)
        part(el, "order", n)
        name = self.cells(series.get(q(CHART, "label-cell-address")))
        if name:
            part(part(el, "tx"), "v").text = name[0][1] or name[0][0]
        self.look(el, series, kind in ("lineChart", "scatterChart", "radarChart"))
        if kind in ("lineChart", "scatterChart", "radarChart") and self.said(series, "symbol-type", "none") == "none":
            part(part(el, "marker"), "symbol", "none")
        at = 0
        for point in series.findall(q(CHART, "data-point"))[:1000]:
            if self.said(point, "fill-color") and kind not in ("lineChart", "scatterChart", "radarChart"):
                own = part(el, "dPt")
                part(own, "idx", at)
                self.look(own, point, False)
            at += min(10000, whole(point.get(q(CHART, "repeated")), 1))
        if self.said(series, "data-label-number", "none") != "none":
            shown = part(el, "dLbls")
            part(shown, "showVal", int(self.said(series, "data-label-number") in ("value", "value-and-percentage")))
            part(shown, "showPercent", int("percentage" in self.said(series, "data-label-number")))
        places = [self.cells(domain.get(q(TABLE, "cell-range-address"))) for domain in series.findall(q(CHART, "domain"))]
        values = self.cells(series.get(q(CHART, "values-cell-range-address")))
        points_only = kind in ("scatterChart", "bubbleChart")
        if points_only and places:
            self.numbers(part(el, "xVal"), places[-1])
        elif points_only:
            first = next((other for other in series.getparent().findall(q(CHART, "series")) if other.find(q(CHART, "domain")) is not None), None)
            self.numbers(part(el, "xVal"), self.cells(first.find(q(CHART, "domain")).get(q(TABLE, "cell-range-address"))) if first is not None
                         else [(str(k + 1), "") for k in range(len(values))])
        elif labels:
            cache = part(part(part(el, "cat"), "strRef"), "strCache")
            for k, label in enumerate(labels):
                part(part(cache, "pt", idx=k), "v").text = label
        self.numbers(part(el, "yVal" if points_only else "val"), places[0] if kind == "bubbleChart" and len(places) > 1 else values)
        if kind == "bubbleChart":
            self.numbers(part(el, "bubbleSize"), values)

    @staticmethod
    def numbers(parent, cells):
        cache = part(part(parent, "numRef"), "numCache")
        for k, (value, _) in enumerate(cells):
            if re.fullmatch(r"-?\d{1,300}(\.\d{1,300})?([eE][+-]?\d{1,3})?", value):
                part(part(cache, "pt", idx=k), "v").text = value


def part(parent, name, /, value=None, **said):
    el = etree.SubElement(parent, q(C, name), {key: str(one) for key, one in said.items()})
    if value is not None:
        el.set("val", str(value))
    return el


def painted(parent, colour, solid=1):
    m = re.fullmatch(r"#([0-9a-fA-F]{6})", colour or "")
    paint = make(make(parent, "solidFill"), "srgbClr", val=m[1] if m else "000000")
    if 0 <= solid < 1:
        make(paint, "alpha", val=round(solid * 100000))


def whole(text, usual=0):
    return int(text) if text and re.fullmatch(r"\d{1,9}", text) else usual


def column(letters):
    found = 0
    for letter in letters:
        found = found * 26 + ord(letter) - 64
    return found - 1


def chart_xml(root):
    """The XML of the chart in root (the content.xml of a chart), as a .docx file has it, or None if it holds none."""
    try:
        return ChartFile(root).xml()
    except (ArithmeticError, AttributeError, LookupError, TypeError, ValueError):  # damaged
        return None


# ---------- shapes ----------
class Shapes:
    """Makes the elements for shapes. reader: the odt_to_fb2 reader, which knows the styles and reads the texts."""

    def __init__(self, reader):
        self.reader, self.count, self.letters, self.pictures = reader, 0, 0, []

    def said(self, el, name, usual=None):
        value = self.reader.prop("graphic", el.get(q(DRAW, "style-name")), "drawn " + name)
        usual_style = self.reader.styles.get(("graphic", None))
        return value if value is not None else usual_style.props.get("drawn " + name, usual) if usual_style else usual

    def box(self, el):
        """(left, top, width, height, how far it is turned in degrees) in points, or None."""
        ends = [points(el.get(q(SVG, name))) for name in ("x1", "y1", "x2", "y2")]
        if None not in ends:
            return min(ends[0], ends[2]), min(ends[1], ends[3]), abs(ends[2] - ends[0]), abs(ends[3] - ends[1]), 0
        x, y, w, h = (points(el.get(q(SVG, name))) for name in ("x", "y", "width", "height"))
        if w is None or h is None:
            return None
        way = el.get(q(DRAW, "transform")) or ""
        turn = re.search(r"rotate\s*\(\s*(-?[\d.]{1,20}(?:e-?\d+)?)\s*\)", way)
        move = re.search(r"translate\s*\(\s*(-?[\d.]+[a-z]*)[\s,]+(-?[\d.]+[a-z]*)\s*\)", way)
        if not turn or not move:
            return x or 0, y or 0, w, h, 0
        angle = float(turn[1])
        dx, dy = (points(length) or 0 for length in move.groups())
        cx, cy = w / 2 * math.cos(angle) + h / 2 * math.sin(angle) + dx, h / 2 * math.cos(angle) - w / 2 * math.sin(angle) + dy
        return cx - w / 2, cy - h / 2, w, h, -math.degrees(angle) % 360

    def element(self, el, level=0):
        """The element of a .docx file for the shape el, or None."""
        name = el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""
        self.count += 1
        if self.count > MOST_PARTS or level > 20:
            return None
        if name == "a":
            return next((found for part in el if (found := self.element(part, level + 1)) is not None), None)
        if name == "g":
            group = etree.Element("grpSp")
            etree.SubElement(group, "grpSpPr")
            for inner in el:
                made = self.element(inner, level + 1)
                if made is not None:
                    group.append(made)
            return group if len(group) > 1 else None
        box = self.box(el)
        if name not in ("rect", "ellipse", "circle", "line", "connector", "custom-shape", "path", "polygon", "polyline", "frame", "regular-polygon") \
                or box is None or box[2] < 0 or box[3] < 0 or max(map(abs, box[:4])) > 10000:
            return None
        if name == "frame":
            return self.frame(el, box)
        made = etree.Element("sp")
        props = make(made, "spPr")
        geometry = el.find(q(DRAW, "enhanced-geometry"))
        flip = [geometry is not None and geometry.get(q(DRAW, "mirror-" + way)) == "true" for way in ("horizontal", "vertical")]
        straight = name == "line" or name == "connector" and (el.get(q(DRAW, "type")) == "line" or not el.get(q(SVG, "d")))
        if straight:
            ends = [points(el.get(q(SVG, side))) or 0 for side in ("x1", "y1", "x2", "y2")]
            flip = [ends[2] < ends[0], ends[3] < ends[1]]
        self.place(props, box, flip)
        if straight:
            make(props, "prstGeom", prst="line")
        elif name in ("ellipse", "circle"):
            make(props, "prstGeom", prst="ellipse")
        elif name == "custom-shape":
            self.ready_made(props, geometry)
        elif not self.own(props, el):
            make(props, "prstGeom", prst="rect")
        self.look(props, el, straight or name in ("connector", "polyline"))
        self.text(made, el)
        return made

    @staticmethod
    def place(props, box, flip=(False, False)):
        at = make(props, "xfrm", rot=round(box[4] * 60000), flipH=int(flip[0]), flipV=int(flip[1]))
        make(at, "off", x=round(box[0] * EMU), y=round(box[1] * EMU))
        make(at, "ext", cx=round(box[2] * EMU), cy=round(box[3] * EMU))

    def frame(self, el, box):
        image = el.find(q(DRAW, "image"))
        if image is None:
            made = etree.Element("sp")
            props = make(made, "spPr")
            self.place(props, box)
            make(props, "prstGeom", prst="rect")
            self.look(props, el, False, usual="none")
            self.text(made, el.find(q(DRAW, "text-box")), el)
            return made
        made = etree.Element("pic")
        self.place(make(made, "spPr"), box)
        self.pictures.append((image.get(q(XLINK, "href")) or "").removeprefix("./"))
        make(make(made, "blipFill"), "blip").set(q(office_shapes.R, "embed"), str(len(self.pictures)))
        return made

    @staticmethod
    def ready_made(props, geometry):
        said = geometry.get(q(DRAW, "type")) or "" if geometry is not None else ""
        m = re.fullmatch(r"mso-spt(\d{1,3})", said)
        name = KINDS.get(int(m[1])) if m else said[6:] if said.startswith("ooxml-") else OTHER_KINDS.get(said) or re.sub(
            "-([a-z0-9])", lambda m: m[1].upper(), said.replace("flowchart", "flowChart"))
        numbers = re.findall(r"-?\d{1,9}(?:\.\d+)?", geometry.get(q(DRAW, "modifiers")) or "")[:10] if geometry is not None else []
        known = name and name != "rect" and re.fullmatch(r"[a-zA-Z0-9]{2,40}", name) and \
            office_shapes.shape_outlines.ready_made(name, 100, 100, {}) is not None
        if not known and name != "rect" and geometry is not None and drawn_path(props, geometry.get(q(DRAW, "enhanced-path")) or "", geometry.get(q(SVG, "viewBox"))):
            return
        values = make(make(props, "prstGeom", prst=name if known else "rect"), "avLst")
        if said.startswith("ooxml-"):
            for k, value in enumerate(numbers, 1):
                make(values, "gd", name=f"adj{k}", fmla=f"val {round(float(value))}")
        elif name == "roundRect" and numbers:
            make(values, "gd", name="adj", fmla=f"val {round(min(10800, max(0, float(numbers[0]))) / 21600 * 100000)}")

    @staticmethod
    def own(props, el):
        """The outline of a path or polygon."""
        corners = el.get(q(DRAW, "points"))
        path = el.get(q(SVG, "d"))
        if corners:
            numbers = re.findall(r"-?\d+(?:\.\d+)?", corners)[:40000]
            path = "M" + "L".join(" ".join(pair) for pair in zip(numbers[::2], numbers[1::2])) + ("Z" if el.tag.endswith("}polygon") else "")
        return bool(path) and drawn_path(props, path, el.get(q(SVG, "viewBox")))

    def look(self, props, el, line, usual="solid"):
        fill, stroke = self.said(el, "fill", usual), self.said(el, "stroke", usual)
        if line or fill == "none" or el.tag.endswith("}frame") and fill == "solid" and not self.said(el, "fill-color"):
            make(props, "noFill")
        else:
            solid = re.fullmatch(r"(\d{1,3}(?:\.\d+)?)%", self.said(el, "opacity") or "")
            painted(props, self.said(el, "fill-color", "#729fcf") if fill != "gradient" else self.said(el, "fill-color", "#dddddd"), float(solid[1]) / 100 if solid else 1)
        pen = make(props, "ln", w=round(min(100, max(0.5, points(self.said(el, "stroke-width")) or 0)) * EMU))
        if stroke == "none":
            make(pen, "noFill")
            return
        painted(pen, self.said(el, "stroke-color", "#3465a4"))
        if stroke == "dash":
            make(pen, "prstDash", val="dash")
        for name, end in (("marker-start", "headEnd"), ("marker-end", "tailEnd")):
            if self.said(el, name):
                tip = self.said(el, name).lower()
                make(pen, end, type="oval" if "circle" in tip else "diamond" if "square" in tip or "diamond" in tip else "triangle")

    def text(self, made, el, styled=None):
        """Put the paragraphs of el into the shape made."""
        found = [p for p in el if isinstance(p.tag, str) and p.tag in (q(TEXT, "p"), q(TEXT, "h"))] if el is not None else []
        if not any("".join(p.itertext()).strip() for p in found):
            return
        shape = old_shapes.Shape(props={}, place=(0, 0, 0, 0))
        reader = self.reader
        beside, reader.beside = reader.beside, None
        try:
            shape.text = [reader.paragraph(p)[1] for p in found]
        finally:
            reader.beside = beside
        self.letters += sum(len(p.text_content()) for p in shape.text)
        styled = styled if styled is not None else el
        shape.props[old_shapes.ANCHOR] = {"middle": 1, "bottom": 2}.get(self.said(styled, "textarea-vertical-align"), 0)
        for name, side in zip(old_shapes.MARGINS, ("left", "top", "right", "bottom")):
            space = points(self.said(styled, "padding-" + side) or self.said(styled, "padding"))
            if space is not None:
                shape.props[name] = round(space * EMU)
        texts(made, shape)


def drawn_path(props, path, view):
    """Put the outline of a path of SVG, or a simple one of OpenDocument, into props; False if that cannot be done."""
    if not re.fullmatch(r"[\d\s.,eEMLHVCSQTAZNFmlhvcsqtazn+-]{4,400000}", path):
        return False  # it counts with values of its own
    path = re.sub(r"[NFS](?=\s|$)", " ", path) if "N" in path else path
    try:
        outline = svg_drawing.outline(path)
    except (ValueError, IndexError):
        return False
    numbers = re.findall(r"-?\d+(?:\.\d+)?", view or "")
    if len(numbers) != 4 or len(outline.steps) < 2:
        return False
    left, top, wide, high = map(float, numbers)
    around = make(make(props, "custGeom"), "pathLst")
    el = make(around, "path", w=max(1, round(wide)), h=max(1, round(high)))
    for step in outline.steps:
        one = make(el, {"M": "moveTo", "L": "lnTo", "C": "cubicBezTo", "Z": "close"}[step[0]])
        for x, y in zip(step[1::2], step[2::2]):
            make(one, "pt", x=round(x - left), y=round(y - top))
    return True


def edges_of(el):
    """(left, top, right, bottom) of all shapes in the element, in points; None if there are none."""
    boxes = []
    for at in el.iter(q(A, "xfrm")):
        (x, y), (w, h) = ((int(one.get(a)) / EMU, int(one.get(b)) / EMU) for one, (a, b) in zip(at, (("x", "y"), ("cx", "cy"))))
        if 45 <= int(at.get("rot")) / 60000 % 180 < 135:
            x, y, w, h = x + (w - h) / 2, y + (h - w) / 2, h, w
        boxes.append((x, y, x + w, y + h))
    return tuple(pick(box[k] for box in boxes) for k, pick in enumerate((min, min, max, max))) if boxes else None


def draw(reader, els, data):
    """See drawn; what cannot be understood raises DrawingError."""
    try:
        return drawn(reader, els, data)
    except (ArithmeticError, AttributeError, LookupError, TypeError, ValueError, RecursionError):  # damaged
        raise DrawingError(drawing.DRAWN) from None


def is_word_art(el):
    """True for a shape that its words fill, as they fill old WordArt."""
    geometry = el.find(q(DRAW, "enhanced-geometry"))
    return geometry is not None and geometry.get(q(DRAW, "text-path")) == "true"


def word_art(shapes, el):
    """The drawing.Drawn of such a shape, or None if it says nothing."""
    import vml_shapes
    lines = [" ".join("".join(p.itertext()).split()) for p in el.iterfind(q(TEXT, "p"))]
    box = shapes.box(el)
    if not any(lines) or box is None:
        return None
    look = etree.Element("look")
    shapes.look(look, el, False)
    fill = child(look, "solidFill", "srgbClr")
    line = child(look, "ln", "solidFill", "srgbClr")
    alpha = child(fill, "alpha") if fill is not None else None
    style = el.find(q(TEXT, "p")).get(q(TEXT, "style-name"))
    marks = shapes.reader.text_format("paragraph", style)
    font = re.search(r"font-family:\s*'?([^;']+)", " ".join(str(part) for mark in marks if isinstance(mark, tuple) for part in mark))
    return vml_shapes.word_art("\n".join(lines)[:1000], box[2:4], box[4], font and font[1], fill is not None and "#" + fill.get("val"),
                               int(alpha.get("val")) / 100000 if alpha is not None else 1, line is not None and "#" + line.get("val"),
                               "b" in marks, "i" in marks)


def drawn(reader, els, data):
    """The drawing.Drawn of the shapes els of an ODT file, or None if they are better kept as their texts and pictures. One
    shape alone becomes a picture only without text. data(name): the file data of a picture. Raises DrawingError."""
    shapes = Shapes(reader)
    if len(els) == 1 and is_word_art(els[0]) and holds("heads"):  # e-books and plain texts have its words
        return word_art(shapes, els[0])
    made = [one for one in map(shapes.element, els) if one is not None]
    if not made or shapes.letters > MOST_LETTERS:
        return None
    root = made[0] if len(made) == 1 else etree.Element("grpSp")
    if len(made) > 1:
        etree.SubElement(root, "grpSpPr")
        root.extend(made)
    left, top, right, bottom = edges_of(root)
    size = right - left, bottom - top
    if root.tag != "grpSp":
        if shapes.letters or root.tag == "pic" or size[1] > MOST_HEIGHT or max(size) < 4 or \
                is_rule(*size) and not reader.in_head or els[0].tag.endswith("}frame"):
            return None
    elif max(size) < 4 or max(size) > 1500 or size[1] > MOST_HEIGHT and not shapes.letters or not old_shapes.group_wanted(root, shapes.letters):
        return None
    if root.tag == "grpSp":
        at = make(root[0], "xfrm")
        for name, x, y in (("off", left, top), ("chOff", left, top)):
            make(at, name, x=round(x * EMU), y=round(y * EMU))
        for name in ("ext", "chExt"):
            make(at, name, cx=round(size[0] * EMU), cy=round(size[1] * EMU))
    return office_shapes.draw_shapes(root, size, None, lambda rid: data(shapes.pictures[int(rid) - 1]),
                                     office_shapes.Words(office_shapes.Theme(), 12))
