"""Draws the charts of Word files (columns, bars, lines, areas, pies, points, nets) from the numbers that the file keeps
with them. The result is a picture, as for the other drawings."""
import math
import re

from lxml import etree

import drawing
import fb2_cancel
import office_shapes
import shape_outlines
from drawing import DrawingError, Page, Path, Pen
from office_shapes import Letters, Par, Run, child, name_of, whole, yes
from zip_limits import check_elements

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
KINDS = {"barChart": "bar", "bar3DChart": "bar", "lineChart": "line", "line3DChart": "line", "stockChart": "line", "areaChart": "area",
         "area3DChart": "area", "pieChart": "pie", "pie3DChart": "pie", "doughnutChart": "ring", "ofPieChart": "pie", "scatterChart": "points",
         "bubbleChart": "points", "radarChart": "net", "surfaceChart": "area", "surface3DChart": "area"}
MAX_POINTS = 20_000  # in one chart; more of them could not be told apart
MAX_SERIES = 255
GREY, LIGHT = (0.35, 0.35, 0.35), (0.85, 0.85, 0.85)


def val(el, name, usual=None):
    part = child(el, name) if el is not None else None
    return part.get("val", usual) if part is not None else usual


def number(text):
    try:
        found = float(text)
    except (TypeError, ValueError):
        return None
    return found if math.isfinite(found) and abs(found) < 1e300 else None


def text_in(el):
    """The text of a title, line by line."""
    lines = []
    for p in el.iter("{%s}p" % office_shapes.A):
        lines.append("".join(t.text or "" for t in p.iter("{%s}t" % office_shapes.A)))
    if not any(lines):
        lines = [v.text or "" for v in el.iter("{%s}v" % C)]
    return "\n".join(lines).strip()


def shown(value, form="General"):
    """The number as the file wants it shown; only the usual forms."""
    form = (form or "General").split(";")[0]
    form = re.sub(r"\\(.)|\[[^\]]*\]|_.|\*.", lambda m: m[1] or "", form)
    percent = "%" in form
    m = re.search(r"[#0, ]*[0#](?:\.([0#]+))?", form)
    if form.lower() in ("general", "@", "") or not m:
        if re.search("[dmy]{2}", form.lower()) and 1 <= value < 200000:
            return day(value, form)
        text = f"{value:.10g}"
        if "e" in text and abs(value) >= 1e-4:
            text = f"{value:.0f}"
        return text.replace("-", "−")
    digits = m[1] or ""
    text = f"{abs(value) * (100 if percent else 1):{',' if set(', ') & set(m[0].strip().split('.')[0]) else ''}.{min(len(digits), 10)}f}"
    while digits.endswith("#") and "." in text and text.endswith("0"):
        text, digits = text[:-1], digits[:-1]
    text = text.rstrip(".") if "." in text else text
    text = text.replace(",", " ") if " " in m[0].strip() else text
    before, after = (part.replace('"', "") for part in (form[:m.start()], form[m.end():]))
    minus = "−" if value < 0 and re.search("[1-9]", text) else ""
    return minus + before + text + after


def day(value, form):
    import datetime
    when = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=value)

    def part(m):
        kind, long = m[0][0].lower(), len(m[0])
        if kind == "y":
            return f"{when.year:04d}" if long > 2 else f"{when.year % 100:02d}"
        if kind == "m":
            return when.strftime("%b" if long == 3 else "%B") if long > 2 else f"{when.month:0{long}d}"
        if kind == "d":
            return when.strftime("%a" if long == 3 else "%A") if long > 2 else f"{when.day:0{long}d}"
        return f"{when.hour:02d}" if kind == "h" else f"{when.second:02d}"
    return re.sub(r"y+|m+|d+|h+|s+", part, form.replace('"', ""), flags=re.I)


def steps(low, high, count=6):
    """(least, greatest, step) of an axis that shows round numbers."""
    if high <= low:
        high = low + (abs(low) or 1)
    rough = (high - low) / max(1, count)
    size = 10 ** math.floor(math.log10(rough))
    step = next(size * n for n in (1, 2, 2.5, 5, 10) if size * n >= rough * 0.999)
    return math.floor(low / step + 1e-9) * step, math.ceil(high / step - 1e-9) * step, step


class Series:
    def __init__(self, el, kind, place, theme):
        self.kind, self.el = kind, el
        name = child(el, "tx")
        self.name = " ".join(v.text or "" for v in name.iter("{%s}v" % C)).strip() if name is not None else ""
        self.values, self.form = self.numbers(el, "yVal" if kind == "points" else "val")
        self.across = self.numbers(el, "xVal")[0] if kind == "points" else {}
        self.sizes = self.numbers(el, "bubbleSize")[0] if kind == "points" else {}
        self.names = self.texts(child(el, "xVal" if kind == "points" else "cat"))
        self.place = whole(val(el, "idx"), place)
        self.look = child(el, "spPr")
        self.theme = theme
        self.points = {whole(val(part, "idx"), -1): child(part, "spPr") for part in el if name_of(part) == "dPt"}

    @staticmethod
    def cached(el):
        """The numbers or texts that the file keeps, by their places; for several levels of names, the first."""
        found = {}
        for part in el.iter("{%s}pt" % C) if el is not None else ():
            n = whole(part.get("idx"), -1)
            if 0 <= n < MAX_POINTS and n not in found:
                v = child(part, "v")
                found[n] = v.text or "" if v is not None else ""
        return found

    def numbers(self, el, name):
        part = child(el, name)
        found = {n: number(text) for n, text in self.cached(part).items()}
        form = next((f.text for f in part.iter("{%s}formatCode" % C)), "General") if part is not None else "General"
        return {n: value for n, value in found.items() if value is not None}, form

    def texts(self, el):
        found = self.cached(el)
        form = next((f.text for f in el.iter("{%s}formatCode" % C)), None) if el is not None else None
        if form and form != "General":
            found = {n: shown(number(text), form) if number(text) is not None else text for n, text in found.items()}
        return found

    def paint(self, n=None, box=None):
        """(paint, how solid) of the series or of its point n; None if it is not filled."""
        for look in (self.points.get(n), self.look):
            for part in look if look is not None else ():
                kind = name_of(part)
                if kind == "noFill":
                    return None
                if kind in ("solidFill", "gradFill", "pattFill"):
                    shapes = office_shapes.Shapes(None, self.theme)
                    found = shapes.fill_of([part], box=box or (0, 0, 100, 100))
                    if found:
                        return found
        return usual_colour(self.theme, self.place if n is None else n), 1

    def pen(self, width=2.25):
        line = child(self.look, "ln") if self.look is not None else None
        if line is not None:
            if child(line, "noFill") is not None:
                return None
            pen, _ = office_shapes.Shapes(None, self.theme).pen_of(self.look, None)
            if pen is not None:
                return pen
            width = whole(line.get("w"), int(width * 12700)) / 12700
        paint = self.paint()
        colour = paint[0] if paint and isinstance(paint[0], tuple) else usual_colour(self.theme, self.place)
        return Pen(colour, width, 1, 1)


def usual_colour(theme, n):
    colour = office_shapes.rgb(theme.colours[f"accent{n % 6 + 1}"])
    turn = n // 6 % 4
    if turn:
        colour = tuple(c * (0.6, 0.8, 0.45)[turn - 1] + (0, 0.2, 0.1)[turn - 1] for c in colour)
    return colour


class Chart:
    def __init__(self, data, size, theme=None):
        check_elements(data, "The chart")
        try:
            root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
        except (etree.XMLSyntaxError, ValueError):
            raise DrawingError(drawing.DRAWN) from None
        self.root, self.theme = root, theme or office_shapes.Theme()
        self.width, self.height = size
        self.page = Page(self.width, self.height)
        self.words = office_shapes.Words(self.theme, 10)
        self.said = []
        body = child(root, "txPr")
        sizes = [whole(el.get("sz")) for el in body.iter("{%s}defRPr" % office_shapes.A) if el.get("sz")] if body is not None else []
        self.size = max(5, min(24, sizes[0] / 100)) if sizes else 9 if min(size) > 150 else 7

    # ---------- text ----------
    def letters(self, text, size=None, paint=GREY, bold=False, width=1e5, align="center"):
        run = Run(text, self.words.font(None, bold), size or self.size, paint)
        return Letters([Par([run], align)], width)

    def write(self, text, x, y, align="center", size=None, paint=GREY, bold=False, width=None, up=False, middle=True):
        """Write the text round (or beginning, ending at) the place x, y."""
        block = self.letters(text, size, paint, bold, width or 1e5, "center")
        page = self.page
        page.save()
        if up:
            page.transform((0, -1, 1, 0, x, y))
            x = y = 0
        room = block.width
        left = x - (room / 2 if align == "center" else room if align == "right" else 0)
        block.draw(page, left, y - (block.height / 2 if middle else 0), room)
        page.restore()
        self.said.append(text)

    def look_of(self, title):
        """(size, colour, bold) of the title."""
        props = next((el for el in title.iter("{%s}rPr" % office_shapes.A, "{%s}defRPr" % office_shapes.A) if el.get("sz")), None)
        size = max(5, min(40, whole(props.get("sz"), 1400) / 100)) if props is not None else None
        fill = next((child(el, "solidFill") for el in title.iter("{%s}rPr" % office_shapes.A, "{%s}defRPr" % office_shapes.A) if child(el, "solidFill") is not None), None)
        paint = self.theme.colour(fill) if fill is not None else None
        return size, paint[0] if paint else GREY, props is not None and yes(props.get("b"))

    # ---------- the whole ----------
    def draw(self):  # noqa: C901
        chart = child(self.root, "chart")
        plot = child(chart, "plotArea") if chart is not None else None
        if plot is None:
            raise DrawingError(drawing.DRAWN)
        ground = Path()
        ground.rect(0, 0, self.width, self.height)
        back = office_shapes.Shapes(None, self.theme).fill_of(child(self.root, "spPr"), box=(0, 0, self.width, self.height))
        if back:
            self.page.draw(ground, back[0], solid=back[1])
        self.groups = []
        count = 0
        for el in plot:
            kind = KINDS.get(name_of(el))
            if not kind:
                continue
            series = [Series(part, kind, count + n, self.theme) for n, part in enumerate(c for c in el if name_of(c) == "ser") if n < MAX_SERIES]
            series = [s for s in series if s.values]
            count += len(series)
            if series:
                self.groups.append((kind, el, series))
        if not self.groups or sum(len(s.values) for _, _, series in self.groups for s in series) > 4 * MAX_POINTS:
            raise DrawingError(drawing.DRAWN if not self.groups else drawing.TOO_MUCH)
        self.all = [s for _, _, series in self.groups for s in series]
        self.names = next((s.names for s in self.all if s.names), {})
        self.count = max(max(s.values) for s in self.all) + 1
        self.count = max(self.count, max(self.names, default=-1) + 1 if len(self.names) < MAX_POINTS else 0)
        margin = 6
        left, top, right, bottom = margin, margin, self.width - margin, self.height - margin
        title = child(chart, "title")
        text = text_in(title) if title is not None else ""
        if title is not None and not text and len(self.all) == 1:
            text = self.all[0].name
        if text and not yes(val(chart, "autoTitleDeleted")) or title is not None and text:
            size, paint, bold = self.look_of(title)
            size = size or self.size * 1.5
            block = self.letters(text, size, width=(right - left) * 0.9)
            self.write(text, self.width / 2, top, size=size, paint=paint, bold=bold, width=(right - left) * 0.9, middle=False)
            top += block.height + 6
        legend = child(chart, "legend")
        if legend is not None:
            left, top, right, bottom = self.legend(val(legend, "legendPos", "r"), left, top, right, bottom)
        kind = self.groups[0][0]
        if right - left < 20 or bottom - top < 20:
            left, top, right, bottom = margin, margin, self.width - margin, self.height - margin
        if kind in ("pie", "ring"):
            self.pies(left, top, right, bottom)
        elif kind == "net":
            self.net(left, top, right, bottom, plot)
        else:
            self.axes(plot, left, top, right, bottom)
        edge = child(self.root, "spPr")
        pen, _ = office_shapes.Shapes(None, self.theme).pen_of(edge, None) if edge is not None else (None, None)
        if pen is not None:
            self.page.draw(ground, pen=pen)
        self.page.stretches = True
        return drawing.finish(self.page, " ".join(" ".join(self.said).split())[:2000])

    def legend(self, place, left, top, right, bottom):
        kind, _, series = self.groups[0]
        if kind in ("pie", "ring"):
            entries = [(self.names.get(n, str(n + 1)), series[0].paint(n), "box") for n in range(self.count) if n in series[0].values]
        else:
            entries = [(s.name or f"Series {n + 1}", s.paint() if s.kind in ("bar", "area") else None, s) for n, s in enumerate(self.all)]
        entries = entries[:60]
        size, line = self.size, self.size * 1.6
        widths = [self.letters(name, width=self.width * 0.4).width + size * 2.6 for name, _, _ in entries]
        heights = [self.letters(name, width=self.width * 0.4).height for name, _, _ in entries]
        if place in ("t", "b"):
            rows, now, long = [], [], 0
            for n, wide in enumerate(widths):
                if now and long + wide > right - left:
                    rows.append((now, long))
                    now, long = [], 0
                now.append(n)
                long += wide
            rows.append((now, long))
            tall = line * len(rows) + 4
            y = top if place == "t" else bottom - tall + 4
            for row, long in rows:
                x = (left + right - long) / 2
                for n in row:
                    self.entry(entries[n], x, y + line / 2, heights[n])
                    x += widths[n]
                y += line
            return (left, top + tall, right, bottom) if place == "t" else (left, top, right, bottom - tall)
        wide = max(widths)
        high = sum(max(line, h) for h in heights)
        x = left if place == "l" else right - wide
        y = top if place == "tr" else max(top, (top + bottom - high) / 2)
        for n, entry in enumerate(entries):
            step = max(line, heights[n])
            self.entry(entry, x, y + step / 2, heights[n])
            y += step
        return (left + wide + 4, top, right, bottom) if place == "l" else (left, top, right - wide - 4, bottom)

    def entry(self, entry, x, y, tall):
        name, paint, how = entry
        size = self.size
        mark = Path()
        if paint is not None or how == "box":
            mark.rect(x, y - size * 0.35, size * 0.7, size * 0.7)
            if paint:
                self.page.draw(mark, paint[0] if isinstance(paint[0], tuple) else drawing.middle_colour(paint[0])[0], solid=paint[1])
        else:
            pen = how.pen()
            if pen is not None:
                mark.move(x, y)
                mark.line(x + size * 1.5, y)
                self.page.draw(mark, pen=pen)
            if pen is None or self.marked(how):
                self.sign(how, x + size * 0.75, y)
        self.write(name, x + size * 1.8, y, "left", width=self.width * 0.4)

    # ---------- pies and rings ----------
    def pies(self, left, top, right, bottom):
        kind, el, series = self.groups[0]
        rings = series if kind == "ring" else series[:1]
        r = min(right - left, bottom - top) / 2 * 0.92
        labels = self.labels(el, series[0])
        if labels and labels.get("place") in ("outEnd", "bestFit"):
            r *= 0.66 if labels["name"] else 0.82
        x, y = (left + right) / 2, (top + bottom) / 2
        hole = max(0.1, min(0.9, whole(val(el, "holeSize"), 50) / 100)) if kind == "ring" else 0
        start = whole(val(el, "firstSliceAng")) % 360 - 90
        for n, one in enumerate(rings):
            total = sum(abs(value) for value in one.values.values())
            if not total:
                continue
            outer, inner = (r * (hole + (1 - hole) * (n + part) / len(rings)) for part in (1, 0))
            angle = start
            labels = self.labels(el, one)
            for place in sorted(one.values):
                sweep = abs(one.values[place]) / total * 360
                if not sweep:
                    continue
                a, b = math.radians(angle), math.radians(sweep)
                part = Path()
                part.arc(x, y, outer, outer, a, b)
                if kind == "ring":
                    part.arc(x, y, inner, inner, a + b, -b, join=True)
                elif sweep < 360:
                    part.line(x, y)
                part.close()
                paint = one.paint(place, (x - outer, y - outer, 2 * outer, 2 * outer))
                if paint:
                    colour = paint[0] if isinstance(paint[0], tuple) else drawing.middle_colour(paint[0])[0]
                    self.page.draw(part, colour, pen=Pen((1, 1, 1), 0.75) if len(one.values) > 1 else None, solid=paint[1])
                text = self.label_text(labels, one, place, abs(one.values[place]) / total)
                if text:
                    outside = labels.get("place") == "outEnd" or labels.get("place") == "bestFit" and (sweep < 25 or labels["name"])
                    far = outer + self.size * 1.3 if outside else (outer + inner) / 2 if kind == "ring" else outer * 0.65
                    px, py = x + math.cos(a + b / 2) * far * (1.05 if outside else 1), y + math.sin(a + b / 2) * far
                    side = "center" if not outside or abs(px - x) < outer * 0.2 else "left" if px > x else "right"
                    self.write(text, px, py, side, width=max(self.size * 5, {"left": right - px, "right": px - left}.get(side, outer * 1.6)),
                               paint=GREY if outside else (0, 0, 0) if paint and sum(colour) > 1.7 else (1, 1, 1))
                angle += sweep

    def labels(self, group, series):
        """What stands at the points: {"value", "share", "name", "series": True, "place", "form"}, or None."""
        for el in (child(series.el, "dLbls"), child(group, "dLbls")):
            if el is None or yes(val(el, "delete")):
                continue
            found = {key: yes(val(el, name)) for key, name in (("value", "showVal"), ("share", "showPercent"), ("name", "showCatName"), ("series", "showSerName"))}
            if any(found.values()):
                form = child(el, "numFmt")
                found["place"] = val(el, "dLblPos", "bestFit")
                found["form"] = form.get("formatCode") if form is not None and not yes(form.get("sourceLinked")) else None
                return found
        return None

    def label_text(self, labels, series, n, part=None):
        if not labels or n not in series.values:
            return ""
        found = [series.name if labels["series"] else "", self.names.get(n, "") if labels["name"] else "",
                 shown(series.values[n], labels["form"] if labels["form"] and "%" not in labels["form"] or not labels["share"] and labels["form"] else series.form) if labels["value"] else "",
                 shown(part, labels["form"] if labels["form"] and "%" in labels["form"] else "0%") if labels["share"] and part is not None else ""]
        return "\n".join(text for text in found if text)

    # ---------- charts with axes ----------
    def axes(self, plot, left, top, right, bottom):  # noqa: C901
        axes = {val(el, "axId"): el for el in plot if name_of(el) in ("catAx", "valAx", "dateAx", "serAx")}
        flat = any(kind == "bar" and val(el, "barDir") == "bar" for kind, el, _ in self.groups)
        sides = []  # [value axis element, groups, the other axis element]
        for group in self.groups:
            ids = [part.get("val") for part in group[1] if name_of(part) == "axId"]
            found = [axes[i] for i in ids if i in axes]
            values = [el for el in found if name_of(el) == "valAx"]
            own = values[1] if group[0] == "points" and len(values) > 1 else values[0] if values else None
            other = next((el for el in found if el is not own), None)
            same = next((side for side in sides if side[0] is own), None)
            if same:
                same[1].append(group)
            else:
                sides.append([own, [group], other])
        sides = sides[:2]
        points = all(kind == "points" for kind, _, _ in self.groups)
        scales = [self.scale(axis, groups) for axis, groups, _ in sides]
        names_axis = sides[0][2]
        across = None
        if points:
            xs = [x for s in self.all for x in (s.across or {n: n + 1 for n in s.values}).values()]
            across = self.limits(names_axis, min(xs), max(xs), False)
        # Room for the names and numbers at the axes.
        titles = []
        for axis in [names_axis] + [side[0] for side in sides]:
            title = child(axis, "title") if axis is not None else None
            titles.append(text_in(title) if title is not None else "")
        gone = [axis is None or yes(val(axis, "delete")) or val(axis, "tickLblPos") == "none" for axis in [names_axis] + [side[0] for side in sides]]
        forms = []
        for axis, groups, _ in sides:
            form = child(axis, "numFmt") if axis is not None else None
            linked = form is None or yes(form.get("sourceLinked"))
            text = groups[0][2][0].form if linked else form.get("formatCode")
            forms.append("0%" if self.stacked(groups[0]) == "percentStacked" and (linked or "%" not in text) else text)
        value_texts = [[(v, shown(v, forms[n])) for v in self.marks(*scale)] for n, scale in enumerate(scales)]
        value_room = [max((self.letters(t).width for _, t in texts), default=0) + 5 if not gone[n + 1] else 3 for n, texts in enumerate(value_texts)]
        line = self.size * 1.35
        if flat:
            names_room = min((right - left) * 0.35, max((self.letters(self.name(n)).width for n in range(self.count)), default=0) + 6) if not gone[0] else 3
            if titles[0]:
                self.write(titles[0], left + line / 2, (top + bottom) / 2, up=True)
                left += line
            if titles[1]:
                self.write(titles[1], (left + names_room + right) / 2, bottom - line / 2)
                bottom -= line
            left += names_room
            bottom -= line if not gone[1] else 3
            right -= max(4, value_room[0] / 2)
        else:
            if titles[1]:
                self.write(titles[1], left + line / 2, (top + bottom) / 2, up=True)
                left += line
            if len(sides) > 1:
                if titles[2]:
                    self.write(titles[2], right - line / 2, (top + bottom) / 2, up=True)
                    right -= line
                right -= value_room[1]
            else:
                right -= 4
            left += value_room[0]
            if titles[0]:
                self.write(titles[0], (left + right) / 2, bottom - line / 2)
                bottom -= line
            slanted, every = False, 1
            if not gone[0]:
                if points:
                    bottom -= line
                else:
                    room = (right - left) / self.count
                    widest = max(self.letters(self.name(n), width=max(room, 1) if room > self.size * 3 else 1e5).width for n in range(self.count))
                    if widest <= room * 1.02 and room > self.size * 3:
                        bottom -= max(self.letters(self.name(n), width=room).height for n in range(self.count)) + 4
                    else:
                        slanted = True
                        widest = max(self.letters(self.name(n)).width for n in range(self.count))
                        every = max(1, math.ceil(self.size * 1.2 / max(room, 0.01)))
                        if widest <= room * every * 0.95:
                            slanted = False
                            bottom -= line
                        else:
                            bottom -= min((bottom - top) * 0.4, widest) + 4
            else:
                bottom -= 3
            top += self.size * 0.6
        if right - left < 10 or bottom - top < 10:
            raise DrawingError("is a chart with no room for its lines, so it was left out.")
        self.field = left, top, right, bottom
        back = child(plot, "spPr")
        ground = Path()
        ground.rect(left, top, right - left, bottom - top)
        fill = office_shapes.Shapes(None, self.theme).fill_of(back, box=(left, top, right - left, bottom - top)) if back is not None else None
        if fill:
            self.page.draw(ground, fill[0] if isinstance(fill[0], tuple) else drawing.middle_colour(fill[0])[0], solid=fill[1])

        def along(scale, value):  # from 0 to 1
            low, high, step, turned, log = scale
            if log:
                value, low, high = (math.log(max(v, 1e-300), log) for v in (value, low, high))
            place = (value - low) / (high - low)
            return 1 - place if turned else place
        self.along = along
        # Lines across the field, and the numbers.
        for n, (axis, _, _) in enumerate(sides):
            grid = axis is not None and child(axis, "majorGridlines") is not None
            for value, text in value_texts[n]:
                place = along(scales[n], value)
                mark = Path()
                if flat:
                    x = left + place * (right - left)
                    mark.move(x, top)
                    mark.line(x, bottom)
                else:
                    y = bottom - place * (bottom - top)
                    mark.move(left, y)
                    mark.line(right, y)
                if grid and n == 0:
                    self.page.draw(mark, pen=Pen(LIGHT, 0.75))
                if gone[n + 1]:
                    continue
                if flat:
                    self.write(text, x, bottom + line / 2 + 1)
                elif n == 0:
                    self.write(text, left - 4, y, "right")
                else:
                    self.write(text, right + 4, y, "left")
        if points and across:
            grid = names_axis is not None and child(names_axis, "majorGridlines") is not None
            form = child(names_axis, "numFmt") if names_axis is not None else None
            for value in self.marks(*across):
                x = left + along(across, value) * (right - left)
                if grid:
                    self.page.draw(shape_outlines.polygon((x, top), (x, bottom), closed=False), pen=Pen(LIGHT, 0.75))
                if not gone[0]:
                    self.write(shown(value, form.get("formatCode") if form is not None else None), x, bottom + line / 2 + 1)
        backwards = names_axis is not None and val(child(names_axis, "scaling"), "orientation") == "maxMin"
        between = any(kind == "bar" for kind, _, _ in self.groups) or any(axis is not None and val(axis, "crossBetween") != "midCat" for axis, _, _ in sides)

        def middle(n):  # of the place n of the names, from 0 to 1
            place = (n + 0.5) / self.count if between or self.count < 2 else n / (self.count - 1)
            return 1 - place if backwards else place
        if not points and not gone[0]:
            for n in range(self.count):
                if flat:
                    if n % max(1, math.ceil(self.size * 1.1 * self.count / (bottom - top))) == 0:
                        self.write(self.name(n), left - 5, bottom - middle(n) * (bottom - top), "right", width=max(20, left - 10))
                elif n % every == 0:
                    x = left + middle(n) * (right - left)
                    if slanted:
                        block = self.letters(self.name(n))
                        self.page.save()
                        self.page.transform((0, -1, 1, 0, x, bottom + 4))
                        block.draw(self.page, -min(block.width, 1e5), -block.height / 2, block.width)
                        self.page.restore()
                        self.said.append(self.name(n))
                    else:
                        self.write(self.name(n), x, bottom + 3, width=max((right - left) / self.count * every, self.size), middle=False)
        order = {"area": 0, "bar": 1, "line": 2, "points": 3}
        for n, kind, el, series in sorted(((n, *group) for n, side in enumerate(sides) for group in side[1]), key=lambda g: order[g[1]]):
            if kind == "bar":
                self.bars(el, series, scales[n], middle, flat)
            elif kind == "points":
                self.dots(el, series, scales[n], across)
            else:
                self.curves(kind, el, series, scales[n], middle)
        zero = along(scales[0], max(scales[0][0], min(scales[0][1], 0 if not scales[0][4] else scales[0][0])))
        if names_axis is not None and not yes(val(names_axis, "delete")):
            ends = ((left + zero * (right - left), top), (left + zero * (right - left), bottom)) if flat else \
                ((left, bottom - zero * (bottom - top)), (right, bottom - zero * (bottom - top)))
            self.page.draw(shape_outlines.polygon(*ends, closed=False), pen=Pen((0.6, 0.6, 0.6), 0.75))

    def name(self, n):
        return self.names.get(n, str(n + 1) if not self.names else "")

    @staticmethod
    def stacked(group):
        kind, el, _ = group
        return val(el, "grouping") if kind in ("bar", "area", "line") and val(el, "grouping") in ("stacked", "percentStacked") else ""

    def heaps(self, series, share):
        """For series that stand on each other: [{place: (from, to)}]."""
        up, down, found = {}, {}, []
        total = {}
        for one in series:
            for n, value in one.values.items():
                total[n] = total.get(n, 0) + abs(value)
        for one in series:
            now = {}
            for n, value in one.values.items():
                value = value / (total[n] or 1) if share else value
                heap = up if value >= 0 else down
                start = heap.get(n, 0)
                heap[n] = start + value
                now[n] = start, start + value
            found.append(now)
        return found

    def scale(self, axis, groups):
        low, high = [], []
        for group in groups:
            how = self.stacked(group)
            if how:
                values = [v for heap in self.heaps(group[2], how == "percentStacked") for pair in heap.values() for v in pair]
            else:
                values = [v for s in group[2] for v in s.values.values()]
            low.append(min(values))
            high.append(max(values))
        base = any(group[0] in ("bar", "area") or self.stacked(group) for group in groups)
        return self.limits(axis, min(low), max(high), base)

    def limits(self, axis, low, high, base):
        """(least, greatest, step, turned round, base of logarithms or 0) of an axis for values from low to high."""
        scaling = child(axis, "scaling") if axis is not None else None
        least, most, log = (number(val(scaling, name)) for name in ("min", "max", "logBase"))
        turned = val(scaling, "orientation") == "maxMin"
        if log and log > 1 and (least or low) > 0:
            first = least or log ** math.floor(math.log(low, log) + 1e-9)
            last = most or log ** math.ceil(math.log(max(high, first * log), log) - 1e-9)
            if last > first and math.log(last / first, log) < 60:
                return first, last, 0, turned, log
        if base or low > 0 and low < (high - low) * 5 or high < 0 and -high < (high - low) * 5:
            low, high = min(low, 0), max(high, 0)
        step = number(val(axis, "majorUnit")) if axis is not None else None
        first, last, usual = steps(least if least is not None else low, most if most is not None else high)
        if most is None and last - high < usual * 0.05 and high > 0 and not (base and abs(high - 1) < 1e-9):
            last += usual
        if least is None and low - first < usual * 0.05 and low < 0:
            first -= usual
        first, last = least if least is not None else first, most if most is not None else last
        if last <= first:
            last = first + (usual or 1)
        if not step or step <= 0 or (last - first) / step > 60:
            step = usual if (last - first) / usual <= 60 else (last - first) / 5
        return first, last, step, turned, 0

    @staticmethod
    def marks(low, high, step, turned, log):
        found = []
        if log:
            value = low
            while value <= high * 1.0001 and len(found) < 61:
                found.append(value)
                value *= log
            return found
        n = 0
        while low + n * step <= high + step * 1e-6 and n < 61:
            value = low + n * step
            found.append(0.0 if abs(value) < step * 1e-9 else value)
            n += 1
        return found

    def bars(self, el, series, scale, middle, flat):
        left, top, right, bottom = self.field
        how = val(el, "grouping")
        heaps = self.heaps(series, how == "percentStacked") if how in ("stacked", "percentStacked") else None
        gap = max(0, min(5, whole(val(el, "gapWidth"), 150) / 100))
        over = max(-1, min(1, whole(val(el, "overlap"), 100 if heaps else 0) / 100))
        count = 1 if heaps else len(series)
        place = 1 / self.count
        wide = place / (gap + count - (count - 1) * over)
        zero = max(scale[0], min(scale[1], 0)) if not scale[4] else scale[0]
        for k, one in enumerate(series):
            fb2_cancel.check()
            labels = self.labels(el, one)
            various = yes(val(el, "varyColors")) and len(self.all) == 1 and one.look is None
            pen = office_shapes.Shapes(None, self.theme).pen_of(one.look, None)[0] if one.look is not None else None
            for n, value in one.values.items():
                a, b = heaps[k][n] if heaps else (zero, value)
                a, b = (max(scale[0], min(scale[1], v)) for v in (a, b))
                start = middle(n) - wide * (count - (count - 1) * over) / 2 + (0 if heaps else k * wide * (1 - over))
                p, q = sorted((self.along(scale, a), self.along(scale, b)))
                w, h = right - left, bottom - top
                box = (left + p * w, bottom - (start + wide) * h, (q - p) * w, wide * h) if flat else (left + start * w, bottom - q * h, wide * w, (q - p) * h)
                paint = one.paint(n if various or n in one.points else None, box)
                bar = Path()
                bar.rect(0, 0, *box[2:])
                self.page.save()
                self.page.transform((1, 0, 0, 1, *box[:2]))
                self.page.draw(bar, paint[0] if paint else None, pen=pen, solid=paint[1] if paint else 1)
                self.page.restore()
                text = self.label_text(labels, one, n)
                if text:
                    inside = heaps or labels["place"] in ("ctr", "inEnd", "inBase")
                    colour = paint[0] if paint and isinstance(paint[0], tuple) else (1, 1, 1)
                    look = ((1, 1, 1) if sum(colour) < 1.5 else (0, 0, 0)) if inside else GREY
                    x, y = box[0] + box[2] / 2, box[1] + box[3] / 2
                    if not inside:
                        x, y = (box[0] + box[2] + 3, y) if flat else (x, box[1] - self.size * 0.7 if value >= 0 else box[1] + box[3] + self.size * 0.7)
                    self.write(text, x, y, "left" if flat and not inside else "center", paint=look)

    def curves(self, kind, el, series, scale, middle):
        left, top, right, bottom = self.field
        how = self.stacked((kind, el, series))
        heaps = self.heaps(series, how == "percentStacked") if how else None

        def at(n, value):
            value = max(scale[0], min(scale[1], value))
            return left + middle(n) * (right - left), bottom - self.along(scale, value) * (bottom - top)
        zero = max(scale[0], min(scale[1], 0)) if not scale[4] else scale[0]
        for k, one in enumerate(series):
            fb2_cancel.check()
            places = sorted(one.values)
            tops = [at(n, heaps[k][n][1] if heaps else one.values[n]) for n in places]
            if kind == "area":
                floor = [at(n, heaps[k][n][0] if heaps else zero) for n in reversed(places)]
                paint = one.paint(None, (left, top, right - left, bottom - top))
                if paint and len(places) > 1:
                    self.page.draw(shape_outlines.polygon(*tops, *floor), paint[0] if isinstance(paint[0], tuple) else drawing.middle_colour(paint[0])[0], solid=paint[1])
            else:
                pen = one.pen()
                spans = val(child(self.root, "chart"), "dispBlanksAs", "gap") == "span"
                now = []
                for n, point in list(zip(places, tops)) + [(None, None)]:
                    if n is None or now and not spans and n != now[-1][0] + 1:
                        self.curve([p for _, p in now], pen, yes(val(one.el, "smooth")))
                        now = []
                    now.append((n, point))
                if self.marked(one, el):
                    for x, y in tops:
                        self.sign(one, x, y)
            labels = self.labels(el, one)
            for n, (x, y) in zip(places, tops) if labels else ():
                self.write(self.label_text(labels, one, n), x, y - self.size * 0.8)

    def curve(self, points, pen, smooth):
        if len(points) < 2 or pen is None:
            return
        path = Path()
        path.move(*points[0])
        for n in range(1, len(points)):
            if not smooth:
                path.line(*points[n])
                continue
            (ax, ay), (bx, by) = points[n - 1], points[n]
            before, after = points[max(0, n - 2)], points[min(len(points) - 1, n + 1)]
            path.curve(ax + (bx - before[0]) / 6, ay + (by - before[1]) / 6, bx - (after[0] - ax) / 6, by - (after[1] - ay) / 6, bx, by)
        self.page.draw(path, pen=pen)

    def marked(self, series, group=None):
        symbol = val(child(series.el, "marker"), "symbol")
        if symbol:
            return symbol != "none"
        return series.kind == "points" or group is not None and yes(val(group, "marker")) and child(series.el, "marker") is None and len(series.values) < 60

    def sign(self, series, x, y, size=None):
        marker = child(series.el, "marker")
        size = size or max(2, min(20, whole(val(marker, "size"), 6)))
        look = child(marker, "spPr") if marker is not None else None
        fill = office_shapes.Shapes(None, self.theme).fill_of(look, box=(0, 0, 9, 9)) if look is not None else None
        line = series.pen()
        colour = fill[0] if fill and isinstance(fill[0], tuple) else line.paint if line is not None else usual_colour(self.theme, series.place)
        name = {"square": "rect", "diamond": "diamond", "triangle": "triangle", "star": "star5", "x": "mathMultiply", "plus": "plus"}.get(val(marker, "symbol"), "ellipse")
        for path, _, _ in shape_outlines.ready_made(name, size, size, {}):
            self.page.draw(path.moved((1, 0, 0, 1, x - size / 2, y - size / 2)), colour)

    def dots(self, el, series, scale, across):
        left, top, right, bottom = self.field
        joined = val(el, "scatterStyle", "lineMarker") != "marker" and name_of(el) == "scatterChart"
        largest = max((abs(v) for s in series for v in s.sizes.values()), default=0)
        for one in series:
            fb2_cancel.check()
            places = []
            for n in sorted(one.values):
                x = one.across.get(n) if one.across else n + 1
                if x is not None:
                    places.append((n, left + self.along(across, max(across[0], min(across[1], x))) * (right - left),
                                   bottom - self.along(scale, max(scale[0], min(scale[1], one.values[n]))) * (bottom - top)))
            pen = one.pen(1.5) if joined else None
            self.curve([p[1:] for p in places], pen, yes(val(one.el, "smooth")))
            labels = self.labels(el, one)
            for n, x, y in places:
                if one.sizes and largest:
                    r = math.sqrt(abs(one.sizes.get(n, 0)) / largest) * min(right - left, bottom - top) * 0.12
                    paint = one.paint(n if n in one.points else None)
                    if r and paint:
                        self.page.draw(shape_outlines.oval(x - r, y - r, 2 * r, 2 * r), paint[0] if isinstance(paint[0], tuple) else drawing.middle_colour(paint[0])[0], solid=min(paint[1], 0.75))
                elif self.marked(one):
                    self.sign(one, x, y)
                text = self.label_text(labels, one, n)
                if text:
                    self.write(text, x + self.size * 0.6, y, "left")

    # ---------- nets ----------
    def net(self, left, top, right, bottom, plot):
        _, el, series = self.groups[0]
        axis = next((a for a in plot if name_of(a) == "valAx"), None)
        scale = self.scale(axis, self.groups[:1])
        x, y = (left + right) / 2, (top + bottom) / 2
        r = min(right - left, bottom - top) / 2 - self.size * 2
        if r < 5:
            raise DrawingError(drawing.DRAWN)

        def at(n, part):
            angle = -math.pi / 2 + n * math.tau / self.count
            return x + math.cos(angle) * r * part, y + math.sin(angle) * r * part

        def along(value):
            return max(0, min(1, (value - scale[0]) / (scale[1] - scale[0])))
        for value in self.marks(*scale):
            self.page.draw(shape_outlines.polygon(*(at(n, along(value)) for n in range(self.count))), pen=Pen(LIGHT, 0.75))
            self.write(shown(value, series[0].form), x - 3, y - r * along(value), "right", size=self.size * 0.85)
        for n in range(self.count):
            self.page.draw(shape_outlines.polygon((x, y), at(n, 1), closed=False), pen=Pen(LIGHT, 0.75))
            px, py = at(n, 1.08)
            self.write(self.name(n), px, py, "center" if abs(px - x) < r * 0.1 else "left" if px > x else "right")
        for one in series:
            points = [at(n, along(one.values[n])) for n in sorted(one.values) if n < self.count]
            if val(el, "radarStyle") == "filled":
                paint = one.paint()
                if paint:
                    self.page.draw(shape_outlines.polygon(*points), paint[0] if isinstance(paint[0], tuple) else drawing.middle_colour(paint[0])[0], solid=min(paint[1], 0.6))
            else:
                pen = one.pen()
                if pen is not None:
                    self.page.draw(shape_outlines.polygon(*points), pen=pen)
                if self.marked(one, el):
                    for px, py in points:
                        self.sign(one, px, py)


def draw_chart(data, size, theme=None):
    """The drawing.Drawn of the chart in the XML file data, in the size (width, height) in points."""
    width, height = size
    if not width or not height or not 20 <= min(width, height) or max(width, height) > 5000:
        width, height = 360, 216
    try:
        return Chart(data, (width, height), theme).draw()
    except DrawingError:
        raise
    except Exception:  # Cancel (not an Exception) goes through
        raise DrawingError(drawing.DRAWN) from None
