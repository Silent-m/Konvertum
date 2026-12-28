"""The outlines of the shapes that office programs draw: the ready-made ones (rectangles, arrows, stars, signs of
flow charts, ...) by their names, and those that a file describes itself with points and formulas."""
import math
import re

from drawing import Path

TURN = 60000  # the files count angles in parts of a degree
MAX_GUIDES = 2000  # formulas in one shape
MAX_STEPS = 50_000  # points in one shape


def polygon(*points, closed=True):
    path = Path()
    for x, y in points:
        path.line(x, y)
    if closed:
        path.close()
    return path


def rounded(w, h, corners):
    """A rectangle whose corners (top left, top right, bottom right, bottom left) have the radii; one below 0 is cut."""
    path = Path()
    a, b, c, d = corners
    k = 0.5522847498

    def corner(x, y, ux, uy, vx, vy, r):  # from the point r before the corner along u to r behind it along v
        path.line(x - ux * abs(r), y - uy * abs(r))
        if r < 0:
            path.line(x + vx * -r, y + vy * -r)
        elif r:
            far = r * (1 - k)
            path.curve(x - ux * far, y - uy * far, x + vx * far, y + vy * far, x + vx * r, y + vy * r)
    corner(w, 0, 1, 0, 0, 1, b)
    corner(w, h, 0, 1, -1, 0, c)
    corner(0, h, -1, 0, 0, -1, d)
    corner(0, 0, 0, -1, 1, 0, a)
    path.close()
    return path


def star(w, h, count, inner, start=-math.pi / 2):
    points = []
    for n in range(count * 2):
        r = 1 if n % 2 == 0 else inner
        angle = start + n * math.pi / count
        points.append((w / 2 + w / 2 * r * math.cos(angle), h / 2 + h / 2 * r * math.sin(angle)))
    return polygon(*points)


def regular(w, h, count, start):
    points = [(math.cos(start + n * math.tau / count), math.sin(start + n * math.tau / count)) for n in range(count)]
    left, right = min(x for x, _ in points), max(x for x, _ in points)
    top, bottom = min(y for _, y in points), max(y for _, y in points)
    return polygon(*(((x - left) / (right - left) * w, (y - top) / (bottom - top) * h) for x, y in points))


def oval(x, y, w, h):
    path = Path()
    path.ellipse(x + w / 2, y + h / 2, w / 2, h / 2)
    return path


def arc(w, h, start, end, pie=False, chord=False):
    """The part of the ellipse from the angle start to end, in degrees clockwise."""
    sweep = (end - start) % 360 or 360
    path = Path()
    path.arc(w / 2, h / 2, w / 2, h / 2, math.radians(start), math.radians(sweep))
    if pie:
        path.line(w / 2, h / 2)
    if pie or chord:
        path.close()
    return path


def ring_part(w, h, start, end, thick):
    sweep = (end - start) % 360 or 360
    path = Path()
    path.arc(w / 2, h / 2, w / 2, h / 2, math.radians(start), math.radians(sweep))
    path.arc(w / 2, h / 2, max(0.01, w / 2 - thick), max(0.01, h / 2 - thick), math.radians(start + sweep), math.radians(-sweep), join=True)
    path.close()
    return path


def callout(base, w, h, tip):
    """The outline base (a Path round the middle) with a tip that points to a place outside it."""
    x, y = tip
    cx, cy = w / 2, h / 2
    if 0 <= x <= w and 0 <= y <= h:
        return base
    flat = base.box()
    angle = math.atan2(y - cy, x - cx)
    half = min(w, h) * 0.13
    nx, ny = -math.sin(angle) * half, math.cos(angle) * half
    # where the tip leaves the shape: on the box round it, or on the ellipse
    if any(step[0] == "C" for step in base.steps) and len(base.steps) < 8:
        r = 1 / math.hypot(math.cos(angle) / (w / 2), math.sin(angle) / (h / 2))
    else:
        r = min((w / 2) / max(1e-6, abs(math.cos(angle))), (h / 2) / max(1e-6, abs(math.sin(angle))))
    r *= 0.97
    px, py = cx + math.cos(angle) * r, cy + math.sin(angle) * r
    near = Path(polygon((px + nx, py + ny), (x, y), (px - nx, py - ny)).steps)
    return [base, near] if flat else base


def arrow_right(w, h, thick, head):
    """An arrow to the right: thick is the part of the height that its shaft takes, head the length of its head."""
    y1, y2, x = h * (1 - thick) / 2, h * (1 + thick) / 2, w - head
    return [(0, y1), (x, y1), (x, 0), (w, h / 2), (x, h), (x, y2), (0, y2)]


def turned(points, way, w, h):
    """Points for an arrow to the right (drawn in a box h wide and w high if it points up or down) for another way."""
    if way == "left":
        return [(w - x, y) for x, y in points]
    if way == "down":
        return [(y, x) for x, y in points]
    if way == "up":
        return [(y, h - x) for x, y in points]
    return points


def brace(w, h, left, curly, size, middle):
    path = Path()
    k = 0.5522847498
    r = min(size, h / 4 if curly else h / 2)
    x = w / 2 if curly else w
    mid = h * middle

    def bow(x0, y0, x1, y1, across_first):
        if across_first:
            path.curve(x0 + (x1 - x0) * k, y0, x1, y1 - (y1 - y0) * k, x1, y1)
        else:
            path.curve(x0, y0 + (y1 - y0) * k, x1 - (x1 - x0) * k, y1, x1, y1)
    # Drawn as an opening one, from the upper right end.
    path.move(w, 0)
    inner = w - x
    bow(w, 0, inner, r, True)
    if curly:
        path.line(inner, mid - r)
        bow(inner, mid - r, 0, mid, False)
        bow(0, mid, inner, mid + r, True)
    path.line(inner, h - r)
    bow(inner, h - r, w, h, False)
    return path if left else path.moved((-1, 0, 0, 1, w, 0))


def ready_made(name, w, h, said):  # noqa: C901
    """[(outline, "fill", "shade" or "" for how it is filled, whether its line is drawn)] of a ready-made shape in a box
    w wide and h high; said: {name of a value: number} that change its usual form. None for one that is not known."""
    s = min(w, h)

    def v(n, usual, low=0, high=100000):
        value = said.get(f"adj{n}", said.get("adj", usual) if n == 1 else usual)
        return max(low, min(high, value)) / 100000

    def one(path, line=True):
        return [(path, "fill", line)]

    def lines(*paths):
        return [(path, "", True) for path in paths]
    if name in ("rect", "flowChartProcess", "textNoShape", "actionButtonBlank"):
        return one(polygon((0, 0), (w, 0), (w, h), (0, h)))
    if name in ("line", "straightConnector1", "lineInv"):
        return lines(polygon((0, 0), (w, h), closed=False) if name != "lineInv" else polygon((0, h), (w, 0), closed=False))
    if name == "bentConnector2":
        return lines(polygon((0, 0), (w, 0), (w, h), closed=False))
    if name in ("bentConnector3", "bentConnector4", "bentConnector5"):
        x = w * said.get("adj1", 50000) / 100000
        if name == "bentConnector3":
            return lines(polygon((0, 0), (x, 0), (x, h), (w, h), closed=False))
        y = h * said.get("adj2", 50000) / 100000
        if name == "bentConnector4":
            return lines(polygon((0, 0), (x, 0), (x, y), (w, y), (w, h), closed=False))
        x2 = w * said.get("adj3", 50000) / 100000
        return lines(polygon((0, 0), (x, 0), (x, y), (x2, y), (x2, h), (w, h), closed=False))
    if name.startswith("curvedConnector"):
        path = Path()
        path.move(0, 0)
        if name == "curvedConnector2":
            path.curve(w / 2, 0, w, h / 2, w, h)
        else:
            x = w * said.get("adj1", 50000) / 100000
            path.curve(x / 2, 0, x, h / 4, x, h / 2)
            path.curve(x, h * 3 / 4, (x + w) / 2, h, w, h)
        return lines(path)
    if name in ("roundRect", "flowChartAlternateProcess"):
        r = s * v(1, 16667, 0, 50000)
        return one(rounded(w, h, (r,) * 4))
    if name in ("round1Rect", "round2SameRect", "round2DiagRect", "snip1Rect", "snip2SameRect", "snip2DiagRect", "snipRoundRect"):
        a, b = s * v(1, 16667, 0, 50000), s * v(2, 16667 if name in ("snip2DiagRect", "snipRoundRect") else 0, 0, 50000)
        cut = -1 if name.startswith("snip") else 1
        corners = {"round1Rect": (0, a, 0, 0), "snip1Rect": (0, a, 0, 0), "round2SameRect": (a, a, b, b), "snip2SameRect": (a, a, b, b),
                   "round2DiagRect": (a, b, a, b), "snip2DiagRect": (s * v(1, 0, 0, 50000), b, s * v(1, 0, 0, 50000), b)}.get(name)
        return one(rounded(w, h, [r * cut for r in corners] if corners else (a, -b, 0, 0)))
    if name in ("ellipse", "flowChartConnector"):
        return one(oval(0, 0, w, h))
    if name in ("triangle", "flowChartExtract"):
        return one(polygon((w * v(1, 50000), 0), (w, h), (0, h)))
    if name == "flowChartMerge":
        return one(polygon((0, 0), (w, 0), (w / 2, h)))
    if name == "rtTriangle":
        return one(polygon((0, 0), (w, h), (0, h)))
    if name in ("diamond", "flowChartDecision"):
        return one(polygon((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2)))
    if name in ("parallelogram", "flowChartInputOutput"):
        x = w / 5 if name.startswith("flow") else min(w, s * said.get("adj", 25000) / 100000)
        return one(polygon((x, 0), (w, 0), (w - x, h), (0, h)))
    if name == "trapezoid":
        x = min(w / 2, s * said.get("adj", 25000) / 100000)
        return one(polygon((x, 0), (w - x, 0), (w, h), (0, h)))
    if name == "flowChartManualOperation":
        return one(polygon((0, 0), (w, 0), (w * 0.8, h), (w * 0.2, h)))
    if name == "flowChartManualInput":
        return one(polygon((0, h / 5), (w, 0), (w, h), (0, h)))
    if name in ("homePlate", "flowChartOffpageConnector"):
        if name.startswith("flow"):
            return one(polygon((0, 0), (w, 0), (w, h * 0.8), (w / 2, h), (0, h * 0.8)))
        x = min(w, s * v(1, 50000, 0, 1e9))
        return one(polygon((0, 0), (w - x, 0), (w, h / 2), (w - x, h), (0, h)))
    if name == "chevron":
        x = min(w, s * v(1, 50000, 0, 1e9))
        return one(polygon((0, 0), (w - x, 0), (w, h / 2), (w - x, h), (0, h), (x, h / 2)))
    if name in ("hexagon", "flowChartPreparation"):
        x = w / 5 if name.startswith("flow") else min(w / 2, s * said.get("adj", 25000) / 100000)
        return one(polygon((x, 0), (w - x, 0), (w, h / 2), (w - x, h), (x, h), (0, h / 2)))
    if name == "octagon":
        return one(rounded(w, h, (-s * v(1, 29289, 0, 50000),) * 4))
    if name in ("pentagon", "heptagon", "decagon", "dodecagon"):
        count = {"pentagon": 5, "heptagon": 7, "decagon": 10, "dodecagon": 12}[name]
        return one(regular(w, h, count, -math.pi / 2 if count % 2 else -math.pi / 2 + math.pi / count * (count == 12)))
    if name in ("plus", "mathPlus"):
        x = s * v(1, 25000, 0, 50000)
        left, top, right, bottom = 0, 0, w, h
        if name == "mathPlus":
            left, top, right, bottom = w * 0.13, h * 0.13, w * 0.87, h * 0.87
            half = s * v(1, 23520, 0, 73490) / 2
            x1, x2, y1, y2 = w / 2 - half, w / 2 + half, h / 2 - half, h / 2 + half
        else:
            x1, x2, y1, y2 = x, w - x, x, h - x
        return one(polygon((x1, top), (x2, top), (x2, y1), (right, y1), (right, y2), (x2, y2), (x2, bottom), (x1, bottom), (x1, y2),
                           (left, y2), (left, y1), (x1, y1)))
    if name == "mathMinus":
        half = h * v(1, 23520) / 2
        return one(polygon((w * 0.13, h / 2 - half), (w * 0.87, h / 2 - half), (w * 0.87, h / 2 + half), (w * 0.13, h / 2 + half)))
    if name == "mathEqual":
        thick, gap = h * v(1, 23520) / 1, h * v(2, 11760) / 2
        return [(polygon((w * 0.13, y), (w * 0.87, y), (w * 0.87, y + thick), (w * 0.13, y + thick)), "fill", True)
                for y in (h / 2 - gap - thick, h / 2 + gap)]
    if name == "mathMultiply":
        cross = ready_made("mathPlus", w, h, {"adj1": said.get("adj1", 23520)})[0][0]
        cos = sin = math.sqrt(0.5)
        return one(cross.moved((cos, sin, -sin, cos, w / 2 - cos * w / 2 + sin * h / 2, h / 2 - sin * w / 2 - cos * h / 2)))
    m = re.fullmatch(r"star(\d+)", name)
    if m and 4 <= int(m[1]) <= 32:
        usual = {4: 12500, 5: 19098, 6: 28868, 7: 34601, 8: 37500, 10: 42533}.get(int(m[1]), 37500)
        return one(star(w, h, int(m[1]), 2 * v(1, usual, 0, 50000)))
    if name in ("irregularSeal1", "irregularSeal2"):
        return one(star(w, h, 12, 0.62))
    if name in ("rightArrow", "leftArrow", "upArrow", "downArrow", "notchedRightArrow", "stripedRightArrow"):
        way = {"leftArrow": "left", "upArrow": "up", "downArrow": "down"}.get(name, "right")
        long, high = (w, h) if way in ("left", "right") else (h, w)
        head = min(long, s * v(2, 50000, 0, 1e9))
        thick = v(1, 50000)
        points = arrow_right(long, high, thick, head)
        if name == "notchedRightArrow":
            points.append((thick * head / 2 * (high / high), high / 2))
        return one(polygon(*turned(points, way, w, h)))
    if name in ("leftRightArrow", "upDownArrow"):
        long, high = (w, h) if name == "leftRightArrow" else (h, w)
        head, thick = min(long / 2, s * v(2, 50000, 0, 1e9)), v(1, 50000)
        y1, y2 = high * (1 - thick) / 2, high * (1 + thick) / 2
        points = [(0, high / 2), (head, 0), (head, y1), (long - head, y1), (long - head, 0), (long, high / 2), (long - head, high),
                  (long - head, y2), (head, y2), (head, high)]
        return one(polygon(*(points if name == "leftRightArrow" else [(y, x) for x, y in points])))
    if name == "quadArrow":
        a, b, c = s * v(1, 22500) / 2, s * v(2, 22500), s * v(3, 22500)
        quarter = [(w / 2, 0), (w / 2 + b, c), (w / 2 + a, c), (w / 2 + a, h / 2 - a), (w - c, h / 2 - a), (w - c, h / 2 - b)]
        points = quarter + [(w, h / 2)] + [(x, h - y) for x, y in reversed(quarter[1:])] + [(w / 2, h)]
        return one(polygon(*points, *((w - x, y) for x, y in reversed(points[1:-1]))))
    if name in ("bentUpArrow", "bentArrow", "uturnArrow"):
        a, b, c = s * v(1, 25000), s * v(2, 25000), s * v(3, 25000)
        if name == "bentUpArrow":
            x = w - b
            return one(polygon((0, h - a), (x - a / 2, h - a), (x - a / 2, c), (w - 2 * b, c), (x, 0), (w, c), (x + a / 2, c), (x + a / 2, h), (0, h)))
        if name == "bentArrow":
            y = b
            return one(polygon((0, h), (0, y - a / 2), (w - c, y - a / 2), (w - c, 0), (w, y), (w - c, 2 * b), (w - c, y + a / 2), (a, y + a / 2), (a, h)))
        x = w - b
        return one(polygon((0, h), (0, 0), (x + a / 2, 0), (x + a / 2, h * 0.75 - c), (w, h * 0.75 - c), (x, h * 0.75), (w - 2 * b, h * 0.75 - c),
                           (x - a / 2, h * 0.75 - c), (x - a / 2, a), (a, a), (a, h)))
    if name in ("rightArrowCallout", "leftArrowCallout", "upArrowCallout", "downArrowCallout"):
        way = name[:-len("ArrowCallout")]
        long, high = (w, h) if way in ("left", "right") else (h, w)
        a, b, c, body = s * v(1, 25000), s * v(2, 25000), s * v(3, 25000), long * v(4, 64977)
        m = high / 2
        points = [(0, 0), (body, 0), (body, m - a / 2), (long - c, m - a / 2), (long - c, m - b), (long, m), (long - c, m + b),
                  (long - c, m + a / 2), (body, m + a / 2), (body, high), (0, high)]
        return one(polygon(*turned(points, way, w, h)))
    if name in ("curvedRightArrow", "curvedLeftArrow", "curvedUpArrow", "curvedDownArrow", "circularArrow"):
        long, high = (w, h) if name in ("curvedRightArrow", "curvedLeftArrow", "circularArrow") else (h, w)
        thick = min(long, high) * 0.25
        path = Path()
        path.move(long, 0)
        path.curve(long * 0.1, 0, 0, high * 0.2, 0, high * 0.42)
        path.curve(0, high * 0.6, long * 0.3, high * 0.78, long - thick, high * 0.8 - thick * 0.1)
        path.line(long - thick, high * 0.8 - thick)
        path.line(long, high * 0.8)
        path.line(long - thick, high)
        path.line(long - thick, high * 0.8 + thick * 0.5)
        path.curve(long * 0.2, high * 0.95, 0, high * 0.8, 0, high * 0.42 + thick)
        path.curve(0, high * 0.35, long * 0.3, thick, long, thick)
        path.close()
        matrix = {"curvedLeftArrow": (-1, 0, 0, 1, w, 0), "curvedDownArrow": (0, 1, 1, 0, 0, 0), "curvedUpArrow": (0, -1, 1, 0, 0, h)}.get(name)
        return one(path.moved(matrix) if matrix else path)
    if name == "swooshArrow":
        path = Path()
        path.move(0, h)
        path.curve(w * 0.1, h * 0.5, w * 0.4, h * 0.25, w * 0.8, h * 0.16)
        path.line(w * 0.79, 0)
        path.line(w, h * 0.22)
        path.line(w * 0.83, h * 0.48)
        path.line(w * 0.82, h * 0.32)
        path.curve(w * 0.5, h * 0.38, w * 0.2, h * 0.6, 0, h)
        path.close()
        return one(path)
    if name in ("donut", "noSmoking"):
        thick = s * v(1, 25000 if name == "donut" else 18750, 0, 50000)
        ring = Path(oval(0, 0, w, h).steps + oval(thick, thick, w - 2 * thick, h - 2 * thick).moved((1, 0, 0, -1, 0, h)).steps)
        found = one(ring)
        if name == "noSmoking":
            cos, half = math.sqrt(0.5), thick / 2
            rx, ry = w / 2 - half, h / 2 - half
            n = half * cos
            x1, y1, x2, y2 = w / 2 - rx * cos, h / 2 - ry * cos, w / 2 + rx * cos, h / 2 + ry * cos
            found.append((polygon((x1 + n, y1 - n), (x2 + n, y2 - n), (x2 - n, y2 + n), (x1 - n, y1 + n)), "fill", False))
        return found
    if name == "blockArc":
        return one(ring_part(w, h, said.get("adj1", 10800000) / TURN, said.get("adj2", 0) / TURN, s * v(3, 25000, 0, 50000)))
    if name == "arc":
        a, b = said.get("adj1", 16200000) / TURN, said.get("adj2", 0) / TURN
        return [(arc(w, h, a, b, pie=True), "fill", False), (arc(w, h, a, b), "", True)]
    if name == "pie":
        return one(arc(w, h, said.get("adj1", 0) / TURN, said.get("adj2", 16200000) / TURN, pie=True))
    if name == "chord":
        return one(arc(w, h, said.get("adj1", 2700000) / TURN, said.get("adj2", 16200000) / TURN, chord=True))
    if name in ("can", "flowChartMagneticDisk"):
        ry = h / 6 if name.startswith("flow") else s * v(1, 25000, 0, 1e9) / 2
        ry = min(ry, h / 2)
        body = Path()
        body.arc(w / 2, ry, w / 2, ry, math.pi, -math.pi)
        body.line(w, h - ry)
        body.arc(w / 2, h - ry, w / 2, ry, 0, math.pi, join=True)
        body.close()
        return [(body, "fill", True), (oval(0, 0, w, 2 * ry), "light", True)]
    if name == "flowChartMagneticDrum":
        rx = w / 6
        body = Path()
        body.arc(w - rx, h / 2, rx, h / 2, -math.pi / 2, -math.pi)
        body.line(rx, h)
        body.arc(rx, h / 2, rx, h / 2, math.pi / 2, math.pi, join=True)
        body.close()
        return [(body, "fill", True), (oval(w - 2 * rx, 0, 2 * rx, h), "light", True)]
    if name == "cube":
        d = s * v(1, 25000)
        return [(polygon((0, d), (w - d, d), (w - d, h), (0, h)), "fill", True), (polygon((0, d), (d, 0), (w, 0), (w - d, d)), "light", True),
                (polygon((w - d, d), (w, 0), (w, h - d), (w - d, h)), "shade", True)]
    if name == "bevel":
        d = s * v(1, 12500, 0, 50000)
        r, b = w - d, h - d
        return [(polygon((d, d), (r, d), (r, b), (d, b)), "fill", True), (polygon((0, 0), (w, 0), (r, d), (d, d)), "light", True),
                (polygon((0, 0), (d, d), (d, b), (0, h)), "light", True), (polygon((w, 0), (w, h), (r, b), (r, d)), "shade", True),
                (polygon((0, h), (d, b), (r, b), (w, h)), "shade", True)]
    if name == "foldedCorner":
        d = s * v(1, 16667, 0, 50000)
        return [(polygon((0, 0), (w, 0), (w, h - d), (w - d, h), (0, h)), "fill", True), (polygon((w - d, h), (w - d * 0.8, h - d * 0.8), (w, h - d)), "shade", True)]
    if name in ("frame", "halfFrame", "corner", "diagStripe"):
        a, b = s * v(1, 12500 if name == "frame" else 33333 if name == "halfFrame" else 50000), s * v(2, 33333 if name == "halfFrame" else 50000)
        if name == "frame":
            return one(Path(polygon((0, 0), (w, 0), (w, h), (0, h)).steps + polygon((a, a), (a, h - a), (w - a, h - a), (w - a, a)).steps))
        if name == "halfFrame":
            return one(polygon((0, 0), (w, 0), (w - a * w / h, a), (b, a), (b, h - b * h / w), (0, h)))
        if name == "corner":
            return one(polygon((0, 0), (b, 0), (b, h - a), (w, h - a), (w, h), (0, h)))
        return one(polygon((0, h * v(1, 50000)), (w * v(1, 50000), 0), (w, 0), (0, h)))
    if name == "heart":
        path = Path()
        path.move(w / 2, h / 4)
        path.curve(w * 0.708, -h / 3, w * 1.52, h / 4, w / 2, h)
        path.curve(-w * 0.52, h / 4, w * 0.292, -h / 3, w / 2, h / 4)
        path.close()
        return one(path)
    if name == "lightningBolt":
        return one(polygon(*((x / 21600 * w, y / 21600 * h) for x, y in (
            (8472, 0), (12860, 6080), (11050, 6797), (16577, 12007), (14767, 12877), (21600, 21600), (10012, 14915), (12222, 13987), (5022, 9705), (7602, 8382), (0, 3890)))))
    if name == "sun":
        rays = [(star(w, h, 8, 0.72), "fill", True)]
        d = s * v(1, 25000, 12500, 46875)
        return rays + [(oval(d, d, w - 2 * d, h - 2 * d), "fill", True)]
    if name == "moon":
        path = Path()
        path.move(w, 0)
        path.curve(w * -0.33, h * 0.02, w * -0.33, h * 0.98, w, h)
        x = w * v(1, 50000, 0, 87500)
        path.curve(x * 0.9, h * 0.75, x * 0.9, h * 0.25, w, 0)
        path.close()
        return one(path)
    if name == "smileyFace":
        smile = Path()
        smile.move(w * 0.23, h * 0.72)
        smile.curve(w * 0.38, h * 0.87, w * 0.62, h * 0.87, w * 0.77, h * 0.72)
        eyes = [(oval(w * x - w * 0.052, h * 0.3, w * 0.104, h * 0.104), "shade", True) for x in (0.34, 0.66)]
        return [(oval(0, 0, w, h), "fill", True), *eyes, (smile, "", True)]
    if name in ("cloud", "cloudCallout"):
        path = Path()
        bumps = ((0.1, 0.36), (0.18, 0.12), (0.4, 0.06), (0.6, 0.03), (0.82, 0.07), (0.93, 0.3), (0.97, 0.55), (0.86, 0.76), (0.64, 0.92), (0.4, 0.95), (0.16, 0.85), (0.03, 0.62))
        path.move(bumps[0][0] * w, bumps[0][1] * h)
        for (x1, y1), (x2, y2) in zip(bumps, bumps[1:] + bumps[:1]):
            nx, ny = (y2 - y1) * 0.55, -(x2 - x1) * 0.55
            path.curve((x1 + nx) * w, (y1 + ny) * h, (x2 + nx) * w, (y2 + ny) * h, x2 * w, y2 * h)
        path.close()
        found = one(path)
        if name == "cloudCallout":
            x, y = w / 2 + w * said.get("adj1", -20833) / 100000, h / 2 + h * said.get("adj2", 62500) / 100000
            found += [(oval(w / 2 + (x - w / 2) * at - s * r, h / 2 + (y - h / 2) * at - s * r, 2 * s * r, 2 * s * r), "fill", True)
                      for at, r in ((0.78, 0.06), (0.9, 0.04), (1, 0.025))]
        return found
    if name in ("wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout"):
        tip = w / 2 + w * said.get("adj1", -20833) / 100000, h / 2 + h * said.get("adj2", 62500) / 100000
        base = ready_made({"wedgeRectCallout": "rect", "wedgeRoundRectCallout": "roundRect"}.get(name, "ellipse"), w, h,
                          {"adj": said.get("adj3", 16667)})[0][0]
        found = callout(base, w, h, tip)
        if not isinstance(found, list):
            return one(found)
        return [(found[1], "fill", True), (found[0], "fill", True), (found[1], "fill", False)]
    m = re.fullmatch(r"(?:border|accent|accentBorder)?[cC]allout([123])", name)
    if m:
        count = int(m[1]) + 1
        usual = (18750, -8333, 18750, -16667, 112500, -46667, 112963, -8333)
        places = [said.get(f"adj{n + 1}", usual[n]) / 100000 for n in range(count * 2)]
        line = polygon(*((places[n + 1] * w, places[n] * h) for n in range(0, count * 2, 2)), closed=False)
        return [(polygon((0, 0), (w, 0), (w, h), (0, h)), "fill", "order" in name), (line, "", True)]
    if name == "flowChartTerminator":
        return one(rounded(w, h, (s / 2,) * 4))
    if name in ("flowChartDocument", "flowChartMultidocument"):
        def sheet(x, y, w, h):
            path = polygon((x, y), (x + w, y), (x + w, y + h * 0.8), closed=False)
            path.curve(x + w / 2, y + h * 0.8, x + w / 2, y + h * 1.12, x, y + h * 0.93)
            path.close()
            return path
        if name == "flowChartDocument":
            return one(sheet(0, 0, w, h))
        return [(sheet(w * 0.07 * n, h * 0.085 * (2 - n), w * 0.86, h * 0.83), "fill", True) for n in (2, 1, 0)]
    if name == "flowChartPredefinedProcess":
        return one(polygon((0, 0), (w, 0), (w, h), (0, h))) + lines(polygon((w / 8, 0), (w / 8, h), closed=False), polygon((w * 7 / 8, 0), (w * 7 / 8, h), closed=False))
    if name == "flowChartInternalStorage":
        return one(polygon((0, 0), (w, 0), (w, h), (0, h))) + lines(polygon((w / 8, 0), (w / 8, h), closed=False), polygon((0, h / 8), (w, h / 8), closed=False))
    if name in ("flowChartOr", "flowChartSummingJunction"):
        k = math.sqrt(0.5) / 2
        cross = [((w / 2, 0), (w / 2, h)), ((0, h / 2), (w, h / 2))] if name == "flowChartOr" else \
            [((w * (0.5 - k), h * (0.5 - k)), (w * (0.5 + k), h * (0.5 + k))), ((w * (0.5 + k), h * (0.5 - k)), (w * (0.5 - k), h * (0.5 + k)))]
        return one(oval(0, 0, w, h)) + lines(*(polygon(*pair, closed=False) for pair in cross))
    if name == "flowChartCollate":
        return one(polygon((0, 0), (w, 0), (0, h), (w, h)))
    if name == "flowChartSort":
        return one(polygon((w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2))) + lines(polygon((0, h / 2), (w, h / 2), closed=False))
    if name == "flowChartPunchedCard":
        return one(polygon((w / 5, 0), (w, 0), (w, h), (0, h), (0, h / 5)))
    if name == "flowChartDelay":
        path = polygon((0, 0), (w / 2, 0), closed=False)
        path.arc(w / 2, h / 2, w / 2, h / 2, -math.pi / 2, math.pi, join=True)
        path.line(0, h)
        path.close()
        return one(path)
    if name == "flowChartDisplay":
        path = polygon((0, h / 2), (w / 6, 0), (w * 5 / 6, 0), closed=False)
        path.arc(w * 5 / 6, h / 2, w / 6, h / 2, -math.pi / 2, math.pi, join=True)
        path.line(w / 6, h)
        path.close()
        return one(path)
    if name in ("flowChartOnlineStorage", "flowChartOfflineStorage"):
        if name == "flowChartOfflineStorage":
            return one(polygon((0, 0), (w, 0), (w / 2, h))) + lines(polygon((w * 0.4, h * 0.8), (w * 0.6, h * 0.8), closed=False))
        path = polygon((w / 6, 0), (w, 0), closed=False)
        path.arc(w, h / 2, w / 6, h / 2, -math.pi / 2, -math.pi, join=True)
        path.line(w / 6, h)
        path.arc(w / 6, h / 2, w / 6, h / 2, math.pi / 2, math.pi, join=True)
        path.close()
        return one(path)
    if name == "flowChartMagneticTape":
        path = oval(0, 0, w, h)
        return one(path) + lines(polygon((w / 2, h), (w, h), closed=False))
    if name in ("flowChartPunchedTape", "wave", "doubleWave"):
        d = h * (0.1 if name.startswith("flow") else v(1, 12500 if name == "wave" else 6250, 0, 20000))
        count = 2 if name == "doubleWave" else 1
        path = Path()
        path.move(0, d)
        part = w / count
        for n in range(count):
            path.curve(part * (n + 1 / 3), d - d * 10 / 3, part * (n + 2 / 3), d + d * 10 / 3, part * (n + 1), d)
        path.line(w, h - d)
        for n in reversed(range(count)):
            path.curve(part * (n + 2 / 3), h - d + d * 10 / 3, part * (n + 1 / 3), h - d - d * 10 / 3, part * n, h - d)
        path.close()
        return one(path)
    if name in ("ribbon", "ribbon2", "ellipseRibbon", "ellipseRibbon2"):
        d, side = h * v(1, 16667, 0, 33333), w * (1 - v(2, 50000, 25000, 75000)) / 2
        found = [(polygon((0, d), (side + w / 8, d), (side + w / 8, h), (0, h), (w / 8, (h + d) / 2)), "shade", True),
                 (polygon((w, d), (w - side - w / 8, d), (w - side - w / 8, h), (w, h), (w * 7 / 8, (h + d) / 2)), "shade", True),
                 (polygon((side, 0), (w - side, 0), (w - side, h - d), (side, h - d)), "fill", True)]
        return [(path.moved((1, 0, 0, -1, 0, h)), how, line) for path, how, line in found] if name.endswith("2") else found
    if name in ("horizontalScroll", "verticalScroll"):
        long, high = (w, h) if name == "horizontalScroll" else (h, w)
        d = min(w, h) * v(1, 12500, 0, 25000)
        found = [(polygon((d / 2, d), (long, d / 2), (long, high - d), (d / 2, high - d / 2)), "fill", True), (oval(0, d, d, high - d), "shade", True)]
        return found if name == "horizontalScroll" else [(path.moved((0, 1, 1, 0, 0, 0)), how, line) for path, how, line in found]
    if name in ("leftBrace", "rightBrace", "leftBracket", "rightBracket"):
        curly = name.endswith("Brace")
        return lines(brace(w, h, name.startswith("left"), curly, s * v(1, 8333, 0, 1e9), v(2, 50000)))
    if name in ("bracePair", "bracketPair"):
        curly = name == "bracePair"
        r = s * v(1, 8333 if curly else 16667, 0, 50000)
        wide = 2 * r if curly else r
        left = brace(wide, h, True, curly, r, 0.5)
        return lines(left, left.moved((-1, 0, 0, 1, w, 0)))
    if name == "teardrop":
        path = Path()
        path.arc(w / 2, h / 2, w / 2, h / 2, 0, math.pi * 1.5)
        far = v(1, 100000, 0, 200000)
        path.curve(w * 0.65, 0, w * 0.8, 0, w / 2 + w / 2 * far, h / 2 - h / 2 * far)
        path.curve(w, h * 0.2, w, h * 0.35, w, h / 2)
        path.close()
        return one(path)
    if name == "plaque":
        r = s * v(1, 16667, 0, 50000)
        path = Path()
        path.arc(0, 0, r, r, math.pi / 2, -math.pi / 2)
        path.arc(w, 0, r, r, math.pi, -math.pi / 2, join=True)
        path.arc(w, h, r, r, -math.pi / 2, -math.pi / 2, join=True)
        path.arc(0, h, r, r, 0, -math.pi / 2, join=True)
        path.close()
        return one(path)
    if name.startswith(("gear", "actionButton", "funnel")):
        count = 6 if name == "gear6" else 9
        if name.startswith("gear"):
            return one(star(w, h, count * 2, 0.75))
        if name == "funnel":
            return one(polygon((0, h * 0.15), (w * 0.06, 0), (w * 0.94, 0), (w, h * 0.15), (w * 0.62, h * 0.9), (w * 0.38, h * 0.9)))
        return ready_made("bevel", w, h, {})
    return None


# ---------- outlines that a file describes itself ----------
class Guides(dict):
    """The named values of a shape: those that it says and those that every shape has."""

    def __init__(self, w, h, said):
        super().__init__()
        s, long = min(w, h), max(w, h)
        self.update({"l": 0, "t": 0, "r": w, "b": h, "w": w, "h": h, "ss": s, "ls": long, "hc": w / 2, "vc": h / 2,
                     "cd2": 180 * TURN, "cd4": 90 * TURN, "cd8": 45 * TURN, "3cd4": 270 * TURN, "3cd8": 135 * TURN,
                     "5cd8": 225 * TURN, "7cd8": 315 * TURN})
        for n in (2, 3, 4, 5, 6, 8, 10, 12, 16, 32):
            self[f"wd{n}"], self[f"hd{n}"], self[f"ssd{n}"] = w / n, h / n, s / n
        self.update(said)

    def of(self, name):
        if name in self:
            return self[name]
        try:
            value = float(name)
        except (TypeError, ValueError):
            return 0
        return value if abs(value) < 1e12 else 0

    def add(self, name, formula):
        parts = formula.split()
        x, y, z = ([self.of(part) for part in parts[1:4]] + [0, 0, 0])[:3]
        kind = parts[0] if parts else ""

        def angle(value):
            return math.radians(value / TURN)
        try:
            found = {"val": lambda: x, "*/": lambda: x * y / z if z else 0, "+-": lambda: x + y - z,
                     "+/": lambda: (x + y) / z if z else 0, "?:": lambda: y if x > 0 else z, "abs": lambda: abs(x),
                     "sqrt": lambda: math.sqrt(max(0, x)), "min": lambda: min(x, y), "max": lambda: max(x, y),
                     "pin": lambda: max(x, min(y, z)), "sin": lambda: x * math.sin(angle(y)), "cos": lambda: x * math.cos(angle(y)),
                     "tan": lambda: x * math.tan(angle(y)), "at2": lambda: math.degrees(math.atan2(y, x)) * TURN,
                     "cat2": lambda: x * math.cos(math.atan2(z, y)), "sat2": lambda: x * math.sin(math.atan2(z, y)),
                     "mod": lambda: math.sqrt(x * x + y * y + z * z)}[kind]()
        except (KeyError, OverflowError, ValueError):
            found = 0
        self[name] = found if math.isfinite(found) and abs(found) < 1e15 else 0


def own_outline(geometry, w, h, unit, said):
    """The outlines, as ready_made gives them, of <a:custGeom>. unit: how many of the file's lengths make a point."""
    def children(el, name):
        for child in el:
            if isinstance(child.tag, str) and child.tag.rsplit("}", 1)[-1] == name:
                yield child
    guides = Guides(w * unit, h * unit, {})
    count = 0
    for kind in ("avLst", "gdLst"):
        for part in children(geometry, kind):
            for guide in children(part, "gd"):
                count += 1
                if count <= MAX_GUIDES and guide.get("name"):
                    guides.add(guide.get("name"), guide.get("fmla") or "")
        guides.update(said if kind == "avLst" else {})
    found = []
    for part in children(geometry, "pathLst"):
        for outline in children(part, "path"):
            wide, high = guides.of(outline.get("w")), guides.of(outline.get("h"))
            across, down = w / wide if wide > 0 else 1 / unit, h / high if high > 0 else 1 / unit
            path, here = Path(), (0, 0)
            for step in outline:
                name = step.tag.rsplit("}", 1)[-1] if isinstance(step.tag, str) else ""
                points = [(guides.of(pt.get("x")) * across, guides.of(pt.get("y")) * down) for pt in children(step, "pt")]
                if len(path.steps) > MAX_STEPS:
                    break
                if name == "moveTo" and points:
                    path.move(*points[0])
                elif name == "lnTo" and points:
                    path.line(*points[0])
                elif name == "cubicBezTo" and len(points) >= 3:
                    path.curve(*points[0], *points[1], *points[2])
                elif name == "quadBezTo" and len(points) >= 2:
                    (x1, y1), (x2, y2) = points[:2]
                    path.curve(here[0] + (x1 - here[0]) * 2 / 3, here[1] + (y1 - here[1]) * 2 / 3, x2 + (x1 - x2) * 2 / 3, y2 + (y1 - y2) * 2 / 3, x2, y2)
                elif name == "arcTo":
                    rx, ry = guides.of(step.get("wR")) * across, guides.of(step.get("hR")) * down
                    start, sweep = (math.radians(guides.of(step.get(key)) / TURN) for key in ("stAng", "swAng"))
                    sweep = max(-math.tau, min(math.tau, sweep))
                    if rx > 0 and ry > 0 and sweep:
                        # The angles are those of the line from the middle, not those of a circle.
                        def real(angle, rx=rx, ry=ry):
                            found = math.atan2(math.sin(angle) * rx, math.cos(angle) * ry)
                            return found + round((angle - found) / math.tau) * math.tau
                        first = real(start)
                        last = real(start + sweep) if abs(sweep) < math.tau - 1e-6 else first + sweep
                        if sweep > 0 and last < first:
                            last += math.tau
                        if sweep < 0 and last > first:
                            last -= math.tau
                        path.arc(here[0] - rx * math.cos(first), here[1] - ry * math.sin(first), rx, ry, first, last - first, join=bool(path.steps))
                elif name == "close":
                    path.close()
                here = path.steps[-1][-2:] if path.steps and len(path.steps[-1]) > 2 else here
            how = {"none": "", "lighten": "light", "lightenLess": "light", "darken": "shade", "darkenLess": "shade"}.get(outline.get("fill"), "fill")
            if path.steps:
                found.append((path, how, outline.get("stroke") not in ("0", "false")))
    return found
