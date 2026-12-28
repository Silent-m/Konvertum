"""Draws what is drawn in Word files: shapes, groups of shapes, drawing canvases and SmartArt, with the text and the
pictures in them. The result is a drawing.Page, as for SVG, EMF and WMF pictures. Charts are drawn by office_chart."""
import colorsys
import math
import re

from lxml import etree

import drawing
import fb2_cancel
import shape_outlines
from drawing import DrawingError, Font, Gradient, Page, Path, Pen, times

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
EMU = 12700  # of these make a point
GROUPS = {"wgp", "grpSp", "wpc", "lockedCanvas", "spTree", "drawing"}
SHAPES = {"wsp", "sp", "cxnSp"}
KNOWN = {"wps", "wpg", "wpc", "w14", "w15", "a14", "wp14", "w16se", "dgm", "dsp", "a", "pic", "wp", "w", "v", "o"}  # what is drawn here
MAX_SHAPES = 20_000
MAX_LEVELS = 40
MAX_LETTERS = 200_000
THEME = {"dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6", "accent1": "4472C4", "accent2": "ED7D31",
         "accent3": "A5A5A5", "accent4": "FFC000", "accent5": "5B9BD5", "accent6": "70AD47", "hlink": "0563C1", "folHlink": "954F72"}
OTHER_NAMES = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2", "phClr": "accent1", "text1": "dk1", "background1": "lt1",
               "text2": "dk2", "background2": "lt2", "dark1": "dk1", "light1": "lt1", "dark2": "dk2", "light2": "lt2",
               "hyperlink": "hlink", "followedHyperlink": "folHlink"}
NAMED = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF", "yellow": "FFFF00", "gray": "808080",
         "grey": "808080", "ltGray": "D3D3D3", "dkGray": "A9A9A9", "orange": "FFA500", "purple": "800080", "cyan": "00FFFF", "magenta": "FF00FF",
         "dkBlue": "00008B", "dkRed": "8B0000", "dkGreen": "006400", "ltBlue": "ADD8E6", "navy": "000080", "brown": "A52A2A", "pink": "FFC0CB"}


def name_of(el):
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def child(el, *names):
    """The first child with one of the names at the end of the path names[0], names[1], ...; None if there is none."""
    for name in names:
        if el is None:
            return None
        el = next((c for c in el if name_of(c) == name), None)
    return el


def whole(value, usual=0):
    """The number in an attribute, or usual."""
    m = re.fullmatch(r"\s*([+-]?\d{1,12})(?:\.\d*)?\s*", value or "")
    return int(m[1]) if m else usual


def share(value, usual=0.0):
    """A part of one, in the file as 100000 or as 100%."""
    m = re.fullmatch(r"\s*([+-]?\d{1,9}(?:\.\d+)?)\s*(%?)\s*", value or "")
    return float(m[1]) / (100 if m[2] else 100000) if m else usual


def rgb(text):
    return tuple(int(text[n:n + 2], 16) / 255 for n in (0, 2, 4))


def yes(value, usual=False):
    return usual if value is None else value in ("1", "true", "on", "t")


# ---------- the look of the document ----------
class Theme:
    """The colours and fonts that the document has given names."""

    def __init__(self, data=None):
        self.colours, self.fonts, self.lines = dict(THEME), {}, [0.5, 1, 1.5]
        root = None
        if data:
            try:
                root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
            except (etree.XMLSyntaxError, ValueError):
                root = None
        if root is None:
            return
        for el in root.iter("{%s}clrScheme" % A):
            for part in el:
                value = next((c.get("lastClr") or c.get("val") for c in part if isinstance(c.tag, str)), None)
                if value and re.fullmatch(r"[0-9a-fA-F]{6}", value):
                    self.colours[name_of(part)] = value
            break
        for el in root.iter("{%s}majorFont" % A, "{%s}minorFont" % A):
            latin = child(el, "latin")
            if latin is not None and latin.get("typeface"):
                self.fonts[name_of(el)[:5]] = latin.get("typeface")
        for el in root.iter("{%s}lnStyleLst" % A):
            self.lines = [whole(line.get("w"), 9525) / EMU for line in el if name_of(line) == "ln"] or self.lines
            break

    def font(self, name):
        if name and name.startswith("+"):
            name = self.fonts.get("major" if name.startswith("+mj") else "minor")
        return name

    def colour(self, el, base=None):
        """(colour, how solid) of the first colour element in el; base: what "phClr" means there. None if there is none."""
        found = None
        for part in el if el is not None else ():
            kind, value = name_of(part), part.get("val") or ""
            if kind == "srgbClr" and re.fullmatch(r"[0-9a-fA-F]{6}", value):
                found = rgb(value)
            elif kind == "schemeClr":
                found = base if value == "phClr" and base else rgb(self.colours.get(OTHER_NAMES.get(value, value), "000000"))
            elif kind == "sysClr":
                last = part.get("lastClr") or ""
                found = rgb(last) if re.fullmatch(r"[0-9a-fA-F]{6}", last) else (1, 1, 1) if value == "window" else (0, 0, 0)
            elif kind == "prstClr":
                found = rgb(NAMED.get(value) or THEME.get(value) or "808080")
            elif kind == "scrgbClr":
                found = tuple(max(0, min(1, share(part.get(name)))) ** (1 / 2.2) for name in "rgb")
            elif kind == "hslClr":
                found = colorsys.hls_to_rgb(whole(part.get("hue")) / 21600000 % 1, max(0, min(1, share(part.get("lum")))), max(0, min(1, share(part.get("sat")))))
            if found is not None:
                return self.changed(found, part)
        return None

    @staticmethod
    def changed(found, part):
        solid = 1.0
        for change in part:
            kind, value = name_of(change), share(change.get("val"))
            if kind == "alpha":
                solid = max(0, min(1, value))
            elif kind in ("lumMod", "lumOff", "satMod", "satOff", "hueMod", "hueOff"):
                hue, light, full = colorsys.rgb_to_hls(*found)
                if kind == "lumMod":
                    light *= value
                elif kind == "lumOff":
                    light += value
                elif kind == "satMod":
                    full *= value
                elif kind == "satOff":
                    full += value
                elif kind == "hueOff":
                    hue += whole(change.get("val")) / 21600000
                elif kind == "hueMod":
                    hue *= value
                found = colorsys.hls_to_rgb(hue % 1, max(0, min(1, light)), max(0, min(1, full)))
            elif kind in ("tint", "shade"):  # towards white or black, counted in light and not in the numbers of the screen
                to = 1 if kind == "tint" else 0
                value = max(0, min(1, value))
                found = tuple((c ** 2.2 * value + to * (1 - value)) ** (1 / 2.2) for c in found)
            elif kind == "gray":
                found = (0.3 * found[0] + 0.59 * found[1] + 0.11 * found[2],) * 3
            elif kind == "inv":
                found = tuple(1 - c for c in found)
        return tuple(max(0, min(1, c)) for c in found), solid


# ---------- text ----------
class Run:
    def __init__(self, text, font, size, paint=(0, 0, 0), under=False, struck=False, raised=0):
        self.text, self.font, self.size, self.paint, self.under, self.struck, self.raised = text, font, size, paint, under, struck, raised


class Par:
    """A paragraph: its runs, and how its lines stand. before, after: points; spacing: of the lines, 1 is usual, or points if
    it is below 0; first, left: where its lines begin."""

    def __init__(self, runs=(), align="left", before=0, after=0, spacing=1, left=0, first=0, sign=None):
        self.runs, self.align, self.before, self.after, self.spacing = list(runs), align, before, after, spacing
        self.left, self.first, self.sign = left, first, sign


class Letters:
    """Paragraphs set in lines of a given width."""

    def __init__(self, pars, width, wrap=True):
        self.lines = []  # (runs, width, height, how far down its letters stand, Par, left, the first of the paragraph, the last)
        count = 0
        for par in pars:
            count += sum(len(run.text) for run in par.runs)
            if count > MAX_LETTERS:
                raise DrawingError(drawing.TOO_MUCH)
            self.set(par, max(1, width) if wrap else 1e6)
        self.width = max((line[1] + line[5] for line in self.lines), default=0)
        self.height = sum(self.tall(line) for line in self.lines)

    @staticmethod
    def tall(line):
        par, first, last = line[4], line[6], line[7]
        return line[2] + (par.before if first else 0) + (par.after if last else 0)

    @staticmethod
    def wide(run, text):
        return sum(map(run.font.width, text)) * run.size

    def cut(self, run, word, room, more):
        """The word in parts that fit into the room of this line and that of the lines after it, more. Every part has a letter
        at least."""
        wide, start = [run.font.width(char) * run.size for char in word], 0
        while start < len(word):
            end, long = start + 1, wide[start]
            while end < len(word) and long + wide[end] <= room:
                long += wide[end]
                end += 1
            # What is added up letter by letter may be off by a hair.
            while end > start + 1 and self.wide(run, word[start:end]) > room:
                end -= 1
            while end < len(word) and self.wide(run, word[start:end + 1]) <= room:
                end += 1
            yield word[start:end]
            start, room = end, more

    def set(self, par, width):
        lines, now, long = [], [], 0.0
        left = par.left + par.first
        if par.sign is not None:
            left = max(par.left, left + self.wide(par.sign, par.sign.text + " "))

        def end():
            nonlocal now, long, left
            while now and now[-1][1].isspace():
                long -= self.wide(*now.pop())
            lines.append((now, long, left))
            now, long, left = [], 0.0, par.left
        for run in par.runs:
            for piece in re.findall(r"\n|[^\S\n\xa0]+|[^\s\u2e80-\u9fff\uac00-\ud7af]+[-–—]?|[\u2e80-\u9fff\uac00-\ud7af]|\S|\xa0+", run.text):
                if piece == "\n":
                    end()
                    continue
                size = self.wide(run, piece)
                if now and not piece.isspace() and left + long + size > width + 0.05:
                    end()
                if piece.isspace() and not now and lines:
                    continue
                if size > width - left and len(piece) > 1 and not piece.isspace():  # a word that is wider than the place
                    *parts, piece = self.cut(run, piece, width - left, width - par.left)
                    for part in parts:
                        now.append((run, part))
                        long += self.wide(run, part)
                        end()
                    size = self.wide(run, piece)
                now.append((run, piece))
                long += size
        end()
        usual = par.runs[-1] if par.runs else None
        for n, (runs, long, begin) in enumerate(lines):
            up = down = 0
            for run, _ in runs or ([(usual, "")] if usual else []):
                face = run.font.main
                up, down = max(up, face.ascent * run.size), max(down, -face.descent * run.size)
            height = (up + down) * par.spacing if par.spacing > 0 else -par.spacing
            self.lines.append((runs, long, height, up + (height - up - down) * (0.8 if par.spacing > 0 else 0.5), par, begin, n == 0, n == len(lines) - 1))

    def draw(self, page, x, y, width, words=None):
        """Draw the lines from the upper left corner x, y on, in the given width."""
        for line in self.lines:
            runs, long, height, up, par, left, first, last = line
            if first:
                y += par.before
            align = par.align
            at = x + left + (0 if align in ("left", "both") else (width - left - long) / (2 if align == "center" else 1))
            if first and par.sign is not None and runs:
                par.sign.text = drawing.shaped(par.sign.text)
                self.piece(page, par.sign, par.sign.text, x + max(0, par.left + par.first), y + up)
            whole_line = "".join(text for _, text in runs)
            turned = drawing.shaped(whole_line)
            if turned != whole_line and len(turned) <= len(whole_line):  # from right to left: in the look of its first piece
                runs = [(runs[0][0], turned)]
            if words is not None and whole_line.strip():
                words.append(whole_line)
            for run, text in runs:
                at += self.piece(page, run, text, at, y + up)
            y += height + (par.after if last else 0)

    def piece(self, page, run, text, x, y):
        start = x
        for char in text:
            page.sign(run.font, char, run.size, (1, 0, 0, 1, x, y - run.raised), run.paint)
            x += run.font.width(char) * run.size
        for wanted, place in ((run.under, 0.12), (run.struck, -0.28)):
            if wanted and x > start:
                line = Path()
                line.rect(start, y + place * run.size, x - start, run.size / 15)
                page.draw(line, run.paint)
        return x - start


class Words:
    """The text of the shapes of one document, as Par."""

    def __init__(self, theme, usual_size=11, usual_font=None):
        self.theme, self.size, self.font_name = theme, usual_size, usual_font
        self.fonts = {}

    def font(self, name, bold=False, italic=False):
        key = name or self.font_name or self.theme.fonts.get("minor") or "Calibri", bool(bold), bool(italic)
        if key not in self.fonts:
            self.fonts[key] = Font((key[0],), key[1], key[2])
        return self.fonts[key]

    def of_drawing(self, body, paint, size=18):
        """The paragraphs of a text of DrawingML (<a:txBody>)."""
        found = []
        scale = 1.0
        props = child(body, "bodyPr")
        fit = child(props, "normAutofit") if props is not None else None
        if fit is not None:
            scale = share(fit.get("fontScale"), 1)
        lists = child(body, "lstStyle")
        numbers = {}
        for p in body:
            if name_of(p) != "p":
                continue
            own = child(p, "pPr")
            level = min(8, max(0, whole(own.get("lvl")))) if own is not None else 0
            usual = child(lists, f"lvl{level + 1}pPr") if lists is not None else None
            sources = [el for el in (own, usual) if el is not None]

            def said(name, sources=sources):
                return next((el.get(name) for el in sources if el.get(name) is not None), None)

            def space(name, sources=sources):
                for el in sources:
                    part = child(el, name)
                    if part is not None:
                        percent, points = child(part, "spcPct"), child(part, "spcPts")
                        return (share(percent.get("val"), 1), None) if percent is not None else (None, whole(points.get("val")) / 100 if points is not None else 0)
                return None, None
            par = Par(align={"ctr": "center", "r": "right", "just": "both", "dist": "both"}.get(said("algn"), "right" if yes(said("rtl")) else "left"))
            par.left, par.first = whole(said("marL")) / EMU, whole(said("indent")) / EMU
            defaults = [child(el, "defRPr") for el in sources]
            last = size
            for part in p:
                kind = name_of(part)
                if kind in ("r", "br", "fld"):
                    look = [el for el in (child(part, "rPr"), *defaults) if el is not None]
                    text = "\n" if kind == "br" else "".join(t.text or "" for t in part if name_of(t) == "t")
                    run = self.drawn_run(text, look, paint, size, scale)
                    last = run.size
                    par.runs.append(run)
            if not par.runs:
                end = child(p, "endParaRPr")
                par.runs.append(self.drawn_run("", [el for el in (end, *defaults) if el is not None], paint, last, scale))
            percent, points = space("lnSpc")
            par.spacing = percent * (1 - share(fit.get("lnSpcReduction"))) if percent and fit is not None else percent or (-points if points else 1)
            for name, target in (("spcBef", "before"), ("spcAft", "after")):
                percent, points = space(name)
                setattr(par, target, points or (percent or 0) * last * 1.2)
            if any(run.text.strip() for run in par.runs):
                sign = next((c for el in sources for c in el if name_of(c) in ("buChar", "buAutoNum", "buNone")), None)
                if sign is not None and name_of(sign) != "buNone":
                    numbers[level] = numbers.get(level, 0) + 1
                    text = (sign.get("char") or "•")[:2] if name_of(sign) == "buChar" else f"{numbers[level]}."
                    first = next(run for run in par.runs if run.text.strip())
                    par.sign = Run("•" if "\uf000" <= text <= "\uf0ff" else text, first.font, first.size, first.paint)
            found.append(par)
        return found

    def drawn_run(self, text, look, paint, size, scale):
        def said(name):
            return next((el.get(name) for el in look if el.get(name) is not None), None)
        fill = next((c for el in look for c in el if name_of(c) in ("solidFill", "gradFill")), None)
        if fill is not None and name_of(fill) == "gradFill":
            fill = child(fill, "gsLst", "gs")
        colour = self.theme.colour(fill) if fill is not None else None
        latin = next((c for el in look for c in el if name_of(c) == "latin"), None)
        raised = share(said("baseline"))
        points = max(1, min(1000, whole(said("sz"), round(size * 100)) / 100 * scale))
        font = self.font(self.theme.font(latin.get("typeface")) if latin is not None else None, yes(said("b")), yes(said("i")))
        text = text.replace("\t", "    ").replace("\r", "")
        if said("cap") == "all":
            text = text.upper()
        return Run(text, font, points * (0.65 if raised else 1), colour[0] if colour else paint, (said("u") or "none") != "none",
                   (said("strike") or "noStrike") != "noStrike", raised * points)

    def of_word(self, body, paint):
        """The paragraphs of a text of Word (<w:txbxContent>)."""
        found = []
        for p in body.iter("{%s}p" % W):
            own = child(p, "pPr")

            def value(el, name, attribute="val"):
                part = child(el, name)
                return part.get("{%s}%s" % (W, attribute)) if part is not None else None
            par = Par(align={"center": "center", "right": "right", "end": "right", "both": "both"}.get(value(own, "jc") if own is not None else "", "left"))
            if own is not None and child(own, "bidi") is not None:
                par.align = {"left": "right", "right": "left"}.get(par.align, par.align)
            if own is not None:
                par.before, par.after = whole(value(own, "spacing", "before")) / 20, whole(value(own, "spacing", "after")) / 20
                line, rule = whole(value(own, "spacing", "line")), value(own, "spacing", "lineRule")
                par.spacing = (line / 240 if rule in (None, "auto") else -line / 20) if line > 0 else 1
                par.left = whole(value(own, "ind", "left")) / 20
            usual = child(own, "rPr") if own is not None else None
            for r in p.iter("{%s}r" % W):
                look = child(r, "rPr")
                text = ""
                for part in r:
                    kind = name_of(part)
                    text += part.text or "" if kind == "t" else "    " if kind == "tab" else "\n" if kind in ("br", "cr") else "-" if kind == "noBreakHyphen" else ""
                if text:
                    par.runs.append(self.word_run(text, look, paint, value))
            if not par.runs:
                par.runs.append(self.word_run("", usual, paint, value))
            found.append(par)
        return found

    def word_run(self, text, look, paint, value):
        def on(name):
            part = child(look, name) if look is not None else None
            return part is not None and part.get("{%s}val" % W) not in ("0", "false", "off", "none")
        size, colour, name, raised = self.size, None, None, 0
        if look is not None:
            size = whole(value(look, "sz")) / 2 or size
            colour = value(look, "color")
            fonts = child(look, "rFonts")
            if fonts is not None:
                theme = fonts.get("{%s}asciiTheme" % W)
                name = self.theme.fonts.get("major" if theme.startswith("major") else "minor") if theme else \
                    fonts.get("{%s}ascii" % W) or fonts.get("{%s}hAnsi" % W)
            place = value(look, "vertAlign")
            if place in ("superscript", "subscript"):
                raised, size = (0.35 if place[2] == "p" else -0.15) * size, size * 0.65
        paint = rgb(colour) if re.fullmatch(r"[0-9a-fA-F]{6}", colour or "") else paint
        text = text.upper() if on("caps") or on("smallCaps") else text
        return Run(text, self.font(name, on("b"), on("i")), max(1, min(1000, size)), paint, on("u"), on("strike"), raised)


# ---------- shapes ----------
def parts_of(el):
    """The children of el, of the ways in which a part is stored the one that is drawn here."""
    for part in el:
        if name_of(part) == "AlternateContent":
            choice = next((c for c in part if name_of(c) == "Choice" and set((c.get("Requires") or "").split()) <= KNOWN), None)
            choice = choice if choice is not None else child(part, "Fallback")
            if choice is not None:
                yield from parts_of(choice)
        elif isinstance(part.tag, str):
            yield part


class Shapes:
    """Draws shapes on a page. picture(rid): the file data of a picture that a shape shows, or None."""

    def __init__(self, page, theme=None, picture=None, words=None):
        self.page, self.theme, self.picture = page, theme or Theme(), picture or (lambda rid: None)
        self.words = words or Words(self.theme)
        self.said = []  # the words in the drawing
        self.count = 0
        self.kept = {}  # number of a picture -> [(Pillow picture, its Drawn if it is a drawing)], the largest one last

    # ---------- places ----------
    def group(self, el, box=None, level=0, fill=None):
        """Draw the group el into the box (x, y, width, height); without one, where it says itself."""
        if level > MAX_LEVELS:
            raise DrawingError(drawing.TOO_MUCH)
        props = next((c for c in el if name_of(c) == "grpSpPr"), None)
        at = child(props, "xfrm") if props is not None else None
        own = self.box(at)
        inner = None
        if at is not None and child(at, "chOff") is not None and child(at, "chExt") is not None:
            start, size = child(at, "chOff"), child(at, "chExt")
            inner = whole(start.get("x")) / EMU, whole(start.get("y")) / EMU, whole(size.get("cx")) / EMU, whole(size.get("cy")) / EMU
        box = box or own
        self.page.save()
        if box and at is not None:
            self.turn(at, box)
        if box and inner and inner[2] > 0 and inner[3] > 0:
            across, down = box[2] / inner[2], box[3] / inner[3]
            self.page.transform((across, 0, 0, down, box[0] - inner[0] * across, box[1] - inner[1] * down))
        elif box and own is None:
            self.page.transform((1, 0, 0, 1, box[0], box[1]))
        fill = self.fill_of(props) or fill if props is not None else fill
        for part in parts_of(el):
            self.part(part, level + 1, fill)
        self.page.restore()

    def part(self, el, level, fill=None):
        kind = name_of(el)
        if kind in GROUPS or kind == "graphicFrame":
            if kind == "graphicFrame":
                inside = next((c for data in el.iter("{%s}graphicData" % A) for c in data), None)
                if inside is not None and name_of(inside) in GROUPS:
                    self.group(inside, self.box(child(el, "xfrm")), level)
                return
            self.group(el, None, level, fill)
        elif kind in SHAPES:
            self.shape(el, fill=fill)
        elif kind == "pic":
            self.photo(el)
        elif kind in ("whole", "bg"):  # the ground of a canvas
            return

    @staticmethod
    def box(at):
        """(x, y, width, height) in points of <a:xfrm>, or None."""
        start, size = (child(at, "off"), child(at, "ext")) if at is not None else (None, None)
        if start is None or size is None:
            return None
        return (whole(start.get("x")) / EMU, whole(start.get("y")) / EMU, max(0, whole(size.get("cx")) / EMU), max(0, whole(size.get("cy")) / EMU))

    def turn(self, at, box):
        """Turn and mirror what is drawn next round the middle of the box, as <a:xfrm> says."""
        angle, across, down = whole(at.get("rot")) / 60000, yes(at.get("flipH")), yes(at.get("flipV"))
        if angle or across or down:
            x, y = box[0] + box[2] / 2, box[1] + box[3] / 2
            cos, sin = math.cos(math.radians(angle)), math.sin(math.radians(angle))
            matrix = (-1 if across else 1, 0, 0, -1 if down else 1, 0, 0)
            self.page.transform(times(times((1, 0, 0, 1, -x, -y), matrix), (cos, sin, -sin, cos, x, y)))

    # ---------- one shape ----------
    def shape(self, el, box=None, fill=None):
        self.count += 1
        if self.count > MAX_SHAPES:
            raise DrawingError(drawing.TOO_MUCH)
        if self.count % 50 == 0:
            fb2_cancel.check()
        props = child(el, "spPr")
        at = child(props, "xfrm") if props is not None else None
        box = box or self.box(at)
        if box is None:
            return
        style = child(el, "style")
        paint = self.fill_of(props, style, fill, box)
        pen, ends = self.pen_of(props, style)
        page = self.page
        page.save()
        if at is not None:
            self.turn(at, box)
        page.save()
        page.transform((1, 0, 0, 1, box[0], box[1]))
        for path, how, line in self.outlines(props, box[2], box[3], name_of(el) == "cxnSp"):
            if paint and how:
                colour = paint[0]
                if how in ("light", "shade") and isinstance(colour, tuple):
                    to = 1 if how == "light" else 0
                    colour = tuple(c * 0.8 + to * 0.2 for c in colour)
                page.draw(path, colour, solid=paint[1], even_odd=True)
            if line and pen is not None:
                page.draw(path, pen=pen)
                self.arrow_heads(path, pen, ends)
        page.restore()
        place = child(el, "txXfrm")  # in SmartArt, the text has a place of its own
        if self.box(place) is not None:
            page.restore()
            page.save()
            self.turn(place, self.box(place))
        self.text_in(el, self.box(place) or box, style, at if self.box(place) is None else None, self.box(place) is None)
        page.restore()

    def outlines(self, props, w, h, line=False):
        made, own = (child(props, name) if props is not None else None for name in ("prstGeom", "custGeom"))
        said = {}
        for guide in (made if made is not None else own if own is not None else ()):
            if name_of(guide) == "avLst":
                for part in guide:
                    m = re.fullmatch(r"val\s+(-?\d{1,12})", (part.get("fmla") or "").strip()) if isinstance(part.tag, str) else None
                    if m:
                        said[part.get("name")] = int(m[1])
        if own is not None:
            return shape_outlines.own_outline(own, w, h, EMU, said)
        found = shape_outlines.ready_made(made.get("prst") or "rect", w, h, said) if made is not None else None
        return found or shape_outlines.ready_made("line" if line else "rect", w, h, {})

    def fill_of(self, props, style=None, group=None, box=None):
        """(paint, how solid) for the inside of a shape, or None."""
        for part in props if props is not None else ():
            kind = name_of(part)
            if kind == "noFill":
                return None
            if kind == "solidFill":
                return self.theme.colour(part)
            if kind == "gradFill":
                return self.gradient(part, box) if box else None
            if kind == "pattFill":
                fore, back = (self.theme.colour(child(part, name)) for name in ("fgClr", "bgClr"))
                fore, back = fore or ((0, 0, 0), 1), back or ((1, 1, 1), 1)
                m = re.search(r"\d+", part.get("prst") or "")
                much = min(1, int(m[0]) / 100) if m else 0.3
                return tuple(a * much + b * (1 - much) for a, b in zip(fore[0], back[0])), 1
            if kind == "blipFill" and box:
                image = self.image(part, box)
                return (self.tiles(part, image, box), 1) if image is not None else None
            if kind == "grpFill":
                return group
        link = child(style, "fillRef") if style is not None else None
        return self.theme.colour(link) if link is not None and whole(link.get("idx")) else None

    def gradient(self, el, box):
        stops = []
        for stop in child(el, "gsLst") if child(el, "gsLst") is not None else ():
            colour = self.theme.colour(stop)
            if colour:
                stops.append((share(stop.get("pos")), *colour))
        if not stops:
            return None
        stops.sort(key=lambda stop: stop[0])
        w, h = max(box[2], 0.01), max(box[3], 0.01)
        if child(el, "path") is not None:
            r = math.hypot(w, h) / 2
            middle = child(el, "path", "fillToRect")
            x, y = (w * (share(middle.get("l")) + 1 - share(middle.get("r"))) / 2, h * (share(middle.get("t")) + 1 - share(middle.get("b"))) / 2) \
                if middle is not None else (w / 2, h / 2)
            return Gradient((x, y, 0, x, y, r + math.hypot(x - w / 2, y - h / 2)), stops), 1
        line = child(el, "lin")
        angle = math.radians(whole(line.get("ang")) / 60000) if line is not None else 0
        cos, sin = math.cos(angle), math.sin(angle)
        half = (abs(w * cos) + abs(h * sin)) / 2
        return Gradient((w / 2 - cos * half, h / 2 - sin * half, w / 2 + cos * half, h / 2 + sin * half), stops), 1

    def pen_of(self, props, style):
        """(the Pen or None, [the arrow heads at its start and end])."""
        line, link = child(props, "ln") if props is not None else None, child(style, "lnRef") if style is not None else None
        number = whole(link.get("idx")) if link is not None else 0
        paint = self.theme.colour(link) if number else None
        width = self.theme.lines[min(number, len(self.theme.lines)) - 1] if number else 0.75
        dashes, cap, join, ends = (), 0, 1, [None, None]
        for part in line if line is not None else ():
            kind = name_of(part)
            if kind == "noFill":
                return None, ends
            if kind == "solidFill":
                paint = self.theme.colour(part)
            elif kind == "gradFill":
                paint = self.theme.colour(child(part, "gsLst", "gs")) or paint
            elif kind == "prstDash":
                dashes = {"dot": (1, 3), "sysDot": (1, 1), "dash": (4, 3), "sysDash": (3, 1), "lgDash": (8, 3), "dashDot": (4, 3, 1, 3),
                          "sysDashDot": (3, 1, 1, 1), "lgDashDot": (8, 3, 1, 3), "lgDashDotDot": (8, 3, 1, 3, 1, 3), "sysDashDotDot": (3, 1, 1, 1, 1, 1)}.get(part.get("val"), ())
            elif kind == "miter":
                join = 0
            elif kind in ("headEnd", "tailEnd") and (part.get("type") or "none") != "none":
                ends[kind == "tailEnd"] = part
        if paint is None:
            return None, ends
        if line is not None:
            width = whole(line.get("w"), round(width * EMU)) / EMU
            cap = {"rnd": 1, "sq": 2}.get(line.get("cap"), 0)
        width = max(0.25, width)
        return Pen(paint[0], width, cap, join, dashes=tuple(d * width for d in dashes), solid=paint[1]), ends

    def arrow_heads(self, path, pen, ends):
        points = [step[-2:] for step in path.steps if len(step) > 1]
        if len(points) < 2 or path.steps[-1][0] == "Z" or not any(end is not None for end in ends):
            return
        curved = path.steps[1]
        before = curved[1:3] if curved[0] == "C" else points[1]
        behind = path.steps[-1][3:5] if path.steps[-1][0] == "C" else points[-2]
        for end, tip, back in ((ends[0], points[0], before), (ends[1], points[-1], behind)):
            if end is None:
                continue
            sizes = {"sm": 2, "med": 3, "lg": 5}
            wide = sizes.get(end.get("w"), 3) * max(pen.width, 1.2) / 2
            long = sizes.get(end.get("len"), 3) * max(pen.width, 1.2)
            angle = math.atan2(tip[1] - back[1], tip[0] - back[0])
            matrix = math.cos(angle), math.sin(angle), -math.sin(angle), math.cos(angle), *tip
            kind = end.get("type")
            if kind == "oval":
                head = Path()
                head.ellipse(0, 0, long / 2, wide)
            elif kind == "diamond":
                head = shape_outlines.polygon((-long / 2, 0), (0, -wide), (long / 2, 0), (0, wide))
            elif kind == "arrow":
                self.page.draw(shape_outlines.polygon((-long, -wide), (0, 0), (-long, wide), closed=False).moved(matrix), pen=Pen(pen.paint, pen.width, solid=pen.solid))
                continue
            else:
                head = shape_outlines.polygon((-long, -wide), (0, 0), (-long, wide), (-long * (0.7 if kind == "stealth" else 1), 0))
            self.page.draw(head.moved(matrix), pen.paint, solid=pen.solid)

    # ---------- text in shapes ----------
    def text_in(self, el, box, style, at, inside):
        body = child(el, "txBody")
        old = child(el, "txbx", "txbxContent") if body is None else None
        if body is None and old is None:
            return
        link = child(style, "fontRef") if style is not None else None
        paint = self.theme.colour(link) if link is not None else None
        paint = paint[0] if paint else (0, 0, 0)
        pars = self.words.of_drawing(body, paint) if body is not None else self.words.of_word(old, paint)
        if not any(run.text.strip() for par in pars for run in par.runs):
            return
        props = child(body if body is not None else el, "bodyPr")
        edges = [whole(props.get(name) if props is not None else None, usual) / EMU
                 for name, usual in (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720))]
        self.page.save()
        if at is not None and (yes(at.get("flipH")) or yes(at.get("flipV"))):  # text is not mirrored with its shape, only turned
            x, y = box[0] + box[2] / 2, box[1] + box[3] / 2
            self.page.transform(times((1, 0, 0, 1, -x, -y), (-1 if yes(at.get("flipH")) else 1, 0, 0, -1 if yes(at.get("flipV")) else 1, x, y)))
        way = props.get("vert") if props is not None else None
        x, y, w, h = box
        kind = child(props, "prstTxWarp") if props is not None else None
        geometry = child(el, "spPr", "prstGeom")
        if inside and geometry is not None:
            inset = {"ellipse": 0.146, "flowChartConnector": 0.146, "diamond": 0.25, "flowChartDecision": 0.25, "hexagon": 0.1}.get(geometry.get("prst"))
            if inset:
                x, y, w, h = x + w * inset, y + h * inset, w * (1 - 2 * inset), h * (1 - 2 * inset)
        if way in ("vert", "vert270", "eaVert", "mongolianVert"):
            angle = -90 if way == "vert270" else 90
            cx, cy = x + w / 2, y + h / 2
            self.page.transform((0, 1 if angle > 0 else -1, -1 if angle > 0 else 1, 0, cx + (cy if angle > 0 else -cy), cy - (cx if angle > 0 else -cx)))
            x, y, w, h = cx - h / 2, cy - w / 2, h, w
        room, tall = max(1, w - edges[0] - edges[2]), h - edges[1] - edges[3]
        set_text = Letters(pars, room, (props.get("wrap") if props is not None else None) != "none")
        anchor = props.get("anchor") if props is not None else None
        over = tall - set_text.height
        top = y + edges[1] + (0 if anchor in (None, "t") else over / 2 if anchor in ("ctr", "just", "dist") else over)
        if anchor in ("ctr", "b") and over < 0:
            top = y + edges[1] + over / 2
        left = x + edges[0]
        if set_text.width > room + 1 and (props is not None and props.get("wrap") == "none" or kind is not None):
            left, room = left - (set_text.width - room) / 2, set_text.width
        set_text.draw(self.page, left, top, room, self.said)
        self.page.restore()

    # ---------- pictures ----------
    def image(self, fill, box):
        """The Pillow picture that <blipFill> shows in the box, cut as it says, or None."""
        blip = child(fill, "blip")
        rid = blip.get("{%s}embed" % R) if blip is not None else None
        if not rid:
            return None
        cut = child(fill, "srcRect")
        crop = tuple(share(cut.get(side)) if cut is not None else 0 for side in "ltrb")
        return sharp_picture(self.kept.setdefault((rid, crop), []), self.page, lambda: self.picture(rid), crop, box)

    def tiles(self, fill, image, box):
        w, h = max(box[2], 0.01), max(box[3], 0.01)
        if child(fill, "tile") is not None:
            wide, high = image.width * 0.75, image.height * 0.75
        else:
            wide, high = w, h
        return drawing.Tiles(lambda page: page.picture(image, (wide, 0, 0, high, 0, 0)), 0, 0, wide, high)

    def photo(self, el, box=None):
        props = child(el, "spPr")
        at = child(props, "xfrm") if props is not None else None
        box = box or self.box(at)
        image = self.image(child(el, "blipFill"), box) if child(el, "blipFill") is not None else None
        if box is None or image is None or not box[2] or not box[3]:
            return
        self.page.save()
        if at is not None:
            self.turn(at, box)
        geometry = child(props, "prstGeom")
        outline = None
        if geometry is not None and geometry.get("prst") not in (None, "rect"):
            outline = self.outlines(props, box[2], box[3])[0][0].moved((1, 0, 0, 1, box[0], box[1]))
            self.page.save()
            self.page.clip(outline)
        self.page.picture(image, (box[2], 0, 0, box[3], box[0], box[1]))
        if outline is not None:
            self.page.restore()
        pen, _ = self.pen_of(props, None)
        if pen is not None:
            if outline is None:
                outline = Path()
                outline.rect(*box)
            self.page.draw(outline, pen=pen)
        self.page.restore()


def sharp_picture(found, page, data, crop, box):
    """The Pillow picture of the file data(), cut, with pixels enough for the box on the page; None if it cannot be read. found:
    [(picture, its Drawn)] of those made of it before, to which a new one is added."""
    if not found:
        found.append(picture_of(data(), crop))
    image, drawn = found[-1]
    if drawn is not None and box and page is not None:
        scale = drawing.scale_of(page.matrix)
        size = [abs(side) * scale / max(0.01, 1 - sum(max(0, min(0.99, part)) for part in crop[k::2])) for k, side in enumerate(box[2:4])]
        if not drawn.is_sharp(size):
            image, drawn = picture_of(data(), crop, size)
            if image is not None:
                found.append((image, drawn))
    return found[-1][0]


def picture_of(data, crop=(0, 0, 0, 0), size=None):
    """(the file data of a picture of any kind as a Pillow picture, cut, or None if it cannot be read; its Drawn if it is a
    drawing). size: see drawing.draw."""
    if not data:
        return None, None
    drawn = None
    if drawing.kind_of(data):
        try:
            drawn = drawing.draw(data, size)
        except DrawingError:
            return None, None
        data = drawn.data
    image = drawing.opened(data)
    if image is not None and any(0 < part < 1 for part in crop):
        left, top, right, bottom = (max(0, min(0.99, part)) for part in crop)
        box = round(left * image.width), round(top * image.height), round((1 - right) * image.width), round((1 - bottom) * image.height)
        if box[2] > box[0] and box[3] > box[1]:
            image = image.crop(box)
    return image, drawn


def draw_shapes(el, size, theme=None, picture=None, words=None):
    """The drawing.Drawn of the shape, picture or group el in the size (width, height) in points."""
    width, height = size
    if not (width > 0 or height > 0) or max(width, height) > 5000:
        raise DrawingError(drawing.DRAWN)
    edge = 2  # room for the lines, half of which stands outside the shapes
    page = Page(max(width, 1) + 2 * edge, max(height, 1) + 2 * edge)
    page.stretches = True
    shapes = Shapes(page, theme, picture, words)
    page.transform((1, 0, 0, 1, edge, edge))
    box = 0, 0, width, height
    kind = name_of(el)
    if kind in GROUPS:
        shapes.group(el, None if kind == "wpc" else box)
    elif kind == "pic":
        shapes.photo(el, box)
    else:
        shapes.shape(el, box)
    if not page.shared.parts:
        raise DrawingError(drawing.DRAWN)
    return drawing.finish(page, " ".join(" ".join(shapes.said).split())[:2000])
