"""The pictures and drawings in the text of a Word file, for docx_to_fb2: pictures are taken as they are (cut and turned
as Word shows them); charts, SmartArt, groups and shapes are drawn."""
import re

from lxml import etree

import book_extras as extras
import drawing
import fb2_pictures
import office_shapes
import vml_shapes
from drawing import DrawingError
from office_shapes import A, KNOWN, MC, R, W, child, name_of, share, whole, yes

V = vml_shapes.V
GROUPS = office_shapes.GROUPS | {"group"}
MOST_LETTERS = 1500  # of the text in a group of shapes that becomes a part of its picture; more of it stays text
MOST_HEIGHT = 500  # points: a higher shape without text is the ground or frame of a page
LEFT_OUT = "A chart or shape drawn in Word cannot be converted, so it was left out."
DIAGRAM = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"


def choice_of(el):
    """Of the ways in which Word stores a drawing (<mc:AlternateContent>), the newest that this program can read."""
    choices = [c for c in el if c.tag == "{%s}Choice" % MC]
    for c in choices:
        if set((c.get("Requires") or "").split()) <= KNOWN:
            return c
    found = el.find("{%s}Fallback" % MC)
    return found if found is not None and len(found) else choices[0] if choices else None


def own_parts(el):
    """The elements of a drawing without those inside its text boxes."""
    todo = [el]
    while todo:
        part = todo.pop()
        yield part
        if name_of(part) in ("txbxContent", "txBody"):
            continue
        children = list(part)
        if part.tag == "{%s}AlternateContent" % MC:
            chosen = choice_of(part)
            children = [chosen] if chosen is not None else []
        todo += reversed([c for c in children if isinstance(c.tag, str)])


WRAPS = {"wrapSquare": "square", "wrapTight": "square", "wrapThrough": "square", "wrapTopAndBottom": "line",
         "square": "square", "tight": "square", "through": "square", "topandbottom": "line"}
AREAS = {"page": "page", "margin": "text", "column": "text", "character": "text", "leftMargin": "left", "rightMargin": "right",
         "insideMargin": "left", "outsideMargin": "right", "text": "text", "char": "text", "left-margin-area": "left",
         "right-margin-area": "right", "inner-margin-area": "left", "outer-margin-area": "right"}
DOWN_AREAS = {"page": "page", "margin": "text", "topMargin": "top", "bottomMargin": "bottom", "insideMargin": "top",
              "outsideMargin": "bottom", "top-margin-area": "top", "bottom-margin-area": "bottom"}  # others: the paragraph
ALIGNS = {"left": "left", "inside": "left", "center": "center", "right": "right", "outside": "right", "top": "top",
          "bottom": "bottom"}


def head_frame(el):
    """The size that the file gives for WordArt of older versions, which stands turned on the page; None for all else."""
    shape = next((part for part in el if name_of(part) in vml_shapes.SHAPES and child(part, "textpath") is not None), None)
    return vml_shapes.size_of(shape) if shape is not None else None


def head_place(el):
    """Where the drawing of a header or footer stands, for extras.logo_place: (across, down, wrap); None if it stands in
    its line."""
    parts = list(own_parts(el))
    anchor = next((part for part in parts if name_of(part) == "anchor"), None)
    if anchor is not None:
        found = []
        for name, areas in (("positionH", AREAS), ("positionV", DOWN_AREAS)):
            place = child(anchor, name)
            align, offset = (child(place, part) if place is not None else None for part in ("align", "posOffset"))
            found.append((areas.get(place.get("relativeFrom") if place is not None else "", "text" if areas is AREAS else "par"),
                          ALIGNS.get((align.text or "").strip(), "") if align is not None else "",
                          whole_number(offset.text) / 12700 if offset is not None else 0))
        return *found, next((WRAPS[name_of(part)] for part in anchor if name_of(part) in WRAPS), "")
    from docx_to_fb2 import lengths
    shape = next((part for part in el if part.tag in {"{%s}%s" % (V, name) for name in vml_shapes.SHAPES | {"group"}}), None)
    style = lengths(shape.get("style")) if shape is not None else {}
    if style.get("position") != "absolute":
        return None

    def offset(*names):
        return next((style[name] for name in names if isinstance(style.get(name), float)), 0)
    wrap = child(shape, "wrap")
    return ((AREAS.get(style.get("mso-position-horizontal-relative"), "text"), ALIGNS.get(style.get("mso-position-horizontal"), ""),
             offset("margin-left", "left")),
            (DOWN_AREAS.get(style.get("mso-position-vertical-relative"), "par"), ALIGNS.get(style.get("mso-position-vertical"), ""),
             offset("margin-top", "top")), WRAPS.get((wrap.get("type") or "").lower(), "") if wrap is not None else "")


def paleness(el):
    """(how much of the contrast of the picture in the drawing is left, how much brighter it is), as fb2_pictures.paler takes
    them."""
    gain, black = 1, 0
    for part in own_parts(el):
        if name_of(part) == "lum":
            gain, black = 1 + whole_number(part.get("contrast")) / 100000, whole_number(part.get("bright")) / 200000
        elif name_of(part) == "alphaModFix":
            gain = whole_number(part.get("amt") or "100000") / 100000
            black = (1 - gain) / 2
        elif name_of(part) == "imagedata":
            gain, black = (int(m[1]) / (65536 if m[2] else 1) if (m := re.fullmatch(r"(-?\d{1,6})(f?)", part.get(name) or "")) else
                           float(part.get(name)) if re.fullmatch(r"-?\d?\.\d{1,6}", part.get(name) or "") else usual
                           for name, usual in (("gain", 1), ("blacklevel", 0)))
    return gain, black


def whole_number(text):
    return whole((text or "").strip())


class Drawings:
    """Reads the drawings of the Word file that book, the reader, has open."""

    def __init__(self, book):
        self.book = book
        self.theme = None
        self.kinds = {}  # the shape types of older versions of Word, by their names
        self.schemes = {}  # paragraph -> {drawing in it: the pictures for it}
        self.in_head = False  # reading a header or footer
        self.apart = set()  # the shapes that stand together with too much text for a picture

    # ---------- what the file holds ----------
    def look(self):
        if self.theme is None:
            data = next((rel.target_part.blob for rel in self.book.part.rels.values()
                         if rel.reltype.endswith("/theme") and not rel.is_external), None)
            self.theme = office_shapes.Theme(data)
        return self.theme

    def data(self, rid):
        rel = self.book.rel_part.rels.get(rid)
        return None if rel is None or rel.is_external else rel.target_part.blob

    def keep(self, key, data, drawn=False):
        """The id in the book for the picture file data."""
        from docx_to_fb2 import KEPT_PICTURES
        binaries = self.book.binaries
        if key not in binaries:
            ctype = fb2_pictures.kind_of(data)
            binaries[key] = f"{'drawing' if drawn else 'img'}{len(binaries) + 1}.{KEPT_PICTURES[ctype]}", ctype, data
        return binaries[key][0]

    # ---------- shapes that stand together without being a group ----------
    def together(self, el):
        """Many draw a scheme of boxes and arrows without making a group of them. If el is one of such shapes that hang on
        one paragraph: (the pictures for all of them, given for the first one); else None."""
        p = el.getparent()
        while p is not None and p.tag != "{%s}p" % W:
            p = p.getparent()
        if p is None:
            return None
        if p not in self.schemes:
            loose = self.loose(p)
            self.schemes[p] = {}
            if loose:
                found = self.scheme(loose)
                if found:
                    self.schemes[p] = {one[0]: [] for one in loose}
                    self.schemes[p][loose[0][0]] = found
                elif len(loose) > 5:
                    self.apart |= {one[0] for one in loose}
        return self.schemes[p].get(el)

    def loose(self, p):
        """[(element, what is drawn, (left, top, width, height), all its parts)] for the loose shapes of the paragraph that
        make a scheme, or an empty list."""
        found, lines, several = [], 0, 0
        for el in own_parts(p):
            if name_of(el) == "drawing":
                place = child(el, "anchor")
                inside = child(place, "graphic", "graphicData") if place is not None else None
                inside = next((c for c in inside if isinstance(c.tag, str)), None) if inside is not None else None
                size = child(place, "extent") if place is not None else None
                if inside is None or size is None or name_of(inside) not in ("wsp", "wgp"):
                    continue
                at = [(child(place, name), child(place, name, "posOffset")) for name in ("positionH", "positionV")]
                if any(offset is None or way.get("relativeFrom") not in ("column", "paragraph", "character", "line") for way, offset in at):
                    continue
                box = tuple(whole_number(offset.text) / 12700 for _, offset in at) + (whole(size.get("cx")) / 12700, whole(size.get("cy")) / 12700)
                parts = list(own_parts(el))
                kinds = {part.get("prst") for part in parts if name_of(part) == "prstGeom"}
                lines += any("onnector" in (kind or "") or kind == "line" for kind in kinds)
                several += any(kind and "onnector" not in kind and kind not in ("line", "rect") for kind in kinds)
                found.append((el, inside, box, parts))
            elif name_of(el) in ("pict", "object"):
                shapes = [part for part in el if part.tag in {"{%s}%s" % (V, name) for name in vml_shapes.SHAPES | {"group"}}]
                boxes = [vml_shapes.page_box(shape) for shape in shapes]
                if not shapes or None in boxes or any(child(shape, "imagedata") is not None or child(shape, "textpath") is not None for shape in shapes):
                    continue
                parts = list(own_parts(el))
                for shape, box in zip(shapes, boxes):
                    lines += name_of(shape) == "line"
                    several += name_of(shape) in ("oval", "roundrect", "group") or name_of(shape) == "shape" and not (shape.get("type") or "").endswith(("t202", "t32", "t75"))
                    lines += (shape.get("type") or "").endswith("t32")
                    found.append((el, shape, box, parts))
        if lines == len(found):  # lines alone; those across the page are kept as such
            return found if lines > 1 and any(box[3] > 2 for _, _, box, _ in found) else []
        return found if len(found) > 2 and (lines or several > 1) else []

    def scheme(self, loose):
        letters = sum(self.letters(list(own_parts(what))) for _, what, _, _ in loose)
        left, top = min(box[0] for _, _, box, _ in loose), min(box[1] for _, _, box, _ in loose)
        width, height = max(box[0] + box[2] for _, _, box, _ in loose) - left, max(box[1] + box[3] for _, _, box, _ in loose) - top
        if letters > max(MOST_LETTERS, 40 * len(loose)) or not 10 < max(width, height) < 1500 or min(width, height) < 1 or not letters and height > MOST_HEIGHT:
            return []
        edge = 2
        page = drawing.Page(width + 2 * edge, height + 2 * edge)
        page.stretches = True
        page.transform((1, 0, 0, 1, edge - left, edge - top))
        shapes = office_shapes.Shapes(page, self.look(), self.data, self.words())
        for el in {one[0]: None for one in loose}:
            self.find_kinds(el)
        old = vml_shapes.Old(page, self.kinds, self.look(), self.data, self.words())
        old.said = shapes.said
        try:
            for _, what, box, _ in sorted(loose, key=lambda one: one[2][2] * one[2][3] == 0):
                if what.tag.startswith("{%s}" % V):
                    old.draw(what, box)
                elif name_of(what) == "wgp":
                    shapes.group(what, box)
                else:
                    shapes.shape(what, box)
            done = drawing.finish(page, " ".join(" ".join(shapes.said).split())[:4000])
        except DrawingError:
            return []
        bid = self.keep(f"drawing of {len(self.book.binaries)}", done.data, drawn=True)
        return [extras.Picture(bid, done.text, done.width, done.height)]

    def find_kinds(self, el):
        for kind in el.iter("{%s}shapetype" % V):
            if kind.get("id"):
                self.kinds[kind.get("id")] = kind

    # ---------- one drawing ----------
    def read(self, el):
        """The pictures (extras.Picture) for a <w:drawing>, <w:pict> or <w:object>. The paragraphs of its text boxes go to
        the text boxes that wait in the book."""
        found = []
        self.find_kinds(el)
        found_together = self.together(el)
        if found_together is not None:
            return found_together
        parts = list(own_parts(el))
        if name_of(el) == "drawing":
            places = [part for part in parts if name_of(part) in ("inline", "anchor")]
            for place in places:
                found += self.new_drawing(el, place, parts)
            if not places:
                self.boxes(parts)
        else:
            shapes = [part for part in el if part.tag in {"{%s}%s" % (V, name) for name in vml_shapes.SHAPES | {"group"}}]
            for part in shapes:
                found += self.old_drawing(el, part, parts, len(shapes) == 1)
        return found

    def boxes(self, parts):
        from docx_to_fb2 import word_text
        self.book.pending += [word_text(part) if name_of(part) == "txBody" else part for part in parts if name_of(part) in ("txbxContent", "txBody")]

    @staticmethod
    def letters(parts):
        """How many letters the text boxes among the parts hold; a table or drawing in one counts as many."""
        found = 0
        for box in parts:
            if name_of(box) in ("txbxContent", "txBody"):
                found += sum(len((t.text or "").strip()) for t in box.iter("{%s}t" % W, "{%s}t" % A))
                if next(box.iter("{%s}tbl" % W, "{%s}drawing" % W, "{%s}pict" % W, "{%s}object" % W), None) is not None:
                    found += MOST_LETTERS + 1
        return found

    def place(self, el, parts, size, alone=True):
        """(width, height, side, how far it reaches below the line) of what is drawn, for extras.Picture."""
        side = self.book.side(el, parts) if alone else None
        run = next(el.iterancestors("{%s}r" % W), None)  # which may be lowered, as those of formulas are
        moved = run.find("{%s}rPr/{%s}position" % (W, W)) if run is not None else None
        return (*size, side and side[0], -whole(moved.get("{%s}val" % W)) / 2 if moved is not None else 0)

    def failed(self):
        if LEFT_OUT not in self.book.warnings:
            self.book.warnings.append(LEFT_OUT)
        return []

    def drawn(self, el, key, parts, make, alt="", alone=True):
        """The picture that make() draws, or none, with a warning."""
        try:
            done = make()
        except DrawingError:
            return self.failed()
        bid = self.keep(key, done.data, drawn=True)
        return [extras.Picture(bid, alt or done.text, *self.place(el, parts, (done.width, done.height), alone))]

    def new_drawing(self, el, place, parts):
        size = child(place, "extent")
        size = (whole(size.get("cx")) / 12700, whole(size.get("cy")) / 12700) if size is not None else (0, 0)
        about = child(place, "docPr")
        alt = about.get("descr") or "" if about is not None else ""
        name = about.get("name") or alt if about is not None else ""
        inside = next((c for c in child(place, "graphic", "graphicData") if isinstance(c.tag, str)), None) \
            if child(place, "graphic", "graphicData") is not None else None
        kind = name_of(inside) if inside is not None else ""
        key = f"drawing of {len(self.book.binaries)}"
        if kind == "pic":
            return self.photo(el, inside, parts, size, alt, name)
        if kind == "chart":
            data = self.data(inside.get("{%s}id" % R))
            if data:
                import office_chart
                return self.drawn(el, key, parts, lambda: office_chart.draw_chart(data, size, self.look()), alt)
            return self.failed()
        if kind == "relIds":
            return self.smart_art(el, inside, parts, size, alt, key)
        if kind in GROUPS:
            return self.group(el, inside, parts, size, alt, name, key)
        if kind == "wsp":
            if self.letters(parts):
                self.boxes(parts)
                return []
            if self.is_line(parts):
                return []
            if yes(place.get("behindDoc")) or max(size) < 4 or size[1] > MOST_HEIGHT or yes(about.get("hidden") if about is not None else None):
                return []
            kind = child(inside, "spPr", "prstGeom")
            if el in self.apart and kind is not None and ("onnector" in kind.get("prst", "") or kind.get("prst") == "line"):
                return self.failed()  # what it joined has become text
            return self.shape(el, parts, key, lambda: self.draw_new(inside, size), alt)
        if kind:
            return self.failed()
        return []

    def shape(self, el, parts, key, make, alt):
        """A shape without text: nothing is said of one that is not seen."""
        try:
            done = make()
        except DrawingError:
            return []
        return [extras.Picture(self.keep(key, done.data, drawn=True), alt, *self.place(el, parts, (done.width, done.height)))]

    def is_line(self, parts):
        """True for a line across the page, which the finder of such lines then knows of."""
        from docx_to_fb2 import is_line
        if self.in_head:
            return False  # there it is drawn
        if any(is_line(part) for part in parts):
            if self.book.lines:
                self.book.lines.drawn += 1
            return True
        return False

    def words(self):
        base = getattr(self.book, "base", None) or (None, None)
        return office_shapes.Words(self.look(), base[1] or 11, base[0])

    def draw_new(self, el, size, data=None):
        return office_shapes.draw_shapes(el, size, self.look(), data or self.data, self.words())

    def smart_art(self, el, ids, parts, size, alt, key):
        """SmartArt: Word keeps with it how it looked; without that, its texts are kept."""
        rels = self.book.rel_part.rels
        model = self.data(ids.get("{%s}dm" % R))
        try:
            root = etree.fromstring(model, etree.XMLParser(resolve_entities=False, no_network=True)) if model else None
        except (etree.XMLSyntaxError, ValueError):
            root = None
        said = next((part.get("relId") for part in root.iter("{*}dataModelExt")), None) if root is not None else None
        rel = rels.get(said) if said else None
        if rel is None or rel.is_external or rel.reltype != DIAGRAM:
            all_of_them = [rel for rel in rels.values() if rel.reltype == DIAGRAM and not rel.is_external]
            rel = all_of_them[0] if len(all_of_them) == 1 else None
        if rel is not None:
            part = rel.target_part

            def data(rid):
                own = part.rels.get(rid)
                return None if own is None or own.is_external else own.target_part.blob
            try:
                shown = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
                tree = next((c for c in shown if name_of(c) == "spTree"), None)
                if tree is not None:
                    done = self.draw_new(tree, size, data)
                    return [extras.Picture(self.keep(key, done.data, drawn=True), alt or done.text, *self.place(el, parts, (done.width, done.height)))]
            except (DrawingError, etree.XMLSyntaxError, ValueError):
                pass
        from docx_to_fb2 import word_text
        bodies = [t for t in root.iter("{*}t") if any(name_of(c) == "p" for c in t)] if root is not None else []
        texts = [word_text(body) for body in bodies if "".join(body.itertext()).strip()]
        self.book.pending += texts
        return [] if texts else self.failed()

    def group(self, el, inside, parts, size, alt, name, key):
        photos = [part for part in parts if name_of(part) == "pic"]
        shapes = [part for part in parts if name_of(part) in office_shapes.SHAPES]
        plain = [part for part in shapes if self.is_caption(part)]
        letters = self.letters(parts)
        if letters > MOST_LETTERS or len(photos) == 1 and len(plain) == len(shapes) or letters and not photos and not self.is_scheme(shapes):
            self.boxes(parts)
            found = []
            for photo in photos:
                own = child(photo, "spPr", "xfrm", "ext")
                shown = (whole(own.get("cx")) / 12700, whole(own.get("cy")) / 12700) if own is not None else (None, None)
                found += self.photo(el, photo, parts, size if len(photos) == 1 else shown, alt, name, alone=len(photos) == 1)
            return found
        return self.drawn(el, key, parts, lambda: self.draw_new(inside, size), alt)

    @staticmethod
    def is_scheme(shapes):
        """False for a group of text boxes with nothing but rectangles round and behind them."""
        kinds = [child(shape, "spPr", "prstGeom") for shape in shapes]
        return any(kind is None or kind.get("prst") != "rect" for kind in kinds) or \
            sum(child(shape, "txbx") is not None or child(shape, "txBody") is not None for shape in shapes) > 2

    @staticmethod
    def is_caption(shape):
        """True for a shape that is nothing but a place for text."""
        props = child(shape, "spPr")
        if child(shape, "txbx") is None and child(shape, "txBody") is None or props is None:
            return False
        line = child(props, "ln")
        no_line = line is None or child(line, "noFill") is not None
        kind = child(props, "prstGeom")
        return no_line and (kind is None or kind.get("prst") == "rect")

    # ---------- pictures ----------
    def photo(self, el, pic, parts, size, alt, name, alone=True):
        fill, at = child(pic, "blipFill"), child(pic, "spPr", "xfrm")
        blip = child(fill, "blip") if fill is not None else None
        rid = blip.get("{%s}embed" % R) or blip.get("{%s}link" % R) if blip is not None else None
        if not rid:
            return []
        cut = child(fill, "srcRect")
        crop = tuple(share(cut.get(side)) for side in "ltrb") if cut is not None else (0, 0, 0, 0)
        turn = whole(at.get("rot")) / 60000 if at is not None else 0
        flip = (yes(at.get("flipH")), yes(at.get("flipV"))) if at is not None else (False, False)
        return self.changed(el, rid, parts, size, alt, name, crop, turn, flip, alone)

    def changed(self, el, rid, parts, size, alt, name, crop=(0, 0, 0, 0), turn=0, flip=(False, False), alone=True):
        """The picture with the number rid, cut and turned."""
        book = self.book
        bid = book.picture(rid, name or f"picture {rid}", size)
        if bid is None:
            return []
        key, (_, _, data) = next(item for item in book.binaries.items() if item[1][0] == bid)
        said = getattr(book, "drawings", {}).get(key)
        if said is not None and not alt:
            alt = said.text
        if said is not None and not all(size):
            size = said.size(*(side or 0 for side in size))
        change = f"{key} {crop} {turn} {flip}"
        if change in book.binaries:
            data, bid = None, book.binaries[change][0]
        try:
            new, size = fb2_pictures.changed(book.binaries[key][2], crop, turn, flip, size)
        except Exception:  # Cancel (not an Exception) goes through: the picture is damaged, and is shown as it is
            new = None
        if data is not None and new is not None and new is not data:
            bid = self.keep(change, new, drawn=said is not None)
        return [extras.Picture(bid, alt, *self.place(el, parts, size, alone))]

    # ---------- drawings of older versions ----------
    def old_drawing(self, el, shape, parts, alone):
        size = vml_shapes.size_of(shape) or (None, None)
        name = name_of(shape)
        own = list(own_parts(shape))
        alt = shape.get("alt") or ""
        key = f"drawing of {len(self.book.binaries)}"
        inside = [part for part in own if part is not shape and name_of(part) in vml_shapes.SHAPES] if name == "group" else [shape]
        photos = [part for part in inside if child(part, "imagedata") is not None]
        letters = self.letters(own)
        if name != "group" and not photos:
            text = child(shape, "textpath")
            art = text is not None and (text.get("string") or "").strip()  # WordArt
            if art and extras.holds("heads"):  # e-books and plain texts have its words
                try:
                    done = self.draw_old(shape)
                except (DrawingError, ArithmeticError, ValueError):
                    done = None
                if done is not None:
                    return [extras.Picture(self.keep(key, done.data, drawn=True), " ".join(art.split()),
                                           *self.place(el, parts, (done.width, done.height), alone))]
            if art:
                box = etree.Element("{%s}txbxContent" % W)
                for line in text.get("string").splitlines()[:100]:
                    p = etree.SubElement(box, "{%s}p" % W)
                    etree.SubElement(etree.SubElement(p, "{%s}r" % W), "{%s}t" % W).text = extras.clean(line)
                self.book.pending.append(box)
                return []
            if letters:
                self.boxes(own)
                return []
            if self.is_line(own) or child(shape, "textbox") is not None and not letters:
                return []
            if el in self.apart and (name == "line" or (shape.get("type") or "").endswith("t32")):
                return self.failed()  # what it joined has become text
            if not size[0] and not size[1] or (size[1] or 0) > MOST_HEIGHT or "z-index:-" in (shape.get("style") or "").replace(" ", ""):
                return []
            return self.shape(el, parts, key, lambda: self.draw_old(shape), alt) if alone or name != "shape" or shape.get("type") or shape.get("path") else []
        captions = [part for part in inside if child(part, "textbox") is not None and vml_shapes.off(part.get("stroked"))]
        if photos and (len(inside) == len(photos) == 1 or len(photos) == 1 and len(captions) == len(inside) - 1 or letters > MOST_LETTERS):
            self.boxes(own)
            found = []
            for photo in photos:
                image, style = child(photo, "imagedata"), vml_shapes.styled(photo)
                rid = image.get("{%s}id" % R) or image.get("{%s}pict" % R) or image.get("{%s}href" % R)
                if not rid:
                    continue
                crop = tuple(vml_shapes.fraction(image.get("crop" + side)) for side in ("left", "top", "right", "bottom"))
                turn, flip = style.get("rotation", ""), style.get("flip", "").lower()
                turn = vml_shapes.fraction(turn[:-2]) / 65536 if turn.endswith("fd") else vml_shapes.fraction(turn)
                found += self.changed(el, rid, parts, size if len(photos) == 1 else (None, None), alt, image.get("{urn:schemas-microsoft-com:office:office}title") or "",
                                      crop, turn, ("x" in flip, "y" in flip), alone and len(photos) == 1)
            return found
        if letters > MOST_LETTERS or letters and len(inside) == 1:
            self.boxes(own)
            return []
        return self.drawn(el, key, parts, lambda: self.draw_old(shape), alt, alone)

    def draw_old(self, shape):
        return vml_shapes.draw_old(shape, self.kinds, self.look(), self.data, self.words())
