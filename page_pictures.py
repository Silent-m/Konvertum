"""The pictures of a web page or a page of an EPUB book that are not written as a plain <img>: drawings inside the page
itself (<svg>), files in <object> and <embed>, the still picture of a film, and pictures that the page gives in several
sizes or fetches only when they come into sight. prepare() turns all of them into <img>, which the readers know."""
import re

from lxml import etree

import fb2_cancel

SVG = "http://www.w3.org/2000/svg"
XHTML = "http://www.w3.org/1999/xhtml"
XLINK = "http://www.w3.org/1999/xlink"
MAX_STYLES = 200_000  # letters of the page's style sheets that a drawing in it is read with
MAX_PARTS = 200  # parts from elsewhere in the page that one drawing uses
ICON = 32  # units: a drawing no larger than this that the page itself calls an ornament is a sign of its menus
# The names of SVG that have capital letters, which the parser of web pages makes small.
NAMES = {name.lower(): name for name in """
clipPath foreignObject linearGradient radialGradient textPath feBlend feColorMatrix feComponentTransfer feComposite
feConvolveMatrix feDiffuseLighting feDisplacementMap feDistantLight feDropShadow feFlood feFuncA feFuncB feFuncG feFuncR
feGaussianBlur feImage feMerge feMergeNode feMorphology feOffset fePointLight feSpecularLighting feSpotLight feTile
feTurbulence viewBox preserveAspectRatio gradientUnits gradientTransform patternUnits patternContentUnits
patternTransform spreadMethod clipPathUnits maskUnits maskContentUnits markerWidth markerHeight markerUnits refX refY
textLength lengthAdjust startOffset stdDeviation requiredExtensions requiredFeatures systemLanguage filterUnits
primitiveUnits pathLength tableValues baseFrequency numOctaves
""".split()}
EMPTY = {"defs", "symbol", "title", "desc", "metadata", "style", "script", "clipPath", "mask", "marker", "pattern",
         "linearGradient", "radialGradient", "filter"}
HOLDERS = {"svg", "g", "a", "switch"}
PICTURE = re.compile(r"\.(?:svgz?|png|jpe?g|jfif|gif|webp|bmp|tiff?|emf|wmf)$", re.I)
NAMED = re.compile(r"url\(\s*[\"']?#([^\"')\s]+)")
LATER = ("data-src", "data-original", "data-lazy-src", "data-actualsrc", "data-hi-res-src")
SETS = ("srcset", "data-srcset", "data-lazy-srcset")


def tag(el):
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def svg_name(el):
    name = tag(el)
    return NAMES.get(name.lower(), name)


def number(value):
    m = re.match(r"\s*(\d+(?:\.\d+)?)\s*(?:px)?\s*$", value or "")
    return float(m[1]) if m else None


def shows(el):
    """What the <svg> element shows: "" for nothing, "pictures" for picture files only, "drawing"."""
    found = ""
    for child in el:
        name = svg_name(child)
        if not name or name in EMPTY:
            continue
        inside = shows(child) if name in HOLDERS else "pictures" if name == "image" else "drawing"
        if inside == "drawing":
            return inside
        found = found or inside
    return found


def is_ornament(el):
    """True for a small sign that the page itself hides from those who are read the page aloud, as in menus."""
    box = re.findall(r"[-\d.]+", el.get("viewBox") or el.get("viewbox") or "")
    sides = [number(el.get("width")) or number(box[2] if len(box) == 4 else ""),
             number(el.get("height")) or number(box[3] if len(box) == 4 else "")]
    small = all(side is not None and side <= ICON for side in sides)
    quiet = el.get("aria-hidden") == "true" or el.get("role") == "presentation"
    return small and (quiet or any(tag(up) in ("a", "button", "summary") for up in el.iterancestors()))


def in_svg(el, address):
    """A copy of the SVG element el with the names of SVG. address(name): what a link to a picture file becomes."""
    def made(old, parent, plain):
        name = tag(old)
        own = not plain or name == "svg"
        full = f"{{{SVG}}}{svg_name(old)}" if own else f"{{{XHTML}}}{name}"
        new = etree.Element(full, nsmap={None: SVG}) if parent is None else etree.SubElement(parent, full)
        for key, value in old.attrib.items():
            local = key.rsplit("}", 1)[-1]
            if local in ("xlink:href", "href"):
                if name in ("image", "feImage", "feimage") and not value.lstrip().startswith(("data:", "#")):
                    value = address(value.strip())
                if new.get("href") is None or local == "href" and "}" not in key:
                    new.set("href", value)
            elif key == "{http://www.w3.org/XML/1998/namespace}space":
                new.set(key, value)
            elif "}" not in key and ":" not in key:
                new.set(NAMES.get(key.lower(), key) if own else key, value)
        new.text = old.text
        for child in old:
            if isinstance(child.tag, str):
                last = made(child, new, not own or svg_name(old) == "foreignObject")
                last.tail = child.tail
            elif child.tail:
                if len(new):
                    new[-1].tail = (new[-1].tail or "") + child.tail
                else:
                    new.text = (new.text or "") + child.tail
        return new
    return made(el, None, False)


def names_used(root):
    """The names of the parts that the elements under root point to."""
    found = set()
    for el in root.iter(etree.Element):
        for key, value in el.attrib.items():
            if key == "href" and value.startswith("#"):
                found.add(value[1:])
            elif "url(" in value:
                found.update(NAMED.findall(value))
    return found


class Page:
    """What the drawings of one page have in common."""

    def __init__(self, root, styles, address):
        self.root, self.address = root, address
        self.styles = styles if len(styles) <= MAX_STYLES else ""
        self.ids = None

    def file(self, el):
        """The <svg> element as an SVG file. Parts that it takes from other drawings in the page are put into it."""
        new = in_svg(el, self.address)
        have = {part.get("id") for part in new.iter(etree.Element) if part.get("id")}
        wanted, more = names_used(new) - have, None
        for _ in range(MAX_PARTS):
            if not wanted:
                break
            name = wanted.pop()
            have.add(name)
            if self.ids is None:
                self.ids = {}
                for part in self.root.iter(etree.Element):
                    if part.get("id"):
                        self.ids.setdefault(part.get("id"), part)
            part = self.ids.get(name)
            if part is None or svg_name(part) == "svg" and part in el.iterancestors():
                continue
            if more is None:
                more = etree.Element(f"{{{SVG}}}defs")
                new.insert(0, more)
            part = in_svg(part, self.address)
            part.tail = None
            more.append(part)
            have.update(inner.get("id") for inner in part.iter(etree.Element) if inner.get("id"))
            wanted |= names_used(part) - have
        if self.styles and any(part.get("class") for part in new.iter(etree.Element)):
            style = etree.Element(f"{{{SVG}}}style")
            style.text = re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", self.styles)
            new.insert(0, style)
        return etree.tostring(new, encoding="utf-8")


def largest(value):
    """The address of the largest picture in a srcset, such as "a.jpg 480w, b.jpg 960w"."""
    best, address = -1, ""
    for part in re.findall(r"\s*([^\s,]\S*[^\s,]|[^\s,])(?:\s+([\d.]+)[wx])?\s*(?:,|$)", value or "") if len(value or "") < 20_000 else ():
        size = float(part[1]) if re.fullmatch(r"\d+(\.\d+)?", part[1]) else 1
        if size > best and not part[0].startswith("data:"):
            best, address = size, part[0]
    return address


def lazy(img):
    """Give an <img> that has no address yet, or only that of an empty picture, the one that the page keeps for it."""
    src = (img.get("src") or "").strip()
    if src and not (src.startswith("data:") and len(src) < 1000 and any(img.get(name) for name in LATER + SETS)):
        return
    found = next((img.get(name).strip() for name in LATER if (img.get(name) or "").strip()), "") or \
        next(filter(None, (largest(img.get(name)) for name in SETS)), "")
    around = img.getparent()
    if not found and around is not None and tag(around) == "picture":
        found = next(filter(None, (largest(source.get(name)) for source in around if tag(source) == "source" for name in SETS)), "")
    if found:
        img.set("src", found)


def into_img(el, src, alt=""):
    """Make the element an <img>. What stood in it goes."""
    space = el.tag.rpartition("}")[0].replace("{", "")
    tail = el.tail
    for child in list(el):
        el.remove(child)
    el.text, el.tail = None, tail
    el.tag = f"{{{XHTML}}}img" if space else "img"
    for name in list(el.attrib):
        if name not in ("id", "class", "style", "width", "height", "alt", "title", "align"):
            del el.attrib[name]
    el.set("src", src)
    if alt and not el.get("alt"):
        el.set("alt", alt)


def prepare(root, keep, address=lambda name: name, styles="", web=False):
    """Turn the pictures of the page root into <img>. keep(data): the name that the SVG file data gets in the book, or
    None. address(name): the full name of a file that the page names. web: the page is a web page, with its ornaments."""
    page = Page(root, styles, address)
    found = [el for el in root.iter("{*}svg", "{*}img", "{*}object", "{*}embed", "{*}video", "{*}image")]
    files = {}
    for el in found:  # all files first: a drawing may use parts of one that stands before it
        if tag(el) != "svg" or any(tag(up) == "svg" for up in el.iterancestors()):
            continue
        fb2_cancel.check()
        style = (el.get("style") or "").replace(" ", "").lower()
        kind = shows(el)
        if "display:none" in style or el.get("hidden") is not None or web and is_ornament(el):
            continue
        if kind == "drawing":
            files[el] = page.file(el)
        elif kind == "pictures" and web:
            files[el] = None
    for el in found:
        name = tag(el)
        if name == "img":
            lazy(el)
        elif el in files and files[el] is None:  # a web page's picture in a frame of SVG
            pictures = [part for part in el.iter() if tag(part) == "image"]
            href = pictures[0].get("href") or pictures[0].get("xlink:href") or pictures[0].get(f"{{{XLINK}}}href") or ""
            into_img(el, href)
        elif el in files:
            src = keep(files[el])
            if src:
                into_img(el, src, el.get("aria-label") or "")
        elif name in ("object", "embed") and el.getparent() is not None:
            src = (el.get("data") if name == "object" else el.get("src")) or ""
            kind = (el.get("type") or "").lower()
            if src and (kind.startswith("image/") or PICTURE.search(re.sub(r"[?#].*$", "", src)) and not kind.startswith("application/")):
                into_img(el, src.strip(), " ".join("".join(el.itertext()).split())[:300])
            elif name == "object" and (next(el.iter("{*}img", "{*}svg"), None) is not None if web else
                                       len(el) or (el.text or "").strip()):  # what stands in its place
                for child in list(el):
                    if tag(child) == "param":
                        child.drop_tree() if hasattr(child, "drop_tree") else el.remove(child)
                space = el.tag.rpartition("}")[0].replace("{", "")
                el.tag = f"{{{space}}}div" if space else "div"
        elif name == "video" and (el.get("poster") or "").strip():
            into_img(el, el.get("poster").strip())


def sized(el, width, height):
    """Give the <img> el a size in points, where it says none itself."""
    style = el.get("style") or ""
    has = [side for side in ("width", "height") if el.get(side) or re.search(r"(?:^|[;\s])" + side + r"\s*:", style)]
    if not has:
        el.set("style", style.rstrip("; ") + ("; " if style.strip("; ") else "") + f"width: {width:.2f}pt; height: {height:.2f}pt")
