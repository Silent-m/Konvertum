"""Real formulas from one format to another: Word's Office Math to MathML, which ODT files, EPUB books and web pages
use, and back. (For formats without formulas, fb2_math writes a formula as a line of text.)"""
import re

from lxml import etree

import fb2_cancel
from fb2_math import M, children, hidden, local, part, setting

MML = "http://www.w3.org/1998/Math/MathML"
MAX_FORMULA = 200_000  # characters of MathML in one formula
SIGNS = set("∑∏∐∫∬∭∮∯∰⋃⋂⋁⋀⨀⨁⨂⨄⨆")
OPEN, CLOSE = "([{⟨⌊⌈", ")]}⟩⌋⌉"
LINES = {"¯", "‾", "_", "―", "─", "\u0305", "\u0332"}
ACCENTS = {"^": "\u0302", "ˆ": "\u0302", "~": "\u0303", "˜": "\u0303", "→": "\u20d7", "⃗": "\u20d7", "˙": "\u0307",
           ".": "\u0307", "¨": "\u0308", "ˇ": "\u030c", "´": "\u0301", "`": "\u0300", "˘": "\u0306"}
SHOWN = {"\u0302": "^", "\u0303": "~", "\u20d7": "→", "\u0307": "˙", "\u0308": "¨", "\u030c": "ˇ", "\u0301": "´",
         "\u0300": "`", "\u0306": "˘", "\u0305": "¯", "\u0332": "_"}
BRACES = {"⏞", "⏟", "⏜", "⏝", "⎴", "⎵", "︷", "︸"}
TOKENS = re.compile(r"\d+(?:[.,]\d+)*|[^\W\d_][\u0300-\u036f\u20d0-\u20ff′]*|\s+|.", re.S)
VARIANTS = {"b": "bold", "bi": "bold-italic", "p": "normal"}
SCRIPTS = {"double-struck": "double-struck", "script": "script", "fraktur": "fraktur", "sans-serif": "sans-serif",
           "monospace": "monospace"}
# What a formula from a file may be made of. Links, scripts and content in other languages have no place in it.
ELEMENTS = {"math", "mrow", "mi", "mn", "mo", "mtext", "ms", "mspace", "mfrac", "msqrt", "mroot", "mstyle", "merror",
            "mpadded", "mphantom", "msub", "msup", "msubsup", "munder", "mover", "munderover", "mmultiscripts",
            "mprescripts", "none", "mtable", "mtr", "mlabeledtr", "mtd", "menclose"}
ATTRIBUTES = {"mathvariant", "display", "displaystyle", "scriptlevel", "stretchy", "fence", "separator", "accent",
              "accentunder", "linethickness", "columnalign", "rowalign", "columnspan", "rowspan", "largeop",
              "movablelimits", "form", "lspace", "rspace", "width", "notation", "symmetric", "minsize", "maxsize"}
VALUE = re.compile(r"^[\w .+%-]{1,60}$")


def m(name, *inside, text=None, **attributes):
    el = etree.Element("{%s}%s" % (MML, name), attributes, nsmap={None: MML})
    el.text = text
    el.extend(inside)
    return el


def row(items):
    """items as one element."""
    return items[0] if len(items) == 1 else m("mrow", *items)


def safe(el, depth=0):
    """A copy of the MathML element el made only of the parts above, as a list of elements."""
    fb2_cancel.check()
    name = local(el)
    parts = children(el)
    if depth > 100:
        return [m("mtext", text=" ".join("".join(el.itertext()).split()))]
    if name in ("semantics", "maction"):
        return safe(parts[0], depth + 1) if parts else []
    if name == "mfenced":  # an old short form that browsers no longer know
        signs = "".join(el.get("separators", ",").split())
        inner = [m("mo", text=el.get("open", "(")[:5], fence="true")] if el.get("open", "(").strip() else []
        for n, child in enumerate(parts):
            if n and signs:
                inner.append(m("mo", text=signs[min(n - 1, len(signs) - 1)], separator="true"))
            inner += safe(child, depth + 1)
        if el.get("close", ")").strip():
            inner.append(m("mo", text=el.get("close", ")")[:5], fence="true"))
        return [m("mrow", *inner)]
    if name in ("annotation", "annotation-xml", "script", "style") or not name:
        return []
    if name not in ELEMENTS:
        return [new for child in parts for new in safe(child, depth + 1)] or (
            [m("mtext", text=" ".join("".join(el.itertext()).split()))] if "".join(el.itertext()).strip() else [])
    new = m(name)
    for key, value in el.attrib.items():
        if key in ATTRIBUTES and VALUE.match(value):
            new.set(key, value)
    if name in ("mi", "mn", "mo", "mtext", "ms"):
        new.text = "".join(el.itertext())
        return [new]
    for child in parts:
        made = safe(child, depth + 1)
        # A part that must be there (such as what is under a line) stays there, though empty.
        new.extend(made if len(made) == 1 or name in ("math", "mrow", "mtd", "mstyle", "msqrt", "mphantom")
                   else [m("mrow", *made)])
    needed = {"mfrac": 2, "mroot": 2, "msub": 2, "msup": 2, "munder": 2, "mover": 2, "msubsup": 3, "munderover": 3}
    while len(new) < needed.get(name, 0):
        new.append(m("mrow"))
    return [new]


def as_text(el):
    """The MathML formula el as text for the book, or "" if it is too large."""
    made = safe(el)
    if len(made) != 1 or local(made[0]) != "math":
        made = [m("math", *made)]
    if el.get("display") == "block" or el.get("mode") == "display":
        made[0].set("display", "block")
    text = etree.tostring(made[0], encoding="unicode", with_tail=False)
    return text if len(text) <= MAX_FORMULA else ""


def from_text(text):
    """The MathML formula in a book, or None if it is damaged. What it is made of is checked again, because a
    formula can come from a file that only looks like one this program wrote."""
    if not text or len(text) > MAX_FORMULA or "<!" in text:
        return None
    try:
        el = etree.fromstring(text, etree.XMLParser(resolve_entities=False, no_network=True))
    except (etree.XMLSyntaxError, ValueError):
        return None
    made = safe(el)
    return made[0] if len(made) == 1 and local(made[0]) == "math" and len(made[0]) else None


# ---------- Word to MathML ----------
def word_to_mathml(el):
    """The MathML text of the Word formula el (oMath or oMathPara)."""
    if local(el) == "oMathPara":
        lines = [word_parts(e) for e in el if local(e) == "oMath"]
        inner = lines[0] if len(lines) == 1 else [m("mtable", *(m("mtr", m("mtd", *line)) for line in lines))]
        made = m("math", *inner, display="block")
    else:
        made = m("math", *word_parts(el))
    text = etree.tostring(made, encoding="unicode")
    return text if len(text) <= MAX_FORMULA else ""


def in_one_row(source):
    """The MathML text source with everything in it inside one <mrow>."""
    math = etree.fromstring(source)
    if len(math) > 1:
        held = row(list(math))
        math[:] = [held]
    return etree.tostring(math, encoding="unicode")


def word_parts(el):
    return [new for child in (el if el is not None else ()) for new in word_part(child)]


def run_parts(el):
    """The letters, numbers and signs of a run of a Word formula."""
    text = "".join(t.text or "" for t in el if local(t) == "t")
    props = part(el, "rPr")

    def value(name):
        found = part(props, name) if props is not None else None
        return found.get("{%s}val" % M, "") if found is not None else None
    if value("nor") in ("", "1", "on", "true"):
        return [m("mtext", text=text)] if text else []
    style, script = value("sty"), SCRIPTS.get(value("scr"))
    variant = script or VARIANTS.get(style)
    if style == "p" and re.fullmatch(r"[^\W\d_]{2,}", text.strip()):
        return [m("mi", text=text.strip())]
    made = []
    for piece in TOKENS.findall(text):
        if piece.isspace():
            continue
        kind = "mn" if piece[0].isdigit() else "mi" if piece[0].isalpha() or piece in "∞∅" else "mo"
        new = m(kind, text=piece)
        if variant and kind == "mi" or variant in ("bold", "bold-italic") and kind == "mn":
            new.set("mathvariant", "bold" if kind == "mn" else variant)
        made.append(new)
    return made


def word_part(el):
    """The Word formula element el as a list of MathML elements."""
    fb2_cancel.check()
    kind = local(el)
    if not kind or kind.endswith("Pr") or kind in ("del", "moveFrom"):
        return []

    def sub(name):
        return row(word_parts(part(el, name)))
    if kind == "r":
        return run_parts(el)
    if kind == "f":
        flat = setting(el, "type", "bar")
        if flat == "lin":
            return [sub("num"), m("mo", text="/"), sub("den")]
        new = m("mfrac", sub("num"), sub("den"))
        if flat == "noBar":
            new.set("linethickness", "0")
        return [new]
    if kind == "sSup":
        return [m("msup", sub("e"), sub("sup"))]
    if kind == "sSub":
        return [m("msub", sub("e"), sub("sub"))]
    if kind == "sSubSup":
        return [m("msubsup", sub("e"), sub("sub"), sub("sup"))]
    if kind == "sPre":
        return [m("mmultiscripts", sub("e"), m("mprescripts"), sub("sub"), sub("sup"))]
    if kind == "rad":
        degree = [] if hidden(el, "degHide") else word_parts(part(el, "deg"))
        return [m("mroot", sub("e"), row(degree)) if degree else m("msqrt", *word_parts(part(el, "e")))]
    if kind == "nary":
        sign = setting(el, "chr", "∫")
        over = setting(el, "limLoc", "subSup" if sign in "∫∬∭∮" else "undOvr") == "undOvr"
        low = None if hidden(el, "subHide") else sub("sub")
        high = None if hidden(el, "supHide") else sub("sup")
        big = m("mo", text=sign, largeop="true")
        if over:
            big.set("movablelimits", "false")
        if low is not None and high is not None:
            big = m("munderover" if over else "msubsup", big, low, high)
        elif low is not None or high is not None:
            name = {(True, True): "munder", (True, False): "mover", (False, True): "msub", (False, False): "msup"}
            big = m(name[over, low is not None], big, low if low is not None else high)
        return [m("mrow", big, m("mrow", *word_parts(part(el, "e"))))]
    if kind == "d":
        inner = []
        for n, e in enumerate(e for e in el if local(e) == "e"):
            if n and setting(el, "sepChr", "|"):
                inner.append(m("mo", text=setting(el, "sepChr", "|"), separator="true"))
            inner += word_parts(e)
        first, last = setting(el, "begChr", "("), setting(el, "endChr", ")")
        return [m("mrow", *([m("mo", text=first, fence="true", form="prefix")] if first else []), *inner,
                  *([m("mo", text=last, fence="true", form="postfix")] if last else []))]
    if kind == "func":
        return [m("mrow", sub("fName"), m("mo", text="\u2061"), sub("e"))]
    if kind in ("limLow", "limUpp"):
        return [m("munder" if kind == "limLow" else "mover", sub("e"), sub("lim"))]
    if kind == "bar":
        top = setting(el, "pos", "bot") == "top"
        return [m("mover" if top else "munder", sub("e"), m("mo", text="¯" if top else "_", stretchy="true"))]
    if kind == "acc":
        sign = setting(el, "chr", "\u0302") or "\u0302"
        return [m("mover", sub("e"), m("mo", text=SHOWN.get(sign, sign), stretchy="false"), accent="true")]
    if kind == "groupChr":
        top = setting(el, "pos", "bot") == "top"
        return [m("mover" if top else "munder", sub("e"), m("mo", text=setting(el, "chr", "⏟"), stretchy="true"))]
    if kind == "m":
        return [m("mtable", *(m("mtr", *(m("mtd", *word_parts(e)) for e in line if local(e) == "e"))
                              for line in el if local(line) == "mr"))]
    if kind == "eqArr":
        lines = [word_parts(e) for e in el if local(e) == "e"]
        cells = [split_at(line) for line in lines]
        table = m("mtable", *(m("mtr", *(m("mtd", *cell) for cell in line)) for line in cells))
        table.set("columnalign", "right left" if any(len(line) > 1 for line in cells) else "left")
        return [table]
    if kind == "oMathPara":
        return [row(word_parts(e)) for e in el if local(e) == "oMath"]
    return word_parts(el)


def split_at(line):
    """A line of equations one under the other, cut where its marks "&" ask for them to stand in line."""
    cells = [[]]
    for el in line:
        if local(el) == "mo" and el.text == "&":
            cells.append([])
        else:
            cells[-1].append(el)
    return cells


# ---------- MathML to Word ----------
def o(name, *inside, **values):
    """A Word formula element; values are its settings, put into its <...Pr> part."""
    el = etree.Element("{%s}%s" % (M, name), nsmap={"m": M})
    if values:
        props = etree.SubElement(el, "{%s}%sPr" % (M, name))
        for key, value in values.items():
            etree.SubElement(props, "{%s}%s" % (M, key)).set("{%s}val" % M, value)
    el.extend(inside)
    return el


def run(text, style=None, plain=False, script=None):
    if not text:
        return []
    el = o("r")
    if style or plain or script:
        props = etree.SubElement(el, "{%s}rPr" % M)
        if plain:
            etree.SubElement(props, "{%s}nor" % M)
        if script:
            etree.SubElement(props, "{%s}scr" % M).set("{%s}val" % M, script)
        if style:
            etree.SubElement(props, "{%s}sty" % M).set("{%s}val" % M, style)
    t = etree.SubElement(el, "{%s}t" % M)
    t.text = text
    if text != text.strip():
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return [el]


def mathml_to_word(math):
    """The Word formula (oMath) for the MathML element math."""
    return o("oMath", *many(children(math)))


def text_of(el):
    return "".join(el.itertext()).strip() if el is not None else ""


def sign_of(el):
    """The big sign that el is, with or without limits: (sign, below, above, limits over and under it), or None."""
    name = local(el)
    parts = children(el)
    while name in ("mrow", "mstyle") and len(parts) == 1:
        el, name, parts = parts[0], local(parts[0]), children(parts[0])
    if name == "mo" and text_of(el) in SIGNS:
        return text_of(el), None, None, False
    if name not in ("msub", "msup", "msubsup", "munder", "mover", "munderover") or not parts or \
            local(parts[0]) != "mo" or text_of(parts[0]) not in SIGNS:
        return None
    low = parts[1] if name in ("msub", "msubsup", "munder", "munderover") else None
    high = parts[-1] if name in ("msup", "msubsup", "mover", "munderover") else None
    return text_of(parts[0]), low, high, name.startswith("mu") or name == "mover"


def tall(items):
    return any(local(e) in ("mfrac", "mtable", "munder", "mover", "munderover", "msub", "msup", "msubsup", "mroot", "msqrt")
               for item in items for e in item.iter())


def many(items):
    """The Word formula parts for MathML elements that stand one after the other."""
    items = [e for e in items if local(e) not in ("mprescripts", "none")]
    out, i = [], 0
    while i < len(items):
        el = items[i]
        big = sign_of(el)
        if big:
            sign, low, high, over = big
            rest = items[i + 1:]
            end = 1 if rest and local(rest[0]) == "mrow" else next(
                (n for n, e in enumerate(rest) if n and local(e) == "mo" and text_of(e) in "=<>≤≥≈≠+−-,;"), len(rest))
            settings = {"chr": sign, "limLoc": "undOvr" if over else "subSup"}
            if low is None:
                settings["subHide"] = "1"
            if high is None:
                settings["supHide"] = "1"
            out.append(o("nary", o("sub", *arg(low)), o("sup", *arg(high)), o("e", *many(rest[:end])), **settings))
            i += 1 + end
            continue
        after = items[i + 1] if i + 1 < len(items) else None
        if after is not None and local(after) == "mo" and text_of(after) == "\u2061" and i + 2 < len(items):
            out.append(o("func", o("fName", *one(el)), o("e", *one(items[i + 2]))))
            i += 3
            continue
        if local(el) == "mo" and text_of(el) in tuple(OPEN) + ("|", "‖"):
            end = closing(items, i)
            if end is not None and tall(items[i + 1:end]):
                out.append(bracket(text_of(el), items[i + 1:end], text_of(items[end])))
                i = end + 1
                continue
            if end is None and i + 2 == len(items) and local(after) == "mtable":  # one brace before several lines
                out.append(bracket(text_of(el), [after], ""))
                i += 2
                continue
        out += one(el)
        i += 1
    return out


def closing(items, start):
    """The place of the bracket that closes the one at start, or None."""
    sign = text_of(items[start])
    pairs = dict(zip(OPEN, CLOSE))
    depth = 0
    for n in range(start + 1, len(items)):
        text = text_of(items[n]) if local(items[n]) == "mo" else ""
        if sign in "|‖":
            if text == sign:
                return n
        elif text == sign:
            depth += 1
        elif text and text in CLOSE:
            if depth == 0:
                return n if text == pairs[sign] or sign in "([" and text in ")]" else None
            depth -= 1
    return None


def bracket(first, items, last):
    return o("d", o("e", *many(items)), begChr=first, endChr=last)


def arg(el):
    """The parts of the MathML element el, without a group that only holds them."""
    if el is None:
        return []
    return many(children(el)) if local(el) in ("mrow", "mstyle", "mpadded", "math") else one(el)


def one(el):
    """The Word formula parts for the MathML element el."""
    fb2_cancel.check()
    name = local(el)
    parts = children(el)
    if name in ("mi", "mn", "mo", "mtext", "ms"):
        text = "".join(el.itertext())
        if name in ("mtext", "ms"):
            return run(text.replace("\n", " "), plain=True)
        text = text.strip().translate({0x2061: None, 0x2062: None, 0x2063: None, 0x2064: None})
        variant = el.get("mathvariant")
        script = variant if variant in SCRIPTS else None
        style = {"normal": "p", "bold": "b", "bold-italic": "bi"}.get(variant)
        if name == "mo" and style is None and re.fullmatch(r"[^\W\d_]{2,}", text):  # lim, max
            style = "p"
        if name == "mi" and style is None and script is None and len(re.sub("[\u0300-\u036f\u20d0-\u20ff′]", "", text)) > 1:
            style = "p"
        return run(text, style, script=script)
    if name in ("mspace", "mphantom", "mprescripts", "none"):
        return []
    if name == "mfrac":
        over, under = o("num", *arg(parts[0])), o("den", *arg(parts[1]))
        if re.match(r"0+(\.0*)?\D*$", el.get("linethickness", "")):
            return [o("f", over, under, type="noBar")]
        return [o("f", over, under)]
    if name == "msqrt":
        return [o("rad", o("deg"), o("e", *many(parts)), degHide="1")]
    if name == "mroot":
        return [o("rad", o("deg", *arg(parts[1])), o("e", *arg(parts[0])))]
    if name in ("msub", "msup", "msubsup", "munder", "mover", "munderover"):
        if sign_of(el):
            return many([el])
        base = arg(parts[0])
        mark = text_of(parts[1]) if local(parts[1]) in ("mo", "mi", "mtext") else ""
        if name == "msub":
            return [o("sSub", o("e", *base), o("sub", *arg(parts[1])))]
        if name == "msup":
            return [o("sSup", o("e", *base), o("sup", *arg(parts[1])))]
        if name == "msubsup":
            return [o("sSubSup", o("e", *base), o("sub", *arg(parts[1])), o("sup", *arg(parts[2])))]
        if name in ("munder", "mover") and mark in LINES:
            return [o("bar", o("e", *base), pos="top" if name == "mover" else "bot")]
        if name == "mover" and (mark in ACCENTS or len(mark) == 1 and "\u0300" <= mark <= "\u036f"):
            return [o("acc", o("e", *base), chr=ACCENTS.get(mark, mark))]
        if name in ("munder", "mover") and mark in BRACES:
            side = "top" if name == "mover" else "bot"
            return [o("groupChr", o("e", *base), chr=mark, pos=side, vertJc="bot" if side == "top" else "top")]
        if name == "mover":
            return [o("limUpp", o("e", *base), o("lim", *arg(parts[1])))]
        low = o("limLow", o("e", *base), o("lim", *arg(parts[1])))
        return [low] if name == "munder" else [o("limUpp", o("e", low), o("lim", *arg(parts[2])))]
    if name == "mmultiscripts":
        names = [local(c) for c in parts]
        cut = names.index("mprescripts") if "mprescripts" in names else len(parts)
        after, before = parts[1:cut], parts[cut + 1:]
        base = arg(parts[0]) if parts else []
        if any(children(e) or text_of(e) for e in after):
            base = [o("sSubSup", o("e", *base), o("sub", *joined(after[0::2])), o("sup", *joined(after[1::2])))]
        if before:
            base = [o("sPre", o("sub", *joined(before[0::2])), o("sup", *joined(before[1::2])), o("e", *base))]
        return base
    if name == "mtable":
        rows = [[many(children(cell)) for cell in children(line) if local(cell) == "mtd"]
                for line in parts if local(line) in ("mtr", "mlabeledtr")]
        width = max((len(line) for line in rows), default=0)
        if not width:
            return []
        sides = el.get("columnalign", "center").split() or ["center"]
        table = o("m")
        props = etree.SubElement(table, "{%s}mPr" % M)
        columns = etree.SubElement(props, "{%s}mcs" % M)
        for n in range(width):
            side = sides[min(n, len(sides) - 1)]
            column = etree.SubElement(etree.SubElement(columns, "{%s}mc" % M), "{%s}mcPr" % M)
            etree.SubElement(column, "{%s}count" % M).set("{%s}val" % M, "1")
            etree.SubElement(column, "{%s}mcJc" % M).set("{%s}val" % M, side if side in ("left", "right") else "center")
        table.extend(o("mr", *(o("e", *cell) for cell in line + [[]] * (width - len(line)))) for line in rows)
        return [table]
    if name == "mrow" and len(parts) >= 2 and local(parts[0]) == "mo" and local(parts[-1]) == "mo" and \
            text_of(parts[0]) in tuple(OPEN + "|‖") and text_of(parts[-1]) in tuple(CLOSE + "|‖") and \
            closing(parts, 0) == len(parts) - 1:
        return [bracket(text_of(parts[0]), parts[1:-1], text_of(parts[-1]))]
    return many(parts)


def joined(items):
    return [new for item in items if local(item) != "none" for new in arg(item)]
