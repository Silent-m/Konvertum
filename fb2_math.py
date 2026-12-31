"""Formulas of Word (Office Math) and of web pages, EPUB books and ODT files (MathML) as text that keeps their
meaning: a fraction becomes a/b, a root √(x), powers and indexes stay raised and lowered. FB2 has no formulas of
its own, so a formula is written in one line."""
import re

import book_extras
import fb2_cancel

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WORD = re.compile(r"[^\W_]+(?:[.,]\d+)?")  # a name or number, such as "x", "12" or "3.5"
LONE = re.compile(r"(?:\d+(?:[.,]\d+)?|[^\W\d_])[\u0300-\u036f\u20d0-\u20ff′]*")  # one number or one letter
OPENING, CLOSING = "([{⟨|‖⌊⌈", ")]}⟩|‖⌋⌉"
SIGNS = "∑∏∐∫∬∭∮⋃⋂⋁⋀"
ROOTS = {"3": "∛", "4": "∜"}
BUILT = {"f", "rad", "nary", "m", "eqArr", "limLow", "limUpp", "sPre", "acc", "bar", "groupChr"}


def local(el):
    tag = el.tag
    return tag.rpartition("}")[2].rpartition(":")[2] if isinstance(tag, str) else ""


def part(el, name):
    return el.find("{%s}%s" % (M, name))


def setting(el, name, default):
    """The value of a property of el, such as the sign of a sum. A property given without a value is empty."""
    props = part(el, local(el) + "Pr")
    found = part(props, name) if props is not None else None
    return default if found is None else found.get("{%s}val" % M, "")


def hidden(el, name):
    return setting(el, name, "0") in ("", "1", "on", "true")


def plain(pieces):
    return "".join(text for text, _ in pieces)


def wrapped(pieces):
    """True if one pair of brackets holds all of pieces."""
    text = plain(pieces)
    if len(text) < 2 or text[0] != "(" or text[-1] != ")":
        return False
    depth = 0
    for i, c in enumerate(text):
        depth += (c == "(") - (c == ")")
        if depth == 0:
            return i == len(text) - 1
    return False


def group(pieces, simple=WORD):
    """pieces, in brackets unless they are one simple thing (whose raised and lowered parts do not count)."""
    base = "".join(text for text, level in pieces if not level)
    if simple.fullmatch(base) or wrapped(pieces):
        return pieces
    return [("(", "")] + pieces + [(")", "")]


def shifted(pieces, level):
    """pieces raised (level "sup") or lowered ("sub"). A power inside a power is written with ^ or _."""
    result = []
    for text, inner in pieces:
        if inner and text.strip():
            text = ("^" if inner == "sup" else "_") + (text if len(text) == 1 else f"({text})")
        result.append((text, level))
    return result


def joined(rows, between):
    result = []
    for n, row in enumerate(rows):
        result += ([(between, "")] if n else []) + row
    return result


def power(base, low, high):
    """base with an index and a power; what is not one simple thing goes in brackets first."""
    if any(level for _, level in base) and not wrapped(base):
        base = [("(", "")] + base + [(")", "")]
    elif plain(base).strip() and plain(base).strip()[-1] not in CLOSING + SIGNS:
        base = group(base)
    return base + shifted(low, "sub") + shifted(high, "sup")


def ratio(over, under, line=True):
    if not line:  # one above the other without a line
        return over + [(" ¦ ", "")] + under
    return group(over) + [("/", "")] + group(under, LONE)


def accented(base, sign):
    if base and len(sign) == 1 and len(base[0][0]) == 1:  # one letter, maybe with an index
        return [(base[0][0] + sign, base[0][1])] + base[1:]
    return group(base) + [(sign, "")]


def lined(base, sign):
    """base with a line over (or under) every letter."""
    return [("".join(c + sign for c in text), level) for text, level in base]


def inside(el, name=None):
    """The pieces of the part called name of el, or of el itself."""
    if name is not None:
        el = part(el, name)
    if el is None:
        return []
    result = []
    fraction = False  # the piece before was a fraction
    for child in el:
        made = formula(child)
        if not made:
            continue
        if fraction and re.match(r"[\w√∛∜(]", made[0][0]):  # a/b followed by c would read as a/(bc)
            result[start:] = group(result[start:])
        start = len(result)
        result += made
        fraction = local(child) == "f"
    return result


def formula(el):
    """The formula el as pieces [(text, "", "sup" or "sub")]."""
    fb2_cancel.check()
    kind = local(el)
    if kind == "t":
        return [(el.text, "")] if el.text else []
    if not kind or kind.endswith("Pr") or kind in ("del", "moveFrom", "instrText", "delText"):
        return []
    if kind == "f":
        return ratio(inside(el, "num"), inside(el, "den"), setting(el, "type", "bar") != "noBar")
    if kind in ("sSup", "sSub", "sSubSup"):
        return power(inside(el, "e"), inside(el, "sub"), inside(el, "sup"))
    if kind == "sPre":
        return shifted(inside(el, "sub"), "sub") + shifted(inside(el, "sup"), "sup") + inside(el, "e")
    if kind == "rad":
        degree = [] if hidden(el, "degHide") else inside(el, "deg")
        sign = ROOTS.get(plain(degree).strip())
        before = [(sign, "")] if sign else shifted(degree, "sup") + [("√", "")]
        return before + group(inside(el, "e"), LONE)
    if kind == "nary":
        limits = [] if hidden(el, "subHide") else shifted(inside(el, "sub"), "sub")
        limits += [] if hidden(el, "supHide") else shifted(inside(el, "sup"), "sup")
        return [(setting(el, "chr", "∫"), "")] + limits + [(" ", "")] + inside(el, "e")
    if kind == "d":
        parts = [inside(e) for e in el if local(e) == "e"]
        return ([(setting(el, "begChr", "("), "")] + joined(parts, setting(el, "sepChr", "|")) +
                [(setting(el, "endChr", ")"), "")])
    if kind == "func":
        argument = inside(el, "e")
        space = [] if plain(argument)[:1] in OPENING else [(" ", "")]
        return inside(el, "fName") + space + argument
    if kind in ("limLow", "limUpp"):
        return inside(el, "e") + shifted(inside(el, "lim"), "sub" if kind == "limLow" else "sup")
    if kind in ("acc", "bar"):
        base = inside(el, "e")
        if kind == "bar":
            return lined(base, "\u0305" if setting(el, "pos", "bot") == "top" else "\u0332")
        return accented(base, setting(el, "chr", "\u0302"))
    if kind == "m":
        rows = [joined([inside(e) for e in row if local(e) == "e"], ", ") for row in el if local(row) == "mr"]
        table = joined(rows, "; ")
        above = el.getparent()
        around = above.getparent() if above is not None else None
        if around is not None and local(around) == "d" and len(inside_children(above)) == 1:
            return table  # the brackets around it are written already
        return [("[", "")] + table + [("]", "")]
    if kind == "eqArr":
        rows = [inside(e) for e in el if local(e) == "e"]
        return [(text.replace("&", ""), level) for text, level in joined(rows, "; ")]
    if kind == "oMathPara":
        return joined([formula(e) for e in el if local(e) == "oMath"], "; ")
    return inside(el)


def inside_children(el):
    return [c for c in el if local(c) and not local(c).endswith("Pr")]


def is_built(el):
    """True if the formula el has parts, such as fractions, that a line of text only describes."""
    return any(local(e) in BUILT for e in el.iter())


# ---------- MathML ----------
ACCENTS = {"^": "\u0302", "ˆ": "\u0302", "~": "\u0303", "˜": "\u0303", "→": "\u20d7", "⃗": "\u20d7", "˙": "\u0307",
           ".": "\u0307", "¨": "\u0308", "ˇ": "\u030c", "´": "\u0301", "`": "\u0300"}
LINES = {"¯", "‾", "_", "―", "─", "\u0305", "\u0332"}
MATHML_BUILT = {"mfrac", "msqrt", "mroot", "mtable", "munder", "mover", "munderover", "mmultiscripts"}
INVISIBLE = str.maketrans({"\u2061": " ", "\u2062": None, "\u2063": None, "\u2064": None, "\u200b": None})


def children(el):
    return [c for c in el if local(c)]


def row(items):
    """The pieces of MathML elements that stand one after the other."""
    result = []
    before = ""  # what the item before was: a fraction, or a name of several letters such as sin
    start = 0
    for child in items:
        made = mathml(child)
        if not made:
            continue
        text = plain(made)
        if before == "mfrac" and re.match(r"[\w√∛∜(]", text):
            result[start:] = group(result[start:])
        elif before == "name" and re.match(r"[^\W_]", text):
            result.append((" ", ""))
        start = len(result)
        result += made
        before = local(child)
        if before == "mi" and len(text) > 1 and text.isalpha():
            before = "name"
    return result


def mathml(el):
    """The MathML element el as pieces [(text, "", "sup" or "sub")]."""
    fb2_cancel.check()
    kind = local(el)
    parts = children(el)
    if kind in ("mi", "mn", "mo", "mtext", "ms"):
        text = " ".join("".join(el.itertext()).translate(INVISIBLE).split()) if kind != "mo" else \
            "".join(el.itertext()).strip().translate(INVISIBLE)
        if kind == "mtext" and text:  # "1 if x > 0"
            whole = "".join(el.itertext())
            text = " " * whole[0].isspace() + text + " " * whole[-1].isspace()
        return [(text, "")] if text else []
    if not kind or kind in ("annotation", "annotation-xml", "mphantom", "mspace", "mprescripts", "none"):
        return []
    if kind in ("semantics", "maction"):
        return mathml(parts[0]) if parts else []
    if kind == "mfrac" and len(parts) >= 2:
        return ratio(mathml(parts[0]), mathml(parts[1]), not re.match(r"0+(\.0*)?\D*$", el.get("linethickness", "")))
    if kind == "msqrt":
        return [("√", "")] + group(row(parts), LONE)
    if kind == "mroot" and len(parts) >= 2:
        degree = mathml(parts[1])
        sign = ROOTS.get(plain(degree).strip())
        return ([(sign, "")] if sign else shifted(degree, "sup") + [("√", "")]) + group(mathml(parts[0]), LONE)
    if kind in ("msub", "msup", "msubsup", "munder", "mover", "munderover") and len(parts) >= 2:
        base, first = mathml(parts[0]), mathml(parts[1])
        mark = plain(first).strip()
        if kind in ("mover", "munder") and mark in LINES:
            return lined(base, "\u0305" if kind == "mover" else "\u0332")
        if kind == "mover" and mark in ACCENTS:
            return accented(base, ACCENTS[mark])
        if kind in ("msup", "mover"):
            return power(base, [], first)
        return power(base, first, mathml(parts[2]) if len(parts) > 2 else [])
    if kind == "mmultiscripts" and parts:
        names = [local(c) for c in parts]
        cut = names.index("mprescripts") if "mprescripts" in names else len(parts)
        after, ahead = parts[1:cut], parts[cut + 1:]

        def scripts(found):
            return (shifted(row(found[0::2]), "sub") + shifted(row(found[1::2]), "sup"))
        return scripts(ahead) + mathml(parts[0]) + scripts(after)
    if kind == "mfenced":
        signs = "".join(el.get("separators", ",").split())
        made = []
        for n, child in enumerate(parts):
            if n and signs:
                made.append((signs[min(n - 1, len(signs) - 1)] + " ", ""))
            made += mathml(child)
        return [(el.get("open", "("), "")] + made + [(el.get("close", ")"), "")]
    if kind == "mtable":
        in_line = re.match("right left( right left)*$", el.get("columnalign", ""))  # equations one under the other
        rows = [joined([row(children(cell)) for cell in children(line) if local(cell) == "mtd"], "" if in_line else ", ")
                for line in parts if local(line) in ("mtr", "mlabeledtr")]
        table = joined(rows, "; ")
        if in_line:
            return table
        ahead = el.getprevious()
        if ahead is not None and local(ahead) == "mo" and "".join(ahead.itertext()).strip() in tuple(OPENING):
            return table  # the bracket is written already
        return [("[", "")] + table + [("]", "")] if len(rows) > 1 else table
    return row(parts)


FORMULA = "data-konvertum-math"  # attribute: the MathML of a formula that write_out wrote as text


def write_out(root):
    """Replace every MathML formula in a web page by its text, with <sup> and <sub>. Gives the number of formulas
    with parts, such as fractions, that a line of text only describes. If the result of the conversion can hold
    formulas, each also keeps its MathML, in an attribute, and none is counted."""
    from office_math import as_text
    built = 0
    real = book_extras.holds("math")
    for el in [e for e in root.iter() if local(e) == "math"]:
        fb2_cancel.check()
        space = root.tag[:root.tag.index("}") + 1] if root.tag.startswith("{") else ""  # the page's, not MathML's
        span = el.makeelement(space + "span")
        last = None
        for text, level in row(children(el)):
            if level and last is not None and local(last) == level and not last.tail:
                last.text += text
            elif level:
                last = el.makeelement(space + level)
                span.append(last)
                last.text = text
            elif last is None:
                span.text = (span.text or "") + text
            else:
                last.tail = (last.tail or "") + text
        source = as_text(el) if real else ""
        if source:
            span.set(FORMULA, source)
        else:
            built += any(local(e) in MATHML_BUILT for e in el.iter())
        span.tail = el.tail
        if el.getparent() is not None:
            el.getparent().replace(el, span)
    return built


def formula_note(count):
    """The message about formulas with parts that a line of text only describes, as a list."""
    if not count:
        return []
    return [f"{count} formula(s) were written in one line of text, for example a/b for a fraction. "
            f"Compare them with the original."]
