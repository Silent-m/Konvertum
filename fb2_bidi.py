"""Text written from right to left (Hebrew, Arabic, Persian, Urdu, Yiddish and others) for fb2_to_docx.

A book keeps such text in the order in which it is read. Word processors, browsers and e-readers put the letters in
their places themselves, but need to be told that a paragraph starts at the right; is_rtl and book_is_rtl decide that.
A PDF file holds every letter at its place on the page, so the program's own PDF writer needs more: levels says in which
direction each character runs (the bidirectional algorithm of Unicode, UAX #9, for text without control characters),
visual_order puts a line in the order of the page, and joined gives Arabic letters the forms in which they are joined.
"""
import re
import unicodedata

RTL = re.compile("[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc\U00010800-\U00010fff\U0001e800-\U0001efff]")
RTL_LETTERS = re.compile("[\u05d0-\u05f4\u0620-\u064a\u066e-\u06d3\u06d5\u06ee-\u06ef\u06fa-\u08ff\ufb1d-\ufdff"
                         "\ufe70-\ufefc\U00010800-\U00010fff\U0001e800-\U0001efff]")
LETTERS = re.compile(r"[^\W\d_]")
INVISIBLE = re.compile("[\u00ad\u061c\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]")
MIRRORED = dict(zip("()[]{}<>\u00ab\u00bb\u2039\u203a\u2264\u2265\u2329\u232a\u27e8\u27e9\u3008\u3009\u2045\u2046",
                    ")(][}{><\u00bb\u00ab\u203a\u2039\u2265\u2264\u232a\u2329\u27e9\u27e8\u3009\u3008\u2046\u2045"))
OPENING = dict(zip("([{\u2329\u27e8\u3008\u2045", ")]}\u232a\u27e9\u3009\u2046"))
CLOSING = {b: a for a, b in OPENING.items()}


# ---------- direction of a paragraph and of a book ----------
def counts(text):
    """(letters written from right to left, other letters) of text."""
    rtl = len(RTL_LETTERS.findall(text))
    return rtl, len(LETTERS.findall(text)) - len(LETTERS.findall("".join(RTL_LETTERS.findall(text)))) if rtl else \
        len(LETTERS.findall(text))


def book_is_rtl(texts):
    """True if more letters of the texts are written from right to left than from left to right."""
    texts = list(texts)
    if not any(map(RTL.search, texts)):  # nearly every book
        return False
    rtl = other = 0
    for text in texts:
        a, b = counts(text)
        rtl, other = rtl + a, other + b
    return rtl > other


def directions(root):
    """(the FB2 book root has text written from right to left, most of it is)."""
    texts = [text for body in root if isinstance(body.tag, str) and body.tag.rpartition("}")[2] == "body"
             for text in body.itertext()]
    found = any(map(RTL.search, texts))
    return found, found and book_is_rtl(texts)


def is_rtl(text, in_rtl_book=False):
    """True if a paragraph with this text starts at the right."""
    rtl, other = counts(text)
    if not in_rtl_book:
        return rtl > other
    if not rtl:
        return not other  # a number or three stars stand where the other paragraphs start
    first = LETTERS.search(text)
    return rtl * 3 > other or bool(first and RTL.match(first.group()))


# ---------- the bidirectional algorithm ----------
def resolved(text, rtl, objects=()):
    """The kinds of the characters of text: "R", "L", "EN" or "AN" (numbers), or "" for an invisible one."""
    side = "R" if rtl else "L"
    kinds = [unicodedata.bidirectional(c) or "L" for c in text]
    for place in objects:
        kinds[place] = "L"
    original = list(kinds)
    seen = [n for n, kind in enumerate(kinds) if kind not in ("BN", "LRE", "RLE", "LRO", "RLO", "PDF", "LRI", "RLI",
                                                              "FSI", "PDI")]
    weak(kinds, seen, side)
    brackets(text, kinds, seen, side, original)
    neutrals(kinds, seen, side)
    seen = set(seen)
    return [kind if n in seen else "" for n, kind in enumerate(kinds)]


def levels(text, rtl, objects=()):
    """[level] of the characters of text in a paragraph that runs from right to left (rtl) or from left to right.
    Characters with an odd level run from right to left. objects: places of characters that stand for something
    that runs from left to right as a whole, such as a formula."""
    base = int(rtl)
    original = [unicodedata.bidirectional(c) for c in text]
    kinds = resolved(text, rtl, objects)
    found = [base] * len(text)
    for n in (n for n, kind in enumerate(kinds) if kind):
        if kinds[n] == "R":
            found[n] = 1
        elif kinds[n] in ("AN", "EN"):
            found[n] = 2
        else:
            found[n] = 2 if rtl else 0
    last = base
    for n in range(len(text)):  # invisible characters go with what is before them
        if n < len(text) and original[n] in ("BN",):
            found[n] = last
        last = found[n]
    for n in range(len(text) - 1, -1, -1):  # spaces at the end belong to the paragraph
        if original[n] not in ("WS", "BN", "S", "B"):
            break
        found[n] = base
    return found


def weak(kinds, seen, side):
    """Rules W1 to W7: marks, numbers and the signs in and beside numbers."""
    before = strong = side
    for n in seen:
        kind = kinds[n]
        if kind == "NSM":
            kind = before
        if kind in ("L", "R", "AL"):
            strong = kind
        elif kind == "EN" and strong == "AL":
            kind = "AN"
        kinds[n] = before = kind
    for n in seen:
        if kinds[n] == "AL":
            kinds[n] = "R"
    for i in range(1, len(seen) - 1):
        a, kind, b = kinds[seen[i - 1]], kinds[seen[i]], kinds[seen[i + 1]]
        if a == b and (kind in ("ES", "CS") and a == "EN" or kind == "CS" and a == "AN"):
            kinds[seen[i]] = a
    i = 0
    while i < len(seen):
        end = i
        while end < len(seen) and kinds[seen[end]] == "ET":
            end += 1
        if end > i:
            if i and kinds[seen[i - 1]] == "EN" or end < len(seen) and kinds[seen[end]] == "EN":
                for n in seen[i:end]:
                    kinds[n] = "EN"
            i = end
        else:
            i += 1
    strong = side
    for n in seen:
        if kinds[n] in ("ES", "ET", "CS"):
            kinds[n] = "ON"
        elif kinds[n] in ("L", "R"):
            strong = kinds[n]
        elif kinds[n] == "EN" and strong == "L":
            kinds[n] = "L"


def direction(kind):
    return "R" if kind in ("R", "EN", "AN") else "L" if kind == "L" else ""


def brackets(text, kinds, seen, side, original):
    """Rule N0: both brackets of a pair take the direction of what they hold."""
    stack, pairs = [], []
    for i, n in enumerate(seen):
        if kinds[n] != "ON":
            continue
        if text[n] in OPENING:
            if len(stack) == 63:
                break
            stack.append((OPENING[text[n]], i))
        elif text[n] in CLOSING:
            for at in range(len(stack) - 1, -1, -1):
                if stack[at][0] == text[n]:
                    pairs.append((stack[at][1], i))
                    del stack[at:]
                    break
    for start, end in sorted(pairs):
        inside = {direction(kinds[n]) for n in seen[start + 1:end]} - {""}
        if not inside:
            continue
        new = side
        if side not in inside:
            before = next((direction(kinds[n]) for n in reversed(seen[:start]) if direction(kinds[n])), side)
            if before != side:
                new = before
        for i in (start, end):
            kinds[seen[i]] = new
            for n in seen[i + 1:]:  # marks on a bracket
                if original[n] != "NSM":
                    break
                kinds[n] = new


def neutrals(kinds, seen, side):
    """Rules N1 and N2: spaces and signs between two stretches of the same direction take it too."""
    before, waiting = side, []
    for n in seen + [None]:
        now = side if n is None else direction(kinds[n])
        if not now:
            waiting.append(n)
            continue
        for other in waiting:
            kinds[other] = now if now == before else side
        before, waiting = now, []


def visual_order(found, base):
    """The numbers of the characters of a line, with the levels found, as they stand on the page from left to right."""
    order = list(range(len(found)))
    highest = max(found, default=0)
    for level in range(highest, 0, -1):
        start = 0
        while start < len(order):
            end = start
            while end < len(order) and found[order[end]] >= level:
                end += 1
            if end > start:
                order[start:end] = order[start:end][::-1]
            start = max(end, start + 1)
    return order


# ---------- letters that change their form ----------
FORMS = {}  # an Arabic letter -> {"isolated", "final", "initial", "medial": the character of that form}
COMPOSED = {}  # (a Hebrew letter, a point) -> the character of both


def read_forms():
    for code in [*range(0xFB50, 0xFDFC), *range(0xFE80, 0xFEFD), *range(0xFB1D, 0xFB50)]:
        kind, *rest = unicodedata.decomposition(chr(code)).split() or [""]
        if not kind:
            continue
        if kind.startswith("<"):
            source = "".join(chr(int(c, 16)) for c in rest)
            if len(source) == 1 or source[0] == "\u0644" and source[1:] in tuple("\u0622\u0623\u0625\u0627"):
                FORMS.setdefault(source, {}).setdefault(kind[1:-1], chr(code))
        elif code < 0xFB50:
            COMPOSED[chr(int(kind, 16)), chr(int(rest[0], 16))] = chr(code)


def joined(text):
    """(text with its Arabic letters in the forms in which they are joined, [place in the old text of each character])."""
    if not FORMS:
        read_forms()
    shown = [n for n, c in enumerate(text) if not unicodedata.combining(c) and unicodedata.category(c) != "Mn"
             and c not in "\u00ad\u061c"]
    out = dict(enumerate(text))

    def to_next(n):
        return n is not None and (text[n] in "\u0640\u200d" or "initial" in FORMS.get(text[n], ()))

    def to_last(n):
        return n is not None and (text[n] in "\u0640\u200d" or "final" in FORMS.get(text[n], ()))
    i = 0
    while i < len(shown):
        n = shown[i]
        last = shown[i - 1] if i else None
        after = shown[i + 1] if i + 1 < len(shown) else None
        letter = text[n]
        if letter == "\u0644" and after is not None and letter + text[after] in FORMS:  # lam and alef are one sign
            pair = FORMS[letter + text[after]]
            out[n] = pair["final" if to_next(last) else "isolated"]
            out[after] = ""
            i += 2
            continue
        forms = FORMS.get(letter)
        if forms:
            left, right = to_next(last) and to_last(n), to_next(n) and to_last(after)
            kind = "medial" if left and right and "medial" in forms else "initial" if right and not left else \
                "final" if left else "isolated"
            out[n] = forms.get(kind, letter)
        i += 1
    for n in range(len(text) - 1):  # a Hebrew letter with a point inside it
        both = text[n] and COMPOSED.get((text[n], text[n + 1]))
        if both:
            out[n], out[n + 1] = both, ""
    kept = [n for n in range(len(text)) if out[n]]
    return "".join(out[n] for n in kept), kept
