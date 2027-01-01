"""The headers, footers and page numbers of a PDF file, for results that have such things themselves.

A PDF file only has the same words again on each page. PdfReader.drop_headers() finds these lines; here they become the parts of
the document, each with its own headers and footers, as a word processor has them: on left and right pages, on the first page of
a chapter, and with a real page number.
"""
import re
from collections import Counter

import book_extras as extras

MOST_PARTS = 900
OF = r"\s*(?:of|из|/|sur|von|de)\s*"  # 3 of 12
ROMANS = 10000  # pdf_to_fb2.page_numbers() gives Roman numbers with this added


def parts_of(reader, flow):
    """[{"at": page, "new_page": bool, "form", "start": how its pages are numbered, "heads": [(kind, page, lines)]}] of the
    document, and the first of them begins with it; [] if it has no headers. flow: as PdfReader.flow() gives it."""
    if not reader.running or reader.sheets is not None:
        return []
    reader.large_romans = set()  # pages whose number is printed like XII
    counted = Counter()  # (12, 3 minus the place of the page) -> how many pages say something like 3 of 12
    for number, ends in reader.running.items():
        counted.update({(said[1], said[0] - reader.place(number)) for lines in ends for line in lines for said in [of_all(line)] if said})
    found = found_numbers = {number: page_number(reader, number, counted) for number in reader.running}
    numbers = {number: value for number, (value, _) in found.items()}
    signs = {number: tuple(tuple(head_line(reader, number, line, numbers[number] if line is found[number][1] else None) for line in lines) for lines in ends)
             for number, ends in reader.running.items()}
    starts = page_starts(reader, flow)
    found = divide(reader, signs, numbers, starts)
    if len(found) > max(20, 0.34 * len(reader.pages)) or len(found) > MOST_PARTS:
        # nearly each page has words of its own there, as in a dictionary, or the name of its section
        short = one_side(reader, signs, {n: line for n, (_, line) in found_numbers.items()})
        if short and reader.look and len(found) < min(0.8 * len(reader.pages), MOST_PARTS):
            dress(reader, signs, found)
            return found
        reader.heads_lost = True
        found = divide(reader, short, numbers, starts) if short else found
        if short and len(found) <= max(20, 0.34 * len(reader.pages)):
            if reader.look:
                dress(reader, short, found)
            return found
        often = Counter(line for ends in signs.values() for end in ends for line in end)
        signs = {number: tuple(tuple(line for line in end if often[line] > 0.25 * len(reader.pages)) for end in ends)
                 for number, ends in signs.items()}
        found = divide(reader, signs, numbers, starts)
        if len(found) > max(20, 0.34 * len(reader.pages)) or len(found) > MOST_PARTS:
            return []
    if reader.look:
        dress(reader, signs, found)
    return found if any(part["heads"] for part in found) else []


def dress(reader, signs, parts):
    """Give the lines of the headers and footers their frames, colours and heights, as the first page that shows them has them."""
    looks = {}
    for number, ends in sorted(signs.items()):
        for end, kind in enumerate(("header", "footer")):
            lines = reader.running[number][end]
            if (kind, ends[end]) not in looks and number in reader.look.frames and len(ends[end]) == len(lines):
                looks[kind, ends[end]] = reader.look.head_lines(number, lines)
    for part in parts:
        part["heads"] = [(kind, page, [(align, (*look, *pieces)) for look, (align, pieces) in zip(looks[kind, lines], lines)]
                          if looks.get((kind, lines)) else lines) for kind, page, lines in part["heads"]]


def of_all(line):
    """(3, 12) if a line ends with "3 of 12", but not with 01/02/2024; else None."""
    said = re.search(rf"(?<!\d)(?<!\d[/.-])(\d{{1,4}}){OF}(\d{{1,4}})\W*$", line.text)
    return said and (int(said[1]), int(said[2]))


def page_number(reader, number, counted):
    """(the page number printed on a page, as page_numbers() gives it, the line that has it), or (None, None)."""
    from pdf_to_fb2 import page_numbers
    best, place = ((2, 0), None, None), reader.place(number)
    for end, lines in enumerate(reader.running[number]):
        for line in lines:
            said = of_all(line)
            if said and (said[1] == reader.file_pages or said[0] - place in (-1, 0, 1) or counted[said[1], said[0] - place] > 2):
                return said[0], line
            groups = [line_text(group) for group in groups_of(line)]
            if len(groups) > 1 and re.fullmatch(r"\d{1,4}", groups[0]) and groups[-1] == str(int(groups[0]) + 1):
                return int(groups[0]), line  # two pages on one sheet
            for value in page_numbers(line.text):
                alone = any(re.fullmatch(r"\W*(?:\d+|[ivxlc]+)\W*", line_text(group)) for group in groups_of(line))
                best = max(best, ((len(reader.printed[end, value - place]), alone), value, line), key=lambda b: b[0])
    return best[1:]


def groups_of(line):
    """The words of a line in groups that stand apart."""
    groups = [[line.words[0]]]
    for before, word in zip(line.words, line.words[1:]):
        if word.x0 - before.x1 > max(1.8 * line.size, 12):
            groups.append([])
        groups[-1].append(word)
    return groups


def one_side(reader, signs, numbered):
    """The same as signs, where headers that name the chapter at one side and the section at the other only name the chapter; None if
    there are no such headers. numbered: {page: the line with its number}."""
    heads = {(number, k): groups for number, (lines, _) in reader.running.items() for k, line in enumerate(lines)
             if line is not numbered[number] for groups in [groups_of(line)] if len(groups) > 1}
    if len(heads) < 0.3 * len(reader.pages):
        return None
    side = min((0, -1), key=lambda n: len({line_text(groups[n]) for groups in heads.values()}))
    out = {}
    for number, (head, foot) in signs.items():
        lines = reader.running[number][0]
        out[number] = tuple(head_line(reader, number, line, None, heads[number, k][side]) if (number, k) in heads else head[k]
                            for k, line in enumerate(lines)), foot
    return out


def line_text(words):
    from pdf_to_fb2 import clean
    from pdf_to_fb2 import line_text as text
    return clean(text(words)).replace("\ufffc", "").strip()


def head_line(reader, number, line, value, only=None):
    """(alignment, pieces) of a line of a header or footer, as Extras.head() takes it. value: the page number. only: the
    words to be kept, if not all."""
    page, count = reader.pages[number], len(reader.pages)
    places = {}  # "left", "center" or "right" -> text
    spoken = {}  # the same -> its words
    for group in [only] if only else groups_of(line):
        if all(w.raised for w in group):  # only lower or higher than a large page number beside it
            for w in group:
                w.raised = ""
        left, right = group[0].x0, page.width - max(w.x1 for w in group)
        place = "center" if abs(left - right) < 0.08 * page.width else "left" if left < right else "right"
        places[place] = (places[place] + "  " if place in places else "") + line_text(group)
        spoken.setdefault(place, []).extend(group)
    if value is not None:
        said = roman(value - ROMANS) if value > ROMANS else str(value)
        bare = {place: int(text) for place, text in places.items() if re.fullmatch(r"\d{1,4}", text)}
        for place, number_there in bare.items():  # two pages of a brochure on one sheet, each with its number
            if value in bare.values() and abs(number_there - value) == 1:
                del places[place]
        if value > ROMANS and re.search(rf"\b{said.upper()}\b", line.text):
            said = said.upper()
            reader.large_romans.add(number)
        spots = [place for place in ("right", "left", "center") if re.search(
            rf"(?:^\W*|\b){said}(?:{OF}\d+)?\W*$|^\W*{said}\b", places.get(place, ""))]
        spots.sort(key=lambda place: not re.fullmatch(rf"\W*{said}\W*", places[place]))
        for place in spots[:1]:
            text = places[place]
            last = list(re.finditer(rf"(?<!\w){said}(?!\w)", text))
            if not last:
                continue
            at = last[0] if re.match(rf"\W*{said}\b", text) or re.search(rf"\b{said}{OF}\d+\W*$", text) else last[-1]
            after = re.match(rf"({OF})(\d+)(?!\d)(.*)$", text[at.end():])
            # A cover may not be counted. If only some pages are converted, the number of all stays as it is printed.
            after = after if after and not reader.places and abs(int(after[2]) - count) < 3 else None
            places[place] = (text[:at.start()], ("page",), *((after[1], ("pages",), after[3]) if after else (text[at.end():],)))
    if reader.look:
        places = {place: with_looks(reader.look, text, spoken[place]) for place, text in places.items()}
    made = {place: tuple(piece for piece in ((text,) if isinstance(text, str) else text) if piece) for place, text in places.items()}
    if len(made) == 1:
        return next((place if place != "left" else "", pieces) for place, pieces in made.items())
    pieces = (*made.get("left", ()), "\t", *made.get("center", ()), *(("\t", *made["right"]) if "right" in made else ()))
    return "", pieces


def with_looks(look, pieces, words):
    """The pieces of a line, a text or a tuple, with the looks of its words."""
    pieces, out, marks = (pieces,) if isinstance(pieces, str) else pieces, [], [look.head_marks(w) for w in words]
    n = 0  # the next word
    for piece in pieces:
        if not isinstance(piece, str):  # the number of the page
            out.append(extras.marked(piece, marks[min(n, len(marks) - 1)]))
            continue
        at, known = 0, [None] * len(piece)
        for k in range(n, len(words)):
            text = words[k].text.strip()
            found = piece.find(text, at) if text else -1
            if found < 0:
                continue
            known[found:found + len(text)] = [marks[k]] * len(text)
            at, n = found + len(text), k + 1
        last = None
        following = [None] * len(piece)  # the marks of the next word
        for k in reversed(range(len(piece))):
            last = following[k] = known[k] if known[k] is not None else last
        before = None
        for k, letter in enumerate(piece):
            if known[k] is not None:
                before = known[k]
            here = known[k] if known[k] is not None else before if before == following[k] or not letter.isspace() and before is not None else frozenset()
            out.append(extras.marked(letter, here or frozenset()))  # no word with a look may be near
    return tuple(extras.joined_pieces(out))


def roman(value):
    out = ""
    for sign, worth in (("c", 100), ("xc", 90), ("l", 50), ("xl", 40), ("x", 10), ("ix", 9), ("v", 5), ("iv", 4), ("i", 1)):
        out += sign * (value // worth)
        value %= worth
    return out


def page_starts(reader, flow):
    """{page: (level of the heading that it begins with or 9, whether a new page begins there in the text too)}."""
    out = {}
    for part in flow:
        number = (part[-1][0] if isinstance(part[-1], list) else part[-1]).page
        if number in out:
            continue
        level = part[1] if part[0] == "head" else 9
        out[number] = level, level < 9
    return out


def divide(reader, signs, numbers, starts):
    """The parts, see parts_of(). signs: {page: (lines of its header, lines of its footer)}."""
    count = len(reader.pages)
    offsets, offset = {}, None  # printed page number minus the place of the page, also for pages that show none
    for number in range(count):
        if numbers.get(number) is not None:
            offset = numbers[number] - number
        offsets[number] = offset
    for number in reversed(range(count)):
        if offsets[number] is None:
            offsets[number] = offset
        offset = offsets[number]
    shown = sorted(signs)
    twins = sum(signs.get(n) == signs.get(n + 2) for n in shown if n + 2 in signs) / max(sum(n + 2 in signs for n in shown), 1)
    next_ones = sum(signs.get(n) == signs.get(n + 1) for n in shown if n + 1 in signs) / max(sum(n + 1 in signs for n in shown), 1)
    facing = len(shown) > 3 and twins - next_ones > 0.25  # left and right pages have different ones

    def side(number):
        return ((offsets[number] or 0) % ROMANS + number + (offsets[number] is None)) % 2 if facing else 1

    def said(sign):
        return {piece for end in sign for _, pieces in end for piece in pieces if isinstance(piece, str) and re.search(r"\w", piece)}

    parts, last = [{"at": 0, "signs": {}, "offset": None}], {}  # last: side -> the last page with the header in force
    for number in shown:
        here, part = side(number), parts[-1]
        sign = signs[number]
        usual = part["signs"].get(here)
        same_count = part["offset"] in (None, offsets[number])
        if sign == usual and same_count:
            last[here] = number
            continue
        later = next((signs[n] for n in range(number + 1, min(number + 5, count)) if n in signs and side(n) == here), None)
        opening = later is not None and later != sign and bool(said(later)) and (
            not said(sign) - said(usual or ((), ())) or said(sign) < said(later) and not part["signs"])
        # A cover has words of its own there, and the pages after it only their numbers.
        opening = opening or number == 0 and numbers.get(0) is None and later is not None and not said(later) and \
            any(numbers.get(n) is not None for n in range(1, min(5, count)))
        if opening and same_count:  # the first page of a chapter shows less than the others
            continue
        begin = (max(last.values(), default=-1) if not same_count else last.get(here, -1)) + 1
        if part["at"] >= begin and same_count and (here not in part["signs"] or opening):
            part["signs"][here] = sign
        else:
            pages = [n for n in range(max(begin, part["at"] + bool(part["signs"])), number + 1)
                     if offsets[n] == offsets[number] and (offsets[n] is None or (n + offsets[n]) % ROMANS >= 1)] or [number]
            at = min(pages, key=lambda n: (starts.get(n, (9,))[0], abs(n - number)))
            if starts.get(at, (9,))[0] == 9:
                at = number
            if at == part["at"] and not part["signs"]:
                part["signs"][here] = sign
            else:
                part = {"at": at, "signs": {**part["signs"], here: sign}, "offset": None}
                parts.append(part)
        if part["offset"] is None:
            part["offset"] = offsets[number]
        last[here] = number
    return [finish(part, parts[n - 1] if n else None, reader, signs, starts, facing) for n, part in enumerate(parts)]


def finish(part, before, reader, signs, starts, facing):
    """A part as parts_of() gives it."""
    at, offset = part["at"], part["offset"]
    form, start = "", None
    if offset is not None:
        value = at + offset
        first = next((number for number in sorted(signs) if number >= at), at)
        large = offset > ROMANS / 2
        form = "" if not large else "upperRoman" if first in reader.large_romans else "lowerRoman"
        counted = before and before["offset"]
        counted = None if counted is None else counted % ROMANS
        if (counted is None and (before or value % ROMANS != 1)) or counted is not None and counted != offset % ROMANS:
            start = max(value - ROMANS * large, 0) if value > 0 else None
    new_page = at == 0 or starts.get(at, (9, False))[1]
    usual = part["signs"].get(1) or part["signs"].get(0) or ((), ())
    shown = {"default": usual}
    if facing:
        shown["even"] = part["signs"].get(0) or usual
    first = signs.get(at, ((), ()))
    if new_page and reader.pages[at].items and part["signs"] and first not in part["signs"].values():
        shown["first"] = first
    heads = [(kind, page, lines) for page, ends in shown.items() for kind, lines in zip(("header", "footer"), ends)]
    return {"at": at, "new_page": new_page, "form": form, "start": start, "heads": heads if part["signs"] else []}
