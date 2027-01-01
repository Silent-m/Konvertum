"""Tables of a PDF file that go on over several pages: their parts are put together into one table."""
import re

CONTINUED = re.compile(
    r"\b(?:continue[ds]?|cont[.’']?d?|to be continued|continued (?:on|from) .{0,30}|продолжение|окончание|"
    r"suite|fortsetzung|fortgesetzt|continuación|continuação|continua|segue|ciąg dalszy|cd)\b", re.I)
TITLE = re.compile(r"^(?:table|tab\.|таблица|табл\.|tableau|tabelle|tabella|tabela|tabla|продолжение табл|окончание табл)", re.I)
START = re.compile(r"\w")
NUMBERED = re.compile(r"^[^\W\d_]+\.?\s*(?:\d+|[IVXL]+\b)(?:\.\d+)*", re.I)  # "Table 2", "Tab. IV", "Таблица 2.1"
NUMBER = re.compile(r"[^\w]*\d")
NO_VALUE = re.compile(r"n\.?\s?/?\s?[asdr]\.?|none|nil|nan|null|нет", re.I)


def plain(text):
    return re.sub(r"\W+", "", text).lower()


def text_of(row):
    """The text of a row, cell by cell."""
    return [plain("".join(w.text for w in row[k][1] if w)) for k in sorted(row)]


def is_bold(row):
    words = [w for cell in row.values() for w in cell[1] if w and START.search(w.text)]
    return bool(words) and all(w.bold for w in words)


def starts(table):
    """Where the columns begin, counted from the left border of the table; None for an empty column."""
    if table.limits:
        return [x - table.x0 for x in table.limits[:-1]]
    first = {}
    for row in table.rows[1]:
        for k, cell in row.items():
            x = min((w.x0 for w in cell[1] if w), default=None)
            if x is not None:
                first[k] = min(x, first.get(k, x))
    return [first[k] - table.x0 if k in first else None for k in range(table.rows[0])]


def same_place(a, b):
    """True if both parts are equally wide and stand at about the same place of their pages."""
    return abs((a.x1 - a.x0) - (b.x1 - b.x0)) < 0.06 * (a.x1 - a.x0) and abs(a.x0 - b.x0) < 45


def same_columns(a, b, named):
    """True if the columns begin at the same places in both parts, wherever the parts stand on their pages. named: the
    page says that the table goes on; one part can then be narrower, without the lines that the other one has."""
    if a.rows[0] != b.rows[0] or not same_place(a, b) and not (named and abs(a.x0 - b.x0) < 20):
        return False
    return all(m is not None and n is not None and abs(m - n) < 12 for m, n in zip(starts(a)[1:], starts(b)[1:]))


def nearest_columns(a, b):
    """For every column of b the column of a at the same place; None if two would go into one."""
    ours, theirs = starts(a), starts(b)
    if None in ours or None in theirs or not same_place(a, b):
        return None
    found = [min(range(len(ours)), key=lambda k: abs(ours[k] - x)) for x in theirs]
    return found if len(set(found)) == len(found) else None


def repeated(a, b):
    """How many rows at the top of b repeat the top of a, and the column of a for every column of b (None if they are unlike)."""
    count = 0
    for m, n in zip(a.rows[1][:5], b.rows[1]):
        m, n = text_of(m), text_of(n)
        if m != n and sorted("".join(m)) != sorted("".join(n)) or not any(m):
            break  # the lines of a cell may have been shared out in another way
        count += 1
    if not count or count == len(b.rows[1]):
        return 0, None
    if a.rows[0] == b.rows[0]:
        return count, list(range(a.rows[0]))
    ours, theirs = sorted(a.rows[1][count - 1]), sorted(b.rows[1][count - 1])
    if len(ours) == len(theirs) == b.rows[0] < a.rows[0]:
        return count, ours
    columns = nearest_columns(a, b)
    return (count, columns) if columns else (0, None)


def rest_of_row(whole, part):
    """True if lines stand around all cells and the first cell of the part is empty, unlike those of the table before: its first
    row is the rest of the last one, which the end of the page has cut."""
    return bool(whole.ruled and part.ruled and len(part.rows[1][0]) and not words_in(part.rows[1][0].get(0, (1, ())))) and \
        sum(1 for row in whole.rows[1] if words_in(row.get(0, (1, ())))) > 0.8 * len(whole.rows[1])


def goes_on(row, before):
    """True if the row is the rest of the last row of the page before."""
    texts = {k: words_in(cell) for k, cell in row.items()}
    return 0 not in row and all(k in before and t[:1].islower() for k, t in texts.items())


def words_in(cell):
    return " ".join(w.text for w in cell[1] if w)


def is_name(text):
    """True for the head of a column rather than one of its values: more letters than figures."""
    return sum(c.isalpha() for c in text) > max(1, sum(c.isdigit() for c in text)) and not NO_VALUE.fullmatch(text.strip())


def numbers_under_names(table):
    """True if every column of numbers has a word in the first row: the row is a head."""
    count, rows = table.rows
    found = False
    for k in range(count):
        body = [t for t in (words_in(row[k]) for row in rows[1:] if k in row) if t]
        if len(body) > 1 and sum(1 for t in body if NUMBER.match(t)) >= 0.7 * len(body):
            top = words_in(rows[0][k]) if k in rows[0] else ""
            if not is_name(top) or any(c.isdigit() for c in top):
                return False
            found = True
    return found


def line_under(table, n, rules):
    """True if a line across the table parts row n from the next one."""
    above, below = ([w.y for cell in row.values() for w in cell[1] if w] for row in table.rows[1][n:n + 2])
    return bool(above and below) and any(
        max(below) < y < min(above) + 3 and x1 - x0 > 0.5 * (table.x1 - table.x0) for x0, y, x1, *_ in rules)


def other_title(whole, part, items):
    """True if the part begins with a numbered title, such as "Table 2", that the table before does not have.
    None if it begins with a title that says that the table goes on."""
    top = " ".join(words_in(cell) for _, cell in sorted(part.rows[1][0].items()))
    title = TITLE.match(top) and NUMBERED.match(top)
    if not title:
        return False
    if CONTINUED.search(top[title.end():]):
        return None
    name = plain(title.group())
    before = [" ".join(words_in(cell) for _, cell in sorted(row.items())) for row in whole.rows[1]] + \
        [i.text for i in items if hasattr(i, "text")]
    return not any(m and plain(m.group()) == name for m in map(NUMBERED.match, before))


def begins_anew(whole, part, rules, items):
    """True if the part has a title or a head of its own and is thus another table, though its columns fit."""
    title = other_title(whole, part, items)
    count, rows = part.rows
    if title or title is None or len(rows) < 3:
        return bool(title)
    if numbers_under_names(part):
        return True
    if len(rows[0]) == 1 < len(rows[1]) and is_bold(rows[0]) and text_of(rows[0]) not in map(text_of, whole.rows[1]) and \
            min(rows[1]) in whole.rows[1][0] and words_in(rows[1][min(rows[1])]) in [
                words_in(cell) for row in whole.rows[1][:3] if len(row) > 1 for cell in row.values()]:
        return True  # a name of its own over the same names of columns
    top = [words_in(cell) for k, cell in rows[0].items() if k]
    if len(rows[0]) < max(2, count - 1) or not top or not all(map(is_name, top)):
        return False  # the first row is not like a head
    return is_bold(rows[0]) and not is_bold(rows[1]) or \
        line_under(part, 0, rules) and not any(line_under(part, n, rules) for n in range(1, min(3, len(rows) - 1)))


def ends_early(page, part, first):
    """True if a quarter of the page or more is empty under the table, and its next row would have found room there."""
    top = max([part.top] + [i.top if hasattr(i, "top") else i.y for i in page.items])
    room = part.bottom - (page.height - top)  # the margin at the foot is taken to be like the one at the top
    heights = [max(ys) - min(ys) for ys in ([w.y for cell in row.values() for w in cell[1] if w] for row in first.rows[1][:4]) if ys]
    return room > max(0.25 * page.height, 1.5 * max(heights, default=0) + 30)


def parts_meet(page, area, after, areas):
    """The lines between a table and the end or, with after=False, the start of its page, if they do not part it from
    the next page: a word that the table is continued. None if there is anything else."""
    own = area.after if after else area.before
    if own:  # it is printed sideways, and the rest of the page does not belong to it
        return [] if CONTINUED.search(" ".join(line.text for line in own[-3:])) else None
    items = page.items
    at = next(n for n, i in enumerate(items) if i is area)
    rest = items[at + 1:] if after else items[:at]
    if len(rest) > 3 or any(isinstance(i, areas) for i in rest):
        return None
    text = " ".join(i.text for i in rest)
    if rest and (len(text) > 160 or not CONTINUED.search(text) or len(rest) > 1 and not TITLE.match(text)):
        return None
    return rest


def join_tables(pages, area_kind):
    """Put the parts of a table together. Returns {id of a part that is gone: the table that holds it now}."""
    moved = {}
    before = None  # the last table of the page before
    for number, page in enumerate(pages):
        tables = [i for i in page.items if isinstance(i, area_kind) and i.kind == "table" and i.rows]
        first = tables[0] if tables else None
        if before and first and before[1] == number - 1:
            whole, _, part, rest = before
            lines = parts_meet(page, first, False, area_kind)
            if lines is not None:
                named = bool(lines) or bool(rest) or bool(first.before)
                count, columns = repeated(part, first)
                if not named and ends_early(pages[number - 1], part, first):
                    columns = None
                elif not columns and same_columns(part, first, named) and (
                        named or rest_of_row(whole, first) or (is_bold(part.rows[1][0]) or not is_bold(first.rows[1][0]))
                        and not begins_anew(whole, first, page.rules, pages[number - 1].items)):
                    columns = list(range(first.rows[0]))
                if columns:
                    add(whole, first, count, columns)
                    moved[id(first)] = whole
                    gone = {id(first), *map(id, lines)}
                    page.items = [i for i in page.items if id(i) not in gone]
                    gone = set(map(id, rest))
                    pages[number - 1].items = [i for i in pages[number - 1].items if id(i) not in gone]
                    if len(tables) == 1 and not page.items:
                        before = whole, number, first, []
                        continue
                    if len(tables) == 1:
                        before = None
                        continue
        before = None
        if tables:
            rest = parts_meet(page, tables[-1], True, area_kind)
            if rest is not None:
                before = tables[-1], number, tables[-1], rest
    return moved


def add(whole, part, skip, columns):
    """The rows of a part go under those of the whole table, without the repeated head."""
    if part.after:
        whole.after = [line for line in whole.after if not CONTINUED.search(line.text)] + part.after
    count, rows = whole.rows
    if len(rows) > 1 and CONTINUED.fullmatch(" ".join(w.text for cell in rows[-1].values() for w in cell[1] if w).strip("() .,→")):
        rows = rows[:-1]
    new = part.rows[1][skip:]
    cut = not skip and rest_of_row(whole, part)
    if columns != list(range(count)):
        new = [{columns[k]: [1] + cell[1:] for k, cell in row.items()} for row in new]
    if new and rows and (cut or goes_on(new[0], rows[-1])):
        for k, cell in new[0].items():
            if k in rows[-1]:
                rows[-1][k][1] += [None] + cell[1]
            else:
                rows[-1][k] = cell
        new = new[1:]
    whole.rows = count, rows + new


def has_values(row):
    """True if a row holds figures beside its first column."""
    return any(k and NUMBER.match(words_in(cell)) for k, cell in row.items())


def join_columns(pages, area_kind):
    """Put together the parts of tables that a column of the page has cut: the next part follows at once and has the same columns,
    but no names over them. Returns {id of a part that is gone: the table that holds it now}."""
    moved, last, place = {}, None, None
    for number, page in enumerate(pages):
        kept = []
        for item in page.items:
            table = isinstance(item, area_kind) and item.kind == "table" and bool(item.rows) and bool(item.limits) and not item.before
            if table and last and place[0] >= number - 1 and goes_on_beside(last, place, item, number):
                shift = last.x0 - item.x0
                for row in item.rows[1]:
                    for cell in row.values():
                        for w in cell[1]:
                            if w:
                                w.x0, w.x1 = w.x0 + shift, w.x1 + shift
                last.rows = last.rows[0], last.rows[1] + item.rows[1]
                last.after = item.after
                moved[id(item)] = last
                place = number, item.x0, item.top
                continue
            kept.append(item)
            last, place = (item, (number, item.x0, item.top)) if table and not item.after else (None, None)
        page.items = kept
    return moved


def goes_on_beside(a, place, b, number):
    """True if table b, at the top of the next column or page, is the rest of table a."""
    if a.rows[0] != b.rows[0] or a.rows[0] < 2 or not a.ruled or not b.ruled or abs((a.x1 - a.x0) - (b.x1 - b.x0)) > 0.04 * (a.x1 - a.x0) or \
            any(abs(m - n) > 8 for m, n in zip(starts(a), starts(b))):
        return False
    if place[0] == number and not b.x0 > place[1] + 0.8 * (b.x1 - b.x0):
        return False
    return has_values(b.rows[1][0]) and not has_values(a.rows[1][0]) and all(
        is_name(t) for t in map(words_in, a.rows[1][0].values()) if t)
