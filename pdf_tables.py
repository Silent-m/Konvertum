"""Tables of a PDF file that go on over several pages: their parts are put together into one table."""
import re

CONTINUED = re.compile(
    r"\b(?:continue[ds]?|cont[.’']?d?|to be continued|continued (?:on|from) .{0,30}|продолжение|окончание|"
    r"suite|fortsetzung|fortgesetzt|continuación|continuação|continua|segue|ciąg dalszy|cd)\b", re.I)
TITLE = re.compile(r"^(?:table|tab\.|таблица|табл\.|tableau|tabelle|tabella|tabela|tabla|продолжение табл|окончание табл)", re.I)
START = re.compile(r"\w")


def text_of(row):
    """The text of a row, cell by cell."""
    return [re.sub(r"\W+", "", "".join(w.text for w in row[k][1] if w)).lower() for k in sorted(row)]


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


def goes_on(row, before):
    """True if the row is the rest of the last row of the page before."""
    texts = {k: " ".join(w.text for w in cell[1] if w) for k, cell in row.items()}
    return 0 not in row and all(k in before and t[:1].islower() for k, t in texts.items())


def parts_meet(page, area, after, areas):
    """The lines between a table and the end or, with after=False, the start of its page, if they do not part it from
    the next page: a word that the table is continued. None if there is anything else."""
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
                named = bool(lines) or bool(rest)
                count, columns = repeated(part, first)
                if not columns and same_columns(part, first, named) and (
                        named or is_bold(part.rows[1][0]) or not is_bold(first.rows[1][0])):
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
    count, rows = whole.rows
    if len(rows) > 1 and CONTINUED.fullmatch(" ".join(w.text for cell in rows[-1].values() for w in cell[1] if w).strip("() .,→")):
        rows = rows[:-1]
    new = part.rows[1][skip:]
    if columns != list(range(count)):
        new = [{columns[k]: [1] + cell[1:] for k, cell in row.items()} for row in new]
    if new and rows and goes_on(new[0], rows[-1]):
        for k, cell in new[0].items():
            rows[-1][k][1] += [None] + cell[1]
        new = new[1:]
    whole.rows = count, rows + new
