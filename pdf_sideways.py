"""Text turned sideways in the cells of a table of a PDF file, such as the names of narrow columns or of a group of rows. The
table is found and read without it; here each such text is put into the cell in which it stands."""
from bisect import bisect_left

UP, DOWN = 270, 90  # how the text runs: from the bottom to the top of the page, or from the top to the bottom
MAX_LETTERS = 20_000  # on a page; more of them are a page printed sideways, or no text at all


class Letter:
    """A letter turned sideways. along: how far it is in the direction in which its line runs; across: the place of the line,
    counted in the direction in which the lines follow one another."""
    __slots__ = ("char", "x", "y", "far", "size", "font", "way")

    def __init__(self, char, x, y, far, size, font, way):
        self.char, self.x, self.y, self.far, self.size, self.font, self.way = char, x, y, far, size, font, way

    @property
    def along(self):
        return self.y if self.way == UP else -self.y

    @property
    def across(self):
        return self.x if self.way == UP else -self.x

    @property
    def end(self):
        return self.far if self.way == UP else -self.far


class Run:
    """A piece of a sideways line whose words follow one another."""

    def __init__(self, letters):
        first = letters[0]
        self.letters, self.way, self.size, self.across = letters, first.way, first.size, first.across
        ends = [first.y, letters[-1].far]
        self.bottom, self.top = min(ends), max(ends)
        left, right = (-0.8, 0.2) if self.way == UP else (-0.2, 0.8)
        self.x0, self.x1 = first.x + left * self.size, first.x + right * self.size
        self.middle = (self.x0 + self.x1) / 2

    def words(self, make, x, y):
        """Its words as those of an ordinary line that begins at x at the height y."""
        out, begin = [], self.letters[0].along
        text, start, last = "", None, None

        def close():
            if text:
                word = make(text, x + start.along - begin, x + last.end - begin, y, self.size, start.font.bold, start.font.italic,
                            start.font.math, bool(out))
                out.append(word)
        for letter in self.letters:
            if text and (letter.char == " " or letter.along - last.end > 0.2 * self.size):
                close()
                text = ""
            if letter.char == " ":
                continue
            if not text:
                start = letter
            text, last = text + letter.char, letter
        close()
        return out


def runs_of(letters, rules):
    """The runs that the letters make. A line of the table between two letters parts them."""
    out = []
    for way in (UP, DOWN):
        lines = []
        for letter in sorted((c for c in letters if c.way == way), key=lambda c: c.across):
            if lines and letter.across - lines[-1][-1].across < 0.3 * letter.size:
                lines[-1].append(letter)
            else:
                lines.append([letter])
        for line in lines:
            line.sort(key=lambda c: c.along)
            run = []
            for letter in line:
                if run and (letter.along - run[-1].end > 1.5 * letter.size or parted(run[-1], letter, rules)):
                    out.append(run)
                    run = []
                if run or letter.char != " ":
                    run.append(letter)
            if run:
                out.append(run)
    return [Run(run) for run in out if any(c.char.strip() for c in run)]


def parted(one, two, rules):
    low, high = sorted((one.y, two.y))
    return any(low < y < high and x0 < two.x < x1 for x0, y, x1 in rules)


class Table:
    """A table that was found, into whose cells texts are put."""

    def __init__(self, area, rules, make):
        self.area, self.make = area, make
        self.rules = [r for r in rules if area.bottom - 4 < r[1] < area.top + 4]

    def heights(self):
        """For each row the height at which its text begins."""
        return [max((w.y for cell in row.values() for w in cell[1] if w), default=None) for row in self.area.rows[1]]

    def column(self, run):
        """The column in which the run stands. The name of a group of rows, beside which the text of these rows stands,
        gets a column of its own."""
        area = self.area
        limits = area.limits
        k = min(max(bisect_left(limits, run.middle) - 1, 0), len(limits) - 2)
        words = [w for row in area.rows[1] if k in row and row[k][0] == 1 for w in row[k][1] if w]
        if not words:
            return k
        left, right = min(w.x0 for w in words), max(w.x1 for w in words)
        if left > run.x1 - 1:
            cut, new = (left + run.x1) / 2, k
        elif right < run.x0 + 1:
            cut, new = (right + run.x0) / 2, k + 1
        else:
            return k
        low, high = self.edges(run)
        if not any(low < w.y < high for w in words):
            return k  # it is the name of the column
        area.limits = limits[:k + 1] + [cut] + limits[k + 1:]
        rows = []
        for row in area.rows[1]:
            made = {}
            for at, cell in row.items():
                if at < new < at + cell[0]:
                    cell[0] += 1
                made[at + (at >= new)] = cell
            rows.append(made)
        area.rows = area.rows[0] + 1, rows
        return new

    def edges(self, run):
        """The heights of the lines under and over the run."""
        over = [y for x0, y, x1 in self.rules if x0 - 2 < run.middle < x1 + 2 and y > run.top - 0.3 * run.size]
        under = [y for x0, y, x1 in self.rules if x0 - 2 < run.middle < x1 + 2 and y < run.bottom + 0.3 * run.size]
        return max(under, default=self.area.bottom - 1), min(over, default=self.area.top + 1)

    def taken(self, n, k):
        """The cell that covers the column k in row n, or None."""
        for back in range(n, -1, -1):
            for at, cell in self.area.rows[1][back].items():
                if at <= k < at + cell[0] and (back == n or len(cell) > 2 and cell[2] > n - back):
                    return cell
        return None

    def put(self, runs, k, low, high):
        """Write the runs, which stand in one cell between the heights low and high, into the column k."""
        count, rows = self.area.rows
        heights = self.heights()
        inside = [n for n, y in enumerate(heights) if y is not None and low < y < high]
        if not inside:  # a row of sideways names only
            at = next((n for n, y in enumerate(heights) if y is not None and y < low + 1), len(rows))
            for n, row in enumerate(rows[:at]):
                for cell in row.values():
                    if len(cell) > 2 and cell[2] > at - n:
                        cell[2] += 1
            rows.insert(at, {})
            inside, y = [at], (low + high) / 2
        else:
            y = heights[inside[0]]
        words = []
        for run in sorted(runs, key=lambda r: r.across):
            words += [None] * bool(words) + run.words(self.make, self.area.limits[k] + 2, y)
        old = self.taken(inside[0], k)
        if old is not None:
            old[1] += [None] + words
            return
        size = 1
        while size < len(inside) and inside[size] == inside[0] + size and self.taken(inside[size], k) is None:
            size += 1
        rows[inside[0]][k] = [1, words] + [size] * (size > 1)


def grow(area, runs, rules, words):
    """Take in the row of sideways names at the top or the foot of the table: the reader of tables sees only an empty space
    between two lines there."""
    for up in (True, False):
        edge = area.top if up else area.bottom
        beyond = [y for x0, y, x1 in rules if abs(x0 - area.x0) < 8 and abs(x1 - area.x1) < 8 and (y > edge + 8 if up else y < edge - 8)]
        if not beyond:
            continue
        y = min(beyond) if up else max(beyond)
        low, high = sorted((edge, y))
        if any(low - 3 < r.bottom and r.top < high + 3 and area.x0 < r.middle < area.x1 for r in runs) and not any(
                low + 3 < w.y < high - 3 and w.x1 > area.x0 and w.x0 < area.x1 for w in words):
            if up:
                area.top = y
            else:
                area.bottom = y


def borders(area, down):
    """The borders of the columns of a table that was found by the marks of the file: from its upright lines, or else from the
    words of the columns. None if neither tells them."""
    count, rows = area.rows
    places = []
    for x in sorted(d[0] for d in down if area.x0 - 5 < d[0] < area.x1 + 5 and d[1] < area.top and d[3] > area.bottom):
        if not places or x - places[-1] > 5:
            places.append(x)
    if len(places) == count + 1:
        return places
    ends = []
    for k in range(count):
        words = [w for row in rows if k in row and row[k][0] == 1 for w in row[k][1] if w]
        if not words:
            return None
        ends.append((min(w.x0 for w in words), max(w.x1 for w in words)))
    if any(a[1] > b[0] for a, b in zip(ends, ends[1:])):
        return None
    return [min(area.x0, ends[0][0]) - 5] + [(a[1] + b[0]) / 2 for a, b in zip(ends, ends[1:])] + [max(area.x1, ends[-1][1]) + 5]


def place(tables, letters, rules, down, words, make):
    """Put the sideways letters of a page into the tables (Areas of the kind "table" with their rows) in which they stand.
    rules: the level lines of the page, [(x0, y, x1)]; down: the upright ones, as boxes; words: those of the page; make: the class of the words. Returns how many letters found a place."""
    if not letters or len(letters) > MAX_LETTERS:
        return 0
    found = 0
    fitting = [t for t in tables if t.kind == "table" and t.rows]
    runs = runs_of(letters, rules) if fitting else []
    for area in fitting:
        grow(area, runs, rules, words)
        own = [r for r in runs if area.x0 - 3 < r.middle < area.x1 + 3 and area.bottom - 3 < r.bottom and r.top < area.top + 3]
        if own and not area.limits:
            area.limits = borders(area, down)
        if not own or not area.limits:
            continue
        table = Table(area, rules, make)
        for run in own:
            table.column(run)
        cells = {}
        for run in own:
            low, high = table.edges(run)
            cells.setdefault((table.column(run), round(low), round(high)), []).append((run, low, high))
        for (k, *_), parts in sorted(cells.items(), key=lambda c: (-c[0][2], c[0][0])):
            table.put([run for run, _, _ in parts], k, parts[0][1], parts[0][2])
            found += sum(1 for run, _, _ in parts for c in run.letters if c.char.strip())
        gone = set(map(id, own))
        runs = [r for r in runs if id(r) not in gone]
    return found
