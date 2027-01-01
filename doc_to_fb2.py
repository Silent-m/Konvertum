"""Old Word documents (.doc, Word 97 to 2003) to FictionBook 2 (.fb2).

A .doc file is a small file system of its own (an OLE compound file) whose "WordDocument" part holds
the text and the formatting in Word's binary layout. This reader finds the text through the file's
piece table, splits it into paragraphs, and keeps what a book needs: headings (by their style or
outline level), bold, italic, underlined, struck-out, raised and lowered text, web links, tables,
lists, footnotes and endnotes, comments, headers, footers, and pictures that sit in the text (PNG and JPEG). The title, authors and
keywords come from the document's properties. A table of contents made by Word is left out,
because the converted book makes its own.

The text of text boxes, and pictures that stand beside the text, come after the paragraph that they are fastened to.

A line across the page between two paragraphs is kept in the formats that can show one; the others get an empty line.

Formulas made with the Equation Editor or MathType are kept (see old_formulas), drawings become pictures (see old_shapes).
Word 6 and Word 95 files and password-protected files cannot be read.

The page is then built as for a web page and read in the same way (see html_to_fb2).
"""
import io
import itertools
import re
import struct
import sys
import zlib
from array import array
from bisect import bisect_right
from pathlib import Path

from lxml import html as lxml_html

import book_extras as extras
import fb2_cancel
import fb2_changes
import fb2_math
import fb2_pictures
import office_math
import old_formulas
import old_shapes
import symbol_fonts
import word_fields
import word_index
from docx_to_fb2 import MACROS_MESSAGE
from drawing import DrawingError
from epub_to_fb2 import BESIDE, FIGURE, FRAME, add_rule, draw_lines, is_code, note_aside
from html_to_fb2 import MAX_PICTURE_SIZE, DocumentError, Pictures, looks_like_names, page_book, settle_code, split_names, tidy
from rtf_to_fb2 import (
    LANGUAGES, Reference, field_segments, first_letters, joined_text, paragraph_element, without_page_number)
from zip_limits import MAX_ELEMENTS, ElementBudget, TooManyElements, too_many

MAX_DOC_SIZE = 256 * 1024 * 1024
FREE, END_OF_CHAIN = 0xFFFFFFFF, 0xFFFFFFFE
MAX_RUNS = 1_000_000  # pieces of text, and stretches of one format; a long novel has some tens of thousands
MAX_NOTES = 200_000  # notes, header stories, drawings or lists; a document has a few thousand at most
PAGE_FORMATS = {1: "upperRoman", 2: "lowerRoman", 3: "upperLetter", 4: "lowerLetter", 57: "numberInDash"}
TABLE_SPRMS = {0x2416, 0x2417, 0x6649, 0x664A, 0xD606, 0xD608}  # which paragraphs are in a table: not taken from pieces
PIECE_SPRMS = {5: 0x2403, 0x55: 0x0835, 0x56: 0x0836, 0x57: 0x0837, 0x5A: 0x083A, 0x5B: 0x083B, 0x5C: 0x083C, 0x5E: 0x2A3E,
               0x68: 0x2A48}  # the properties that a piece can change with one byte
MAX_FIELDS = 100_000  # fields inside each other
MAX_INSTRUCTION = 20_000  # characters of a field's instruction (a link's address, say) that are kept
MAX_DIRECTORY = 100_000  # entries in the folder list of an OLE file; a Word document has a few dozen
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
HEADING_STYLE = re.compile(r"^(?:heading|заголовок|überschrift|titre|título|titolo|nagłówek)\s*(\d)$", re.I)
TITLE_STYLE = re.compile(r"^(?:title|название|заголовок|titel|titre|título|titolo|tytuł)$", re.I)
SUBTITLE_STYLE = re.compile(r"^(?:(?:section )?subtitle|подзаголовок|untertitel|sous-titre)$", re.I)
QUOTE_STYLE = re.compile(r"quot|epigraph|цитата|эпиграф|zitat|citation", re.I)
TOC_STYLE = re.compile(r"^(?:toc\s*\d*|toc heading|оглавление\s*\d*|заголовок оглавления|contents\s*\d*)$", re.I)


# ---------- the compound file ----------
class Compound:
    """The streams (files) inside an OLE compound file, read safely: every chain of sectors is
    checked for loops and for sectors outside the file."""

    def __init__(self, data, src):
        self.data = data
        self.src = src
        if data[:8] != OLE_SIGNATURE or len(data) < 512:
            raise DocumentError(f"{src} is not an old Word document (.doc).")
        shift, mini_shift = struct.unpack_from("<HH", data, 0x1E)
        if shift not in (9, 12) or mini_shift != 6:
            raise self.damaged()
        self.size = 1 << shift
        self.mini_size = 1 << mini_shift
        n_fat, first_dir, _, self.cutoff, first_minifat, n_minifat, first_difat, n_difat = \
            struct.unpack_from("<IIIIIIII", data, 0x2C)
        self.sectors = max(0, (len(data) - self.size) // self.size)
        # Only as much of the sector table as there are sectors in the file (the last may be cut short):
        # a damaged file could name the same table sectors over and over and fill the memory.
        per_sector = self.size // 4
        needed = -(-max(0, len(data) - self.size) // self.size)
        n_fat = min(n_fat, -(-needed // per_sector))
        difat = list(struct.unpack_from("<109I", data, 0x4C))
        sector, seen = first_difat, set()
        while sector not in (FREE, END_OF_CHAIN) and len(difat) < n_fat + 109:
            if sector in seen or sector >= self.sectors:
                raise self.damaged()
            seen.add(sector)
            per = self.size // 4 - 1
            values = struct.unpack_from(f"<{per + 1}I", data, self.offset(sector))
            difat.extend(values[:per])
            sector = values[per]
        fat = array("I")
        for sector in difat[:n_fat]:
            if sector in (FREE, END_OF_CHAIN):
                continue
            if sector >= self.sectors:
                raise self.damaged()
            fat.extend(struct.unpack_from(f"<{per_sector}I", data, self.offset(sector)))
        self.fat = fat
        directory = self.chain(first_dir)
        self.entries = []
        if len(directory) // 128 > MAX_DIRECTORY:
            raise self.damaged()
        for i in range(0, len(directory) - 127, 128):
            entry = directory[i:i + 128]
            name_len = struct.unpack_from("<H", entry, 0x40)[0]
            name = entry[:max(0, min(name_len, 64) - 2)].decode("utf-16-le", "replace")
            kind = entry[0x42]
            left, right, child = struct.unpack_from("<III", entry, 0x44)
            start, size = struct.unpack_from("<IQ", entry, 0x74)
            if self.size == 512:
                size &= 0xFFFFFFFF
            self.entries.append((name, kind, start, size, left, right, child))
        if not self.entries or self.entries[0][1] != 5:
            raise self.damaged()
        # The streams in the root folder: the tree of entries under the root, not those in sub-folders.
        self.within = {}  # number of a folder -> {name: number} of what it holds
        self.top, self.folders, todo, seen = {}, set(), [self.entries[0][6]], set()
        while todo:
            n = todo.pop()
            if n >= len(self.entries) or n in seen:
                continue
            seen.add(n)
            name, kind, start, size, left, right, _ = self.entries[n]
            if kind == 2:
                self.top.setdefault(name, (start, size))
            elif kind == 1:
                self.folders.add(name)
            todo += [left, right]
        root = self.entries[0]
        self.mini_stream = self.chain(root[2])[:root[3]] if root[3] else b""
        minifat_data = self.chain(first_minifat) if n_minifat else b""
        self.minifat = array("I", minifat_data[:len(minifat_data) // 4 * 4])
        if sys.byteorder == "big":
            self.minifat.byteswap()

    def damaged(self):
        return DocumentError(f"{self.src} is not a valid Word document: it is damaged.")

    def offset(self, sector):
        return (sector + 1) * self.size

    def chain(self, start, fat=None, size=None, read=None):
        """The bytes of the chain of sectors that starts at start."""
        fat = self.fat if fat is None else fat
        size = self.size if size is None else size
        read = read or (lambda s: self.data[self.offset(s):self.offset(s) + size])
        parts, seen, sector = [], set(), start
        while sector not in (FREE, END_OF_CHAIN):
            if sector in seen or sector >= len(fat):
                raise self.damaged()
            seen.add(sector)
            parts.append(read(sector))
            sector = fat[sector]
        return b"".join(parts)

    def stream(self, name):
        """The bytes of the stream called name in the root folder, or None."""
        if name not in self.top:
            return None
        return self.content(*self.top[name])

    def inside(self, *path):
        """The bytes of the stream at the end of path, a folder in a folder and so on; None if there is none."""
        place = 0
        for name in path:
            if place not in self.within:
                self.within[place] = found = {}
                todo, seen = [self.entries[place][6]], set()
                while todo:
                    n = todo.pop()
                    if n < len(self.entries) and n not in seen:
                        seen.add(n)
                        found.setdefault(self.entries[n][0], n)
                        todo += self.entries[n][4:6]
            place = self.within[place].get(name)
            if place is None:
                return None
        return self.content(*self.entries[place][2:4]) if self.entries[place][1] == 2 else None

    def content(self, start, size):
        """The bytes of a stream."""
        if size > MAX_DOC_SIZE:
            raise DocumentError(f"{self.src} is too large to convert")
        if size < self.cutoff:
            def read(s):
                return self.mini_stream[s * self.mini_size:(s + 1) * self.mini_size]
            return self.chain(start, self.minifat, self.mini_size, read)[:size]
        return self.chain(start)[:size]


# ---------- properties (sprms) ----------
def sprms(data):
    """(sprm, operand bytes) for each property change in data."""
    i, n = 0, len(data)
    while i + 2 <= n:
        sprm = struct.unpack_from("<H", data, i)[0]
        i += 2
        spra = sprm >> 13
        if spra in (0, 1):
            size = 1
        elif spra in (2, 4, 5):
            size = 2
        elif spra == 3:
            size = 4
        elif spra == 7:
            size = 3
        else:
            if sprm in (0xD608, 0xD606) and i + 2 <= n:  # table definitions have a two-byte size
                size = struct.unpack_from("<H", data, i)[0] - 1
                i += 2
            elif i < n:
                size = data[i]
                i += 1
            else:
                break
            if sprm == 0xC615 and size == 255:  # tab changes of 255 bytes or more: the size is not needed
                break
        yield sprm, data[i:i + size]
        i += size


ICO = ("", "#000000", "#0000ff", "#00ffff", "#00ff00", "#ff00ff", "#ff0000", "#ffff00", "#ffffff", "#000080", "#008080",
       "#008000", "#800080", "#800000", "#808000", "#808080", "#c0c0c0")  # Word's sixteen numbered colours


def color_of(raw):
    """The colour in the four bytes of a COLORREF, or "" for the automatic one."""
    return "#%02x%02x%02x" % tuple(raw[:3]) if len(raw) >= 4 and raw[3] != 0xFF else ""


# Borders of a paragraph, as Word 97 and as later versions write them.
BORDERS = {0x6424: "top", 0x6425: "left", 0x6426: "bottom", 0x6427: "right", 0x6428: "between",
           0xC64E: "top", 0xC64F: "left", 0xC650: "bottom", 0xC651: "right", 0xC652: "between"}

LINE_KINDS = {0: "none", 3: "double", 10: "double", 6: "dotted", 7: "dashed", 8: "dashed", 9: "dashed", 22: "dashed",
              24: "ridge", 25: "groove"}
UNDERLINES = {3: "double", 4: "dotted", 20: "dotted", 7: "dashed", 9: "dashed", 10: "dashed", 23: "dashed", 25: "dashed",
              26: "dashed", 39: "dashed", 55: "dashed", 11: "wavy", 27: "wavy", 43: "wavy"}


def line_of(raw):
    """The line that the four or eight bytes of a border describe, as extras.edge gives it; None if they say nothing."""
    if len(raw) == 4 and raw != b"\0\0\0\0":
        width, kind, color = raw[0], raw[1], ICO[raw[2]] if raw[2] < len(ICO) else ""
    elif len(raw) == 8:
        width, kind, color = raw[4], raw[5], color_of(raw[:4])
    else:
        return None
    return extras.NO_EDGE if kind == 0xFF else extras.edge(LINE_KINDS.get(kind, "single"), width / 8, color)


def page_border(props):
    """The extras.Border round the pages of a part with these properties, or None."""
    sides = {}
    for sprms, size, space in ((range(0x702B, 0x702F), 4, 3), (range(0xD234, 0xD238), 8, 6)):  # the later ones are more exact
        for sprm, side in zip(sprms, ("top", "left", "bottom", "right")):
            raw = props.get(sprm, b"")
            if len(raw) == size and any(raw) and raw[size - 3 if size == 4 else 5] not in (0, 0xFF):
                line = line_of(raw)
                if line:
                    sides[side] = line, raw[space] & 31
            elif len(raw) == size:
                sides.pop(side, None)
    around = int.from_bytes(props.get(0x522F, b""), "little")
    return extras.Border.of(sides, "page" if around >> 5 & 7 == 1 else "text", {1: "first", 2: "others"}.get(around & 7, "all"))


def change_tabs(op, tabs, closed):
    """tabs, {place in twips: (kind, leader)}, with the changes in the operand of sprmPChgTabs (closed) or
    sprmPChgTabsPapx."""
    tabs, count = dict(tabs), op[0]
    at = 1 + 2 * count * (1 + closed)
    if at >= len(op):
        added = 0
    else:
        added = min(op[at], (len(op) - at - 1) // 3)
    for place in struct.unpack_from(f"<{min(count, (len(op) - 1) // 2)}h", op, 1):
        tabs.pop(place, None)
    for k, place in enumerate(struct.unpack_from(f"<{added}h", op, at + 1) if added else ()):
        look = op[at + 1 + 2 * added + k]
        if look & 7 < 4:  # not a bar
            tabs[place] = "lcrd"[look & 7], ("", ".", "-", "_", "_", ".", "", "")[look >> 3 & 7]
    return tabs


CHAR_SPRMS = {0x083B: "caps", 0x083A: "small", 0x0800: "deleted", 0x0835: "b", 0x0836: "i", 0x0837: "s", 0x083C: "hidden", 0x0855: "spec", 0x2A53: "ss"}


def char_props(grpprl, base=None):
    """Character properties of a list of property changes, on top of base (a style's)."""
    props = dict(base or {})
    for sprm, op in sprms(grpprl):
        if sprm in CHAR_SPRMS and op:
            value = op[0]
            key = CHAR_SPRMS[sprm]
            if value in (0, 1):
                props[key] = bool(value)
            elif value == 0x81:  # the opposite of the style's
                props[key] = not (base or {}).get(key, False)
            elif value == 0x80:
                props[key] = (base or {}).get(key, False)
        elif sprm == 0x2A3E and op:
            props["u"], props["under"] = op[0] != 0, UNDERLINES.get(op[0], "")
        elif sprm == 0x8840 and len(op) == 2:
            props["apart"] = struct.unpack("<h", op)[0] / 20
        elif sprm == 0x2A48 and op:
            props["pos"] = {1: "sup", 2: "sub"}.get(op[0])
        elif sprm == 0x4845 and len(op) == 2:  # raised or lowered by some points, as LibreOffice writes it
            shift = struct.unpack("<h", op)[0]
            props["pos"] = "sup" if shift > 0 else "sub" if shift < 0 else None
            props["shift"] = shift / 2
        elif sprm == 0x6A03 and len(op) == 4:
            props["pic"] = struct.unpack("<I", op)[0]
        elif sprm == 0x6A09 and len(op) == 4:  # a sign put in with Insert Symbol: its font and its number there
            props["sign"] = struct.unpack("<HH", op)
        elif sprm == 0x0806 and op:
            props["data"] = bool(op[0])
        elif sprm == 0x080A and op:
            props["ole"] = bool(op[0])
        elif sprm == 0x4A30 and len(op) == 2:
            props["istd"] = struct.unpack("<H", op)[0]
        elif sprm == 0x4A4F and len(op) == 2:
            props["font"] = struct.unpack("<H", op)[0]
        elif sprm == 0x4A43 and len(op) == 2:
            props["size"] = struct.unpack("<H", op)[0] / 2
        elif sprm == 0x6870:
            props["fore"] = color_of(op)
        elif sprm in (0x2A42, 0x2A0C) and op:
            props["fore" if sprm == 0x2A42 else "marker"] = ICO[op[0]] if op[0] < len(ICO) else ""
        elif sprm == 0xCA71 and len(op) >= 8:  # the colour behind the text
            props["back"] = color_of(op[4:8])
        elif sprm in (0x486D, 0x4873) and len(op) == 2:
            props["lid"] = struct.unpack("<H", op)[0]
    return props


LENGTHS = {0xA413: "before", 0xA414: "after", 0x840E: "right", 0x845D: "right"}  # of a paragraph, in twips
LINE_COLORS = {0xD61A: "top", 0xD61B: "left", 0xD61C: "bottom", 0xD61D: "right"}


def para_props(grpprl, base=None):
    props = dict(base or {})
    for sprm, op in sprms(grpprl):
        if sprm == 0x2640 and op:
            props["outline"] = op[0]
        elif sprm in (0x2403, 0x2461) and op:
            props["align"] = {1: "center", 2: "right", 3: "justify"}.get(op[0])
        elif sprm in (0x840F, 0x845E, 0x8411, 0x8460) and len(op) == 2:  # how far the text and its first line are set in
            props["left" if sprm in (0x840F, 0x845E) else "first"] = struct.unpack("<h", op)[0]
        elif sprm in LENGTHS and len(op) == 2:
            props[LENGTHS[sprm]] = struct.unpack("<h", op)[0]
        elif sprm in (0x245B, 0x245C) and op:
            if op[0]:
                props["before" if sprm == 0x245B else "after"] = 280
        elif sprm == 0x6412 and len(op) == 4:
            props["line"] = struct.unpack("<hh", op)
        elif sprm == 0x442C and len(op) == 2:  # a large first letter: 1 in the text, 2 beside it
            props["drop"] = op[0] & 7 in (1, 2)
        elif sprm == 0x2407 and op:
            props["page"] = bool(op[0])
        elif sprm == 0x246D and op:
            props["close"] = bool(op[0])
        elif sprm == 0x2441 and op:
            props["rtl"] = bool(op[0])
        elif sprm in (0xC60D, 0xC615) and op:
            props["tabs"] = change_tabs(op, props.get("tabs", {}), sprm == 0xC615)
        elif sprm in (0x5400, 0x548A) and op:
            props["place"] = {1: "center", 2: "right"}.get(op[0])
        elif sprm == 0x3404 and op:  # a row of headings, which Word repeats on every page
            props["heads"] = bool(op[0])
        elif sprm == 0x9407 and len(op) == 2:
            props["height"] = abs(struct.unpack("<h", op)[0])
        elif sprm in (0xD605, 0xD613) and len(op) in (24, 48):  # the lines that a table gives its cells
            size = len(op) // 6
            props["lines"] = {side: line_of(op[at * size:at * size + size]) for at, side in enumerate(
                ("top", "left", "bottom", "right", "insideH", "insideV"))}
        elif sprm in (0xD620, 0xD62F) and len(op) in (7, 11):  # lines of some cells
            props["cell_lines"] = props.get("cell_lines", ()) + ((op[0], op[1], op[2], line_of(op[3:])),)
        elif sprm in LINE_COLORS:
            props["line_colors"] = {**props.get("line_colors", {}), LINE_COLORS[sprm]: [
                color_of(op[at:at + 4]) for at in range(0, len(op) - 3, 4)]}
        elif sprm == 0xD62C and len(op) == 3:
            props["valigns"] = props.get("valigns", ()) + ((op[0], op[1], op[2]),)
        elif sprm in BORDERS and len(op) in (4, 8):
            shown = op[1 if len(op) == 4 else 5] not in (0, 0xFF)
            others = {side: line for side, line in props.get("borders", {}).items() if side != BORDERS[sprm]}
            props["borders"] = {**others, BORDERS[sprm]: line_of(op)} if shown else others
        elif sprm == 0xC64D and len(op) >= 8:  # the colour behind the paragraph
            props["ground"] = color_of(op[4:8])
        elif sprm == 0xD612:  # the backgrounds of the first 22 cells of a row, ten bytes each
            props["fills"] = [color_of(op[at + 4:at + 8]) for at in range(0, len(op) - 9, 10)]
        elif sprm == 0x2416 and op:
            props["table"] = bool(op[0])
        elif sprm == 0x2417 and op:
            props["ttp"] = bool(op[0])
        elif sprm == 0x6649 and len(op) == 4:
            props["itap"] = struct.unpack("<I", op)[0]
            props["table"] = props["itap"] > 0
        elif sprm == 0x664A and len(op) == 4:  # the depth of a nested table, as a change
            props["itap"] = max(0, props.get("itap", 0) + struct.unpack("<i", op)[0])
        elif sprm == 0x244B and op:  # sprmPFInnerTableCell
            props["inner_cell"] = bool(op[0])
        elif sprm == 0x244C and op:  # sprmPFInnerTtp
            props["inner_ttp"] = bool(op[0])
        elif sprm == 0x460B and len(op) == 2:  # sprmPIlfo: which list the paragraph belongs to
            props["ilfo"] = struct.unpack("<h", op)[0]
        elif sprm == 0x260A and op:  # sprmPIlvl: its level in that list
            props["ilvl"] = min(op[0], 8)
        elif sprm == 0xD608 and op:  # sprmTDefTable: the cells of a table row
            props["cells"] = table_row(op)
        elif sprm == 0xD62B and len(op) >= 2:  # sprmTVertMerge: a cell joined to the one above, or the first
            props.setdefault("vmerge", {})[op[0]] = op[1]
    return props


def table_row(op):
    """[(left edge, right edge, joined to the left, joined to the cell above, flags, its lines)] of a row's cells, from a
    sprmTDefTable operand: the number of cells, their edges in twips, then 20 bytes of flags for each."""
    count = op[0]
    if count == 0 or len(op) < 1 + 2 * (count + 1):
        return None
    edges = struct.unpack_from(f"<{count + 1}h", op, 1)
    cells = []
    for k in range(count):
        at = 1 + 2 * (count + 1) + 20 * k
        flags = struct.unpack_from("<H", op, at)[0] if at + 2 <= len(op) else 0
        merged = bool(flags & 0x02)  # fMerged: joined to the cell on its left
        below = bool(flags & 0x20) and not flags & 0x40  # fVertMerge without fVertRestart
        cells.append((edges[k], edges[k + 1], merged, below, flags, op[at + 4:at + 20]))
    return cells


def row_cells(pp):
    """The row's cells as table_row gives them, with the joins to the cells above that Word 2000 and
    later keep apart (sprmTVertMerge: 1 joined to the cell above, 3 the first of such cells)."""
    cells = pp.get("cells")
    if not cells or not pp.get("vmerge"):
        return cells
    return [(left, right, merged, below if k not in pp["vmerge"] else pp["vmerge"][k] == 1, *more)
            for k, (left, right, merged, below, *more) in enumerate(cells)]


def cell_lines(pp, k, cell):
    """({side: line} of the cell number k of a row, where its text stands), from the properties of the row."""
    raw, sides = cell[5], {}
    for at, side in enumerate(("top", "left", "bottom", "right")):
        line = line_of(raw[at * 4:at * 4 + 4]) if len(raw) >= 16 else None
        colors = pp.get("line_colors", {}).get(side, ())
        if line and line != extras.NO_EDGE and k < len(colors) and colors[k]:
            line = line.rsplit(" ", 1)[0] + " " + colors[k]
        if line:
            sides[side] = line
    for first, last, which, line in pp.get("cell_lines", ()):
        for at, side in enumerate(("top", "left", "bottom", "right")):
            if first <= k < last and which >> at & 1 and line:
                sides[side] = line
    place = cell[4] >> 7 & 3
    for first, last, asked in pp.get("valigns", ()):
        if first <= k < last:
            place = asked
    return sides, {1: "center", 2: "bottom"}.get(place)


# ---------- the document ----------
class Style:
    def __init__(self, name="", kind=1, base=None, papx=b"", chpx=b""):
        self.name, self.kind, self.base, self.papx, self.chpx = name, kind, base, papx, chpx


class Document:
    def __init__(self, src, data):
        self.src = src
        ole = Compound(data, src)
        word = ole.stream("WordDocument")
        if word is None or len(word) < 0x22:
            raise DocumentError(f"{src} is not an old Word document (.doc).")
        ident, nfib = struct.unpack_from("<HH", word, 0)
        if ident in (0xA5DC, 0xA699, 0xA697) or ident == 0xA5EC and nfib < 0xC0:
            raise DocumentError(f"{src} was made by Word 6 or Word 95, which cannot be read. Open it in Word "
                                f"or LibreOffice and save it as .docx first.")
        if ident != 0xA5EC:
            raise DocumentError(f"{src} is not an old Word document (.doc).")
        flags = struct.unpack_from("<H", word, 0x0A)[0]
        if flags & 0x0100:
            raise DocumentError(f"{src} is protected with a password, so it cannot be read.")
        table = ole.stream("1Table" if flags & 0x0200 else "0Table")
        if table is None:
            raise ole.damaged()
        self.word, self.table, self.data_stream = word, table, ole.stream("Data") or b""
        self.ole = ole
        i = 0x20
        csw = struct.unpack_from("<H", word, i)[0]
        i += 2 + csw * 2
        cslw = struct.unpack_from("<H", word, i)[0]
        lw = struct.unpack_from(f"<{cslw}i", word, i + 2)
        i += 2 + cslw * 4
        cb = struct.unpack_from("<H", word, i)[0]
        pairs = struct.unpack_from(f"<{cb * 2}I", word, i + 2)
        self.fclcb = [(pairs[k * 2], pairs[k * 2 + 1]) for k in range(cb)]
        self.ccp = {"text": lw[3], "ftn": lw[4], "hdd": lw[5], "mcr": lw[6], "atn": lw[7], "edn": lw[8],
                    "txbx": lw[9] if cslw > 9 else 0, "head txbx": lw[10] if cslw > 10 else 0}
        self.read_pieces()
        self.read_styles()
        self.read_lists()
        self.long_changes = 0  # bytes read by whole_changes
        self.chp_runs = self.read_bte(12, chp=True)
        self.pap_runs = self.read_bte(13, chp=False)
        self.chp_starts = [r[0] for r in self.chp_runs]
        self.pap_starts = [r[0] for r in self.pap_runs]

    def part(self, index):
        """The bytes of the table stream that FibRgFcLcb entry index points to."""
        if index >= len(self.fclcb):
            return b""
        fc, lcb = self.fclcb[index]
        if not lcb or fc + lcb > len(self.table):
            return b""
        return self.table[fc:fc + lcb]

    def read_pieces(self):
        clx = self.part(33)
        i = 0
        changes = []  # property changes of whole pieces, which Word writes when it saves only what was changed
        while i < len(clx) and clx[i] == 1:
            size = struct.unpack_from("<H", clx, i + 1)[0]
            changes.append(b"".join(
                struct.pack("<H", sprm) + (bytes([len(op)]) if sprm >> 13 == 6 else b"") + op
                for sprm, op in sprms(clx[i + 3:i + 3 + size]) if sprm not in TABLE_SPRMS and len(op) < 255))
            i += 3 + size
        if i >= len(clx) or clx[i] != 2:
            raise self.ole.damaged()
        lcb = struct.unpack_from("<I", clx, i + 1)[0]
        plc = clx[i + 5:i + 5 + lcb]
        n = (len(plc) - 4) // 12
        if n > MAX_RUNS:
            raise TooManyElements(too_many(self.ole.src))
        cps = struct.unpack_from(f"<{n + 1}I", plc)
        text, fcs, total, self.changes = [], [], 0, []
        for k in range(n):
            start, end = cps[k], cps[k + 1]
            if end <= start:
                continue
            fc, change = struct.unpack_from("<IH", plc, 4 * (n + 1) + 8 * k + 2)
            if change & 1:  # the number of a list of changes
                self.changes.append(changes[change >> 1] if change >> 1 < len(changes) else b"")
            else:  # one change with a value of one byte
                sprm = PIECE_SPRMS.get(change >> 1 & 127)
                self.changes.append(struct.pack("<HB", sprm, change >> 8) if sprm else b"")
            compressed = bool(fc & 0x40000000)
            fc &= 0x3FFFFFFF
            count = end - start
            total += min(count, len(self.word))  # pieces do not share text: this many cannot be in the file
            if total > 2 * len(self.word):
                raise self.ole.damaged()
            if compressed:
                fc //= 2
                raw = self.word[fc:fc + count]
                text.append(raw.decode("cp1252", "replace"))
                fcs.append((start, fc, 1, len(raw)))
            else:
                raw = self.word[fc:fc + 2 * count]
                text.append(halves(raw[:len(raw) & ~1].decode("utf-16-le", "surrogatepass")))
                fcs.append((start, fc, 2, len(raw) // 2))
        self.text = "".join(text)
        self.pieces = fcs  # (first character, its place in the WordDocument stream, bytes per character)
        self.piece_starts = [p[0] for p in fcs]
        self.changed = any(self.changes)

    def change(self, cp):
        """The property changes of the piece with the character cp."""
        k = bisect_right(self.piece_starts, cp) - 1
        return self.changes[k] if k >= 0 else b""

    def fc(self, cp):
        k = bisect_right(self.piece_starts, cp) - 1
        if k < 0:
            return None
        start, fc, width, count = self.pieces[k]
        return fc + (cp - start) * width if cp - start < count else None

    def read_lists(self):
        """self.lists: list id -> its levels [(start number, number format, text, follower)];
        self.list_of: list override number (as paragraphs name it, from 1) -> list id."""
        self.lists, self.list_of = {}, {}
        if len(self.fclcb) <= 74:
            return
        fc, lcb = self.fclcb[73]
        table = self.table
        if lcb >= 2 and fc + lcb <= len(table):
            count = struct.unpack_from("<h", table, fc)[0]
            ids = []
            for k in range(max(0, min(count, (lcb - 2) // 28))):
                at = fc + 2 + 28 * k
                lsid = struct.unpack_from("<i", table, at)[0]
                simple = table[at + 26] & 1
                ids.append((lsid, 1 if simple else 9))
            at = fc + lcb  # the levels of every list follow
            for lsid, levels in ids:
                found = []
                for _ in range(levels):
                    if at + 28 > len(table):
                        break
                    start = struct.unpack_from("<i", table, at)[0]
                    nfc, follow = table[at + 4], table[at + 15]
                    at += 28 + table[at + 24] + table[at + 25]  # the level's own character and paragraph changes
                    if at + 2 > len(table):
                        break
                    cch = struct.unpack_from("<H", table, at)[0]
                    text = table[at + 2:at + 2 + 2 * cch].decode("utf-16-le", "replace")
                    at += 2 + 2 * cch
                    found.append((start, nfc, text, follow))
                self.lists[lsid] = found
        fc, lcb = self.fclcb[74]
        if lcb >= 4 and fc + lcb <= len(table):
            count = struct.unpack_from("<i", table, fc)[0]
            for k in range(max(0, min(count, (lcb - 4) // 16, MAX_NOTES))):
                self.list_of[k + 1] = struct.unpack_from("<i", table, fc + 4 + 16 * k)[0]

    def fonts(self):
        """The names of the document's fonts, by their numbers."""
        table = self.part(15)
        names, at = [], 4
        while at < len(table) and len(names) < 5000:
            size = table[at]
            names.append(table[at + 40:at + 1 + size].decode("utf-16-le", "replace").split("\0")[0])
            at += 1 + size
        return names

    def sections(self):
        """[(end in the text, {property: its bytes})] of the parts of the document that have a page layout of their own."""
        plcfsed = self.part(6)
        count = max(0, min((len(plcfsed) - 4) // 16, MAX_NOTES))
        found = []
        for n in range(count):
            fb2_cancel.check()
            fc = struct.unpack_from("<I", plcfsed, 4 * (count + 1) + 12 * n + 2)[0]
            props = {}
            if fc + 2 <= len(self.word):
                size = struct.unpack_from("<H", self.word, fc)[0]
                props = dict(sprms(self.word[fc + 2:fc + 2 + size]))
            found.append((struct.unpack_from("<I", plcfsed, 4 * (n + 1))[0], props))
        return found

    def head_stories(self, n):
        """{(kind, page): (first character, end)} of the headers and footers that the part n of the document has of its
        own."""
        plc = self.part(11)
        if n >= (len(plc) // 4 - 7) // 6:
            return {}
        start = self.ccp["text"] + self.ccp["ftn"]
        cps = struct.unpack_from("<7I", plc, 4 * (6 + 6 * n))
        return {key: (start + here, min(start + end, len(self.text))) for key, here, end in zip((
            ("header", "even"), ("header", "default"), ("footer", "even"), ("footer", "default"), ("header", "first"),
            ("footer", "first")), cps, cps[1:]) if end > here}

    def comments(self):
        """{place in the text: (author's initials, first character, end)} of the comments in the margin."""
        refs = self.part(4)
        n = (len(refs) - 4) // 34
        texts = self.part(5)
        if n <= 0 or len(texts) < 4 * (n + 1):
            return {}
        count = min(n, extras.MAX_COMMENTS)
        places, cps = struct.unpack_from(f"<{count}I", refs), struct.unpack_from(f"<{count + 1}I", texts)
        start = self.ccp["text"] + self.ccp["ftn"] + self.ccp["hdd"] + self.ccp["mcr"]
        owners = self.owners()
        found, total = {}, 0
        for k in range(count):
            raw = refs[4 * (n + 1) + 30 * k:4 * (n + 1) + 30 * (k + 1)]
            total += max(0, min(start + cps[k + 1], len(self.text)) - start - cps[k])
            if total > 2 * len(self.text):  # comments do not share text
                raise self.ole.damaged()
            letters = min(struct.unpack_from("<H", raw)[0], 9)
            owner = struct.unpack_from("<H", raw, 20)[0]
            name = owners[owner] if owner < len(owners) else raw[2:2 + 2 * letters].decode("utf-16-le", "replace")
            found[places[k]] = (name, start + cps[k], min(start + cps[k + 1], len(self.text)))
        return found

    def owners(self):
        """The names of those who wrote the comments."""
        table, names, at = self.part(36), [], 0
        while at + 2 <= len(table) and len(names) < 5000:
            size = struct.unpack_from("<H", table, at)[0]
            names.append(table[at + 2:at + 2 + 2 * size].decode("utf-16-le", "replace"))
            at += 2 + 2 * size
        return names

    def read_bte(self, index, chp):
        """[(first fc, end fc, grpprl, istd)] from the PlcBteChpx (12) or PlcBtePapx (13) and its pages."""
        plc = self.part(index)
        n = (len(plc) - 4) // 8
        if n <= 0:
            return []
        if n > MAX_RUNS:
            raise TooManyElements(too_many(self.ole.src))
        pages = struct.unpack_from(f"<{n}I", plc, 4 * (n + 1))
        runs = []
        for pn in dict.fromkeys(pn & 0x3FFFFF for pn in pages):  # each page once
            page = self.word[pn * 512:pn * 512 + 512]
            if len(page) < 512:
                continue
            crun = page[511]
            if not 0 < crun <= (101 if chp else 29):
                continue
            if len(runs) + crun > MAX_RUNS:
                raise TooManyElements(too_many(self.ole.src))
            fb2_cancel.check()
            rgfc = struct.unpack_from(f"<{crun + 1}I", page)
            for k in range(crun):
                if chp:
                    offset = page[4 * (crun + 1) + k] * 2
                    grpprl = page[offset + 1:offset + 1 + page[offset]] if offset else b""
                    runs.append((rgfc[k], rgfc[k + 1], grpprl, None))
                else:
                    offset = page[4 * (crun + 1) + 13 * k] * 2
                    if not offset:
                        runs.append((rgfc[k], rgfc[k + 1], b"", 0))
                        continue
                    cb = page[offset]
                    if cb:
                        body = page[offset + 1:offset + 1 + 2 * cb - 1]
                    else:
                        cb2 = page[offset + 1] if offset + 1 < 512 else 0
                        body = page[offset + 2:offset + 2 + 2 * cb2]
                    istd = struct.unpack_from("<H", body)[0] if len(body) >= 2 else 0
                    runs.append((rgfc[k], rgfc[k + 1], self.whole_changes(body[2:]), istd))
        runs.sort(key=lambda r: r[0])
        return runs

    def whole_changes(self, grpprl):
        """The property changes of a paragraph. Those too long for their place, as of a row with many cells, stand in the
        Data stream, and grpprl only says where."""
        if grpprl[:2] != b"\x46\x66" or len(grpprl) < 6:
            return grpprl
        at = struct.unpack_from("<I", grpprl, 2)[0]
        data = self.data_stream
        if at + 2 > len(data):
            return grpprl
        size = struct.unpack_from("<H", data, at)[0]
        self.long_changes += size
        if self.long_changes > max(4 * len(data), 1_000_000):  # paragraphs do not share them
            raise self.ole.damaged()
        return data[at + 2:at + 2 + size]

    def read_styles(self):
        self.styles = {}
        self.last_chars = (None,) * 5  # of chars_at: (place, style, change of the piece, properties of the style, result)
        self.style_cache = {}
        data = self.part(1)
        if len(data) < 4:
            return
        cb_stshi = struct.unpack_from("<H", data, 0)[0]
        stshi = data[2:2 + cb_stshi]
        if len(stshi) < 4:
            return
        cstd, cb_base = struct.unpack_from("<HH", stshi, 0)
        i = 2 + cb_stshi
        for istd in range(cstd):
            if i + 2 > len(data):
                break
            cb = struct.unpack_from("<H", data, i)[0]
            std = data[i + 2:i + 2 + cb]
            i += 2 + cb
            if not cb or len(std) < 10:
                continue
            sti = struct.unpack_from("<H", std, 0)[0] & 0x0FFF
            kind_base = struct.unpack_from("<H", std, 2)[0]
            kind, base = kind_base & 0x0F, kind_base >> 4
            cupx = struct.unpack_from("<H", std, 4)[0] & 0x0F
            j = cb_base
            if j + 2 > len(std):
                continue
            cch = struct.unpack_from("<H", std, j)[0]
            name = std[j + 2:j + 2 + 2 * cch].decode("utf-16-le", "replace")
            j += 2 + 2 * cch + 2
            upx = []
            for _ in range(cupx):
                if j + 2 > len(std):
                    break
                size = struct.unpack_from("<H", std, j)[0]
                upx.append(std[j + 2:j + 2 + size])
                j += 2 + size + (size & 1)
            papx = chpx = b""
            if kind == 1:  # a paragraph style: its paragraph, then its character properties
                papx = upx[0][2:] if upx else b""
                chpx = upx[1] if len(upx) > 1 else b""
            elif kind == 2:
                chpx = upx[0] if upx else b""
            if not name:
                name = {0: "Normal", 62: "Title", 74: "Subtitle"}.get(sti, f"heading {sti}" if 1 <= sti <= 9 else "")
            self.styles[istd] = Style(name, kind, base if base != 0x0FFF else None, papx, chpx)

    def style_props(self, istd):
        """(paragraph properties, character properties, names from the style itself to its base)."""
        if istd in self.style_cache:
            return self.style_cache[istd]
        chain, seen, s = [], set(), istd
        while s is not None and s in self.styles and s not in seen:
            seen.add(s)
            chain.insert(0, self.styles[s])
            s = self.styles[s].base
        pp, cp = {}, {}
        for style in chain:
            pp = para_props(style.papx, pp)
            cp = char_props(style.chpx, cp)
        result = (pp, cp, [st.name for st in reversed(chain)])
        self.style_cache[istd] = result
        return result

    def paragraph_at(self, cp):
        """(paragraph properties, style istd) of the paragraph whose mark is at cp."""
        fc = self.fc(cp)
        k = bisect_right(self.pap_starts, fc) - 1 if fc is not None else -1
        if k < 0 or fc >= self.pap_runs[k][1]:
            pp, _, _ = self.style_props(0)
            return pp, 0
        start, end, grpprl, istd = self.pap_runs[k]
        base, _, _ = self.style_props(istd)
        return para_props(grpprl + self.change(cp), base), istd

    def chars_at(self, cp, style_chars):
        fc = self.fc(cp)
        k = bisect_right(self.chp_starts, fc) - 1 if fc is not None else -1
        if k < 0 or fc >= self.chp_runs[k][1]:
            return style_chars
        change = self.change(cp) if self.changed else b""
        if self.last_chars[:3] == (k, id(style_chars), change):  # most letters look like the one before them
            return self.last_chars[4]
        grpprl = self.chp_runs[k][2] + change
        base = style_chars
        for sprm, op in sprms(grpprl):
            if sprm == 0x4A30 and len(op) == 2:  # a character style under the direct changes
                _, style_cp, _ = self.style_props(struct.unpack("<H", op)[0])
                base = dict(style_chars, **style_cp)
        found = char_props(grpprl, base)
        self.last_chars = k, id(style_chars), change, style_chars, found
        return found

    def note_ranges(self, ref_index, txt_index, first_cp):
        """[(reference cp, start cp, end cp)] of the footnotes (2, 3) or endnotes (46, 47)."""
        refs = self.part(ref_index)
        texts = self.part(txt_index)
        n = (len(refs) - 4) // 6
        m = len(texts) // 4 - 1
        if n <= 0 or m <= 0:
            return []
        count = min(n, m)
        if count > MAX_NOTES:
            raise TooManyElements(too_many(self.ole.src))
        ref_cps = struct.unpack_from(f"<{count}I", refs)
        txt_cps = struct.unpack_from(f"<{count + 1}I", texts)
        return [(ref_cps[k], first_cp + txt_cps[k], first_cp + txt_cps[k + 1]) for k in range(count)]

    def bookmarks(self):
        """{place in the text: [names]} of the places in the document that its links lead to."""
        names, places = self.part(21), self.part(22)
        count = max(0, (len(places) - 4) // 8)
        if len(names) < 6 or names[:2] != b"\xff\xff" or count > MAX_NOTES:
            return {}
        wanted = set(re.findall(r'(?i)\\l\s+"([^"]+)"', self.text))
        wanted.update(filter(None, map(extras.reference, re.findall("(?i)\x13(\\s*REF\\s[^\x13-\x15]*)", self.text))))
        wanted.update(found[0] for found in map(extras.note_reference, re.findall(
            "(?i)\x13(\\s*NOTEREF\\s[^\x13-\x15]*)", self.text)) if found)
        found, at = {}, 6
        for place in struct.unpack_from(f"<{count}I", places):
            if at + 2 > len(names):
                break
            size = 2 * struct.unpack_from("<H", names, at)[0]
            name = names[at + 2:at + 2 + size].decode("utf-16-le", "replace")
            at += 2 + size + struct.unpack_from("<H", names, 4)[0]
            if name in wanted:
                found.setdefault(place, []).append(name)
        return found

    def metadata(self):
        """Title, authors, subject, keywords and comments from the SummaryInformation stream."""
        info = {}
        data = self.ole.stream("\x05SummaryInformation")
        if not data or len(data) < 48:
            return info
        try:
            offset = struct.unpack_from("<I", data, 44)[0]
            count = struct.unpack_from("<I", data, offset + 4)[0]
            props = {}
            for k in range(min(count, 200)):
                pid, poff = struct.unpack_from("<II", data, offset + 8 + 8 * k)
                props[pid] = offset + poff
            codepage = 1252
            if 1 in props:
                codepage = struct.unpack_from("<h", data, props[1] + 4)[0] & 0xFFFF
            for pid, key in ((2, "title"), (3, "subject"), (4, "author"), (5, "keywords"), (6, "comments")):
                if pid not in props:
                    continue
                pos = props[pid]
                kind = struct.unpack_from("<I", data, pos)[0]
                size = struct.unpack_from("<I", data, pos + 4)[0]
                if kind == 0x1E:
                    raw = data[pos + 8:pos + 8 + min(size, 4096)].split(b"\0")[0]
                    encoding = "utf-8" if codepage == 65001 else "utf-16-le" if codepage == 1200 else f"cp{codepage}"
                    try:
                        info[key] = raw.decode(encoding, "replace").strip()
                    except LookupError:
                        info[key] = raw.decode("cp1252", "replace").strip()
                elif kind == 0x1F:
                    info[key] = data[pos + 8:pos + 8 + min(size, 2048) * 2].decode("utf-16-le", "replace") \
                        .split("\0")[0].strip()
        except struct.error:
            return info
        return info


# ---------- the page ----------
class Builder:
    def __init__(self, doc, pictures, budget=None):
        self.doc = doc
        self.pictures = pictures
        self.budget = budget  # an ElementBudget, charged for each paragraph as it is made
        self.blocks = []  # ("p" | "h" | "title" | "quote" | "table" | "subtitle" | "rule", element)
        self.lines = extras.LineFinder()
        self.rules = []  # the elements of the page after which a line across it stands
        self.part_marks = {}  # place in the text -> what stands for the part of the document that begins there
        self.parts = []  # [(element of the page or None, the same)]
        self.too_many_heads = False
        self.rooms = []  # [(end of a part of the document, (the width of the text on its pages, the margin at its left))]
        self.notes = []  # (number, [elements])
        self.end_notes = {}  # number of an endnote -> how it is numbered, one of extras.NUMBERS
        self.sections = None  # as the document gives them
        self.own_marks = {}  # number of a note -> the mark typed by hand that it has in the place of a number
        self.note_at = {}  # reference cp -> (start, end)
        # [kind, instruction characters, link, in a table of contents, in a list of figures, in the index], all but the first
        # two with those around it; then the word_fields.Form that comes with it and where its result begins
        self.fields = []
        self.shown_fields = word_fields.Shown()
        self.noted = {}  # name of a bookmark -> number of the note whose mark stands in it
        self.index = None  # a word_index.Index, if the document has an index
        self.index_line, self.index_lines = False, []  # True in a line of the index; [(paragraph, name of its style)]
        self.bookmarks = {}  # place in the text -> names of the places that links lead to
        self.places = set()  # all these names
        self.numbered = set()  # names of numbers of figures or tables that links lead to, such as "Table!0|sequence"
        self.counted = {}  # the name of a kind of figures or tables -> how many are numbered so far
        self.style_names = ()  # the names of the style of the paragraph being read
        self.figure_line = False  # True once the paragraph being read is a line of a list of figures
        self.other_pictures = 0
        self.floating = 0
        self.drawings = {}  # place of a drawing -> its shapes (see drawings)
        self.waiting_pictures = []  # pictures beside the text met since the last paragraph
        self.store = None  # the pictures that drawings show (see picture_store)
        self.stored = {}  # number of a picture there, what is done to it -> its name in the book, its size if it is turned
        self.turned = {}  # place of a picture in the line that is turned -> its size
        self.said_of = {}  # place of a picture in the line -> its description
        self.boxes = {}  # place of a drawing -> [(start, end)] of the text in it
        self.head_boxes = {}  # the same for the drawings in headers and footers
        self.waiting_boxes = []  # those met since the last paragraph
        self.trees, self.box_of = {}, {}  # number of a shape -> its old_shapes.Shape; -> where its text begins and ends
        self.schemes = {}  # place of a drawing -> the places of all those that make one picture together with it
        self.file_data = {}  # number of a picture in the store -> its file data
        self.has_contents = False
        self.lang_counts = {}
        self.head_page = None  # in a header or footer: the sizes of its page, as extras.logo_place has them
        self.table = None  # rows of cells of paragraphs
        self.row = []
        self.cell = []
        self.cell_fills = {}  # (row, cell) -> its background
        self.row_cells = []  # for each row of the table: its cells' edges and joins, or None
        self.row_props = []  # for each row: its other properties
        self.inner = []  # the tables inside the cell being read, the innermost last: what in_inner() puts aside
        self.before = None  # (element, properties) of the paragraph read last
        self.ends = set()  # places in the text where a part of the document ends
        self.counters = {}  # list id -> the numbers reached at each level
        self.all_fonts = None  # read when a character asks for its font
        self.code_fonts = {}  # number of a font -> whether it is a typewriter font
        self.font_names = doc.fonts() if extras.look_wanted() else []
        self.comments = doc.comments() if extras.holds("comments") else {}  # place -> (author, start, end)
        self.look_counts = {}  # font and size as a style sheet says it -> letters

    def plain_lines(self, start, end):
        """The texts of the paragraphs of a comment."""
        lines, cp = [], start
        while cp < end:
            fb2_cancel.check()
            stop = self.paragraph_end(cp, end)
            text = self.doc.text[cp:stop + (self.doc.text[stop] not in "\r\x07\x0c")]
            text = whole(re.sub("\x13[^\x13-\x15]*[\x14\x15]", "", text))  # without what fields do
            lines.append("".join(ch for ch in text if ch == "\t" or ch >= " ").strip())
            cp = stop + 1
        return lines

    OF_A_TABLE = ("table", "row", "cell", "row_cells", "row_props", "cell_fills", "inner")
    OF_A_HEAD = (*OF_A_TABLE, "blocks", "lines", "before", "fields", "waiting_pictures", "waiting_boxes", "look_counts")

    def head_lines(self, start, end, page):
        """The lines of a header or footer (see Extras.head), which is read as a page of its own. page: as extras.logo_place
        has it."""
        outside = {name: getattr(self, name) for name in self.OF_A_HEAD}
        self.blocks, self.lines, self.head_page = [], extras.LineFinder(), page
        self.table, self.row, self.cell, self.row_cells, self.row_props, self.cell_fills, self.inner = None, [], [], [], [], {}, []
        self.before, self.fields, self.waiting_pictures, self.waiting_boxes, self.look_counts = None, [], [], [], {}
        self.read_range(start, end, self.blocks, main=True)
        self.end_table()
        blocks, self.head_page = self.blocks, None
        for name, value in outside.items():
            setattr(self, name, value)
        return blocks

    def head_logos(self, cp, page):
        """The pictures (extras.Logo) of the sign at cp in a header or footer."""
        props = self.doc.chars_at(cp, self.doc.style_props(self.doc.paragraph_at(cp)[1])[1])
        if not props.get("spec"):
            return []
        drawn, known = self.lines.drawn, len(self.waiting_pictures)
        out, place = [], ()
        if self.doc.text[cp] == "\x01":
            name = self.picture(props.get("pic"))
            if name:
                out.append(("img", name, self.picture_size(props.get("pic")), self.said_of.get(props.get("pic"), "")))
        elif self.drawn(cp, out) or self.floating_pictures(cp, out):
            first = self.drawings[cp][0]
            start, top, over, under = first["at"]
            place = ({0: "text", 1: "page"}.get(first.get(OVER, over), "text"),
                     {1: "left", 2: "center", 3: "right", 4: "left", 5: "right"}.get(first.get(ACROSS), ""), start), (
                {0: "text", 1: "page"}.get(first.get(UNDER, under), "par"), {1: "top", 2: "center", 3: "bottom"}.get(first.get(DOWN), ""),
                top), {0: "square", 1: "line", 2: "square", 4: "square", 5: "square"}.get(first.get("round"), "")
        elif self.doc.text[cp] == "\x08":
            self.waiting_boxes += self.head_boxes.get(cp, [])
        waited, self.waiting_pictures[known:] = [picture for picture, _ in self.waiting_pictures[known:]], []
        self.lines.drawn = drawn  # lines in them only adorn the page
        found = []
        for piece in out + waited:
            size = [extras.points(length) for length in re.findall(r"(?:width|height): ([^;]+)", piece[2] if piece[0] == "img" else "")]
            if len(size) == 2 and all(size):
                found.append(extras.Logo.of(piece[1], piece[3], *size, *(
                    extras.logo_place(page, size, *place, self.drawings[cp][0]["size"]) if place and piece in waited else ())))
        gain, black = (signed(first[name]) / 65536 if name in first else usual for name, usual in ((GAIN, 1), (BLACK, 0))) if place else (1, 0)
        return [logo.paler(self.pictures.paler, gain, black) for logo in found if logo is not None]

    def read_beyond(self):
        """Read the headers and footers of the parts of the document, if the result can hold them, and where others begin."""
        sections = self.doc.sections()

        def number(props, sprm, usual):
            data = props.get(sprm, b"")
            return int.from_bytes(data, "little") if len(data) in (1, 2, 4) else usual
        for end, props in sections:
            self.ends.add(end)
            wide, left, right = number(props, 0xB01F, 12240), number(props, 0xB021, 1800), number(props, 0xB022, 1800)
            columns = min(number(props, 0x500B, 0), 19) + 1
            self.rooms.append((end, ((wide - left - right) / 20 / columns, left / 20)))
        if not extras.wanted():
            return
        dop = self.doc.part(31)
        both = bool(dop) and bool(dop[0] & 1)  # even pages have their own
        base = self.style_look() if extras.look_wanted() else ""
        own, found, before = {}, extras.Heads(self.pictures.extras), 0
        at_end = len(dop) > 54 and dop[54] & 3 == 0  # the endnotes stand at the end of each part

        def notes(props):
            if not any(end for _, _, end in self.note_at.values()):
                return ""
            form = self.end_form(props)
            return extras.note_words(form if form != self.end_form(sections[0][1]) else "",
                                     at_end and number(props, 0x3012, 1) != 0, number(props, 0x303E, 0) == 1)
        for n, (end, props) in enumerate(sections):
            fb2_cancel.check()
            page = [abs(signed_short(number(props, sprm, usual))) / 20 for sprm, usual in (
                (0xB01F, 12240), (0xB020, 15840), (0xB021, 1800), (0xB022, 1800), (0x9023, 1440), (0x9024, 1440))]
            paper = extras.Paper.of(*page, *(number(props, sprm, 720) / 20 for sprm in (0xB017, 0xB018)))
            for key, (first, last) in self.doc.head_stories(n).items() if extras.heads_wanted() else ():
                lines = extras.html_lines(self.head_lines(first, last, page), page[0] - page[2] - page[3], base)
                while len(lines) > 1 and not extras.is_shown(lines[-1]):
                    lines.pop()
                own[key] = lines
            pages = ["default"] + ["first"] * any(props.get(0x300A, b"")) + ["even"] * both
            mark = found.section({(kind, page): own.get((kind, page), []) for page in pages for kind in ("header", "footer")},
                                 number(props, 0x3009, 2) not in (0, 1), extras.Pages.of(
                                     PAGE_FORMATS.get(number(props, 0x300E, 0)),
                                     number(props, 0x7044, number(props, 0x501C, 1)) if number(props, 0x3011, 0) else None,
                                     {3: "even", 4: "odd"}.get(number(props, 0x3009, 2), ""),
                                     number(props, 0xB01F, 12240) > number(props, 0xB020, 15840),
                                     min(number(props, 0x500B, 0), 19) + 1, paper, page_border(props), notes(props)))
            if mark:
                self.part_marks[before] = mark
            before = end
        self.too_many_heads = found.full

    def comment(self, cp):
        author, start, end = self.comments.pop(cp)
        return self.pictures.extras.comment(author, "", self.plain_lines(start, end))

    def font(self, number):
        if self.all_fonts is None:
            self.all_fonts = self.doc.fonts()
        return self.all_fonts[number] if number < len(self.all_fonts) else ""

    def look(self, props):
        """The look of a character as a style sheet says it."""
        name = extras.family(self.font_names[props.get("font", 0)]) if props.get("font", 0) < len(self.font_names) else None
        name = None if symbol_fonts.is_one(name) else name
        base = "; ".join(([f"font-family: '{name}'"] if name else []) + [f"font-size: {props.get('size', 10):g}pt"])
        self.look_counts[base] = self.look_counts.get(base, 0) + 1
        back = props.get("marker") or props.get("back")
        return "; ".join([base] + ([f"color: {props['fore']}"] if props.get("fore") else [])
                         + ([f"background-color: {back}"] if back else [])
                         + (["font-variant: small-caps"] if props.get("small") else []))

    def style_look(self):
        """The font and size of ordinary text, as the style of it says."""
        around, self.look_counts = self.look_counts, {}
        self.look(self.doc.style_props(0)[1])
        found, self.look_counts = next(iter(self.look_counts)), around
        return found

    def run(self):
        self.drawings = drawings(self.doc)
        self.trees, self.box_of = shape_trees(self.doc) if self.drawings else {}, {}
        self.boxes, last_boxes = text_boxes(self.doc, self.drawings, self.box_of)
        self.find_schemes()
        if extras.holds("heads"):
            in_heads = drawings(self.doc, 41, self.doc.ccp["text"] + self.doc.ccp["ftn"])
            self.drawings.update(in_heads)
            self.head_boxes = text_boxes(self.doc, in_heads, self.box_of, True)[0]
            self.trees = self.trees or shape_trees(self.doc)
        self.bookmarks = self.doc.bookmarks()
        if re.search("(?i)\x13\\s*INDEX\\b", self.doc.text):
            self.index = word_index.Index()
        self.places = {name for names in self.bookmarks.values() for name in names}
        self.numbered = set(re.findall(r'"([^"]+!\d+\|sequence)"', self.doc.text))
        self.has_contents = any(not extras.lists_figures(m[1]) for m in re.finditer(
            "\x13(\\s*TOC\\b[^\x13-\x15]*)", self.doc.text))
        if self.has_contents:
            extras.tell(extras.CONTENTS)
        doc = self.doc
        main_end = min(doc.ccp["text"], len(doc.text))
        ftn_start = doc.ccp["text"]
        edn_start = ftn_start + doc.ccp["ftn"] + doc.ccp["hdd"] + doc.ccp["mcr"] + doc.ccp["atn"]
        total = 0
        for ref, start, end in doc.note_ranges(2, 3, ftn_start) + doc.note_ranges(46, 47, edn_start):
            end = min(end, len(doc.text))
            total += max(0, end - start)
            if total > 2 * len(doc.text):  # notes do not share text
                raise doc.ole.damaged()
            self.note_at[ref] = (start, end, start >= edn_start)
        self.read_beyond()
        self.read_range(0, main_end, self.blocks, main=True)
        self.end_table()
        self.waiting_boxes += last_boxes + [box for at in sorted(self.boxes) for box in self.boxes[at]]
        self.boxes = {}
        self.read_boxes()

    def read_boxes(self):
        """Read the text boxes met since the last paragraph or table."""
        boxes, self.waiting_boxes = self.waiting_boxes, []
        fields, self.fields = self.fields, []
        for start, end in boxes:
            self.read_range(start, end, self.blocks)
        self.fields = fields

    def read_range(self, start, end, target, main=False, tables=False):
        """Read the paragraphs from cp start to end into target. main: they are the text itself or a header; tables: the
        tables in them are kept, as main does."""
        doc = self.doc
        text = doc.text
        cp = start
        around = self.lines
        apart = not main and extras.wanted()  # a note or a text box, which has lines of its own
        if apart:
            self.lines = extras.LineFinder()

        def draw_line(line):
            if not line:
                return
            if target is self.blocks:
                target.append(("rule", line))
            else:
                self.rules.extend((el, line) for el in target[-1:])
        waiting = []  # the text of paragraphs whose end was deleted: it goes to the paragraph after them
        new_page = False  # the large first letter before the paragraph begins a new page
        letter = False  # such a letter waits for its paragraph
        while cp < end:
            stop = cp
            while stop < end and text[stop] not in "\r\x07\x0c":
                stop += 1
            mark = stop if stop < end else end - 1
            pp, istd = doc.paragraph_at(mark)
            _, style_chars, names = doc.style_props(istd)
            self.style_names = names
            in_head = self.head_page is not None
            in_table = (main or tables) and pp.get("table") and stop < end and (text[stop] == "\x07" or pp.get("itap", 1) >= 1)
            pp = dict(pp, istd=istd)
            if (main or tables) and not in_table:
                self.end_table(target)  # before this paragraph is read, so that its text boxes stay with it
            if main or apart:
                outline = pp.get("outline")
                draw_line(self.lines.paragraph() if in_table else self.lines.paragraph(
                    not in_head and pp.get("borders") or (), pp.get("left") or 0, outline is not None and outline < 9 or any(
                        style.match(name) for name in names for style in (TITLE_STYLE, SUBTITLE_STYLE, HEADING_STYLE))))
            segments = waiting + self.segments(cp, stop, style_chars)
            if self.figure_line:
                self.figure_line, segments, pp = False, without_page_number(segments), dict(pp, figures=True)
            if self.index_line:
                self.index_line, pp = False, dict(pp, index=True)
            if new_page:
                pp, new_page = dict(pp, page=True), False
            waiting = []
            if in_table:  # a cell keeps its pictures
                segments += [picture for picture, _ in self.waiting_pictures]
                self.waiting_pictures = []
                if extras.wanted() and self.lines.drawn:  # and the lines drawn in it
                    if self.lines.drawn <= 2:
                        pp = dict(pp, borders={"bottom": "", **pp.get("borders", {})})
                    self.lines.drawn = 0
            if stop + 1 < end and text[stop] == "\r" and not pp.get("table") and not fb2_changes.kept() and \
                    doc.chars_at(stop, style_chars).get("deleted") and \
                    not doc.paragraph_at(self.paragraph_end(stop + 1, end))[0].get("table"):
                waiting = segments
                cp = stop + 1
                continue
            if pp.get("drop") and not letter and segments and stop + 1 < end and text[stop] == "\r" and not in_table and not in_head and \
                    not doc.paragraph_at(self.paragraph_end(stop + 1, end))[0].get("table"):
                waiting, new_page, letter = first_letters(segments), pp.get("page", False), True
                cp = stop + 1
                continue
            letter = False
            label = self.list_label(pp)
            item = None
            if label and extras.lists_wanted():
                item = extras.from_label(label, pp.get("ilvl") or extras.level_by_name(names), f"d{pp.get('ilfo')}")
            if item is not None and segments:
                pp = dict(pp, item=item, label=label)
            elif label and segments:
                segments.insert(0, ("text", label, frozenset(), None))
            inner = in_table and extras.wanted() and pp.get("itap", 1) > 1
            if in_table and extras.wanted():
                self.at_depth(min(pp.get("itap", 1), extras.MAX_NESTED) if text[stop] != "\x07" or inner else 1)
            if inner and pp.get("inner_ttp"):
                self.end_row(row_cells(pp), pp.get("fills"), pp)
            elif in_table and (text[stop] == "\x07" or inner and pp.get("inner_cell")):
                if pp.get("ttp") or pp.get("inner_ttp") and pp.get("itap", 1) > 1:
                    self.end_row(row_cells(pp) if not pp.get("inner_ttp") else None, pp.get("fills"), pp)
                else:
                    self.add_paragraph(segments, pp, names, self.cell, in_cell=True, raw=text[cp:stop])
                    self.end_cell()
            elif in_table:
                self.add_paragraph(segments, pp, names, self.cell, in_cell=True, raw=text[cp:stop])
            else:
                paged = main and extras.wanted() and text[stop:stop + 1] == "\x0c" and stop + 1 not in self.ends
                if main and extras.wanted() and pp.get("page") and (segments or text[stop:stop + 1] == "\r"):
                    target.append(("mark", extras.NEW_PAGE))
                before = len(target)
                whole = main and text[stop:stop + 1] == "\r" and not (
                    cp and text[cp - 1] == "\x0c" and cp not in self.ends)  # not what is left of a line with a new page in it
                self.add_paragraph(segments, pp, names, target, in_cell=not main, raw=text[cp:stop], whole=whole)
                pictures, self.waiting_pictures = self.waiting_pictures, []
                beside = main and len(target) > before and target[-1][0] == "p"
                for picture, side in pictures:
                    self.add_paragraph([picture], {}, (), target, in_cell=not main)
                    if beside and side:
                        next(target[-1][1].iter("img")).set(BESIDE, side)
                        target.insert(before, target.pop())
                        before += 1
                if paged:
                    target.append(("mark", extras.NEW_PAGE))
            if main and self.waiting_boxes and not in_table:
                self.read_boxes()
            cp = stop + 1
            if main and cp in self.part_marks:
                self.end_table()
                self.blocks.append(("part", self.part_marks[cp]))
        if main or apart:
            draw_line(self.lines.paragraph())
        self.lines = around

    def paragraph_end(self, cp, end):
        while cp < end - 1 and self.doc.text[cp] not in "\r\x07\x0c":
            cp += 1
        return cp

    def formula(self, props):
        """The formula of the Equation Editor or MathType whose field has its middle sign here, as a part of the
        paragraph; None if it cannot be read. Its number names the folder that holds it."""
        try:
            el = old_formulas.formula(self.doc.ole.inside("ObjectPool", f"_{props.get('pic')}", old_formulas.STREAM))
        except (DocumentError, struct.error):  # the object is damaged, the document need not be
            return None
        pieces = fb2_math.formula(el) if el is not None else []
        if not fb2_math.plain(pieces).strip():
            return None
        source = office_math.word_to_mathml(el) if extras.holds("math") else ""
        if not source:
            self.pictures.formulas += fb2_math.is_built(el)
        return "math", pieces, source, None

    def segments(self, start, stop, style_chars):
        """The parts of a paragraph, as the RTF reader builds them: ("text", text, formats, link),
        ("br",), ("img", name), ("note", number)."""
        doc = self.doc
        out = []
        before = None
        marked = 0  # where the mark of a note typed by hand ends
        for cp in range(start, stop):
            ch = doc.text[cp]
            if not cp % 1000:
                fb2_cancel.check()
            if "\ud800" <= ch <= "\udfff":  # half of a sign
                if ch >= "\udc00" and cp and "\ud800" <= doc.text[cp - 1] <= "\udbff":
                    continue  # it was read with the first half
                ch = whole(doc.text[cp:cp + 2])[:1]
            props = doc.chars_at(cp, style_chars)
            if cp in self.bookmarks:
                out += [("anchor", name) for name in self.bookmarks.pop(cp)]
            if ch == "\x13":
                if len(self.fields) >= MAX_FIELDS:
                    raise doc.ole.damaged()
                around = self.fields[-1] if self.fields else (None, None, None, False, False, False)
                self.fields.append(["instr", [], *around[2:6], None, None])
                continue
            if ch in "\x14\x15" and self.fields and self.fields[-1][0] == "instr":
                field = self.fields[-1]
                number = extras.page_field("".join(field[1])) if self.head_page else None
                if number:
                    field[3] = True
                    if not props.get("hidden"):
                        out.append(("field", number, self.formats_of(props)))
                word = None if field[3] or props.get("hidden") else extras.reading_field("".join(field[1]))
                if word:  # a word with a reading mark; the result of the field would say the same again
                    field[3] = True
                    fmt = frozenset(k for k in ("b", "i", "u", "s") if props.get(k) or k == "s" and props.get("ss"))
                    if self.font_names:
                        fmt |= {("look", self.look(props))}
                    if not props.get("deleted") or fb2_changes.kept():
                        out.append(("ruby", *word, fmt, field[2]))
            if ch == "\x14" and self.fields:
                field = self.fields[-1]
                if field[0] != "instr":
                    continue
                instr = "".join(field[1]).strip()
                field[0], field[7] = "result", cp
                if extras.lists_figures(instr) or any(extras.lists_style(instr, name) for name in self.style_names):
                    field[4] = True
                else:
                    field[3] = field[3] or re.match(r"(?i)toc\b", instr) is not None
                found = re.match(r'(?i)hyperlink\s+((?:\\[a-z]\s+)*)"([^"]+)"', instr)
                if found and "\\l" in found.group(1).lower():
                    field[2] = "#" + found.group(2)
                elif found and not found.group(2).startswith("#"):
                    field[2] = found.group(2)
                elif field[2] is None and extras.reference(instr) in self.places:
                    field[2] = Reference("#" + extras.reference(instr))
                field[5] = field[5] or self.index is not None and word_index.is_index(instr)
                again = extras.note_reference(instr)
                if again and again[0] in self.noted and not field[3] and not props.get("hidden") and (
                        again[1] or doc.chars_at(cp + 1, style_chars).get("pos") == "sup"):
                    field[3] = True
                    if fb2_changes.kept() or not props.get("deleted"):
                        out.append(("note", self.noted[again[0]]))
                if re.match(r"(?i)embed\b", instr) and not field[3] and not props.get("hidden") and \
                        (fb2_changes.kept() or not props.get("deleted")):
                    made = self.formula(props)
                    if made:  # the result of the field is a picture of it
                        field[3] = True
                        out.append(made)
                name = extras.numbered(instr) if self.numbered else None
                if name:  # the number of a figure or table, which lists made by LibreOffice lead to
                    self.counted[name] = self.counted.get(name, -1) + 1
                    if f"{name}!{self.counted[name]}|sequence" in self.numbered:
                        out.append(("anchor", f"{name}!{self.counted[name]}|sequence"))
                continue
            if ch == "\x15" and self.fields:
                self.end_field(self.fields.pop(), cp, props, out)
                continue
            if self.fields and self.fields[-1][0] == "instr":
                if ch == "\x01" and props.get("data"):
                    self.fields[-1][6] = self.form(props.get("pic"))
                if len(self.fields[-1][1]) < MAX_INSTRUCTION:
                    self.fields[-1][1].append(ch)
                continue
            if self.fields and self.fields[-1][3]:
                continue
            if props.get("hidden") or props.get("deleted") and not fb2_changes.kept():
                continue
            link = self.fields[-1][2] if self.fields else None
            if props is not before:
                before = props
                plain = self.formats_of(props, False)
            fmt = plain
            if self.font_names and ch >= " ":
                fmt |= {("look", self.look(props))}
            if ch == "\x05" and cp in self.comments:
                out.append(("mark", "here", self.comment(cp)))
                continue
            if props.get("lid"):
                code = LANGUAGES.get(props["lid"])
                if code:
                    self.lang_counts[code] = self.lang_counts.get(code, 0) + 1
            if ch == "\x02" and props.get("spec"):
                if cp in self.note_at:
                    self.put_note(self.note(cp), out)
                continue
            if cp in self.note_at:
                mark = self.own_mark(cp)
                marked = cp + len(mark)
                self.put_note(self.note(cp, self.sign_of(ch, props) if props.get("sign") or "\uf020" <= ch <= "\uf0ff" else whole(mark)), out)
            if cp < marked:
                continue
            if ch in "\x01\x08" and props.get("spec") and self.head_page:
                out += [("logo", logo) for logo in self.head_logos(cp, self.head_page)]
                continue
            if ch == "\x01" and props.get("spec"):
                name = self.picture(props.get("pic"))
                if name:
                    size = self.picture_size(props.get("pic"))
                    height = f"; vertical-align: {props['shift']:g}pt" if size and props.get("shift") else ""
                    out.append(("img", name, size + height, self.said_of.get(props.get("pic"), "")))
                continue
            if ch == "\x08" and props.get("spec"):
                if self.drawn(cp, out):
                    self.boxes.pop(cp, None)
                elif cp in self.boxes:
                    self.waiting_boxes += self.boxes.pop(cp)
                    self.floating_pictures(cp, out)
                elif not self.floating_pictures(cp, out):
                    group = self.drawings.get(cp, ())
                    self.floating += says_something(group)
                    self.lines.drawn += len(group) == 1 and is_rule(group[0])
                continue
            ch = self.sign_of(ch, props)
            if ch == "\x0b":
                out.append(("br",))
                if len(out) > MAX_ELEMENTS:
                    raise TooManyElements(too_many(doc.ole.src))
                continue
            if ch == "\x1e":
                ch = "\u2011"
            elif ch == "\x1f":
                ch = "\u00ad"
            elif ch == "\t" and self.fields and self.fields[-1][4]:
                self.figure_line = True
            elif ch == "\t" and "code" in fmt:
                ch = " " * 4
            elif ch == "\t" and extras.wanted():
                out.append(("tab", fmt, link))
                if len(out) > MAX_ELEMENTS:
                    raise TooManyElements(too_many(doc.ole.src))
                continue
            elif ch == "\t":
                ch = " "
            elif ch < " ":
                continue
            if self.fields and self.fields[-1][5]:
                self.index_line = True
            if out and out[-1][0] == "text" and out[-1][2] == fmt and out[-1][3] == link:
                out[-1][1].append(ch)
            else:
                out.append(("text", [ch], fmt, link))
            if len(out) > MAX_ELEMENTS:
                raise TooManyElements(too_many(doc.ole.src))
        return [("text", "".join(part[1]), *part[2:]) if part[0] == "text" else part for part in out]

    def put_note(self, number, out):
        for piece in reversed(out):
            if piece[0] != "anchor":
                break
            self.noted[piece[1]] = number
        out.append(("note", number))

    def end_field(self, field, cp, props, out):
        """A field ends at cp. One of those that Word works out anew each time gets the text that it shows, and one that marks
        an entry of the index gets a name for its place."""
        instruction = "".join(field[1])
        kind = word_fields.name_of(instruction)
        if field[3] or props.get("deleted") and not fb2_changes.kept():
            return
        if self.index is not None and kind == "XE":
            levels = word_index.entry(instruction)
            if levels:
                name = f"_IndexPlace{self.index.count + 1}"
                self.index.add(levels, name)
                out.append(("anchor", name))
            return
        if kind not in word_fields.KINDS or props.get("hidden") or any(around[0] == "instr" for around in self.fields) or \
                field[7] is not None and re.search("[\x01\x08!-\U0010ffff]", self.doc.text[field[7]:cp]):
            return
        level = next((HEADING_STYLE.match(name) for name in self.style_names if HEADING_STYLE.match(name)), None)
        for kind, first, *more in field_segments(self.shown_fields.parts(instruction, field[6], int(level[1]) if level else 0),
                                                 self.formats_of(props), field[2], self.pictures):
            out.append((kind, [first] if kind == "text" else first, *more))

    def form(self, offset):
        """The word_fields.Form of a field of an older form, whose data stands at offset in the Data stream; or None."""
        data = self.doc.data_stream
        if offset is None or offset + 6 > len(data):
            return None
        size, header = struct.unpack_from("<IH", data, offset)
        data = data[offset + header:offset + min(size, 100_000)]
        if len(data) < 12 or data[:4] != b"\xff\xff\xff\xff":
            return None
        bits = struct.unpack_from("<H", data, 4)[0]
        kind, chosen, at = bits & 3, bits >> 2 & 31, 10

        def skip_text(at):
            return at + 4 + 2 * struct.unpack_from("<H", data, at)[0]
        try:
            at = skip_text(at)
            if kind not in (1, 2):
                return None
            usual = struct.unpack_from("<H", data, at)[0]
            chosen = usual if chosen == 25 else chosen
            if kind == 1:
                return word_fields.Form("check", chosen != 0)
            at += 2
            for _ in range(5):  # the form of the text, two texts of help and two names of macros
                at = skip_text(at)
            items = []
            _, count, more = struct.unpack_from("<HHH", data, at)
            at += 6
            for _ in range(min(count, word_fields.MAX_ITEMS)):
                length = struct.unpack_from("<H", data, at)[0]
                items.append(data[at + 2:at + 2 + 2 * length].decode("utf-16-le", "replace"))
                at += 2 + 2 * length + more
            return word_fields.Form("list", chosen, items)
        except struct.error:  # damaged
            return None

    def formats_of(self, props, look=True):
        """The formats of a text with these properties, as paragraph_element takes them. look: its font and colours too."""
        found = frozenset(k for k in ("b", "i", "u", "s") if props.get(k) or k == "s" and props.get("ss")) | \
            (frozenset("s") if props.get("deleted") else frozenset()) | \
            (frozenset({props["pos"]}) if props.get("pos") else frozenset())
        own = extras.text_look(props.get("u") and props.get("under") or False, caps=props.get("caps"),
                               apart=props.get("apart", 0)) if extras.wanted() else None
        if own:
            found |= {("own", own[1])}
        if self.in_code(props):
            found |= {"code"}
        return found | {("look", self.look(props))} if look and self.font_names else found

    def in_code(self, props):
        """True for a text in a typewriter font, which marks program code; not in headers and footers."""
        number = props.get("font")
        if number is None:
            return False
        if number not in self.code_fonts:
            self.code_fonts[number] = extras.is_typewriter(self.font(number))
        return self.code_fonts[number] and not self.head_page

    @staticmethod
    def end_form(props):
        """How a part of the document with these properties numbers its endnotes, one of extras.NUMBERS."""
        said = props.get(0x5042, b"")
        return {0: "decimal", **PAGE_FORMATS}.get(said[0], extras.USUAL_END) if said else extras.USUAL_END

    def sign_of(self, ch, props):
        """The character ch, or what it stands for in a font of signs."""
        if ch == "(" and props.get("sign") and props.get("spec", True):
            font, code = props["sign"]
            return symbol_fonts.sign(self.font(font), code) or (chr(code) if 32 <= code < 0xD800 else "\ufffd")
        if "\uf020" <= ch <= "\uf0ff":
            return symbol_fonts.sign(self.font(props.get("font", 0)), ord(ch)) or ch
        return ch

    def own_mark(self, cp):
        """The mark typed by hand at this place, where the text refers to a note. The note begins with the same mark."""
        text, (start, end, _) = self.doc.text, self.note_at[cp]
        while start < end and text[start].isspace():
            start += 1
        size = 0
        while size < extras.MAX_MARK and start + size < end and text[start + size] == text[cp + size] > " ":
            size += 1
        size = max(size, 1)
        return text[cp:cp + size + ("\ud800" <= text[cp + size - 1] <= "\udbff")]

    def note(self, ref, mark=""):
        number = len(self.notes) + 1
        start, end, at_end = self.note_at.pop(ref)
        if at_end:
            self.sections = self.sections or self.doc.sections()
            at = bisect_right([last for last, _ in self.sections], ref) if len(self.sections) > 1 else 0
            self.end_notes[number] = self.end_form(self.sections[at][1] if at < len(self.sections) else {})
        if extras.typed_mark(mark):
            self.own_marks[number] = extras.typed_mark(mark)
        paragraphs = []
        self.notes.append((number, paragraphs))
        fields, self.fields = self.fields, []
        around = [getattr(self, name) for name in self.OF_A_TABLE]
        self.table, self.row, self.cell, self.row_cells, self.row_props, self.cell_fills, self.inner = None, [], [], [], [], {}, []
        self.read_range(start, end, paragraphs, tables=extras.wanted())
        self.end_table(paragraphs)
        for name, value in zip(self.OF_A_TABLE, around):
            setattr(self, name, value)
        self.fields = fields
        return number

    def find_schemes(self):
        """Find the loose shapes of one paragraph that make a scheme: boxes with lines between them."""
        ends = [m.start() for m in re.finditer("[\r\x07\x0c]", self.doc.text)] if len(self.drawings) > 2 else []
        beside = {}
        for cp, group in self.drawings.items():
            tree = self.trees.get(group[0].get("id"))
            if ends and tree is not None and (cp not in self.boxes or tree.name in self.box_of) and "at" in group[0] and not tree.hidden and not tree.said and not any(
                    shape.props.get(old_shapes.PICTURE) for shape in tree.all()):
                beside.setdefault((bisect_right(ends, cp), group[0]["at"][2:]), []).append(cp)
        for places in beside.values():
            kinds = [old_shapes.KINDS.get(shape.kind, "") for cp in places for shape in self.trees[self.drawings[cp][0]["id"]].all()]
            if len(places) > 2 and not any(self.has_twin(cp) for cp in places) and old_shapes.is_scheme(
                    kinds, all(extras.is_rule(*self.drawings[place][0]["size"]) for place in places)):
                self.schemes.update(dict.fromkeys(places, sorted(places)))

    def has_twin(self, cp):
        """True if the text of the shape at cp is in a text box of the same width right after it, as LibreOffice stores it."""
        shape, box = (self.drawings.get(place, [{}])[0] for place in (cp, cp + 1))
        return box.get("kind") == TEXT_BOX and cp + 1 in self.boxes and cp not in self.boxes and "at" in shape and "at" in box and \
            shape.get("kind") != TEXT_BOX and min(shape["size"]) > 0 and \
            -2 < box["at"][0] - shape["at"][0] < shape["size"][0] and -2 < shape["size"][0] - box["size"][0] < shape["size"][0] * 0.55

    def drawn(self, cp, out):
        """Draw the shapes at cp as a picture, if they are no mere text boxes or pictures. True if that is done."""
        group = self.drawings.get(cp)
        tree = self.trees.get(group[0].get("id")) if group else None
        if tree is None or (cp in self.boxes or cp in self.head_boxes) and not any(shape.name in self.box_of for shape in tree.all()):
            return False  # nothing says which of the shapes the text belongs to
        if self.has_twin(cp):
            return True
        together = self.schemes.pop(cp, None)
        if together == "done":
            return True
        if together:
            trees = []
            for place in together:
                self.schemes.pop(place, None)
                first = self.drawings[place][0]
                part = self.trees[first["id"]]
                left, top = first["at"][:2]
                part.place = left, top, left + first["size"][0], top + first["size"][1]
                trees.append(part)
            room = [pick(part.place[k] for part in trees) for k, pick in enumerate((min, min, max, max))]
            size = room[2] - room[0], room[3] - room[1]
            name = self.draw(old_shapes.Shape(inside=trees, room=room), size) if max(size) < 1500 else None
            if name:
                self.schemes.update(dict.fromkeys(together, "done"))
        else:
            size = group[0]["size"]
            name = self.draw(tree, size)
        if not name:
            if tree.said and tree.inside is None and not tree.hidden and not self.head_page:  # old WordArt
                self.waiting_pictures.append((("text", tree.said, frozenset("b"), None), None))
                return True
            return False
        drawn = self.pictures.drawn[name]
        picture = "img", name, f"width: {drawn.width:g}pt; height: {drawn.height:g}pt" if extras.wanted() else "", drawn.text
        if group[0].get(PSEUDO_INLINE, 0) & 0x10001 == 0x10001:
            out.append(picture)
        else:
            self.waiting_pictures.append((picture, None if together else self.side(group[0], cp)))
        return True

    def draw(self, tree, size):
        """The name of the picture of the shapes in the book, or None."""
        kept = self.fields, self.waiting_boxes, self.waiting_pictures, len(self.rules), self.figure_line
        numbers = {key: list(counts) for key, counts in self.counters.items()}
        for shape in tree.all():
            if shape.name in self.box_of:
                self.fields, self.waiting_boxes, self.waiting_pictures = [], [], []
                found = []
                self.read_range(*self.box_of[shape.name], found)
                shape.text = [part for part in found if isinstance(getattr(part, "tag", None), str)]
        self.fields, self.waiting_boxes, self.waiting_pictures, _, self.figure_line = kept
        del self.rules[kept[3]:]
        try:
            done = old_shapes.draw(tree, size, self.data_of, self.head_page is not None)
        except DrawingError:
            done = None
        name = done and self.pictures.add(done.data, "drawing", drawn=done)
        if not name:
            self.counters = numbers  # the text is read once more, as text: its lists are numbered as if for the first time
        return name

    def data_of(self, number):
        """The file data of the picture with this number that the drawings show, or None."""
        if self.store is None:
            self.store = picture_store(self.doc)
        if number not in self.file_data:
            self.file_data[number] = self.stored_picture(*self.store[number - 1]) if 0 < number <= len(self.store) else None
        return self.file_data[number]

    def floating_pictures(self, cp, out):
        """Take the pictures of the drawing at cp: one that stands in the line goes to out, the others wait for the end
        of the paragraph. True if the drawing has any."""
        found = False
        for shape in self.drawings.get(cp, ()):
            number = shape.get(SHAPE_PICTURE) or shape.get(FILL_KIND) == PICTURE_FILL and shape.get(FILL_PICTURE)
            if not number or shape.get(GROUP_FLAGS, 0) & HIDDEN == HIDDEN:
                continue
            if self.store is None:
                self.store = picture_store(self.doc)
            if not 0 < number <= len(self.store):
                continue
            found = True
            changes = shape_changes(shape)
            key = number, changes
            turned = 45 <= changes[1] % 360 < 135 or 225 <= changes[1] % 360 < 315
            size = shape["size"][::-1] if turned else shape["size"]  # that of the frame is the one of the turned picture
            if key not in self.stored or not self.pictures.is_sharp(self.stored[key][0], size, changes[0]):
                data = self.stored_picture(*self.store[number - 1])
                if data is None:
                    self.other_pictures += 1
                name, size = data and self.pictures.placed(data, "picture", size, *changes) or (None, None)
                if name or key not in self.stored:
                    self.stored[key] = name, changes[1] and size
            name, size = self.stored[key]
            if name:
                size = size or shape["size"]
                size = "width: {:g}pt; height: {:g}pt".format(*size) if extras.wanted() and min(size) > 0 else ""
                picture = "img", name, size, shape.get("said", "")
                if shape.get(PSEUDO_INLINE, 0) & 0x10001 == 0x10001:
                    out.append(picture)
                else:
                    self.waiting_pictures.append((picture, self.side(shape, cp)))
                if len(self.waiting_pictures) > MAX_ELEMENTS:
                    raise TooManyElements(too_many(self.doc.ole.src))
        return found

    def side(self, shape, cp):
        """The side on which the picture of the shape at cp stands, if the text flows round it; else None."""
        if "wrap" not in shape or not extras.wanted():
            return None
        start, base, wrap, text_at = shape["wrap"]
        if wrap not in (0, 2, 4, 5):
            return None
        room, margin = next((room for end, room in self.rooms if cp < end), (extras.USUAL_ROOM, 72))
        align = {1: "left", 2: "center", 3: "right", 4: "inside", 5: "outside"}.get(shape.get(ACROSS))
        if text_at in (1, 2):  # the text stands on this side of it
            align = {1: "right", 2: "left"}[text_at]
        return extras.side_of(align, start - (margin if base == 1 else 0), shape["size"][0], room)

    def stored_picture(self, start, end, at):
        """The bytes of a picture that drawings show: inside its record from start to end, or at a place in the text's
        part of the file."""
        found = find_blip(self.doc.table, start, end)
        word = self.doc.word
        if found is None and at + 8 <= len(word):
            found = find_blip(word, at, min(len(word), at + 8 + struct.unpack_from("<I", word, at + 4)[0]))
        return found

    def picture_size(self, offset):
        """How large the document shows the picture at offset, as a style sheet says it."""
        if not extras.wanted():
            return ""
        return "width: {:g}pt; height: {:g}pt".format(*self.turned.get(offset) or self.shown_size(offset))

    def shown_size(self, offset):
        """(width, height) of the picture at offset in points, before it is turned."""
        width, height, across, down = struct.unpack_from("<4H", self.doc.data_stream, offset + 28)
        return width * (across or 1000) / 20000, height * (down or 1000) / 20000

    def picture(self, offset):
        """The picture at offset in the Data stream (an inline picture), as a name in the book."""
        data = self.doc.data_stream
        if offset is None or offset + 6 > len(data):
            self.other_pictures += 1
            return None
        lcb, cb_header = struct.unpack_from("<IH", data, offset)
        if lcb < cb_header or offset + lcb > len(data):
            self.other_pictures += 1
            return None
        found = find_blip(data, offset + cb_header, offset + lcb)
        if found is None:
            for shape in shapes(data, offset + cb_header, offset + lcb):
                if shape.get(GROUP_FLAGS, 0) & 0x8000800 == 0x8000800:
                    self.lines.drawn += 1  # a dividing line put in with Word's button for it
                    return None
                if shape.get(PSEUDO_INLINE, 0) & 0x10001 == 0x10001:
                    return None  # it stands for a drawing in the text, counted there
            self.other_pictures += 1
            return None
        if lcb < 36:
            return self.pictures.add(found, "picture")
        shape = next(shapes(data, offset + cb_header, offset + lcb), {})
        self.said_of[offset] = shape.get("said", "")
        changes = shape_changes(shape)
        name, size = self.pictures.placed(found, "picture", self.shown_size(offset), *changes)
        if changes[1]:
            self.turned[offset] = size
        return name  # None for a format it cannot take, which it counts

    def layout(self, el, pp):
        """The look of the paragraph el, as extras.par_look gives it. The places of the item of a list are those of the list."""
        align = pp.get("align") or "left"
        if pp.get("rtl") and align not in ("center", "justify"):
            align = ""
        high, times = pp.get("line", (240, 1))
        line = 1 if not high or not times and 0 < high < 280 else abs(high) / 240 if times else (abs(high) / 20,)
        places = {} if pp.get("item") else {
            "left": pp.get("left", 0) / 20, "first": pp.get("first", 0) / 20,
            "tabs": [(place / 20, *look) for place, look in pp.get("tabs", {}).items()]}
        look = extras.par_look(align, right=pp.get("right", 0) / 20, before=pp.get("before", 0) / 20,
                               after=pp.get("after", 0) / 20, line=line, back=pp.get("ground"), **places)
        last, above = self.before or (None, {})
        if "istd" in pp and above.get("istd") == pp["istd"] and extras.holds("space"):  # no room between neighbours of one style
            if pp.get("close"):
                look = extras.joined(look, "margin-top:0pt")
            if above.get("close") and last.get(extras.STYLE):
                last.set(extras.STYLE, extras.joined(last.get(extras.STYLE), "margin-bottom:0pt"))
        self.before = el, pp
        return look

    def add_paragraph(self, segments, pp, names, target, in_cell=False, raw=None, whole=False):
        """whole: also if it is empty."""
        p = paragraph_element(joined_text(segments), pp.get("label", ""), pp.get("item"), self.budget)
        sides = {side: line for side, line in pp.get("borders", {}).items() if side != "between"} if extras.wanted() else {}
        if p is None:
            p = lxml_html.Element("p")
            if target is self.cell and (sides or extras.holds("space")):
                if sides:
                    p.set(FRAME, extras.frame_text(sides))
                p.set(extras.STYLE, self.layout(p, pp))
                target.append(p)
            elif whole and not self.is_contents(names, raw) and (
                    extras.holds("space") or target is self.blocks and target and is_code(target[-1][1])):
                look = extras.framed(self.layout(p, pp), sides if self.head_page else {})
                target.append(("mark", (extras.without(look, "tab-stops"),)))
            return
        if extras.wanted() and pp and not self.is_contents(names, raw):
            p.set(extras.STYLE, self.layout(p, pp))
        if pp.get("index"):
            self.index_lines.append((p, next(iter(names), "")))
        for a in p.iter("a") if pp.get("figures") else ():
            a.set(FIGURE, "1")
        if self.head_page:
            if sides:
                p.set(FRAME, extras.frame_text(sides))
            if pp.get("align") in ("center", "right"):
                p.set("style", f"text-align: {pp['align']}")
            target.append(("p", p) if target is self.blocks else p)
            return
        if self.is_contents(names, raw):
            extras.tell(extras.CONTENTS)
            return  # a table of contents left behind without its field; else the style is used for headings
        kind = "p"
        level = None
        for name in names:
            if TITLE_STYLE.match(name):
                kind = "title"
                break
            if SUBTITLE_STYLE.match(name):
                kind = "subtitle"
                break
            found = HEADING_STYLE.match(name)
            if found:
                kind, level = "h", int(found.group(1))
                break
            if QUOTE_STYLE.search(name):
                kind = "quote"
                break
        if kind == "p" and pp.get("outline") is not None and pp["outline"] < 9:
            kind, level = "h", pp["outline"] + 1
        look = f"text-align: {pp['align']}" if pp.get("align") in ("center", "right", "justify") else ""
        if extras.wanted():
            look += "".join(f"; {name}: {pp[key] / 20:g}pt" for name, key in (("margin-left", "left"), ("text-indent", "first"))
                            if pp.get(key))
        if target is self.cell or "left" in sides or "right" in sides or kind in ("h", "title", "subtitle"):
            if sides:  # others are lines across the page (see read_range)
                p.set(FRAME, extras.frame_text(sides))
        if in_cell or target is not self.blocks:
            if look:
                p.set("style", look)
            target.append(p if target is not self.blocks else ("p", p))
            return
        if kind in ("h", "title") and self.font_names:
            p.set(extras.STYLE, extras.joined(p.get(extras.STYLE), extras.letters_in(p)))
        if kind == "h":
            p.tag = f"h{max(1, min(level, 6))}"
            p.attrib.pop("style", None)
        elif kind == "title":
            p.tag = "h1"
            p.set("class", "book-title")
        else:
            if kind == "subtitle":
                p.set("class", "subtitle")
            if look:
                p.set("style", look)
        target.append((kind, p))

    def is_contents(self, names, raw):
        """True for a line of a table of contents."""
        if self.head_page:
            return False
        for name in names:
            if TOC_STYLE.match(name):
                return self.has_contents or raw is None or extras.contents_line(raw)
            if TITLE_STYLE.match(name) or SUBTITLE_STYLE.match(name) or HEADING_STYLE.match(name) or QUOTE_STYLE.search(name):
                return False
        return False

    def at_depth(self, depth):
        """Close the inner tables deeper than depth (1: the table of the text itself) and begin those missing."""
        while len(self.inner) > depth - 1:
            if self.row or self.cell:
                self.end_row()
            table = self.build_table()
            (self.table, self.row, self.cell, self.row_cells, self.row_props, self.cell_fills) = self.inner.pop()
            if len(table):
                self.cell.append(table)
        while len(self.inner) < depth - 1:
            self.inner.append((self.table, self.row, self.cell, self.row_cells, self.row_props, self.cell_fills))
            self.table, self.row, self.cell, self.row_cells, self.row_props, self.cell_fills = None, [], [], [], [], {}

    def end_cell(self):
        if self.budget is not None:
            self.budget.spend()
        self.row.append(self.cell)
        self.cell = []

    def end_row(self, cells=None, fills=None, props=None):
        if fills and extras.look_wanted():
            for n, fill in enumerate(fills[:len(self.row)]):
                if fill:
                    self.cell_fills[(len(self.table or ()), n)] = fill
        if self.table is None:
            self.table = []
        if self.cell:
            self.row.append(self.cell)
            self.cell = []
        self.table.append(self.row)
        self.row_cells.append(cells if cells and len(cells) == len(self.row) else None)
        self.row_props.append(props or {})
        self.row = []

    def list_label(self, pp):
        """The bullet or number that Word shows before a paragraph of a list, with a space after it."""
        lsid = self.doc.list_of.get(pp.get("ilfo") or 0)
        levels = self.doc.lists.get(lsid)
        if not levels:
            return ""
        level = min(pp.get("ilvl", 0), len(levels) - 1)
        counts = self.counters.setdefault(lsid, [None] * 9)
        counts[level] = levels[level][0] if counts[level] is None else counts[level] + 1
        for deeper in range(level + 1, 9):
            counts[deeper] = None
        start, nfc, text, follow = levels[level]
        out = []
        for ch in text:
            if ord(ch) < 9:
                k = ord(ch)
                number = counts[k] if counts[k] is not None else (levels[k][0] if k < len(levels) else 1)
                out.append(list_number(number, levels[k][1] if k < len(levels) else 0))
            else:
                out.append(BULLETS.get(ch, ch) if nfc == 23 or 0xF000 <= ord(ch) <= 0xF0FF else ch)
        label = "".join(out).strip()
        if not label:
            return ""
        return label + ("" if follow == 2 else " ")

    def end_table(self, target=None):
        """The table being read ends. target: the paragraphs of a note, if it stands there."""
        self.at_depth(1)
        if self.table is None and not self.row and not self.cell:
            return
        if self.row or self.cell:
            self.end_row()
        table = self.build_table()
        self.table, self.row, self.cell, self.row_cells, self.row_props, self.cell_fills = None, [], [], [], [], {}
        if target is not None and target is not self.blocks:
            target += [table] if len(table) else []
            return
        if len(table):
            self.blocks.append(("table", table))
        self.read_boxes()  # the text boxes of its cells come after the table

    def build_table(self):
        """The HTML table made of the rows read."""
        table = lxml_html.Element("table")
        rows = self.table or []
        found = {}  # cell -> [first row, last row, left edge, right edge, its lines, the properties of the row]
        defs = self.row_cells + [None] * (len(rows) - len(self.row_cells))
        grid = sorted({edge for cells in defs if cells for c in cells for edge in c[:2]})
        above = {}  # left edge -> the cell (td) that started there in an earlier row, while it goes on down
        for n, (cells, layout) in enumerate(zip(rows, defs)):
            tr = lxml_html.Element("tr")
            props = self.row_props[n] if n < len(self.row_props) else {}
            if extras.wanted():
                extras.set_height(tr, props.get("height", 0) / 20)
            here = {}
            last = None
            for k, paragraphs in enumerate(cells):
                place = layout[k] if layout else None
                if place and place[2] and last is not None:  # joined to the cell on its left
                    for p in paragraphs:
                        if (p.text or "").strip() or len(p):
                            last.append(p)
                    span = int(last.get("colspan", "1")) + 1
                    last.set("colspan", str(span))
                    last.right = place[1]
                    if last in found:
                        found[last][3] = place[1]
                        line = cell_lines(props, k, place)[0].get("right")
                        found[last][4].update({"right": line} if line else {})
                    continue
                if place and place[3] and place[0] in above:  # joined to the cell above
                    td = above[place[0]]
                    td.set("rowspan", str(int(td.get("rowspan", "1")) + 1))
                    here[place[0]] = td
                    if td in found:
                        found[td][1] = n
                        line = cell_lines(props, k, place)[0].get("bottom")
                        found[td][4].update({"bottom": line} if line else {})
                    for p in paragraphs:
                        if (p.text or "").strip() or len(p):
                            td.append(p)
                    last = None
                    continue
                td = lxml_html.Element("th" if props.get("heads") else "td")
                if (n, k) in self.cell_fills:
                    td.set("style", "background-color: " + self.cell_fills[(n, k)])
                for p in paragraphs:
                    td.append(p)
                tr.append(td)
                if place:
                    td.left, td.right = place[0], place[1]
                    here[place[0]] = td
                    if extras.wanted():
                        lines, stands = cell_lines(props, k, place)
                        found[td] = [n, n, place[0], place[1], lines, props.get("lines", {})]
                        if stands:
                            td.set(extras.VALIGN, stands)
                last = td
            if layout and grid:
                for td in tr:
                    left, right = getattr(td, "left", None), getattr(td, "right", None)
                    if left is not None and right is not None:
                        span = max(1, bisect_right(grid, right) - bisect_right(grid, left))
                        if span > 1:
                            td.set("colspan", str(span))
                        else:
                            td.attrib.pop("colspan", None)
            above = here
            if len(tr):
                table.append(tr)
        if found:
            self.set_lines(table, found, grid, len(rows))
        return table

    def set_lines(self, table, found, grid, rows):
        """Give the table its place and the widths of its columns, and its cells their lines. found: see build_table."""
        extras.set_columns(table, [(b - a) / 20 for a, b in zip(grid, grid[1:])])
        place = next((props["place"] for props in self.row_props if props.get("place")), None)
        if place:
            table.set(extras.PLACE, place)
        cells = {}
        for td, (first, last, left, right, own, usual) in found.items():
            sides = {}
            for side, edge, inside in (("top", first == 0, "insideH"), ("bottom", last == rows - 1, "insideH"),
                                       ("left", left == grid[0], "insideV"), ("right", right == grid[-1], "insideV")):
                line = own.get(side) or usual.get(side if edge else inside)
                if line:
                    sides[side] = line
            col = bisect_right(grid, left) - 1
            cells[td] = (first, last, col, max(1, bisect_right(grid, right) - 1 - col)), sides
        extras.share_edges(cells)
        for td, (_, sides) in cells.items():
            extras.set_edges(td, sides)

    def body(self):
        body = lxml_html.Element("body")
        if self.look_counts:
            body.set("style", max(self.look_counts, key=self.look_counts.get))
        quote = None
        for kind, el in self.blocks:
            if kind == "quote":
                if quote is None:
                    quote = lxml_html.Element("blockquote")
                    body.append(quote)
                quote.append(el)
                continue
            quote = None
            if kind in ("part", "mark"):
                self.parts.append((body[-1] if len(body) else None, el))
                continue
            if kind == "rule":
                add_rule(self.parts, body[-1] if len(body) else None, el)
                continue
            body.append(el)
        for number, paragraphs in self.notes:
            body.append(note_aside("docnote", number, [item[1] if isinstance(item, tuple) else item for item in paragraphs],
                                   self.end_notes.get(number), self.own_marks.get(number, "")))
        for a in body.iter("a"):  # the RTF reader's note links, renamed for this reader
            href = a.get("href") or ""
            if href.startswith("#rtfnote"):
                a.set("href", "#docnote" + href[len("#rtfnote"):])
        return body


BULLETS = {"\uf0b7": "•", "\uf0a7": "▪", "\uf0d8": "➢", "\uf0fc": "✓", "\uf076": "❖", "\uf06f": "◦",
           "\uf0a8": "◦", "\uf0e0": "➢", "\uf02d": "–", "o": "◦", "\u00b7": "•"}


def halves(text):
    """The text with each sign beyond the first 65,536, such as an emoji, as two characters: Word counts it as two, and all
    places in a .doc file are such counts."""
    return re.sub("[\U00010000-\U0010ffff]", lambda m: chr(0xD7C0 + (ord(m.group()) >> 10)) + chr(0xDC00 + (ord(m.group()) & 0x3FF)),
                  text)


def whole(text):
    """The text with such signs as one character again. A half without its other half becomes the sign for unknown letters."""
    if not re.search("[\ud800-\udfff]", text):
        return text
    return text.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace")


def list_number(number, nfc):
    """A list number written as Word's number format nfc asks: 1, I, i, A, a, 01."""
    if nfc in (1, 2):
        values = ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"),
                  (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"))
        n, out = max(1, min(number, 3999)), ""
        for value, letters in values:
            while n >= value:
                out, n = out + letters, n - value
        return out if nfc == 1 else out.lower()
    if nfc in (3, 4):
        n, out = max(1, number), ""
        while n:
            n, rest = divmod(n - 1, 26)
            out = chr(65 + rest) + out
        return out if nfc == 3 else out.lower()
    if nfc == 22:
        return f"{number:02d}"
    if nfc in (23, 255):
        return ""
    return str(number)


# Kinds of pictures, with the value that their record has when one check sum of 16 bytes stands before the picture, not two.
BLIP_TYPES = {0xF01A: 0x3D4, 0xF01B: 0x216, 0xF01D: 0x46A, 0xF02A: 0x46A, 0xF01E: 0x6E0, 0xF01F: 0x7A8, 0xF029: 0x6E4}
EMF_BLIP, WMF_BLIP, BITMAP_BLIP = 0xF01A, 0xF01B, 0xF01F


def find_blip(data, start, end, depth=0):
    """The bytes of the first picture in the OfficeArt records from start to end."""
    i = start
    while i + 8 <= end and depth < 10:
        ver_inst, rtype, length = struct.unpack_from("<HHI", data, i)
        body, i = i + 8, i + 8 + length
        if i > end:
            break
        if ver_inst & 0x0F == 0x0F:  # a container: look inside
            found = find_blip(data, body, i, depth + 1)
            if found is not None:
                return found
        elif rtype == 0xF007 and length > 36:  # a picture record (FBSE) with the picture inside it
            found = find_blip(data, body + 36 + data[body + 33], i, depth + 1)
            if found is not None:
                return found
        elif rtype in BLIP_TYPES:
            at = body + 16 + (16 if ver_inst >> 4 & 1 else 0)
            if rtype in (EMF_BLIP, WMF_BLIP):
                return metafile(data[at:i])
            found = data[at + 1:i]
            return fb2_pictures.bitmap(found) if rtype == BITMAP_BLIP else found
    return None


def metafile(data):
    """The bytes of the EMF or WMF file in a record: 34 bytes about it, then the file, usually packed."""
    if len(data) < 34:
        return None
    stored, packed = struct.unpack_from("<IB", data, 28)
    found = data[34:34 + stored]
    if packed == 0:
        try:
            found = zlib.decompressobj().decompress(found, MAX_PICTURE_SIZE)
        except zlib.error:
            return None
    return found


# Properties of a drawn shape: its text, its picture, whether it stands in the line, and flags such as "dividing line".
SHAPE_TEXT, SHAPE_PICTURE, PSEUDO_INLINE, GROUP_FLAGS = 0x80, 0x104, 0x53F, 0x3BF
ACROSS = 0x38F  # where a drawing stands across the page: 1 at the left, 2 in the middle, 3 at the right
GAIN, BLACK = 0x108, 0x109  # the contrast and the brightness of a picture
OVER, DOWN, UNDER = 0x390, 0x391, 0x392  # what that is measured from; the same two for its place down the page
FILL_KIND, FILL_PICTURE, PICTURE_FILL = 0x180, 0x186, 3  # a shape painted with a picture
TURNED = 0x04
HIDDEN = 0x20002  # in GROUP_FLAGS
TEXT_BOX = 202  # the kind of a shape that is only a frame around text
MAX_LINE = 90  # a shape without text or picture and no higher or wider than this is a line (twentieths of a point)


def shape_changes(shape):
    """What is done to the picture of the shape, as Pictures.placed takes it: the parts that are cut off, how far it is
    turned, how it is mirrored."""
    crop = tuple(signed(shape.get(name, 0)) / 65536 for name in (0x102, 0x100, 0x103, 0x101))
    return crop, signed(shape.get(TURNED, 0)) / 65536, shape.get("flip", (False, False))


def signed_short(value):
    """A margin may be negative, which says that headers do not move the text."""
    return value - 65536 if 32768 <= value < 65536 else value


def signed(value):
    return value - (1 << 32) if value >= 1 << 31 else value


DESCRIPTION = 0x381


def shapes(data, start, end, depth=0):
    """The properties of each shape in the OfficeArt records from start to end; "id" is its number, "kind" what it is, "said"
    its description, "room" (in a group) or "place" its left, top, right and bottom."""
    i = start
    while i + 8 <= end and depth < 10:
        ver_inst, rtype, length = struct.unpack_from("<HHI", data, i)
        body, i = i + 8, i + 8 + length
        if i > end:
            break
        fb2_cancel.check()
        if rtype == 0xF004:
            found = {}
            at = body
            while at + 8 <= i:
                inst, kind, size = struct.unpack_from("<HHI", data, at)
                at += 8
                if at + size > i:
                    break
                if kind == 0xF00A and size >= 4:
                    found["id"], found["kind"] = struct.unpack_from("<I", data, at)[0], inst >> 4
                    if size >= 8 and data[at + 4] & 0xC0:
                        found["flip"] = data[at + 4] & 0x40 > 0, data[at + 4] & 0x80 > 0
                elif kind in (0xF009, 0xF00F) and size >= 16:
                    found["room" if kind == 0xF009 else "place"] = struct.unpack_from("<4i", data, at)
                elif kind in (0xF00B, 0xF121, 0xF122):
                    count = min(inst >> 4, size // 6)
                    more = at + count * 6  # where the data of properties begin that are longer than a number
                    for k in range(count):
                        name, value = struct.unpack_from("<HI", data, at + k * 6)
                        found[name & 0x3FFF] = value
                        if name & 0x8000:
                            if name & 0x3FFF == DESCRIPTION and value <= at + size - more:
                                said = data[more:more + min(value, 4000)].decode("utf-16-le", "ignore")
                                found["said"] = extras.description(said.split("\0")[0])
                            more += value
                at += size
            yield found
        elif ver_inst & 0x0F == 0x0F:
            yield from shapes(data, body, i, depth + 1)


def drawings(doc, part=40, start=0):
    """{place of a drawing in the text: [its shapes]}, each shape as shapes() gives it, with its "size" (width, height) in
    points. A group of shapes is one drawing. part: 41 for the drawings in headers and footers, whose text begins at start."""
    places = doc.part(part)
    count = max(0, (len(places) - 4) // 30)
    if count > MAX_NOTES:
        return {}
    drawn = {}
    for group in drawn_shapes(doc.part(50)):
        drawn.setdefault(group[0].get("id"), group)
    found = {}
    for k in range(count):
        number, left, top, right, bottom = struct.unpack_from("<I4i", places, (count + 1) * 4 + k * 26)
        flags = struct.unpack_from("<H", places, (count + 1) * 4 + k * 26 + 20)[0]
        size = abs(right - left) / 20, abs(bottom - top) / 20
        group = drawn.pop(number, None) or [{"id": number}]
        room = group[0].get("room")
        for shape in group:
            shape["size"] = size
            if room and "place" in shape:  # a shape in a group is measured in the group's own units
                own = shape["place"]
                shape["size"] = tuple(round(size[n] * abs(own[n + 2] - own[n]) / (abs(room[n + 2] - room[n]) or 1), 2)
                                      for n in (0, 1))
        if len(group) == 1:  # where it stands: its left edge, what that is measured from, how the text goes round it
            group[0]["wrap"] = left / 20, flags >> 1 & 3, flags >> 5 & 15, flags >> 9 & 15
        group[0]["at"] = left / 20, top / 20, flags >> 1 & 3, flags >> 3 & 3
        group[0]["round"] = flags >> 5 & 15
        found[start + struct.unpack_from("<I", places, k * 4)[0]] = group
    return found


def drawn_shapes(art):
    """Each drawing of the document, as the list of its shapes; the first shape of a group is the group itself."""
    if len(art) < 8:
        return
    at = 8 + struct.unpack_from("<I", art, 4)[0]
    while at + 9 <= len(art):  # one byte, then the drawings of the text or of the page headers
        end = at + 9 + struct.unpack_from("<I", art, at + 5)[0]
        stop = min(end, len(art))
        for kind, start, last in records(art, at + 9, stop):
            for inner, first, after in records(art, start, last) if kind == 0xF003 else [(kind, start, last)]:
                group = list(shapes(art, first - 8, after))
                if inner in (0xF003, 0xF004) and group:
                    yield group
        at = end


def shape_trees(doc):
    """{number of a shape: the old_shapes.Shape} for each drawing of the document, with the shapes inside it."""
    art, found = doc.part(50), {}
    at = 8 + struct.unpack_from("<I", art, 4)[0] if len(art) >= 8 else len(art)
    while at + 9 <= len(art):
        end = at + 9 + struct.unpack_from("<I", art, at + 5)[0]
        for kind, start, last in records(art, at + 9, min(end, len(art))):
            for ground in old_shapes.tree(art, start - 8, last):
                for shape in ground.inside or ():
                    found.setdefault(shape.name, shape)
        at = end
    return found


def records(data, start, end):
    """(kind, start, end) of the contents of each OfficeArt record from start to end."""
    while start + 8 <= end:
        kind, length = struct.unpack_from("<HI", data, start + 2)
        if start + 8 + length > end:
            break
        yield kind, start + 8, start + 8 + length
        start += 8 + length


def picture_store(doc):
    """(start, end, place in the text's part of the file) of each picture that the drawings of the document show; start
    and end are places in the table stream, where small programs put the picture itself."""
    art, base = doc.part(50), doc.fclcb[50][0] if len(doc.fclcb) > 50 else 0
    found = []
    for kind, start, end in records(art, 0, min(len(art), 8 + struct.unpack_from("<I", art, 4)[0]) if len(art) >= 8 else 0):
        for inner, first, last in records(art, start, end) if kind == 0xF000 else ():
            if inner != 0xF001:
                continue
            for _, a, b in records(art, first, last):
                at = struct.unpack_from("<I", art, a + 28)[0] if b - a >= 36 else 0xFFFFFFFF
                found.append((base + a - 8, base + b, at))
    return found


def is_line(shape):
    """True for a shape that is only a straight dividing line, along or down the page."""
    thin = min(shape["size"]) * 20 <= MAX_LINE < max(shape["size"]) * 20
    return thin and not shape.get(SHAPE_TEXT) and not shape.get(SHAPE_PICTURE)


def is_rule(shape):
    """True for a line across the page, not down it or a short one."""
    return is_line(shape) and extras.is_rule(*shape["size"]) and shape.get(GROUP_FLAGS, 0) & HIDDEN != HIDDEN


def says_something(group):
    """True if something is missing without this drawing: it is not only lines and empty text boxes."""
    return not all("room" in shape or shape.get("kind") == TEXT_BOX or shape.get(GROUP_FLAGS, 0) & HIDDEN == HIDDEN
                   or is_line(shape) for shape in group)


def text_boxes(doc, drawn, names=None, heads=False):
    """({place of a drawing in the text: [(start, end)] of the text of the boxes in it}, [the same of boxes whose
    place is not known]). drawn: what drawings() gives. names gets the place of the text for the number of each shape.
    heads: the boxes in headers and footers."""
    texts, kind = doc.part(58 if heads else 56), "head txbx" if heads else "txbx"
    first = sum(doc.ccp[key] for key in ("text", "ftn", "hdd", "mcr", "atn", "edn", *["txbx"] * heads))
    count = (len(texts) - 4) // 26
    if doc.ccp[kind] <= 0 or count <= 0 or count > MAX_NOTES:
        return {}, []
    anchors = {shape["id"]: at for at, group in drawn.items() for shape in group if "id" in shape}
    found, others = {}, []
    end_of_all = min(first + doc.ccp[kind], len(doc.text))
    before = 0
    for k in range(count):
        start, end = struct.unpack_from("<2I", texts, k * 4)
        unused, shape = struct.unpack_from("<H4xI", texts, (count + 1) * 4 + k * 22 + 8)
        if start < before or end < start:
            break  # damaged: the boxes do not share text
        before = end
        box = first + start, min(first + end, end_of_all)
        if unused or box[1] <= box[0] or not doc.text[box[0]:box[1]].strip():
            continue
        if shape in anchors:
            found.setdefault(anchors[shape], []).append(box)
            if names is not None:
                names[shape] = box
        else:
            others.append((k, box))
    # A box that is not named with any shape: drawings that could hold it and boxes go in the same order.
    free = sorted(at for at in set(anchors.values()) - set(found) if not all(
        is_line(shape) or shape.get(SHAPE_PICTURE) for shape in drawn[at]))
    for (_, box), at in zip(others, free if len(free) == 1 else free[:len(others)]):
        found[at] = [box]
    if len(free) == 1 and len(others) > 1:
        found[free[0]] = [box for _, box in others]
        return found, []
    return found, [box for _, box in others[len(free):]]


def doc_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the old Word document src (.doc)."""
    if data is not None:
        raw = data.read(MAX_DOC_SIZE + 1)
    else:
        if Path(src).stat().st_size > MAX_DOC_SIZE:
            raise DocumentError(f"{src} is too large to convert")
        raw = Path(src).read_bytes()
    if len(raw) > MAX_DOC_SIZE:
        raise DocumentError(f"{src} is too large to convert")
    if raw[:5] == b"{\\rtf":
        from rtf_to_fb2 import rtf_book  # an RTF file named .doc, as some programs save them
        return rtf_book(src, version, labels, data=io.BytesIO(raw))
    if raw[:4] == b"PK\x03\x04":
        raise DocumentError(f"{src} is a new Word document (.docx) with the wrong name. Rename it to .docx "
                            f"and convert it again.")
    def read():
        doc = Document(src, raw)
        pictures = Pictures()
        builder = Builder(doc, pictures, ElementBudget(src))
        builder.run()
        if builder.index is not None:
            word_index.link_lines(builder.index_lines, builder.index, "#{}".format)
        return builder.body(), doc, pictures, builder

    try:
        body, doc, pictures, builder = extras.readings(read)
        settle_code(body)
        meta = doc.metadata()
    except (struct.error, IndexError, ValueError) as exc:
        raise DocumentError(f"{src} is not a valid Word document: it is damaged ({exc}).") from exc
    info = {"title": meta.get("title", ""),
            "authors": [a.strip() for a in re.split(r"[;,]", meta.get("author", "")) if a.strip()],
            "description": "" if meta.get("comments") == "generated by python-docx" else meta.get("comments", ""),
            "subjects": [k.strip() for k in re.split(r"[;,]", meta.get("keywords", "")) if k.strip()][:20],
            "language": max(builder.lang_counts, key=builder.lang_counts.get) if builder.lang_counts else ""}
    leading = list(itertools.takewhile(lambda el: el.tag == "p" and len(el) and all(
        c.tag == "img" and not c.get(BESIDE) for c in el), body))
    more = leading[1:] if len(body) > len(leading) and body[len(leading)].tag == "h1" else []
    for el in more:  # the first picture before a title may be the cover; the others are put back after the title
        body.remove(el)
    first = next((el for el in body if isinstance(el.tag, str)), None)
    if first is not None and first.tag == "h1" and "book-title" in (first.get("class") or ""):
        nxt = first.getnext()
        if nxt is not None and nxt.tag == "p" and "center" in (nxt.get("style") or "") and \
                looks_like_names(" ".join(nxt.text_content().split())):
            if not info["authors"]:
                info["authors"] = split_names(" ".join(nxt.text_content().split()))
            if not extras.keeping():
                body.remove(nxt)
    if len(doc.part(31)) > 5 and doc.part(31)[5] & 0x10:  # words are divided at the ends of lines
        extras.tell(extras.HYPHENS)
    tidy(body, info, pictures, Path(src).stem, office=True)
    at = 1 if leading and len(body) and body[0] is leading[0] else 0
    body[at:at] = more
    draw_lines(builder.rules, builder.parts, body)
    for el in body.iter("h1"):
        el.attrib.pop("class", None)
    if not body.text_content().strip() and not pictures.files and not pictures.extras.has_words():
        raise DocumentError(f"{src} has no text to convert.")
    pictures.other += builder.other_pictures
    comments = max(0, (len(doc.part(4)) - 4) // 34)  # a place and 30 bytes for each
    if extras.holds("comments"):
        pictures.extras.skipped = max(0, comments - extras.MAX_COMMENTS)
    else:
        pictures.comments = comments
    warnings = [extras.TOO_MANY_HEADS] * builder.too_many_heads
    if "Macros" in doc.ole.folders:  # where Word keeps them; they are never read or run
        warnings.append(MACROS_MESSAGE)
    if builder.floating:
        warnings.append(f"{builder.floating} drawing(s) made in Word cannot be converted, so they were left out.")
    pictures.office = "sum"
    root, more = page_book(src, body, info, pictures, version, labels, "Word document")
    return root, warnings + more
