"""Lists, tables and program code of Markdown texts as GitHub, editors and chat programs write them, for the Markdown library.

The library finds an inner list only when it is indented by four spaces, a list or a table only after an empty line, and
code between two lines of ``` only at the left edge. CommonMark, which nearly all programs follow, lets the inner parts of a
list item begin where its text begins (two or three spaces), and needs no empty lines there. for_library() writes such
a text anew in the way the library reads it; nothing but the blank space and the marks of the items changes.
"""
import re

import fb2_cancel
import tex_math

EMPTY = "\u200b"  # the text of an item without text, which the library would take for a line under a heading
MAX_DEPTH = 12  # lists and quotes inside one another; what is deeper stays as it is written
ITEM = re.compile(r"( {0,3})([-+*]|\d{1,9}[.)])( +(?=\S)|\s*$)")
RULE = re.compile(r" {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$")
FENCE = re.compile(r" {0,3}(`{3,}(?=[^`]*$)|~{3,})")
QUOTE = re.compile(r" {0,3}> ?")
HEADING = re.compile(r" {0,3}#{1,6}(?:\s|$)")
RAW = re.compile(r" {0,3}<(pre|script|style|textarea)\b| {0,3}(<!--)", re.I)
HTML = re.compile(r" {0,3}</?(?:address|article|aside|blockquote|body|center|details|dialog|dd|div|dl|dt|fieldset|figcaption|"
                  r"figure|footer|form|h[1-6]|head|header|hr|html|li|main|nav|ol|p|section|summary|table|tbody|td|tfoot|th|"
                  r"thead|title|tr|ul)(?:\s|/?>|$)", re.I)


MAX_LINES = 200  # of one formula
CODE = "\ufdd0"  # around the number of a piece of code, on a line of its own; no text can use this sign
PLACE = re.compile(f"{CODE}([0-9]{{1,9}}){CODE}")


class Formula(str):
    """The MathML of a formula, among the pieces of code."""


def take_formulas(text, codes):
    """text with a mark for every formula between two $ signs, which goes among the codes; the text of code spans is no part of
    it. What is no formula, such as a price, stays."""
    def put(made, m):
        if made is None:
            return m.group()
        codes.append(Formula(made))
        return f"{CODE}{len(codes) - 1}{CODE}"
    if "$" not in text:
        return text
    text = tex_math.DISPLAY.sub(lambda m: put(tex_math.block(m.group(1)), m), text)
    return tex_math.INLINE.sub(lambda m: put(tex_math.inline(m.group(1)), m), text)


def for_library(text):
    """(the Markdown text with its lists and tables as the Markdown library reads them, the pieces of code taken out of it)"""
    codes = []
    return "\n".join(blocks(text.replace(CODE, "").split("\n"), 0, codes)), codes


def flat(line):
    """The line with spaces for the tabs before its text and after the mark of a list item."""
    if "\t" not in line:
        return line
    m = re.match(r"[ \t]*(?:(?:[-+*>]|\d{1,9}[.)])[ \t]+)?", line)
    return m.group().expandtabs(4) + line[m.end():]


def indent(line):
    return len(line) - len(line.lstrip(" "))


def item_of(line, after_text=False):
    """The match of ITEM if a list item begins in this line. After a line of text, only one that has text itself, and of
    the numbers only 1, begins a list: "It was in\\n1986. A year later" is no list."""
    m = ITEM.match(line)
    if not m or RULE.match(line):
        return None
    if after_text and (not line[m.end():].strip() or m.group(2)[:-1] not in ("", "1")):
        return None
    return m


def begins(line):
    """Whether a part of its own begins in this line, which therefore does not go on with the text above it."""
    return bool(ITEM.match(line) or RULE.match(line) or FENCE.match(line) or QUOTE.match(line) or HEADING.match(line)
                or HTML.match(line) or RAW.match(line))


def fence_end(lines, at, fence):
    """The number of the line that closes the code whose opening mark is fence, or None."""
    close = re.compile(r" {0,3}%s{%d,}[ \t]*$" % (re.escape(fence[0]), len(fence)))
    for n in range(at, len(lines)):
        if close.match(lines[n]):
            return n
    return None


def blocks(lines, depth, codes):
    """The lines of a text, a list item or a quote, written for the library."""
    out = []
    text = False  # the line before is ordinary text, which the next line may go on
    unclosed = set()  # marks of code and HTML that are not closed in the rest of the text

    def part():
        """An empty line before a part that needs one."""
        if out and out[-1].strip():
            out.append("")
    at = 0
    while at < len(lines):
        fb2_cancel.check()
        line = flat(lines[at])
        if not line.strip():
            out.append("")
            text = False
            at += 1
            continue
        fence = FENCE.match(line)
        if fence and fence.group(1) not in unclosed:
            end = fence_end(lines, at + 1, fence.group(1))
            if end is None:
                unclosed.add(fence.group(1))
            else:
                left = indent(line)
                code = [row[min(left, indent(row)):] for row in lines[at + 1:end]]
                part()
                out.extend([f"{CODE}{len(codes)}{CODE}", ""])
                codes.append("\n".join(code))
                text = False
                at = end + 1
                continue
        if line.lstrip(" ").startswith("$$") and "$$" not in unclosed:
            end = next((n for n in range(at, min(at + MAX_LINES, len(lines))) if not lines[n].strip() or lines[n].rstrip().endswith("$$")
                        and (n > at or len(line.strip()) > 4)), None)
            whole = "\n".join(lines[at:end + 1]).strip() if end is not None and lines[end].strip() else ""
            made = tex_math.block(whole[2:-2]) if "$$" not in whole[2:-2] and whole else None
            if made is not None:
                part()
                out.extend([f"{CODE}{len(codes)}{CODE}", ""])
                codes.append(Formula(made))
                text = False
                at = end + 1
                continue
        raw = RAW.match(line)
        if raw and (raw.group(1) or "<!--").lower() not in unclosed:
            close = "-->" if raw.group(2) else f"</{raw.group(1).lower()}"
            end = next((n for n in range(at, len(lines)) if close in lines[n].lower()), None)
            if end is not None:
                out.extend(lines[at:end + 1])
                text = False
                at = end + 1
                continue
            unclosed.add((raw.group(1) or "<!--").lower())
        if HTML.match(line) and not text:
            while at < len(lines) and lines[at].strip():
                out.append(lines[at])
                at += 1
            continue
        if depth < MAX_DEPTH:
            if QUOTE.match(line):
                at, inner = quote(lines, at)
                out.extend(("> " + row).rstrip(" ") if not row.strip() else "> " + row for row in blocks(inner, depth + 1, codes))
                text = False
                if at < len(lines) and lines[at].strip():
                    out.append("")
                continue
            if item_of(line, text):
                part()
                at = write_list(lines, at, depth, codes, out)
                text = False
                if at < len(lines) and lines[at].strip():
                    part()
                continue
        if text and at + 1 < len(lines) and "|" in line and under_heads(lines[at + 1]) \
                and columns(line) == columns(lines[at + 1]):
            part()
        # "see\n#12" is no heading, though the library would take it for one
        out.append("\\" + line.lstrip(" ") if text and re.match(r" {0,3}#+[^#\s]", line) else lines[at])
        text = not (HEADING.match(line) or RULE.match(line)) and (text or indent(line) < 4)
        at += 1
    return out


def under_heads(row):
    """Whether this line, such as |---|:-:|, stands under the heads of a table."""
    return "|" in row and all(re.fullmatch(":?-+:?", cell.strip()) for cell in
                              row.strip().removeprefix("|").removesuffix("|").split("|"))


def columns(row):
    row = re.sub(r"\\.|`[^`]*`", "", row).strip()
    return row.removeprefix("|").removesuffix("|").count("|")


def quote(lines, at):
    """(number of the first line after the quote that begins in the line at, its lines without their marks)"""
    inner = []
    while at < len(lines):
        line = flat(lines[at])
        m = QUOTE.match(line)
        if m:
            inner.append(line[m.end():])
        elif not line.strip() or begins(line) or not inner[-1].strip():
            break
        else:  # the text of the quote goes on without the mark
            inner.append(line.strip(" ") if not line.endswith("  ") else line.lstrip(" "))
        at += 1
    return at, inner


def write_list(lines, at, depth, codes, out):
    """Write the list that begins in the line at into out; returns the number of the first line after it."""
    before = None  # whether the last item had a number
    parts = False  # the last item had more in it than one paragraph
    while at < len(lines):
        line = flat(lines[at])
        m = item_of(line)
        if not m:
            break
        numbered = m.group(2)[-1] in ".)"
        if before is not None and (numbered != before or parts) and out[-1].strip():
            out.append("")
        before = numbered
        at, inner, gap = item(lines, at, line, m, numbered)
        inner = blocks(inner, depth + 1, codes)
        while inner and not inner[-1].strip():
            inner.pop()
        mark = m.group(2)[:-1] + "." if numbered else m.group(2)
        out.append(f"{mark} {inner[0] if inner else EMPTY}")
        out.extend("    " + row if row.strip() else "" for row in inner[1:])
        out.extend([""] * gap)
        parts = "" in inner
    return at


def item(lines, at, line, m, numbered):
    """(number of the first line after the list item that begins in the line at, its lines without their indent, whether
    empty lines follow it). m: its match of ITEM."""
    room = len(m.group(3))
    empty = not line[m.end():].strip()
    left = len(m.group(1)) + len(m.group(2))
    left += 1 if empty or room > 4 else room  # where the text of the item begins
    inner = [] if empty else [line[left:]]
    fence = None  # the mark of code that is open
    blank = 0
    at += 1
    while at < len(lines):
        row = flat(lines[at])
        if not row.strip():
            blank += 1
            at += 1
            continue
        if empty and blank and not inner:  # nothing belongs to an item without text after an empty line
            break
        inside = indent(row)
        mark = ITEM.match(row[len(m.group(1)):]) if inside >= len(m.group(1)) + 2 else None
        if inside >= left:
            row = (lines[at] if "\t" not in lines[at][:left] else row)[left:]
        elif fence is None and mark and (mark.group(2)[-1] in ".)") != numbered and not RULE.match(row):
            row = row.lstrip(" ")  # "1. one" and under it "  - inner", with a space less than it should have
        elif fence is None and not blank and inner and not begins(row):
            row = row.lstrip(" ")  # the text of the item goes on at the left edge
        else:
            break
        inner.extend([""] * blank)
        blank = 0
        inner.append(row)
        found = re.match(r"\s*(?:(?:[-+*>]|\d{1,9}[.)])\s+)*(`{3,}(?=[^`]*$)|~{3,})", row)
        if fence is None:
            fence = found.group(1) if found else None
        elif found and found.group(1).startswith(fence) and not row[found.end():].strip():
            fence = None
        at += 1
    return at, inner, bool(blank)
