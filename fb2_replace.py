"""The user's own replacements in the text of a book: "find this, write that".

They are made in paragraphs, headings, verse, tables, notes, comments, headers and footers, and in the book's title,
also where a part of the text is bold or a link. A paragraph that is empty afterwards is taken out.

The texts to find can be regular expressions. An unlucky one can take hours on an ordinary paragraph, and Python cannot
stop it, so they are used by a second copy of this program (as for PDF files, see pdf_process), which Cancel or a time
limit ends. The two exchange job.json and result.json in a temporary folder."""
import itertools
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
from pathlib import Path

import fb2_cancel
import fb2_rules
from book_extras import CELL, FIELD, LINE, MATH, PAR, TABLE

MODE = "--replace"  # how this program is told to be the second copy
LONGEST, PER_MILLION = 60, 30  # seconds for all patterns: at least, and for every million letters of the book
MAX_ROWS = 200
MAX_LENGTH = 1000  # letters of a text to find or to write
MAX_ADDED = 10_000_000  # letters that all replacements together may add to a book: some ten long novels
TOO_LONG = ("The replacements would make the text far too long. Check in Settings that they do not write a long text for "
            "something that is found very often.")
MADE = re.compile(r"Replacements made: (\d+)\.")
NOT_IN_BOOKS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ud800-\udfff]")  # no book may hold them
FLAGS = re.compile(r"(?:\(\?[aiLmsux]+\))*")


class ReplaceError(Exception):
    pass


# ---------- finding ----------
def finder(find, rules):
    """The compiled pattern for the text find."""
    if rules.patterns:
        pattern = find
    else:  # an ordinary space also finds a non-breaking one
        pattern = r"[^\S\n]+".join(re.escape(word) for word in re.split(r"\s+", find))
    if rules.whole_words:
        flags = FLAGS.match(pattern).group()  # such as (?i), which may only stand at the very start
        pattern = rf"{flags}(?<!\w)(?:{pattern[len(flags):]})(?!\w)"
    return re.compile(pattern, re.I if rules.ignore_case else 0)


def wrong_row(rules):
    """The number of the first replacement, from 1, whose regular expression has a mistake; None if there is none."""
    for number, (find, new) in enumerate(rules.replacements, 1):
        try:
            pattern = finder(find, rules)
            if rules.patterns:
                pattern.sub(new, "")  # which also looks at the references in the new text, such as \1
        except (re.error, IndexError, OverflowError, RecursionError):
            return number
    return None


def changes_in(texts, find, new, rules, room):
    """({number of the text: [(start, end, new text)]} for one replacement, how many letters it adds), or a ReplaceError
    if these are more than room."""
    pattern, found, added = finder(find, rules), {}, 0
    for number, text in enumerate(texts):
        if number % 200 == 0:
            fb2_cancel.check()
        here = []
        for m in pattern.finditer(text):
            start, end = m.span()
            put = NOT_IN_BOOKS.sub("", m.expand(new) if rules.patterns else new)
            if text[start:end] != put:
                here.append((start, end, put))
                added += len(put) - (end - start)
                if added > room:
                    raise ReplaceError(TOO_LONG)
        if here:
            found[number] = here
    return found, added


def changed_text(text, found):
    parts, at = [], 0
    for start, end, new in found:
        parts += [text[at:start], new]
        at = end
    return "".join(parts) + text[at:]


def all_changes(texts, rules):
    """The changes for every replacement in turn; each finds what the ones before it have written."""
    room = MAX_ADDED
    for find, new in rules.replacements:
        found, added = changes_in(texts, find, new, rules, room)
        room -= added
        for number, here in found.items():
            texts[number] = changed_text(texts[number], here)
        yield found


# ---------- in the second copy ----------
def asked(args):
    """True if this program was started as the second copy, with the arguments args."""
    return len(args) == 2 and args[0] == MODE


def work(folder):
    import pdf_process
    folder = Path(folder)
    job = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    pdf_process.limit_memory()
    threading.Thread(target=pdf_process.end_with, args=(job["parent"],), daemon=True).start()
    try:
        steps = list(all_changes(job["texts"], fb2_rules.Rules(
            replacements=tuple(map(tuple, job["replacements"])), ignore_case=job["ignore_case"],
            whole_words=job["whole_words"], patterns=True)))
    except ReplaceError as exc:
        steps = str(exc)
    unfinished = folder / "result.part"
    unfinished.write_text(json.dumps(steps), encoding="utf-8")
    unfinished.replace(folder / "result.json")


def command(folder):
    if getattr(sys, "frozen", False):
        return [sys.executable, MODE, str(folder)]
    return [sys.executable, str(Path(__file__).resolve()), MODE, str(folder)]


def changes_apart(texts, rules, run):
    """all_changes, made by a second copy of this program. run(command, env, timeout) runs it."""
    with tempfile.TemporaryDirectory(prefix="konvertum-replace-", ignore_cleanup_errors=True) as folder:
        folder = Path(folder)
        (folder / "job.json").write_text(json.dumps({
            "texts": texts, "replacements": rules.replacements, "ignore_case": rules.ignore_case,
            "whole_words": rules.whole_words, "parent": os.getpid()}), encoding="utf-8")
        try:
            run(command(folder), None, LONGEST + PER_MILLION * sum(map(len, texts)) / 1e6)
        except subprocess.TimeoutExpired:
            raise ReplaceError("The regular expressions for the replacements take too long in this book. Make them "
                               "simpler, or turn them off in Settings.") from None
        try:
            steps = json.loads((folder / "result.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            raise ReplaceError("The replacements could not be made: the regular expressions failed or need too much "
                               "memory.") from None
    if isinstance(steps, str):
        raise ReplaceError(steps)
    return [{int(number): here for number, here in found.items()} for found in steps]


# ---------- in the book ----------
BLOCKS = {"p", "v", "subtitle", "text-author", "td", "th", "book-title"}
HOLDERS = {"title", "epigraph", "cite", "poem", "stanza", "annotation"}  # go when nothing is left in them
INLINE = {"strong", "emphasis", "style", "a", "strikethrough", "sub", "sup", "code"}


def name_of(el):
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def runs_of(block):
    """The texts of a paragraph as lists of (element, "text" or "tail"). A picture, a formula, the number of a note
    or of a page stands between two lists: it is not changed, and nothing is found across it."""
    runs = [[]]

    def walk(el, top=False):
        if not top and (not isinstance(el.tag, str) or el.tag in (MATH, FIELD) or name_of(el) == "image"
                        or name_of(el) == "a" and el.get("type") == "note"):
            runs.append([])
        else:
            if el.tag in (PAR, TABLE, CELL, LINE):  # another paragraph of a table cell
                runs.append([])
            runs[-1].append((el, "text"))
            for child in el:
                walk(child)
            if el.tag == TABLE:
                runs.append([])
        if not top:
            runs[-1].append((el, "tail"))
    walk(block, top=True)
    return [run for run in runs if any(getattr(el, side) for el, side in run)]


def change_run(run, found):
    """Write the changes [(start, end, new text)], counted in the whole text of run, into its elements. The new text
    goes where the change starts; a change may go on into the next elements."""
    texts = [getattr(el, side) or "" for el, side in run]
    changed = [[] for _ in texts]  # the parts of each new text
    ends = list(itertools.accumulate(map(len, texts)))
    place = at = 0  # the text and the place in the whole up to which all is done

    def keep(until):
        nonlocal place, at
        while at < until:
            stop = min(until, ends[place])
            begin = ends[place] - len(texts[place])
            changed[place].append(texts[place][at - begin:stop - begin])
            at = stop
            if at == ends[place]:
                place += 1

    for start, end, new in sorted(found):
        keep(start)
        changed[min(place, len(texts) - 1)].append(new)
        at = end
        while place < len(texts) and ends[place] <= at:
            place += 1
    keep(ends[-1])
    for (el, side), text in zip(run, ("".join(parts) for parts in changed)):
        setattr(el, side, text)


def replace_in(root, run):
    """Make the replacements of the rules that apply now in the book, and return how many were made; None if there
    are no replacements. run runs another program and can be cancelled (fb2_to_docx.run_stoppable)."""
    rules = fb2_rules.now()
    if not rules.replacements:
        return None
    blocks = []

    def look(el, notes=False):
        """notes: el is in a part of the book with notes. The number over a note stays like the one in the text."""
        if name_of(el) in BLOCKS or el.tag == LINE:
            blocks.append(el)
        elif not (notes and name_of(el) == "title" and not any(map(str.isalpha, "".join(el.itertext())))):
            for child in el:
                if isinstance(child.tag, str):
                    look(child, notes or name_of(el) == "body" and bool(el.get("name")))
    look(root)
    runs = [(block, texts) for block in blocks for texts in runs_of(block)]
    texts = ["".join(getattr(el, side) or "" for el, side in run) for _, run in runs]
    titles = [(block, [(el, side, getattr(el, side)) for el, side in run])
              for block, run in runs if name_of(block) == "book-title"]
    steps = changes_apart(texts, rules, run) if rules.patterns else all_changes(texts, rules)
    count, touched = 0, {}  # touched: the changed paragraphs, by their id()
    for found in steps:
        for number, here in found.items():
            block, places = runs[number]
            change_run(places, [tuple(change) for change in here])
            touched[id(block)] = block
            count += len(here)
    for block, places in titles:  # a book keeps its title
        if not "".join(block.itertext()).strip():
            for el, side, text in places:
                setattr(el, side, text)
    if touched:
        parents = {child: parent for parent in root.iter() for child in parent}
        for block in touched.values():
            take_out_empty(block, parents)
    return count


def is_empty(el):
    """True if nothing is left in el that shows or that a link could lead to."""
    return not "".join(el.itertext()).strip() and not any(
        el is not part and name_of(part) in ("image", "empty-line", "table") or part.tag == MATH or part.get("id")
        for part in el.iter() if isinstance(part.tag, str))


def take_out(el, parents):
    """Take el out of the book; the text after it stays. False if it is no longer there."""
    parent = parents[el]
    if not any(child is el for child in parent):  # it went with a heading or quote that held nothing else
        return False
    place = list(parent).index(el)
    if el.tail:
        if place:
            parent[place - 1].tail = (parent[place - 1].tail or "") + el.tail
        else:
            parent.text = (parent.text or "") + el.tail
        el.tail = None
    parent.remove(el)
    return True


def take_out_empty(block, parents):
    """After its text was changed: take out a paragraph that has become empty, with a heading or quote that held nothing
    else, or the empty bold parts and links inside one that has not. parents: each element's parent."""
    if name_of(block) in ("td", "th", "book-title") or block.tag == LINE or not is_empty(block):
        for el in reversed(list(block.iter())):  # what is inside comes first
            if el is not block and name_of(el) in INLINE and not el.text and not len(el) and not el.get("id"):
                take_out(el, parents)
        return
    while True:
        parent = parents[block]
        if not take_out(block, parents) or name_of(parent) not in HOLDERS or not is_empty(parent):
            return
        block = parent


def taken_from(report):
    """(number of replacements or None, the other notes) from the notes about a converted file."""
    counts = [MADE.fullmatch(note) for note in report or ()]
    made = [int(found.group(1)) for found in counts if found]
    return sum(made) if made else None, [note for note, found in zip(report or (), counts) if not found]


if __name__ == "__main__" and asked(sys.argv[1:]):
    work(sys.argv[2])
