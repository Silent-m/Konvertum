"""How a text file reads in an encoding: its first lines, shown in Settings before the file is converted."""
import codecs
import html
import re

import fb2_encoding
from fb2_to_docx import MAX_DECLARATION, XML_DECLARATION, document_data, kind_of, read_fb2, saved_as_utf8
from html_to_fb2 import CONTROL, by_own_encoding, guess, read_document

BOMS = ((codecs.BOM_UTF8, "utf-8-sig"), (codecs.BOM_UTF16_LE, "utf-16"), (codecs.BOM_UTF16_BE, "utf-16"))
LINES = 60  # shown from the start of the text, and again from the first letters beyond ASCII if these come later
LENGTH = 400  # letters shown of each line
LETTERS = 400_000  # of the text that are looked through for lines to show
BEYOND_ASCII = re.compile(r"[^\x00-\x7f]")


def can_show(path):
    """True for a file whose encoding can be chosen: a text, Markdown or FB2 file or a web page."""
    try:
        return path.is_file() and kind_of(path) in (None, "txt", "md", "html")
    except Exception:  # a damaged archive; the conversion says what is wrong with it
        return False


class TextFile:
    """The bytes of a file, read once, so that one encoding after another can be tried."""

    def __init__(self, path):
        self.kind = kind_of(path)
        self.raw = read_fb2(path) if self.kind is None else read_document(path, document_data(path))
        self.mark = next((codec for mark, codec in BOMS if self.raw.startswith(mark)), None)
        self.found = None  # (encoding, whether it is certain), once found automatically

    def automatic(self):
        """(encoding, whether it is certain) as the conversion finds it."""
        if self.found is None:
            self.found = self.stated() or guess(self.raw)
        return self.found

    def stated(self):
        """The encoding that a web page or a book names, if the file can be read in it."""
        if self.kind == "html":
            codec = by_own_encoding(self.raw)[1]
            return (codec, True) if codec else None
        if self.kind is not None:
            return None
        named = XML_DECLARATION.match(self.raw, 0, MAX_DECLARATION)
        named = named.group(1).decode("ascii") if named else "utf-8"
        for codec in ("utf-8" if saved_as_utf8(self.raw, named) else named, "utf-8"):
            try:
                if fb2_encoding.is_for_books(codec):
                    self.raw.decode(codec)
                    return codec, True
            except (LookupError, UnicodeDecodeError):
                pass
        return None

    def look(self, chosen=""):
        """(the lines to show, notes) with the encoding chosen in Settings, "" for the automatic one. The notes are
        [(text, its values)], ready to be translated."""
        if self.mark:
            codec = self.mark
            notes = [("The file starts with a byte order mark, so it is always read as {encoding}.",
                      {"encoding": fb2_encoding.name(codec)})]
        elif chosen:
            codec, notes = fb2_encoding.CODECS.get(chosen, chosen), []
        else:
            codec, sure = self.automatic()
            notes = [("Encoding found automatically: {encoding}." if sure else
                      "Encoding found automatically: {encoding}, but this is not certain.",
                      {"encoding": fb2_encoding.name(codec)})]
        text, lost = fb2_encoding.decode(self.raw, codec)
        if lost:
            notes.append(("Characters that cannot be read in this encoding: {count}. They are shown as \ufffd.",
                          {"count": lost}))
        return self.lines(text.lstrip("\ufeff")), notes

    def lines(self, text):
        if self.kind in (None, "html"):
            text = without_tags(text)
        lines = [CONTROL.sub("", line).replace("\x00", "")[:LENGTH]
                 for line in re.split(r"\r\n|\r|\n", text[:LETTERS].strip("\r\n"))]
        shown = lines[:LINES]
        if not any(map(BEYOND_ASCII.search, shown)):  # in plain English letters all encodings look the same
            place = next((n for n, line in enumerate(lines) if BEYOND_ASCII.search(line)), None)
            if place is not None:
                shown += ["…"] * (place > LINES) + lines[max(place, LINES):place + LINES]
        return "\n".join(shown)


def without_tags(text):
    """The text of a book or web page without its marks, roughly: it is only looked at."""
    body = re.search(r"<body\b[^>]*>", text, re.I)
    text = text[body.end() if body else 0:][:2 * LETTERS]
    text = re.sub(r"(?is)<(script|style)\b.*?(?:</\1\s*>|$)", "", text)
    text = re.sub(r"\s*\n\s*", " ", text)
    text = re.sub(r"(?i)</(?:p|v|subtitle|div|h[1-6]|li|tr|text-author)\s*>|<br\b[^>]*>", "\n", text)
    text = html.unescape(re.sub(r"<[^<>]*>", "", text))
    return re.sub(r"\n[ \t]*(?:\n[ \t]*)+", "\n\n", re.sub(r"(?m)^[ \t]+", "", text)).strip()
