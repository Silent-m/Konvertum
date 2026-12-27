"""Opening zip archives from untrusted files (DOCX, EPUB, ODT, CBZ and zipped books) safely.

Python's zipfile reads the archive's whole table of contents (its "central directory") into memory
as soon as the archive is opened, before any size check of the files inside can run. A small archive
can list millions of empty files, which then take gigabytes of memory. So the table of contents is
measured first, from the record at the end of the archive, and an archive whose table of contents is
too large is refused before zipfile reads it. A file inside that unpacks to far more than it takes in the
archive is refused before it is unpacked.

The amount of markup in a book is limited too: every element of a page takes memory when it is read
and again when it is written, so a page made of millions of tiny paragraphs is refused before it is read.
"""
import re
import struct
import zipfile

MAX_ZIP_ENTRIES = 100_000  # files listed in one archive: a large collection of FB2 books still fits
MAX_ZIP_DIRECTORY = 16 * 1024 * 1024  # bytes of the table of contents (about 50 to 150 bytes a file)
END_RECORD = b"PK\x05\x06"
ZIP64_LOCATOR = b"PK\x06\x07"
ZIP64_END_RECORD = b"PK\x06\x06"
MAX_RATIO = 200  # unpacked size over packed size of one file inside: ordinary books stay far below
RATIO_FROM = 1024 * 1024  # files smaller than this unpacked are never refused for their ratio
MAX_ELEMENTS = 1_000_000  # elements (paragraphs, words in italics, ...) in one book: about 70 times a long novel
MAX_ALL_ATTRIBUTES = 3 * MAX_ELEMENTS  # attributes of all tags of a web page together
MAX_ATTRIBUTES = 1000  # attributes of one tag of a web page: real pages have a few dozen at most
MAX_REPEATED_PICTURES = 512 * 1024 * 1024  # bytes of pictures written once more into the same result
OFFICE_MARKS = 10  # markup signs per element of the book in Word and OpenDocument files, which describe each paragraph in detail


class ZipTooLarge(zipfile.BadZipFile):
    """The archive lists too many files, or holds a file that unpacks to far too much, to be opened safely."""


class TooManyElements(Exception):
    """A book has more elements than can be converted safely."""


class RepeatedPictures(Exception):
    """The same pictures stand so often in a book that the result would fill the disk."""


class PictureCopies:
    """Counts the pictures written into a result that holds a picture again at each of its places (RTF and HTML)."""

    def __init__(self, kind):
        self.kind, self.seen, self.repeated = kind, set(), 0

    def add(self, name, size):
        if name in self.seen:
            self.repeated += size
            if self.repeated > MAX_REPEATED_PICTURES:
                raise RepeatedPictures(f"The book shows the same pictures so many times that the {self.kind} file would become "
                                       "far too large. Choose another format, such as DOCX or EPUB.")
        self.seen.add(name)


def directory_size(fp):
    """(number of files, bytes of the table of contents) as the archive's end records state them, or
    None if there is no end record (then zipfile itself reports the archive as damaged). An archive
    can hold more than one record that looks like an end record (one inside its comment, say), and
    versions of Python look for them in slightly different ways; so every record that zipfile could
    take is measured, and the largest numbers count."""
    fp.seek(0, 2)
    size = fp.tell()
    tail_len = min(size, 22 + 65535)  # the end record, followed by a comment of at most 65535 bytes
    start = size - tail_len
    fp.seek(start)
    tail = fp.read(tail_len)
    places = set()
    if tail[-22:-18] == END_RECORD and tail[-2:] == b"\0\0":  # no comment: the record ends the file
        places.add(len(tail) - 22)
    last = tail.rfind(END_RECORD, 0, len(tail) - 18)  # the last record that fits, as zipfile searches
    if last >= 0:
        places.add(last)
    if not places:
        return None
    entries = directory = 0
    for pos in places:
        sizes = [struct.unpack("<HI", tail[pos + 10:pos + 16])] + large_archive_sizes(fp, start + pos)
        entries = max([entries] + [n for n, _ in sizes])
        directory = max([directory] + [d for _, d in sizes])
    return entries, directory


def large_archive_sizes(fp, end_at):
    """The (number of files, bytes of the table of contents) of the records of a large (ZIP64) archive
    that belong to the end record at end_at: where its locator points, and just before the locator."""
    locator_at = end_at - 20
    if locator_at < 0:
        return []
    fp.seek(locator_at)
    locator = fp.read(20)
    if locator[:4] != ZIP64_LOCATOR:
        return []
    (offset,) = struct.unpack("<Q", locator[8:16])
    sizes = []
    for at in {offset, locator_at - 56}:
        if 0 <= at <= locator_at - 56:
            fp.seek(at)
            record = fp.read(56)
            if len(record) == 56 and record[:4] == ZIP64_END_RECORD:
                sizes.append(struct.unpack("<QQ", record[32:48]))
    return sizes


def check_zip(source, name=None):
    """Raise ZipTooLarge if the archive source (a path or a file object) lists too many files."""
    if hasattr(source, "seek"):
        start = source.tell()
        try:
            found = directory_size(source)
        finally:
            source.seek(start)
    else:
        with open(source, "rb") as fp:
            found = directory_size(fp)
    if found is None:
        return
    entries, directory = found
    if entries > MAX_ZIP_ENTRIES or directory > MAX_ZIP_DIRECTORY:
        label = name or (source if not hasattr(source, "seek") else "The archive")
        raise ZipTooLarge(f"{label} lists too many files inside ({entries:,}; at most {MAX_ZIP_ENTRIES:,} "
                          f"can be read), so it was not opened, for safety")


def check_ratio(info, label="The archive"):
    """Raise ZipTooLarge if the file info inside an archive unpacks to far more than it takes in it
    (a "zip bomb")."""
    if info.file_size > RATIO_FROM and info.file_size > MAX_RATIO * max(1, info.compress_size):
        raise ZipTooLarge(f"{info.filename} inside {label} unpacks to far more than its size, "
                          f"so it was refused for safety.")


UTF8_NAME = 0x800  # the flag that says a file name inside the archive is written in UTF-8
CYRILLIC_WORD = re.compile(r"[\u0400-\u04ff]")
LATIN_WORD = re.compile(r"[A-Za-z\u00c0-\u024f]")


def file_name(name):
    """The real name of a file inside an archive whose name is not marked as UTF-8, so that Python read
    it in the old DOS encoding (cp437). Some programs write UTF-8 without saying so; Windows' own
    "Compressed folder" on a Russian computer writes the Russian DOS encoding (cp866). A name stays as
    it is unless its letters then make whole Russian words, so that names such as "café" are kept."""
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        return name
    if raw.isascii():
        return name
    try:
        utf8 = raw.decode("utf-8")
        # Russian DOS letters can by chance form a valid UTF-8 sequence, but then of a character of
        # three or four bytes; letters of European alphabets take two, dashes and quotes three.
        if all(ord(c) < 0x800 or 0x2010 <= ord(c) <= 0x206F for c in utf8):
            return utf8
    except UnicodeDecodeError:
        pass
    russian = raw.decode("cp866")
    words = re.split(r"[^\w]+", russian)
    if any(CYRILLIC_WORD.search(w) for w in words) and \
            not any(CYRILLIC_WORD.search(w) and LATIN_WORD.search(w) for w in words) and \
            not any(c.isalpha() and not CYRILLIC_WORD.match(c) and not c.isascii() for c in russian) and \
            not any("\u2500" <= c <= "\u259f" for c in russian):  # no box-drawing signs
        return russian
    western = raw.decode("cp850")  # Windows' "Compressed folder" in Western Europe: capitals such as "À"
    if any(not c.isascii() and not LATIN_WORD.match(c) for c in name) and \
            all(c.isascii() or c.isalpha() or c in "«»" for c in western):
        return western
    return name


class SafeZipFile(zipfile.ZipFile):
    """A zip archive for reading whose files are checked by check_ratio before they are unpacked."""

    def __init__(self, source, label=None):
        super().__init__(source)
        self.label = label or (source if not hasattr(source, "seek") else "The archive")
        for info in self.filelist:
            if not info.flag_bits & UTF8_NAME:
                name = file_name(info.filename)
                if name != info.filename and name not in self.NameToInfo:
                    del self.NameToInfo[info.filename]
                    info.filename = name
                    self.NameToInfo[name] = info

    def open(self, name, mode="r", pwd=None, **kwargs):
        if mode == "r":
            check_ratio(name if isinstance(name, zipfile.ZipInfo) else self.getinfo(name), self.label)
        return super().open(name, mode, pwd, **kwargs)


def open_zip(source, name=None):
    """The zip archive source (a path or a file object), opened for reading after check_zip; each file
    inside is checked by check_ratio before it is unpacked. name labels the archive in messages."""
    check_zip(source, name)
    try:
        return SafeZipFile(source, name)
    except UnicodeDecodeError:
        raise zipfile.BadZipFile("the names of the files inside are damaged") from None
    except NotImplementedError:  # it says that it needs a newer zip version than there is
        raise zipfile.BadZipFile("the archive is damaged or packed in a way that cannot be read") from None


def check_elements(data, label, counted=0, per_element=2):
    """The number of markup signs "<" in data (bytes or text) plus counted, the number already found in
    other pages of the same book. Raises TooManyElements if that stands for more than MAX_ELEMENTS
    elements, at per_element signs per element (an element has an opening and a closing tag; in Word
    and OpenDocument files one paragraph of the book takes several elements). Counting is quick and
    takes no memory, so a page is measured before it is read."""
    marks = counted + data.count(b"<" if isinstance(data, (bytes, bytearray)) else "<")
    if marks > MAX_ELEMENTS * per_element:
        raise TooManyElements(too_many(label))
    return marks


class AttributeCount:
    """Takes the tags of a web page from the parser one by one, without building the page."""

    def __init__(self, label):
        self.label = label
        self.found = 0

    def start(self, name, attributes):
        self.found += len(attributes)
        if self.found > MAX_ALL_ATTRIBUTES:
            raise TooManyElements(f"{self.label} has more than {MAX_ALL_ATTRIBUTES:,} attributes in its tags, "
                                  f"so it was refused for safety.")
        if len(attributes) > MAX_ATTRIBUTES:
            raise TooManyElements(f"{self.label} has a tag with more than {MAX_ATTRIBUTES:,} attributes, "
                                  f"so it was refused for safety.")

    def end(self, name):
        pass

    def data(self, text):
        pass

    def close(self):
        pass


def check_attributes(page, label, counter=None):
    """Raise TooManyElements if a tag of the web page (text or bytes) has more than MAX_ATTRIBUTES attributes, or all
    of them together more than MAX_ALL_ATTRIBUTES. counter: an AttributeCount that goes on through the pages of a book.
    The time in which a page is built grows with the square of their number, and it cannot be cancelled."""
    from lxml import etree
    parser = etree.HTMLParser(target=counter or AttributeCount(label), huge_tree=True)
    try:
        etree.fromstring(page, parser)
    except (etree.ParserError, etree.XMLSyntaxError, ValueError):
        pass  # reported where the page is read


def check_tree(root, label):
    """Raise TooManyElements if the tree root, already read, has more than MAX_ELEMENTS elements."""
    if sum(1 for _ in root.iter()) > MAX_ELEMENTS:
        raise TooManyElements(too_many(label))


def is_number(value):
    """True if int(value) gives a number of ordinary size. str.isdigit() alone is not enough: it also accepts signs
    such as "²", which int() refuses, and int() refuses thousands of digits."""
    return bool(value) and value.isdecimal() and len(value) <= 9


class ElementBudget:
    """Counts the elements a reader makes, as it makes them, for files that have no markup to count
    before they are read (text, RTF, old Word): the reader stops as soon as the book would have more than
    MAX_ELEMENTS elements, before it has built them all."""

    def __init__(self, label):
        self.label = label
        self.used = 0

    def spend(self, count=1):
        self.used += count
        if self.used > MAX_ELEMENTS:
            raise TooManyElements(too_many(self.label))


def too_many(label):
    return (f"{label} has too many elements (paragraphs, italics, notes and the like: more than "
            f"{MAX_ELEMENTS:,}), so it was refused for safety.")
