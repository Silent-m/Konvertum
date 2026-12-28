"""Kindle books (.mobi, .prc, .azw, .azw3) to FictionBook 2 (.fb2).

The book is unpacked into the pages, pictures, table of contents and details it is made of, which
are put together as an EPUB book in memory and read by epub_to_fb2. So chapters, notes, pictures,
links and the book's details come out the same way as from an EPUB book.

Both kinds of Kindle book are read: the older Mobipocket kind (MOBI 6, also in .prc files) and the
newer KF8 kind (.azw3, and the second half of most .mobi files made since 2012). Plain PalmDOC
text books are read too. Copy-protected (DRM) books cannot be read.
"""
import io
import posixpath
import html
import re
import struct
import tempfile
import zipfile
from bisect import bisect_left
from html import escape
from pathlib import Path

from lxml import etree, html as lxml_html

import fb2_cancel
import fb2_encoding
from epub_to_fb2 import EpubError, epub_book
from zip_limits import check_elements

KINDLE_SUFFIXES = (".mobi", ".prc", ".azw", ".azw3")
MAX_TEXT_SIZE = 256 * 1024 * 1024  # the unpacked text of a book
MAX_KINDLE_SIZE = 512 * 1024 * 1024  # the book file itself, as for a book inside a zip archive; its pictures
# are parts of the file, so this limit holds them too
MAX_RECORDS = 65535
MAX_CDIC_PHRASES = 1 << 20  # phrases of a HUFF/CDIC dictionary, all records together (real books: tens of thousands)
MAX_EXTH = 10_000  # details (EXTH entries) of a book; real books have a few dozen
MAX_VARINT = 5  # bytes of one number in an index: 5 hold 35 bits, more than any value in a book
MAX_INDEX_ENTRIES = 200_000  # entries or labels of one index; real books have a few thousand
MAX_INDEX_VALUES = 2_000_000  # numbers in one index, all its entries together; real books have a few for each entry
MAX_INDEX_TAGS = 100  # kinds of values in one index; real books have about ten
MAX_CDIC_BITS = 16  # a dictionary record holds at most 2**bits phrases; its offsets are 16 bits, so more cannot fit
NO_INDEX = 0xFFFFFFFF
XHTML = "http://www.w3.org/1999/xhtml"
PICTURE_TYPES = (  # (start of the file, extension, media type)
    (b"\xff\xd8\xff", "jpg", "image/jpeg"),
    (b"\x89PNG\r\n\x1a\n", "png", "image/png"),
    (b"GIF87a", "gif", "image/gif"),
    (b"GIF89a", "gif", "image/gif"),
    (b"BM", "bmp", "image/bmp"),
)
OLD_PAGE = re.compile(rb"\s*(?:<!doctype\s+html|<html|<head|<body)[\s>]", re.I)
OLD_DETAIL = re.compile(r"<dc:(title|creator|publisher)\b[^<>]*>([^<>]*)</dc:", re.I)
LANGUAGES = {  # Windows language numbers that old Mobipocket books give instead of a language code
    0x01: "ar", 0x02: "bg", 0x03: "ca", 0x04: "zh", 0x05: "cs", 0x06: "da", 0x07: "de", 0x08: "el",
    0x09: "en", 0x0A: "es", 0x0B: "fi", 0x0C: "fr", 0x0D: "he", 0x0E: "hu", 0x0F: "is", 0x10: "it",
    0x11: "ja", 0x12: "ko", 0x13: "nl", 0x14: "no", 0x15: "pl", 0x16: "pt", 0x18: "ro", 0x19: "ru",
    0x1A: "hr", 0x1B: "sk", 0x1C: "sq", 0x1D: "sv", 0x1F: "tr", 0x22: "uk", 0x23: "be", 0x24: "sl",
    0x25: "et", 0x26: "lv", 0x27: "lt", 0x2A: "vi", 0x37: "ka", 0x3F: "kk",
}


class MobiError(Exception):
    """The file is not a Kindle book this converter can read."""


class TooLarge(MobiError):
    """The unpacked text would be larger than MAX_TEXT_SIZE."""


# ---------- unpacking ----------
def palmdoc_unpack(data):
    """The text of one record packed with the PalmDOC method."""
    out = bytearray()
    i, size = 0, len(data)
    while i < size:
        c = data[i]
        i += 1
        if c == 0 or 9 <= c <= 0x7F:
            out.append(c)
        elif c <= 8:
            out += data[i:i + c]
            i += c
        elif c >= 0xC0:
            out.append(0x20)
            out.append(c ^ 0x80)
        else:
            if i >= size:
                break
            pair = (c << 8) | data[i]
            i += 1
            distance = (pair >> 3) & 0x7FF
            length = (pair & 7) + 3
            if distance == 0 or distance > len(out):
                raise MobiError("it is damaged")
            start = len(out) - distance
            if distance >= length:
                out += out[start:start + length]
            else:
                for k in range(length):  # the copy overlaps what it writes
                    out.append(out[start + k])
    return bytes(out)


class HuffCdic:
    """The HUFF/CDIC packing method, which some Mobipocket books use."""

    def __init__(self, records):
        huff = records[0]
        if huff[:4] != b"HUFF" or len(huff) < 24:
            raise MobiError("its packed text cannot be read")
        off1, off2 = struct.unpack_from(">LL", huff, 8)
        self.dict1 = []
        for value in struct.unpack_from(">256L", huff, off1):
            length, term, maxcode = value & 0x1F, value & 0x80, value >> 8
            if length == 0:
                raise MobiError("its packed text cannot be read")
            self.dict1.append((length, term, ((maxcode + 1) << (32 - length)) - 1))
        dict2 = struct.unpack_from(">64L", huff, off2)
        self.mincode = [0] + [m << (32 - n) for n, m in enumerate(dict2[0::2], 1)]
        self.maxcode = [0] + [((m + 1) << (32 - n)) - 1 for n, m in enumerate(dict2[1::2], 1)]
        self.phrases = []
        for cdic in records[1:]:
            if cdic[:4] != b"CDIC":
                raise MobiError("its packed text cannot be read")
            count, bits = struct.unpack_from(">LL", cdic, 8)
            remaining = count - len(self.phrases)
            if bits > MAX_CDIC_BITS or remaining <= 0 or count > MAX_CDIC_PHRASES:
                raise MobiError("its packed text cannot be read")
            n = min(1 << bits, remaining)
            if 16 + 2 * n > len(cdic):  # more phrases than the record can hold
                raise MobiError("its packed text cannot be read")
            for offset in struct.unpack_from(">%dH" % n, cdic, 16):
                if 18 + offset > len(cdic):
                    raise MobiError("its packed text cannot be read")
                blen, = struct.unpack_from(">H", cdic, 16 + offset)
                end = 18 + offset + (blen & 0x7FFF)
                if end > len(cdic):
                    raise MobiError("its packed text cannot be read")
                # Only where the phrase is, not a copy: many phrases may point to the same bytes.
                self.phrases.append((cdic, 18 + offset, end, bool(blen & 0x8000)))
        self.unpacked = 0  # bytes of the phrases taken out of their records so far

    def unpack(self, data, depth=0):
        if depth > 32:
            raise MobiError("it is damaged")
        bits_left = len(data) * 8
        data = data + b"\0" * 8
        pos, n = 0, 32
        x, = struct.unpack_from(">Q", data, 0)
        out = bytearray()
        while True:
            if n <= 0:
                pos += 4
                x, = struct.unpack_from(">Q", data, pos)
                n += 32
            code = (x >> n) & 0xFFFFFFFF
            length, term, maxcode = self.dict1[code >> 24]
            if not term:
                while length < 32 and code < self.mincode[length]:
                    length += 1
                maxcode = self.maxcode[length]
            n -= length
            bits_left -= length
            if bits_left < 0:
                break
            r = (maxcode - code) >> (32 - length)
            if r >= len(self.phrases):
                raise MobiError("it is damaged")
            source, start, end, done = self.phrases[r]
            if start or end != len(source) or not done:  # first use: take the phrase out of its record, once
                phrase = source[start:end]
                if not done:
                    phrase = self.unpack(phrase, depth + 1)
                self.phrases[r] = (phrase, 0, len(phrase), True)
                self.unpacked += len(phrase)  # phrases made of phrases could otherwise fill the memory
                if self.unpacked > MAX_TEXT_SIZE:
                    raise TooLarge("it is too large to convert")
                source = phrase
            out += source
            if len(out) > MAX_TEXT_SIZE:
                raise TooLarge("it is too large to convert")
        return bytes(out)


def trailing_size(record, flags):
    """How many bytes at the end of a text record are not text (see the MOBI header's extra flags)."""
    def entry(end):
        value = shift = 0
        while end > 0:
            byte = record[end - 1]
            value |= (byte & 0x7F) << shift
            shift += 7
            end -= 1
            if byte & 0x80 or shift >= 28:
                break
        return value

    size = 0
    rest = flags >> 1
    while rest:
        if rest & 1:
            size += entry(len(record) - size)
        rest >>= 1
    if flags & 1 and len(record) > size:
        size += (record[len(record) - size - 1] & 3) + 1
    return min(size, len(record))


# ---------- indexes (table of contents, and the parts of a KF8 book) ----------
def varint(data, pos, end=None):
    """(value, new position) for a forward variable-width number in data[pos:end]: 7 bits a byte, the
    last byte marked. A number longer than MAX_VARINT bytes, or not ended, is damage."""
    end = len(data) if end is None else min(end, len(data))
    value = 0
    for pos in range(pos, min(end, pos + MAX_VARINT)):
        byte = data[pos]
        value = (value << 7) | (byte & 0x7F)
        if byte & 0x80:
            return value, pos + 1
    raise ValueError("an index ends too early or holds a damaged number")


def read_index(records, first, encoding):
    """The entries of the index that starts at record first: [(name, {tag: [values]})], and its
    labels {offset: text}."""
    if first == NO_INDEX or first >= len(records):
        return [], {}
    head = records[first]
    if head[:4] != b"INDX":
        return [], {}
    length, = struct.unpack_from(">L", head, 4)
    count, = struct.unpack_from(">L", head, 24)
    labels_count, = struct.unpack_from(">L", head, 52)
    tags, control_bytes = [], 0
    if head[length:length + 4] == b"TAGX":
        end, control_bytes = struct.unpack_from(">LL", head, length + 4)
        if end > 12 + 4 * MAX_INDEX_TAGS:
            raise ValueError("an index is damaged")
        for i in range(12, end, 4):
            tags.append(tuple(head[length + i:length + i + 4]))
    labels = {}
    for j in range(min(labels_count, len(records))):
        data = records[first + count + 1 + j] if first + count + 1 + j < len(records) else b""
        pos = 0
        while pos < len(data) and data[pos] != 0:
            start = pos
            size, pos = varint(data, pos)
            labels[start + j * 0x10000] = data[pos:pos + size].decode(encoding, "replace")
            pos += size
            if len(labels) > MAX_INDEX_ENTRIES:
                raise ValueError("an index is damaged")
        fb2_cancel.check()
    entries, room = [], MAX_INDEX_VALUES
    for i in range(first + 1, min(first + 1 + count, len(records))):
        data = records[i]
        if data[:4] != b"INDX":
            continue
        idxt, n = struct.unpack_from(">LL", data, 20)
        if len(entries) + n > MAX_INDEX_ENTRIES:
            raise ValueError("an index is damaged")
        positions = [struct.unpack_from(">H", data, idxt + 4 + 2 * j)[0] for j in range(n)] + [idxt]
        if any(a >= b for a, b in zip(positions, positions[1:])):
            # Entries that overlap, or start at the same place, could read the same bytes over and over.
            raise ValueError("an index is damaged")
        for j in range(n):
            if j % 1000 == 0:
                fb2_cancel.check()
            start, end = positions[j], positions[j + 1]
            size = data[start]
            if start + 1 + size > end:
                raise ValueError("an index is damaged")
            name = data[start + 1:start + 1 + size]
            values = tag_values(data, start + 1 + size, end, tags, control_bytes, room)
            room -= sum(map(len, values.values()))
            entries.append((name, values))
    return entries, labels


def tag_values(data, start, end, tags, control_bytes, room=MAX_INDEX_VALUES):
    """{tag: [values]} of the index entry in data[start:end]; more than room values are damage."""
    found = []
    control = 0
    pos = start + control_bytes
    for tag, per_entry, mask, end_flag in tags:
        if end_flag & 1:
            control += 1
            continue
        value = data[start + control] & mask if start + control < len(data) else 0
        if not value:
            continue
        if value == mask and bin(mask).count("1") > 1:
            size, pos = varint(data, pos, end)
            found.append((tag, None, size, per_entry))
        else:
            while not mask & 1:
                mask >>= 1
                value >>= 1
            found.append((tag, value, None, per_entry))
    result = {}
    for tag, count, size, per_entry in found:
        values = []
        if count is not None:
            for _ in range(count * per_entry):
                v, pos = varint(data, pos, end)  # each number takes a byte of the entry at least
                values.append(v)
        else:
            stop = min(pos + size, end)
            while pos < stop and len(values) <= room:
                v, pos = varint(data, pos, end)
                values.append(v)
        room -= len(values)
        if room < 0:
            raise ValueError("an index is damaged")
        fb2_cancel.check()
        result[tag] = values
    return result


def base32(text):
    return int(text, 32)


# ---------- the book ----------
class Mobi:
    def __init__(self, src, data):
        self.src = Path(src)
        self.warnings = []
        self.lost = 0  # characters of the text that could not be read
        if len(data) < 78 or data[60:68] not in (b"BOOKMOBI", b"TEXtREAd"):
            if data[:3] == b"TPZ":
                raise MobiError(f"{src} is an old Topaz Kindle book, which cannot be read.")
            if data[:4] == b"CONT" or data[:8] == b"\xeaDRMION\xee" or data[:6] == b"DRMION":
                raise MobiError(f"{src} is a newer Kindle book (KFX), which cannot be read.")
            raise MobiError(f"{src} is not a Kindle book (.mobi, .prc, .azw or .azw3).")
        count, = struct.unpack_from(">H", data, 76)
        if count == 0 or count > MAX_RECORDS or 78 + 8 * count > len(data):
            raise MobiError(f"The Kindle book {src} is damaged.")
        offsets = [struct.unpack_from(">L", data, 78 + 8 * i)[0] for i in range(count)] + [len(data)]
        ends = [max(offsets[i], offsets[i + 1]) for i in range(count)]
        # Parts that overlap would each be a copy of much of the file: measured before they are copied.
        if sum(max(0, min(end, len(data)) - start) for start, end in zip(offsets, ends)) > len(data):
            raise MobiError(f"The Kindle book {src} is damaged.")
        self.records = [data[offsets[i]:ends[i]] for i in range(count)]
        self.plain = data[60:68] == b"TEXtREAd"
        self.title = data[:32].split(b"\0")[0].decode("cp1252", "replace").replace("_", " ")
        self.header = self.first_header = self.read_header(0)
        self.old_details = {}  # what the first Mobipocket books say about themselves in the text
        if self.plain and self.is_page():
            self.plain = False
            self.header["first_image"] = self.header["text_records"] + 1  # the pictures come after the text
        if self.header["kf8"] is not None:  # a book with both kinds: the newer one keeps more
            try:
                self.header = self.read_header(self.header["kf8"])
            except MobiError:
                pass

    def is_page(self):
        """True for a book of the first Mobipocket programs, which is marked as plain text but holds a web page.
        Its title, authors and publisher are noted."""
        if self.header["compression"] == 17480 or not self.header["text_records"]:
            return False
        start = self.record(1)
        try:
            start = palmdoc_unpack(start) if self.header["compression"] == 2 else start
        except MobiError:
            return False
        if not OLD_PAGE.match(start):
            return False
        text, _ = fb2_encoding.decode(start, "cp1252")
        for name, value in OLD_DETAIL.findall(text):
            value = " ".join(html.unescape(value).split())
            if value:
                self.old_details.setdefault(name.lower(), []).append(value[:MAX_HEADING])
        return True

    def read_header(self, base):
        """The facts of record base (0, or the first record of the KF8 half of a book)."""
        rec = self.records[base] if base < len(self.records) else b""
        if len(rec) < 16:
            raise MobiError(f"The Kindle book {self.src} is damaged.")
        compression, _, text_length, text_records, record_size, encryption = struct.unpack_from(">HHLHHH", rec, 0)
        if encryption:
            raise MobiError(f"{self.src} is copy-protected (DRM), so it cannot be read. "
                            f"Only Kindle books without copy protection can be converted.")
        if compression not in (1, 2, 17480):
            raise MobiError(f"{self.src} is not a valid Kindle book: its text is packed in an unknown way.")
        h = {"base": base, "compression": compression, "text_records": text_records, "encoding": "cp1252",
             "text_length": text_length, "record_size": record_size or 4096,
             "version": 0, "first_image": NO_INDEX, "huff": (NO_INDEX, 0), "extra": 0, "ncx": NO_INDEX,
             "fdst": (NO_INDEX, 0), "frag": NO_INDEX, "skel": NO_INDEX, "exth": {}, "kf8": None,
             "title": self.title, "language": ""}
        if rec[16:20] == b"MOBI" and not self.plain:
            length, = struct.unpack_from(">L", rec, 20)

            def u32(offset):
                return struct.unpack_from(">L", rec, offset)[0] if offset + 4 <= min(len(rec), 16 + length) \
                    else NO_INDEX

            h["encoding"] = "utf-8" if u32(28) == 65001 else "cp1252"
            h["version"] = u32(36)
            name_offset, name_length = u32(84), u32(88)
            if name_offset != NO_INDEX and name_length and name_offset + name_length <= len(rec):
                h["title"] = rec[name_offset:name_offset + name_length].decode(h["encoding"], "replace")
            locale = u32(92)
            if locale != NO_INDEX:
                h["language"] = LANGUAGES.get(locale & 0xFF, "")
            h["first_image"] = u32(108)
            h["huff"] = (u32(112), u32(116))
            if length >= 0xE4:
                h["extra"], = struct.unpack_from(">H", rec, 0xF2)
            h["ncx"] = u32(0xF4)
            if h["version"] >= 8:
                h["fdst"] = (u32(0xC0), u32(0xC4))
                h["frag"], h["skel"] = u32(0xF8), u32(0xFC)
            if u32(128) != NO_INDEX and u32(128) & 0x40:
                h["exth"] = self.read_exth(rec, 16 + length, h["encoding"])
            boundary = h["exth"].get(121)
            if base == 0 and boundary and h["version"] < 8:
                number = struct.unpack(">L", boundary[0])[0]
                if 0 < number < len(self.records) and number != NO_INDEX:
                    h["kf8"] = number
        if h["version"] >= 8 and h["fdst"][0] == NO_INDEX:
            raise MobiError(f"The Kindle book {self.src} is damaged.")
        return h

    @staticmethod
    def read_exth(rec, pos, encoding):
        exth = {}
        if rec[pos:pos + 4] != b"EXTH":
            return exth
        count, = struct.unpack_from(">L", rec, pos + 8)
        pos += 12
        for _ in range(min(count, MAX_EXTH)):
            if pos + 8 > len(rec):
                break
            kind, size = struct.unpack_from(">LL", rec, pos)
            if size < 8:
                break
            exth.setdefault(kind, []).append(rec[pos + 8:pos + size])
            pos += size
        return exth

    def record(self, number):
        """A record counted from the first record of the half of the book being read."""
        number += self.header["base"]
        if number >= len(self.records):
            raise MobiError(f"{self.src} is not a valid Kindle book: parts of it are missing.")
        return self.records[number]

    def text(self):
        h = self.header
        if h["compression"] == 17480:
            first, count = h["huff"]
            if first == NO_INDEX or not count:
                raise MobiError(f"{self.src} is not a valid Kindle book: its packed text cannot be read.")
            tables = [self.record(first + i) for i in range(count)]
            try:
                unpack = HuffCdic(tables).unpack
            except struct.error:
                raise MobiError(f"{self.src} is not a valid Kindle book: its packed text cannot be read.") from None
            except MobiError as exc:
                raise MobiError(f"{self.src} is not a valid Kindle book: {exc}.") from None
        elif h["compression"] == 2:
            unpack = palmdoc_unpack
        else:
            def unpack(data):
                return data
        parts, total, damaged = [], 0, 0
        for i in range(1, h["text_records"] + 1):
            fb2_cancel.check()
            rec = self.record(i)
            rec = rec[:len(rec) - trailing_size(rec, h["extra"])] if h["extra"] else rec
            try:
                part = unpack(rec)
            except TooLarge:
                raise MobiError(f"{self.src} is too large to convert") from None
            except MobiError as exc:
                damaged += 1
                if damaged == h["text_records"]:
                    raise MobiError(f"{self.src} is not a valid Kindle book: {exc}.") from None
                # Spaces as long as the part should be, so that the places of the rest stay right.
                part = b" " * min(h["record_size"], max(0, h["text_length"] - total))
            total += len(part)
            if total > MAX_TEXT_SIZE:
                raise MobiError(f"{self.src} is too large to convert")
            parts.append(part)
        if damaged:
            self.warnings.append(f"{damaged} part(s) of the book's text are damaged, so some text is missing.")
        text = b"".join(parts)
        check_elements(text, self.src)  # measured before the text is split into pages and read
        return text

    def pictures(self):
        """{number counted from 1: (bytes, extension, media type)} for the pictures of the book."""
        first = self.header["first_image"]
        if first == NO_INDEX:
            return {}
        start = first + self.header["base"]

        def is_picture(number):
            return number < len(self.records) and any(self.records[number].startswith(magic)
                                                      for magic, _, _ in PICTURE_TYPES)
        if self.header["base"] and not is_picture(start):
            start = self.first_header["first_image"]  # the KF8 half of a book shares the pictures of the first half
        found = {}
        for number, rec in enumerate(self.records[start:], 1):
            for magic, ext, media in PICTURE_TYPES:
                if rec.startswith(magic):
                    found[number] = (rec, ext, media)
                    break
        return found

    def exth_text(self, kind):
        return [v.decode(self.header["encoding"], "replace").strip() for v in self.header["exth"].get(kind, [])
                if v.strip(b"\0 ")]

    def details(self):
        title = (self.exth_text(503) or [self.header["title"]])[0]
        cover = self.header["exth"].get(201)
        cover = struct.unpack(">L", cover[0][:4])[0] + 1 if cover and len(cover[0]) >= 4 else None
        if cover == NO_INDEX + 1:
            cover = None
        language = (self.exth_text(524) or [self.header["language"]])[0]
        old = self.old_details
        return {
            "title": old.get("title", [title])[0],
            "authors": self.exth_text(100) or old.get("creator", []),
            "publisher": (self.exth_text(101) or old.get("publisher", [""]))[0],
            "description": (self.exth_text(103) or [""])[0],
            "isbn": (self.exth_text(104) or [""])[0],
            "subjects": self.exth_text(105),
            "date": (self.exth_text(106) or [""])[0],
            "language": language,
            "cover": cover,
        }

    def toc(self, encoding):
        """[(position number or (fragment, offset), title, depth)] from the book's own table of contents."""
        entries, labels = read_index(self.records, self.header["ncx"] + self.header["base"]
                                     if self.header["ncx"] != NO_INDEX else NO_INDEX, encoding)
        # Entries are stored level by level; the parent (tag 21) of each puts them back in order.
        children = {}
        for n, (_, values) in enumerate(entries):
            parent = (values.get(21) or [None])[0]
            children.setdefault(parent if parent is not None and parent < len(entries) and parent != n
                                else None, []).append(n)
        toc, seen = [], set()

        def walk(parent, depth):
            for n in children.get(parent, []):
                if n in seen or depth > 10:
                    continue
                seen.add(n)
                values = entries[n][1]
                title = labels.get((values.get(3) or [None])[0], "")
                if 6 in values and len(values[6]) >= 2:
                    place = (values[6][0], values[6][1])
                elif 1 in values:
                    place = values[1][0]
                else:
                    place = None
                if place is not None and title.strip():
                    toc.append((place, " ".join(title.split()), depth))
                walk(n, depth + 1)
        walk(None, 1)
        return toc


# ---------- making pages ----------
ANCHOR = '<a id="k%d"></a>'
ANCHOR_RE = re.compile(r'<a id="k(\d+)"></a>')
SKIPPABLE = re.compile(r"<[^>]*>|\s|&nbsp;|&#160;")  # what may stand before an anchor that opens a page


def insert_anchors(text, positions, offset=0):
    """text (bytes) with an empty anchor <a id="kN"></a> at each byte position N - offset; an anchor that
    would fall inside a tag goes just before the tag. Returns (text, {N: where it was put})."""
    moved, here = {}, {}  # position -> its place; place -> its positions
    seen, lt, gt = 0, -1, -1  # the last "<" and ">" before seen: each part of the text is searched once
    for pos in sorted(set(positions)):
        at = min(max(pos - offset, 0), len(text))
        lt, gt = max(lt, text.rfind(b"<", seen, at)), max(gt, text.rfind(b">", seen, at))
        seen = at
        if lt > gt:
            at = lt
        moved[pos] = at
        here.setdefault(at, []).append(pos)
    pieces, last = [], 0
    for at in sorted(here):
        pieces.append(text[last:at])
        pieces.extend((ANCHOR % p).encode() for p in here[at])
        last = at
    pieces.append(text[last:])
    return b"".join(pieces), moved


def clean_tree(root):
    """Remove Mobipocket's own tags and attributes, which an XML reader would not accept."""
    for el in list(root.iter()):
        if not isinstance(el.tag, str):
            if el.getparent() is not None:  # comments and processing instructions
                el.drop_tree() if hasattr(el, "drop_tree") else el.getparent().remove(el)
            continue
        if ":" in el.tag or el.tag in ("guide", "reference"):
            if el.tag in ("guide",) or el.tag.endswith(":frameset"):
                el.drop_tree()
            else:
                el.drop_tag()
            continue
        for name in list(el.attrib):
            if ":" in name or not re.match(r"^[A-Za-z_][\w.-]*$", name):
                del el.attrib[name]


def move_anchors(body):
    """Give the id of an empty anchor to the element that follows it, so that a link to a note or a
    chapter points to the paragraph or heading itself, as in an EPUB book."""
    following = {}  # an anchor that was passed over -> the element after its row of anchors
    for a in list(body.iter("a")):
        fb2_cancel.check()
        number = a.get("id", "")
        if not ANCHOR_ID.match(number) or len(a) or (a.text or "").strip() or (a.tail or "").strip():
            continue
        passed = []
        target = following[a] if a in following else a.getnext()
        while target is not None and target.tag == "a" and ANCHOR_ID.match(target.get("id", "")) \
                and not len(target) and not (target.text or "").strip():
            passed.append(target)
            target = target.getnext()  # several anchors in a row: all go to the same element
        following.update(dict.fromkeys(passed, target))
        if target is None or not isinstance(target.tag, str) or target.get("id"):
            continue
        if target.tag in ("img", "br", "hr"):
            continue
        target.set("id", number)
        parent = a.getparent()
        if a.tail:
            previous = a.getprevious()
            if previous is not None:
                previous.tail = (previous.tail or "") + a.tail
            else:
                parent.text = (parent.text or "") + a.tail
        parent.remove(a)


ANCHOR_ID = re.compile(r"^k\d+$")


FONT_LEVELS = {"7": 1, "6": 1, "+4": 1, "+3": 1, "5": 2, "+2": 2, "4": 3, "+1": 3}
MAX_HEADING = 200  # characters
MOSTLY_QUOTES = 0.4  # the share of a book's text in <blockquote> above which the tag cannot mean a quote


def font_level(el, p):
    """The heading level that the <font size> around el (inside p) stands for; None for normal text."""
    while el is not None and el is not p:
        if el.tag == "font" and el.get("size", "").strip() in FONT_LEVELS:
            return FONT_LEVELS[el.get("size").strip()]
        el = el.getparent()
    return None


NOTE_START = re.compile(r"^[\[({]?\s*[←↑]?\s*\d{1,4}\s*[\])}]$")  # such as "[←12]", which Calibre writes


def font_headings(body):
    """Old Mobipocket books have no heading tags: a chapter title is a paragraph in big letters
    (<font size="4"> and larger) at the top of a page. Such paragraphs become one heading."""
    found = []
    for block in body:
        if not isinstance(block.tag, str):
            continue
        text = block.text_content().strip()
        if not text and not found and block.tag in ("a", "br", "hr", "div", "p") and block.find(".//img") is None:
            continue
        if block.tag not in ("p", "div") or not text or len(text) > MAX_HEADING:
            break
        levels = set()
        for el in block.iter():
            for piece, owner in ((el.text, el), (el.tail, el.getparent())):
                if piece and piece.strip() and owner is not None:
                    levels.add(font_level(owner, block) if owner is not block else None)
        if None in levels or not levels or NOTE_START.match(text) and block.find(".//a[@href]") is not None:
            break  # not a title, nor is the number of a note that leads back to the text
        found.append((block, min(levels)))
    if not found:
        return
    first = found[0][0]
    first.tag = "h%d" % min(level for _, level in found)
    for block, _ in found[1:]:  # several lines in big letters make one heading
        br = etree.SubElement(first, "br")
        br.tail = block.text
        for child in list(block):
            first.append(child)
        first.tail = block.tail
        body.remove(block)


def xhtml_page(body_html, title="", css=(), find_headings=False, label="The page", notes=None):
    """A whole XHTML page (bytes) around the HTML of a body; label names the book in messages;
    messages about missing text are added to the list notes, if given."""
    from html_to_fb2 import parse_html
    root = parse_html(f"<html><body>{body_html}</body></html>", notes, label)
    body = root.find("body")
    if body is None:
        body = lxml_html.fragment_fromstring(" ", create_parent="body")
    elif body.getparent() is not None:
        body.getparent().remove(body)
    clean_tree(body)
    move_anchors(body)
    if find_headings and not any(el.tag in ("h1", "h2", "h3", "h4", "h5", "h6") for el in body.iter()):
        font_headings(body)
    inner = etree.tostring(body, encoding="unicode", method="xml")
    links = "".join(f'<link rel="stylesheet" type="text/css" href="{escape(c)}"/>' for c in css)
    page = (f'<?xml version="1.0" encoding="utf-8"?>\n<html xmlns="{XHTML}"><head><title>{escape(title)}'
            f'</title>{links}</head>{inner}</html>')
    try:
        etree.fromstring(page.encode("utf-8"), etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))
    except etree.XMLSyntaxError:  # something lxml.html let through; keep the text only
        inner = "<body>" + "".join(f"<p>{escape(line)}</p>" for line in body.text_content().splitlines()
                                   if line.strip()) + "</body>"
        page = (f'<?xml version="1.0" encoding="utf-8"?>\n<html xmlns="{XHTML}"><head><title>{escape(title)}'
                f'</title>{links}</head>{inner}</html>')
    return page.encode("utf-8")


def body_of(page):
    """The HTML inside <body>...</body> of a page (str); the whole text if it has no body tag."""
    start = re.search(r"<body\b[^<>]*>", page, re.I)
    page = page[start.end():] if start else re.sub(r"(?is)^.*?</head\s*>", "", page)
    end = page.lower().rfind("</body")
    return page[:end] if end >= 0 else page


class Package:
    """The pages, pictures, table of contents and details, written out as an EPUB book."""

    def __init__(self):
        self.pages = []  # (file name, XHTML bytes)
        self.files = {}  # file name -> (bytes, media type)
        self.toc = []  # (file name, fragment, title, depth)

    def epub(self, info, cover_name):
        # Written to a temporary file on disk, not kept in memory: a large picture-heavy book would
        # otherwise be held once more while it is read. The file goes away by itself when it is closed.
        out = tempfile.TemporaryFile(prefix="~konvertum-")
        with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as zf:
            zf.writestr("mimetype", "application/epub+zip")
            zf.writestr("META-INF/container.xml",
                        '<?xml version="1.0"?><container version="1.0" '
                        'xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                        '<rootfile full-path="content.opf" media-type="application/oebps-package+xml"/>'
                        '</rootfiles></container>')
            items, spine = [], []
            for n, (name, data) in enumerate(self.pages):
                zf.writestr(name, data)
                items.append(f'<item id="p{n}" href="{escape(name)}" media-type="application/xhtml+xml"/>')
                spine.append(f'<itemref idref="p{n}"/>')
            ids = {}
            for n, (name, (data, media)) in enumerate(self.files.items()):
                zf.writestr(name, data)
                ids[name] = f"f{n}"
                items.append(f'<item id="f{n}" href="{escape(name)}" media-type="{media}"/>')
            items.append('<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>')
            meta = [f"<dc:title>{escape(info['title'])}</dc:title>"]
            meta += [f"<dc:creator>{escape(a)}</dc:creator>" for a in info["authors"]]
            if info["language"]:
                meta.append(f"<dc:language>{escape(info['language'])}</dc:language>")
            for key, element in (("publisher", "publisher"), ("description", "description"), ("date", "date")):
                if info[key]:
                    meta.append(f"<dc:{element}>{escape(info[key])}</dc:{element}>")
            if info["isbn"]:
                meta.append(f'<dc:identifier opf:scheme="ISBN">{escape(info["isbn"])}</dc:identifier>')
            meta += [f"<dc:subject>{escape(s)}</dc:subject>" for s in info["subjects"]]
            if cover_name in ids:
                meta.append(f'<meta name="cover" content="{ids[cover_name]}"/>')
            zf.writestr("content.opf",
                        '<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" '
                        'version="2.0"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/" '
                        'xmlns:opf="http://www.idpf.org/2007/opf">' + "".join(meta) + "</metadata><manifest>"
                        + "".join(items) + '</manifest><spine toc="ncx">' + "".join(spine) + "</spine></package>")
            zf.writestr("toc.ncx", self.ncx())
        out.seek(0)
        return out

    def ncx(self):
        parts = ['<?xml version="1.0" encoding="utf-8"?><ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" '
                 'version="2005-1"><head/><docTitle><text/></docTitle><navMap>']
        depth_now = 0
        for n, (name, frag, title, depth) in enumerate(self.toc):
            depth = max(1, min(depth, depth_now + 1))
            while depth_now >= depth:
                parts.append("</navPoint>")
                depth_now -= 1
            src = name + ("#" + frag if frag else "")
            parts.append(f'<navPoint id="n{n}"><navLabel><text>{escape(title)}</text></navLabel>'
                         f'<content src="{escape(src)}"/>')
            depth_now = depth
        parts.append("</navPoint>" * depth_now + "</navMap></ncx>")
        return "".join(parts).encode("utf-8")


def place_toc(package, toc, anchors):
    """Turn [(anchor number, title, depth)] into the package's table of contents. An entry whose
    anchor opens its page (nothing but tags before it) points to the page itself."""
    for number, title, depth in toc:
        where = anchors.get(number)
        if where is None:
            continue
        name, frag, at_start = where
        package.toc.append((name, "" if at_start else frag, title, depth))


def closing_anchors(piece):
    """Where the anchors that end piece begin, with the spaces before and between them; len(piece) if none do."""
    found = end = len(piece)
    while True:
        while end and piece[end - 1].isspace():
            end -= 1
        start = piece.rfind("<a", max(0, end - 40), end)
        if start < 0 or not ANCHOR_RE.fullmatch(piece, start, end):
            break
        end = start
        while end and piece[end - 1].isspace():
            end -= 1
        found = end
    return found


def split_pages(text, cut_points):
    """Split the HTML of a body (str) before each pagebreak tag and before each of the anchors
    cut_points; anchors that end a piece move to the start of the next one."""
    marker = "\x00cut\x00"
    text = re.sub(r"<mbp:pagebreak\s*/?>", marker, text, flags=re.I)
    waiting = set(cut_points)

    def cut(m):
        if int(m.group(1)) not in waiting:
            return m.group(0)
        waiting.discard(int(m.group(1)))
        return marker + m.group(0)
    text = ANCHOR_RE.sub(cut, text)
    pieces = text.split(marker)
    result = []
    carry = ""
    for piece in pieces:
        piece = carry + piece
        start = closing_anchors(piece)
        carry, piece = piece[start:], piece[:start]
        if re.sub(r"<(?!img\b)[^<>]*>|\s|&nbsp;|&#160;", "", piece, flags=re.I):
            result.append(piece)
        elif result:
            result[-1] += piece  # only tags: keep them with what comes before
        else:
            carry = piece + carry
    if carry:
        if result:
            result[-1] += carry
        else:
            result.append(carry)
    return result


ANCHOR_RUN = re.compile(r'(?:<a id="k\d+"></a>\s*)+')
ELEMENT_ID = re.compile(r'''<[A-Za-z][\w.-]*\s[^<>]*?\bid\s*=\s*["\']([^"\']+)["\']''')


def anchors_of(name, piece, anchors):
    """Note in anchors which page holds each anchor: {number: (page, fragment, whether it opens the
    page)}. An anchor just before an element that has an id of its own is replaced by that id."""
    # An anchor opens the page when only tags, spaces and no-break spaces stand before it. Those
    # make one unbroken run of SKIPPABLE matches from the start of the piece, read once here.
    at_start = {0}
    pos = 0
    m = SKIPPABLE.match(piece, pos)
    while m:
        pos = m.end()
        at_start.add(pos)
        m = SKIPPABLE.match(piece, pos)
    for m in ANCHOR_RE.finditer(piece):
        anchors[int(m.group(1))] = (name, "k" + m.group(1), m.start() in at_start)
    for run in ANCHOR_RUN.finditer(piece):
        element = ELEMENT_ID.match(piece, run.end())
        for a in ANCHOR_RE.finditer(run.group()) if element else ():
            number = int(a.group(1))
            anchors[number] = (name, element.group(1), anchors[number][2])


QUOTE_TAG = re.compile(r"<(/?)blockquote\b([^<>]*)>", re.I)


def unindented(text):
    """text (the HTML of a book) with its <blockquote> tags made into plain blocks, if much of the book stands in them:
    old Kindle books use this tag to set lines in, such as those of a play in verse, and not only for quotes."""
    inside = letters = depth = last = 0
    for m in re.finditer(r"<[^<>]*>", text):
        size = len(text[last:m.start()].strip())
        letters += size
        inside += size if depth else 0
        last = m.end()
        tag = QUOTE_TAG.fullmatch(m.group())
        if tag:
            depth = max(0, depth - 1) if tag.group(1) else depth + 1
    if inside <= MOSTLY_QUOTES * (letters + len(text[last:].strip())):
        return text
    return QUOTE_TAG.sub(lambda m: f"<{m.group(1)}div{m.group(2)}>", text)


def mobi6_pages(book, package, pictures):
    """Pages of the older Mobipocket kind of book (or a plain text book)."""
    h = book.header
    raw = book.text()
    if book.plain:
        text, lost = fb2_encoding.decode(raw, "cp1252")
        book.lost += lost
        body = "".join(f"<p>{escape(line.strip())}</p>" for line in text.splitlines() if line.strip())
        package.pages.append(("p0000.xhtml", xhtml_page(body, h["title"], notes=book.warnings)))
        return
    links = [int(m.group(1)) for m in re.finditer(rb"""filepos\s*=\s*["']?0*(\d{1,10})""", raw, re.I)]
    toc = book.toc(h["encoding"])
    toc_positions = [place for place, _, _ in toc if isinstance(place, int)]
    raw, _ = insert_anchors(raw, links + toc_positions)
    text, lost = fb2_encoding.decode(raw, h["encoding"])
    book.lost += lost
    if re.search(r"(?i)</guide\s*>", text):
        # The part up to the last closing tag only, so that no opening tag is without its end.
        last = [m.end() for m in re.finditer(r"(?i)</guide\s*>", text)][-1]
        text = re.sub(r"(?is)<guide\b.*?</guide\s*>", "", text[:last]) + text[last:]
    text = body_of(text)
    # Links point to positions in the text; an anchor now sits at each of them.
    text = re.sub(r"""\bfilepos\s*=\s*["']?0*(\d{1,10})["']?""", lambda m: f'href="#k{int(m.group(1))}"', text,
                  flags=re.I)

    def image(m):
        number = int(m.group(2))
        if number in pictures:
            return f'{m.group(1)}src="images/{number:05d}.{pictures[number][1]}"'
        return m.group(0)
    text = re.sub(r"<img\b[^<>]*\brecindex\b[^<>]*>",
                  lambda m: re.sub(r"""\ssrc\s*=\s*("[^"]*"|'[^']*'|[^\s>]+)""", "", m.group(), flags=re.I), text, flags=re.I)
    text = re.sub(r"""(<img\b[^<>]*?)\b(?:hi|lo)?recindex\s*=\s*["']?0*(\d{1,9})["']?""", image, text, flags=re.I)
    text = re.sub(r"<mbp:(?!pagebreak)[^<>]*>|</mbp:[^<>]*>", "", text, flags=re.I)
    text = unindented(text)
    top = {place for place, _, depth in toc if isinstance(place, int)}
    pieces = split_pages(text, sorted(top))
    anchors = {}
    for n, piece in enumerate(pieces):
        name = f"p{n:04d}.xhtml"
        anchors_of(name, piece, anchors)
    for n, piece in enumerate(pieces):
        name = f"p{n:04d}.xhtml"
        piece = re.sub(r'href="#k(\d+)"', lambda m: 'href="%s#%s"' % anchors.get(int(m.group(1)),
                                                                                (name, "k" + m.group(1)))[:2], piece)
        package.pages.append((name, xhtml_page(piece, h["title"], find_headings=True, label=book.src,
                                              notes=book.warnings)))
    place_toc(package, toc, anchors)


def kf8_pages(book, package, pictures):
    """Pages of the newer KF8 kind of book: its text is a skeleton of each page with the pieces of
    the page to be put into it."""
    h = book.header
    raw = book.text()
    fdst_record, flow_count = h["fdst"]
    fdst = book.record(fdst_record)
    flows = []
    if fdst[:4] == b"FDST":
        count, = struct.unpack_from(">L", fdst, 8)
        flows = [struct.unpack_from(">LL", fdst, 12 + 8 * i) for i in range(count) if 20 + 8 * i <= len(fdst)]
    if not flows:
        flows = [(0, len(raw))]
    if sum(max(0, min(end, len(raw)) - start) for start, end in flows) > 2 * len(raw):  # parts do not share text
        raise MobiError(f"The Kindle book {book.src} is damaged.")
    main = raw[flows[0][0]:flows[0][1]]
    base = h["base"]
    skeletons, _ = read_index(book.records, h["skel"] + base if h["skel"] != NO_INDEX else NO_INDEX, "utf-8")
    fragments, _ = read_index(book.records, h["frag"] + base if h["frag"] != NO_INDEX else NO_INDEX, "utf-8")
    frags = []
    for name, values in fragments:
        try:
            frags.append((int(name), (values.get(6) or [0, 0])))
        except ValueError:
            frags.append((0, (values.get(6) or [0, 0])))
    parts = []  # (start of the part in the put-together text, bytes)
    if skeletons:
        pos, fi, assembled = 0, 0, 0
        for _, values in skeletons:
            count = (values.get(1) or [0])[0]
            start, length = (values.get(6) or [pos, 0])[:2]
            fb2_cancel.check()
            skeleton = main[start:start + length]
            pos = start + length
            for _ in range(count):
                if fi >= len(frags):
                    break
                insert, (_, flen) = frags[fi][0], frags[fi][1][:2]
                insert -= assembled
                piece = main[pos:pos + flen]
                skeleton = skeleton[:insert] + piece + skeleton[insert:]
                pos += flen
                fi += 1
            parts.append((assembled, skeleton))
            assembled += len(skeleton)
            if assembled > 2 * len(main):  # pages do not share text
                raise MobiError(f"The Kindle book {book.src} is damaged.")
    else:
        parts = [(0, main)]
    # Style sheets are the other flows of the text.
    css, drawings = {}, {}
    for n, (start, end) in enumerate(flows[1:], 1):
        data = raw[start:end]
        if b"<svg" in data[:200] or b"<" in data[:20]:
            if b"<svg" in data[:1000]:  # a drawing, such as a formula, that a page shows as a picture
                drawings[n] = f"images/s{n:05d}.svg"
                package.files[drawings[n]] = (data, "image/svg+xml")
            continue
        data = re.sub(rb"""url\(\s*["']?kindle:embed:([0-9A-Va-v]+)[^)]*\)""", rb"none", data)
        css[n] = f"styles/s{n:04d}.css"
        package.files[css[n]] = (data, "text/css")

    def place(fid, offset):
        if fid < len(frags):
            return frags[fid][0] + offset
        return None

    toc = []
    for where, title, depth in book.toc("utf-8"):
        if isinstance(where, tuple):
            p = place(*where)
            if p is not None:
                toc.append((p, title, depth))
    link_places = {}
    for start, data in parts:
        for m in re.finditer(rb"kindle:pos:fid:([0-9A-Va-v]+):off:([0-9A-Va-v]+)", data):
            p = place(base32(m.group(1).decode()), base32(m.group(2).decode()))
            if p is not None:
                link_places[m.group(0)] = p
    wanted = sorted({p for p, _, _ in toc} | set(link_places.values()))
    wanted_set = set(wanted)
    pieces = []
    for n, (start, data) in enumerate(parts):
        end = start + len(data)
        last = len(wanted) if n == len(parts) - 1 and end in wanted_set else bisect_left(wanted, end)
        here = [p for p in wanted[bisect_left(wanted, start):last] if p <= end]
        data, _ = insert_anchors(data, here, start)
        text, lost = fb2_encoding.decode(data, "utf-8")
        book.lost += lost
        pieces.append(text)
    anchors = {}
    for n, text in enumerate(pieces):
        anchors_of(f"p{n:04d}.xhtml", body_of(text), anchors)

    def link(m):
        p = link_places.get(m.group(0).encode())
        if p is None or p not in anchors:
            return m.group(0)
        return "%s#%s" % anchors[p][:2]

    def image(m):
        number = base32(m.group(1))
        if number in pictures:
            return f"images/{number:05d}.{pictures[number][1]}"
        return ""

    for name in drawings.values():  # the pictures that a drawing shows, such as that of the cover, are in the same folder
        data, kind = package.files[name]
        package.files[name] = re.sub(rb"kindle:embed:([0-9A-Va-v]+)(?:\?mime=[\w/+.-]+)?", lambda m: posixpath.basename(image(
            re.match("(.*)", m.group(1).decode()))).encode(), data), kind

    for n, text in enumerate(pieces):
        name = f"p{n:04d}.xhtml"
        title = re.search(r"(?i)<title>([^<]*)</title>", text)
        sheets = [css[base32(m.group(1))] for m in re.finditer(r"kindle:flow:([0-9A-Va-v]+)\?mime=text/css", text)
                  if base32(m.group(1)) in css]
        body = body_of(text)
        body = re.sub(r"kindle:pos:fid:[0-9A-Va-v]+:off:[0-9A-Va-v]+", link, body)
        body = re.sub(r"kindle:embed:([0-9A-Va-v]+)(?:\?mime=[\w/+.-]+)?", image, body)
        body = re.sub(r"kindle:flow:([0-9A-Va-v]+)\?mime=[\w/+.-]+",
                      lambda m: drawings.get(base32(m.group(1)), ""), body)
        # An empty href left from a link that could not be followed would point to the page itself.
        package.pages.append((name, xhtml_page(body, lxml_html.fromstring(title.group(1)).text_content()
                                               if title and title.group(1).strip() else "", sheets,
                                               label=book.src, notes=book.warnings)))
    place_toc(package, toc, anchors)


def mobi_epub(src, data=None):
    """(EPUB book as a file object, warnings) made from the Kindle book src, or from data (a file object)
    if given. The file's bytes are read here and let go as soon as the book's parts are copied out of
    them, so that they are not held in memory while the EPUB book is read."""
    book = Mobi(src, read_kindle(src, data))
    pictures = book.pictures()
    package = Package()
    for number, (picture, ext, media) in pictures.items():
        package.files[f"images/{number:05d}.{ext}"] = (picture, media)
    if book.header["version"] >= 8:
        kf8_pages(book, package, pictures)
    else:
        mobi6_pages(book, package, pictures)
    info = book.details()
    cover = info["cover"]
    cover_name = f"images/{cover:05d}.{pictures[cover][1]}" if cover in pictures else None
    return package.epub(info, cover_name), fb2_encoding.replaced_note(book.lost) + list(dict.fromkeys(book.warnings))


def read_kindle(src, data=None):
    """The bytes of the Kindle book src, from data (a file object) if given."""
    if data is None and Path(src).stat().st_size > MAX_KINDLE_SIZE:
        raise MobiError(f"{src} is too large to convert")  # checked before the file is read into memory
    raw = data.read(MAX_KINDLE_SIZE + 1) if data is not None else Path(src).read_bytes()
    if len(raw) > MAX_KINDLE_SIZE:
        raise MobiError(f"{src} is too large to convert")
    return raw


def mobi_book(src, version="", labels=None, data=None):
    """(FB2 root, warnings) for the Kindle book src; raises MobiError if it cannot be read.
    data, if given, is a file object with the book (for a book inside a zip archive)."""
    try:
        epub, warnings = mobi_epub(src, data)
    except (struct.error, IndexError, ValueError, KeyError, zipfile.BadZipFile) as exc:
        raise MobiError(f"{src} is not a valid Kindle book: it is damaged ({type(exc).__name__}).") from exc
    with epub:  # the temporary file is removed when it is closed
        try:
            root, more = epub_book(src, version, labels, data=epub)
        except EpubError as exc:
            raise MobiError(str(exc).replace("EPUB book", "Kindle book")) from exc
    return root, warnings + more
