"""Opening zip archives from untrusted files (DOCX, EPUB, ODT, CBZ and zipped books) safely.

Python's zipfile reads the archive's whole table of contents (its "central directory") into memory
as soon as the archive is opened, before any size check of the files inside can run. A small archive
can list millions of empty files, which then take gigabytes of memory. So the table of contents is
measured first, from the record at the end of the archive, and an archive whose table of contents is
too large is refused before zipfile reads it.
"""
import struct
import zipfile

MAX_ZIP_ENTRIES = 100_000  # files listed in one archive: a large collection of FB2 books still fits
MAX_ZIP_DIRECTORY = 16 * 1024 * 1024  # bytes of the table of contents (about 50 to 150 bytes a file)
END_RECORD = b"PK\x05\x06"
ZIP64_LOCATOR = b"PK\x06\x07"
ZIP64_END_RECORD = b"PK\x06\x06"


class ZipTooLarge(zipfile.BadZipFile):
    """The archive lists too many files to be opened safely."""


def directory_size(fp):
    """(number of files, bytes of the table of contents) as the archive's end record states them,
    or None if there is no end record (then zipfile itself reports the archive as damaged)."""
    fp.seek(0, 2)
    size = fp.tell()
    tail_len = min(size, 22 + 65535)  # the end record, followed by a comment of at most 65535 bytes
    fp.seek(size - tail_len)
    tail = fp.read(tail_len)
    pos = tail.rfind(END_RECORD)
    if pos < 0 or len(tail) - pos < 22:
        return None
    entries, directory = struct.unpack("<HI", tail[pos + 10:pos + 16])
    if entries == 0xFFFF or directory == 0xFFFFFFFF:  # a ZIP64 archive keeps the real numbers elsewhere
        locator_at = size - tail_len + pos - 20
        if locator_at >= 0:
            fp.seek(locator_at)
            locator = fp.read(20)
            if locator[:4] == ZIP64_LOCATOR:
                (offset,) = struct.unpack("<Q", locator[8:16])
                if offset < size:
                    fp.seek(offset)
                    record = fp.read(56)
                    if len(record) == 56 and record[:4] == ZIP64_END_RECORD:
                        entries, directory = struct.unpack("<QQ", record[32:48])
    return entries, directory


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


def open_zip(source, name=None):
    """zipfile.ZipFile(source) for reading, after check_zip."""
    check_zip(source, name)
    return zipfile.ZipFile(source)
