"""The records at the end of a zip archive that say how many files it lists: every record that Python's
zipfile could use is measured, so an archive cannot hide its real size behind a second, smaller record.
Run with: python -m pytest"""
import io
import struct
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import zip_limits  # noqa: E402

ENTRIES = 30  # more than the limit set below


@pytest.fixture(autouse=True)
def small_limit(monkeypatch):
    monkeypatch.setattr(zip_limits, "MAX_ZIP_ENTRIES", 20)


def archive(zip64=False, comment=b""):
    """A zip archive listing ENTRIES files; with zip64, also with the records of large archives."""
    buf = io.BytesIO()
    if zip64:
        limit = zipfile.ZIP_FILECOUNT_LIMIT
        zipfile.ZIP_FILECOUNT_LIMIT = 5  # what zipfile does for archives of more than 65,535 files
    try:
        with zipfile.ZipFile(buf, "w") as zf:
            for n in range(ENTRIES):
                zf.writestr(f"{n}.fb2", b"")
            zf.comment = comment
    finally:
        if zip64:
            zipfile.ZIP_FILECOUNT_LIMIT = limit
    return bytearray(buf.getvalue())


def end_record_at(data):
    return data.rfind(zip_limits.END_RECORD)


def refused(data):
    try:
        zip_limits.check_zip(io.BytesIO(bytes(data)))
    except zip_limits.ZipTooLarge:
        return True
    return False


def zipfile_sees(data):
    with zipfile.ZipFile(io.BytesIO(bytes(data))) as zf:
        return len(zf.infolist())


def test_plain_and_large_archive_records_are_measured():
    assert refused(archive()) and refused(archive(zip64=True))


def test_small_numbers_in_the_end_record_of_a_large_archive():
    """zipfile takes the numbers of the large-archive record whenever it is there."""
    data = archive(zip64=True)
    end = end_record_at(data)
    data[end + 8:end + 16] = struct.pack("<HHI", 1, 1, 46)  # one file, 46 bytes of table of contents
    assert zipfile_sees(data) == ENTRIES
    assert refused(data)


def test_end_record_whose_numbers_hold_its_own_signature():
    """The signature inside the record's own numbers must not make the record unreadable."""
    data = archive(zip64=True)
    end = end_record_at(data)
    data[end + 12:end + 16] = zip_limits.END_RECORD  # "size of the table of contents"
    assert zipfile_sees(data) == ENTRIES
    assert refused(data)


def test_signature_inside_the_comment():
    fake = zip_limits.END_RECORD + struct.pack("<HHHHIIH", 0, 0, 1, 1, 46, 0, 0)
    data = archive(comment=b"note " + fake + b" more")
    if not refused(data):  # zipfile takes the record in the comment too, and finds no files there
        with pytest.raises(zipfile.BadZipFile):
            zipfile_sees(data)


def test_large_archive_record_just_before_its_locator():
    """Older Pythons look for the large-archive record just before its locator, whatever the locator says."""
    data = archive(zip64=True)
    end = end_record_at(data)
    locator = end - 20
    data[locator + 8:locator + 16] = struct.pack("<Q", 0)  # points to the start of the archive
    try:
        zipfile_sees(data)
    except zipfile.BadZipFile:
        pass
    assert refused(data)


def test_ordinary_archives_are_not_refused(monkeypatch):
    monkeypatch.setattr(zip_limits, "MAX_ZIP_ENTRIES", 100)
    for data in (archive(), archive(zip64=True), archive(comment=b"a comment")):
        assert not refused(data)


def test_damaged_end_records_do_not_stop_the_check():
    for data in (b"", b"PK\x05\x06", b"x" * 100 + zip_limits.END_RECORD + b"\0" * 5):
        assert not refused(data)  # zipfile itself then reports the archive as damaged
