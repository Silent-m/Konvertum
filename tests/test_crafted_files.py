"""Files made to trick the program: links to other folders, a result that is the book itself under
another name, and Kindle and old Word files whose inner tables would fill the memory.
Run with: python -m pytest"""
import os
import stat
import struct
import sys
import tracemalloc
from pathlib import Path
from types import SimpleNamespace

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import doc_to_fb2  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import mobi_to_fb2 as mobi  # noqa: E402
from test_fb2_to_docx import fb2  # noqa: E402


def peak_memory(action):
    """The most memory (in bytes) that action() takes while it runs, and what it returns or raises."""
    tracemalloc.start()
    try:
        try:
            result = action()
        except Exception as exc:  # noqa: BLE001 (the caller checks what was raised)
            result = exc
        return tracemalloc.get_traced_memory()[1], result
    finally:
        tracemalloc.stop()


# ---------- links ----------
@pytest.mark.parametrize("tag, link", [(0xA0000003, True), (0xA000000C, True), (0x9000001A, False), (None, True)],
                         ids=["junction", "symbolic link", "OneDrive file kept online", "unknown kind"])
def test_windows_links_are_known_on_every_python(monkeypatch, tag, link):
    info = SimpleNamespace(st_mode=stat.S_IFDIR, st_file_attributes=0x400)
    if tag is not None:
        info.st_reparse_tag = tag
    monkeypatch.setattr(m.os, "lstat", lambda path: info)
    assert m.is_link("C:\\books\\book_files") is link


def test_markdown_pictures_never_go_into_a_junction(tmp_path, monkeypatch):
    src = tmp_path / "book.fb2"
    src.write_text(fb2("<section><p>Hello</p></section>"), encoding="utf-8")
    (tmp_path / "book_files").mkdir()
    real_lstat = os.lstat

    def junction(path, *args, **kwargs):
        info = real_lstat(path, *args, **kwargs)
        if Path(path).name == "book_files":  # what Windows says about a junction to another folder
            return SimpleNamespace(st_mode=info.st_mode, st_file_attributes=0x410, st_reparse_tag=0xA0000003)
        return info

    monkeypatch.setattr(m.os, "lstat", junction)
    part_files = tmp_path / "part_files"
    part_files.mkdir()
    (part_files / "cover.png").write_bytes(b"new")
    part = tmp_path / "part.md"
    part.write_text("text", encoding="utf-8")
    with pytest.raises(m.ConversionError, match="not an ordinary folder"):
        m.put_in_place(part, tmp_path / "book.md", part_files)
    assert not (tmp_path / "book_files" / "cover.png").exists()


@pytest.mark.skipif(not hasattr(os, "link"), reason="hard links are needed")
def test_result_that_is_the_book_under_another_name_is_never_written_into(tmp_path, monkeypatch):
    src = tmp_path / "book.fb2"
    src.write_text(fb2("<section><p>Hello</p></section>"), encoding="utf-8")
    book = src.read_bytes()
    out = tmp_path / "book.txt"
    try:
        os.link(src, out)  # the same file under a second name
    except OSError:
        pytest.skip("this disk has no hard links")

    def refused(a, b):  # as Windows does while another program holds the file open
        raise PermissionError(13, "Permission denied")

    monkeypatch.setattr(m.os, "replace", refused)
    with pytest.raises(m.ConversionError, match=r"is the same file as another one on the disk \(a hard link\)"):
        m.convert_file(src, out)
    assert src.read_bytes() == book


def test_hard_link_message_in_russian(monkeypatch):
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    if True:
        text = fb2_i18n.message("C:\\a.txt is the same file as another one on the disk (a hard link) and could not "
                                "be replaced, so the result was not saved.")
    assert text.startswith("C:\\a.txt — тот же файл, что и другой файл на диске (жёсткая ссылка)")


# ---------- Kindle books ----------
HUFF = (b"HUFF" + struct.pack(">LLL", 24, 24, 24 + 1024) + b"\0" * 8
        + b"".join(struct.pack(">L", (255 << 8) | 0x80 | 8) for _ in range(256)) + b"\0" * 256)


def test_many_phrases_pointing_to_the_same_bytes_take_little_memory():
    """65,536 phrases of 32,766 bytes each, all the same bytes in a 128 KB record: copied one by one
    they would take 2 GB. (Every offset is 0x7FFE, which points into the list of offsets itself, where
    it also reads as the phrase's length.)"""
    n = 1 << 16
    record = b"CDIC" + struct.pack(">LLL", 16, n, 16) + struct.pack(">H", 0x7FFE) * n
    peak, table = peak_memory(lambda: mobi.HuffCdic([HUFF, record]))
    assert isinstance(table, mobi.HuffCdic) and len(table.phrases) == n
    assert peak < 30_000_000


def test_dictionary_with_too_many_phrases_is_refused():
    record = b"CDIC" + struct.pack(">LLL", 16, mobi.MAX_CDIC_PHRASES + 1, 1) + struct.pack(">HH", 4, 4) + b"\x80\x00"
    with pytest.raises(mobi.MobiError, match="packed text cannot be read"):
        mobi.HuffCdic([HUFF, record])


def test_book_details_are_counted():
    entry = struct.pack(">LL", 100, 8)  # the smallest detail there can be
    rec = b"EXTH" + struct.pack(">LL", 0, 0xFFFFFFFF) + entry * (mobi.MAX_EXTH + 5000)
    details = mobi.Mobi.read_exth(rec, 0, "utf-8")
    assert sum(len(values) for values in details.values()) == mobi.MAX_EXTH


@pytest.mark.parametrize("data", [b"\x01\x02\x03", b"\x01" * 100_000, b""], ids=["not ended", "far too long", "empty"])
def test_damaged_index_numbers_are_refused(data):
    with pytest.raises(ValueError):
        mobi.varint(data, 0)


def test_index_numbers():
    assert mobi.varint(b"\x81", 0) == (1, 1)
    assert mobi.varint(b"\x01\x80\x05", 0) == (128, 2)
    with pytest.raises(ValueError):
        mobi.varint(b"\x01\x80", 0, 1)  # the number goes on past the end of its entry


def test_index_entry_reads_only_its_own_bytes():
    """An entry that asks for 14 x 255 numbers but holds 3 bytes: the bytes after it are not read."""
    data = b"\x0e" + b"\x81" * 3 + b"\x81" * 100_000
    with pytest.raises(ValueError):
        mobi.tag_values(data, 0, 4, [(1, 255, 0x0F, 0)], 1)


def index_with(places, tags=1, name=b"a"):
    head = bytearray(192)
    head[:4] = b"INDX"
    struct.pack_into(">L", head, 4, 192)
    struct.pack_into(">L", head, 24, 1)
    head += b"TAGX" + struct.pack(">LL", 12 + 4 * tags, 1) + bytes([1, 0, 1, 0]) * tags
    record = bytearray(192)
    record[:4] = b"INDX"
    record += (bytes([len(name)]) + name + b"\0") * 3
    struct.pack_into(">LL", record, 20, len(record), len(places))
    record += b"IDXT" + b"".join(struct.pack(">H", 192 + p) for p in places)
    return [bytes(head), bytes(record)]


def test_index_is_read():
    assert mobi.read_index(index_with([0, 3, 6]), 0, "utf-8")[0] == [(b"a", {})] * 3


@pytest.mark.parametrize("records", [
    index_with([0] * 60000), index_with([0, 3, 6], tags=20000), index_with([0, 1, 2], name=b"a" * 200)],
    ids=["entries at one place", "too many kinds of values", "names that overlap"])
def test_index_made_to_fill_the_memory_is_refused(records):
    peak, result = peak_memory(lambda: pytest.raises(ValueError, mobi.read_index, records, 0, "utf-8"))
    assert peak < 10_000_000


# ---------- old Word documents ----------
def test_ole_file_whose_sector_table_repeats_takes_little_memory():
    """An old Word file of 1 MB whose list of table sectors names the same sector 250,000 times: read
    as it says, the table would hold 32 million numbers."""
    sectors = 2000
    header = bytearray(512)
    header[:8] = doc_to_fb2.OLE_SIGNATURE
    struct.pack_into("<HH", header, 0x1E, 9, 6)
    struct.pack_into("<IIIIIIII", header, 0x2C, 0xFFFFFFF, doc_to_fb2.END_OF_CHAIN, 0, 4096,
                     doc_to_fb2.END_OF_CHAIN, 0, 1, sectors - 1)
    struct.pack_into("<109I", header, 0x4C, *([0] * 109))
    body = bytearray(struct.pack("<128I", *([doc_to_fb2.FREE] * 128)))  # sector 0: the table
    for n in range(1, sectors):  # sectors 1 on: the list of table sectors, all naming sector 0
        body += struct.pack("<128I", *([0] * 127 + [n + 1 if n + 1 < sectors else doc_to_fb2.END_OF_CHAIN]))
    peak, result = peak_memory(lambda: doc_to_fb2.Compound(bytes(header + body), "old.doc"))
    assert isinstance(result, doc_to_fb2.DocumentError)
    assert peak < 20_000_000
