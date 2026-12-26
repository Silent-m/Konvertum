"""Tests for reading Kindle books (.mobi, .prc, .azw3). Run with: python -m pytest

The books are made here by small writers of the two Kindle formats, so no book files are needed.
"""
import struct
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
import mobi_to_fb2 as mobi  # noqa: E402
from test_fb2_to_docx import png  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
XLINK = "{http://www.w3.org/1999/xlink}href"
NO = 0xFFFFFFFF


# ---------- writers ----------
def varint(value):
    out = [value & 0x7F]
    value >>= 7
    while value:
        out.append(value & 0x7F)
        value >>= 7
    out[0] |= 0x80
    return bytes(reversed(out))


def index_records(entries, tags):
    """An index (header record, data record and labels record) as the Kindle formats store it.
    entries: [(name bytes, {tag: [values]})]; tags: [(tag, values per entry, mask)];
    labels are given as str values of tag 3 and stored in the labels record."""
    labels, cncx = {}, bytearray()
    rows = []
    for name, values in entries:
        values = dict(values)
        if isinstance(values.get(3), str):
            text = values[3].encode("utf-8")
            labels[values[3]] = len(cncx)
            cncx += varint(len(text)) + text
            values[3] = [labels[values[3]]]
        control = 0
        data = b""
        for tag, per_entry, mask in tags:
            if tag in values:
                control |= mask
                data += b"".join(varint(v) for v in values[tag])
        rows.append(bytes([len(name)]) + name + bytes([control]) + data)
    tagx = b"TAGX" + struct.pack(">LL", 12 + 4 * (len(tags) + 1), 1) + b"".join(
        bytes([t, n, mask, 0]) for t, n, mask in tags) + bytes([0, 0, 0, 1])
    head = bytearray(b"INDX" + struct.pack(">13L", 192, 0, 0, 0, 0, 1, 0, 0, len(entries), 0, 0, 0, 1))
    head += b"\0" * (192 - len(head))
    head += tagx
    body = bytearray(b"INDX" + struct.pack(">13L", 192, 0, 1, 0, 0, len(entries), 0, 0, 0, 0, 0, 0, 0))
    body += b"\0" * (192 - len(body))
    offsets = []
    for row in rows:
        offsets.append(len(body))
        body += row
    idxt = len(body)
    body += b"IDXT" + b"".join(struct.pack(">H", o) for o in offsets)
    struct.pack_into(">L", body, 20, idxt)
    return [bytes(head), bytes(body), bytes(cncx) + b"\0"]


NCX_TAGS = [(1, 1, 1), (3, 1, 2), (4, 1, 4), (6, 2, 8), (21, 1, 16)]


def palmdoc_pack(data):
    """PalmDOC packing that writes only plain and copied-as-is bytes (enough to be read back)."""
    out = bytearray()
    i = 0
    while i < len(data):
        c = data[i]
        if c == 0 or 9 <= c <= 0x7F:
            out.append(c)
            i += 1
        else:
            run = data[i:i + 8]
            out.append(len(run))
            out += run
            i += len(run)
    return bytes(out)


def kindle_file(text, *, version=6, pictures=(), exth=(), title="Book", ncx=None, kf8=None,
                compression=2, encryption=0, cover=None, extra_flags=3, encoding=65001):
    """A whole Kindle book (bytes). text is the book's text (bytes); kf8 is (fdst, skeleton index,
    fragment index) records for a KF8 book; ncx the records of a table of contents."""
    chunks = [text[i:i + 4096] for i in range(0, len(text), 4096)] or [b""]
    records = [None]
    for chunk in chunks:
        packed = palmdoc_pack(chunk) if compression == 2 else chunk
        records.append(packed + (b"\0\x81" if extra_flags == 3 else b""))
    first_non_book = len(records)

    def add(recs):
        start = len(records)
        records.extend(recs)
        return start
    ncx_at = add(ncx) if ncx else NO
    first_image = add(list(pictures)) if pictures else NO
    fdst_at = skel_at = frag_at = NO
    if kf8:
        fdst, skel, frag = kf8
        fdst_at, skel_at, frag_at = add([fdst]), add(skel), add(frag)
    exth = list(exth)
    if cover is not None:
        exth.append((201, struct.pack(">L", cover)))
    exth_data = b"".join(struct.pack(">LL", kind, 8 + len(value)) + value for kind, value in exth)
    exth_block = b"EXTH" + struct.pack(">LL", 12 + len(exth_data), len(exth)) + exth_data
    header_length = 264
    rec0 = bytearray(16 + header_length)
    struct.pack_into(">HHLHHHH", rec0, 0, compression, 0, len(text), len(chunks), 4096, encryption, 0)
    rec0[16:20] = b"MOBI"
    for offset, value in ((20, header_length), (24, 2), (28, encoding), (36, version), (0x50, first_non_book),
                          (92, 0x19), (108, first_image), (112, NO), (116, 0), (128, 0x40),
                          (0xC0, fdst_at), (0xC4, 2 if kf8 else NO), (0xF4, ncx_at), (0xF8, frag_at),
                          (0xFC, skel_at)):
        struct.pack_into(">L", rec0, offset, value)
    struct.pack_into(">H", rec0, 0xF2, extra_flags)
    name = title.encode("utf-8")
    struct.pack_into(">LL", rec0, 84, len(rec0) + len(exth_block), len(name))
    records[0] = bytes(rec0) + exth_block + name + b"\0\0"
    header = bytearray(78 + 8 * len(records) + 2)
    header[:len(title.encode("ascii", "replace")[:31])] = title.encode("ascii", "replace")[:31]
    header[60:68] = b"BOOKMOBI"
    struct.pack_into(">H", header, 76, len(records))
    pos = len(header)
    for i, rec in enumerate(records):
        struct.pack_into(">LL", header, 78 + 8 * i, pos, i * 2)
        pos += len(rec)
    return bytes(header) + b"".join(records)


def mobi6_book(**kwargs):
    """An old-style (MOBI 6) book with two chapters, a note, a link, a picture and details."""
    html = ('<html><head><guide><reference type="toc" title="Contents" filepos=@toc@_____ /></guide></head><body>'
            '<p align="center"><font size="7"><b>Глава 1</b></font></p>'
            '<p>Первый абзац<sup><a filepos=@note@____>1</a></sup> и <a filepos=@ch2@_____>ссылка на главу 2</a>.</p>'
            '<p><img recindex="00001" /></p>'
            '<mbp:pagebreak/>@@ch2@@<p><font size="7"><b>Глава 2</b></font><br/><font size="5">Вторая</font></p>'
            '<p><b>Жирный</b> и <i>курсив</i> — «кавычки».</p>'
            '<mbp:pagebreak/>@@toc@@<p><a filepos=@ch1@_____>Глава 1</a></p>'
            '<mbp:pagebreak/>@@note@@<p>1. Текст сноски.</p>'
            '</body></html>').encode("utf-8")
    targets = {"ch1": html.index(b'<p align="center">')}
    for name in ("ch2", "toc", "note"):
        targets[name] = html.index(b"@@" + name.encode() + b"@@")
        html = html.replace(b"@@" + name.encode() + b"@@", b"")
    for name, pos in targets.items():  # the placeholders are as long as the numbers, so no place moves
        html = html.replace(("@%s@" % name).ljust(10, "_").encode(), b"%010d" % pos)
    exth = [(100, "Иван Петров".encode()), (101, "Издательство".encode()), (103, "Аннотация.".encode()),
            (105, "Фантастика".encode()), (106, b"2001-02-03"), (503, "Пример книги".encode()), (524, b"ru")]
    ncx = index_records([(b"00", {1: [targets["ch1"]], 3: "Глава 1", 4: [0]}),
                         (b"01", {1: [targets["ch2"]], 3: "Глава 2. Вторая", 4: [0]})], NCX_TAGS)
    return kindle_file(html, pictures=[png(30, 20), png(60, 80)], exth=exth, ncx=ncx, cover=1, **kwargs)


def kf8_book(drawing=b""):
    """A KF8 book (.azw3) of two pages, with a note link, a link to page 2, a picture and a style sheet; drawing is an
    SVG picture for a sentence of page 2."""
    css = b".b { font-weight: bold }"
    skeleton = (b'<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head>'
                b'<title>Part</title><link href="kindle:flow:0001?mime=text/css" rel="stylesheet" '
                b'type="text/css"/></head><body aid="0"></body></html>')
    bodies = [
        '<h1 aid="1">Первая глава</h1><p aid="2">Текст<a href="kindle:pos:fid:@1@:off:@o@">1</a>, '
        '<span class="b">важно</span>, <a href="kindle:pos:fid:0001:off:0000000000">дальше</a>.</p>'
        '<p><img src="kindle:embed:0001?mime=image/png"/></p>',
        '<h1 aid="3">Вторая глава</h1><p aid="4">Конец.</p>'
        '<aside id="fn1" epub:type="footnote" xmlns:epub="http://www.idpf.org/2007/ops"><p>Сноска.</p></aside>',
    ]
    if drawing:
        bodies[1] += '<p>Here <img alt="a + b" src="kindle:flow:0002?mime=image/svg+xml"/> is a sum.</p>'
    insert_at = skeleton.index(b"</body>")
    parts = [b"", b""]  # the pages as put together, for checking
    # the note sits in the second fragment, after "Конец.</p>"
    note_off = bodies[1].encode("utf-8").index(b"<aside")
    bodies[0] = bodies[0].replace("@1@", "0001").replace("@o@", "%010d" % 0)
    base32 = "0123456789ABCDEFGHIJKLMNOPQRSTUV"

    def b32(n, width):
        digits = ""
        while n:
            digits = base32[n % 32] + digits
            n //= 32
        return digits.rjust(width, "0")
    bodies[0] = bodies[0].replace("fid:0001:off:0000000000\">1", f"fid:0001:off:{b32(note_off, 10)}\">1")
    raw = b""
    skel_entries, frag_entries = [], []
    assembled = 0
    for n, body in enumerate(bodies):
        body = body.encode("utf-8")
        skel_entries.append((b"SKEL%07d" % n, {1: [1], 6: [len(raw), len(skeleton)]}))
        insert = assembled + insert_at
        frag_entries.append((b"%010d" % insert, {2: [0], 3: [n], 4: [n], 6: [0, len(body)]}))
        raw += skeleton + body
        parts[n] = skeleton[:insert_at] + body + skeleton[insert_at:]
        assembled += len(skeleton) + len(body)
    flow0 = len(raw)
    raw += css
    flows = [0, flow0, flow0, len(raw)]
    if drawing:
        raw += drawing
        flows += [flows[-1], len(raw)]
    fdst = b"FDST" + struct.pack(">LL", 12, len(flows) // 2) + struct.pack(f">{len(flows)}L", *flows)
    skel = index_records(skel_entries, [(1, 1, 1), (6, 2, 2)])
    frag = index_records(frag_entries, [(2, 1, 1), (3, 1, 2), (4, 1, 4), (6, 2, 8)])
    ncx = index_records([(b"00", {3: "Первая глава", 4: [0], 6: [0, 0]}),
                         (b"01", {3: "Вторая глава", 4: [0], 6: [1, 0]})], NCX_TAGS)
    exth = [(100, b"Anna Smith"), (503, b"KF8 Book"), (524, b"en")]
    return kindle_file(raw, version=8, pictures=[png(20, 10)], exth=exth, ncx=ncx,
                       kf8=(fdst, skel, frag), title="KF8 Book"), parts


def plain_text_book(text):
    """A plain-text Palm book (PalmDOC, as in many old .prc files)."""
    data = text.encode("cp1252")
    rec0 = struct.pack(">HHLHHHH", 2, 0, len(data), 1, 4096, 0, 0)
    rec1 = palmdoc_pack(data)
    header = bytearray(78 + 16 + 2)
    header[:9] = b"Old_story"
    header[60:68] = b"TEXtREAd"
    struct.pack_into(">H", header, 76, 2)
    struct.pack_into(">L", header, 78, len(header))
    struct.pack_into(">L", header, 86, len(header) + len(rec0))
    return bytes(header) + rec0 + rec1


def read(tmp_path, data, name="book.mobi"):
    src = tmp_path / name
    src.write_bytes(data)
    out = m.convert_file(src, tmp_path / "book.fb2")
    from lxml import etree
    return etree.parse(str(out)).getroot()


def texts(root, tag):
    return [" ".join("".join(el.itertext()).split()) for el in root.iter(FB + tag)]


# ---------- tests ----------
def test_palmdoc_unpack():
    # "abc" then a copy of 3 bytes from 3 back, then 0xC1 = space + "A", then a literal run
    data = b"abc" + struct.pack(">H", 0x8000 | (3 << 3) | 0) + b"\xc1" + b"\x02\xe9\xff"
    assert mobi.palmdoc_unpack(data) == b"abcabc A\xe9\xff"
    with pytest.raises(mobi.MobiError):
        mobi.palmdoc_unpack(struct.pack(">H", 0x8000 | (5 << 3)))  # a copy from before the start


def test_trailing_entries():
    assert mobi.trailing_size(b"text\0\x81", 3) == 2
    assert mobi.trailing_size(b"text\x01\x83", 2) == 3


def test_huffcdic():
    """A HUFF/CDIC table in which each byte value is an 8-bit code standing for one phrase."""
    phrases = [b"[%d]" % i for i in range(256)]
    dict1 = b"".join(struct.pack(">L", (255 << 8) | 0x80 | 8) for _ in range(256))
    dict2 = b"\0" * 256
    huff = b"HUFF" + struct.pack(">LLL", 24, 24, 24 + len(dict1)) + b"\0" * 8 + dict1 + dict2
    offsets, blob = [], b""
    for p in phrases:
        offsets.append(2 * 256 + len(blob))
        blob += struct.pack(">H", 0x8000 | len(p)) + p
    cdic = b"CDIC" + struct.pack(">LLL", 16, 256, 8) + b"".join(struct.pack(">H", o) for o in offsets) + blob
    unpack = mobi.HuffCdic([huff, cdic]).unpack
    # code c (8 bits) stands for phrase 255 - c
    assert unpack(bytes([255, 254, 0])) == b"[0][1][255]"


HUFF = (b"HUFF" + struct.pack(">LLL", 24, 24, 24 + 1024) + b"\0" * 8
        + b"".join(struct.pack(">L", (255 << 8) | 0x80 | 8) for _ in range(256)) + b"\0" * 256)


def cdic(count, bits, offsets, blob):
    return b"CDIC" + struct.pack(">LLL", 16, count, bits) + b"".join(struct.pack(">H", o) for o in offsets) + blob


@pytest.mark.parametrize("record", [
    cdic(1, 0xFFFFFFFF, [2], b"\x80\x01a"),  # far too many bits: 2**bits would be an enormous number
    cdic(0xFFFFFFFF, 16, [2], b"\x80\x01a"),  # far more phrases than the record holds
    cdic(0, 8, [], b""),  # no phrases left to read
    cdic(1, 0, [4000], b"\x80\x01a"),  # a phrase starting outside the record
    cdic(1, 0, [2], b"\x80\x40a"),  # a phrase running past the end of the record
], ids=["bits", "count", "none left", "offset", "length"])
def test_damaged_huffcdic_dictionary_is_refused(record):
    with pytest.raises(mobi.MobiError, match="packed text cannot be read"):
        mobi.HuffCdic([HUFF, record])


def test_huffcdic_phrases_made_of_phrases_are_limited(monkeypatch):
    """Phrases 1 to 20 each repeat phrase 0 (code 255) five times: each stays under the limit when
    unpacked, but all of them together would not."""
    monkeypatch.setattr(mobi, "MAX_TEXT_SIZE", 10_000)
    phrases = [b"x" * 1000] + [bytes([255] * 5)] * 20
    offsets, blob = [], b""
    for i, phrase in enumerate(phrases):
        offsets.append(2 * len(phrases) + len(blob))
        blob += struct.pack(">H", (0x8000 if i == 0 else 0) | len(phrase)) + phrase
    table = mobi.HuffCdic([HUFF, cdic(len(phrases), 8, offsets, blob)])
    with pytest.raises(mobi.TooLarge):
        for k in range(1, 21):  # code 255 - k stands for phrase k
            assert len(table.unpack(bytes([255 - k]))) == 5000
    assert table.unpacked <= 15_000


def test_mobi6_book(tmp_path):
    root = read(tmp_path, mobi6_book())
    assert texts(root, "book-title") == ["Пример книги"]
    assert texts(root, "first-name") [:1] == ["Иван"] and texts(root, "last-name")[:1] == ["Петров"]
    assert texts(root, "lang") == ["ru"]
    assert texts(root, "publisher") == ["Издательство"]
    assert "Аннотация." in texts(root, "annotation")[0]
    body = root.find(FB + "body")
    titles = [" ".join("".join(t.itertext()).split()) for t in body.iter(FB + "title")]
    assert titles == ["Глава 1", "Глава 2 Вторая"]
    # the note became a real FB2 note, and the link to chapter 2 still works
    note_links = [a for a in body.iter(FB + "a") if a.get("type") == "note"]
    assert len(note_links) == 1
    notes = [b for b in root.findall(FB + "body") if b.get("name") == "notes"]
    assert notes and "Текст сноски." in "".join(notes[0].itertext())
    link = next(a for a in body.iter(FB + "a") if "главу 2" in "".join(a.itertext()))
    target = link.get(XLINK).lstrip("#")
    assert any(el.get("id") == target and "Глава 2" in "".join(el.itertext()) for el in body.iter())
    assert "Жирный" in texts(root, "strong") and "курсив" in texts(root, "emphasis")
    # the picture is in the text, and the cover is the first picture
    assert len(list(body.iter(FB + "image"))) == 1
    assert root.find(f"{FB}description/{FB}title-info/{FB}coverpage/{FB}image") is not None
    # the contents page of the book is left out
    assert not any("Contents" in t for t in texts(root, "p"))


@pytest.mark.parametrize("compression", [1, 2])
def test_mobi6_without_packing_or_trailing_bytes(tmp_path, compression):
    root = read(tmp_path, mobi6_book(compression=compression, extra_flags=0 if compression == 1 else 3), "b.prc")
    assert "Глава 2 Вторая" in [" ".join("".join(t.itertext()).split()) for t in root.iter(FB + "title")]


def test_western_encoding_and_plain_text(tmp_path):
    html = "<html><body><p><font size=\"6\">Café</font></p><p>Naïve “quotes” — €5.</p></body></html>"
    root = read(tmp_path, kindle_file(html.encode("cp1252"), encoding=1252, title="Cafe"), "cafe.mobi")
    assert "Naïve “quotes” — €5." in texts(root, "p")
    assert [" ".join("".join(t.itertext()).split()) for t in root.iter(FB + "title")] == ["Café"]
    root = read(tmp_path, plain_text_book("First line of the story.\r\nSecond line, café.\r\n"), "old.prc")
    assert texts(root, "book-title") == ["Old story"]
    assert {"First line of the story.", "Second line, café."} <= set(texts(root, "p"))


def test_kf8_book(tmp_path):
    data, _ = kf8_book()
    root = read(tmp_path, data, "book.azw3")
    assert texts(root, "book-title") == ["KF8 Book"]
    body = root.find(FB + "body")
    titles = [" ".join("".join(t.itertext()).split()) for t in body.iter(FB + "title")]
    assert titles == ["Первая глава", "Вторая глава"]
    assert "важно" in texts(root, "strong")  # bold from the style sheet
    assert len(list(body.iter(FB + "image"))) == 1
    notes = [b for b in root.findall(FB + "body") if b.get("name") == "notes"]
    assert notes and "Сноска." in "".join(notes[0].itertext())
    link = next(a for a in body.iter(FB + "a") if "дальше" in "".join(a.itertext()))
    target = link.get(XLINK).lstrip("#")
    assert any(el.get("id") == target and "Вторая глава" in "".join(el.itertext()) for el in body.iter())


def test_kindle_to_other_formats(tmp_path):
    src = tmp_path / "Книга.mobi"
    src.write_bytes(mobi6_book())
    for fmt in ("docx", "txt", "html", "md", "epub"):
        assert m.default_output(src, fmt).name == f"Книга.{fmt}"
        out = m.convert_file(src, m.default_output(src, fmt))
        assert out.stat().st_size > 0
    assert "Текст сноски" in (tmp_path / "Книга.txt").read_text(encoding="utf-8")
    assert m.formats_for(src) == m.ALL_FORMATS  # also a newer Kindle book
    assert m.formats_for(tmp_path / "Книга.azw3") == m.KINDLE_FORMATS
    assert m.output_format(src, "docx") == "docx" and m.default_output(src).suffix == ".fb2"


def test_zipped_kindle_book(tmp_path):
    src = tmp_path / "book.mobi.zip"
    with zipfile.ZipFile(src, "w") as zf:
        zf.writestr("book.mobi", mobi6_book())
    assert m.is_kindle(src) and m.is_other(src)
    out = m.convert_file(src, tmp_path / "book.fb2")
    assert "Глава 1" in out.read_text(encoding="utf-8")
    several = tmp_path / "several.zip"
    with zipfile.ZipFile(several, "w") as zf:
        zf.writestr("a.mobi", mobi6_book())
        zf.writestr("b.prc", mobi6_book())
    books = m.find_books([several])
    assert [b.name for b in books] == ["a.mobi", "b.prc"]
    plan = m.plan_batch(books, tmp_path / "out", "docx")
    done, skipped, failed = m.convert_many(plan)
    assert len(done) == 2 and not failed


def test_kindle_errors(tmp_path):
    src = tmp_path / "bad.mobi"
    src.write_bytes(b"not a book" * 20)
    with pytest.raises(m.ConversionError, match="is not a Kindle book"):
        m.convert_file(src, tmp_path / "bad.fb2")
    src.write_bytes(mobi6_book(encryption=2))
    with pytest.raises(m.ConversionError, match=r"copy-protected \(DRM\)"):
        m.convert_file(src, tmp_path / "bad.fb2")
    data = bytearray(mobi6_book())
    del data[len(data) // 2:]  # half of the book is missing
    src.write_bytes(bytes(data))
    with pytest.raises(m.ConversionError, match="not a valid Kindle book"):
        m.convert_file(src, tmp_path / "bad.fb2")
    with pytest.raises(m.ConversionError, match="A Kindle book can be converted"):
        m.convert_file(tmp_path / "x.mobi", tmp_path / "x.fb3")
    assert m.KINDLE_SUFFIXES == mobi.KINDLE_SUFFIXES


def test_damaged_books_never_crash(tmp_path):
    """Damaged copies of the books give a ConversionError, never another kind of failure."""
    import random
    rng = random.Random(15)
    good = [mobi6_book(), kf8_book()[0]]
    for n in range(60):
        data = bytearray(good[n % 2])
        for _ in range(rng.randint(1, 30)):
            data[rng.randrange(len(data))] = rng.randrange(256)
        src = tmp_path / f"d{n}.mobi"
        src.write_bytes(bytes(data))
        try:
            m.convert_file(src, tmp_path / f"d{n}.fb2")
        except m.ConversionError:
            pass


def test_russian_messages():
    import fb2_i18n as i18n
    i18n.language = "ru"
    try:
        assert i18n.message(r"D:\a.mobi is copy-protected (DRM), so it cannot be read. "
                            "Only Kindle books without copy protection can be converted.").startswith(
            "Книга D:\\a.mobi защищена")
        assert "не книга Kindle" in i18n.message(r"D:\a.prc is not a Kindle book (.mobi, .prc, .azw or .azw3).")
        assert "повреждена" in i18n.message(r"D:\a.mobi is not a valid Kindle book: it is damaged.")
        assert i18n.tr("Kindle books") == "Книги Kindle"
    finally:
        i18n.language = "en"


def test_too_large_kindle_book_is_refused_before_reading(tmp_path, monkeypatch):
    monkeypatch.setattr(mobi, "MAX_KINDLE_SIZE", 1000)
    src = tmp_path / "big.mobi"
    src.write_bytes(mobi6_book() + b"\0" * 1000)
    monkeypatch.setattr(mobi.Path, "read_bytes", lambda self: pytest.fail("the whole file was read"))
    with pytest.raises(m.ConversionError, match="is too large to convert"):
        m.convert_file(src, tmp_path / "big.fb2")
    monkeypatch.undo()
    monkeypatch.setattr(mobi, "MAX_KINDLE_SIZE", 1000)
    zipped = tmp_path / "big.mobi.zip"
    with zipfile.ZipFile(zipped, "w") as zf:
        zf.writestr("big.mobi", mobi6_book() + b"\0" * 1000)
    with pytest.raises(m.ConversionError, match="is too large to convert"):
        m.convert_file(zipped, tmp_path / "big2.fb2")


def test_overlapping_parts_are_refused_before_they_are_copied(tmp_path):
    """Every other part claims to run from the start of the file almost to its end."""
    import tracemalloc
    count, size = 300, 200_000
    head = bytearray(b"x" * 32 + b"\0" * 28 + b"BOOKMOBI" + b"\0" * 8 + struct.pack(">H", count))
    for i in range(count):
        head += struct.pack(">LL", 1 if i % 2 == 0 else size - 1, 0)
    data = bytes(head) + b"\0" * (size - len(head))
    tracemalloc.start()
    try:
        with pytest.raises(mobi.MobiError, match="damaged"):
            mobi.Mobi(tmp_path / "a.mobi", data)
        peak = tracemalloc.get_traced_memory()[1]
    finally:
        tracemalloc.stop()
    assert peak < 5 * size  # not 150 copies of the file


def test_kindle_book_leaves_no_temporary_file(tmp_path, monkeypatch):
    import tempfile
    temp = tmp_path / "temp"
    temp.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(temp))
    src = tmp_path / "book.mobi"
    src.write_bytes(mobi6_book())
    m.convert_file(src, tmp_path / "book.fb2")
    assert list(temp.iterdir()) == []  # the EPUB made on the way is on disk only while it is read


def test_fb2_is_written_straight_to_the_file(tmp_path):
    from docx_to_fb2 import write_fb2
    src = tmp_path / "book.mobi"
    src.write_bytes(mobi6_book())
    root, _ = mobi.mobi_book(src)
    from lxml import etree
    write_fb2(root, tmp_path / "book.fb2")
    assert (tmp_path / "book.fb2").read_bytes() == etree.tostring(root, xml_declaration=True, encoding="utf-8",
                                                                  pretty_print=True)


def test_pdf_keeps_pictures_compact(tmp_path, monkeypatch):
    import tempfile
    temp = tmp_path / "temp"
    temp.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(temp))
    src = tmp_path / "book.mobi"
    src.write_bytes(mobi6_book())
    out = m.convert_file(src, tmp_path / "book.pdf", m.Options(pdf_maker="builtin"))
    data = out.read_bytes()
    assert b"/Subtype /Image" in data
    assert b"ASCII85Decode" not in data  # pictures and pages stored as they are, not a quarter larger as text
    assert list(temp.iterdir()) == []  # the pictures waited on disk only while the PDF was made
