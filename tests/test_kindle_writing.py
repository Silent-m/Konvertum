"""Tests for making Kindle books (.azw3). Run with: python -m pytest

The books are checked by reading them back, and by following their indexes and links through the raw file.
"""
import base64
import re
import struct
import sys
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_cancel  # noqa: E402
import fb2_kindle as k  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import mobi_to_fb2 as mobi  # noqa: E402
from test_fb2_to_docx import png  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def book(body, title="Книга", lang="ru", notes="", binaries="", cover=""):
    return (f'<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
            f'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><genre>sf</genre><author><first-name>Анна'
            f'</first-name><last-name>Петрова</last-name></author><book-title>{title}</book-title>{cover}'
            f'<lang>{lang}</lang></title-info></description><body>{body}</body>{notes}{binaries}</FictionBook>')


def make(tmp_path, text, options=None):
    src = tmp_path / "in.fb2"
    src.write_text(text, encoding="utf-8")
    out = m.convert_file(src, tmp_path / "out.azw3", options=options)
    return mobi.Mobi(out, out.read_bytes())


def pages(kindle):
    """(the whole text with the chunks put in, the places of the chunks, their lengths), checked on the way."""
    raw = kindle.text()
    h = kindle.header
    skeletons, _ = mobi.read_index(kindle.records, h["skel"], "utf-8")
    chunks, selectors = mobi.read_index(kindle.records, h["frag"], "utf-8")
    fdst = kindle.record(h["fdst"][0])
    assert fdst[:4] == b"FDST" and struct.unpack_from(">L", fdst, 16)[0] == struct.unpack_from(">L", fdst, 20)[0]
    whole, pos, n, places = b"", 0, 0, []
    for number, (_, values) in enumerate(skeletons):
        start, size = values[6][:2]
        assert start == pos
        page, base = raw[start:start + size], len(whole)
        pos += size
        for _ in range(values[1][0]):
            name, chunk = chunks[n]
            place, length = int(name), chunk[6][1]
            assert chunk[3] == [number] and chunk[4] == [n]
            aid = re.fullmatch(r"[PS]-//\*\[@aid='([0-9A-V]+)'\]", selectors[chunk[2][0]])[1]
            assert b'aid="%s"' % aid.encode() in page
            page = page[:place - base] + raw[pos:pos + length] + page[place - base:]
            places.append((place, length))
            pos += length
            n += 1
        etree.fromstring(page)  # each page is whole again
        whole += page
    assert n == len(chunks) and pos == struct.unpack_from(">L", fdst, 16)[0]
    return whole, places


def links(whole, places):
    """The text that each link leads to."""
    found = []
    for fid, off in re.findall(rb'href="kindle:pos:fid:([0-9A-V]{4}):off:([0-9A-V]{10})"', whole):
        place, length = places[int(fid, 32)]
        assert int(off, 32) < length
        found.append(whole[place + int(off, 32):][:200].decode("utf-8", "ignore").lstrip())
    return found


@pytest.mark.parametrize("data", [
    b"", b"a", b"the cat and the hat and the cat and the hat", "Однажды, в студёную зимнюю пору".encode() * 40,
    bytes(range(256)) * 16, b"a" * 4096, b" A B  C\x00\x01\x08\x09\x7f\x80\xff " * 100,
    b"abcX" + b"-" * 2050 + b"abcY" + b"abcXabcY" * 9])
def test_packing(data):
    packed = k.pack_text(data)
    assert mobi.palmdoc_unpack(packed) == data
    assert len(packed) <= len(data) * 9 // 8 + 1


def test_letters_cut_by_the_end_of_a_record():
    text = ("я" + "€" * 5000 + "😀" * 3000).encode()
    records = k.text_records(text)
    assert b"".join(mobi.palmdoc_unpack(r[:len(r) - mobi.trailing_size(r, 1)]) for r in records) == text
    for n, record in enumerate(records):  # with the rest of the cut letter, each record ends with a whole one
        size = record[-1] & 3
        piece = text[n * 4096:(n + 1) * 4096]
        begin = next(i for i in range(4) if piece[i] & 0xC0 != 0x80)
        (piece[begin:] + record[len(record) - 1 - size:-1]).decode("utf-8")


def test_large_index_is_divided():
    labels = k.Labels()
    entries = [(f"{n:010d}", {1: [n], 3: [labels.add(f"Глава {n} " + "о" * (n % 50))]}) for n in range(12000)]
    records = k.index_records(entries, [(1, 1, 1, 1), (3, 1, 2, 2)], labels)
    assert len(records) > 6 and max(map(len, records)) < 0x10000
    found, texts = mobi.read_index(records, 0, "utf-8")
    assert len(found) == 12000
    assert all(int(name) == n and values[1] == [n] and texts[values[3][0]] == f"Глава {n} " + "о" * (n % 50)
               for n, (name, values) in enumerate(found))


def test_book_is_read_back(tmp_path):
    pictures = {"c": base64.b64encode(png(30, 45)).decode(), "p": base64.b64encode(png(30, 40)).decode()}
    kindle = make(tmp_path, book(
        '<title><p>Книга</p></title><section><title><p>Часть 1</p></title><section id="s"><title><p>Глава 1</p></title>'
        '<p>Текст<a l:href="#n1" type="note">[1]</a> и <strong>жирный</strong> &amp; &lt;знаки&gt;.</p>'
        '<image l:href="#p.png"/></section><section><title><p>Глава 2</p></title><p>См. <a l:href="#s">главу 1</a> и '
        '<a l:href="https://example.com/?a=1&amp;b=2">сайт</a>.</p></section></section>'
        '<section><title><p>Часть 2</p></title><p>Конец.</p></section>',
        notes='<body name="notes"><section id="n1"><title><p>1</p></title><p>Сноска.</p></section></body>',
        cover='<coverpage><image l:href="#c.png"/></coverpage>',
        binaries="".join(f'<binary id="{n}.png" content-type="image/png">{data}</binary>' for n, data in pictures.items())))
    details = kindle.details()
    assert (details["title"], details["authors"], details["language"]) == ("Книга", ["Анна Петрова"], "ru")
    assert details["cover"] == 1 and len(kindle.pictures()) == 3  # the cover, the picture and the small cover
    assert kindle.header["exth"][501] == [b"PDOC"] and 113 not in kindle.header["exth"]
    whole, places = pages(kindle)
    assert [title for _, title, _ in kindle.toc("utf-8")] == ["Часть 1", "Глава 1", "Глава 2", "Часть 2", "Примечания"]
    assert [depth for _, _, depth in kindle.toc("utf-8")] == [1, 2, 2, 1, 1]
    assert [re.match(r"<(\w+)", target)[1] for target in links(whole, places)] == ["aside", "section", "a"]
    assert b'href="https://example.com/?a=1&amp;b=2"' in whole and b"epub:" not in whole

    root = etree.parse(str(m.convert_file(tmp_path / "out.azw3", tmp_path / "back.fb2"))).getroot()
    notes = root.findall(f"{FB}body[@name='notes']/{FB}section")
    assert ["".join(p.itertext()) for p in notes[0].iterfind(f"{FB}p")] == ["Сноска."]
    assert [a.get("type") for a in root.iter(f"{FB}a")][0] == "note"
    assert len(root.findall(f"{FB}binary")) == 2
    assert "Текст[1] и жирный & <знаки>." in ["".join(p.itertext()) for p in root.iter(f"{FB}p")]


def test_text_much_larger_than_a_chunk(tmp_path):
    """Long chapters, one endless paragraph and a long table are cut up, and links still lead to the right place."""
    rows = "".join(f'<tr><td>{n}</td><td>клетка {n}</td></tr>' for n in range(900))
    body = ('<section>' + "".join(f'<p id="p{n}">Абзац {n}. {"Слова &amp; слова. " * 9}</p>' for n in range(300))
            + "".join(f'<p><a l:href="#p{n}">{n}</a></p>' for n in range(300))
            + f'<p id="long">{"Без конца и без начала — " * 3000}<emphasis>конец</emphasis></p><table>{rows}</table>'
            '<p><a l:href="#long">к длинному</a></p></section>')
    kindle = make(tmp_path, book(body))
    whole, places = pages(kindle)
    assert len(places) > 30 and max(length for _, length in places) <= k.CHUNK_SIZE
    found = links(whole, places)
    assert all(re.match(rf'<p id="id\d+" aid="[0-9A-V]+">Абзац {n}\. ', target) for n, target in enumerate(found[:300]))
    assert found[300].startswith("Без конца")
    text = "".join("".join(etree.fromstring(re.sub(rb"^.*?<body", b"<body", page, flags=re.S)
                                            .replace(b"</html>", b"")).itertext())
                   for page in whole.split(b"<?xml")[1:] if b"<body" in page)  # a long chapter takes several pages
    assert "Без конца и без начала — " * 3000 + "конец" in text and "899клетка 899" in text


def test_links_do_not_lead_to_the_very_start_of_a_later_chunk(tmp_path):
    """Some readers take offset 0 for the start of the page."""
    kindle = make(tmp_path, book('<section>' + "".join(f'<p id="p{n}">{"слово " * 500}</p>' for n in range(20))
                                 + "".join(f'<p><a l:href="#p{n}">{n}</a></p>' for n in range(20)) + '</section>'))
    whole, places = pages(kindle)
    offsets = [int(off, 32) for off in re.findall(rb'href="kindle:pos:fid:....:off:(.{10})"', whole)]
    assert len(offsets) == 20 and offsets.count(0) <= 1


def test_large_part_is_divided_into_pages(tmp_path):
    part = "".join(f'<section id="c{n}"><title><p>Глава {n}</p></title><p>{"слово " * 3000}</p></section>'
                   for n in range(6))
    body = (f'<section><title><p>Часть</p></title>{part}</section><section id="bare">{part.replace('id="c', 'id="d')}</section>'
            '<section><p><a l:href="#c4">4</a> <a l:href="#bare">часть</a> <a l:href="#d5">5</a></p></section>')
    kindle = make(tmp_path, book(body))
    whole, places = pages(kindle)
    assert whole.count(b"<?xml") == 1 + 7 + 6 + 1
    found = links(whole, places)
    assert "Глава 4" in found[0] and "Глава 0" in found[1] and "Глава 5" in found[2]
    assert [title for _, title, _ in kindle.toc("utf-8")] == ["Часть", *(f"Глава {n}" for n in range(6))] + [
        f"Глава {n}" for n in range(6)]


@pytest.mark.parametrize("options", [
    m.Options(pictures=False), m.Options(title_page=False), m.Options(info_page=True), m.Options(toc_levels=1),
    m.Options(font="Georgia", text_look=True)])
def test_settings(tmp_path, options):
    kindle = make(tmp_path, book('<section><title><p>A</p></title><section><title><p>B</p></title><p>Text</p></section>'
                                 '</section>', lang="en"), options)
    whole, _ = pages(kindle)
    assert b"Text" in whole
    assert len(kindle.toc("utf-8")) == (1 if options.toc_levels == 1 else 2)
    assert (b'font-family: "Georgia"' in kindle.text()) == bool(options.font)


def test_book_without_chapters_title_or_language(tmp_path):
    kindle = make(tmp_path, book("<section><p>Только текст</p></section>", title="", lang=""))
    pages(kindle)
    assert len(kindle.toc("utf-8")) == 1 and kindle.details()["title"] == "Book"


def test_damaged_cover_is_no_obstacle(tmp_path):
    kindle = make(tmp_path, book("<section><p>Text</p></section>",
                                 cover='<coverpage><image l:href="#c.jpg"/></coverpage>',
                                 binaries='<binary id="c.jpg" content-type="image/jpeg">/9j/4AAQ</binary>'))
    pages(kindle)


def test_formula_becomes_text(tmp_path):
    src = tmp_path / "in.html"
    src.write_text("<html><body><p>So <math><mi>x</mi><mo>=</mo><mfrac><mn>1</mn><mn>2</mn></mfrac></math>.</p></body>"
                   "</html>", encoding="utf-8")
    out = m.convert_file(src, tmp_path / "out.azw3")
    whole, _ = pages(mobi.Mobi(out, out.read_bytes()))
    assert b"<math" not in whole and "So x = 1/2.".replace(" ", "") in whole.decode().replace(" ", "")


def test_cancel(tmp_path):
    fb2_cancel.REQUEST.set()
    try:
        with pytest.raises(m.Cancelled):
            make(tmp_path, book("<section><p>Text</p></section>"))
    finally:
        fb2_cancel.REQUEST.clear()
    assert not (tmp_path / "out.azw3").exists()


def test_genres_are_written_as_names(tmp_path):
    for lang, name in (("en", "Science fiction"), ("ru", "Научная фантастика")):
        kindle = make(tmp_path, book("<section><p>Text</p></section>", lang=lang))
        assert kindle.exth_text(105) == [name]
        root = m.fb2_source(tmp_path / "out.azw3")[0]
        assert [g.text for g in root.iter(FB + "genre")] == ["sf"]
    kindle = make(tmp_path, book("<section><p>Text</p></section>").replace("<genre>sf<", "<genre>own_code<"))
    assert kindle.exth_text(105) == ["own_code"]


def test_three_letter_language_codes_are_shortened(tmp_path):
    for long, short in (("rus", "ru"), ("eng", "en"), ("srp", "sr"), ("ru", "ru")):
        text = book("<section><title><p>One</p></title><p>Text</p></section>", lang=long)
        make(tmp_path, text)
        for kind in ("azw3", "epub", "docx"):
            root = m.fb2_source(m.convert_file(tmp_path / "in.fb2", tmp_path / f"out.{kind}"))[0]
            assert [e.text for e in root.iter(FB + "lang")] == [short]
