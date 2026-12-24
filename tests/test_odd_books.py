"""Books and documents with unusual or faulty parts, as they come from real libraries and programs.
Run with: python -m pytest"""
import io
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import mobi_to_fb2 as mobi  # noqa: E402
import zip_limits  # noqa: E402
from test_kindle import kindle_file  # noqa: E402
from test_limits import odt  # noqa: E402
from test_packed_limits import epub  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def fb2(body, notes="", declaration='<?xml version="1.0" encoding="utf-8"?>'):
    return (f'{declaration}<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
            'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>T</book-title>'
            f'<lang>ru</lang></title-info></description><body><section>{body}</section></body>{notes}</FictionBook>')


def text_of(path):
    return Path(path).read_text(encoding="utf-8")


def to_text(tmp_path, data, name="a.fb2", report=None):
    src = tmp_path / name
    src.write_bytes(data)
    out = tmp_path / (name + ".txt")
    m.convert_file(src, out, report=report)
    return text_of(out)


def word_xml(path):
    with zipfile.ZipFile(path) as zf:
        return zf.read("word/document.xml").decode("utf-8")


# ---------- reading ----------
def test_book_saying_windows_1251_but_saved_as_utf8(tmp_path):
    data = fb2("<p>Привет, мир. Хорошая погода.</p>", declaration='<?xml version="1.0" encoding="windows-1251"?>')
    report = []
    assert "Привет, мир. Хорошая погода." in to_text(tmp_path, data.encode("utf-8"), report=report)
    assert report == ["The book file had errors and was repaired: the text was read as utf-8, not as windows-1251 "
                      "as the file claims."]
    report = []  # a book really in windows-1251 is read as before, without a message
    assert "Привет, мир." in to_text(tmp_path, data.encode("cp1251"), "b.fb2", report)
    assert report == []


def test_book_in_windows_1251_whose_few_letters_happen_to_be_utf8(tmp_path):
    data = fb2("<p>Сё</p>", declaration='<?xml version="1.0" encoding="windows-1251"?>')
    data.encode("cp1251").decode("utf-8")  # valid UTF-8 by chance
    report = []
    assert "Сё" in to_text(tmp_path, data.encode("cp1251"), "c.fb2", report)
    assert report == []


def test_epub_page_with_web_character_codes(tmp_path):
    src = epub(tmp_path / "a.epub", [("one.xhtml", "<p>Текст&nbsp;с пробелами &mdash; тире &laquo;кавычки&raquo;.</p>")])
    root, warnings = m.fb2_source(src)
    assert "Текст\u00a0с пробелами — тире «кавычки»." in "".join(root.itertext())
    assert not warnings


def test_epub_page_written_as_an_old_web_page(tmp_path):
    page = ('<html><head><meta http-equiv="Content-Type" content="text/html; charset=windows-1251"><title>t</title>'
            '</head><body><h1>Два</h1><p>Старый HTML<br>без закрытия<p>второй абзац</body></html>').encode("cp1251")
    src = tmp_path / "b.epub"
    epub(src, [("one.xhtml", "<p>Первая страница</p>")])
    with zipfile.ZipFile(src, "a") as zf:
        zf.writestr("OEBPS/two.html", page)
    opf = zipfile.ZipFile(src).read("OEBPS/content.opf").decode().replace(
        "</manifest>", '<item id="p9" href="two.html" media-type="text/html"/></manifest>').replace(
        "</spine>", '<itemref idref="p9"/></spine>')
    out = tmp_path / "c.epub"
    with zipfile.ZipFile(src) as old, zipfile.ZipFile(out, "w") as new:
        for info in old.infolist():
            new.writestr(info, opf if info.filename == "OEBPS/content.opf" else old.read(info))
    root = m.fb2_source(out)[0]
    paragraphs = [" ".join("".join(p.itertext()).split()) for p in root.iter(FB + "p")]
    assert paragraphs[-3:] == ["Старый HTML", "без закрытия", "второй абзац"]


def russian_zip(path, names):
    """A zip archive whose file names are in the Russian DOS encoding, as Windows' own "Compressed
    folder" writes them on a Russian computer (and not marked as UTF-8)."""
    original = zipfile.ZipInfo._encodeFilenameFlags

    def dos_names(self):
        try:
            return self.filename.encode("cp866"), self.flag_bits & ~0x800
        except UnicodeEncodeError:
            return original(self)
    zipfile.ZipInfo._encodeFilenameFlags = dos_names
    try:
        with zipfile.ZipFile(path, "w") as zf:
            for name, data in names:
                zf.writestr(name, data)
    finally:
        zipfile.ZipInfo._encodeFilenameFlags = original
    return path


def test_russian_names_in_a_windows_zip_archive(tmp_path):
    src = russian_zip(tmp_path / "книги.zip", [("Война и мир.fb2", fb2("<p>Текст</p>")),
                                               ("Папка/Ёлка.fb2", fb2("<p>Ёлка</p>"))])
    plan = m.plan_batch(m.find_books([src]), tmp_path / "out", "txt")
    assert {out.name for _, out, _ in plan} == {"Война и мир.txt", "Ёлка.txt"}
    done, _, failed = m.convert_many(plan)
    assert len(done) == 2 and not failed


def test_archive_with_damaged_names_is_refused_with_a_message(tmp_path):
    original = zipfile.ZipInfo._encodeFilenameFlags
    zipfile.ZipInfo._encodeFilenameFlags = lambda self: (self.filename.encode("cp866"), self.flag_bits | 0x800)
    try:
        with zipfile.ZipFile(tmp_path / "bad.zip", "w") as zf:
            zf.writestr("Война.fb2", fb2("<p>Текст</p>"))
    finally:
        zipfile.ZipInfo._encodeFilenameFlags = original
    plan = m.plan_batch(m.find_books([tmp_path / "bad.zip"]), tmp_path / "out", "txt")
    done, _, failed = m.convert_many(plan)
    assert not done and "names of the files inside are damaged" in str(failed)


@pytest.mark.parametrize("name", ["Война и мир.fb2", "Ёлка.fb2", "тип сила.fb2", "café.fb2", "naïve.fb2",
                                  "Part — 1.fb2", "plain.fb2"])
def test_file_names_in_archives(name):
    for encoding in ("cp866", "utf-8", "cp437"):
        try:
            raw = name.encode(encoding)
        except UnicodeEncodeError:
            continue
        assert zip_limits.file_name(raw.decode("cp437")) == name


def test_unknown_parts_keep_their_text(tmp_path):
    report = []
    text = to_text(tmp_path, fb2("<p>До.</p><foo><p>Внутри.</p></foo><div>Просто текст</div>"
                                 "<p>После <bar>слово</bar> конец.</p>").encode("utf-8"), report=report)
    assert [line for line in text.splitlines()[-4:]] == ["До.", "Внутри.", "Просто текст", "После слово конец."]
    assert report == ["Parts of the book with names that FB2 does not have (<bar>, <div>, <foo>) were read "
                      "as ordinary text."]


def test_paragraphs_inside_a_paragraph(tmp_path):
    report = []
    text = to_text(tmp_path, fb2("<p>Начало <p>Первый.</p><p>Второй <emphasis>курсив</emphasis>.</p> хвост</p>"
                                 "<p>Третий.</p>").encode("utf-8"), report=report)
    assert text.splitlines()[-5:] == ["Начало", "Первый.", "Второй курсив.", "хвост", "Третий."]
    assert report == ["Paragraphs inside paragraphs were made paragraphs of their own."]


def test_ordinary_books_are_not_changed_by_the_repairs():
    root = m.ET.fromstring(fb2("<p>A <emphasis>b</emphasis></p><poem><stanza><v>c</v></stanza></poem>"))
    before = m.ET.tostring(root)
    assert m.tidy_blocks(root) == []
    assert m.ET.tostring(root) == before


def test_rtf_characters_outside_the_basic_range(tmp_path):
    src = tmp_path / "a.rtf"
    src.write_bytes(b"{\\rtf1\\ansi\\uc1 A \\u-10179?\\u-8704? B \\u-10179?x C\\par}")
    m.convert_file(src, tmp_path / "a.txt")
    assert text_of(tmp_path / "a.txt").splitlines()[-1] == "A \U0001F600 B \ufffdx C"


# ---------- writing ----------
NOTES = ('<body name="notes"><section id="n1"><title><p>1</p></title><p>Первая сноска.</p></section>'
         '<section id="n2"><title><p>2</p></title><p>Вторая сноска.</p></section></body>')


@pytest.mark.parametrize("fmt", ["docx", "odt", "rtf"])
def test_note_link_without_the_note_mark_is_a_footnote(tmp_path, fmt):
    src = tmp_path / "a.fb2"
    src.write_text(fb2('<p>Текст<a l:href="#n1" type="note">[1]</a> и<a l:href="#n2">[2]</a>.</p>', NOTES),
                   encoding="utf-8")
    out = m.convert_file(src, tmp_path / f"a.{fmt}")
    if fmt == "docx":
        xml = word_xml(out)
        assert xml.count("w:footnoteReference") == 2 and "[2]" not in xml
    elif fmt == "odt":
        xml = zipfile.ZipFile(out).read("content.xml").decode("utf-8")
        assert xml.count("<text:note ") == 2 and "[2]" not in xml
    else:
        data = out.read_text(encoding="ascii", errors="replace")
        assert data.count("\\footnote") == 2 and "[2]" not in data


@pytest.mark.parametrize("fmt", ["docx", "odt", "rtf"])
def test_links_inside_the_book_are_clickable(tmp_path, fmt):
    src = tmp_path / "a.fb2"
    src.write_text(fb2('<p>См. <a l:href="#ch2">вторую главу</a>.</p></section><section id="ch2">'
                       '<title><p>Глава 2</p></title><p>Текст.</p>'), encoding="utf-8")
    out = m.convert_file(src, tmp_path / f"a.{fmt}")
    if fmt == "docx":
        xml = word_xml(out)
        assert 'w:anchor="_Fb2Link_1"' in xml and 'w:name="_Fb2Link_1"' in xml
    elif fmt == "odt":
        xml = zipfile.ZipFile(out).read("content.xml").decode("utf-8")
        assert 'xlink:href="#_Fb2Link_1"' in xml and 'text:bookmark-start text:name="_Fb2Link_1"' in xml
    else:
        data = out.read_text(encoding="ascii", errors="replace")
        assert 'HYPERLINK \\\\l "_Fb2Link_1"' in data and "bkmkstart _Fb2Link_1" in data


@pytest.mark.parametrize("fmt", ["docx", "odt", "rtf"])
def test_note_links_lead_to_the_notes_kept_at_the_end(tmp_path, fmt):
    src = tmp_path / "a.fb2"
    src.write_text(fb2('<p>Текст<a l:href="#n1" type="note">[1]</a> и<a l:href="#n2">[2]</a>.</p>', NOTES),
                   encoding="utf-8")
    out = m.convert_file(src, tmp_path / f"a.{fmt}", options=m.Options(footnotes=False))
    if fmt == "docx":
        xml = word_xml(out)
        assert "w:footnoteReference" not in xml
        assert xml.count('w:anchor="_Fb2Link_') == 2 and xml.count('w:bookmarkStart w:id="10000') == 2
        assert xml.count('<w:vertAlign w:val="superscript"/>') >= 2
    elif fmt == "odt":
        xml = zipfile.ZipFile(out).read("content.xml").decode("utf-8")
        assert "<text:note " not in xml and xml.count('xlink:href="#_Fb2Link_') == 2
    else:
        data = out.read_text(encoding="ascii", errors="replace")
        assert "\\footnote" not in data and data.count('HYPERLINK \\\\l "_Fb2Link_') == 2


def test_markdown_links_inside_the_book(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text(fb2('<p>См. <a l:href="#ch2">вторую главу</a> и <a l:href="#nowhere">пустую</a>.</p></section>'
                       '<section id="ch2"><title><p>Глава 2</p></title><p id="p2">Текст.</p>'
                       '<table><tr><td><a l:href="#p2">абзац</a></td><td>x</td></tr></table>'), encoding="utf-8")
    text = m.convert_file(src, tmp_path / "a.md").read_text(encoding="utf-8")
    assert "[вторую главу](#fb2-ch2)" in text and '<a id="fb2-ch2"></a>' in text
    assert text.index('<a id="fb2-ch2"></a>') < text.index("# Глава 2")
    assert '<a href="#fb2-p2">абзац</a>' in text and '<a id="fb2-p2"></a>' in text
    assert " пустую." in text and "nowhere" not in text  # a link to a place the book does not have


def test_markdown_link_to_a_place_without_an_anchor_stays_plain_text(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text(fb2('<title><p id="t">Заголовок</p></title><p>См. <a l:href="#t">заголовок</a>.</p>'),
                   encoding="utf-8")
    text = m.convert_file(src, tmp_path / "a.md").read_text(encoding="utf-8")
    assert "См. заголовок." in text and "fb2-t" not in text


def test_link_to_an_id_given_twice_has_one_bookmark(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text(fb2('<p id="x">Один</p><p id="x">Два</p><p><a l:href="#x">туда</a></p>'), encoding="utf-8")
    xml = word_xml(m.convert_file(src, tmp_path / "a.docx"))
    assert xml.count('w:name="_Fb2Link_1"') == 1


def test_soft_hyphens_are_word_optional_hyphens(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text(fb2("<p>При\u00adмер мяг\u00adко</p>"), encoding="utf-8")
    xml = word_xml(m.convert_file(src, tmp_path / "a.docx"))
    assert "<w:t>При</w:t><w:softHyphen/><w:t>мер мяг</w:t><w:softHyphen/><w:t>ко</w:t>" in xml
    assert "\u00ad" not in xml


def test_epub_from_a_book_with_the_same_id_twice(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text(fb2('<p id="x">Один</p><p id="x">Два</p><p><a l:href="#x">туда</a></p>',
                       '<body name="notes"><section id="n"><p>a</p></section><section id="n"><p>b</p></section>'
                       '</body>'), encoding="utf-8")
    out = m.convert_file(src, tmp_path / "a.epub")
    import re
    with zipfile.ZipFile(out) as zf:
        for name in zf.namelist():
            if name.endswith(".xhtml"):
                ids = re.findall(r'\sid="([^"]+)"', zf.read(name).decode("utf-8"))
                assert len(ids) == len(set(ids)), name


# ---------- small ones ----------
def test_word_file_whose_picture_is_missing(tmp_path):
    from docx import Document
    from test_fb2_to_docx import png
    doc = Document()
    doc.add_paragraph("Before")
    doc.add_picture(io.BytesIO(png(8, 8)))
    doc.add_paragraph("After")
    doc.save(tmp_path / "full.docx")
    src = tmp_path / "a.docx"
    with zipfile.ZipFile(tmp_path / "full.docx") as old, zipfile.ZipFile(src, "w") as new:
        for info in old.infolist():
            if not info.filename.startswith("word/media/"):
                new.writestr(info, old.read(info))
    report = []
    m.convert_file(src, tmp_path / "a.txt", report=report)
    assert text_of(tmp_path / "a.txt").split()[-2:] == ["Before", "After"]
    assert any("is not stored in the Word file" in w for w in report)


def test_strict_word_file_gets_the_plain_message(tmp_path):
    from docx import Document
    Document().save(tmp_path / "plain.docx")
    src = tmp_path / "a.docx"
    with zipfile.ZipFile(tmp_path / "plain.docx") as old, zipfile.ZipFile(src, "w") as new:
        for info in old.infolist():
            data = old.read(info).replace(b"http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                                          b"http://purl.oclc.org/ooxml/wordprocessingml/main")
            if info.filename == "_rels/.rels":
                data = data.replace(b"http://schemas.openxmlformats.org/package/2006/relationships/metadata/"
                                    b"core-properties", b"http://purl.oclc.org/ooxml/officeDocument/relationships/"
                                                        b"metadata/core-properties")
            new.writestr(info, data)
    with pytest.raises(m.ConversionError, match="Strict Open XML"):
        m.convert_file(src, tmp_path / "a.fb2")


def test_kindle_book_with_one_damaged_part(tmp_path, monkeypatch):
    text = b"<html><body>" + b"".join(b"<p>Paragraph %d of the book.</p>" % i for i in range(400)) + b"</body></html>"
    src = tmp_path / "a.mobi"
    src.write_bytes(kindle_file(text))
    unpack, calls = mobi.palmdoc_unpack, []

    def second_damaged(data):
        calls.append(1)
        if len(calls) == 2:
            raise mobi.MobiError("it is damaged")
        return unpack(data)
    monkeypatch.setattr(mobi, "palmdoc_unpack", second_damaged)
    report = []
    m.convert_file(src, tmp_path / "a.txt", report=report)
    result = text_of(tmp_path / "a.txt")
    assert "Paragraph 0 of the book." in result and "Paragraph 399 of the book." in result
    assert "1 part(s) of the book's text are damaged, so some text is missing." in report


def test_odt_picture_linked_outside_the_file(tmp_path):
    src = odt(tmp_path / "a.odt", '<text:p>Text<draw:frame><draw:image xlink:href="../picture.png"/>'
                                  '</draw:frame></text:p><text:p>Web<draw:frame><draw:image '
                                  'xlink:href="https://example.org/a.png"/></draw:frame></text:p>')
    report = []
    m.convert_file(src, tmp_path / "a.fb2", report=report)
    assert '1 picture(s) are only linked to, outside the file, so they were left out: "picture.png".' in report
    assert "1 picture(s) are on the internet, not on this computer, so they were left out." in report
    assert not any("such as SVG" in w for w in report)


# ---------- messages in Russian ----------
@pytest.mark.parametrize("english,russian", [
    ("Parts of the book with names that FB2 does not have (<div>) were read as ordinary text.",
     "Элементы книги, которых нет в формате FB2 (<div>), прочитаны как обычный текст."),
    ("Paragraphs inside paragraphs were made paragraphs of their own.",
     "Абзацы, вложенные в другие абзацы, стали отдельными абзацами."),
    ("2 part(s) of the book's text are damaged, so some text is missing.",
     "Повреждённых частей текста книги: 2; часть текста пропала."),
    ('1 picture(s) are only linked to, outside the file, so they were left out: "a.png".',
     'Рисунки, на которые файл только ссылается (они хранятся вне файла), пропущены (всего: 1): "a.png".'),
])
def test_messages_in_russian(monkeypatch, english, russian):
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(english) == russian


# ---------- French and other Western European letters ----------
FRENCH = "Père Noël à Ça œuvre «garçon» où Été À l’île — fin"


@pytest.mark.parametrize("saved, declared", [("cp1252", "utf-8"), ("utf-8", "windows-1252"), ("cp1252", None),
                                             ("cp1252", "windows-1252")])
def test_french_book_in_any_encoding(tmp_path, saved, declared):
    head = f'<?xml version="1.0" encoding="{declared}"?>' if declared else '<?xml version="1.0"?>'
    text = to_text(tmp_path, fb2(f"<p>{FRENCH}</p>", declaration=head).encode(saved))
    assert FRENCH in text


def test_russian_book_saying_utf8_but_saved_as_windows_1251(tmp_path):
    text = to_text(tmp_path, fb2("<p>Привет, мир. Хорошая погода.</p>").encode("cp1251"))
    assert "Привет, мир. Хорошая погода." in text


@pytest.mark.parametrize("name", ["À la recherche.fb2", "Ôde.fb2", "Île déserte.fb2", "ÀÉÈÊÎÔÛÇ.fb2", "Été.fb2",
                                  "Mère Noël.fb2", "«Le Horla».fb2", "garçon où.fb2"])
def test_french_names_in_archives(name):
    for encoding in ("cp850", "utf-8"):
        assert zip_limits.file_name(name.encode(encoding).decode("cp437")) == name


# ---------- unusual books found by trying hard cases ----------
NOTE_CHAIN = ('<body name="notes"><section id="n1"><p>See note<a l:href="#n2" type="note">2</a>.</p></section>'
         '<section id="n2"><p>Second note.</p></section></body>')


@pytest.mark.parametrize("body", [
    '<p>One<a l:href="#n1" type="note">1</a>, two<a l:href="#n2" type="note">2</a>.</p>',  # a note points to a note
    '<table><tr><td>Cell<a l:href="#n1" type="note">1</a></td></tr></table><p>Text<a l:href="#n1" type="note">1</a>'
    '<a l:href="#n2" type="note">2</a>.</p>',  # a note mark in a table, and the same note later in the text
    '<p>One<a l:href="#n1" type="note">1</a>.</p>'])  # the note points on to a note never used in the text
def test_notes_that_point_to_notes_become_a_pdf(tmp_path, body):
    src = tmp_path / "notes.fb2"
    src.write_text(fb2(body, NOTE_CHAIN), encoding="utf-8")
    out = m.convert_file(src, tmp_path / "notes.pdf")
    assert out.read_bytes().startswith(b"%PDF")


@pytest.mark.parametrize("code", ["&#0;", "&#1;", "&#xD800;", "&#xFFFE;", "&#x110000;", "&#99999999999;"])
def test_codes_of_forbidden_characters_are_taken_out(tmp_path, code):
    report = []
    text = to_text(tmp_path, fb2(f"<p>Начало{code} и конец &#x44F;.</p>").encode("utf-8"), report=report)
    assert "Начало и конец я." in text
    assert report == ["The book file had errors and was repaired: 1 invisible control character(s) were removed."]


def test_text_paragraph_longer_than_ten_megabytes_is_kept_whole(tmp_path):
    src = tmp_path / "long.txt"
    src.write_text("слово " * 2_000_000 + "конец", encoding="utf-8")  # 12 million letters in one line
    report = []
    m.convert_file(src, tmp_path / "long.fb2", report=report)
    text = (tmp_path / "long.fb2").read_text(encoding="utf-8")
    assert text.count("слово") == 2_000_000 and "конец" in text and not report


def test_long_rtf_paragraph_is_read_quickly(tmp_path):
    import time
    src = tmp_path / "long.rtf"  # every Cyrillic letter is a code of its own in RTF
    src.write_text("{\\rtf1\\ansi " + "\\u1089?\\u1083?\\u1086?\\u1074?\\u1086? " * 100_000 + "\\par}", encoding="ascii")
    start = time.monotonic()
    m.convert_file(src, tmp_path / "long.fb2")
    assert time.monotonic() - start < 20
    assert (tmp_path / "long.fb2").read_text(encoding="utf-8").count("слово") == 100_000
