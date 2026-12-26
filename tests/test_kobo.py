"""Tests for making Kobo books (.kepub.epub). Run with: python -m pytest"""
import io
import re
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_kobo as k  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from test_kindle_writing import book  # noqa: E402

X = "{http://www.w3.org/1999/xhtml}"
BODY = ("<title><p>Книга</p></title><section><title><p>Глава</p></title><p>Первое предложение. Второе, "
        "г.\u00a0Москва! <strong>Жирный</strong> <emphasis>текст</emphasis><a l:href='#n1' type='note'>1</a>.</p>"
        "<empty-line/><p>Абзац.</p><table><tr><td>Ячейка</td></tr></table><image l:href='#p.png'/></section>")
NOTES = "<body name='notes'><section id='n1'><title><p>1</p></title><p>Текст примечания.</p></section></body>"


def picture(kind="PNG"):
    import base64
    data = io.BytesIO()
    Image.new("RGB", (30, 40), "red").save(data, kind)
    return base64.b64encode(data.getvalue()).decode()


def make(tmp_path, text, name="out.kepub.epub", options=None):
    src = tmp_path / "in.fb2"
    src.write_text(text, encoding="utf-8")
    return zipfile.ZipFile(m.convert_file(src, tmp_path / name, options=options))


def pages(z):
    opf = etree.fromstring(z.read("OEBPS/content.opf"))
    names = {i.get("id"): i.get("href") for i in opf.iter("{*}item")}
    order = [names[r.get("idref")] for r in opf.iter("{*}itemref")]
    return {name: etree.fromstring(z.read("OEBPS/" + name)) for name in order}


def spans(page):
    return [("".join(e.itertext()), e.get("id")) for e in page.iter(X + "span") if e.get("class") == "koboSpan"]


def test_every_sentence_and_picture_is_marked(tmp_path):
    z = make(tmp_path, book(BODY, notes=NOTES, binaries=f'<binary id="p.png" content-type="image/png">{picture()}</binary>'))
    assert z.testzip() is None and z.namelist()[0] == "mimetype"
    chapter = next(page for page in pages(z).values() if any(t == "Ячейка" for t, _ in spans(page)))
    assert spans(chapter) == [
        ("Глава", "kobo.1.1"), ("Первое предложение. ", "kobo.2.1"), ("Второе, г.\u00a0Москва! ", "kobo.2.2"),
        ("Жирный", "kobo.2.3"), (" ", "kobo.2.4"), ("текст", "kobo.2.5"), ("1", "kobo.2.6"), (".", "kobo.2.7"),
        (chapter.find(f".//{X}p[@class='empty-line']/{X}span").text, "kobo.3.1"), ("Абзац.", "kobo.4.1"),
        ("Ячейка", "kobo.5.1"), ("", "kobo.6.1")]
    assert chapter.find(f".//{X}img").getparent().get("class") == "koboSpan"


def test_pages_stand_in_the_two_blocks_and_ids_are_not_repeated(tmp_path):
    for page in pages(make(tmp_path, book(BODY, notes=NOTES))).values():
        outer, = page.find(X + "body")
        inner, = outer
        assert (outer.get("id"), inner.get("id")) == ("book-columns", "book-inner")
        ids = [e.get("id") for e in page.iter() if e.get("id")]
        assert len(ids) == len(set(ids))


@pytest.mark.parametrize("text", ["Да? Нет! Да…", "Он сказал: «Да!» И ушёл.", "これは本です。「はい。」次の文！", "no end", " "])
def test_sentences_keep_every_letter(text):
    assert "".join(k.sentences(text)) == text


def test_where_sentences_end():
    assert k.sentences("One. (Two!) Three") == ["One. ", "(Two!) ", "Three"]
    assert k.sentences("これは本です。「はい。」次") == ["これは本です。", "「はい。」", "次"]
    assert k.sentences("version 2.5 of a.b") == ["version 2.5 of a.b"]


def test_the_text_is_that_of_the_epub_book(tmp_path):
    kobo, epub = (pages(make(tmp_path, book(BODY, notes=NOTES), name)) for name in ("a.kepub.epub", "a.epub"))
    assert kobo.keys() == epub.keys()
    for name, page in kobo.items():
        assert "".join(page.find(X + "body").itertext()) == "".join(epub[name].find(X + "body").itertext())
        assert [a.get("href") for a in page.iter(X + "a")] == [a.get("href") for a in epub[name].iter(X + "a")]


def test_no_element_without_text_is_written_short(tmp_path):
    z = make(tmp_path, book("<section><title><p>A</p></title><p/><p>x</p><table><tr><td/></tr></table></section>"))
    for name in z.namelist():
        if name.endswith(".xhtml"):
            assert not re.search(rb"<(p|td|a|div|span|section)\b[^>]*/>", z.read(name))


def test_formulas_are_left_whole(tmp_path):
    src = tmp_path / "in.html"
    src.write_text('<p>Here <math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi><mo>=</mo><mn>2</mn></math>.</p>',
                   encoding="utf-8")
    z = zipfile.ZipFile(m.convert_file(src, tmp_path / "out.kepub.epub"))
    maths = [e for page in pages(z).values() for e in page.iter("{http://www.w3.org/1998/Math/MathML}math")]
    assert len(maths) == 1 and not any(e.get("class") == "koboSpan" for e in maths[0].iter())


def test_line_spacing_is_left_to_the_reader(tmp_path):
    z = make(tmp_path, book(BODY), options=m.Options(epub_spacing="double"))
    assert b"line-height" not in z.read("OEBPS/style.css")


def test_a_book_that_starts_with_text_gets_a_first_page(tmp_path):
    text = "<section><p>" + "Слово и дело. " * 50 + "</p></section>"
    first = list(pages(make(tmp_path, book(text), options=m.Options(title_page=False))).values())[0]
    assert "".join(first.find(X + "body").itertext()).strip() == ""
    first = list(pages(make(tmp_path, book(text))).values())[0]
    assert "Книга" in "".join(first.find(X + "body").itertext())


def test_a_gif_cover_becomes_png(tmp_path):
    z = make(tmp_path, book(BODY, cover="<coverpage><image l:href='#c.gif'/></coverpage>",
                            binaries=f'<binary id="c.gif" content-type="image/gif">{picture("GIF")}</binary>'))
    item, = [i for i in etree.fromstring(z.read("OEBPS/content.opf")).iter("{*}item")
             if i.get("properties") == "cover-image"]
    assert item.get("media-type") == "image/png" and z.read("OEBPS/" + item.get("href")).startswith(b"\x89PNG")
    assert pages(z)["cover.xhtml"].find(f".//{X}img").get("src") == item.get("href")


def test_names():
    assert m.default_output("a/novel.fb2.zip", "kepub") == Path("a/novel.kepub.epub")
    assert m.default_output("a/novel.kepub.epub") == Path("a/novel.fb2")
    assert m.default_output("a/novel.kepub.epub", "epub") == Path("a/novel.epub")
    assert m.with_format("a/b.kepub.epub", "docx") == Path("a/b.docx")
    assert m.with_format("a/b.docx", "kepub") == m.with_format("a/b.epub", "kepub") == Path("a/b.kepub.epub")
    assert [m.format_of(n) for n in ("a.KEPUB.EPUB", "a.epub", "a.kepub", "a")] == ["kepub", "epub", "", ""]


def test_what_can_become_a_kobo_book():
    assert "kepub" in m.formats_for("a.epub") and "epub" not in m.formats_for("a.epub")
    assert "epub" in m.formats_for("a.kepub.epub") and "kepub" not in m.formats_for("a.kepub.epub")
    for name in ("a.fb2", "a.docx", "a.azw3", "a.txt", "a.pdf"):
        assert "kepub" in m.formats_for(name)


def test_a_wrong_ending_is_explained(tmp_path):
    src = tmp_path / "in.fb2"
    src.write_text(book(BODY), encoding="utf-8")
    with pytest.raises(m.ConversionError, match=r"\.kepub\.epub"):
        m.convert_file(src, tmp_path / "out.kepub")


def test_kobo_book_back_to_fb2_and_epub(tmp_path):
    make(tmp_path, book(BODY, notes=NOTES))
    for name in ("back.fb2", "back.epub"):
        m.convert_file(tmp_path / "out.kepub.epub", tmp_path / name)
    text = (tmp_path / "back.fb2").read_text(encoding="utf-8")
    assert "Первое предложение. Второе, г.\u00a0Москва! <strong>Жирный</strong>" in text and 'type="note"' in text


def test_many_books_with_the_same_name(tmp_path):
    books = []
    for folder in ("a", "b"):
        (tmp_path / folder).mkdir()
        books.append(tmp_path / folder / "novel.fb2")
        books[-1].write_text(book(BODY), encoding="utf-8")
    plan = m.plan_batch(books, tmp_path / "out", "kepub")
    done, _, failed = m.convert_many(plan)
    assert not failed and [out.name for _, out in done] == ["novel.kepub.epub", "novel (2).kepub.epub"]
    assert sorted(p.name for p in (tmp_path / "out").iterdir()) == ["novel (2).kepub.epub", "novel.kepub.epub"]


def test_command_line(tmp_path, monkeypatch, capsys):
    src = tmp_path / "in.fb2"
    src.write_text(book(BODY), encoding="utf-8")
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", str(src), "-f", "kepub"])
    m.main()
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", str(src), str(tmp_path / "other.kepub.epub")])
    m.main()
    assert (tmp_path / "in.kepub.epub").is_file() and (tmp_path / "other.kepub.epub").is_file()
