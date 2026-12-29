"""The page numbers of the printed book, and sound and video, in EPUB books."""
import re
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402

PAGE = ('<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"><head><title>x</title></head>'
        "<body>%s</body></html>")
CONTAINER = ('<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="c.opf"/>'
             "</rootfiles></container>")
PLACES = (("one", "xii"), ("one", "2"), ("one", "3"), ("one", "4"), ("two", "5"))


def book(path, listed=False, sound="", more=""):
    """An EPUB book with printed pages: marked in the text, or only listed in the file with the contents."""
    def mark(number, tag="span"):
        return f'<a id="p{number}"></a>' if listed else f'<{tag} epub:type="pagebreak" id="p{number}" title="{number}"></{tag}>'
    one = (f'<h1>One</h1>{mark("xii", "div")}<p>First words go on {mark("2")}here.</p>{sound}{mark("3")}<ul><li><p>Item.</p></li></ul>'
           f'{mark("4")}')
    two = f'<h1>Two</h1><p>Some text.{mark("5")}</p>'
    nav = '<nav epub:type="toc"><ol><li><a href="one.xhtml">One</a></li><li><a href="two.xhtml">Two</a></li></ol></nav>'
    if listed:
        nav += '<nav epub:type="page-list"><ol>' + "".join(
            f'<li><a href="{name}.xhtml#p{number}">{number}</a></li>' for name, number in PLACES) + "</ol></nav>"
    items = "".join(f'<item id="{name}" href="{name}.xhtml" media-type="application/xhtml+xml"/>' for name in ("one", "two"))
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/epub+zip")
        zf.writestr("META-INF/container.xml", CONTAINER)
        zf.writestr("c.opf", '<package xmlns="http://www.idpf.org/2007/opf" version="3.0"><metadata xmlns:dc='
                    '"http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title><dc:language>en</dc:language></metadata><manifest>'
                    f'{items}{more}<item id="nav" href="nav.xhtml" properties="nav" media-type="application/xhtml+xml"/></manifest>'
                    '<spine><itemref idref="one"/><itemref idref="two"/></spine></package>')
        zf.writestr("one.xhtml", PAGE % one)
        zf.writestr("two.xhtml", PAGE % two)
        zf.writestr("nav.xhtml", PAGE % nav)
    return path


@pytest.mark.parametrize("listed", (False, True))
@pytest.mark.parametrize("before, after", ((".epub", ".kepub.epub"), (".kepub.epub", ".epub")))
def test_printed_pages_stay_in_an_e_book(tmp_path, listed, before, after):
    m.convert_file(book(tmp_path / f"a{before}", listed), tmp_path / f"b{after}")
    with zipfile.ZipFile(tmp_path / f"b{after}") as zf:
        nav, ncx = zf.read("OEBPS/nav.xhtml").decode(), zf.read("OEBPS/toc.ncx").decode()
        found = re.findall(r'<a href="([^"#]+)#(page-\d+)">([^<]+)</a>', nav)
        assert [number for _, _, number in found] == [number for _, number in PLACES]
        for name, place, number in found:
            assert f'<span epub:type="pagebreak" role="doc-pagebreak" id="{place}" aria-label="{number}">' in \
                zf.read("OEBPS/" + name).decode()
    assert ncx.count("<pageTarget ") == len(PLACES)


@pytest.mark.parametrize("ending", (".fb2", ".txt", ".docx", ".pdf", ".azw3", ".html"))
def test_other_results_have_no_trace_of_them(tmp_path, ending):
    m.convert_file(book(tmp_path / "a.epub"), tmp_path / f"b{ending}")
    if ending in (".fb2", ".txt", ".html"):
        text = (tmp_path / f"b{ending}").read_text(encoding="utf-8")
        assert "First words go on here." in text and "xii" not in text and "printed" not in text


def test_a_book_without_them_gets_no_list(tmp_path):
    path = book(tmp_path / "a.epub")
    with zipfile.ZipFile(path) as old, zipfile.ZipFile(tmp_path / "b.epub", "w") as new:
        for info in old.infolist():
            new.writestr(info, re.sub(rb'<(span|div) epub:type="pagebreak"[^>]*></\1>', b"", old.read(info)))
    m.convert_file(tmp_path / "b.epub", tmp_path / "c.kepub.epub")
    with zipfile.ZipFile(tmp_path / "c.kepub.epub") as zf:
        assert b"page-list" not in zf.read("OEBPS/nav.xhtml") and b"pageList" not in zf.read("OEBPS/toc.ncx")


def test_message_about_sound_and_video(tmp_path, monkeypatch):
    report = []
    sound = '<audio src="a.mp3">No sound here.</audio><p>x</p><video><source src="v.mp4"/></video>'
    more = '<item id="s" href="s.smil" media-type="application/smil+xml"/>'
    m.convert_file(book(tmp_path / "a.epub", sound=sound, more=more), tmp_path / "a.fb2", report=report)
    said = [note for note in report if "left out" in note]
    assert said == ["Sound and video were left out: 2.", "The recording of the book being read aloud was left out."]
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert [fb2_i18n.message(note) for note in said] == [
        "Пропущено звуковых записей и видео: 2.", "Аудиозапись чтения книги вслух пропущена."]
