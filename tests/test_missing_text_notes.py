"""Text that is left out is told: main articles and menus of web pages, and the notes after a conversion."""

import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
import html_to_fb2 as h  # noqa: E402

LONG = "This is a sentence of the story that is certainly long enough to be read as running text and not as a menu. "
UNREAD = h.UNREAD
PICTURE = 'Picture "a.png" is missing from the book file, so it was left out.'


@pytest.fixture(autouse=True)
def english(monkeypatch):
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "en")


def text_and_notes(tmp_path, body):
    src = tmp_path / "page.html"
    src.write_text(f"<html><head><title>T</title></head><body>{body}</body></html>", encoding="utf-8")
    report = []
    m.convert_file(src, tmp_path / "page.txt", report=report)
    return (tmp_path / "page.txt").read_text(encoding="utf-8"), report


def paragraphs(word, count):
    return "".join(f"<p>{word}{n} {LONG}</p>" for n in range(count))


@pytest.mark.parametrize("tag", ["article", "main", 'div role="main"'])
def test_article_with_most_of_the_text_is_read_alone_and_this_is_told(tmp_path, tag):
    text, notes = text_and_notes(tmp_path, f"{paragraphs('before', 10)}<{tag}>{paragraphs('in', 40)}</{tag.split()[0]}>"
                                           f"<footer><p>after {LONG}</p></footer>")
    assert "in0" in text and "in39" in text and "before" not in text and "after" not in text
    assert notes == [h.PART_ONLY]


def test_no_note_about_a_footer_and_a_cookie_notice(tmp_path):
    text, notes = text_and_notes(tmp_path, f"<p>cookies {LONG * 3}</p><main>{paragraphs('in', 20)}</main>"
                                           f"<footer><p>address {LONG * 3}</p></footer>")
    assert "in19" in text and "cookies" not in text and "address" not in text and notes == []


def test_no_note_when_only_menus_and_short_lines_are_left_out(tmp_path):
    links = "".join(f'<li><a href="/{n}">A long link to another story of this site, number {n}</a></li>' for n in range(12))
    text, notes = text_and_notes(tmp_path, f"<nav><ul>{links}</ul></nav><ul>{links}</ul><main>{paragraphs('in', 5)}</main>"
                                           "<footer>Contact</footer>")
    assert "in4" in text and "another story" not in text and "Contact" not in text and notes == []


@pytest.mark.parametrize("tag", ["article", "main", 'div role="main"'])
def test_article_with_less_than_most_of_the_text_does_not_hide_the_rest(tmp_path, tag):
    text, notes = text_and_notes(tmp_path, f"<{tag}>{paragraphs('in', 10)}</{tag.split()[0]}>{paragraphs('out', 12)}")
    assert "in9" in text and "out0" in text and "out11" in text and notes == []


def test_menu_that_was_never_closed_keeps_the_text(tmp_path):
    text, notes = text_and_notes(tmp_path, f'<p>start</p><nav><a href="/">Home</a>{paragraphs("in", 30)}')
    assert "start" in text and "in0" in text and "in29" in text and notes == []


def test_large_ordinary_menu_is_left_out(tmp_path):
    links = "".join(f'<li><a href="/{n}">Books of the kind number {n}</a></li>' for n in range(60))
    text, notes = text_and_notes(tmp_path, f"<nav><ul>{links}</ul></nav>{paragraphs('in', 8)}")
    assert "in7" in text and "of the kind" not in text and notes == []


def test_running_text_in_links_comments_and_side_columns():
    root = h.parse_html(f"<html><body><p>{LONG}</p><p><a href='x'>{LONG}</a></p><p>short</p><aside><p>{LONG}</p></aside>"
                        f"<!-- {LONG} --></body></html>")
    letters = len(LONG.replace(" ", ""))
    assert h.running_text(root.find("body")) == letters
    assert h.running_text(root.find("body"), everywhere=True) == 2 * letters


@pytest.mark.parametrize("note", [
    UNREAD, f'Page "a.xhtml": {UNREAD}',
    'Page "a.xhtml" could not be read (it is bad), so it was left out.',
    'Page "a.xhtml" unpacks to far more than its size, so it was left out for safety.',
    "2 part(s) of the book's text are damaged, so some text is missing.",
    "2 page(s) are not stored in the book, so their text is missing: a.xhtml, b.xhtml.",
    "The PDF file is damaged: some of its text or pictures may be missing.",
    "Damaged page(s) could not be read: 3, 4.", "12 letter(s) of text written sideways were left out.",
    "3 formula(s) could not be read and were left out."])
def test_notes_about_lost_text_are_known_and_translated(note, monkeypatch):
    assert m.lost_and_other([PICTURE, note]) == ([note], [PICTURE])
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    russian = fb2_i18n.message(note)
    assert not any(word in russian for word in ("missing", "left out", "Page", "read"))


def test_command_line_tells_lost_text_first_and_again_at_the_end(tmp_path, monkeypatch, capsys):
    def convert(src, out, report=None, **more):
        report += [PICTURE, UNREAD] if src.name == "a.fb2" else [PICTURE]
        return out
    book = '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><body><section><p>x</p></section></body></FictionBook>'
    for name in ("a.fb2", "b.fb2"):
        (tmp_path / name).write_text(book, encoding="utf-8")
    monkeypatch.setattr(m, "convert_file", convert)
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", str(tmp_path)])
    m.main()
    lines = capsys.readouterr().err.splitlines()
    at = lines.index("Some text is missing:")
    assert lines[at + 1:at + 3] == [f"Warning: {UNREAD}", f"Warning: {PICTURE}"]
    assert lines[-3:] == ["Some text is missing in:", f"{tmp_path / 'a.fb2'}: {UNREAD}", "2 converted, 0 kept, 0 failed."]


def test_one_file_on_the_command_line_prints_its_notes_once(tmp_path, capsys):
    src = tmp_path / "book.fb2"
    src.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">'
                   '<body><section><p>x</p><image l:href="#no.png"/></section></body></FictionBook>', encoding="utf-8")
    for ending in (".docx", ".epub", ".pdf"):
        m.convert_file(src, tmp_path / f"book{ending}")
        assert capsys.readouterr().err.count("Warning: ") == 1


def test_window_names_lost_text_first_and_does_not_hide_it():
    gui = pytest.importorskip("fb2_gui")
    text = gui.report_text([PICTURE.replace("a.png", f"{n}.png") for n in range(30)] + [UNREAD])
    lines = text.splitlines()
    assert lines[0] == "The file was converted, but some text is missing:" and lines[2] == f"• {UNREAD}"
    assert "Other notes:" in lines and lines[-1] == "• …and 25 more."
    many = gui.report_text([f'Page "{n}.xhtml" could not be read (bad), so it was left out.' for n in range(40)])
    assert many.splitlines()[-1] == "• Text is also missing in 30 more places."
    assert gui.report_text([PICTURE]).splitlines() == ["The file was converted, with these notes:", "", f"• {PICTURE}"]


def test_window_after_many_files_is_short_and_names_lost_text_first():
    gui = pytest.importorskip("fb2_gui")
    notes = [(Path(f"{n}.epub"), [PICTURE, PICTURE]) for n in range(50)] + [(Path("bad.epub"), [PICTURE, UNREAD])]
    lost, other = gui.batch_report(notes)
    assert lost == ["Some text is missing in 1 file:", f"• bad.epub: {UNREAD}", ""]
    assert len(other) == 8 and other[2] == f"• 0.epub: {PICTURE} (+1 more)"
    assert other[-1] == "• Files with notes that are not shown here: 45."
    lost, _ = gui.batch_report([(Path(f"{n}.epub"), [UNREAD]) for n in range(25)])
    assert lost[0] == "Some text is missing in 25 files:" and lost[11] == "• Text is also missing in 15 more files."
    assert gui.batch_report([]) == ([], [])


def test_pages_that_an_epub_lists_but_does_not_hold_are_told(tmp_path):
    items = "".join(f'<item id="c{n}" href="c{n}.xhtml" media-type="application/xhtml+xml"/>' for n in range(14))
    refs = "".join(f'<itemref idref="c{n}"/>' for n in range(14))
    src = tmp_path / "book.epub"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("META-INF/container.xml", '<container><rootfiles><rootfile full-path="b.opf"/></rootfiles></container>')
        z.writestr("b.opf", f"<package><metadata/><manifest>{items}</manifest><spine>{refs}</spine></package>")
        z.writestr("c0.xhtml", "<html><body><p>The only page.</p></body></html>")
    report = []
    m.convert_file(src, tmp_path / "book.fb2", report=report)
    assert len(report) == 1 and report[0].startswith("13 page(s) are not stored") and "c1.xhtml, c2.xhtml" in report[0]
    assert m.lost_and_other(report) == (report, [])


def test_many_files_give_their_notes(tmp_path):
    for n in range(3):
        links = "<img src='no.png'>" if n else ""
        (tmp_path / f"{n}.html").write_text(f"<html><body><p>{LONG}{links}</p></body></html>", encoding="utf-8")
    notes = []
    plan = [(tmp_path / f"{n}.html", tmp_path / f"{n}.txt", None) for n in range(3)]
    done, _, failed = m.convert_many(plan, notes=notes)
    assert len(done) == 3 and not failed and [src.name for src, _ in notes] == ["1.html", "2.html"]


def test_new_window_texts_are_in_russian(monkeypatch):
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    for text in ("Text is also missing in {count} more places.", "Text is also missing in {count} more files.",
                 "Files with notes that are not shown here: {count}.", "Some text is missing in {count} files:"):
        russian = fb2_i18n.tr(text, count=7)
        assert "7" in russian and "missing" not in russian and "Files" not in russian
    assert fb2_i18n.message(h.PART_ONLY) != h.PART_ONLY


def test_a_page_of_a_title_and_pictures_is_no_empty_book(tmp_path):
    from PIL import Image
    for n in range(3):
        Image.new("RGB", (40 + n, 40), (n * 90, 0, 0)).save(tmp_path / f"{n}.png")
    src = tmp_path / "comic.html"
    src.write_text("<html><head><title>The Comic</title></head><body><h1>The Comic</h1><p>Ivan Petrov</p>"
                   + "".join(f"<p><img src='{n}.png'></p>" for n in range(3)) + "</body></html>", encoding="utf-8")
    root = m.fb2_source(src)[0]
    assert len(root.findall("{*}binary")) == 3 and len(list(root.find("{*}body").iter("{*}image"))) == 3
