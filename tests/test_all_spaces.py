"""The setting that keeps all spaces: rows of them and those at the start of a paragraph stay, in every kind of file in which
they can be seen and in every kind of result. Without it nothing changes (see test_spaces.py)."""
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import book_extras as extras  # noqa: E402
import fb2_to_docx as m  # noqa: E402

KEEP = m.Options(all_spaces=True)
FB2 = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
       '<description><title-info><book-title>Spaces</book-title><lang>en</lang></title-info></description>'
       '<body><section><title><p>  Chapter  one </p></title>{}</section></body>{}</FictionBook>')


def texts(path):
    """The paragraphs and cells of an FB2 file, with ~ for each hard space."""
    root = etree.parse(str(path)).getroot()
    return ["".join(p.itertext()).replace("\xa0", "~") for body in root.iter("{*}body")
            for p in body.iter("{*}p", "{*}v", "{*}td", "{*}th", "{*}subtitle")]


def read(tmp_path, name, content, options=KEEP):
    src, out = tmp_path / name, tmp_path / "read.fb2"
    if isinstance(content, str):
        src.write_text(content, encoding="utf-8")
    else:
        content.save(src)
    m.convert_file(src, out, options=options, report=[])
    return texts(out)


def word():
    doc = Document()
    doc.add_paragraph("    Set in.  Two   three.  ")
    p = doc.add_paragraph("x ")
    p.add_run(" bold ").bold = True
    p.add_run("  y")
    doc.add_paragraph("")
    cells = doc.add_table(1, 2).rows[0].cells
    cells[0].text, cells[1].text = "a  b", "   5"
    return doc


def test_word_file(tmp_path):
    assert read(tmp_path, "a.docx", word()) == ["~~~~Set in.~ Two~~ three.", "x~ bold~~ y", "a~ b", "~~~5"]
    assert read(tmp_path, "a.docx", word(), m.Options()) == ["Set in. Two three.", "x bold y", "a b", "5"]


@pytest.mark.parametrize("ext", ["odt", "rtf", "html", "epub", "azw3", "txt", "md"])
def test_results_keep_them_and_give_them_back(tmp_path, ext):
    src, out, back = tmp_path / "a.docx", tmp_path / f"b.{ext}", tmp_path / "back.fb2"
    word().save(src)
    m.convert_file(src, out, options=KEEP, report=[])
    m.convert_file(out, back, options=KEEP, report=[])
    found = texts(back)
    assert "~~~~Set in.~ Two~~ three." in found and "x~ bold~~ y" in found
    if ext == "txt":  # here they are ordinary ones
        assert "    Set in.  Two   three.\r\n" in out.read_bytes().decode()


def test_word_and_pdf_results(tmp_path):
    src = tmp_path / "a.txt"
    src.write_text("Total:    5\n\n    Set in  here\n", encoding="utf-8")
    m.convert_file(src, tmp_path / "a.docx", options=KEEP)
    xml = zipfile.ZipFile(tmp_path / "a.docx").read("word/document.xml").decode()
    assert "Total:    5<" in xml and ">    Set in  here<" in xml and "\xa0" not in xml
    from pypdfium2 import PdfDocument

    def left(options):
        m.convert_file(src, tmp_path / "a.pdf", options=options)
        pdf = PdfDocument(tmp_path / "a.pdf")
        page = pdf[0].get_textpage()
        at = page.search("Set").get_next()[0], page.search("5").get_next()[0]
        found = [page.get_charbox(n)[0] for n in at]
        page.close()
        pdf.close()
        return found
    kept, usual = left(KEEP), left(m.Options())
    assert kept[0] > usual[0] + 5 and kept[1] > usual[1] + 5


def test_text_file(tmp_path):
    text = "         Chapter 1\n\n    A  line , set in\nA\tB\n   - item\n\n        One   more.\n\n         * * *\n\nEnd.  \n"
    assert read(tmp_path, "a.txt", text) == [
        "Chapter 1", "~~~~A~ line , set in", "A~~~ B", "~~~- item", "~~~~~~~~One~~ more.", "* * *", "End."]


def test_text_file_with_broken_lines(tmp_path):
    one = ("     Once upon a time there was a line of text that goes on and\non over several lines with  two spaces "
           "in it, as people did\ntype in the old days, with an indent at every new paragraph.\n")
    found = read(tmp_path, "a.txt", one * 5)
    assert len(found) == 5 and set(found) == {"~~~~~" + " ".join(one.split()).replace("with two", "with~ two")}
    margin = "".join("     " + line.strip() + "\n" for line in one.splitlines()) + "\n"  # a margin is no indent
    assert set(read(tmp_path, "b.txt", margin * 5)) == {" ".join(one.split()).replace("with two", "with~ two")}


def test_fb2_and_markdown(tmp_path):
    book = FB2.format("<p>\n   Laid  out\n     over lines </p><p>  Set <strong> in</strong></p><p>a <code>b  c</code></p>",
                      '<body name="notes"><section id="n"><title><p>1</p></title><p>  Note  text</p></section></body>')
    src = tmp_path / "a.fb2"
    src.write_text(book, encoding="utf-8")
    from fb2_rules import Rules, using
    with using(Rules(all_spaces=True)):
        root = m.load_book(src)
    assert ["".join(p.itertext()).replace(extras.KEPT, "~") for p in root.iter() if m.local(p.tag) == "p"] == [
        "Chapter~ one", "Laid~ out over lines", "~~Set~ in", "a b  c", "1", "Note~ text"]
    text = "# A  head\n\nTwo  spaces  \nbroken,\n   and   wrapped\n\n1.  item  one\n\n| a  b | c   |\n|---|---|\n| 1 |   2 |\n"
    assert read(tmp_path, "a.md", text) == [
        "A~ head", "Two~ spaces", "broken, and~~ wrapped", "1. item~ one", "a~ b", "c", "1", "2"]


def test_web_pages_only_where_their_style_keeps_spaces(tmp_path):
    page = ('<html><body><p>  Two  spaces <b> x </b> y</p>{}<p>End</p></body></html>')
    assert read(tmp_path, "a.html", page.format('<p style="white-space: pre-wrap">  Two  <b>x</b></p>')) == [
        "Two spaces x y", "~~Two~ x", "End"]


@pytest.mark.parametrize("given, punctuation, wanted", [
    ("Hello  , world   !", "keep", "Hello~ , world~~ !"),
    ("Hello  , world   !  Yes", "all", "Hello, world!~ Yes"),
    ("Hello  , world   !", "commas", "Hello, world~~ !"),
    ("word  ,word", "all", "word, word"),
    ("<strong>word  </strong>  , x", "all", "word, x"),
])
def test_with_spaces_before_punctuation_marks(given, punctuation, wanted):
    root = etree.fromstring(f"<body><p>{given}</p></body>")
    m.tidy_spaces(root, punctuation, keep=True)
    m.harden_spaces(root)
    assert "".join(root.itertext()).replace(extras.KEPT, "~") == wanted


def test_with_dashes_and_replacements(tmp_path):
    options = m.Options(all_spaces=True, dashes=True, replacements=(("Total:   5", "Total:  6"),))
    assert read(tmp_path, "a.txt", "One  -  two\n-  Yes,  - he said.\nTotal:   5\n", options) == [
        "One~ —~ two", "—~ Yes,~ — he said.", "Total:~ 6"]


def test_command_line(tmp_path, monkeypatch):
    src, out = tmp_path / "a.txt", tmp_path / "a.md"
    src.write_text("One  two\n", encoding="utf-8")
    monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", "--all-spaces", str(src), str(out)])
    m.main()
    assert re.search("One\xa0 two", out.read_text(encoding="utf-8"))
    assert not m.Options().all_spaces


MIXED = "Two  three   10\xa0km row\xa0\xa0\xa0of hard  \xa0 mixed\xa0 , end"
SET_IN = "  \xa0Set in"


def mixed(tmp_path, ext, sign=""):
    """A file of the kind ext with ordinary and non-breaking spaces."""
    src = tmp_path / f"mixed.{ext}"
    if ext == "fb2":
        src.write_text(FB2.format(f"<p>{MIXED}{sign}</p><p>{SET_IN}</p>", ""), encoding="utf-8")
    elif ext in ("txt", "md"):
        src.write_text(f"{MIXED}{sign}\n\n" + ("" if ext == "md" else f"{SET_IN}\n\nEnd\n"), encoding="utf-8")
    else:
        doc = Document()
        doc.add_paragraph(MIXED + sign)
        doc.add_paragraph(SET_IN)
        first = tmp_path / "first.docx"
        doc.save(first)
        if ext == "docx":
            return first
        m.convert_file(first, src, options=KEEP, report=[])
    return src


def everything(path):
    """All the text of a result, as it is written there."""
    data = path.read_bytes()
    if data[:2] == b"PK":
        with zipfile.ZipFile(path) as z:
            data = b"".join(z.read(name) for name in z.namelist() if name.endswith(("ml", ".opf", ".ncx")))
    return data.decode("utf-8", errors="replace")


@pytest.mark.parametrize("ext", ["txt", "md", "docx", "odt", "rtf", "fb2"])
@pytest.mark.parametrize("result", ["txt", "docx", "odt", "rtf"])
def test_each_space_stays_of_its_kind(tmp_path, ext, result):
    if ext == result:
        return
    src, out = mixed(tmp_path, ext), tmp_path / f"out.{result}"
    m.convert_file(src, out, options=KEEP, report=[])
    if result == "txt":
        found = out.read_bytes().decode().split("\r\n")
    else:
        if result != "docx":
            m.convert_file(out, tmp_path / "again.docx", options=KEEP, report=[])
            out = tmp_path / "again.docx"
        found = [p.text for p in Document(out).paragraphs]
    assert MIXED in found
    assert ext == "md" or SET_IN in found


@pytest.mark.parametrize("ext", ["txt", "md", "docx", "odt", "rtf", "fb2"])
@pytest.mark.parametrize("result", ["fb2", "txt", "docx", "odt", "rtf", "html", "epub", "kepub.epub", "md"])
def test_the_sign_for_kept_spaces_is_never_seen(tmp_path, ext, result):
    """Not even if the source has that very sign: Unicode calls it and the em space the same."""
    if ext == result:
        return
    src, out, report = mixed(tmp_path, ext, f" a{extras.KEPT}b"), tmp_path / f"out.{result}", []
    m.convert_file(src, out, options=KEEP, report=report)
    text = everything(out)
    assert extras.KEPT not in text and "\\u8193" not in text and extras.KEPT not in "".join(report)
    assert f"a{extras.TWIN}b" in text or result == "rtf"
    m.convert_file(src, tmp_path / f"off.{result}", report=[])  # without the setting it is left alone
    assert f"a{extras.KEPT}b" in everything(tmp_path / f"off.{result}") or result == "rtf" or ext in ("odt", "rtf")


def test_non_breaking_spaces_at_the_ends_stay_as_without_the_setting(tmp_path):
    src = tmp_path / "a.fb2"
    src.write_text(FB2.format("<p>\xa0\xa0One\xa0</p><subtitle>\xa0Two \xa0 </subtitle>", ""), encoding="utf-8")
    for options in (KEEP, m.Options()):
        m.convert_file(src, tmp_path / "a.txt", options=options, report=[])
        text = (tmp_path / "a.txt").read_bytes().decode()
        assert "\xa0\xa0One\xa0\r\n" in text and "\r\n\xa0Two \xa0\r\n" in text


def test_a_failed_conversion_shows_no_sign(tmp_path):
    src = tmp_path / "a.txt"
    src.write_text("  One  two\n", encoding="utf-8")
    with pytest.raises(m.ConversionError) as problem:
        m.convert_file(src, tmp_path / "no" / "a.xyz", options=KEEP, report=[])
    assert extras.KEPT not in str(problem.value)


def test_a_picture_left_out_of_plain_text_leaves_one_space(tmp_path):
    src = tmp_path / "a.fb2"
    picture = '<image xmlns:l="http://www.w3.org/1999/xlink" l:href="#a.png"/>'
    src.write_text(FB2.format(f"<p>One {picture} two</p><p>{picture} Three  four</p>", ""), encoding="utf-8")
    for options, row in ((KEEP, "  "), (m.Options(), " ")):
        m.convert_file(src, tmp_path / "a.txt", options=options, report=[])
        assert f"One two\r\nThree{row}four\r\n" in (tmp_path / "a.txt").read_bytes().decode()


@pytest.mark.parametrize("kind", ["fb3", "html"])
def test_fb3_books_and_pages_that_keep_spaces(tmp_path, kind):
    if kind == "fb3":
        from test_fb3 import fb3
        src = tmp_path / "a.fb3"
        fb3(src, f'<section id="s"><title><p>One</p></title><p>{MIXED} a{extras.KEPT}b</p></section>')
    else:
        src = tmp_path / "a.html"
        src.write_text(f'<html><body><p>One</p><p style="white-space: pre-wrap">{MIXED} a{extras.KEPT}b</p></body></html>',
                       encoding="utf-8")
    m.convert_file(src, tmp_path / "a.docx", options=KEEP, report=[])
    assert f"{MIXED} a{extras.TWIN}b" in [p.text for p in Document(tmp_path / "a.docx").paragraphs]
    m.convert_file(src, tmp_path / "a.txt", options=KEEP, report=[])
    assert f"\r\n{MIXED} a{extras.TWIN}b\r\n" in (tmp_path / "a.txt").read_bytes().decode()
    for ext in ("fb2", "epub", "html", "md"):
        if ext != kind:
            m.convert_file(src, tmp_path / f"b.{ext}", options=KEEP, report=[])
            assert extras.KEPT not in everything(tmp_path / f"b.{ext}")
