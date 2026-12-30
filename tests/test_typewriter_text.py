"""Text in a typewriter font is program code in ODT, RTF and old Word files too, and lines of verse stay set in."""
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
import book_extras as extras  # noqa: E402
import fb2_to_docx as m  # noqa: E402

LINES = ["def f(x):", "    if x:", "\treturn  x"]
WANTED = ["def f(x):", "    if x:", "    return  x"]
PROSE = "Some   ordinary text that is long enough to be the text of a book, with words in it."


def odt(path, body, styles=""):
    names = " ".join(f'xmlns:{key}="urn:oasis:names:tc:opendocument:xmlns:{value}:1.0"' for key, value in {
        "office": "office", "text": "text", "style": "style", "fo": "xsl-fo-compatible", "svg": "svg-compatible"}.items())
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        zf.writestr("content.xml", f"""<office:document-content {names}><office:font-face-decls>
            <style:font-face style:name="Mono" svg:font-family="'Liberation Mono'"/><style:font-face style:name="Serif" svg:font-family="Georgia"/>
            </office:font-face-decls><office:automatic-styles>
            <style:style style:name="C" style:family="paragraph"><style:text-properties style:font-name="Mono"/></style:style>
            <style:style style:name="T" style:family="text"><style:text-properties fo:font-family="Consolas"/></style:style>
            <style:style style:name="S" style:family="text"><style:text-properties style:font-name="Serif"/></style:style>{styles}
            </office:automatic-styles><office:body><office:text>{body}</office:text></office:body></office:document-content>""")
    return path


def rtf(path, body):
    path.write_text(r"{\rtf1\ansi\deff0{\fonttbl{\f0 Georgia;}{\f1\fmodern Courier New;}{\f2 Monotype Corsiva;}}" + body + "}", encoding="ascii")
    return path


def written(src, tmp_path, name="a.fb2"):
    m.convert_file(src, tmp_path / name)
    text = (tmp_path / name).read_text(encoding="utf-8")
    return text[text.index("<body"):] if name.endswith("fb2") else text


def spaced(line):
    lead = len(line) - len(line.lstrip(" "))
    return "<text:s text:c='%d'/>" % lead * bool(lead) + line[lead:].replace("\t", "<text:tab/>").replace("  ", " <text:s/>")


def code_lines(text):
    return re.findall(r"<p><code>(.*?)</code></p>", text)


@pytest.mark.parametrize("paragraphs", [True, False])
def test_code_in_an_odt_file(tmp_path, paragraphs):
    form = '<text:p text:style-name="C">%s</text:p>' if paragraphs else '<text:p><text:span text:style-name="T">%s</text:span></text:p>'
    src = odt(tmp_path / "a.odt", f"<text:p>{PROSE}</text:p>" + "".join(form % spaced(line) for line in LINES))
    text = written(src, tmp_path)
    assert code_lines(text) == WANTED and "Some ordinary text" in text


def test_other_words_amid_code_in_an_odt_file(tmp_path):
    src = odt(tmp_path / "a.odt", f'<text:p>{PROSE}</text:p><text:p text:style-name="C"><text:s text:c="2"/>x = 1 '
              '<text:span text:style-name="S">a <text:s/>note</text:span></text:p>')
    assert "<p><code>  x = 1 </code>a note</p>" in written(src, tmp_path)


def test_code_in_an_rtf_file(tmp_path):
    lines = "".join(r"\pard\plain\f1 " + line.replace("\t", r"\tab ") + r"\par" for line in LINES)
    src = rtf(tmp_path / "a.rtf", rf"\pard\plain {PROSE}\par{lines}\pard\plain Call {{\f1 f( a,  b )}}  or {{\f2 fancy   hand}}\par")
    text = written(src, tmp_path)
    assert code_lines(text) == WANTED
    assert "<p>Call <code>f( a,  b )</code> or fancy hand</p>" in text


def test_code_in_an_old_word_file(tmp_path):
    text = written(HERE / "word97-code.doc", tmp_path)
    assert code_lines(text) == ["def f(x):", "    if x:", "    return  x  + 1", "begin"]
    assert "Call <code>f( a,  b )</code> now, says Monotype: fancy hand" in text
    assert "<p><code>    x  = 1  </code>note it</p>" in text


def test_a_manuscript_in_a_typewriter_font_is_ordinary_text(tmp_path):
    prose = "     It was a dark night.  The wind howled around the house."
    text = written(rtf(tmp_path / "a.rtf", r"\pard\plain Night\par" + (r"\pard\plain\f1 " + prose + r"\par") * 5), tmp_path)
    assert "<code>" not in text and text.count("<p>It was a dark night. The wind howled around the house.</p>") == 5
    text = written(odt(tmp_path / "a.odt", f'<text:p text:style-name="C">{spaced(prose)}</text:p>' * 5), tmp_path)
    assert "<code>" not in text and text.count("<p>It was a dark night. The wind howled around the house.</p>") == 5


@pytest.mark.parametrize("name, wanted", [
    ("Courier New", True), ("Consolas", True), ("DejaVu Sans Mono", True), ("Lucida Console", True), ("Monotype Corsiva", False),
    ("Georgia", False), ("", False), (None, False)])
def test_typewriter_fonts(name, wanted):
    assert extras.is_typewriter(name) is wanted


@pytest.mark.parametrize("name", ["b.odt", "b.docx", "b.epub", "b.md"])
def test_code_from_rtf_goes_on_with_its_spaces(tmp_path, name):
    lines = "".join(r"\pard\plain\f1 " + line.replace("\t", r"\tab ") + r"\par" for line in LINES)
    m.convert_file(rtf(tmp_path / "a.rtf", rf"\pard\plain {PROSE}\par{lines}"), tmp_path / name)
    assert "    if x:" in code_lines(written(tmp_path / name, tmp_path))


# ---------- verse ----------
VERSE = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info>'
         '<book-title>Lines</book-title><lang>en</lang></title-info></description><body><section><title><p>One</p></title><p>Text.</p><poem>'
         '<stanza><v>First line</v><v>    set   in</v><v>  <emphasis>slanted</emphasis> too</v></stanza></poem></section></body></FictionBook>')
HARD = "\u00a0"


@pytest.fixture
def poem(tmp_path):
    (tmp_path / "poem.fb2").write_text(VERSE, encoding="utf-8")
    return tmp_path / "poem.fb2"


@pytest.mark.parametrize("name", ["a.docx", "a.odt", "a.rtf", "a.epub", "a.kepub.epub", "a.azw3", "a.html"])
def test_verse_stays_set_in_there_and_back(poem, tmp_path, name):
    m.convert_file(poem, tmp_path / name)
    assert re.findall("<v>(.*?)</v>", written(tmp_path / name, tmp_path, "b.fb2")) == [
        "First line", HARD * 4 + "set in", HARD * 2 + "<emphasis>slanted</emphasis> too"]


@pytest.mark.parametrize("name", ["a.txt", "a.md"])
def test_verse_stays_set_in_as_text(poem, tmp_path, name):
    assert HARD * 4 + "set in" in written(poem, tmp_path, name)


def test_verse_stays_set_in_in_a_pdf_file(poem, tmp_path):
    import pypdfium2
    m.convert_file(poem, tmp_path / "a.pdf")
    pdf = pypdfium2.PdfDocument(tmp_path / "a.pdf")
    texts = [page.get_textpage() for page in pdf]
    text = next(text for text in texts if "slanted" in text.get_text_range())
    first, second, third = (text.get_charbox(text.get_text_range().index(words))[0] for words in ("First line", "set in", "slanted"))
    assert second > third + 3 > first + 6
    pdf.close()


def test_verse_set_in_with_the_space_bar_in_word(tmp_path):
    doc = Document()
    doc.styles.add_style("Verse", 1)
    doc.add_paragraph("Text.")
    doc.add_paragraph("First line", "Verse")
    doc.add_paragraph("    set in", "Verse")
    doc.save(tmp_path / "a.docx")
    assert f"<v>{HARD * 4}set in</v>" in written(tmp_path / "a.docx", tmp_path)


def test_verse_set_in_with_the_space_bar_in_odt(tmp_path):
    src = odt(tmp_path / "a.odt", '<text:p>Text.</text:p><text:p text:style-name="Verse">First line</text:p><text:p text:style-name="Verse">'
              '<text:s text:c="4"/>set in</text:p>', '<style:style style:name="Verse" style:family="paragraph"/>')
    assert f"<v>{HARD * 4}set in</v>" in written(src, tmp_path)


# ---------- Word ----------
def word_file(path, normal=None):
    doc = Document()
    if normal:
        doc.styles["Normal"].font.name = normal
    doc.styles.add_style("Listing Lines", 1).font.name = "Courier New"
    doc.save(path)
    return doc


def test_code_in_a_word_file(tmp_path):
    doc = word_file(tmp_path / "a.docx")
    doc.add_paragraph(PROSE)
    for line in LINES[:2]:
        doc.add_paragraph().add_run(line).font.name = "Consolas"
    par = doc.add_paragraph(LINES[2], "Listing Lines")  # the font of its style
    par.add_run(" a  note").font.name = "Arial"
    doc.add_paragraph().add_run("fancy   hand").font.name = "Monotype Corsiva"
    doc.save(tmp_path / "a.docx")
    text = written(tmp_path / "a.docx", tmp_path)
    assert code_lines(text) == WANTED[:2]
    assert f"<p><code>{WANTED[2]}</code> a note</p>" in text and "<p>fancy hand</p>" in text


@pytest.mark.parametrize("normal", ["Courier New", None])
def test_a_word_manuscript_in_a_typewriter_font_is_ordinary_text(tmp_path, normal):
    doc = word_file(tmp_path / "a.docx", normal)
    for _ in range(5):
        run = doc.add_paragraph().add_run("     It was a dark night.  The wind howled around the house.")
        if not normal:
            run.font.name = "Courier New"
    doc.save(tmp_path / "a.docx")
    text = written(tmp_path / "a.docx", tmp_path)
    assert "<code>" not in text and text.count("<p>It was a dark night. The wind howled around the house.</p>") == 5


def tabs_in_word(path):
    with zipfile.ZipFile(path) as zf:
        return zf.read("word/document.xml").decode("utf-8").count("<w:tab/>")


def test_a_manuscript_in_a_typewriter_font_keeps_its_tabs(tmp_path):
    """It is read as it would be in any other font, so a result that can hold tabs gets them."""
    line = r"\tab It was a dark night.\tab The wind howled.\par"
    typed = rtf(tmp_path / "typed.rtf", r"\pard\plain Night\par" + (r"\pard\plain\f1 " + line) * 5)
    usual = rtf(tmp_path / "usual.rtf", r"\pard\plain Night\par" + (r"\pard\plain\f0 " + line) * 5)
    for src in (typed, usual):
        m.convert_file(src, src.with_suffix(".docx"))
    assert tabs_in_word(tmp_path / "typed.docx") == tabs_in_word(tmp_path / "usual.docx") == 10
    doc = word_file(tmp_path / "a.docx")
    for _ in range(5):
        doc.add_paragraph().add_run("\tIt was a dark night.\tThe wind howled.").font.name = "Courier New"
    doc.save(tmp_path / "a.docx")
    m.convert_file(tmp_path / "a.docx", tmp_path / "a.odt")
    with zipfile.ZipFile(tmp_path / "a.odt") as zf:
        assert zf.read("content.xml").decode("utf-8").count("<text:tab/>") == 10


def test_the_bullet_of_a_list_in_courier_is_no_code(tmp_path):
    """Word writes the "o" of its second bullets in Courier New."""
    src = rtf(tmp_path / "a.rtf", rf"\pard\plain {PROSE}\par{{\listtext\pard\plain\f1 o\tab}}\pard\plain\f0\li720 An item\par")
    text = written(src, tmp_path)
    assert "o An item" in text and "<code>" not in text


def test_code_in_a_cell_of_a_word_table_by_the_style_of_its_paragraph(tmp_path):
    doc = word_file(tmp_path / "a.docx")
    doc.add_paragraph(PROSE)
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).paragraphs[0].style = "Listing Lines"
    table.cell(0, 0).paragraphs[0].add_run("    x  = 1")
    table.cell(0, 1).text = "a  cell"
    doc.save(tmp_path / "a.docx")
    assert "<td><code>    x  = 1</code></td><td>a cell</td>" in "".join(written(tmp_path / "a.docx", tmp_path).split("\n" + " " * 10))
