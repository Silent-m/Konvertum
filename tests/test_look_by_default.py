"""Colours, fonts and text sizes of Word, ODT and RTF files are kept by default; those of other files only if chosen. Text stays
readable, and a font or size chosen by the user wins.  Run with: python -m pytest"""
import io
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
RED, GREEN, DARK = "C00000", "1F6F5C", "203040"


def shade(properties, fill):
    properties.append(parse_xml(f'<w:shd {NS} w:val="clear" w:color="auto" w:fill="{fill}"/>'))


@pytest.fixture(scope="module")
def files(tmp_path_factory):
    """One coloured document in several formats: {"docx": path, ...}."""
    folder = tmp_path_factory.mktemp("look")
    doc = Document()
    doc.styles["Normal"].font.name, doc.styles["Normal"].font.size = "Georgia", Pt(12)
    head = doc.styles["Heading 1"]
    head.element.rPr.rFonts.attrib.clear()
    head.font.name, head.font.size, head.font.color.rgb = "Arial", Pt(20), RGBColor.from_string(GREEN)
    doc.add_heading("Garden plan", 1)
    p = doc.add_paragraph("Plain words and ")
    p.add_run("red words").font.color.rgb = RGBColor.from_string(RED)
    large = p.add_run(" large words")
    large.font.name, large.font.size = "Verdana", Pt(18)
    code = doc.add_paragraph("Type ").add_run("timer = 20")
    code.font.name = "Consolas"
    dark = doc.add_paragraph()
    dark.add_run("White on dark").font.color.rgb = RGBColor(255, 255, 255)
    shade(dark._p.get_or_add_pPr(), DARK)
    doc.add_paragraph().add_run("White on nothing").font.color.rgb = RGBColor(255, 255, 255)
    out = {"docx": folder / "a.docx"}
    doc.save(out["docx"])
    for fmt in ("odt", "rtf", "html"):
        out[fmt] = folder / f"a.{fmt}"
        m.convert_file(out["docx"], out[fmt], report=[])
    return out


def words(path):
    """What stands in the main part of a result."""
    if path.suffix in (".rtf", ".html"):
        return path.read_text(encoding="utf-8", errors="replace")
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode("utf-8") for n in z.namelist() if n.endswith((".xml", ".xhtml", ".css")))


def shows(path, color):
    if path.suffix == ".rtf":
        r, g, b = bytes.fromhex(color)
        return rf"\red{r}\green{g}\blue{b};" in words(path)
    return color.lower() in words(path).lower()


def convert(src, out, **options):
    m.convert_file(src, out, options=m.Options(**options), report=[])
    return out


@pytest.mark.parametrize("source", ("docx", "odt", "rtf"))
@pytest.mark.parametrize("fmt", ("docx", "odt", "rtf", "html", "epub"))
def test_documents_keep_their_look(files, tmp_path, source, fmt):
    if source == fmt:
        pytest.skip("not converted to itself")
    out = convert(files[source], tmp_path / f"b.{fmt}")
    assert all(shows(out, c) for c in (RED, GREEN, DARK))
    assert "Verdana" in words(out) and "Arial" in words(out)


@pytest.mark.parametrize("fmt", ("odt", "rtf", "html", "epub"))
def test_never_leaves_the_look_out(files, tmp_path, fmt):
    out = convert(files["docx"], tmp_path / f"b.{fmt}", text_look="never")
    assert not any(shows(out, c) for c in (RED, GREEN, DARK))
    assert not any(font in words(out) for font in ("Verdana", "Arial;", "Georgia;"))


def test_web_pages_only_if_chosen(files, tmp_path):
    assert not shows(convert(files["html"], tmp_path / "a.docx"), RED)
    assert shows(convert(files["html"], tmp_path / "b.docx", text_look="all"), RED)


def test_each_file_of_a_mixed_batch_by_its_kind(files, tmp_path):
    options = m.Options()
    results = {kind: tmp_path / f"{kind}.epub" for kind in files}
    for kind, out in results.items():
        m.convert_file(files[kind], out, options=options, report=[])
    assert {kind: shows(out, RED) for kind, out in results.items()} == {"docx": True, "odt": True, "rtf": True, "html": False}
    assert options == m.Options()


def test_kinds_and_earlier_values():
    old_word = Path(__file__).with_name("word97.doc")
    assert m.keeps_look(m.Options(), old_word) and not m.keeps_look(m.Options(text_look="never"), old_word)
    assert m.Options(text_look=True).text_look == "all" and m.Options(text_look=False).text_look == "never"
    with pytest.raises(ValueError):
        m.Options(text_look="some")


def look_of(path, text):
    """The font and size of the letters of text in a DOCX result; where they say nothing, those of the whole document."""
    doc = Document(path)
    usual = doc.styles.element.find("{*}docDefaults/{*}rPrDefault/{*}rPr")
    run = next(run for p in doc.paragraphs for run in p.runs if text in run.text)
    return (run.font.name or usual.find("{*}rFonts").get(qn("w:ascii")),
            run.font.size.pt if run.font.size else int(usual.find("{*}sz").get(qn("w:val"))) / 2)


def test_a_chosen_font_and_size_win(files, tmp_path):
    kept = convert(files["odt"], tmp_path / "a.docx")
    assert look_of(kept, "Plain") == ("Georgia", 12) and look_of(kept, "large") == ("Verdana", 18)
    out = convert(files["odt"], tmp_path / "b.docx", font="Times New Roman", font_size=14, size_chosen=True)
    assert look_of(out, "Plain") == ("Times New Roman", 14) and look_of(out, "large") == ("Times New Roman", 21)
    assert look_of(out, "timer") == ("Courier New", 14) and shows(out, RED)
    same = convert(files["odt"], tmp_path / "c.docx", font_size=11, size_chosen=True)
    assert look_of(same, "Plain")[1] == 11


def test_white_text_stays_readable(files, tmp_path):
    for fmt in ("docx", "epub"):
        out = convert(files["odt"], tmp_path / f"a.{fmt}")
        assert shows(out, DARK) and "White on nothing" in words(out)
    doc = Document(tmp_path / "a.docx")
    runs = {run.text: run.font.color.rgb for p in doc.paragraphs for run in p.runs}
    assert str(runs["White on dark"]) == "FFFFFF" and runs["White on nothing"] is None


def test_e_books_leave_the_font_of_the_text_to_the_reader(files, tmp_path):
    out = convert(files["docx"], tmp_path / "a.epub")
    assert "Georgia" not in words(out) and "Verdana" in words(out)


@pytest.mark.parametrize("fmt", ("docx", "odt", "rtf"))
def test_the_standard_fonts_are_those_of_the_label(tmp_path, fmt):
    book = tmp_path / "a.fb2"
    book.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description/><body><section>'
                    '<title><p>One</p></title><p>Text</p></section></body></FictionBook>', encoding="utf-8")
    out = convert(book, tmp_path / f"a.{fmt}")
    if fmt == "docx":
        with zipfile.ZipFile(out) as z:
            theme = next(z.read(n).decode() for n in z.namelist() if "theme" in n and n.endswith(".xml"))
        faces = [re.search(rf'<a:{kind}Font>\s*<a:latin typeface="([^"]*)"', theme)[1] for kind in ("major", "minor")]
        assert faces == ["Cambria", "Calibri"]
    else:
        assert "Calibri" in words(out) and "Cambria" in words(out)


def test_command_line(files, tmp_path, monkeypatch):
    for flags, kept in (((), True), (("--no-text-look",), False), (("--text-look",), True)):
        out = tmp_path / "a.odt"
        monkeypatch.setattr(sys, "argv", ["fb2_to_docx.py", *flags, str(files["docx"]), str(out)])
        monkeypatch.setattr(sys, "stdout", io.StringIO())
        try:
            m.main()
        except SystemExit as stop:
            assert not stop.code
        assert shows(out, RED) is kept
        out.unlink()


def test_paragraphs_in_large_letters_fill_the_pages_of_a_pdf(tmp_path):
    """A paragraph that is all in larger letters than the others has higher lines; at the end of a page it goes on, or moves,
    to the next one."""
    for size, repeats in ((16, 40), (36, 1), (48, 10)):
        doc = Document()
        for _ in range(40):
            doc.add_paragraph("small text " * 10)
            doc.add_paragraph().add_run("big words in a row " * repeats).font.size = Pt(size)
        doc.save(tmp_path / "a.docx")
        convert(tmp_path / "a.docx", tmp_path / "a.pdf")
        assert (tmp_path / "a.pdf").stat().st_size > 1000


def test_the_text_size_of_an_odt_file_is_that_of_its_standard_style(tmp_path):
    """Not the one that the file gives for styles that say none. So a chosen size becomes that of the ordinary text."""
    ns = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
          'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
          'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
          'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"')
    styles = (f'<office:document-styles {ns}><office:styles><style:default-style style:family="paragraph">'
              '<style:text-properties style:font-name="Cambria" fo:font-size="11pt"/></style:default-style>'
              '<style:style style:name="Standard" style:family="paragraph"><style:text-properties style:font-name="Georgia" '
              'fo:font-size="13pt"/></style:style></office:styles></office:document-styles>')
    content = (f'<office:document-content {ns}><office:body><office:text><text:p text:style-name="Standard">Plain words'
               '</text:p></office:text></office:body></office:document-content>')
    with zipfile.ZipFile(tmp_path / "a.odt", "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles)
    assert look_of(convert(tmp_path / "a.odt", tmp_path / "a.docx"), "Plain")[1] == 13
    assert look_of(convert(tmp_path / "a.odt", tmp_path / "b.docx", font_size=16), "Plain")[1] == 16
