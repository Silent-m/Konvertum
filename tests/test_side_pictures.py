"""Pictures that stand beside the text, and lists of figures and tables, in files of word processors."""
import io
import re
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import book_extras as extras  # noqa: E402
import doc_to_fb2  # noqa: E402
import fb2_to_docx as m  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
HREF = "{http://www.w3.org/1999/xlink}href"


def png():
    from PIL import Image
    out = io.BytesIO()
    Image.new("RGB", (30, 20), "red").save(out, "PNG")
    return out.getvalue()


def lines(src):
    """What stands in the text of the book: "picture", or the text of a paragraph."""
    root, warnings = read(src)
    body = root.find(f"{FB}body")
    return ["picture" if el.tag == f"{FB}image" else "".join(el.itertext()) + (
        " +picture" if el.find(f".//{FB}image") is not None else "") for el in body.iter(f"{FB}p", f"{FB}image")
        if el.tag == f"{FB}p" or el.getparent().tag == f"{FB}section"], warnings


def read(src):
    out = src.with_name("result.fb2")
    warnings = []
    m.convert_file(src, out, report=warnings)
    from lxml import etree
    return etree.parse(str(out)).getroot(), warnings


def links(src):
    """{text of a link inside the book: text of the paragraph that it leads to}"""
    root, _ = read(src)
    ids = {el.get("id"): "".join(el.itertext()) for el in root.iter() if el.get("id")}
    return {"".join(a.itertext()): ids[a.get(HREF)[1:]] for a in root.iter(f"{FB}a") if a.get(HREF).startswith("#")}


# ---------- Word files ----------
def word(path, change):
    """A Word file whose body change(document) fills."""
    import docx
    doc = docx.Document()
    change(doc)
    doc.save(str(path))
    return path


def beside(run):
    """Put a picture into run that stands beside the text."""
    run.add_picture(io.BytesIO(png()))
    inline = run._r.find(".//{*}inline")
    inline.tag = inline.tag.replace("inline", "anchor")


def test_picture_beside_the_text_of_a_word_file(tmp_path):
    def change(doc):
        doc.add_heading("Chapter", 1)
        p = doc.add_paragraph("Before ")
        beside(p.add_run())
        p.add_run("and after.")
        beside(doc.add_paragraph().add_run())
        p = doc.add_paragraph("In the ")
        p.add_run().add_picture(io.BytesIO(png()))
        p.add_run("line.")
    found, warnings = lines(word(tmp_path / "a.docx", change))
    assert found == ["Chapter", "Before and after.", "picture", "picture", "In the line. +picture"]
    assert not warnings


def test_picture_beside_a_heading_belongs_to_its_chapter(tmp_path):
    def change(doc):
        doc.add_paragraph("Start")
        beside(doc.add_heading("Chapter", 1).add_run())
        doc.add_paragraph("Text")
    assert lines(word(tmp_path / "a.docx", change))[0] == ["Start", "Chapter", "picture", "Text"]


FIELD = '<w:r><w:fldChar w:fldCharType="{}"/></w:r>'
SPACE = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def field(instruction, inside, closed=True):
    return (FIELD.format("begin") + f'<w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>'
            + FIELD.format("separate") + inside + (FIELD.format("end") if closed else ""))


def text(words):
    return f'<w:r><w:t xml:space="preserve">{words}</w:t></w:r>'


def paragraphs(doc, *contents):
    from docx.oxml import parse_xml
    for content in contents:
        doc.element.body.insert(len(doc.element.body) - 1, parse_xml(f"<w:p {SPACE}>{content}</w:p>"))


def entry(name, words, page, linked=True):
    line = text(words) + "<w:r><w:tab/></w:r>" + field(f"PAGEREF {name} \\h", text(page))
    return f'<w:hyperlink w:anchor="{name}">{line}</w:hyperlink>' if linked else line


def caption(words, *names):
    return "".join(f'<w:bookmarkStart w:id="{n}" w:name="{name}"/>' for n, name in enumerate(names)) + text(words)


@pytest.mark.parametrize("linked", [True, False])
def test_list_of_figures_of_a_word_file(tmp_path, linked):
    def change(doc):
        paragraphs(doc, field('TOC \\o "1-3" \\h', entry("_Toc1", "A chapter", "5"), closed=False), FIELD.format("end"),
                   text("Figures"),
                   field('TOC \\h \\z \\c "Figure"', entry("_Toc2", "Figure 1: Boats 1950", "12", linked), closed=False),
                   entry("_Toc3", "Figure 2: Nets", "xii", linked), FIELD.format("end"),
                   caption("Figure 1: Boats 1950", "_Ref7", "_Toc2"), caption("Figure 2: Nets", "_Toc3"))
    src = word(tmp_path / "a.docx", change)
    assert [line for line in lines(src)[0] if line] == [
        "Figures", "Figure 1: Boats 1950", "Figure 2: Nets", "Figure 1: Boats 1950", "Figure 2: Nets"]
    assert links(src) == {name: name for name in ("Figure 1: Boats 1950", "Figure 2: Nets")}


def simple(instruction, inside, closed=True):
    """The same as field, in the short form that some programs write."""
    from xml.sax.saxutils import quoteattr
    return f"<w:fldSimple w:instr={quoteattr(f' {instruction} ')}>{inside}</w:fldSimple>"


@pytest.mark.parametrize("number", [field, simple])
@pytest.mark.parametrize("whole", [field, simple])
@pytest.mark.parametrize("linked", [True, False])
@pytest.mark.parametrize("kind", ["Figure", "Table"])
def test_list_of_figures_in_simple_fields(tmp_path, kind, linked, whole, number):
    def change(doc):
        line = text(f"{kind} 1: Boats") + "<w:r><w:tab/></w:r>" + number("PAGEREF _Toc2 \\h", text("12"))
        paragraphs(doc, whole(f'TOC \\h \\z \\c "{kind}"',
                              f'<w:hyperlink w:anchor="_Toc2">{line}</w:hyperlink>' if linked else line),
                   caption(f"{kind} 1: Boats", "_Toc2"))
    src = word(tmp_path / "a.docx", change)
    assert lines(src)[0] == [f"{kind} 1: Boats"] * 2
    assert links(src) == {f"{kind} 1: Boats": f"{kind} 1: Boats"}


def test_simple_fields_are_read_as_the_others(tmp_path):
    def change(doc):
        paragraphs(doc, simple('TOC \\o "1-3" \\h', text("A chapter") + "<w:r><w:tab/></w:r>" + simple("PAGEREF _Toc1", text("5"))),
                   text("See ") + simple('HYPERLINK \\l "place"', text("there")) + text(", page ")
                   + simple("PAGEREF place", text("7")) + text(", table ") + simple("SEQ Table", text("3")),
                   text("Page") + simple("PAGE", text("9")), caption("Here", "place"))
    src = word(tmp_path / "a.docx", change)
    assert lines(src)[0] == ["See there, page 7, table 3", "Page", "Here"]
    assert links(src) == {"there": "Here"}


def test_a_link_whose_field_is_cut_into_pieces(tmp_path):
    def change(doc):
        pieces = "".join(f'<w:r><w:instrText xml:space="preserve">{piece}</w:instrText></w:r>'
                         for piece in (" HYPER", "LINK ", '\\l "pl', 'ace" '))
        paragraphs(doc, FIELD.format("begin") + pieces + FIELD.format("separate") + text("there") + FIELD.format("end"),
                   caption("Here", "place"))
    assert links(word(tmp_path / "a.docx", change)) == {"there": "Here"}


def test_figure_in_a_table(tmp_path):
    def change(doc):
        paragraphs(doc, field('TOC \\h \\c "Figure"', entry("_Toc2", "Figure 1: Boats", "12")))
        cell = doc.add_table(1, 1).cell(0, 0).paragraphs[0]._p
        from docx.oxml import parse_xml
        cell.getparent().replace(cell, parse_xml(f"<w:p {SPACE}>{caption('Figure 1: Boats', '_Ref1', '_Toc2')}</w:p>"))
    assert {k: v.strip() for k, v in links(word(tmp_path / "a.docx", change)).items()} == {"Figure 1: Boats": "Figure 1: Boats"}


def test_list_of_figures_without_an_end(tmp_path):
    def change(doc):
        paragraphs(doc, field('TOC \\c "Figure"', entry("_Toc2", "Figure 1: Boats", "12"), closed=False), text("The book 5"))
    assert lines(word(tmp_path / "a.docx", change))[0] == ["Figure 1: Boats", "The book 5"]


def test_which_fields_list_figures():
    for instruction in (' TOC \\h \\z \\c "Figure" ', "TOC \\c Table", 'toc \\a "Figure"'):
        assert extras.lists_figures(instruction)
    for instruction in ('TOC \\o "1-3" \\h \\z \\u', "TOC", 'TOC \\o "1-3" \\c "Figure"', 'TOC \\t "a \\c b,1"', "TOCX \\c"):
        assert not extras.lists_figures(instruction)


def test_old_word_file_with_side_pictures_and_a_list_of_figures(tmp_path):
    src = tmp_path / "a.doc"
    src.write_bytes((Path(__file__).parent / "word97-figures.doc").read_bytes())
    found, warnings = lines(src)
    assert found.count("picture") == 3 and not warnings
    at = next(n for n, line in enumerate(found) if line.startswith("The oldest house"))
    assert found[at + 1:at + 3] == ["picture", "Figure 1: The old house"]
    names = ["Figure 1: The old house", "Figure 2: A boat in the bay", "Figure 3: The tree on the square",
             "Table 1: People and boats"]
    assert links(src) == {name: name for name in names}


def test_damaged_drawings_of_an_old_word_file():
    data = (Path(__file__).parent / "word97-figures.doc").read_bytes()
    doc = doc_to_fb2.Document("a.doc", data)
    art, places = doc.part(50), doc.part(40)
    assert len(doc_to_fb2.picture_store(doc)) == 2
    for cut in range(0, len(art), 3):
        doc.part = lambda n: {50: art[:cut], 40: places}.get(n, b"")  # noqa: B023
        doc_to_fb2.drawings(doc)
        doc_to_fb2.picture_store(doc)


def test_only_lines_and_empty_text_boxes_are_missing_without_a_message():
    line, box = {"size": (300, 0)}, {"size": (90, 30), "kind": doc_to_fb2.TEXT_BOX, doc_to_fb2.SHAPE_TEXT: 1}
    assert not doc_to_fb2.says_something([line])
    assert not doc_to_fb2.says_something([{"size": (0, 200)}, box])
    assert doc_to_fb2.says_something([line, {"size": (90, 30), "kind": 1}])


# ---------- ODT files ----------
SPACES = " ".join(f'xmlns:{short}="urn:oasis:names:tc:opendocument:xmlns:{name}:1.0"' for short, name in (
    ("office", "office"), ("text", "text"), ("draw", "drawing"), ("svg", "svg-compatible"), ("table", "table")))


def odt(path, body):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", f'<office:document-content {SPACES} xmlns:xlink="http://www.w3.org/1999/xlink">'
                                  f"<office:body><office:text>{body}</office:text></office:body></office:document-content>")
        z.writestr("Pictures/1.png", png())
    return path


def frame(anchor):
    return f'<draw:frame text:anchor-type="{anchor}"><draw:image xlink:href="Pictures/1.png"/></draw:frame>'


def test_picture_beside_the_text_of_an_odt_file(tmp_path):
    body = "".join(f"<text:p>One {frame(anchor)}two</text:p>" for anchor in ("paragraph", "char", "as-char"))
    assert lines(odt(tmp_path / "a.odt", body))[0] == ["One two", "picture", "One two", "picture", "One two +picture"]
    assert lines(odt(tmp_path / "a.odt", f"<text:p>One</text:p><text:p>{frame('char')}</text:p><text:p>Two</text:p>"))[0] == [
        "One", "picture", "Two"]


def test_lists_of_figures_and_tables_of_an_odt_file(tmp_path):
    def index(kind, title, *entries):
        rows = "".join(f'<text:p><text:a xlink:href="#{name}">{words}<text:tab/>{page}</text:a></text:p>'
                       for name, words, page in entries)
        return (f"<text:{kind}><text:index-body><text:index-title><text:p>{title}</text:p></text:index-title>{rows}"
                f"</text:index-body></text:{kind}>")

    def numbered(name, n, words):
        return f'<text:p>{name} <text:sequence text:name="{name}">{n}</text:sequence>: {words}</text:p>'
    body = (index("table-of-content", "Contents", ("x", "A chapter", 3))
            + index("illustration-index", "Figures", ("Figure!0%7Csequence", "Figure 1: Boats", 4), ("mark", "Figure 2: Nets", 5))
            + index("table-index", "Tables", ("Table!0|sequence", "Table 1: People", 6))
            + numbered("Figure", 1, "Boats") + '<text:p><text:bookmark text:name="mark"/>Figure 2: Nets</text:p>'
            + numbered("Table", 1, "People"))
    src = odt(tmp_path / "a.odt", body)
    names = ["Figure 1: Boats", "Figure 2: Nets", "Table 1: People"]
    assert lines(src)[0] == ["Figures", *names[:2], "Tables", names[2], *names]
    assert links(src) == {name: name for name in names}


# ---------- RTF files ----------
def test_rtf_file_with_a_side_picture_and_a_list_of_figures(tmp_path):
    shape = (r"{\shp{\*\shpinst\shpleft0\shptop%d\shpright900\shpbottom%d{\sp{\sn pib}{\sv {\pict\pngblip "
             + png().hex() + "}}}}}")
    listed = (r"{\field{\*\fldinst TOC \\h \\z \\c "'"Figure"'r"}{\fldrslt {\field{\*\fldinst HYPERLINK \\l "'"_Toc5"'
              r"}{\fldrslt Figure 1: Boats 1950\tab 7}}\par}}")
    src = tmp_path / "a.rtf"
    src.write_text(r"{\rtf1\ansi " + listed + "One " + shape % (0, 600) + r"two\par One " + shape % (-600, 0)
                   + r"two\par {\*\bkmkstart _Toc5}Figure 1: Boats 1950\par}", encoding="ascii")
    assert lines(src)[0] == ["Figure 1: Boats 1950", "One two", "picture", "One two +picture", "Figure 1: Boats 1950"]
    assert links(src) == {"Figure 1: Boats 1950": "Figure 1: Boats 1950"}


def test_page_number_after_the_last_tab():
    from rtf_to_fb2 import without_page_number
    plain = frozenset(), None
    for words, wanted in (("A\t12", "A"), ("A\tB\t3-4", "A B"), ("A 1950", "A 1950"), ("A\tB 7", "A B 7")):
        assert without_page_number([("text", words, *plain)]) == [("text", wanted, *plain)]
    assert re.fullmatch("A", "".join(seg[1] for seg in without_page_number([("text", "A\t", *plain), ("text", "5", *plain)])))
