"""What RTF, old Word and Markdown files keep: poems, hidden text, formulas, lines across the page, and the links of
cross-references and of lists of figures."""
import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("docx")
from lxml import etree  # noqa: E402

import book_extras  # noqa: E402
import fb2_to_docx as m  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"
HREF = "{http://www.w3.org/1999/xlink}href"
HERE = Path(__file__).parent


def body(src, name="out.fb2"):
    return etree.parse(str(m.convert_file(src, src.with_name(name)))).getroot().find(FB + "body")


def words(el):
    return " ".join("".join(el.itertext()).split())


def shape(root):
    """The tags and texts of the smallest blocks, in order."""
    blocks = {"p", "v", "subtitle", "text-author", "empty-line", "td", "th", "date"}
    return [(etree.QName(el).localname, words(el)) for el in root.iter() if etree.QName(el).localname in blocks]


def links(root):
    """{text of a link: text of the place that it leads to}"""
    places = {el.get("id"): words(el) for el in root.iter() if el.get("id")}
    return {words(a): places.get(a.get(HREF)[1:]) for a in root.iter(FB + "a")}


def rtf(tmp_path, text, name="a.rtf"):
    (tmp_path / name).write_bytes(b"{\\rtf1\\ansi " + text + b"}")
    return tmp_path / name


def fb2(tmp_path, content, name="a.fb2"):
    (tmp_path / name).write_text(
        '<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
        'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><genre>prose</genre><author><nickname>N</nickname>'
        '</author><book-title>Book</book-title><lang>en</lang></title-info></description><body><section><title><p>One</p>'
        f'</title>{content}</section></body></FictionBook>', encoding="utf-8")
    return tmp_path / name


# ---------- RTF ----------
def test_poem_comes_back_from_rtf(tmp_path):
    src = fb2(tmp_path, "<p>Before.</p><poem><title><p>The sea</p></title><stanza><v>First line</v><v>Second line</v></stanza>"
                        "<stanza><v>Third <emphasis>line</emphasis></v></stanza><text-author>A. Poet</text-author></poem>"
                        "<p>After.</p>")
    found = body(m.convert_file(src, tmp_path / "b.rtf"))
    poem = found.find(f".//{FB}poem")
    assert [words(p) for p in poem.find(FB + "title")] == ["The sea"]
    assert [[words(v) for v in stanza] for stanza in poem.iter(FB + "stanza")] == [["First line", "Second line"], ["Third line"]]
    assert words(poem.find(FB + "text-author")) == "A. Poet"
    around = [words(p) for p in found.iter(FB + "p")]
    assert "Before." in around and "After." in around


def test_subtitle_comes_back_from_rtf(tmp_path):
    src = fb2(tmp_path, "<p>Before.</p><subtitle>Part of the chapter</subtitle><p>After.</p>")
    found = body(m.convert_file(src, tmp_path / "b.rtf"))
    assert [words(el) for el in found.iter(FB + "subtitle")] == ["Part of the chapter"]


def test_poem_title_without_lines_stays_bold(tmp_path):
    """An epigraph stands between the title and the lines, so the title is a paragraph of the text."""
    src = fb2(tmp_path, "<poem><title><p>The sea</p></title><epigraph><p>Motto</p></epigraph><stanza><v>First line</v>"
                        "</stanza></poem>")
    found = body(m.convert_file(src, tmp_path / "b.rtf"))
    assert [words(el) for el in found.iter(FB + "strong")] == ["The sea"]
    assert [words(v) for v in found.iter(FB + "v")] == ["First line"]


def test_hidden_text_of_rtf_is_left_out(tmp_path):
    src = rtf(tmp_path, rb"\pard One {\v secret }two\par {\v \pard Not shown\par}\v also not \v0 three\par "
                        rb"\v x\plain four\par")
    assert [words(p) for p in body(src).iter(FB + "p")] == ["One two", "three", "four"]


FORMULA = (rb"\pard Let {\mmath{\*\moMath {\mf{\mfPr{\mctrlPr\f1 }}{\mnum{\mr\f1 a}}{\mden{\mr\f1 b}}}{\mr\f1 +}"
           rb"{\msSup{\me{\mr\f1 x}}{\msup{\mr\f1 2}}}}{\*\mmathPict lost}} be.\par")


def test_formula_of_rtf_as_text(tmp_path):
    found = body(rtf(tmp_path, FORMULA))
    assert words(found) == "Let a/b+x2 be." and [words(s) for s in found.iter(FB + "sup")] == ["2"]


def test_formula_of_rtf_stays_a_formula(tmp_path):
    with zipfile.ZipFile(m.convert_file(rtf(tmp_path, FORMULA), tmp_path / "b.docx")) as z:
        xml = z.read("word/document.xml").decode()
    assert "<m:f>" in xml and "<m:sSup>" in xml


@pytest.mark.parametrize("text", [
    rb"\pard One {\mmath{\*\moMath " + rb"{\mf{\mnum" * 45 + rb"{\mr x}" + rb"}}" * 45 + rb"}} two\par",
    rb"\pard One {\mmath{\*\moMath {\mf{\mnum{\mr x two\par",
    rb"\pard One {\mmath{\*\moMath }}{\mr y}{\mf} two\par"], ids=["deep", "cut off", "empty"])
def test_odd_formulas_of_rtf(tmp_path, text):
    assert words(body(rtf(tmp_path, text))).startswith("One")


# ---------- lines across the page ----------
LINES = ["Chapter one", "---", "A after a line under the heading.", "Head-like line one", "Head-like line two", "---", "B.",
         "Boxed text", "---", "Chapter two", "C.", "---"]


@pytest.fixture
def lined(tmp_path):
    (tmp_path / "a.doc").write_bytes((HERE / "word97-lines.doc").read_bytes())
    return tmp_path / "a.doc"


def test_lines_of_old_word_in_a_web_page(lined):
    page = m.convert_file(lined, lined.with_name("b.html")).read_text(encoding="utf-8")
    page = re.sub("<hr[^>]*/>", "<p>---</p>", page[page.index("<section"):])
    assert [re.sub("<.*?>", "", x) for x in re.findall(r"<(?:p|h1)[^>]*>.*?</(?:p|h1)>", page)] == LINES


def test_lines_of_old_word_in_word_and_odt(lined):
    from docx import Document
    found = [p for p in Document(str(m.convert_file(lined, lined.with_name("b.docx")))).element.body
             if p.tag.endswith("}p")]
    lines = [p for p in found if b"<w:pBdr>" in etree.tostring(p)]
    assert ["".join(p.xpath(".//w:t/text()")) for p in lines] == ["", "", "Boxed text", "", ""]
    with zipfile.ZipFile(m.convert_file(lined, lined.with_name("b.odt"))) as z:
        assert "border-bottom" in z.read("content.xml").decode()
    assert rb"\brdrb" in m.convert_file(lined, lined.with_name("b.rtf")).read_bytes()


def test_lines_of_old_word_in_epub_and_pdf(lined):
    with zipfile.ZipFile(m.convert_file(lined, lined.with_name("b.epub"))) as z:
        assert sum(len(re.findall("<hr[^>]*/>", z.read(name).decode())) for name in z.namelist() if name.endswith(".xhtml")) == 4
    assert m.convert_file(lined, lined.with_name("b.pdf")).stat().st_size


def test_lines_of_old_word_are_empty_lines_in_fb2(lined):
    text = m.convert_file(lined, lined.with_name("b.fb2")).read_text(encoding="utf-8")
    assert text.count("<empty-line/>") == 1 and "rule" not in text  # none at the start or end of a chapter


BORDER = '<w:{} w:val="single" w:sz="6" w:space="1" w:color="auto"/>'
LINE = ('<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
        '<v:rect style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t" stroked="f"/></w:pict></w:r>')


def lined_word_file(tmp_path):
    from docx import Document
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    doc = Document()
    end = doc.element.body[-1]

    def add(text, *sides, style="", more=""):
        look = f'<w:pStyle w:val="{style}"/>' if style else ""
        look += f"<w:pBdr>{''.join(map(BORDER.format, sides))}</w:pBdr>" if sides else ""
        text = f"<w:r><w:t>{text}</w:t></w:r>" if text else ""
        end.addprevious(parse_xml(f'<w:p {nsdecls("w")}><w:pPr>{look}</w:pPr>{text}{more}</w:p>'))

    add("One", "bottom", style="Heading1")
    add("A")
    add("", "bottom")
    add("After")
    add("B", "bottom")
    add("C", "bottom")
    add("Framed", "top", "left", "bottom", "right")
    add("D")
    add("", more=LINE)
    add("E", "top")
    doc.add_table(1, 1).cell(0, 0).paragraphs[0].text = "cell"
    add("F", "bottom")
    doc.save(tmp_path / "a.docx")
    return tmp_path / "a.docx"


def lines_and_texts(src, name="b.html"):
    page = m.convert_file(src, src.with_name(name)).read_text(encoding="utf-8")
    page = re.sub("<hr[^>]*/>", "<p>---</p>", page[page.index("<section"):])
    return [re.sub("<.*?>", "", x) for x in re.findall(r"<(?:p|h1|td)[^>]*>.*?</(?:p|h1|td)>", page)]


def test_lines_of_word(tmp_path):
    src = lined_word_file(tmp_path)
    # B and C are alike, so they share one line, as in Word.
    assert lines_and_texts(src) == ["One", "A", "---", "After", "B", "C", "---", "Framed", "D", "---", "E", "cell", "F", "---"]
    assert not [note for note in m.fb2_source(src)[1] if "chart or shape" in note]


@pytest.mark.parametrize("kind", ["odt", "rtf"])
def test_lines_come_back_from_odt_and_rtf(lined, kind):
    found = lines_and_texts(m.convert_file(lined, lined.with_name("c." + kind)))
    assert found[found.index("Chapter one"):] == LINES


def test_lines_of_rtf(tmp_path):
    line = rb"{\pict{\*\picprop{\sp{\sn fHorizRule}{\sv 1}}}\wmetafile8 0100}"
    drawn = (rb"{\shp{\*\shpinst\shpleft0\shptop10\shpright9000\shpbottom10{\sp{\sn shapeType}{\sv 20}}}}",
             rb"{\shp{\*\shpinst\shpleft0\shptop10\shpright10\shpbottom9000{\sp{\sn shapeType}{\sv 20}}}}")
    src = rtf(tmp_path, rb"\pard One\par\pard\brdrb\brdrs\brdrw10 Two\par\pard\brdrt\brdrnone Three\par "
                        rb"\pard\box\brdrs Framed\par\pard " + line + rb"\par Four\par " + drawn[0] + rb"Five\par " + drawn[1]
              + rb"Six\par\trowd\clbrdrb\brdrs\cellx3000\pard\intbl cell\cell\row\pard Seven\par")
    assert lines_and_texts(src) == ["One", "Two", "---", "Three", "Framed", "---", "Four", "Five", "---", "Six", "cell", "Seven"]
    assert not [note for note in m.fb2_source(src)[1] if "picture" in note]


def test_lines_of_odt(tmp_path):
    names = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{u}:1.0"' for p, u in (
        ("office", "office"), ("text", "text"), ("style", "style"), ("fo", "xsl-fo-compatible"), ("draw", "drawing"),
        ("svg", "svg-compatible")))
    look = '<style:style style:name="{}" style:family="paragraph"{}><style:paragraph-properties {}/></style:style>'
    styles = look.format("Line", "", 'fo:border-bottom="1pt solid #000000" fo:border-top="none"') + look.format(
        "Child", ' style:parent-style-name="Line"', 'fo:text-align="center"') + look.format("Box", "", 'fo:border="1pt solid #000"')
    text = ('<text:p>One</text:p><text:p text:style-name="Child"/><text:p>Two</text:p><text:p text:style-name="Box">Framed</text:p>'
            '<text:p>Three<draw:line svg:x1="0cm" svg:y1="0cm" svg:x2="16cm" svg:y2="0cm"/></text:p>'
            '<text:p>Four<draw:line svg:x1="0cm" svg:y1="0cm" svg:x2="0cm" svg:y2="9cm"/></text:p><text:p>Five</text:p>')
    with zipfile.ZipFile(tmp_path / "a.odt", "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", f"<office:document-content {names}><office:automatic-styles>{styles}</office:automatic-styles>"
                                  f"<office:body><office:text>{text}</office:text></office:body></office:document-content>")
    assert lines_and_texts(tmp_path / "a.odt") == ["One", "---", "Two", "Framed", "Three", "---", "Four", "Five"]


# ---------- links ----------
def test_cross_references_and_figure_list_of_old_word(tmp_path):
    (tmp_path / "a.doc").write_bytes((HERE / "word97-references.doc").read_bytes())
    found = body(tmp_path / "a.doc")
    assert links(found) == {
        "Illustration 1: A house": "Illustration 1: A house", "Illustration 2: A tree": "Illustration 2: A tree",
        "Illustration 1": "Illustration 1: A house", "marked": "Middle marked.", "refd": "End refd."}


def field(instruction, shown):
    return rb"{\field{\*\fldinst {" + instruction + rb"}}{\fldrslt {" + shown + rb"}}}"


def test_cross_reference_of_rtf(tmp_path):
    src = rtf(tmp_path, rb"\pard See " + field(rb" REF _Ref12 \\h ", b"Figure 1") + b", " + field(rb" REF _Ref13 ", b"plain")
              + rb".\par {\*\bkmkstart _Ref12}Figure 1{\*\bkmkend _Ref12}: house\par "
                rb"{\*\bkmkstart _Ref13}Other{\*\bkmkend _Ref13}\par")
    assert links(body(src)) == {"Figure 1": "Figure 1: house"}


def test_cross_reference_of_word(tmp_path):
    from docx import Document
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    doc = Document()
    run = "<w:r>{}</w:r>"
    char = '<w:fldChar w:fldCharType="{}"/>'
    parts = [char.format("begin"), '<w:instrText xml:space="preserve"> REF _Ref7 \\h </w:instrText>', char.format("separate"),
             "<w:t>Figure 1</w:t>", char.format("end")]
    end = doc.element.body[-1]
    end.addprevious(parse_xml(f'<w:p {nsdecls("w")}><w:r><w:t xml:space="preserve">See </w:t></w:r>'
                              + "".join(map(run.format, parts)) + "</w:p>"))
    end.addprevious(parse_xml(f'<w:p {nsdecls("w")}><w:bookmarkStart w:id="1" w:name="_Ref7"/><w:r><w:t>Figure 1</w:t></w:r>'
                              '<w:bookmarkEnd w:id="1"/><w:r><w:t>: house</w:t></w:r></w:p>'))
    doc.save(tmp_path / "a.docx")
    assert links(body(tmp_path / "a.docx")) == {"Figure 1": "Figure 1: house"}


def test_cross_reference_of_odt(tmp_path):
    names = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{p}:1.0"' for p in ("office", "text"))
    text = ('<text:p>See <text:bookmark-ref text:reference-format="text" text:ref-name="x">there</text:bookmark-ref>, page '
            '<text:bookmark-ref text:reference-format="page" text:ref-name="x">7</text:bookmark-ref>.</text:p>'
            '<text:p><text:bookmark text:name="x"/>The place</text:p>')
    with zipfile.ZipFile(tmp_path / "a.odt", "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", f"<office:document-content {names}><office:body><office:text>{text}</office:text>"
                                  "</office:body></office:document-content>")
    found = body(tmp_path / "a.odt")
    assert links(found) == {"there": "The place"} and "page 7." in words(found)


@pytest.mark.parametrize("instruction, figures", [
    (r'INDEX \f "User-Defined"\e "' + "\t" + '"', True), (r'INDEX \e "' + "\t" + r'" \c "2"', False),
    (r'TOC \h \z \c "Figure"', True), (r'TOC \o "1-3" \h', False)])
def test_which_fields_list_figures(instruction, figures):
    assert book_extras.lists_figures(instruction) is figures


# ---------- Markdown ----------
def test_markdown_links_lead_to_every_place_and_come_back(tmp_path):
    src = fb2(tmp_path, '<p>See <a l:href="#v">verse</a>, <a l:href="#c">cell</a>, <a l:href="#t">title</a>, '
                        '<a l:href="#p">text</a>.</p><poem><stanza><v>Line one</v><v id="v">Line two</v></stanza></poem>'
                        '<table><tr><td>a</td><td id="c">b</td></tr></table><p id="p">A place.</p></section>'
                        '<section><title><p id="t">Two</p></title><p>End.</p>')
    out = m.convert_file(src, tmp_path / "b.md")
    text = out.read_text(encoding="utf-8")
    for name in "vctp":
        assert text.count(f"(#fb2-{name})") == text.count(f'<a id="fb2-{name}"></a>') == 1
    found = body(out)
    assert links(found) == {"verse": "Line one", "cell": "a b", "title": "Two End.", "text": "A place."} or \
        set(links(found)) == {"verse", "cell", "title", "text"} and None not in links(found).values()
    assert not list(found.iter(FB + "empty-line"))


def markdown(tmp_path, text):
    (tmp_path / "a.md").write_text(text, encoding="utf-8")
    return body(tmp_path / "a.md")


def test_name_in_braces_after_a_markdown_heading(tmp_path):
    found = markdown(tmp_path, "# One\n\nSee [there](#x1), [here](#x2).\n\n## Second {#x1}\n\nText.\n\n"
                               "## Third {#x2 .unnumbered}\n\nMore.\n\n## Set {a}\n\nEnd.\n")
    assert [words(t) for t in found.iter(FB + "title")] == ["Second", "Third", "Set {a}"]
    assert links(found) == {"there": "Second Text.", "here": "Third More."}


def test_braces_in_a_heading_come_back_from_markdown(tmp_path):
    """A heading that ends like a name for links, but is meant as it stands, keeps its text."""
    book = tmp_path / "book.fb2"
    book.write_text('<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><description><title-info><book-title>B'
                    '</book-title></title-info></description><body><section><title><p>Set {#one}</p></title><p>Text {#two}</p>'
                    '</section></body></FictionBook>', encoding="utf-8")
    m.convert_file(book, tmp_path / "book.md")
    m.convert_file(tmp_path / "book.md", tmp_path / "back.fb2")
    back = (tmp_path / "back.fb2").read_text(encoding="utf-8")
    assert "<p>Set {#one}</p>" in back and "<p>Text {#two}</p>" in back


@pytest.mark.parametrize("place", ["Text.", "- item", "> Quote.", "| a | b |\n|---|---|\n| c | d |"])
def test_place_of_a_markdown_link_leaves_no_empty_line(tmp_path, place):
    found = markdown(tmp_path, f'# One\n\nSee [there](#x1).\n\n<a id="x1"></a>\n\n{place}\n\nEnd.\n')
    assert not list(found.iter(FB + "empty-line"))
    assert links(found)["there"]
