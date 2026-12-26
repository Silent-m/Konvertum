"""Word, ODT and RTF files with less usual layouts: numbers of several levels, chapter numbers, text boxes, text next
to a table of contents, and files whose list of contents is not complete."""
import struct
import zipfile
from pathlib import Path
from types import SimpleNamespace

import pytest

docx = pytest.importorskip("docx")
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls  # noqa: E402
from lxml import etree  # noqa: E402

import fb2_to_docx as m  # noqa: E402

FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def read(src):
    out = m.convert_file(src, src.with_name("out.fb2"))
    return etree.parse(str(out)).getroot().find(FB + "body")


def texts(root, *tags):
    return [" ".join("".join(el.itertext()).split()) for el in root.iter(*(FB + tag for tag in tags))]


def numbered(doc, levels, num_id=70):
    """Give the document a list with these levels: [(format, text, start)]."""
    numbering = doc.part.numbering_part.element
    abstract = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{num_id}">' + "".join(
        f'<w:lvl w:ilvl="{n}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/></w:lvl>'
        for n, (fmt, text, start) in enumerate(levels)) + "</w:abstractNum>")
    numbering.insert(0, abstract)
    numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{num_id}"><w:abstractNumId w:val="{num_id}"/></w:num>'))
    return num_id


def item(p, num_id, level=0):
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{level}"/><w:numId w:val="{num_id}"/></w:numPr>'))
    return p


def test_word_numbers_of_several_levels(tmp_path):
    doc = docx.Document()
    n = numbered(doc, [("decimal", "%1.", 1), ("decimal", "%1.%2", 1), ("lowerLetter", "(%3)", 1)])
    r = numbered(doc, [("russianLower", "%1)", 1), ("decimalZero", "%2", 5)], 71)
    for text, level in (("one", 0), ("deep", 1), ("deeper", 2), ("next", 2), ("deep two", 1), ("two", 0), ("again", 1)):
        item(doc.add_paragraph(text), n, level)
    for text, level in (("first", 0), ("second", 0), ("nought", 1)):
        item(doc.add_paragraph(text), r, level)
    doc.save(tmp_path / "a.docx")
    assert texts(read(tmp_path / "a.docx"), "p") == [
        "1. one", "1.1 deep", "(a) deeper", "(b) next", "1.2 deep two", "2. two", "2.1 again",
        "а) first", "б) second", "05 nought"]


def test_word_lists_that_share_their_form_count_together(tmp_path):
    """As in Word: a second list with the same form goes on counting, unless it has a first number of its own."""
    doc = docx.Document()
    n = numbered(doc, [("decimal", "%1.", 1)])
    for num_id, own in ((80, ""), (81, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>')):
        doc.part.numbering_part.element.append(parse_xml(
            f'<w:num {nsdecls("w")} w:numId="{num_id}"><w:abstractNumId w:val="{n}"/>{own}</w:num>'))
    for text, num_id in (("a", n), ("b", n), ("c", 80), ("d", 81), ("e", 81)):
        item(doc.add_paragraph(text), num_id)
    doc.save(tmp_path / "a.docx")
    assert texts(read(tmp_path / "a.docx"), "p") == ["1. a", "2. b", "3. c", "1. d", "2. e"]


def test_word_levels_without_a_number(tmp_path):
    doc = docx.Document()
    n = numbered(doc, [("none", "", 1), ("none", "Note:", 1), ("none", "%3", 1)])
    for text, level in (("bare", 0), ("words", 1), ("own number", 2)):
        item(doc.add_paragraph(text), n, level)
    doc.save(tmp_path / "a.docx")
    assert texts(read(tmp_path / "a.docx"), "p") == ["bare", "Note: words", "own number"]


def test_word_numbers_of_headings_and_cells(tmp_path):
    doc = docx.Document()
    n = numbered(doc, [("decimal", "Part %1:", 1), ("decimal", "%1.%2", 1)])
    item(doc.add_heading("Alpha", 1), n)
    doc.add_paragraph("text")
    item(doc.add_heading("Beta", 1), n)
    cells = doc.add_table(1, 2).rows[0].cells
    for cell, text in zip(cells, ("left", "right")):
        cell.paragraphs[0].add_run(text)
        item(cell.paragraphs[0], n, 1)
    doc.save(tmp_path / "a.docx")
    body = read(tmp_path / "a.docx")
    assert [t for t in texts(body, "title") if "Part" in t] == ["Part 1: Alpha", "Part 2: Beta"]
    assert texts(body, "td", "th") == ["2.1 left", "2.2 right"]


def test_word_text_next_to_the_contents(tmp_path):
    doc = docx.Document()
    control = parse_xml(
        f'<w:sdt {nsdecls("w")}><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj>'
        '</w:sdtPr><w:sdtContent>'
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC \\o "1-3"</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Chapter one</w:t></w:r><w:r><w:tab/></w:r>'
        '<w:r><w:t>3</w:t></w:r></w:p>'
        '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
        '<w:p><w:r><w:t>A letter that stands in the same box.</w:t></w:r></w:p></w:sdtContent></w:sdt>')
    doc.element.body.insert(0, control)
    doc.add_paragraph("Afterwards.")
    doc.save(tmp_path / "a.docx")
    found = texts(read(tmp_path / "a.docx"), "p")
    assert "A letter that stands in the same box." in found and "Afterwards." in found
    assert not any("Chapter one" in t for t in found)


def test_word_paragraph_in_a_style_for_contents(tmp_path):
    doc = docx.Document()
    doc.styles.add_style("TOC 1", docx.enum.style.WD_STYLE_TYPE.PARAGRAPH)
    doc.add_paragraph("A heading in the wrong style", "TOC 1")
    doc.add_paragraph("Text.")
    doc.save(tmp_path / "a.docx")
    assert any("A heading in the wrong style" in t for t in texts(read(tmp_path / "a.docx"), "p", "title"))


def changed(path, change):
    """The zip archive path with change(name, data) applied to each file in it; None leaves the file out."""
    with zipfile.ZipFile(path) as zf:
        parts = [(name, change(name, zf.read(name))) for name in zf.namelist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts:
            if data is not None:
                zf.writestr(name, data)
    return path


def test_word_template_with_the_ending_of_a_document(tmp_path):
    doc = docx.Document()
    doc.add_paragraph("Hello.")
    doc.save(tmp_path / "a.docx")
    changed(tmp_path / "a.docx", lambda name, data: data.replace(b"document.main+xml", b"template.main+xml"))
    assert texts(read(tmp_path / "a.docx"), "p") == ["Hello."]


def test_word_list_of_contents_without_a_kind_of_picture(tmp_path):
    from PIL import Image
    Image.new("RGB", (40, 40), "red").save(tmp_path / "a.png")
    doc = docx.Document()
    doc.add_paragraph("Hello.")
    doc.add_picture(str(tmp_path / "a.png"))
    doc.save(tmp_path / "a.docx")
    before = zipfile.ZipFile(tmp_path / "a.docx").read("[Content_Types].xml")
    assert b'Extension="png"' in before
    changed(tmp_path / "a.docx", lambda name, data: data.replace(b'Extension="png"', b'Extension="odd"')
            if name == "[Content_Types].xml" else data)
    body = read(tmp_path / "a.docx")
    assert "Hello." in texts(body, "p") and len(list(body.iter(FB + "image"))) == 1


def test_word_drawing_that_packs_very_small(tmp_path):
    doc = docx.Document()
    doc.add_paragraph("Hello.")
    doc.save(tmp_path / "a.docx")
    with zipfile.ZipFile(tmp_path / "a.docx", "a", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/media/image9.emf", bytes(5_000_000))
    assert texts(read(tmp_path / "a.docx"), "p") == ["Hello."]
    with zipfile.ZipFile(tmp_path / "a.docx", "a", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/other.xml", bytes(5_000_000))
    with pytest.raises(m.ConversionError, match="for safety"):
        read(tmp_path / "a.docx")


SPACES = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{n}:1.0"' for p, n in (
    ("office", "office"), ("text", "text"), ("style", "style"), ("table", "table"), ("draw", "drawing"),
    ("svg", "svg-compatible"))) + \
    ' xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"'


def odt(path, body, styles="", common=""):
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        zf.writestr("styles.xml", f"<office:document-styles {SPACES}><office:styles>{common}</office:styles>"
                                  "</office:document-styles>")
        zf.writestr("content.xml", f"<office:document-content {SPACES}><office:automatic-styles>{styles}"
                                   f"</office:automatic-styles><office:body><office:text>{body}</office:text>"
                                   "</office:body></office:document-content>")
    return path


def level(n, form, after=".", shown=1, name="list-level-style-number", start=1):
    return (f'<text:{name} text:level="{n}" style:num-format="{form}" style:num-suffix="{after}" '
            f'text:display-levels="{shown}" text:start-value="{start}"/>')


def points(*parts, style=' text:style-name="L"'):
    return f"<text:list{style}>" + "".join(f"<text:list-item>{part}</text:list-item>" for part in parts) + "</text:list>"


STYLE = '<text:list-style style:name="L">' + level(1, "1") + level(2, "1", "", 2) + level(3, "а", ")") + "</text:list-style>"


def test_odt_numbers_of_several_levels(tmp_path):
    body = points("<text:p>one</text:p>" + points("<text:p>deep</text:p>", "<text:p>more</text:p>" + points(
        "<text:p>letter</text:p>", "<text:p>second</text:p>", style=""), style=""), "<text:p>two</text:p>")
    again = points("<text:p>three</text:p>", style=' text:style-name="L" text:continue-numbering="true"')
    new = points("<text:p>new</text:p>")
    assert texts(read(odt(tmp_path / "a.odt", body + "<text:p>between</text:p>" + again + new, STYLE)), "p") == [
        "1. one", "1.1 deep", "1.2 more", "а) letter", "б) second", "2. two", "between", "3. three", "1. new"]


def test_odt_headings_in_a_list_are_chapters(tmp_path):
    body = (points('<text:h text:outline-level="1">Alpha</text:h>') + "<text:p>text</text:p>"
            + points('<text:h text:outline-level="1">Beta</text:h>', style=' text:style-name="L" '
                     'text:continue-numbering="true"') + "<text:p>more</text:p>")
    found = read(odt(tmp_path / "a.odt", body, STYLE))
    assert texts(found, "title")[-2:] == ["1. Alpha", "2. Beta"]
    assert texts(found, "p")[-1] == "more"


def test_odt_chapter_numbers(tmp_path):
    outline = "<text:outline-style style:name='Outline'>" + level(1, "I", name="outline-level-style") + \
        level(2, "1", "", name="outline-level-style") + "</text:outline-style>"
    body = "".join(f'<text:h text:outline-level="{n}"{more}>{text}</text:h><text:p>x</text:p>' for n, text, more in (
        (1, "Alpha", ""), (2, "One", ""), (2, "Two", ""), (1, "Plain", ' text:is-list-header="true"'), (1, "Beta", ""),
        (2, "Three", "")))
    assert texts(read(odt(tmp_path / "a.odt", body, common=outline)), "title")[-6:] == [
        "I. Alpha", "1 One", "2 Two", "Plain", "II. Beta", "1 Three"]


def test_odt_table_in_a_shape(tmp_path):
    cell = "<loext:table-cell><text:p>In a cell</text:p></loext:table-cell>"
    body = ("<text:p>Before</text:p><text:p><draw:custom-shape><loext:table><loext:table-column/><loext:table-row>"
            f"{cell}</loext:table-row></loext:table></draw:custom-shape></text:p>")
    assert "In a cell" in " ".join(texts(read(odt(tmp_path / "a.odt", body)), "p", "td"))


def test_web_page_with_numbers_of_other_kinds(tmp_path):
    (tmp_path / "a.html").write_text('<p>x</p><ol start="4"><li>four</li><li value="9">nine</li></ol>'
                                     '<ol type="a"><li>letter</li></ol>', encoding="utf-8")
    assert texts(read(tmp_path / "a.html"), "p") == ["x", "4. four", "9. nine", "a) letter"]


def rtf(path, text, head=r"{\fonttbl{\f0 Times New Roman;}{\f1 Arial Cyr;}}"):
    path.write_bytes(b"{\\rtf1\\ansi\\ansicpg1252" + head.encode() + text + b"}")
    return path


def test_rtf_letters_of_a_font_named_after_them(tmp_path):
    assert texts(read(rtf(tmp_path / "a.rtf", rb"\f1 \'cf\'f0\'e8\'e2\'e5\'f2\f0  caf\'e9\par")), "p") == ["Привет café"]


def test_rtf_with_control_characters(tmp_path):
    assert texts(read(rtf(tmp_path / "a.rtf", rb"\f0 one\'01 two\u1? three\par")), "p") == ["one two three"]


def test_text_boxes_of_an_old_word_document():
    import doc_to_fb2
    text = "Main text\r" + "First box\r" + "Second\r" + "\r"
    texts_part = struct.pack("<4I", 0, 10, 17, 18) + b"".join(
        struct.pack("<8xHIII", 0, 0, shape, 0) for shape in (501, 502, 0))
    places = struct.pack("<3I", 2, 5, 9) + b"".join(struct.pack("<I4iHI", s, 0, 0, 9, 9, 0, 0) for s in (502, 501))
    parts = {56: texts_part, 40: places}
    doc = SimpleNamespace(part=lambda n: parts.get(n, b""), text=text,
                          ccp={"text": 10, "ftn": 0, "hdd": 0, "mcr": 0, "atn": 0, "edn": 0, "txbx": 18})
    found, others = doc_to_fb2.text_boxes(doc, doc_to_fb2.drawings(doc))
    assert {at: [text[a:b] for a, b in boxes] for at, boxes in found.items()} == {5: ["First box\r"], 2: ["Second\r"]}
    assert others == []
    for cut in range(len(texts_part)):  # a damaged file
        parts[56] = texts_part[:cut]
        doc_to_fb2.text_boxes(doc, doc_to_fb2.drawings(doc))


def test_text_boxes_in_the_cells_of_an_old_word_document():
    """The boxes of a table come after it and before the next paragraph, whose own boxes stay with that paragraph."""
    import doc_to_fb2
    text = "Start\rone\x08\x07two\x08\x07\x07After\x08\rEnd\rlast\x08\x07\x07" + "Box1\rBox2\rBox3\rBox4\r"
    main = text.index("Box1")
    in_table = [n for n in range(main) if text.index("one") <= n < text.index("After") or n >= text.index("last")]
    ends = {n for n in in_table if text[n] == "\x07" and text[n - 1] == "\x07"}
    doc = SimpleNamespace(
        text=text, lists={}, list_of={}, style_props=lambda istd: ({}, {}, []),
        paragraph_at=lambda n: ({"table": True, "itap": 1, "ttp": n in ends} if n in in_table else {}, 0),
        chars_at=lambda n, style: {"spec": text[n] == "\x08"})
    builder = doc_to_fb2.Builder(doc, None)
    drawn = [n for n, c in enumerate(text) if c == "\x08"]
    builder.boxes = {at: [(main + 5 * k, main + 5 * k + 5)] for k, at in enumerate(drawn)}
    builder.read_range(0, main, builder.blocks, main=True)
    builder.end_table()
    assert ["".join(el.itertext()) for _, el in builder.blocks] == [
        "Start", "onetwo", "Box1", "Box2", "After", "Box3", "End", "last", "Box4"]


@pytest.mark.parametrize("kind", ["alphabetical-index", "user-index", "bibliography"])
def test_odt_index_is_kept(tmp_path, kind):
    body = (f'<text:p>Text.</text:p><text:{kind} text:name="I"><text:{kind}-source><text:index-title-template>Not this'
            f'</text:index-title-template></text:{kind}-source><text:index-body><text:index-title><text:p>Index</text:p>'
            f'</text:index-title><text:p>apple<text:tab/>3</text:p></text:index-body></text:{kind}>')
    assert texts(read(odt(tmp_path / "a.odt", body)), "p") == ["Text.", "Index", "apple 3"]


@pytest.mark.parametrize("name", ["README.md", "README.ru.md"])
def test_tables_of_the_readme_can_be_read_as_they_are_written(name):
    """Help > Readme shows the text of the file, 90 characters wide: the columns must stand under each other."""
    lines = (Path(__file__).resolve().parent.parent / name).read_text(encoding="utf-8").splitlines()
    rows = [line for line in lines if line.startswith("|")]
    assert rows and max(map(len, rows)) <= 90
    for line, following in zip(lines, lines[1:]):
        if line.startswith("|") and following.startswith("|"):
            assert [n for n, c in enumerate(line) if c == "|"] == [n for n, c in enumerate(following) if c == "|"]
