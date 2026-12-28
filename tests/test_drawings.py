"""Drawings (SVG, EMF, WMF, shapes and charts of word processors) become pictures, and pictures keep their place and size."""
import io
import re
import struct
import sys
import time
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("pypdfium2")
sys.path.insert(0, str(Path(__file__).parent.parent))
from docx import Document  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from lxml import etree  # noqa: E402
from PIL import Image  # noqa: E402

import book_extras as extras  # noqa: E402
import drawing  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402

SVG = '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" %s>%s</svg>'
RED, WHITE, BLUE = (255, 0, 0), (255, 255, 255), (0, 0, 255)
TEXT = "The road goes on and on through the wood. " * 20
FB = "{http://www.gribuser.ru/xml/fictionbook/2.0}"


def picture(data, size=None, load=None):
    """The drawing as pixels on white paper."""
    image = Image.open(io.BytesIO(drawing.draw(data, size, load).data)).convert("RGBA")
    paper = Image.new("RGBA", image.size, "white")
    paper.alpha_composite(image)
    return paper.convert("RGB")


def svg(inner, said='width="100" height="100"'):
    return (SVG % (said, inner)).encode()


def seen(image, x, y):
    """The colour at the part x, y (0 to 1) of the picture."""
    return image.getpixel((int(image.width * x), int(image.height * y)))


def near(a, b):
    return all(abs(p - q) < 12 for p, q in zip(a, b))


def png(size=(300, 200), colour="red"):
    out = io.BytesIO()
    Image.new("RGB", size, colour).save(out, "PNG")
    return out.getvalue()


def book(src, tmp_path):
    """The FB2 result of a file, its pictures and the messages."""
    report, out = [], tmp_path / "out.fb2"
    m.convert_file(src, out, report=report)
    root = etree.parse(str(out)).getroot()
    import base64
    return root, {el.get("id"): base64.b64decode(el.text) for el in root.iter(FB + "binary")}, report


def page(tmp_path, body, css="", **files):
    for name, data in files.items():
        (tmp_path / name.replace("_", ".")).write_bytes(data)
    src = tmp_path / "x.html"
    src.write_text(f"<html><head><meta charset='utf-8'><title>T</title><style>{css}</style></head><body>{body}</body></html>",
                   encoding="utf-8")
    return src


# ---------- SVG ----------

@pytest.mark.parametrize("inner", [
    '<rect x="25" y="25" width="50" height="50" fill="red"/>',
    '<path d="M25 25h50v50h-50z" style="fill:#f00"/>',
    '<path d="M25,25 75,25 75,75 25,75Z" fill="rgb(255,0,0)"/>',
    '<g transform="translate(25 25) scale(5)"><rect width="10" height="10" fill="red"/></g>',
    '<defs><rect id="a" width="50" height="50"/></defs><use href="#a" x="25" y="25" fill="red"/>',
    '<defs><rect id="a" width="50" height="50"/></defs><use xlink:href="#a" x="25" y="25" fill="red"/>',
    '<style>.r{fill:red}</style><polygon class="r" points="25,25 75,25 75,75 25,75"/>',
    '<clipPath id="c"><rect x="25" y="25" width="50" height="50"/></clipPath><rect width="100" height="100" fill="red" '
    'clip-path="url(#c)"/>',
    '<linearGradient id="g"><stop stop-color="red"/><stop offset="1" stop-color="red"/></linearGradient>'
    '<rect x="25" y="25" width="50" height="50" fill="url(#g)"/>',
    '<line x1="25" x2="75" y1="50" y2="50" stroke="red" stroke-width="50"/>',
    '<circle cx="50" cy="50" r="26" fill="red"/>'])
def test_svg_shapes(inner):
    image = picture(svg(inner))
    assert near(seen(image, .5, .5), RED) and near(seen(image, .1, .1), WHITE) and near(seen(image, .9, .5), WHITE)


def test_svg_picture_of_the_book():
    inner = '<image xlink:href="p.png" width="100" height="100" preserveAspectRatio="none"/>'
    assert near(seen(picture(svg(inner), load={"p.png": png()}.get), .5, .5), RED)


def test_svg_text_is_drawn_and_kept_as_words():
    done = drawing.draw(svg('<text x="5" y="60" font-size="40">Wood</text>'))
    assert done.text == "Wood"
    assert Image.open(io.BytesIO(done.data)).convert("L").getextrema()[0] < 50


@pytest.mark.parametrize("data", [
    svg(""), svg('<path d="M0 0L"/>'), svg('<rect width="5" height="5" fill="none"/>'), svg('<rect width="1e999" height="nan"/>'),
    svg('<use href="#a" id="a"/>'), svg('<g id="a"><use href="#a"/></g>'), b"<svg", b"<svg><rect></svg>"])
def test_svg_with_nothing_to_draw(data):
    with pytest.raises(drawing.DrawingError):
        drawing.draw(data)


def test_svg_that_multiplies_itself_is_refused():
    levels = "".join(f'<g id="l{n}">' + f'<use href="#l{n - 1}"/>' * 10 + "</g>" for n in range(1, 10))
    with pytest.raises(drawing.DrawingError):
        drawing.draw(svg(f'<defs><rect id="l0" width="9" height="9"/>{levels}</defs><use href="#l9"/>'))


def test_svg_reads_no_other_files(tmp_path):
    secret = tmp_path / "secret.txt"
    secret.write_text("hidden words")
    data = (f'<!DOCTYPE svg [<!ENTITY x SYSTEM "{secret.as_uri()}">]>'.encode()
            + svg('<rect width="50" height="50"/><text x="5" y="50">seen &x;</text>'))
    try:
        assert "hidden" not in drawing.draw(data).text
    except drawing.DrawingError:
        pass
    asked = []
    drawing.draw(svg(f'<rect width="50" height="50"/><image href="{secret.as_uri()}" width="9" height="9"/>'), None, asked.append)
    assert not asked or all("secret" in name for name in asked)  # only the book is asked, which does not have it


# ---------- EMF and WMF ----------

def emf(*records, frame=(0, 0, 2540, 2540)):
    """An EMF drawing of 96 by 96 units."""
    body = b"".join(struct.pack("<II", kind, 8 + len(data)) + data for kind, data in records) + struct.pack("<5I", 14, 20, 0, 0, 20)
    head = struct.pack("<II4i4iIIIIHHIIIiiii", 1, 88, 0, 0, 95, 95, *frame, 0x464D4520, 0x10000, 88 + len(body), len(records) + 2, 2,
                       0, 0, 0, 0, 960, 960, 254, 254)
    return head + body


def wmf(*records):
    body = b"".join(struct.pack("<IH", 3 + len(data) // 2, kind) + data for kind, data in records) + struct.pack("<IH", 3, 0)
    head = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, 96, 96, 96, 0)
    check = 0
    for word in struct.unpack("<10H", head):
        check ^= word
    return head + struct.pack("<H", check) + struct.pack("<HHHIHIH", 1, 9, 0x300, 9 + len(body) // 2, 2, 20, 0) + body


RED_BRUSH = (39, struct.pack("<IIII", 1, 0, 0x0000FF, 0))
TAKE = (37, struct.pack("<I", 1))
BOX = (43, struct.pack("<4i", 24, 24, 72, 72))


def test_emf():
    image = picture(emf(RED_BRUSH, TAKE, BOX))
    assert near(seen(image, .5, .5), RED) and near(seen(image, .1, .1), WHITE)


def test_wmf():
    image = picture(wmf((0x02FC, struct.pack("<HIH", 0, 0xFF, 0)), (0x012D, struct.pack("<H", 0)),
                        (0x041B, struct.pack("<4h", 72, 72, 24, 24))))
    assert near(seen(image, .5, .5), RED) and near(seen(image, .1, .1), WHITE)


@pytest.mark.parametrize("data", [emf(RED_BRUSH, TAKE, BOX), wmf((0x02FC, struct.pack("<HIH", 0, 0xFF, 0)),
                                                                 (0x012D, struct.pack("<H", 0)),
                                                                 (0x041B, struct.pack("<4h", 72, 72, 24, 24)))])
def test_damaged_metafiles_stop_nothing(data):
    for place in range(0, len(data), 3):
        for value in (b"\xff", b"\x00", b"\x80"):
            try:
                drawing.draw(data[:place] + value + data[place + 1:])
            except drawing.DrawingError:
                pass
    for end in range(0, len(data), 5):
        try:
            drawing.draw(data[:end])
        except drawing.DrawingError:
            pass


# ---------- web pages and EPUB ----------

def test_drawings_of_a_web_page(tmp_path):
    src = page(tmp_path, f'<h1>One</h1><p>{TEXT}</p><p><img src="a.svg" alt="A red box"/></p><p>{TEXT}</p>'
                         '<svg width="80" height="40"><rect width="80" height="40" fill="blue"/></svg><p>End</p>',
               a_svg=svg('<rect width="100" height="100" fill="red"/>'))
    root, pictures, report = book(src, tmp_path)
    assert report == [] and len(pictures) == 2
    colours = {Image.open(io.BytesIO(data)).convert("RGB").getpixel((5, 5)) for data in pictures.values()}
    assert colours == {RED, BLUE}


def test_empty_drawing_is_reported_in_both_languages(tmp_path, monkeypatch):
    src = page(tmp_path, '<p>Text</p><p><img src="a.svg"/></p>', a_svg=svg(""))
    _, pictures, report = book(src, tmp_path)
    assert pictures == {} and len(report) == 1 and report[0].startswith("1 drawing(s) are damaged, empty")
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(report[0]) == ("Рисунки, которые повреждены, пусты или состоят из слишком большого числа "
                                            "элементов, пропущены: 1.")


@pytest.mark.parametrize("body, css", [
    ('<p><img src="m.png" align="right" width="200"/>%s</p>', ""),
    ('<p>%s</p><div class="r"><img src="m.png" width="200"/></div><p>%s</p>', ".r{float:right}"),
    ('<p>%s</p><img src="m.png" style="float: right; width: 200px"/><p>%s</p>', ""),
    ('<p>Word <span class="r"><img src="m.png" width="200"/></span> %s</p>', ".r{float:right}")])
def test_text_flows_round_pictures_of_a_page(tmp_path, body, css):
    src = page(tmp_path, body.replace("%s", TEXT), css, m_png=png())
    out = tmp_path / "x.docx"
    m.convert_file(src, out)
    doc = Document(out)
    anchors = doc.element.body.findall(".//{*}anchor")
    assert [a.findtext("{*}positionH/{*}align") for a in anchors] == ["right"]
    text = " ".join("".join(p.text for p in doc.paragraphs).split())
    assert text.count("The road goes on") == body.count("%s") * 20
    m.convert_file(src, tmp_path / "x.pdf")


def test_small_pictures_and_cells_stay_in_their_line(tmp_path):
    src = page(tmp_path, f'<p><img src="m.png" align="left" height="20"/>{TEXT}</p>'
                         f'<table><tr><td><img src="m.png" align="left" width="100"/>cell</td><td>b</td></tr></table>', m_png=png())
    m.convert_file(src, tmp_path / "x.docx")
    doc = Document(tmp_path / "x.docx")
    assert doc.element.body.find(".//{*}anchor") is None and len(doc.element.body.findall(".//{*}inline")) == 2


def test_pictures_at_one_side_stand_one_under_another(tmp_path):
    src = page(tmp_path, f'<p><img src="m.png" align="left" width="160"/><img src="m.png" align="left" width="120"/>{TEXT}</p>',
               m_png=png())
    for kind in ("docx", "rtf", "odt"):
        m.convert_file(src, tmp_path / f"x.{kind}")
    tops = [int(el.text) for el in Document(tmp_path / "x.docx").element.body.iterfind(".//{*}positionV/{*}posOffset")]
    assert tops[0] == 0 and tops[1] > 160 * 2 / 3 * 9525
    tops = [int(n) for n in re.findall(r"\\shptop(\d+)", (tmp_path / "x.rtf").read_text("latin-1"))]
    assert tops[0] == 0 and tops[1] > 1600
    assert b"from-top" in zipfile.ZipFile(tmp_path / "x.odt").read("content.xml")


# ---------- word processors ----------

SHAPE = ('<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="%d" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm>'
         '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr>'
         '<wps:txbx><w:txbxContent><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>')
SPACES = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
          'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
          'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"')


def word_file(tmp_path, graphic, uri):
    doc = Document()
    doc.add_paragraph("Before")
    doc.add_paragraph().add_run()._r.append(parse_xml(
        f'<w:drawing {SPACES}><wp:inline><wp:extent cx="2700000" cy="900000"/><wp:docPr id="1" name="d"/><a:graphic>'
        f'<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/{uri}">{graphic}</a:graphicData></a:graphic>'
        '</wp:inline></w:drawing>'))
    doc.add_paragraph("After")
    doc.save(tmp_path / "x.docx")
    return tmp_path / "x.docx"


def test_group_of_shapes_in_word(tmp_path):
    group = ('<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2700000" cy="900000"/>'
             '<a:chOff x="0" y="0"/><a:chExt cx="2700000" cy="900000"/></a:xfrm></wpg:grpSpPr>'
             + SHAPE % (0, "Input") + SHAPE % (1800000, "Output") + "</wpg:wgp>")
    root, pictures, report = book(word_file(tmp_path, group, "wordprocessingGroup"), tmp_path)
    assert report == [] and len(pictures) == 1
    image = Image.open(io.BytesIO(next(iter(pictures.values())))).convert("RGBA")
    assert near(seen(image, .16, .15)[:3], RED) and abs(image.width / image.height - 3) < .2
    alt = next(root.iter(FB + "image")).get("alt") or ""
    assert "Input" in alt and "Output" in alt
    m.convert_file(tmp_path / "x.docx", tmp_path / "x.txt")
    assert "Input" in (tmp_path / "x.txt").read_text("utf-8")


def test_text_of_a_single_shape_stays_text(tmp_path):
    root, _, _ = book(word_file(tmp_path, SHAPE % (0, "Only words"), "wordprocessingShape"), tmp_path)
    assert "Only words" in "".join(root.find(FB + "body").itertext())


def rtf_shape(kind, left, right, *props):
    said = "".join(r"{\sp{\sn %s}{\sv %s}}" % pair for pair in (("shapeType", kind),) + props)
    return r"{\shp{\*\shpinst\shpleft%d\shptop0\shpright%d\shpbottom1000\shpwr3%s}}" % (left, right, said)


def test_loose_shapes_of_an_rtf_file(tmp_path):
    src = tmp_path / "x.rtf"
    fill = ("fillColor", 255)
    src.write_text(r"{\rtf1\ansi Before\par " + rtf_shape(1, 0, 1000, fill) + rtf_shape(20, 1000, 3000)
                   + rtf_shape(3, 3000, 4000, fill) + r" Scheme\par After\par}", "latin-1")
    root, pictures, report = book(src, tmp_path)
    assert report == [] and len(pictures) == 1
    image = Image.open(io.BytesIO(next(iter(pictures.values())))).convert("RGBA")
    assert near(seen(image, .12, .5)[:3], RED) and near(seen(image, .87, .5)[:3], RED) and near(seen(image, .5, .2)[:3], WHITE)
    text = "".join(root.find(FB + "body").itertext())
    assert "Before" in text and "Scheme" in text and "After" in text


def test_metafile_and_cut_picture_of_an_rtf_file(tmp_path):
    two = Image.new("RGB", (200, 100), "red")
    two.paste(BLUE, (100, 0, 200, 100))
    out = io.BytesIO()
    two.save(out, "PNG")
    src = tmp_path / "x.rtf"
    src.write_text(r"{\rtf1\ansi A\par {\pict\emfblip\picwgoal1440\pichgoal1440 " + emf(RED_BRUSH, TAKE, BOX).hex()
                   + r"}\par B\par {\pict\pngblip\picwgoal3000\pichgoal1500\piccropl1500 " + out.getvalue().hex() + r"}\par C\par}",
                   "latin-1")
    _, pictures, report = book(src, tmp_path)
    assert report == [] and len(pictures) == 2
    images = [Image.open(io.BytesIO(data)).convert("RGB") for data in pictures.values()]
    assert near(seen(images[1], .1, .5), BLUE) and abs(images[1].width - images[1].height) <= 2


def test_shapes_without_an_end_stop_nothing(tmp_path):
    src = tmp_path / "x.rtf"
    for text in (r"{\rtf1 A\par{\shp{\*\shpinst{\shptxt B\par", r"{\rtf1{\shpgrp{\*\shpinst" * 300 + "A", r"{\rtf1 A{\shp}}}\par B}"):
        src.write_text(text, "latin-1")
        try:
            m.convert_file(src, tmp_path / "x.fb2")
        except m.ConversionError:
            pass


@pytest.mark.parametrize("name", ["word97-figures.doc"])
def test_drawings_of_an_old_word_file(tmp_path, name):
    _, pictures, _ = book(Path(__file__).parent / name, tmp_path)
    assert all(Image.open(io.BytesIO(data)).size[0] > 1 for data in pictures.values())


# ---------- pictures in a line of text that reach below it ----------

def test_formulas_drawn_as_pictures_stand_at_their_height(tmp_path):
    src = page(tmp_path, f'<p>Here <img src="a.svg" style="width: 40px; height: 40px; vertical-align: -16px"/> stands. {TEXT}</p>',
               a_svg=svg('<rect width="100" height="100" fill="red"/>'))
    for kind in ("docx", "rtf", "odt", "epub", "pdf"):
        m.convert_file(src, tmp_path / f"y.{kind}")
    moved = Document(tmp_path / "y.docx").element.body.findall(".//{*}position")
    assert [el.get(el.tag.replace("position", "val")) for el in moved] == ["-24"]
    assert r"{\dn24 " in (tmp_path / "y.rtf").read_text("latin-1")
    assert re.search(r'svg:y="-0\.63\d*cm"', zipfile.ZipFile(tmp_path / "y.odt").read("content.xml").decode())
    with zipfile.ZipFile(tmp_path / "y.epub") as z:
        assert any(b"vertical-align:-12pt" in z.read(name) for name in z.namelist())
    import pypdfium2
    from pypdfium2 import raw
    doc = pypdfium2.PdfDocument(tmp_path / "y.pdf")
    sheet = next(sheet for sheet in doc if "Here" in sheet.get_textpage().get_text_range())
    box = next(obj for obj in sheet.get_objects() if obj.type == raw.FPDF_PAGEOBJ_IMAGE).get_bounds()
    words = sheet.get_textpage()
    low = words.get_charbox(words.get_text_range().index("Here"))[1]
    assert abs(low - box[1] - 12) < 1.5 and abs(box[3] - box[1] - 30) < 1


def test_lowered_picture_of_a_word_file(tmp_path):
    doc = Document()
    run = doc.add_paragraph("Before ").add_run()
    run.add_picture(io.BytesIO(png((40, 40))))
    run._r.get_or_add_rPr().append(parse_xml(f'<w:position {SPACES} w:val="-20"/>'))
    doc.save(tmp_path / "x.docx")
    m.convert_file(tmp_path / "x.docx", tmp_path / "y.rtf")
    assert r"{\dn20 " in (tmp_path / "y.rtf").read_text("latin-1")
    m.convert_file(tmp_path / "y.rtf", tmp_path / "z.docx")
    assert 'w:position w:val="-20"' in zipfile.ZipFile(tmp_path / "z.docx").read("word/document.xml").decode()


# ---------- drawings that would take very long or very much memory ----------
RED_BOX = '<rect width="50" height="50" fill="red"/>'


@pytest.mark.parametrize("inner", [
    "<style>" + "/*" * 300_000 + "</style>" + RED_BOX,
    "<style>" + "a" * 600_000 + "</style>" + RED_BOX,
    "<style>" + "@x " * 200_000 + "</style>" + RED_BOX,
    "<style>" + "rect" + "[" * 300_000 + "{fill:blue}</style>" + RED_BOX,
    '<rect width="50" height="50" style="' + "fill:red;" * 100_000 + '"/>',
    '<rect width="50" height="50" fill="red" transform="' + "translate(" * 100_000 + '"/>',
    '<rect width="50" height="50" fill="red" stroke-width="' + "1" * 300_000 + '!"/>',
    '<rect width="50" height="50" fill="red" style="font:' + "1" * 100_000 + '"/>',
])
def test_svg_with_very_long_texts_is_read_quickly(inner):
    started = time.perf_counter()
    image = picture(svg(inner))
    assert near(seen(image, .25, .25), RED) and time.perf_counter() - started < 30


def test_svg_style_sheet():
    image = picture(svg('<style>/* a note */ @media print { rect { fill: blue } } @import "a.css"; rect.a, circle { fill: red; '
                        'stroke: url(#none;x) } /* no end</style><rect class="a" width="50" height="50"/>'
                        '<rect x="50" width="50" height="50" style="fill:url(#no;thing) blue;opacity:1" transform="translate(0 50)  scale( 1 )"/>'))
    assert near(seen(image, .25, .25), RED) and near(seen(image, .75, .75), BLUE) and near(seen(image, .75, .25), WHITE)


def test_svg_pattern_inside_patterns_is_left_out():
    patterns = "".join(f'<pattern id="p{n}" width="2" height="2" patternUnits="userSpaceOnUse"><rect width="100" height="100" '
                       f'fill="{"url(#p%d)" % (n - 1) if n else "red"}"/></pattern>' for n in range(6))
    plain = '<pattern id="q" width="10" height="10" patternUnits="userSpaceOnUse"><rect width="10" height="10" fill="red"/></pattern>'
    started = time.perf_counter()
    image = picture(svg(f'<defs>{patterns}{plain}</defs><rect width="100" height="100" fill="url(#p5)"/>'
                        f'<rect width="40" height="40" fill="url(#q)"/><rect x="60" y="60" width="40" height="40" fill="blue"/>'))
    assert near(seen(image, .2, .2), RED) and near(seen(image, .8, .8), BLUE) and near(seen(image, .8, .2), WHITE)
    assert time.perf_counter() - started < 30


def test_wmf_with_very_many_brushes():
    brush = (0x02FC, struct.pack("<HIH", 0, 0xFF, 0))
    box = (0x041B, struct.pack("<4h", 72, 72, 24, 24))
    started = time.perf_counter()
    image = picture(wmf(*[brush] * 30_000, (0x012D, struct.pack("<H", 29_999)), box))
    assert near(seen(image, .5, .5), RED) and time.perf_counter() - started < 30
    # a number that is free again goes to the next brush
    blue = (0x02FC, struct.pack("<HIH", 0, 0xFF0000, 0))
    image = picture(wmf(brush, brush, (0x01F0, struct.pack("<H", 0)), blue, (0x012D, struct.pack("<H", 0)), box))
    assert near(seen(image, .5, .5), BLUE)


def test_words_of_a_drawing_stand_apart_in_a_text_file(tmp_path):
    import base64
    src = tmp_path / "in.fb2"
    src.write_text('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
                   'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>T</book-title><lang>en</lang>'
                   '</title-info></description><body><section><p>before<image l:href="#drawing1.png" alt="In the box"/>after</p>'
                   '<p><image l:href="#drawing1.png" alt="In the box"/> one more</p></section></body>'
                   f'<binary id="drawing1.png" content-type="image/png">{base64.b64encode(png()).decode()}</binary></FictionBook>',
                   encoding="utf-8")
    m.convert_file(src, tmp_path / "out.txt")
    text = (tmp_path / "out.txt").read_text(encoding="utf-8")
    assert "before In the box after" in text and "In the box one more" in text


# ---------- one drawing at several sizes ----------

ROAD = svg('<circle cx="50" cy="50" r="40" fill="none" stroke="black"/><text x="20" y="55" font-size="14">Road</text>')
W_EXTENT = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"
A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
DRAW_NS, SVG_NS = (f"{{urn:oasis:names:tc:opendocument:xmlns:{name}:1.0}}" for name in ("drawing", "svg-compatible"))


def word_with(tmp_path, data, kind, *widths):
    """A Word file that shows one drawing in these widths, in points."""
    from docx.opc.packuri import PackURI
    from docx.shared import Pt
    doc = Document()
    for width in widths:
        doc.add_paragraph("Some words.")
        doc.add_picture(io.BytesIO(png((50, 50))), width=Pt(width))
    part = next(p for p in doc.part.package.iter_parts() if str(p.partname).endswith(".png"))
    part.partname, part._blob, part._content_type = PackURI(f"/word/media/image1.{kind}"), data, f"image/{kind}"
    doc.save(tmp_path / "x.docx")
    return tmp_path / "x.docx"


def odt_with(tmp_path, data, kind, *widths):
    frames = "".join(f'<text:p>Some words.</text:p><text:p><draw:frame text:anchor-type="as-char" svg:width="{w}pt" svg:height="{w}pt">'
                     f'<draw:image xlink:href="Pictures/a.{kind}"/></draw:frame></text:p>' for w in widths)
    spaces = "".join(f' xmlns:{short}="urn:oasis:names:tc:opendocument:xmlns:{name}:1.0"' for short, name in (
        ("office", "office"), ("text", "text"), ("draw", "drawing"), ("svg", "svg-compatible")))
    with zipfile.ZipFile(tmp_path / "x.odt", "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", f'<office:document-content{spaces} xmlns:xlink="http://www.w3.org/1999/xlink"><office:body><office:text>'
                                  f'{frames}</office:text></office:body></office:document-content>')
        z.writestr(f"Pictures/a.{kind}", data)
    return tmp_path / "x.odt"


def page_with(tmp_path, data, kind, *widths):
    (tmp_path / f"a.{kind}").write_bytes(data)
    return page(tmp_path, "".join(f'<p>Some words.</p><p><img src="a.{kind}" style="width: {w}pt"></p>' for w in widths))


def epub_with(tmp_path, data, kind, *widths):
    body = "".join(f'<p>Some words.</p><p><img src="a.{kind}" alt="" style="width: {w}pt"/></p>' for w in widths)
    with zipfile.ZipFile(tmp_path / "x.epub", "w") as z:
        z.writestr("mimetype", "application/epub+zip")
        z.writestr("META-INF/container.xml", '<container xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles>'
                                             '<rootfile full-path="c.opf"/></rootfiles></container>')
        z.writestr("c.opf", f'<package xmlns="http://www.idpf.org/2007/opf"><metadata/><manifest><item id="p" href="p.xhtml" media-type='
                            f'"application/xhtml+xml"/><item id="a" href="a.{kind}" media-type="image/{kind}"/></manifest>'
                            f'<spine><itemref idref="p"/></spine></package>')
        z.writestr("p.xhtml", f'<html xmlns="http://www.w3.org/1999/xhtml"><head><title>T</title></head><body>{body}</body></html>')
        z.writestr(f"a.{kind}", data)
    return tmp_path / "x.epub"


def sharpness(src, tmp_path):
    """[(width on the page in points, pixels for each inch)] of the pictures in the result, a Word or an ODT file."""
    found, word = [], src.suffix != ".docx"
    out = tmp_path / ("out.docx" if word else "out.odt")
    m.convert_file(src, out, report=[])
    with zipfile.ZipFile(out) as z:
        if word:
            names = {rel.get("Id"): "word/" + rel.get("Target") for rel in etree.fromstring(z.read("word/_rels/document.xml.rels"))}
            for el in etree.fromstring(z.read("word/document.xml")).iter(W_EXTENT):
                found.append((int(el.get("cx")) / 12700, names[next(el.getparent().iter(A_BLIP)).get(R_EMBED)]))
        else:
            for el in etree.fromstring(z.read("content.xml")).iter(DRAW_NS + "frame"):
                href = next(el.iter(DRAW_NS + "image")).get("{http://www.w3.org/1999/xlink}href")
                found.append((extras.points(el.get(SVG_NS + "width")), href))
        return [(round(width), Image.open(io.BytesIO(z.read(name))).width / width * 72) for width, name in found]


@pytest.mark.parametrize("make", [word_with, odt_with, page_with, epub_with])
@pytest.mark.parametrize("kind, data", [("svg", ROAD), ("emf", emf(RED_BRUSH, TAKE, BOX))])
@pytest.mark.parametrize("widths", [(30, 400), (400, 30), (30, 400, 30, 90)])
def test_one_drawing_at_several_sizes_is_always_sharp(tmp_path, make, kind, data, widths):
    found = sharpness(make(tmp_path, data, kind, *widths), tmp_path)
    assert [width for width, _ in found] == list(widths)
    assert all(dpi > 230 for _, dpi in found), found


def test_a_drawing_shown_larger_than_it_is(tmp_path):
    (_, dpi), = sharpness(page_with(tmp_path, ROAD, "svg", 400), tmp_path)
    assert dpi > 290


def test_a_drawing_in_a_growing_row_of_sizes_is_not_drawn_every_time(tmp_path, monkeypatch):
    calls, draw = [], drawing.draw
    monkeypatch.setattr(drawing, "draw", lambda *args: calls.append(1) or draw(*args))
    for make in (word_with, odt_with, page_with, epub_with):
        calls.clear()
        assert len(sharpness(make(tmp_path, ROAD, "svg", *range(20, 220, 4)), tmp_path)) == 50
        assert len(calls) <= 12


def test_picture_in_a_group_is_as_sharp_as_the_group_is_large():
    import office_shapes
    page, found = drawing.Page(500, 500), []
    small = office_shapes.sharp_picture(found, page, lambda: ROAD, (0, 0, 0, 0), (0, 0, 50, 50))
    assert small.width < 400 and office_shapes.sharp_picture(found, page, lambda: ROAD, (0, 0, 0, 0), (0, 0, 60, 60)) is small
    page.transform((10, 0, 0, 10, 0, 0))
    assert office_shapes.sharp_picture(found, page, lambda: ROAD, (0, 0, 0, 0), (0, 0, 40, 40)).width > 1600


# ---------- quickly ----------

def test_the_same_drawing_again_and_again_is_drawn_once(tmp_path, monkeypatch):
    calls, draw = [], drawing.draw
    monkeypatch.setattr(drawing, "draw", lambda *args: calls.append(1) or draw(*args))
    data = emf(RED_BRUSH, TAKE, BOX).hex()
    src = tmp_path / "x.rtf"
    src.write_text(r"{\rtf1 " + (r"Some words\par{\pict\emfblip\picwgoal2000\pichgoal2000 " + data + r"}\par ") * 20 + "}", encoding="ascii")
    assert len(sharpness(src, tmp_path)) == 20 and len(calls) == 1


def test_svg_with_very_many_empty_texts_is_read_quickly():
    start = time.perf_counter()
    assert drawing.draw(svg('<rect width="50" height="50"/><text>The</text>' + "<text/>" * 60_000 + "<text>end</text>")).text == "The end"
    assert time.perf_counter() - start < 10  # it was about 30


def test_a_very_long_word_in_a_shape_is_set_quickly():
    import office_shapes
    font = office_shapes.Words(office_shapes.Theme()).font("Arial")
    start = time.perf_counter()
    lines = office_shapes.Letters([office_shapes.Par([office_shapes.Run("road" * 40_000, font, 10)])], 200).lines
    assert time.perf_counter() - start < 5  # it was about 30
    assert "".join(text for line in lines for _, text in line[0]) == "road" * 40_000
    assert all(190 < line[1] <= 200 for line in lines[:-1])


def test_svg_rules_that_cannot_fit_are_not_compared():
    import svg_drawing
    rules = "".join(f".c{n}, #i{n} {{fill: red}}" for n in range(1000)) + "rect.a[width]{fill:blue} *{stroke:none} .a.b.b{fill:lime} #i5{fill:red}"
    reader = svg_drawing.Reader(svg_drawing.parse(svg(f'<style>{rules}</style><rect class="b a" width="9"/><rect class="a" width="9"/>'
                                                      f'<g class="a" id="i5"/><rect/>')), None)
    looks = [reader.rules.looks(el)[0].get("fill") for el in reader.root][1:]
    assert looks == ["lime", "blue", "red", None] and reader.rules.compared < 40
