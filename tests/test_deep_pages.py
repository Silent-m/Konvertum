"""Web pages and EPUB pages with tags nested hundreds of levels deep (careless pages that open a tag on
every line and never close it): the text is kept, or the report says what is missing.
Run with: python -m pytest"""
import re
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402


def nested(levels, tag="div"):
    return "<p>Start.</p>" + f"<{tag}>x " * levels + "Deep." + f"</{tag}>" * levels + "<p>End.</p>"


def text_of(path):
    return " ".join(re.sub(r"<[^>]+>", " ", Path(path).read_text(encoding="utf-8")).split())


def epub(path, body):
    page = ('<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>T'
            f'</title></head><body>{body}</body></html>')
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/epub+zip")
        z.writestr("META-INF/container.xml", '<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:'
                   'tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="c.opf" media-type="application/'
                   'oebps-package+xml"/></rootfiles></container>')
        z.writestr("c.opf", '<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" '
                   'unique-identifier="id"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T'
                   '</dc:title><dc:identifier id="id">x</dc:identifier><dc:language>en</dc:language></metadata>'
                   '<manifest><item id="p" href="p.xhtml" media-type="application/xhtml+xml"/></manifest>'
                   '<spine><itemref idref="p"/></spine></package>')
        z.writestr("p.xhtml", page)
    return path


@pytest.mark.parametrize("levels", [300, 1000])
@pytest.mark.parametrize("tag", ["div", "font"])
def test_deep_web_page_keeps_all_its_text(tmp_path, levels, tag):
    src = tmp_path / "deep.html"
    src.write_text(f"<html><body>{nested(levels, tag)}</body></html>", encoding="utf-8")
    report = []
    text = text_of(m.convert_file(src, tmp_path / "deep.fb2", report=report))
    assert text.split().count("x") == levels and "Deep. End." in text and not report


def test_too_deep_web_page_is_reported(tmp_path):
    src = tmp_path / "deep.html"
    src.write_text(f"<html><body>{nested(3000)}</body></html>", encoding="utf-8")
    report = []
    m.convert_file(src, tmp_path / "deep.fb2", report=report)
    text = text_of(tmp_path / "deep.fb2")
    assert "Deep. End." in text or any("2,048 levels" in line for line in report)  # some lxml builds have no limit


@pytest.mark.parametrize("levels", [300, 1000])
def test_deep_epub_page_keeps_all_its_text(tmp_path, levels):
    src = epub(tmp_path / "deep.epub", nested(levels))
    report = []
    text = text_of(m.convert_file(src, tmp_path / "deep.fb2", report=report))
    assert text.split().count("x") == levels and "Deep. End." in text and not report


def test_deep_page_becomes_a_word_file(tmp_path):
    src = tmp_path / "deep.html"
    src.write_text(f"<html><body>{nested(1000)}</body></html>", encoding="utf-8")
    from docx import Document
    doc = Document(str(m.convert_file(src, tmp_path / "deep.docx")))
    text = " ".join(p.text for p in doc.paragraphs)
    assert text.split().count("x") == 1000 and "End." in text


def test_many_deep_tags_side_by_side_are_quick(tmp_path):
    import time
    words = "".join(f"<b>word{i} </b>" for i in range(100_000))
    src = tmp_path / "wide.html"
    src.write_text(f"<html><body>{'<div>' * 120}<p>{words}</p>{'</div>' * 120}</body></html>", encoding="utf-8")
    start = time.monotonic()
    m.convert_file(src, tmp_path / "wide.fb2")
    assert time.monotonic() - start < 30
    text = text_of(tmp_path / "wide.fb2")
    assert "word0 " in text and "word99999" in text


def test_deep_tags_keep_text_tails_and_comments_in_order():
    from lxml import etree
    import html_to_fb2
    root = etree.fromstring("<r>A<a>B<b>C<c>D</c>E<!--x-->F</b>G</a>H<a>I</a>J</r>")
    assert html_to_fb2.flatten_deep(root, limit=1) == 2  # b and c
    assert etree.tostring(root, method="html") == b"<r>A<a>BCDE<!--x-->FG</a>H<a>I</a>J</r>"
