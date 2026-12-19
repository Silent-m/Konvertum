"""Tests for web links in DOCX, ODT and RTF files: they are clickable, also in footnotes, and only
safe kinds of link are. Run with: python -m pytest"""
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

BOOK = """<?xml version="1.0" encoding="utf-8"?>
<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
<description><title-info><book-title>Links</book-title><lang>en</lang></title-info></description>
<body><section><title><p>Chapter</p></title>
<p>See <a l:href="https://example.org/a b?x=&quot;1&quot;">the <strong>site</strong></a>, write to
<a l:href="mailto:someone@example.org">mail</a>, call <a l:href="tel:+33100000000">phone</a>,
get <a l:href="ftp://files.example.org/book.zip">file</a>, but not <a l:href="javascript:alert(1)">script</a>
nor <a l:href="file:///C:/Windows/win.ini">local</a>.<a l:href="#n1" type="note">[1]</a></p>
</section></body>
<body name="notes"><section id="n1"><title><p>1</p></title>
<p>Note with <a l:href="https://example.org/note">a link</a>.</p></section></body>
</FictionBook>"""

SAFE = ["https://example.org/a%20b?x=%221%22", "mailto:someone@example.org", "tel:+33100000000",
        "ftp://files.example.org/book.zip"]


def book(tmp_path):
    src = tmp_path / "links.fb2"
    src.write_text(BOOK, encoding="utf-8")
    return src


def test_web_address():
    assert m.web_address(" https://a.org/x y ") == "https://a.org/x%20y"
    assert m.web_address('http://a.org/"><script>') == "http://a.org/%22%3E%3Cscript%3E"
    for bad in ("javascript:alert(1)", "file:///etc/passwd", "data:text/html,x", "#n1", "", None,
                "https://a.org/" + "x" * 3000):
        assert m.web_address(bad) is None


def test_docx_links_clickable(tmp_path):
    out = m.convert_file(book(tmp_path), tmp_path / "links.docx")
    with zipfile.ZipFile(out) as z:
        doc, rels = z.read("word/document.xml").decode(), z.read("word/_rels/document.xml.rels").decode()
        note_rels = z.read("word/_rels/footnotes.xml.rels").decode()
        notes = z.read("word/footnotes.xml").decode()
    targets = re.findall(r'Target="([^"]+)" TargetMode="External"', rels)
    assert sorted(targets) == sorted(t.replace("&", "&amp;") for t in SAFE)
    assert doc.count("<w:hyperlink r:id=") == 4
    assert "javascript" not in rels and "file:" not in rels and "script" in doc  # the text stays
    assert re.findall(r'Target="([^"]+)" TargetMode="External"', note_rels) == ["https://example.org/note"]
    assert re.search(r"<w:hyperlink [^>]*\br:id=\"rId1\"", notes)
    # the link text keeps its own look (bold) and looks like a link
    link = re.search(r"<w:hyperlink r:id=.*?</w:hyperlink>", doc).group()
    assert "<w:b/>" in link and 'w:val="0563C1"' in link and "<w:u " in link


def test_odt_links_clickable(tmp_path):
    out = m.convert_file(book(tmp_path), tmp_path / "links.odt")
    with zipfile.ZipFile(out) as z:
        content = z.read("content.xml").decode()
    hrefs = [h for h in re.findall(r'<text:a [^>]*xlink:href="([^"]+)"', content) if not h.startswith("#")]
    assert sorted(hrefs) == sorted(SAFE + ["https://example.org/note"])
    assert "javascript" not in content.split("script</")[0].split("xlink:href")[-1]
    note = content[content.index("<text:note "):]
    assert 'xlink:href="https://example.org/note"' in note.split("</text:note>")[0]


def test_rtf_links_clickable(tmp_path):
    out = m.convert_file(book(tmp_path), tmp_path / "links.rtf")
    rtf = out.read_text(encoding="ascii")
    targets = re.findall(r'HYPERLINK "([^"]+)"', rtf)
    assert sorted(targets) == sorted(SAFE + ["https://example.org/note"])
    note = rtf[rtf.index(r"{\footnote"):]
    assert 'HYPERLINK "https://example.org/note"' in note
    assert "javascript" not in rtf and "file:" not in rtf


def test_other_formats_use_same_link_kinds(tmp_path):
    for fmt in ("epub", "html"):
        out = m.convert_file(book(tmp_path), tmp_path / f"links.{fmt}")
        text = out.read_bytes() if fmt == "html" else b"".join(
            zipfile.ZipFile(out).read(n) for n in zipfile.ZipFile(out).namelist() if n.endswith("html"))
        assert b'href="tel:+33100000000"' in text and b'href="ftp://files.example.org/book.zip"' in text
        assert b"javascript:" not in text and b"file:///" not in text
