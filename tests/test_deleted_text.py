"""Text deleted with Track Changes: left out of the book, or kept and struck out if the user chose so."""
import struct
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import doc_to_fb2  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from fb2_changes import using  # noqa: E402

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
BY = 'w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"'


def book(tmp_path, name, keep):
    """The paragraphs and cells of the FB2 book made from the file."""
    m.convert_file(tmp_path / name, tmp_path / "out.fb2", options=m.Options(deleted_text=keep))
    text = (tmp_path / "out.fb2").read_text("utf-8")
    text = text[text.index("<body>"):text.index("</body>")]
    return "".join(line.strip() for line in text.splitlines()).replace("strikethrough", "s")


def run(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def gone(text):
    return f'<w:del {BY}><w:r><w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>'


def par(content, end_deleted=False):
    end = f"<w:pPr><w:rPr><w:del {BY}/></w:rPr></w:pPr>" if end_deleted else ""
    return f"<w:p {W}>{end}{content}</w:p>"


def word_file(path, *blocks):
    doc = Document()
    for block in blocks:
        doc.element.body.insert(len(doc.element.body) - 1, parse_xml(block))
    doc.save(path)


def test_word_changes(tmp_path):
    moved = (f'<w:moveFrom {BY}><w:r><w:t>moved</w:t></w:r></w:moveFrom>'
             f'<w:ins {BY}>{run("new ")}</w:ins><w:moveTo {BY}>{run("moved ")}</w:moveTo>')
    word_file(tmp_path / "b.docx", par(run("one ") + gone("old ") + moved + run("two")),
              par(gone("whole"), True), par(run("first "), True), par(run("second "), True), par(run("third")))
    assert book(tmp_path, "b.docx", False).endswith("<p>one new moved two</p><p>first second third</p></section>")
    kept = book(tmp_path, "b.docx", True)
    assert "<p>one <s>old </s>new moved two</p><p><s>whole</s></p><p>first </p>" in kept


def test_deleted_rows_and_tables_of_a_word_file(tmp_path):
    def row(text, deleted):
        props = f"<w:trPr><w:del {BY}/></w:trPr>" if deleted else ""
        return f"<w:tr>{props}<w:tc>{par(gone(text) if deleted else run(text))}</w:tc></w:tr>"
    word_file(tmp_path / "b.docx", par(run("text")), f"<w:tbl {W}>{row('a', False)}{row('b', True)}</w:tbl>",
              par(run("then")), f"<w:tbl {W}>{row('c', True)}</w:tbl>", par(run("end")))
    assert "<table><tr><td>a</td></tr></table><p>then</p><p>end</p>" in book(tmp_path, "b.docx", False)
    kept = book(tmp_path, "b.docx", True)
    assert "<td><s>b</s></td>" in kept and "<td><s>c</s></td>" in kept


def test_rtf_changes(tmp_path):
    (tmp_path / "b.rtf").write_bytes(
        rb"{\rtf1 One {\deleted old {\footnote note}}{\mvf moved }two{\deleted\par}three\par \deleted a\plain b\par}")
    assert "<p>One twothree</p><p>b</p>" in book(tmp_path, "b.rtf", False)
    kept = book(tmp_path, "b.rtf", True)
    assert "<p>One <s>old </s>" in kept and "moved" not in kept and "<p>three</p><p><s>a</s>b</p>" in kept


@pytest.mark.parametrize("keep, text", [
    (False, "<p>One two</p><p>three</p>"),
    (True, "<p>One <s>old </s>two</p><p><s>whole</s></p><p>three</p>")])
def test_odt_changes(tmp_path, keep, text):
    names = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{p}:1.0"' for p in ("office", "text"))
    regions = "".join(
        f'<text:changed-region text:id="c{n}"><text:deletion><office:change-info/><text:p>{words}</text:p>'
        "</text:deletion></text:changed-region>" for n, words in ((1, "old "), (2, "whole")))
    body = (f'<text:tracked-changes>{regions}</text:tracked-changes><text:p>One <text:change text:change-id="c1"/>two'
            '</text:p><text:change text:change-id="c2"/><text:p>three</text:p>')
    with zipfile.ZipFile(tmp_path / "b.odt", "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", f"<office:document-content {names}><office:body><office:text>{body}</office:text>"
                                  "</office:body></office:document-content>")
    assert text in book(tmp_path, "b.odt", keep)


def test_old_word_marks_deleted_text():
    assert doc_to_fb2.char_props(struct.pack("<HB", 0x0800, 1)) == {"deleted": True}


def test_the_choice_ends_with_the_conversion():
    from fb2_changes import kept
    with using(True):
        assert kept()
    assert not kept() and not m.Options().deleted_text
