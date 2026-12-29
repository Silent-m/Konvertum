"""PDF files: each footnote stands on the page of its mark, also when there are many or long ones."""
import re
import sys
from pathlib import Path

import pypdfium2

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_to_docx as m  # noqa: E402

BOOK = """<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"><description>
<title-info><book-title>T</book-title></title-info></description><body><section>%s</section></body>
<body name="notes">%s</body></FictionBook>"""


def pages(tmp_path, text, notes):
    (tmp_path / "a.fb2").write_text(BOOK % (text, "".join(
        f'<section id="n{n}"><title><p>{n}</p></title><p>{note}</p></section>' for n, note in enumerate(notes))), "utf-8")
    m.convert_file(tmp_path / "a.fb2", tmp_path / "a.pdf")
    doc = pypdfium2.PdfDocument(tmp_path / "a.pdf")
    try:
        return [page.get_textpage().get_text_range() for page in doc]
    finally:
        doc.close()


def mark(n):
    return f'<a l:href="#n{n}" type="note">[{n}]</a>'


def test_a_note_stands_on_the_page_of_its_mark(tmp_path):
    text = "".join(f"<p>{'word ' * 150}MARK{n}x{mark(n)} {'word ' * 150}</p>" for n in range(12))
    found = pages(tmp_path, text, [f"NOTE{n}x" for n in range(12)])
    assert len(found) > 3
    for page in found:
        assert re.findall(r"MARK(\d+)x", page) == re.findall(r"NOTE(\d+)x", page)


def test_long_notes_close_together(tmp_path):
    """Together they do not fit on a page: the last ones stand on the next page."""
    text = f"<p>Before</p><p>One{mark(0)}, two{mark(1)}, three{mark(2)}, four{mark(3)} last.</p><p>After</p>"
    found = "".join(pages(tmp_path, text, [f"START{n}x {'word ' * 420}END{n}x" for n in range(4)]))
    assert re.findall(r"(?:START|END)\dx", found) == [f"{end}{n}x" for n in range(4) for end in ("START", "END")]
    assert found.count("last.") == 1 and found.count("After") == 1
