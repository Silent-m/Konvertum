"""In a folder only the kinds of files that were chosen are found."""
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_cancel  # noqa: E402
import fb2_to_docx as m  # noqa: E402

NAMES = ("a.fb2", "b.fb2.zip", "c.epub", "d.docx", "e.docm", "f.doc", "s.dotx", "t.dotm", "g.odt", "h.rtf", "i.mobi", "j.azw3", "k.html", "l.htm",
         "m.md", "n.TXT", "o.cbz", "q.pdf", "r.fb3", "p.jpg", "~$d.docx")


@pytest.fixture
def folder(tmp_path):
    (tmp_path / "in").mkdir()
    for name in NAMES:
        if not name.endswith(".zip"):
            (tmp_path / ("in" if name == "d.docx" else ".") / name).write_bytes(b"")
    for name, books in (("b.fb2.zip", ["b.fb2"]), ("two.zip", ["x.fb2", "y.epub"]), ("one.zip", ["z.epub"])):
        with zipfile.ZipFile(tmp_path / name, "w") as zf:
            for book in books:
                zf.writestr(book, "")
    return tmp_path


def names(folder, *kinds):
    return {p.relative_to(folder).as_posix() for p in (m.find_books([folder], kinds) if kinds else m.find_books([folder]))}


def test_only_the_chosen_kinds_are_found(folder):
    fb2 = {"a.fb2", "b.fb2.zip", "two.zip/x.fb2", "two.zip/y.epub", "one.zip"}
    assert names(folder) == names(folder, "fb2") == fb2  # as in every earlier version
    assert names(folder, "word") == {"in/d.docx", "e.docm", "f.doc", "s.dotx", "t.dotm"}
    assert names(folder, "html", "txt") == {"k.html", "l.htm", "n.TXT"}
    assert names(folder, "kindle") == {"i.mobi", "j.azw3"}
    assert names(folder, "fb3") == {"r.fb3"}
    assert names(folder, "epub") == {"c.epub", "two.zip/y.epub", "one.zip"}
    assert names(folder, *m.FILE_KINDS) == fb2 | {
        "c.epub", "in/d.docx", "e.docm", "f.doc", "s.dotx", "t.dotm", "g.odt", "h.rtf", "i.mobi", "j.azw3", "k.html", "l.htm", "m.md", "n.TXT", "o.cbz", "q.pdf", "r.fb3"}


def test_search_without_subfolders_and_with_a_limit(folder):
    assert {p.name for p in m.find_books([folder], ("word",), subfolders=False)} == {"e.docm", "f.doc", "s.dotx", "t.dotm"}
    assert len(m.find_books([folder], ("word",), limit=5)) == 5
    with pytest.raises(m.TooManyFiles):
        m.find_books([folder], ("word",), limit=2)
    with pytest.raises(m.TooManyFiles):  # the books in a zip archive count one by one
        m.find_books([folder / "two.zip"], limit=1)


def test_cancel_stops_the_search(folder):
    fb2_cancel.REQUEST.set()
    try:
        with pytest.raises(fb2_cancel.Cancelled):
            m.find_books([folder])
    finally:
        fb2_cancel.REQUEST.clear()


def test_results_in_the_same_subfolders(folder):
    books = m.find_books([folder], ("fb2", "word"))
    plan = m.plan_batch(books, folder / "out", "txt", root=folder)
    outs = {out.relative_to(folder / "out").as_posix() for _, out, _ in plan}
    assert "in/d.txt" in outs and "a.txt" in outs and "x.txt" in outs  # x.fb2 is inside two.zip


def test_every_kind_is_covered():
    suffixes = {s for kind in m.FILE_KINDS.values() for s in kind}
    assert set(m.DOCUMENT_KINDS) | set(m.WORD_SUFFIXES) | set(m.KINDLE_SUFFIXES) | {".fb2", ".zip", ".epub"} == suffixes | {".dot"}


def test_a_file_chosen_by_name_is_always_taken(folder):
    assert m.find_books([folder / "c.epub"], ("fb2",)) == [folder / "c.epub"]
