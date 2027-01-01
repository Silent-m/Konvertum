"""The choices of notes, headers, comments and PDF pages in the interface."""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
pytest.importorskip("tkinter")

import fb2_gui  # noqa: E402
import fb2_i18n  # noqa: E402
from test_settings_memory import start  # noqa: E402, F401


def test_what_is_kept_is_remembered(start):  # noqa: F811
    app = start()
    app.notes_place.set("All together at the end")
    app.no_headers.set(True)
    app.no_comments.set(True)
    options = start().options()
    assert (options.notes, options.headers, options.comments) == ("end", False, False)


def test_pages_belong_to_one_pdf_file(start, tmp_path, monkeypatch):  # noqa: F811
    for name in ("a.pdf", "b.pdf", "c.docx"):
        (tmp_path / name).write_bytes(b"%PDF-1.4")
    app = start()

    def is_shown():
        return bool(app.pages_box.grid_info())
    assert not is_shown()
    app.set_sources([tmp_path / "a.pdf"])
    assert is_shown() and app.pages.get() == "All" and app.options().pdf_pages == ""
    app.pages.set("5-20")
    assert app.options().pdf_pages == "5-20"
    app.set_sources([tmp_path / "b.pdf"])  # the pages are not those of this file
    assert app.pages.get() == "All"
    app.pages.set("5-20")
    for others in ([tmp_path / "a.pdf", tmp_path / "b.pdf"], [tmp_path / "c.docx"]):
        app.set_sources(others)
        assert not is_shown() and app.options().pdf_pages == ""
    app.src.set(str(tmp_path / "a.pdf"))  # typed
    app.take_typed()
    assert is_shown()
    app.pages.set("5-20")
    assert start().pages.get() == "All"  # not remembered

    said = []
    monkeypatch.setattr(app, "warn", said.append)
    monkeypatch.setattr(app, "busy", lambda *args: said.append("started"))
    app.pages.set("20-5")
    app.start()
    assert said == ["The pages 20-5 are in the wrong order. Did you mean 5-20?"]
    app.pages.set("5-20")
    app.start()
    assert said[1:] == ["started"]


def test_all_pages_in_both_languages(start, monkeypatch, tmp_path):  # noqa: F811
    app = start()
    app.build()
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    app.build()
    assert app.pages.get() == "Все" and app.chosen_pages() == ""
    app.pages.set("all")
    assert app.chosen_pages() == ""
    app.pages.set("7")
    app.build()
    assert app.pages.get() == "7" and fb2_gui.tr("Pages:") == "Страницы:"


def test_the_lists_and_ticks_have_russian_texts():
    for text in (*fb2_gui.NOTE_CHOICES, "Notes:", "Leave out headers, footers and page numbers", "Leave out comments"):
        assert text in fb2_i18n.RU
