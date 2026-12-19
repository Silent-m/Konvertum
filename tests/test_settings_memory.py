"""The Settings choices are remembered between starts; the first start keeps the usual defaults.
Run with: python -m pytest"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
tk = pytest.importorskip("tkinter")

import fb2_gui  # noqa: E402
import fb2_i18n  # noqa: E402
from fb2_to_docx import Options  # noqa: E402


@pytest.fixture
def start(tmp_path, monkeypatch):
    """A function that starts the program window with its settings folder in tmp_path."""
    monkeypatch.setenv("APPDATA", str(tmp_path))
    monkeypatch.setattr(fb2_i18n, "_settings_to_read", fb2_i18n.settings_file)
    windows = []

    def start():
        try:
            root = tk.Tk()
        except tk.TclError:
            pytest.skip("no screen to show windows on")
        windows.append(root)
        return fb2_gui.App(root)
    yield start
    for root in windows:
        root.destroy()


def test_first_start_keeps_the_usual_settings(start, tmp_path):
    app = start()
    assert app.options() == Options()  # the same settings as every earlier version
    assert (app.folder_kinds.get(), app.names.get()) == ("FB2 books only", "Same base name as the input file")
    assert not (tmp_path / "Konvertum" / "settings.json").exists()  # nothing is written just by starting


def test_choices_are_remembered(start, tmp_path):
    app = start()
    app.toc_levels.set("All")
    app.breaks.set("Each chapter")
    app.no_pictures.set(True)
    app.blue_links.set(True)
    app.font.set("Georgia")
    app.font_size.set("14")
    app.margins.set("Wide (2.5 cm)")
    app.paper.set("A5 (14.8 × 21 cm)")
    app.encoding.set("Windows-1251 (Cyrillic, for older e-book readers)")
    app.pdf_maker.set("LibreOffice")
    app.epub_spacing.set("Double")
    app.folder_kinds.set("Every kind of file this program reads")
    app.names.set("Author - Title")
    expected = app.options()
    saved = json.loads((tmp_path / "Konvertum" / "settings.json").read_text(encoding="utf-8"))["settings"]
    assert saved["margins"] == 2.5 and saved["folder_kinds"] is True and saved["names"] == "{last} {first} - {title}"
    again = start()
    assert again.options() == expected
    assert (again.folder_kinds.get(), again.names.get()) == ("Every kind of file this program reads", "Author - Title")


def test_unusable_saved_choices_fall_back_to_defaults(start, tmp_path):
    folder = tmp_path / "Konvertum"
    folder.mkdir()
    (folder / "settings.json").write_text(json.dumps({"language": "en", "settings": {
        "toc_levels": 7, "margins": "wide", "no_pictures": "yes", "font": "<b>", "folder_kinds": 1,
        "font_size": 14}}), encoding="utf-8")
    app = start()
    assert app.options() == Options(font_size=14)
    assert app.folder_kinds.get() == "FB2 books only"


def test_back_to_the_usual_settings(start):
    app = start()
    app.font.set("Arial")
    app.info_page.set(True)
    app.show_settings()
    app.usual_settings()
    assert app.options() == Options()
    app.settings_window.destroy()
    assert start().options() == Options()
