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
    app.deleted_text.set(True)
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


def test_settings_have_a_main_and_an_advanced_tab(start):
    app = start()
    app.show_settings()
    tabs = app.settings_window.tabs
    assert [tabs.tab(t, "text") for t in tabs.tabs()] == ["Main", "Advanced"]
    advanced = app.settings_window.nametowidget(tabs.tabs()[1])
    texts = [w.cget("text") for w in advanced.winfo_children()[0].winfo_children() + advanced.winfo_children()[1]
             .winfo_children() if isinstance(w, (tk.ttk.Label, tk.ttk.Checkbutton))]
    assert "Encoding of text files:" in texts and "Make PDF files with:" in texts
    assert "Keep text deleted with Track Changes, struck out (Word, RTF and ODT files)" in texts
    tabs.select(1)
    app.usual_settings()  # the window is made again, on the same tab
    assert app.settings_window.tabs.index("current") == 1


def every_widget(widget):
    yield widget
    for child in widget.winfo_children():
        yield from every_widget(child)


def test_the_language_is_chosen_in_one_place_on_the_main_tab(start):
    app = start()
    app.show_settings()
    win = app.settings_window
    tabs = win.tabs
    main, advanced = (win.nametowidget(t) for t in tabs.tabs())
    boxes = [w for w in every_widget(win) if isinstance(w, tk.ttk.Combobox) and "English" in w.cget("values")]
    assert len(boxes) == 1
    assert boxes[0] in list(every_widget(main)) and boxes[0] not in list(every_widget(advanced))
    win.destroy()


def test_no_choice_is_highlighted_at_opening_or_after_a_choice(start):
    app = start()
    for again in range(2):  # opened, and opened again
        app.show_settings()
        win = app.settings_window
        win.update()
        assert not isinstance(win.focus_get(), tk.ttk.Combobox)
        for tab in win.tabs.tabs():  # what the Tab key or a click on a tab would focus first
            first = win.tk.call("ttk::focusFirst", tab)
            assert not first or not isinstance(win.nametowidget(str(first)), tk.ttk.Combobox)
        boxes = [w for w in every_widget(win) if isinstance(w, tk.ttk.Combobox)]
        box = boxes[1]  # a choice made in a drop-down list
        box.focus_set()
        box.current(1)
        box.event_generate("<<ComboboxSelected>>")
        win.update()
        assert not isinstance(win.focus_get(), tk.ttk.Combobox)
        assert box.selection_present() == 0
        win.destroy()


def test_the_input_encoding_is_used_but_not_remembered(start, tmp_path):
    app = start()
    assert app.options().input_encoding == ""
    app.input_encoding.set("KOI8-R (Russian)")
    app.font_size.set("14")  # the settings file is written
    assert app.options().input_encoding == "koi8-r"
    saved = json.loads((tmp_path / "Konvertum" / "settings.json").read_text(encoding="utf-8"))["settings"]
    assert "input_encoding" not in saved
    assert start().options().input_encoding == ""


def test_fb2_can_be_chosen_for_a_folder_of_every_kind(start, tmp_path):
    folder = tmp_path / "books"
    folder.mkdir()
    (folder / "a.txt").write_text("Текст.", encoding="utf-8")
    app = start()
    app.set_sources([folder])
    assert "fb2" not in app.allowed_formats()  # FB2 books only: FB2 is what they are already
    app.folder_kinds.set("Every kind of file this program reads")
    assert "fb2" in app.allowed_formats()
    assert dict(app.format_buttons)["fb2"].instate(["!disabled"])


def shown_buttons(app):
    return [fmt for fmt, button in app.format_buttons if button.winfo_manager()]


def test_every_format_is_shown_at_first(start):
    app = start()
    assert shown_buttons(app) == ["docx", "odt", "rtf", "pdf", "epub", "txt", "html", "md", "fb2"]


def test_formats_never_used_can_be_hidden_and_this_is_remembered(start, tmp_path):
    app = start()
    for fmt in ("odt", "rtf", "txt", "html", "md"):
        app.shown[fmt].set(False)
    assert shown_buttons(app) == ["docx", "pdf", "epub", "fb2"]
    saved = json.loads((tmp_path / "Konvertum" / "settings.json").read_text(encoding="utf-8"))["settings"]
    assert saved["formats"] == ["docx", "pdf", "epub", "fb2"]
    again = start()
    assert shown_buttons(again) == ["docx", "pdf", "epub", "fb2"]
    assert again.options() == Options()  # hiding buttons changes nothing in the books themselves


def test_a_hidden_format_is_no_longer_chosen(start, tmp_path):
    app = start()
    app.fmt.set("rtf")
    app.shown["rtf"].set(False)
    assert app.fmt.get() == "docx"


def test_at_least_two_formats_stay_shown(start):
    app = start()
    for fmt in list(app.shown):
        app.shown[fmt].set(False)
    assert len(shown_buttons(app)) == 2


def test_a_file_can_always_become_a_shown_format(start, tmp_path):
    app = start()
    for fmt in ("docx", "odt", "rtf", "pdf", "txt", "html", "md"):
        app.shown[fmt].set(False)  # EPUB and FB2 are left
    book = tmp_path / "book.epub"
    book.write_bytes(b"")
    app.set_sources([book])
    assert app.fmt.get() == "fb2"  # an EPUB book cannot become EPUB, so FB2 it is
    fb2 = tmp_path / "book.fb2"
    fb2.write_bytes(b"")
    app.set_sources([fb2])
    assert app.fmt.get() == "epub"


def test_restore_default_settings_shows_every_format_again(start):
    app = start()
    app.show_settings()
    app.shown["md"].set(False)
    app.usual_settings()
    assert "md" in shown_buttons(app)
    app.settings_window.destroy()


def test_tick_boxes_are_white_on_every_computer(start):
    app = start()
    fb2_gui.white_tick_boxes(app.root)
    assert "White.indicator" in str(fb2_gui.ttk.Style(app.root).layout("TCheckbutton"))
    box = app.root.tick_images["normal"]
    middle = box.height() // 2
    assert tuple(box.get(middle, middle)) == (255, 255, 255)  # white inside
    assert tuple(box.get(0, middle)) == (0x33, 0x33, 0x33)  # a dark border


def test_drop_down_boxes_are_white_on_linux(start):
    app = start()
    fb2_gui.white_fields(app.root)
    style = fb2_gui.ttk.Style(app.root)
    assert style.lookup("TCombobox", "fieldbackground", ["readonly"]) == "#ffffff"
    assert style.lookup("TCombobox", "fieldbackground", ["readonly", "disabled"]) != "#ffffff"
    assert style.lookup("TEntry", "fieldbackground") == "#ffffff"
