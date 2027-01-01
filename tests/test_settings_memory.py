"""The Settings choices are remembered between starts; the first start keeps the usual defaults.
Run with: python -m pytest"""
import json
import sys
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
tk = pytest.importorskip("tkinter")
from tkinter import font as tkfont  # noqa: E402

import fb2_dialogs  # noqa: E402
import fb2_gui  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_names  # noqa: E402
import pdf_process  # noqa: E402
from fb2_to_docx import ALL_FORMATS, FILE_KINDS, Options  # noqa: E402

USUAL_KINDS = tuple(kind for kind in FILE_KINDS if kind != "pdf")  # ticked at the start


@pytest.fixture
def start(tmp_path, monkeypatch):
    """A function that starts the program with its settings folder in tmp_path."""
    monkeypatch.setenv("APPDATA", str(tmp_path))
    monkeypatch.setattr(fb2_i18n, "_settings_to_read", fb2_i18n.settings_file)
    monkeypatch.setattr(fb2_i18n, "language", "en")  # another test may have left Russian
    monkeypatch.setattr(pdf_process, "PASSWORDS", pdf_process.PASSWORDS)  # an App puts its own there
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


def tick(app, *kinds):
    """Tick only these kinds of files."""
    for kind in kinds:
        app.kinds[kind].set(True)
    for kind, var in app.kinds.items():
        var.set(kind in kinds)


def test_first_start_keeps_the_usual_settings(start, tmp_path):
    app = start()
    assert app.options() == Options()  # the same settings as every earlier version
    assert (app.folder_kinds(), app.names.get()) == (USUAL_KINDS, "Same base name as the input file")
    assert not (tmp_path / "Konvertum" / "settings.json").exists()  # nothing is written just by starting


def test_choices_are_remembered(start, tmp_path):
    app = start()
    app.toc_levels.set("All")
    app.breaks.set("Each chapter")
    app.no_pictures.set(True)
    app.blue_links.set(True)
    app.deleted_text.set(True)
    app.text_look.set("In all files")
    app.font.set("Georgia")
    app.font_size.set("14")
    app.margins.set("Wide (2.5 cm)")
    app.paper.set("A5 (14.8 × 21 cm)")
    app.encoding.set("Windows-1251 (Cyrillic)")
    app.pdf_maker.set("LibreOffice")
    app.epub_spacing.set("Double")
    tick(app, "epub")
    app.subfolders.set(True)
    app.keep_structure.set(True)
    app.file_limit.set("250")
    app.names.set("Author - Title")
    expected = app.options()
    saved = json.loads((tmp_path / "Konvertum" / "settings.json").read_text(encoding="utf-8"))["settings"]
    assert saved["margins"] == 2.5 and saved["file_kinds"] == ["epub"] and saved["names"] == "{last} {first} - {title}"
    again = start()
    assert again.options() == expected
    assert (again.folder_kinds(), again.names.get()) == (("epub",), "Author - Title")
    assert (again.subfolders.get(), again.keep_structure.get(), again.limit()) == (True, True, 250)


def test_own_name_is_put_together_and_remembered(start, tmp_path):
    app = start()
    app.show_settings()
    win = app.settings_window
    app.names.set("My own")
    app.root.update()
    assert win.change_name.winfo_ismapped()
    win.change_name.invoke()
    app.root.update()
    assert app.name_pattern() == "{file}"
    box = win.own_name.box
    box.box.delete("1.0", "end")
    for step in ("series", "\\", "number", ". {", "title", "}"):
        box.add(step) if step in fb2_names.NAME_PARTS else box.type_text(step)
    app.root.update()
    assert app.name_pattern() == "{series}\\{number}. {{{title}}}"
    assert "My series" in win.own_name.example.text and "1. {My book}.docx" in win.own_name.example.text
    box.remove(next(w for w in box.box.winfo_children() if box.blocks[str(w)] == "number"))
    app.root.update()
    assert app.name_pattern() == "{series}\\. {{{title}}}"
    again = start()
    assert again.name_pattern() == app.name_pattern()
    again.show_settings()
    again.show_own_name()
    again.root.update()
    assert again.name_pattern() == app.name_pattern()  # showing it changes nothing
    again.usual_settings()
    assert (again.name_pattern(), again.own_name.get()) == ("{file}", "{file}")


@pytest.mark.parametrize("pattern", ["{nope}", "{title", "{title!r}", "{0}", "", 5, None])
def test_unusable_own_name_is_not_taken(start, tmp_path, pattern):
    (tmp_path / "Konvertum").mkdir()
    (tmp_path / "Konvertum" / "settings.json").write_text(
        json.dumps({"settings": {"names": "own", "own_name": pattern}}), encoding="utf-8")
    assert start().name_pattern() == "{file}"


@pytest.mark.parametrize("language", ["en", "ru"])
def test_lists_are_as_wide_as_their_longest_choice(start, language):
    app = start()
    fb2_i18n.language = language
    app.show_settings()
    app.root.update()
    boxes = [w for w in every_widget(app.settings_window) if isinstance(w, tk.ttk.Combobox)]
    assert len(boxes) >= 14
    for box in boxes:
        measure = tkfont.nametofont(str(box.cget("font"))).measure
        longest = max(map(measure, box.cget("values")))
        assert longest <= int(box.cget("width")) * measure("0") <= longest + 2 * measure("0")


def test_hints_appear_under_the_mouse_and_go(start, monkeypatch):
    monkeypatch.setattr(fb2_dialogs.Hint, "WAIT", 1)
    app = start()
    app.show_settings()
    win = app.settings_window
    app.root.update()

    def hints():
        return [w for w in every_widget(win) if w.winfo_class() == "Label"]
    assert not hints()  # nothing is explained before it is asked for
    box = win.picture_box
    for leaving in ("<Leave>", "<ButtonPress-3>"):
        box.event_generate("<Enter>")
        for _ in range(100):
            app.root.update()
            if hints():
                break
            app.root.after(5)
        assert len(hints()) == 1 and "from 300 to 10000" in hints()[0].cget("text")
        box.event_generate(leaving)
        assert not hints()
    box.event_generate("<Enter>")
    win.destroy()  # while a hint is on its way
    app.root.after(20)
    app.root.update()


def test_text_in_settings_can_be_selected(start):
    app = start()
    app.show_settings()
    app.root.update()
    win = app.settings_window
    widgets = list(every_widget(win))
    assert not [w for w in widgets if w.winfo_class() == "TLabel"]  # every text is one that can be selected
    tick = next(w for w in widgets if isinstance(w, fb2_dialogs.Tick) and w.words.text == "Leave out pictures")
    box = tick.words.box

    def mouse(*events):
        for name, x in events:
            box.event_generate(name, x=x, y=5)
        app.root.update()
    mouse(("<Button-1>", 5), ("<ButtonRelease-1>", 5))
    assert app.no_pictures.get() and not box.tag_ranges("sel")  # a click ticks
    box.event_generate("<Button-1>", x=1, y=5, time=5000)
    mouse(("<B1-Motion>", 60), ("<ButtonRelease-1>", 60))
    assert app.no_pictures.get() and box.tag_ranges("sel")  # dragging only selects
    other = next(w for w in widgets if isinstance(w, fb2_dialogs.Words) and w is not tick.words)
    other.box.event_generate("<Button-1>", x=1, y=1, time=9000)
    assert not box.tag_ranges("sel")  # nothing stays selected after a click elsewhere


def test_largest_number_of_files(start, tmp_path):
    app = start()
    app.show_settings()
    box = app.settings_window.limit_box
    box.delete(0, "end")
    assert (app.file_limit.get(), app.limit()) == ("", 1000)  # an empty box does not count
    for typed, limit in (("0", 1000), ("5001", 500), ("12a", 12), ("5000", 5000)):
        box.delete(0, "end")
        for place, letter in enumerate(typed):
            box.insert("end", letter)  # refused where it would leave 1 to 5000
        assert app.limit() == limit, typed
    app.settings_window.destroy()
    assert start().limit() == 5000


@pytest.mark.parametrize("language", ["en", "ru"])
def test_size_of_very_large_pictures(start, language):
    """The box has suggestions, and a number can be typed. What is no usable number does not count, and a note says so."""
    app = start()
    fb2_i18n.language = language
    app.show_settings()
    win = app.settings_window
    box, hint = win.picture_box, win.picture_note.text
    assert box.get() == fb2_i18n.tr("No") and app.options().picture_limit == 0
    e_readers = fb2_i18n.tr("To 1700 pixels")
    for typed, pixels, shown in (
            ("2000", 2000, "2000"), (" 3 200 px", 3200, "3200"), ("300", 300, "300"), ("10,000", 10000, "10000"),
            (e_readers.replace("1700", "1500"), 1500, "1500"), ("1700", 1700, e_readers), (fb2_i18n.tr("No"), 0, fb2_i18n.tr("No"))):
        box.set(typed)
        assert app.take_picture_size() and app.options().picture_limit == pixels, typed
        assert box.get() == shown and win.picture_note.text == hint
    box.set("1800")  # counts also when Convert is pressed at once
    assert app.options().picture_limit == 1800 and box.get() == "1800"
    for typed in ("", "299", "10001", "-500", "abc", "99999999999999999999", "2,5000", "To 1700 pix2000els"):
        box.set(typed)
        assert not app.take_picture_size(), typed
        assert box.get() == "1800" and app.options().picture_limit == 1800 and win.picture_note.text != hint
    box.current(0)
    box.event_generate("<<ComboboxSelected>>")
    assert app.options().picture_limit == 0 and win.picture_note.text == hint
    box.set("1900")
    app.take_picture_size()
    win.destroy()
    assert start().options().picture_limit == 1900


def test_settings_stay_open_after_an_unusable_size(start):
    app = start()
    app.show_settings()
    win = app.settings_window
    close = app.root.tk.call("wm", "protocol", win, "WM_DELETE_WINDOW")
    win.picture_box.set("20")
    app.root.tk.eval(close)
    assert win.winfo_exists() and win.picture_box.get() == "No"
    app.root.tk.eval(close)
    assert not win.winfo_exists()


@pytest.fixture
def convert(start, monkeypatch):
    """A function that converts a folder in the window: (results, every message shown)."""
    app, shown = start(), []

    def asked(title, text, parent=None):
        shown.append(text)
        return convert.answer
    for name in ("showinfo", "showwarning", "showerror", "askyesno", "askyesnocancel"):
        monkeypatch.setattr(fb2_gui.messagebox, name, asked)

    def convert(folder, out, fmt="txt"):
        shown.clear()
        app.set_sources([folder])
        app.fmt.set(fmt)
        app.out.set(str(out))
        app.start()
        for _ in range(600):
            app.root.update()
            if not app.worker.is_alive() and app.button.cget("text") == "Convert":
                break
            time.sleep(0.02)
        return sorted(p.relative_to(out).as_posix() for p in out.rglob("*") if p.is_file()), list(shown)
    convert.answer, convert.app = True, app
    return convert


def test_a_question_only_for_many_files(convert, tmp_path):
    for n in range(20):
        (tmp_path / f"{n}.md").write_text("text", encoding="utf-8")
    convert.answer = False
    assert convert(tmp_path, tmp_path / "out")[0] == []
    assert len(convert(tmp_path, tmp_path / "out")[1]) == 1
    (tmp_path / "0.md").unlink()
    results, shown = convert(tmp_path, tmp_path / "out")
    assert len(results) == 19 and len(shown) == 1 and shown[0].startswith("19 files were converted")


def test_files_that_cannot_be_opened_are_named_at_the_end(convert, tmp_path, monkeypatch):
    (tmp_path / "a.md").write_text("text", encoding="utf-8")

    def find(sources, kinds, subfolders, limit, unread):
        unread.append((tmp_path / "bad.md", "the disk is full."))
        return [tmp_path / "a.md"]
    monkeypatch.setattr(fb2_gui, "find_books", find)
    assert "bad.md: the disk is full." in convert(tmp_path, tmp_path / "out")[1][-1]


def test_converting_a_folder(convert, tmp_path, monkeypatch):
    monkeypatch.setattr(fb2_gui, "ASK_FROM", 1)
    folder, app = tmp_path / "in", convert.app
    (folder / "one" / "two").mkdir(parents=True)
    for name in ("a.html", "b.md", "c.txt", "one/a.html", "one/two/d.md"):
        (folder / name).write_text("text", encoding="utf-8")
    convert.answer = False
    results, shown = convert(folder, tmp_path / "no")
    assert results == [] and len(shown) == 1 and "without its subfolders: 2\n" in shown[0]  # c.txt is TXT already
    assert "Web pages: 1" in shown[0] and "left unchanged: 1" in shown[0] and "Convert them to TXT?" in shown[0]
    convert.answer = True
    assert convert(folder, tmp_path / "flat")[0] == ["a.txt", "b.txt"]
    app.keep_structure.set(True)  # has no meaning without subfolders
    assert convert(folder, tmp_path / "flat2")[0] == ["a.txt", "b.txt"]
    app.subfolders.set(True)
    assert convert(folder, tmp_path / "kept")[0] == ["a.txt", "b.txt", "one/a.txt", "one/two/d.txt"]
    app.keep_structure.set(False)
    assert convert(folder, tmp_path / "all")[0] == ["a (2).txt", "a.txt", "b.txt", "d.txt"]
    app.file_limit.set("4")
    results, shown = convert(folder, tmp_path / "many")
    assert results == [] and len(shown) == 1 and shown[0].startswith("More than 4 files were found")
    app.file_limit.set("5")
    assert len(convert(folder, tmp_path / "enough")[0]) == 4


def test_a_folder_converted_again_does_not_convert_its_results(convert, tmp_path):
    (tmp_path / "a.md").write_text("text", encoding="utf-8")
    for _ in range(2):
        convert(tmp_path, tmp_path, "html")
        assert {p.name for p in tmp_path.iterdir() if p.is_file()} == {"a.md", "a.html"}


def test_a_folder_without_files_mentions_the_subfolders(convert, tmp_path):
    (tmp_path / "in" / "one").mkdir(parents=True)
    (tmp_path / "in" / "one" / "a.md").write_text("text", encoding="utf-8")
    assert "Subfolders were not searched" in convert(tmp_path / "in", tmp_path / "out")[1][0]


def test_unusable_saved_choices_fall_back_to_defaults(start, tmp_path):
    folder = tmp_path / "Konvertum"
    folder.mkdir()
    (folder / "settings.json").write_text(json.dumps({"language": "en", "settings": {
        "toc_levels": 7, "margins": "wide", "no_pictures": "yes", "font": "<b>", "file_kinds": ["x", 1], "file_limit": 5001,
        "picture_limit": 50, "font_size": 14}}), encoding="utf-8")
    app = start()
    assert app.options() == Options(font_size=14, size_chosen=True)
    assert (app.folder_kinds(), app.limit()) == (USUAL_KINDS, 1000)


def test_keeping_all_spaces_is_remembered_and_put_back(start):
    app = start()
    assert not app.all_spaces.get() and not app.options().all_spaces
    app.all_spaces.set(True)
    app.save_choices()
    again = start()
    assert again.all_spaces.get() and again.options() == Options(all_spaces=True)
    again.show_settings()
    again.usual_settings()
    assert again.options() == Options()
    again.settings_window.destroy()
    assert start().options() == Options()


def test_back_to_the_usual_settings(start):
    app = start()
    app.font.set("Arial")
    app.info_page.set(True)
    tick(app, "txt")
    app.subfolders.set(True)
    app.file_limit.set("5")
    app.show_settings()
    app.usual_settings()
    assert app.options() == Options()
    assert (app.folder_kinds(), app.subfolders.get(), app.limit()) == (USUAL_KINDS, False, 1000)
    app.settings_window.destroy()
    assert start().options() == Options()


def test_settings_have_three_tabs(start):
    app = start()
    app.show_settings()
    tabs = app.settings_window.tabs
    assert [tabs.tab(t, "text") for t in tabs.tabs()] == ["Main", "Advanced", "Text files"]
    _, texts, letters = ([w.text for w in every_widget(app.settings_window.nametowidget(tab)) if isinstance(w, fb2_dialogs.Words)]
                         for tab in tabs.tabs())
    assert "Encoding of text files:" in letters and "Make PDF files with:" in texts
    assert "Keep text deleted with Track Changes, struck out (Word, ODT and RTF files)" in texts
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
    main, *others = (win.nametowidget(t) for t in tabs.tabs())
    boxes = [w for w in every_widget(win) if isinstance(w, tk.ttk.Combobox) and "Русский" in w.cget("values")]
    assert len(boxes) == 1
    assert boxes[0] in list(every_widget(main)) and not any(boxes[0] in list(every_widget(tab)) for tab in others)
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


def choose_for_one_file(app):
    app.input_encoding.set("KOI8-R (Russian)")
    app.paragraphs.set(list(fb2_gui.PARAGRAPH_CHOICES)[1])
    app.part_lines.set("Part 1")
    app.chapter_lines.set("Day 1; Epilogue")
    app.book_language.set(list(fb2_gui.LANGUAGE_CHOICES)[3])
    return app.options()


@pytest.mark.parametrize("first", ["tick", "choices"])
def test_all_settings_are_kept_if_the_user_ticks_it(start, first):
    app = start()
    assert not app.keep_all.get()
    if first == "tick":
        app.keep_all.set(True)
    chosen = choose_for_one_file(app)
    assert chosen != Options()
    app.keep_all.set(True)
    again = start()
    assert again.keep_all.get() and again.options() == chosen
    again.keep_all.set(False)
    assert again.options() == chosen  # they stay until the program is closed
    third = start()
    assert not third.keep_all.get() and third.options() == Options()


def test_restore_default_settings_also_unticks_keeping_all(start):
    app = start()
    app.keep_all.set(True)
    choose_for_one_file(app)
    app.show_settings()
    app.usual_settings()
    assert not app.keep_all.get() and app.options() == Options()
    assert start().options() == Options()


def test_unusable_kept_choices_are_not_taken(start):
    fb2_i18n.save_settings(settings={"keep_all": True, "input_encoding": "nope", "paragraphs": 5, "book_language": None,
                                     "part_lines": ["x"], "chapter_lines": "x" * 100000})
    assert start().options() == Options()


def test_fb2_can_be_chosen_for_a_folder_of_every_kind(start, tmp_path):
    folder = tmp_path / "books"
    folder.mkdir()
    (folder / "a.txt").write_text("Текст.", encoding="utf-8")
    app = start()
    tick(app, "fb2")
    app.set_sources([folder])
    assert "fb2" not in app.allowed_formats()  # FB2 books only: FB2 is what they are already
    app.kinds["txt"].set(True)
    assert "fb2" in app.allowed_formats()
    assert dict(app.format_buttons)["fb2"].instate(["!disabled"])


def test_fb2_can_be_chosen_before_a_file_is(start, tmp_path):
    app = start()
    button = dict(app.format_buttons)["fb2"]
    assert all(button.instate(["!disabled"]) for _, button in app.format_buttons)
    assert app.fmt.get() == "docx"  # the format chosen at first stays the same
    button.invoke()
    for name, wanted, can_be_chosen in (("a.docx", "fb2", True), ("a.epub", "fb2", True), ("a.fb2", "docx", False)):
        (tmp_path / name).write_bytes(b"")
        app.set_sources([tmp_path / name])
        assert app.fmt.get() == wanted
        assert button.instate(["!disabled"]) == can_be_chosen  # an FB2 book is in that format already


def test_one_kind_of_file_stays_ticked(start):
    app = start()
    tick(app, "fb2")
    app.kinds["fb2"].set(False)
    assert app.folder_kinds() == ("fb2",)
    app.kinds["md"].set(True)
    app.kinds["fb2"].set(False)
    assert app.folder_kinds() == ("md",)


def test_files_window_shows_the_ticked_kinds_first(start, monkeypatch):
    app = start()
    offered = []
    monkeypatch.setattr(fb2_gui.filedialog, "askopenfilenames", lambda **more: offered.append(more["filetypes"]) or ())

    def types():
        app.pick_input()
        return offered[-1]
    usual = types()
    assert usual[0][0] == "All books and documents" and usual[-1] == ("All files", "*.*")
    assert usual[0][1].split() == ["*" + suffix for kind in FILE_KINDS.values() for suffix in kind]
    assert sorted(usual[0][1].split()) == sorted(" ".join(pattern for _, pattern in usual[1:-1]).split())
    tick(app, "fb2", "epub")
    assert types() == [("Kinds ticked in Settings", "*.fb2 *.zip *.epub")] + usual
    tick(app, "pdf")
    assert types()[0][1] == "*.pdf"
    tick(app, *USUAL_KINDS)
    assert types() == usual  # as at the start: PDF files are shown too
    tick(app, *FILE_KINDS)
    assert types() == usual


def test_every_kind_has_a_tick_box(start):
    app = start()
    assert list(app.kinds) == list(FILE_KINDS)
    app.show_settings()
    texts = [w.words.text for w in every_widget(app.settings_window) if isinstance(w, fb2_dialogs.Tick)]
    for text in ("Kindle", "Web pages", "Comics (CBZ)", "Keep all spaces"):
        assert text in texts
    app.settings_window.destroy()


@pytest.mark.parametrize("saved, meant", ((True, "all"), (False, "documents"), ("never", "never"), ("all", "all"),
                                          ("x", "documents")))
def test_colours_and_fonts_chosen_in_an_earlier_version(start, tmp_path, saved, meant):
    folder = tmp_path / "Konvertum"
    folder.mkdir()
    (folder / "settings.json").write_text(json.dumps({"language": "en", "settings": {"text_look": saved}}), encoding="utf-8")
    assert start().options().text_look == meant


def test_the_usual_size_can_be_chosen(start, tmp_path):
    app = start()
    assert not app.options().size_chosen
    app.font_size.set("11")
    assert app.options().size_chosen and start().options().size_chosen
    folder = tmp_path / "Konvertum"  # an earlier version writes 11 where nothing was chosen
    (folder / "settings.json").write_text(json.dumps({"language": "en", "settings": {"font_size": 11}}), encoding="utf-8")
    assert not start().options().size_chosen


def shown_buttons(app):
    return [fmt for fmt, button in app.format_buttons if button.winfo_manager()]


def test_every_format_is_shown_at_first(start):
    app = start()
    assert shown_buttons(app) == ["fb2", "epub", "kepub", "azw3", "docx", "odt", "rtf", "pdf", "txt", "html", "md"]


def test_formats_never_used_can_be_hidden_and_this_is_remembered(start, tmp_path):
    app = start()
    for fmt in ("odt", "rtf", "kepub", "azw3", "txt", "html", "md"):
        app.shown[fmt].set(False)
    assert shown_buttons(app) == ["fb2", "epub", "docx", "pdf"]
    saved = json.loads((tmp_path / "Konvertum" / "settings.json").read_text(encoding="utf-8"))["settings"]
    assert saved["formats"] == ["fb2", "epub", "docx", "pdf"]
    again = start()
    assert shown_buttons(again) == ["fb2", "epub", "docx", "pdf"]
    assert again.options() == Options()  # hiding buttons changes nothing in the books themselves


def test_a_format_that_is_new_in_the_program_is_shown(start):
    fb2_i18n.save_settings(settings={"formats": ["docx", "pdf"]})  # saved before Kobo and Kindle books could be made
    app = start()
    assert shown_buttons(app) == ["kepub", "azw3", "docx", "pdf"]
    for fmt in ("kepub", "azw3"):
        app.shown[fmt].set(False)
    assert shown_buttons(start()) == ["docx", "pdf"]


def test_the_name_of_a_kobo_book_follows_the_chosen_format(start, tmp_path):
    app = start()
    book = tmp_path / "book.fb2"
    book.write_bytes(b"")
    app.set_sources([book])
    for fmt, name in (("kepub", "book.kepub.epub"), ("epub", "book.epub"), ("kepub", "book.kepub.epub"), ("pdf", "book.pdf")):
        app.fmt.set(fmt)
        app.format_changed()
        assert Path(app.out.get()) == tmp_path / name


def test_save_as_gives_a_kobo_book_its_whole_ending(start, tmp_path, monkeypatch):
    app = start()
    book = tmp_path / "book.fb2"
    book.write_bytes(b"")
    app.set_sources([book])
    app.fmt.set("kepub")
    app.format_changed()
    # The dialog of Windows may add only the last part of the ending.
    for typed, name, confirmed in (("my.epub", "my.kepub.epub", False), ("my.kepub.epub", "my.kepub.epub", True)):
        monkeypatch.setattr("fb2_gui.filedialog.asksaveasfilename", lambda typed=typed, **_: str(tmp_path / typed))
        app.pick_output()
        assert (app.fmt.get(), Path(app.out.get())) == ("kepub", tmp_path / name)
        assert bool(app.confirmed) == confirmed  # an existing file of the changed name is asked about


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


@pytest.mark.parametrize("name, hidden, wanted", [
    ("a.fb2", (), "docx"), ("a.fb2", ("docx", "odt"), "rtf"), ("a.fb2", ("docx", "odt", "rtf", "pdf"), "epub"),
    ("a.docx", (), "pdf"), ("a.epub", (), "fb2"), ("a.epub", ("fb2",), "docx"), ("a.docx", ("pdf", "docx"), "odt"),
    ("a.txt", (), "docx"), ("a.pdf", (), "docx")])
def test_the_format_chosen_at_first_does_not_follow_the_order_of_the_buttons(start, tmp_path, name, hidden, wanted):
    shown = [fmt for fmt in ALL_FORMATS if fmt not in hidden]
    fb2_i18n.save_settings(settings={"formats": shown, "formats_known": list(ALL_FORMATS)})
    app = start()
    (tmp_path / name).write_bytes(b"")
    app.set_sources([tmp_path / name])
    assert app.fmt.get() == wanted


def test_kinds_and_formats_saved_in_another_order_stay_chosen(start):
    fb2_i18n.save_settings(settings={"formats": ["docx", "txt", "epub", "fb2"], "file_kinds": ["word", "pdf", "epub"],
                                     "formats_known": ["docx", "odt", "rtf", "pdf", "epub", "kepub", "azw3", "txt",
                                                       "html", "md", "fb2"]})
    app = start()
    assert shown_buttons(app) == ["fb2", "epub", "docx", "txt"]
    assert app.folder_kinds() == ("epub", "word", "pdf")


def test_a_file_can_always_become_a_shown_format(start, tmp_path):
    app = start()
    for fmt in ("docx", "odt", "rtf", "pdf", "kepub", "azw3", "txt", "html", "md"):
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


@pytest.mark.parametrize("saved, expected", [
    ({"punctuation": "commas"}, {"punctuation_spaces": "all"}), ({"punctuation": "all"}, {"punctuation_spaces": "all"}),
    ({"punctuation": "keep"}, {}), ({"paper": "a4", "margins": 2.0}, {}),
    ({"paper": "a5", "margins": 1.5}, {"paper": "a5", "paper_chosen": True, "margins": 1.5, "margins_chosen": True}),
    ({"paper_of_document": False}, {}), ({"paper_of_document": True}, {}), ({"toc_levels": 2}, {"toc_levels": 2}),
    ({"toc_levels": 0}, {"contents": "never"}), ({"toc_levels": 0, "contents": "always"}, {"contents": "always"}),
    ({"toc_levels": 9, "contents": "never"}, {"toc_levels": 9, "contents": "never"})])
def test_choices_saved_by_an_earlier_version(start, tmp_path, saved, expected):
    folder = tmp_path / "Konvertum"
    folder.mkdir()
    (folder / "settings.json").write_text(json.dumps({"settings": saved}), encoding="utf-8")
    assert start().options() == Options(**expected)


def test_new_choices_for_documents_are_remembered(start):
    app = start()
    app.contents.set("Never")
    app.paper_of_document.set(False)
    app.punctuation.set(True)
    app.paper.set("A4 (21 × 29.7 cm)")
    app.margins.set("Normal (2 cm)")
    expected = Options(contents="never", document_page=False, punctuation_spaces="all", paper_chosen=True, margins_chosen=True)
    assert app.options() == expected and start().options() == expected


def test_a_document_keeps_the_chosen_format(start, tmp_path):
    app = start()
    files = {}
    for name in ("a.docx", "a.epub", "a.html"):
        files[name] = tmp_path / name
        files[name].write_bytes(b"")
    app.fmt.set("pdf")
    app.format_changed()
    app.set_sources([files["a.docx"]])
    assert app.fmt.get() == "pdf"
    app.set_sources([files["a.epub"]])
    assert app.fmt.get() == "fb2"  # the usual result for an e-book
    app.set_sources([files["a.html"]])
    assert app.fmt.get() == "pdf"
    app.fmt.set("docx")
    app.format_changed()
    app.set_sources([files["a.docx"]])
    assert app.fmt.get() == "pdf"  # a Word file cannot become itself
