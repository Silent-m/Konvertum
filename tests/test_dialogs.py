"""Checks for the program's own message windows and for Russian error texts."""
import re
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

tk = pytest.importorskip("tkinter")
from tkinter import ttk  # noqa: E402

import fb2_dialogs  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402


@pytest.fixture(scope="module")
def root():
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no screen to show windows on")
    root.update()
    yield root
    root.destroy()


def walk(widget):
    yield widget
    for child in widget.winfo_children():
        yield from walk(child)


def ask(root, function, press):
    """(answer, button labels) of a window in which button number press is pressed."""
    labels, tries = [], [0]

    def click():
        win = next(w for w in root.winfo_children() if isinstance(w, tk.Toplevel))
        tries[0] += 1
        if not win.winfo_viewable() and tries[0] < 100:  # not on the screen yet
            root.after(50, click)
            return
        buttons = [w for w in walk(win) if isinstance(w, ttk.Button)]
        labels.extend(str(b.cget("text")) for b in buttons)
        buttons[press].invoke()

    root.after(50, click)
    return function("Title", "Question?", parent=root), labels


@pytest.mark.parametrize("language, labels", [("en", ["Yes", "No", "Cancel"]), ("ru", ["Да", "Нет", "Отмена"])])
def test_question_buttons_follow_the_language(root, monkeypatch, language, labels):
    monkeypatch.setattr(fb2_i18n, "language", language)
    for press, answer in enumerate((True, False, None)):
        assert ask(root, fb2_dialogs.askyesnocancel, press) == (answer, labels)
    assert ask(root, fb2_dialogs.askyesno, 1) == (False, labels[:2])


def test_message_button_is_russian(root, monkeypatch):
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    answer, labels = ask(root, fb2_dialogs.showerror, 0)
    assert answer is None and labels == [fb2_i18n.RU["OK"]] and labels != ["OK"]


def press(widget, key):
    """Press Ctrl and a key in the window. Another program's window may be the active one while the tests run,
    and Tk drops keys then, so the widget, which must have the window's focus already, takes the focus first."""
    assert widget.winfo_toplevel().focus_lastfor() is widget
    widget.focus_force()
    widget.event_generate(f"<Control-Key-{key}>")


def test_message_text_can_be_copied(root, monkeypatch):
    monkeypatch.setattr(fb2_i18n, "language", "en")
    seen = {}
    text = "First line, long enough to need more than one line in the window. " * 4 + "\n\n• the last line"

    def look():
        win = next(w for w in root.winfo_children() if isinstance(w, tk.Toplevel))
        if not win.winfo_viewable():
            root.after(50, look)
            return
        box = next(w for w in walk(win) if isinstance(w, tk.Text))
        buttons = {str(b.cget("text")): b for b in walk(win) if isinstance(b, ttk.Button)}
        try:
            box.insert("1.0", "typed")  # the text cannot be changed
            seen["last line shown"] = box.dlineinfo("end-1c") is not None and box.yview() == (0.0, 1.0)
            seen["menus"] = [w for w in walk(win) if isinstance(w, tk.Menu)]
            root.clipboard_clear()
            root.clipboard_append("something copied before")
            box.event_generate("<Button-1>", x=2, y=2)
            box.event_generate("<ButtonRelease-1>", x=2, y=2)
            seen["focus"] = win.focus_lastfor() is box
            press(box, "a")
            press(box, "c")
            seen["all"] = root.clipboard_get()
            box.tag_remove("sel", "1.0", "end")
            box.tag_add("sel", "1.0", "1.5")
            box.event_generate("<Button-3>", x=5, y=5)
            seen["selected"] = root.clipboard_get()
            seen["buttons"] = list(buttons)
        finally:  # a window left open would keep the tests waiting
            buttons["OK"].invoke()

    root.after(50, look)
    fb2_dialogs.showwarning("Title", text, parent=root)
    assert seen == {"last line shown": True, "focus": True, "all": text, "selected": "First", "buttons": ["OK"], "menus": []}


def key(keysym, keycode=0, char=""):
    return type("Key", (), {"keysym": keysym, "keycode": keycode, "char": char})()


def test_shortcuts_are_known_on_a_russian_keyboard(monkeypatch):
    letters = {"c": "c", "V": "v", "Cyrillic_es": "c", "Cyrillic_em": "v", "Cyrillic_che": "x", "Cyrillic_EF": "a",
               "k": None, "Cyrillic_ka": None}
    for system in ("linux", "win32"):
        monkeypatch.setattr(fb2_dialogs.sys, "platform", system)
        assert {name: fb2_dialogs.shortcut(key(name)) for name in letters} == letters
    assert fb2_dialogs.shortcut(key("??", 67, "\x03")) == "c"  # Windows: any layout, by the code of the key
    assert fb2_dialogs.shortcut(key("cacute", 67, "\u0107")) is None  # the right Alt key and C on a Polish keyboard
    monkeypatch.setattr(fb2_dialogs.sys, "platform", "linux")
    assert fb2_dialogs.shortcut(key("??", 67)) is None  # the codes are others there


def test_keys_of_another_layout_work_in_text_fields(root, monkeypatch):
    monkeypatch.setattr(fb2_dialogs, "RUSSIAN_KEYS", {"j": "a", "g": "c", "l": "v", "m": "x"})  # keys Tk leaves free
    win = tk.Toplevel(root)
    try:
        fb2_dialogs.keys_in_every_layout(win)
        for kind in (ttk.Entry, tk.Text):
            field = kind(win)
            field.pack()
            win.update()

            def text():
                return (field.get() if kind is ttk.Entry else field.get("1.0", "end")).strip()
            field.insert("end", "word")
            field.focus_set()
            press(field, "j")
            press(field, "g")
            assert text() == root.clipboard_get().strip() == "word"
            press(field, "m")
            assert text() == "" and root.clipboard_get().strip() == "word"
            root.clipboard_clear()
            root.clipboard_append("word")
            press(field, "l")
            press(field, "v")  # known to Tk itself: pasted once
            assert text() == "wordword"
    finally:
        win.destroy()


def test_window_uses_own_dialogs():
    source = (Path(__file__).resolve().parent.parent / "fb2_gui.py").read_text(encoding="utf-8")
    assert "import fb2_dialogs as messagebox" in source
    assert not re.search(r"tkinter import[^\n]*messagebox", source)


def test_error_texts_are_russian(monkeypatch):
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    cases = {
        r"a.fb2 inside D:\b.zip is too large to convert": "внутри",
        r"D:\b.fb2 is not a valid FB2 file: " + m.ENTITIES_REFUSED: "сущности XML",
        r"D:\b.epub is not a valid EPUB book: it has no pages": "нет страниц",
        r"D:\b.epub is not a valid EPUB book: 'no package file'": "нет описания книги",
    }
    for text, russian in cases.items():
        shown = fb2_i18n.message(text)
        assert russian in shown
        assert not re.search(r"\b(inside|file|pages|refused|valid|large)\b", shown)


def test_a_password_is_typed_as_dots(root):
    def typed(press):
        def ask_it(title, text, parent):
            def write():
                win = next((w for w in root.winfo_children() if isinstance(w, tk.Toplevel)), None)
                fields = [w for w in walk(win) if type(w) is ttk.Entry] if win else []
                if not fields:
                    root.after(10, write)
                    return
                assert str(fields[0].cget("show")) == "\u2022"
                fields[0].insert(0, " p\u00e4ss ")
            root.after(10, write)
            return fb2_dialogs.askpassword(title, text, parent)
        return ask(root, ask_it, press)[0]
    assert typed(0) == " p\u00e4ss "
    assert typed(1) is None


def test_the_window_asks_for_the_password_of_a_pdf_file(root, monkeypatch, tmp_path):
    import threading
    import fb2_gui
    import pdf_process
    monkeypatch.setattr(fb2_i18n, "load_settings", dict)
    monkeypatch.setattr(pdf_process, "PASSWORDS", pdf_process.PASSWORDS)
    win = tk.Toplevel(root)
    app = fb2_gui.App(win)
    asked, answers, got = [], ["word", None, None], []
    monkeypatch.setattr(fb2_dialogs, "askpassword", lambda title, text, parent: asked.append(text) or answers.pop(0))
    for single in (True, True, False):
        app.single = single

        def work():
            try:
                got.append(app.ask_password("folder/a.pdf", True))
                app.result = ("error", "x", [])
            except m.Cancelled:
                got.append("cancelled")
                app.result = ("cancelled", None, None)
        monkeypatch.setattr(fb2_dialogs, "showerror", lambda *args, **more: None)
        pdf_process.PASSWORDS.known = {"a.pdf": "word"}
        app.busy(work)
        while app.worker.is_alive() or app.result is not None and pdf_process.PASSWORDS.known:
            root.update()
            threading.Event().wait(0.01)
    assert got == ["word", "cancelled", None] and pdf_process.PASSWORDS.known == {}
    assert all("a.pdf" in text and "folder" not in text and "Wrong password" in text for text in asked)
    win.destroy()
