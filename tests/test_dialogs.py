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
        box.insert("1.0", "typed")  # the text cannot be changed
        seen["last line shown"] = box.dlineinfo("end-1c") is not None and box.yview() == (0.0, 1.0)
        seen["menus"] = [w for w in walk(win) if isinstance(w, tk.Menu)]
        box.focus_force()
        box.event_generate("<Control-a>")
        box.event_generate("<Control-c>")
        seen["all"] = root.clipboard_get()
        box.tag_remove("sel", "1.0", "end")
        box.tag_add("sel", "1.0", "1.5")
        box.event_generate("<Button-3>")
        seen["selected"] = root.clipboard_get()
        seen["buttons"] = list(buttons)
        buttons["OK"].invoke()

    root.after(50, look)
    fb2_dialogs.showwarning("Title", text, parent=root)
    assert seen == {"last line shown": True, "all": text, "selected": "First", "buttons": ["OK"], "menus": []}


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
