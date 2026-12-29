"""Nothing is changed, closed or left undone unnoticed. Run with: python -m pytest"""
import sys
import threading
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
tk = pytest.importorskip("tkinter")
from tkinter import ttk  # noqa: E402

import fb2_cancel  # noqa: E402
import fb2_dialogs  # noqa: E402
import fb2_gui  # noqa: E402
from fb2_to_docx import WORK_PREFIX  # noqa: E402
from test_settings_memory import start  # noqa: E402,F401


def answers(monkeypatch, *given):
    texts, given = [], list(given)

    def ask(title, text, parent=None, careful=False):
        texts.append((text, careful))
        return given.pop(0)
    monkeypatch.setattr(fb2_gui.messagebox, "askyesno", ask)
    return texts


@pytest.fixture
def staying(start):  # noqa: F811
    """The interface, and a list that notes when its window would be closed. It is really closed after the test."""
    app, closed = start(), []
    app.root.destroy = lambda: closed.append(1)
    yield app, closed
    del app.root.destroy


def test_the_mouse_wheel_changes_no_choice(start):  # noqa: F811
    app = start()
    app.show_settings()
    win = app.settings_window
    app.root.update()

    def boxes(widget):
        for child in widget.winfo_children():
            if isinstance(child, (ttk.Combobox, ttk.Spinbox)):
                yield child
            yield from boxes(child)
    found = list(boxes(win))
    assert len(found) > 15 and win.limit_box in found and win.picture_box in found
    before = [box.get() for box in found]
    for box in found:
        for turn in (-120, 120):
            box.event_generate("<MouseWheel>", delta=turn)
        for button in (4, 5, 5):
            box.event_generate(f"<Button-{button}>")
    app.root.update()
    assert [box.get() for box in found] == before


def test_default_settings_are_restored_only_after_a_question(start, monkeypatch):  # noqa: F811
    app = start()
    app.font.set("Georgia")
    app.show_settings()
    texts = answers(monkeypatch, False, True)
    app.ask_usual_settings()
    assert app.font.get() == "Georgia" and texts[0][1]
    app.ask_usual_settings()
    assert app.font.get() != "Georgia" and len(texts) == 2


def test_closing_is_asked_only_during_a_conversion(staying, monkeypatch):
    app, closed = staying
    texts = answers(monkeypatch, False, True)
    app.close()
    assert closed == [1] and not texts
    app.worker = threading.Thread(target=fb2_cancel.REQUEST.wait, daemon=True)  # it goes on until it is told to stop
    app.worker.start()
    app.close()
    assert closed == [1] and len(texts) == 1 and app.worker.is_alive()
    app.close()
    assert closed == [1, 1] and len(texts) == 2


def test_closing_during_a_conversion_stops_it_and_leaves_no_work_folder(staying, monkeypatch, tmp_path):
    app, _ = staying
    answers(monkeypatch, True)
    work = tmp_path / (WORK_PREFIX + "1")
    work.mkdir()
    (work / "book.docx").write_text("half")
    monkeypatch.setattr(fb2_gui, "IN_PROGRESS", {str(work / "book.docx")})
    app.worker = threading.Thread(target=fb2_cancel.REQUEST.wait, daemon=True)
    app.worker.start()
    app.close()
    assert not app.worker.is_alive() and not work.exists() and not fb2_cancel.REQUEST.is_set()


def test_an_unforeseen_error_is_told(start, monkeypatch):  # noqa: F811
    app, said = start(), []
    monkeypatch.setattr(fb2_gui.messagebox, "showerror", lambda title, text, parent=None: said.append(text))
    app.root.report_callback_exception = app.unexpected
    app.show_button(True)

    def fail():
        raise KeyError("something")
    app.root.after(0, fail)
    app.root.update()
    assert len(said) == 1 and "unexpected error" in said[0] and "KeyError" in said[0]
    assert app.button.cget("text") == "Convert"  # not Cancel for ever


def test_a_conversion_is_watched_after_an_error(start, monkeypatch):  # noqa: F811
    app, said, done = start(), [], threading.Event()
    monkeypatch.setattr(fb2_gui.messagebox, "showerror", lambda title, text, parent=None: said.append(text))
    app.root.report_callback_exception = app.unexpected
    looks = []

    def look():
        looks.append(1)
        raise ValueError("no")
    monkeypatch.setattr(app, "look_after", look)
    app.busy(done.wait)
    while len(looks) < 3:
        app.root.update()
    done.set()
    app.worker.join()
    assert len(said) == 1  # told once, looked at again and again


def test_enter_in_haste_answers_no():
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no screen to show windows on")
    focus = []

    def look():
        win = next(w for w in root.winfo_children() if isinstance(w, tk.Toplevel))
        focus.append(str(win.focus_lastfor().cget("text")))
        win.destroy()
    root.after(300, look)
    assert fb2_dialogs.askyesno("Konvertum", "Close?", root, careful=True) is False
    root.destroy()
    assert focus == ["No"]
