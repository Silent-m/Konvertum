"""A file that takes much longer than usual: the window asks about it, the others go on, and it can be stopped even
inside a long step that never looks for Cancel."""
import re
import sys
import threading
import time
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_cancel  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import fb2_watch  # noqa: E402

PATIENCE = fb2_watch.patience  # the tests have one of their own

BOOK = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
        '<description><title-info><book-title>T</book-title><lang>en</lang></title-info></description>'
        '<body><section><p>Text.</p></section></body></FictionBook>')


@pytest.fixture(autouse=True)
def quick(monkeypatch):
    monkeypatch.setattr(fb2_watch, "GRACE", 0.4)
    monkeypatch.setattr(fb2_watch, "patience", lambda src, pictures=False: 0.5)
    fb2_cancel.REQUEST.clear()
    yield
    fb2_cancel.REQUEST.clear()


def loop():  # never looks for Cancel, like a library's loop written in Python
    while True:
        sum(range(100))


def deaf():  # one long step that no other thread can end
    time.sleep(3)


def checking():
    while True:
        time.sleep(0.01)
        fb2_cancel.check()


def test_patience_grows_with_the_text_and_has_a_limit(tmp_path, monkeypatch):
    monkeypatch.undo()
    small, large, packed, huge = (tmp_path / n for n in ("a.fb2", "b.fb2", "c.epub", "d.pdf"))
    small.write_bytes(b"x"), large.write_bytes(b"x" * 10_000_000)
    with zipfile.ZipFile(packed, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("a.xhtml", "abcdefghij" * 1_000_000), zf.writestr("a.jpg", b"0123456789" * 5_000_000)
    with open(huge, "wb") as file:
        file.truncate(400_000_000)
    assert 120 <= fb2_watch.patience(small) < 121
    assert fb2_watch.patience(large) == fb2_watch.patience(packed) == 420
    assert fb2_watch.patience(huge) == 1800
    assert fb2_watch.patience(tmp_path / "missing.fb2") == 120


def test_result_and_problem_come_back():
    watch = fb2_watch.Watch()
    assert watch.run(lambda: 5) == 5
    with pytest.raises(ValueError):
        watch.run(lambda: int("x"))
    assert not watch.running and not watch.stopped


@pytest.mark.parametrize("job, left", [(checking, False), (loop, False), (deaf, True)])
def test_the_user_stops_a_slow_file(job, left):
    watch, asked = fb2_watch.Watch(), []

    def user():
        while not (slow := watch.slow()):
            time.sleep(0.02)
        asked.append(slow.src)
        slow.end()
    threading.Thread(target=user, daemon=True).start()
    started = time.monotonic()
    with pytest.raises(m.Cancelled):
        watch.run(job, "a.fb2")
    assert 0.4 < time.monotonic() - started < 2.5
    assert asked == ["a.fb2"] and watch.stopped == ["a.fb2"] and bool(watch.left) == left


def test_nothing_is_stopped_without_the_user():
    watch = fb2_watch.Watch()
    assert watch.run(lambda: time.sleep(1.2) or "done", "a.fb2") == "done"
    assert not watch.stopped


def test_after_keep_waiting_the_question_comes_later():
    conversion = fb2_watch.Conversion(lambda: None, "a.fb2")
    conversion.seconds = 0.6
    assert conversion.slow
    conversion.wait_longer()
    assert not conversion.slow
    conversion.seconds = 1.3
    assert conversion.slow


def test_waiting_for_a_password_is_not_counted():
    watch = fb2_watch.Watch()

    def job():
        with fb2_watch.rest(fb2_cancel.OWN.conversion):
            time.sleep(0.8)
        return fb2_cancel.OWN.conversion.seconds
    assert watch.run(job, "a.pdf") < 0.3


def test_cancel_ends_every_kind_of_step():
    for job in (checking, loop, deaf):
        fb2_cancel.REQUEST.clear()
        threading.Timer(0.2, fb2_cancel.REQUEST.set).start()
        started = time.monotonic()
        with pytest.raises(m.Cancelled):
            fb2_watch.Watch().run(job)
        assert time.monotonic() - started < 2


def test_a_stopped_result_does_not_replace_the_earlier_one(tmp_path, monkeypatch):
    src, out = tmp_path / "a.fb2", tmp_path / "a.txt"
    src.write_text(BOOK, encoding="utf-8"), out.write_text("earlier")
    write = m.write_result

    def slow_write(*args, **more):
        write(*args, **more)
        fb2_cancel.OWN.stop.set()  # the user stops it just now
    monkeypatch.setattr(m, "write_result", slow_write)
    with pytest.raises(m.Cancelled):
        fb2_watch.Watch().run(lambda: m.convert_file(src, out), src)
    assert out.read_text() == "earlier" and len(list(tmp_path.iterdir())) == 2


def slow_books(tmp_path, monkeypatch, names, job=loop):
    """Five books; the conversion of those in names never ends by itself."""
    for n in range(5):
        (tmp_path / f"{n}.fb2").write_text(BOOK, encoding="utf-8")
    write = m.write_result

    def stuck(src, *args, **more):
        if Path(src).name in names:
            job()
        return write(src, *args, **more)
    monkeypatch.setattr(m, "write_result", stuck)
    return m.plan_batch(m.find_books([tmp_path]), tmp_path / "out", "txt")


def test_the_others_are_converted_beside_a_slow_one(tmp_path, monkeypatch):
    plan = slow_books(tmp_path, monkeypatch, {"1.fb2", "2.fb2"})
    watch, outcome = fb2_watch.Watch(), ([], [], [])
    m.convert_many(plan, outcome=outcome, run=lambda job, src: watch.run(job, src, aside=True))
    assert [src.name for src, _ in outcome[0]] == ["0.fb2", "3.fb2", "4.fb2"]
    assert len(watch.running) == 2
    watch.running[0].end()
    watch.running[1].end()
    watch.finish()
    assert sorted(src.name for src in watch.stopped) == ["1.fb2", "2.fb2"]
    assert sorted(p.name for p in (tmp_path / "out").iterdir()) == ["0.txt", "3.txt", "4.txt"]


@pytest.fixture
def app(tmp_path, monkeypatch):
    tk = pytest.importorskip("tkinter")
    gui = pytest.importorskip("fb2_gui")
    monkeypatch.setenv("APPDATA", str(tmp_path / "settings"))
    monkeypatch.setenv("HOME", str(tmp_path / "settings"))
    monkeypatch.setattr(fb2_i18n, "language", "en")  # another test may have left Russian
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no screen to show windows on")
    app = gui.App(root)
    app.said = []
    for name in ("showwarning", "showinfo", "showerror"):
        monkeypatch.setattr(gui.messagebox, name, lambda title, text, parent=None: app.said.append(text))
    yield app
    root.destroy()


def turn(app, until, seconds=15):
    end = time.monotonic() + seconds
    while not until():
        assert time.monotonic() < end
        app.root.update()
        time.sleep(0.01)


def press(window, label):
    import tkinter.ttk as ttk
    todo = [window]
    while todo:
        widget = todo.pop()
        todo += widget.winfo_children()
        if isinstance(widget, ttk.Button) and widget.cget("text") == label:
            return widget.invoke()
    raise AssertionError(label)


def test_the_window_asks_waits_and_stops(app, tmp_path, monkeypatch):
    slow_books(tmp_path, monkeypatch, {"1.fb2"})
    app.single = True
    app.busy(app.run, str(tmp_path / "1.fb2"), str(tmp_path / "1.txt"), m.Options())
    turn(app, lambda: app.slow)
    assert "1.fb2" in app.slow_words.text and "meanwhile" not in app.slow_words.text
    first = app.slow_window
    press(first, "Keep waiting")
    assert app.slow is None and not first.winfo_exists()
    turn(app, lambda: app.slow)
    press(app.slow_window, "Stop")
    turn(app, lambda: not app.worker.is_alive() and app.status.get().startswith("Cancelled"))
    assert not app.said and not (tmp_path / "1.txt").exists()


def test_the_question_closes_when_the_file_is_done(app, tmp_path, monkeypatch):
    slow_books(tmp_path, monkeypatch, {"1.fb2"}, job=lambda: time.sleep(1.5))
    app.single = True
    app.busy(app.run, str(tmp_path / "1.fb2"), str(tmp_path / "1.txt"), m.Options())
    turn(app, lambda: app.slow)
    window = app.slow_window
    turn(app, lambda: app.status.get().startswith("Saved"))
    assert not window.winfo_exists() and (tmp_path / "1.txt").exists()


def test_many_files_with_a_slow_one_in_the_window(app, tmp_path, monkeypatch):
    plan = slow_books(tmp_path, monkeypatch, {"1.fb2"})
    app.single = False
    app.busy(app.run_many, plan, m.Options(), True)
    turn(app, lambda: app.finishing and app.slow and "1.fb2" in app.status.get())
    assert len(list((tmp_path / "out").glob("*.txt"))) == 4
    press(app.slow_window, "Stop this file")
    turn(app, lambda: app.said)
    assert app.status.get() == "4 converted, 0 skipped, 0 failed, 1 stopped."
    assert "You stopped 1 file that took too long:\n• 1.fb2" in app.said[0]
    assert not [p for p in (tmp_path / "out").iterdir() if p.suffix != ".txt"]


def test_cancel_with_a_slow_file_beside_the_others(app, tmp_path, monkeypatch):
    plan = slow_books(tmp_path, monkeypatch, {"1.fb2"}, job=deaf)
    app.single = False
    app.busy(app.run_many, plan, m.Options(), True)
    turn(app, lambda: app.finishing and app.slow)
    window = app.slow_window
    app.cancel()
    turn(app, lambda: app.said)
    assert re.match(r"Cancelled: 4 converted, 0 skipped, 0 failed, 1 left", app.status.get())
    assert "could not be stopped completely" in app.said[0] and "You stopped" not in app.said[0] and not window.winfo_exists()
    app.single = True  # the next conversion is not disturbed by what was left
    app.said.clear()
    app.busy(app.run, str(tmp_path / "0.fb2"), str(tmp_path / "next.txt"), m.Options())
    turn(app, lambda: app.status.get().startswith("Saved"))
    time.sleep(1.5)
    assert not (tmp_path / "out" / "1.txt").exists()


def test_cancel_also_ends_a_slow_file_while_others_are_converted(app, tmp_path, monkeypatch):
    def others():  # stop at once when asked
        for _ in range(200):
            time.sleep(0.01)
            fb2_cancel.check()
    plan = slow_books(tmp_path, monkeypatch, {"0.fb2"})
    stuck = m.write_result
    monkeypatch.setattr(m, "write_result", lambda src, *args, **more: (
        Path(src).name == "0.fb2" or others(), stuck(src, *args, **more))[1])
    app.single = False
    app.busy(app.run_many, plan, m.Options(), True)
    turn(app, lambda: app.slow and len(app.watch.running) == 2)
    slow = app.watch.running[0]
    app.cancel()
    turn(app, lambda: app.said)
    assert re.match(r"Cancelled: 0 converted, 0 skipped, 0 failed, 5 left", app.status.get())
    assert not slow.thread.is_alive() and not app.slow_window.winfo_exists()
    assert not (tmp_path / "out").exists() or not list((tmp_path / "out").iterdir())


def test_a_damaged_archive_does_not_end_the_other_files(tmp_path, monkeypatch):
    for name in ("a.fb2", "c.fb2"):
        (tmp_path / name).write_text(BOOK, encoding="utf-8")
    with zipfile.ZipFile(tmp_path / "good.zip", "w") as zf:
        zf.writestr("b.fb2", BOOK)
    data = bytearray((tmp_path / "good.zip").read_bytes())
    data[data.rindex(b"PK\x01\x02") + 6] = 99  # the zip version needed to unpack it: there is no such version
    (tmp_path / "b.fb2.zip").write_bytes(data)
    (tmp_path / "good.zip").unlink()
    assert [book.name for book in m.find_books([tmp_path], ("fb2",))] == ["a.fb2", "b.fb2.zip", "c.fb2"]
    plan = m.plan_batch(sorted(tmp_path.iterdir()), tmp_path / "out", "txt", "{title}")
    monkeypatch.setattr(zipfile.ZipFile, "__init__", lambda *args, **more: 1 / 0)  # whatever a damaged file raises
    assert PATIENCE(tmp_path / "b.fb2.zip") == fb2_watch.SHORTEST
    monkeypatch.undo()
    monkeypatch.setattr(fb2_watch, "patience", PATIENCE)
    watch, outcome = fb2_watch.Watch(), ([], [], [])
    m.convert_many(plan, outcome=outcome, run=lambda job, src: watch.run(job, src, aside=True))
    assert [src.name for src, _ in outcome[0]] == ["a.fb2", "c.fb2"]
    assert [src.name for src, _ in outcome[2]] == ["b.fb2.zip"] and "NotImplementedError" not in outcome[2][0][1]
