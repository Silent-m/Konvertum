"""Cancel, "Stop this file" or closing Konvertum while a finished result takes the place of an earlier one: afterwards
one of the two is there and whole, with its pictures, and the message says which."""
import os
import re
import sys
import threading
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_cancel  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import fb2_watch  # noqa: E402
from test_safety import markdown_book  # noqa: E402
from test_slow_books import BOOK, app, press, quick, turn  # noqa: E402, F401

EARLIER = "earlier " * 2000
PIECES = 30  # a slow copy takes about 1.5 seconds: longer than the program waits (see quick) before it gives up


class SlowDisk:
    """Another program holds the results open, so that they cannot be replaced but only written into, and the disk is
    slow. slow: the copy that takes long: "backup" of the earlier result, "new" result or "restore" of the earlier one
    (then the copy of the new one fails half way). whole: it is one step that nothing can interrupt."""

    def __init__(self, monkeypatch, slow, whole=False):
        self.slow, self.whole, self.reached = slow, whole, threading.Event()
        self.replace = os.replace
        monkeypatch.setattr(m.os, "replace", self.refused)
        monkeypatch.setattr(m.shutil, "copyfile", self.copy)

    def refused(self, a, b):
        if Path(b).suffix == ".txt" and Path(b).exists():
            raise PermissionError(13, "Permission denied", str(b))
        self.replace(a, b)

    def copy(self, a, b):
        kind = "backup" if Path(b).name.startswith("earlier") else "restore" if Path(a).name.startswith("earlier") else "new"
        with open(a, "rb") as file:
            data = file.read()
        half = len(data) // 2
        with open(b, "wb") as file:
            file.write(data[:half]), file.flush()
            if kind == self.slow:
                self.reached.set()
                if self.whole:
                    time.sleep(1.5)
                else:
                    for _ in range(PIECES):
                        time.sleep(0.05)
            if kind == "new" and self.slow == "restore":
                raise OSError(28, "No space left on device")
            if not Path(a).exists():
                raise FileNotFoundError(2, "No such file or directory", str(a))
            file.write(data[half:])


def new_text(tmp_path):
    return m.convert_file(tmp_path / "0.fb2", tmp_path / "wanted.txt").read_text(encoding="utf-8-sig")


def books(tmp_path, count=1):
    for n in range(count):
        (tmp_path / f"{n}.fb2").write_text(BOOK, encoding="utf-8")
    wanted, out = new_text(tmp_path), tmp_path / "out"
    out.mkdir()
    for n in range(count):
        (out / f"{n}.txt").write_text(EARLIER, encoding="utf-8")
    return wanted, out


def nothing_left(folder):
    return not [p.name for p in folder.iterdir() if p.name.startswith(m.WORK_PREFIX)]


def stop_just_now(app):  # noqa: F811
    """The user answered the question about a slow file in the moment when saving began. Later it is closed."""
    app.slow = app.watch.running[0]
    app.slow_answer(False)


def threads_done(before):
    end = time.monotonic() + 10
    while [t for t in threading.enumerate() if t not in before and t.is_alive()]:
        assert time.monotonic() < end
        time.sleep(0.02)


@pytest.mark.parametrize("whole", [False, True])
@pytest.mark.parametrize("slow", ["backup", "new", "restore"])
@pytest.mark.parametrize("how", ["Cancel", "Stop"])
def test_one_file(app, tmp_path, monkeypatch, how, slow, whole):  # noqa: F811
    before = threading.enumerate()
    wanted, out = books(tmp_path)
    disk = SlowDisk(monkeypatch, slow, whole)
    if how == "Cancel":
        monkeypatch.setattr(fb2_watch, "patience", lambda src, pictures=False: 60)
    app.single = True
    app.busy(app.run, str(tmp_path / "0.fb2"), str(out / "0.txt"), m.Options())
    turn(app, disk.reached.is_set)
    if how == "Cancel":
        app.cancel()
    else:
        stop_just_now(app)
    turn(app, lambda: not app.cancelling)
    said = app.status.get()
    text = (out / "0.txt").read_text(encoding="utf-8-sig")
    threads_done(before)
    assert (out / "0.txt").read_text(encoding="utf-8-sig") == text, "it was still being written"
    if slow == "restore":
        assert text == EARLIER and said == "Conversion failed." and "disk is full" in app.said[0]
    else:
        assert text == wanted and said.startswith("Saved")
    assert nothing_left(out) and not m.IN_PROGRESS


@pytest.mark.parametrize("slow", ["backup", "new", "restore"])
@pytest.mark.parametrize("how", ["Cancel", "Stop this file"])
def test_many_files(app, tmp_path, monkeypatch, how, slow):  # noqa: F811
    before = threading.enumerate()
    wanted, out = books(tmp_path, 3)
    disk = SlowDisk(monkeypatch, slow)
    if how == "Cancel":
        monkeypatch.setattr(fb2_watch, "patience", lambda src, pictures=False: 60)
    app.single = False
    plan = m.plan_batch([tmp_path / f"{n}.fb2" for n in range(3)], out, "txt", "{file}")
    assert [Path(p[1]).name for p in plan] == ["0.txt", "1.txt", "2.txt"]
    app.busy(app.run_many, plan, m.Options(), True)
    turn(app, disk.reached.is_set)
    if how == "Cancel":
        app.cancel()
    else:
        stop_just_now(app)
    turn(app, lambda: app.said, 30)
    texts = [(out / f"{n}.txt").read_text(encoding="utf-8-sig") for n in range(3)]
    threads_done(before)
    assert [(out / f"{n}.txt").read_text(encoding="utf-8-sig") for n in range(3)] == texts
    assert set(texts) <= {wanted, EARLIER}
    done, failed = texts.count(wanted), 0 if slow != "restore" else 1 if how == "Cancel" else 3
    if how == "Cancel":
        assert done == (slow != "restore")
        assert app.status.get() == f"Cancelled: {done} converted, 0 skipped, {failed} failed, 2 left unprocessed."
    else:
        assert app.status.get() == f"{done} converted, 0 skipped, {failed} failed."
        assert "You stopped" not in app.said[0] and done + failed == 3
    assert nothing_left(out) and not m.IN_PROGRESS


@pytest.mark.parametrize("fails", [False, True])
def test_the_pictures_of_a_markdown_file(tmp_path, monkeypatch, fails):
    """They are put in place one by one; the pictures and the text of one result stay together."""
    before = threading.enumerate()
    src, out = markdown_book(tmp_path, 12), tmp_path / "book.md"
    m.convert_file(src, out)
    wanted, pictures = out.read_bytes(), {p.name: p.read_bytes() for p in (tmp_path / "book_files").iterdir()}
    out.write_text(EARLIER, encoding="utf-8")
    for name in pictures:
        (tmp_path / "book_files" / name).write_bytes(b"earlier")
    replace, reached = os.replace, threading.Event()

    def slow(a, b):
        if Path(b) == out and fails:
            raise OSError(28, "No space left on device")
        replace(a, b)
        reached.set()
        time.sleep(0.06)
    monkeypatch.setattr(m.os, "replace", slow)
    threading.Thread(target=lambda: reached.wait() and fb2_cancel.REQUEST.set(), daemon=True).start()
    watch = fb2_watch.Watch()
    if fails:
        with pytest.raises(m.ConversionError, match="disk is full"):
            watch.run(lambda: m.convert_file(src, out), src)
    else:
        assert watch.run(lambda: m.convert_file(src, out), src) == out
    threads_done(before)
    now = {p.name: p.read_bytes() for p in (tmp_path / "book_files").iterdir()}
    if fails:
        assert out.read_text(encoding="utf-8") == EARLIER and set(now.values()) == {b"earlier"} and len(now) == 12
    else:
        assert out.read_bytes() == wanted and now == pictures
    assert nothing_left(tmp_path) and not watch.stopped and not watch.left


def test_the_question_closes_when_saving_begins_and_cancel_says_so(app, tmp_path, monkeypatch):  # noqa: F811
    wanted, out = books(tmp_path)
    write, disk = m.write_result, SlowDisk(monkeypatch, "new")

    def slow_write(*args, **more):
        write(*args, **more)
        while not app.slow:  # saving begins only when the question is there, on a slow computer too
            time.sleep(0.01)
        time.sleep(0.4)
    monkeypatch.setattr(m, "write_result", slow_write)
    app.single = True
    app.busy(app.run, str(tmp_path / "0.fb2"), str(out / "0.txt"), m.Options())
    turn(app, lambda: app.slow)
    window = app.slow_window
    turn(app, disk.reached.is_set)
    turn(app, lambda: app.slow is None)
    assert not window.winfo_exists() and app.watch.running
    app.cancel()
    turn(app, lambda: app.status.get() == "0.fb2 is already being saved…")
    turn(app, lambda: app.status.get().startswith("Saved"))
    assert (out / "0.txt").read_text(encoding="utf-8-sig") == wanted


def test_a_conversion_that_was_left_alone_saves_nothing(app, tmp_path, monkeypatch):  # noqa: F811
    """Its long step ends when the window has long gone on."""
    before = threading.enumerate()
    wanted, out = books(tmp_path)
    write, step = m.write_result, threading.Lock()

    def deaf(*args, **more):
        write(*args, **more)
        step.acquire()  # one step that nothing can interrupt; it ends when the test lets it end
    monkeypatch.setattr(m, "write_result", deaf)
    app.single = True
    with step:
        app.busy(app.run, str(tmp_path / "0.fb2"), str(out / "0.txt"), m.Options())
        turn(app, lambda: app.slow)
        press(app.slow_window, "Stop")
        turn(app, lambda: app.said)
    assert app.status.get() == "Cancelled. Nothing was saved." and "could not be stopped completely" in app.said[0]
    threads_done(before)
    assert (out / "0.txt").read_text(encoding="utf-8") == EARLIER and nothing_left(out)


@pytest.mark.parametrize("slow", ["new", "restore"])
def test_konvertum_is_closed(tmp_path, monkeypatch, slow):
    """The program ends only when the file that is being replaced is whole; other work stops."""
    wanted, out = books(tmp_path)
    disk, watch = SlowDisk(monkeypatch, slow), fb2_watch.Watch()

    def run():
        try:
            watch.run(lambda: m.convert_file(tmp_path / "0.fb2", out / "0.txt"), tmp_path / "0.fb2")
        except (m.Cancelled, m.ConversionError):
            pass
    threading.Thread(target=run, daemon=True).start()
    assert disk.reached.wait(5)
    watch.close()
    assert (out / "0.txt").read_text(encoding="utf-8-sig") == (wanted if slow == "new" else EARLIER)


@pytest.mark.parametrize("slow", ["backup", "new", "restore"])
def test_the_window_is_closed_while_a_result_is_saved(app, tmp_path, monkeypatch, slow):  # noqa: F811
    """The work folder with the copy of the earlier result is cleared away only when the copy is not needed any more."""
    wanted, out = books(tmp_path)
    monkeypatch.setattr(fb2_watch, "patience", lambda src, pictures=False: 60)
    monkeypatch.setattr(sys.modules[__name__], "PIECES", 70)  # 3.5 seconds
    disk = SlowDisk(monkeypatch, slow)
    app.single = True
    app.busy(app.run, str(tmp_path / "0.fb2"), str(out / "0.txt"), m.Options())
    turn(app, disk.reached.is_set)
    app.stop_for_closing()
    assert (out / "0.txt").read_text(encoding="utf-8-sig") == (EARLIER if slow == "restore" else wanted)
    assert nothing_left(out) and not m.IN_PROGRESS and not app.worker.is_alive()


def test_closing_does_not_wait_for_a_conversion_that_saves_nothing_yet(tmp_path):
    watch = fb2_watch.Watch()
    threading.Thread(target=lambda: pytest.raises(m.Cancelled, watch.run, lambda: time.sleep(5)), daemon=True).start()
    while not watch.running:
        time.sleep(0.01)
    started = time.monotonic()
    watch.close()
    assert time.monotonic() - started < 2


@pytest.mark.parametrize("language", ["en", "ru"])
def test_the_copy_of_the_earlier_result_is_kept_when_it_cannot_be_put_back(tmp_path, monkeypatch, language):
    wanted, out = books(tmp_path)
    SlowDisk(monkeypatch, "")
    copy = m.shutil.copyfile

    def full(a, b):
        if Path(b) == out / "0.txt":
            Path(b).write_bytes(b"half")
            raise OSError(28, "No space left on device")
        copy(a, b)
    monkeypatch.setattr(m.shutil, "copyfile", full)
    with pytest.raises(m.ConversionError, match="could not be put back; they are kept in") as caught:
        m.convert_file(tmp_path / "0.fb2", out / "0.txt")
    kept = Path(re.search(r"kept in (.+)", str(caught.value))[1])
    assert kept.read_text(encoding="utf-8") == EARLIER and not m.IN_PROGRESS
    monkeypatch.setattr(fb2_i18n, "language", language)
    assert str(kept) in fb2_i18n.message(str(caught.value))
