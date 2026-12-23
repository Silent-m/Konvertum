"""Cancel asks the conversion to stop, and it stops at its next check, leaving nothing behind."""
import sys
import threading
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_cancel  # noqa: E402
import fb2_to_docx as m  # noqa: E402

BOOK = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
        '<description><title-info><book-title>T</book-title><lang>ru</lang></title-info></description>'
        '<body>{}</body></FictionBook>')


@pytest.fixture(autouse=True)
def no_request_left():
    fb2_cancel.REQUEST.clear()
    yield
    fb2_cancel.REQUEST.clear()


def big_book(tmp_path, sections=400):
    src = tmp_path / "big.fb2"
    src.write_text(BOOK.format("".join(f"<section><title><p>Глава {n}</p></title>" + "<p>Текст абзаца.</p>" * 50
                                       + "</section>" for n in range(sections))), encoding="utf-8")
    return src


@pytest.mark.parametrize("fmt", ["docx", "odt", "rtf", "pdf", "epub", "html", "md", "txt"])
def test_a_cancelled_conversion_leaves_nothing(tmp_path, fmt):
    src = big_book(tmp_path, 5)
    fb2_cancel.REQUEST.set()
    with pytest.raises(m.Cancelled):
        m.convert_file(src, tmp_path / f"big.{fmt}")
    assert sorted(p.name for p in tmp_path.iterdir()) == ["big.fb2"]


def test_cancel_stops_a_long_conversion_by_itself(tmp_path):
    src = big_book(tmp_path)
    result = {}

    def work():
        try:
            m.convert_file(src, tmp_path / "big.docx")
            result["done"] = True
        except m.Cancelled:
            result["cancelled"] = True

    worker = threading.Thread(target=work, daemon=True)
    worker.start()
    time.sleep(0.3)
    fb2_cancel.REQUEST.set()
    worker.join(2)  # well before the window would stop it from outside
    assert not worker.is_alive() and result == {"cancelled": True}
    assert sorted(p.name for p in tmp_path.iterdir()) == ["big.fb2"]


def test_the_window_gets_its_turn_during_a_conversion(tmp_path):
    src = big_book(tmp_path)
    worker = threading.Thread(target=m.convert_file, args=(src, tmp_path / "big.docx"), daemon=True)
    worker.start()
    turns = 0
    while worker.is_alive():
        time.sleep(0.01)
        turns += 1
    assert turns >= 8  # without the pauses there can be as few as two or three


def test_many_books_stop_before_the_next_one(tmp_path):
    for n in range(3):
        (tmp_path / f"{n}.fb2").write_text(BOOK.format("<section><p>x</p></section>"), encoding="utf-8")
    plan = m.plan_batch(m.find_books([tmp_path]), tmp_path / "out", "txt")
    outcome = ([], [], [])

    def progress(i, total, src):
        if i == 1:
            fb2_cancel.REQUEST.set()

    with pytest.raises(m.Cancelled):
        m.convert_many(plan, progress=progress, outcome=outcome)
    assert len(outcome[0]) == 1


def test_another_program_is_stopped_at_once(tmp_path):
    started = time.monotonic()
    threading.Timer(0.3, fb2_cancel.REQUEST.set).start()
    with pytest.raises(m.Cancelled):
        m.run_stoppable([sys.executable, "-c", "import time; time.sleep(30)"], None, timeout=60)
    assert time.monotonic() - started < 5


def test_another_program_and_the_programs_it_started_are_stopped(tmp_path):
    """LibreOffice's soffice starts the real office program as a program of its own."""
    pid_file = tmp_path / "child.pid"
    child = "import time; time.sleep(30)"
    starter = (f"import subprocess, sys, time; p = subprocess.Popen([sys.executable, '-c', {child!r}]); "
               f"open({str(pid_file)!r}, 'w').write(str(p.pid)); time.sleep(30)")
    started = time.monotonic()

    def cancel_when_running():
        while not pid_file.exists() or not pid_file.read_text():
            time.sleep(0.05)
        fb2_cancel.REQUEST.set()
    threading.Thread(target=cancel_when_running, daemon=True).start()
    with pytest.raises(m.Cancelled):
        m.run_stoppable([sys.executable, "-c", starter], None, timeout=60)
    assert time.monotonic() - started < 10
    pid = int(pid_file.read_text())
    for _ in range(50):
        if not running(pid):
            break
        time.sleep(0.1)
    assert not running(pid)


def running(pid):
    if sys.platform == "win32":
        import subprocess
        out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH"], capture_output=True, text=True).stdout
        return str(pid) in out
    import os
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    try:  # a finished program that nobody has waited for yet
        with open(f"/proc/{pid}/stat") as f:
            return f.read().split(") ")[-1][:1] != "Z"
    except OSError:
        return True


def test_another_program_gives_its_output():
    result = m.run_stoppable([sys.executable, "-c", "print('ready')"], None, timeout=60)
    assert result.returncode == 0 and result.stdout.strip() == "ready"


def test_the_window_asks_the_conversion_to_stop(tmp_path, monkeypatch):
    tk = pytest.importorskip("tkinter")
    gui = pytest.importorskip("fb2_gui")
    monkeypatch.setenv("APPDATA", str(tmp_path))
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no screen to show windows on")
    try:
        app = gui.App(root)
        src = big_book(tmp_path)
        app.busy(app.run, str(src), str(tmp_path / "big.docx"), m.Options())
        time.sleep(0.2)
        app.cancel()
        assert fb2_cancel.REQUEST.is_set()
        app.worker.join(10)  # a busy computer may need a few seconds
        for _ in range(30):  # let the window see that the conversion ended
            root.update()
            time.sleep(0.01)
        assert app.result[0] == "cancelled"
        assert not (tmp_path / "big.docx").exists()
        app.busy(lambda: None)
        assert not fb2_cancel.REQUEST.is_set()  # the next conversion starts afresh
        app.worker.join(2)
    finally:
        root.destroy()
