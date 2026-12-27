"""Help > Check for updates asks GitHub for the latest version only when clicked, and About shows two tabs.
Run with: python -m pytest"""
import io
import subprocess
import sys
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import fb2_update  # noqa: E402
from fb2_update import UpdateError, is_newer, latest_version, version_tuple  # noqa: E402


class FakeCurl:
    """Stands in for curl: gives the answer and the exit code it was made with."""
    calls = []

    def __init__(self, command, **kwargs):
        FakeCurl.calls.append(command)
        self.stdout = io.BytesIO(self.answer)
        self.killed = False

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def wait(self, timeout=None):
        if self.code == "hang":
            raise subprocess.TimeoutExpired("curl", timeout)
        return self.code

    def kill(self):
        self.killed = True


def answer(monkeypatch, code=0, stdout=b""):
    """Make curl give this answer; return the list of command lines it was started with."""
    monkeypatch.setattr(fb2_update, "curl", lambda: "/usr/bin/curl")
    fake = type("Curl", (FakeCurl,), {"answer": stdout, "code": code})
    FakeCurl.calls = []
    monkeypatch.setattr(fb2_update.subprocess, "Popen", fake)
    return FakeCurl.calls


def test_newest_version_is_read_from_github(monkeypatch):
    calls = answer(monkeypatch, stdout=b'{"tag_name": "v0.21.0", "name": "Konvertum 0.21.0"}')
    assert latest_version() == "0.21.0"
    assert calls[0][0] == "/usr/bin/curl"
    assert calls[0][-1] == "https://api.github.com/repos/Silent-m/Konvertum/releases/latest"


def test_github_is_asked_safely(monkeypatch):
    command = answer(monkeypatch, stdout=b'{"tag_name": "v0.21.0"}')
    latest_version()
    command = command[0]
    assert command[1] == "-q"  # curl's own settings files are not read
    assert command[command.index("--proto") + 1] == "=https"  # never plain http
    assert command[command.index("--max-redirs") + 1] == "0" and "--location" not in command
    assert "--insecure" not in command and "-k" not in command  # the certificate is always checked
    assert int(command[command.index("--max-filesize") + 1]) <= 64 * 1024
    assert int(command[command.index("--max-time") + 1]) <= 15
    assert all("Konvertum/" not in part and fb2_update.sys.version not in part for part in command[1:-1])
    assert [part for part in command if part.startswith("http")] == [fb2_update.LATEST_API]


@pytest.mark.parametrize("code, stdout, said", [
    (6, b"", "not connected to the internet"),  # no internet
    (28, b"", "did not answer in time"),
    (60, b"", "could not be checked as secure"),  # a certificate that is not right
    (22, b"", "try again later"),  # GitHub refused, such as after too many checks in an hour
    ("hang", b"", "did not answer in time"),
    (0, b"<html>not json</html>", "not understood"),
    (0, b'{"message": "Not Found"}', "not understood"),
    (0, b'{"tag_name": "nightly"}', "not understood"),
    (0, b'{"tag_name": "v1.2.3 <a href=x>"}', "not understood"),
    (0, b'{"tag_name": "v1.2.99999"}', "not understood"),
    (0, b'{"tag_name": "v1.2.3", "body": "' + b"x" * 70000 + b'"}', "too long"),
])
def test_unclear_answers_are_reported_plainly(monkeypatch, code, stdout, said):
    answer(monkeypatch, code, stdout)
    with pytest.raises(UpdateError, match=said):
        latest_version()


def test_no_curl_is_reported(monkeypatch):
    monkeypatch.setattr(fb2_update, "curl", lambda: None)
    with pytest.raises(UpdateError, match="curl"):
        latest_version()


def test_windows_uses_only_its_own_curl(monkeypatch, tmp_path):
    monkeypatch.setattr(fb2_update.sys, "platform", "win32")
    monkeypatch.setenv("SystemRoot", str(tmp_path))
    assert fb2_update.curl() is None  # a curl.exe in the current folder is never used
    (tmp_path / "System32").mkdir()
    (tmp_path / "System32" / "curl.exe").write_bytes(b"")
    assert fb2_update.curl() == str(tmp_path / "System32" / "curl.exe")


def test_version_numbers_are_compared_as_numbers():
    assert version_tuple("v0.20.0") == (0, 20, 0)
    assert is_newer("0.21.0", "0.20.0")
    assert is_newer("0.100.0", "0.99.9")
    assert is_newer("1.0.0", "0.20.0")
    assert not is_newer("0.20.0", "0.20.0")
    assert not is_newer("0.19.2", "0.20.0")


@pytest.fixture
def app(monkeypatch, tmp_path):
    tk = pytest.importorskip("tkinter")
    import fb2_gui
    import fb2_i18n
    monkeypatch.setattr(fb2_i18n, "language", "en")  # another test may have left Russian
    monkeypatch.setenv("APPDATA", str(tmp_path))
    monkeypatch.setattr(fb2_i18n, "_settings_to_read", fb2_i18n.settings_file)
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no screen to show windows on")
    yield fb2_gui.App(root)
    root.destroy()


def check(app, monkeypatch, latest=None, error=None, yes=False):
    """Click Check for updates with GitHub giving this answer; return (what was said, pages opened)."""
    import fb2_gui
    said, opened = [], []

    def newest():
        if error:
            raise UpdateError(error)
        return latest
    monkeypatch.setattr(fb2_gui, "latest_version", newest)
    monkeypatch.setattr(fb2_gui.messagebox, "askyesno", lambda title, text, **kw: said.append(text) or yes)
    monkeypatch.setattr(fb2_gui.messagebox, "showinfo", lambda title, text, **kw: said.append(text))
    monkeypatch.setattr(fb2_gui.webbrowser, "open", opened.append)
    app.check_updates()
    end = time.time() + 10
    while not said and time.time() < end:
        app.root.update()
        time.sleep(0.05)
    return said, opened


def test_newer_version_offers_the_download_page(app, monkeypatch):
    import fb2_gui
    said, opened = check(app, monkeypatch, latest="99.0.0", yes=True)
    assert "99.0.0" in said[0] and fb2_gui.__version__ in said[0]
    assert opened == ["https://github.com/Silent-m/Konvertum/releases/latest"]
    assert app.status.get() == ""


def test_same_version_says_it_is_the_newest(app, monkeypatch):
    import fb2_gui
    said, opened = check(app, monkeypatch, latest=fb2_gui.__version__, yes=True)
    assert said == [f"You have the latest version, {fb2_gui.__version__}."]
    assert opened == []


def test_no_internet_still_offers_the_page_and_nothing_opens_on_no(app, monkeypatch):
    said, opened = check(app, monkeypatch, error="Could not resolve host", yes=False)
    assert "Could not resolve host" in said[0]
    assert opened == []


def test_about_has_program_and_ism_tabs(app):
    import tkinter as tk
    app.show_about()
    about = [w for w in app.root.winfo_children() if isinstance(w, tk.Toplevel)][-1]
    assert [about.tabs.tab(i, "text") for i in range(about.tabs.index("end"))] == ["Konvertum", "ISM"]
    about.destroy()


def every_box(widget):
    import tkinter as tk
    if isinstance(widget, tk.Text):
        yield widget
    for child in widget.winfo_children():
        yield from every_box(child)


def open_help(app, show):
    import tkinter as tk
    show()
    win = [w for w in app.root.winfo_children() if isinstance(w, tk.Toplevel)][-1]
    app.root.update()
    return win


def copied(box):
    """What Ctrl+A and Ctrl+C put on the clipboard after a click on the text."""
    box.event_generate("<Button-1>", x=2, y=2)
    box.event_generate("<ButtonRelease-1>", x=2, y=2)
    assert box.winfo_toplevel().focus_lastfor() is box
    box.focus_force()  # Tk drops keys while another program's window is the active one
    box.event_generate("<Control-Key-a>")
    box.event_generate("<Control-Key-c>")
    return box.clipboard_get()


def test_readme_can_be_copied(app):
    import fb2_gui
    win = open_help(app, app.show_readme)
    box, = every_box(win)
    box.insert("1.0", "typed")  # the text cannot be changed
    text = fb2_gui.resource("README.md").read_text(encoding="utf-8")
    # On Linux, Tk hands a long text over in parts of 4,000 bytes and spoils a letter that lies across two of them.
    assert copied(box)[:1000] == text[:1000] and box.get("sel.first", "sel.last") == text
    assert str(box.cget("inactiveselectbackground"))  # what is selected also shows without the focus
    box.tag_remove("sel", "1.0", "end")
    box.tag_add("sel", "1.0", "1.11")
    box.event_generate("<Button-3>", x=5, y=5)
    assert box.clipboard_get() == text[:11]
    win.destroy()


def test_about_can_be_copied_and_its_link_opens(app, monkeypatch):
    import fb2_gui
    from tkinter import ttk
    opened = []
    monkeypatch.setattr(fb2_gui.webbrowser, "open", opened.append)
    win = open_help(app, app.show_about)
    words = [box.master for box in every_box(win)]
    texts = [w.text for w in words]
    assert texts[0] == "Konvertum" and fb2_gui.__version__ in texts[1] and "International Stupid Machines" in texts
    link = words[texts.index(fb2_gui.PROJECT_URL)].box
    link.event_generate("<Button-1>", x=5, y=5, time=1000)
    link.event_generate("<ButtonRelease-1>", x=5, y=5, time=1010)
    assert opened == [fb2_gui.PROJECT_URL]
    link.event_generate("<Button-1>", x=1, y=5, time=5000)
    link.event_generate("<B1-Motion>", x=60, y=5, time=5100)
    link.event_generate("<ButtonRelease-1>", x=60, y=5, time=5200)
    assert link.tag_ranges("sel") and len(opened) == 1  # dragging only selects
    link.event_generate("<Button-3>", x=5, y=5)
    assert link.clipboard_get() and fb2_gui.PROJECT_URL.startswith(link.clipboard_get())
    assert copied(words[texts.index(fb2_gui.DESCRIPTION)].box) == fb2_gui.DESCRIPTION
    assert not link.tag_ranges("sel")

    def labels(widget):
        yield from [widget] if isinstance(widget, ttk.Label) and widget.cget("text") else []
        for child in widget.winfo_children():
            yield from labels(child)
    assert not list(labels(win))
    win.destroy()


def test_about_has_no_second_check_for_updates_button(app):
    import tkinter as tk
    from tkinter import ttk
    app.show_about()
    about = [w for w in app.root.winfo_children() if isinstance(w, tk.Toplevel)][-1]
    found, todo = [], [about]
    while todo:
        widget = todo.pop()
        todo += widget.winfo_children()
        if isinstance(widget, ttk.Button):
            found.append(widget.cget("text"))
    assert found == ["OK"]
    about.destroy()


def test_help_menu_has_check_for_updates(app):
    import tkinter as tk
    menus = [w for w in app.root.winfo_children() if isinstance(w, tk.Menu)]
    labels = []
    for menu in menus:
        for child in menu.winfo_children():
            if isinstance(child, tk.Menu):
                end = child.index("end")
                labels += [child.entrycget(i, "label") for i in range(end + 1) if child.type(i) == "command"]
    assert "Check for updates…" in labels


@pytest.mark.parametrize("day, santa", [((2026, 12, 24), False), ((2026, 12, 25), True), ((2026, 12, 31), True),
                                        ((2027, 1, 1), True), ((2027, 1, 7), True), ((2027, 1, 8), False),
                                        ((2027, 7, 1), False)])
def test_the_globe_wears_a_santa_hat_from_christmas_to_the_seventh_of_january(day, santa):
    from datetime import date

    pytest.importorskip("tkinter")
    import fb2_gui
    name = fb2_gui.logo_name(date(*day))
    assert name == ("ism_logo_santa.png" if santa else "ism_logo.png")
    assert (Path(fb2_gui.__file__).parent / name).exists()
