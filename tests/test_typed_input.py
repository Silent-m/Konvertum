"""What is typed or pasted in the boxes: a usable path is made of it, or a message says what is wrong.
Run with: python -m pytest"""
import json
import sys
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
tk = pytest.importorskip("tkinter")

import fb2_gui  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_typed  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from fb2_rules import Rules, marks_in  # noqa: E402
from fb2_replace import all_changes  # noqa: E402
from test_settings_memory import start  # noqa: E402,F401


@pytest.fixture
def app(start, tmp_path, monkeypatch):  # noqa: F811
    """The interface, with two text files a.txt and b.txt; app.said holds the messages."""
    (tmp_path / "books").mkdir()
    for name in ("a", "b"):
        (tmp_path / "books" / f"{name}.txt").write_text(f"The text of {name}\n", encoding="utf-8")
    app = start()
    app.folder, app.said = tmp_path / "books", []
    for kind in ("showwarning", "showerror", "showinfo"):
        monkeypatch.setattr(fb2_gui.messagebox, kind, lambda title, text, parent=None: app.said.append(text))
    monkeypatch.setattr(fb2_gui.messagebox, "askyesno", lambda title, text, parent=None: app.said.append(text))  # No

    def failed(*error):
        raise error[1]
    app.root.report_callback_exception = failed
    return app


def convert(app, src=None, out=None):
    if src is not None:
        app.src.set(src)
    if out is not None:
        app.out.set(out)
    app.start()
    end = time.time() + 60
    while app.worker is not None and (app.worker.is_alive() or app.result and app.button.cget("text") == "Cancel"):
        app.root.update()
        time.sleep(0.01)
        assert time.time() < end


@pytest.mark.parametrize("typed, path", [
    ('"D:\\My books\\a.fb2"', "D:\\My books\\a.fb2"), ("\u202aD:\\a.fb2", "D:\\a.fb2"), (' " D:\\a.fb2 " \n', "D:\\a.fb2"),
    ("a\x00b.fb2", "ab.fb2"), ('"', '"'), ("", ""), ("  ", ""), ("Vol. 2", "Vol. 2")])
def test_a_pasted_path(typed, path):
    assert fb2_typed.path_text(typed) == path


@pytest.mark.parametrize("name, what", [
    ("what?.docx", "sign"), ("part a:b.docx", "sign"), ("con.docx", "name"), ("LPT1", "name"), ("x" * 256, "long"),
    ("a.docx", None), ("console.docx", None), ("Книга №1.docx", None)])
def test_names_that_windows_does_not_allow(name, what):
    found = fb2_typed.fault(Path("folder", name), windows=True)
    assert (found and found[0]) == what


@pytest.mark.parametrize("typed, name", [
    ("res", "res.docx"), ("Vol. 2", "Vol. 2.docx"), ("res.pdf", "res.pdf"), ("res.kepub", "res.kepub.epub"),
    ("res.doc", "res.doc"), ("sub", "sub/a.docx"), ("new/", "new/a.docx"), ("", "a.docx")])
def test_the_name_of_the_output(tmp_path, typed, name):
    (tmp_path / "sub").mkdir()
    assert fb2_typed.output_file(typed, tmp_path / "a.txt", "docx") == tmp_path / name


@pytest.mark.parametrize("typed, after", [
    ("res.docx", "res.pdf"), ("Vol. 2", "Vol. 2.pdf"), ("a.kepub.epub", "a.pdf"), (".", "."), ("/", "/")])
def test_another_format_is_chosen(typed, after):
    assert fb2_typed.other_format(typed, "pdf") == after


def test_a_path_with_quotation_marks_is_converted(app):
    convert(app, f'"{app.folder / "a.txt"}"')
    assert not app.said and app.out.get() == str(app.folder / "a.docx")
    assert (app.folder / "a.docx").exists()


def test_the_output_follows_another_input(app):
    convert(app, str(app.folder / "a.txt"))
    convert(app, str(app.folder / "b.txt"))
    assert sorted(p.name for p in app.folder.iterdir()) == ["a.docx", "a.txt", "b.docx", "b.txt"]


def test_an_output_typed_by_hand_stays(app):
    convert(app, str(app.folder / "a.txt"), str(app.folder / "mine.pdf"))
    assert (app.folder / "mine.pdf").exists() and app.fmt.get() == "pdf"
    app.src.set(str(app.folder / "b.txt"))
    app.out.set("other")  # without a folder and an ending
    app.take_typed()
    convert(app)
    assert (app.folder / "other.pdf").exists() and not app.said


@pytest.mark.parametrize("typed, words", [
    ("nothing.txt", "was not found"), ("x" * 300, "too long"), ("", "Choose an input file"), ("  \n", "Choose an input file")])
def test_an_input_that_cannot_be_used(app, typed, words):
    convert(app, str(app.folder / typed) if typed.strip() else typed)
    assert len(app.said) == 1 and words in app.said[0]
    assert len(list(app.folder.iterdir())) == 2


def test_an_output_that_cannot_be_used(app):
    convert(app, str(app.folder / "a.txt"), str(app.folder / "a.txt"))
    assert app.said == ["The output file must not be the input file."]
    app.said.clear()
    convert(app, str(app.folder), str(app.folder / "b.txt"))
    assert len(app.said) == 1 and "This is a file" in app.said[0]
    assert len(list(app.folder.iterdir())) == 2


def test_replacing_is_asked_again_for_the_next_conversion(app):
    app.src.set(str(app.folder / "a.txt"))
    app.take_typed()
    app.confirmed = app.out.get()  # as after "Save as…"
    convert(app)
    assert not app.said
    convert(app)
    assert len(app.said) == 1 and "already exists" in app.said[0]


@pytest.mark.parametrize("text, number", [
    ("300.5", None), ("00000250012", None), ("002000", "2000"), ("2,000", "2000"), ("1 700", "To 1700 pixels"), ("0", "No")])
def test_the_number_of_pixels(text, number):
    assert fb2_gui.picture_choice(text) == number


def test_a_long_beginning_of_a_chapter_line():
    assert m.Options(chapter_lines=marks_in("x" * fb2_gui.MARKS_LENGTH))


def test_signs_that_no_book_may_hold_are_not_written():
    texts = ["Hello"]
    list(all_changes(texts, Rules(replacements=(("Hello", "a\x0bb\ud800"),))))
    assert texts == ["ab"]


@pytest.mark.parametrize("rows, words", [
    ([["", ""]], ""), ([["a", ""]], ""), ([["a", "b"], ["", "c"]], "Line 2 is not used"), ([["  ", " "]], "Line 1 is not used")])
def test_a_replacement_without_a_text_to_find(app, rows, words):
    app.replacements = rows
    app.show_settings()
    app.show_replacements()
    assert app.settings_window.replacements.problem.text.startswith(words)
    assert words or not app.settings_window.replacements.problem.text


@pytest.mark.parametrize("settings", [
    {"language": []}, {"language": {}}, {"input_folder": "x" * 100000}, {"settings": {"formats": [["pdf"], {}, "epub"]}},
    {"settings": {"own_name": "\ud800"}}, {"settings": {"part_lines": "\ud800", "keep_all": True}}])
def test_a_damaged_settings_file(start, tmp_path, settings):  # noqa: F811
    file = fb2_i18n.settings_file()
    file.parent.mkdir(parents=True, exist_ok=True)
    file.write_text(json.dumps(settings), encoding="utf-8")
    assert fb2_i18n.load_language() == "en"
    app = start()
    app.save_choices()
    assert app.start_dir(app.input_dir) is None and app.options()
