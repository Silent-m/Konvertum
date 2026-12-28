"""What the user can set by hand for reading: the preview of a text file in an encoding, own replacements, the lines that
begin chapters, what begins a paragraph, and the language of the book. Run with: python -m pytest"""
import json
import re
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_i18n  # noqa: E402
import fb2_replace  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from fb2_preview import TextFile, can_show  # noqa: E402
from fb2_rules import Rules, mark_pattern, marks_in  # noqa: E402
from test_settings_memory import start  # noqa: E402,F401

FB2 = """<?xml version="1.0" encoding="utf-8"?>
<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink"><description>
<title-info><genre>prose</genre><author><last-name>A</last-name></author><book-title>Grey book</book-title><lang>en</lang>
</title-info></description><body>{body}</body>
<body name="notes"><section id="n1"><title><p>1</p></title><p>A grey note.</p></section></body></FictionBook>"""


def convert(tmp_path, text, fmt="fb2", name="in.txt", **options):
    """(the result as text, the notes)."""
    src, out, report = tmp_path / name, tmp_path / f"out.{fmt}", []
    src.write_text(text, encoding="utf-8")
    m.convert_file(src, out, report=report, options=m.Options(**options))
    return out.read_text(encoding="utf-8"), report


def outline(result):
    """The paragraphs of the main text; headings begin with a # for each level."""
    body = result[result.index("<body"):result.index("</body>")]
    found, depth, title = [], 0, False
    for tag, text in re.findall(r"<(/?[\w-]+)[^>]*>([^<]*)", body):
        depth += {"section": 1, "/section": -1}.get(tag, 0)
        title = tag == "title" or title and tag != "/title"
        if tag in ("p", "subtitle"):
            found.append("#" * depth * title + text)
    return found


# ---------- chapters ----------
@pytest.mark.parametrize("mark, yes, no", [
    ("Day 1", ["Day 1", "Day 27", "DAY 3. The storm", "Day  4: rain"], ["Day", "Daylight 1", "day 1 was hot", "On Day 1"]),
    ("Day", ["Day One", "Day 5"], ["Days", "day after day"]),
    ("Canto I", ["Canto XIV", "Canto I. Hell"], ["Canto one", "Canto In"]),
    ("1", ["1", "27."], ["1 apple", "12:30"]),
    ("1.", ["12. The road"], ["12 roads"]),
    ("I", ["IV", "X."], ["I went home"]),
    ("* * *", ["***", "* * *"], ["**", "a * * *"]),
    ("Письмо 1-е", ["Письмо 12-е"], ["Письмо 12-го"]),
])
def test_lines_that_look_like_the_mark(mark, yes, no):
    from fb2_rules import ChapterLines
    lines = ChapterLines(Rules(chapters=(mark,)))
    assert [lines.level(text) for text in yes] == [1] * len(yes)
    assert [lines.level(text) for text in no] == [None] * len(no)
    assert mark_pattern(mark)


def test_marks_are_divided_at_semicolons():
    assert marks_in(" Day 1;Epilogue ; ;* * *; Day 1") == ("Day 1", "Epilogue", "* * *")
    assert marks_in(" ; ") == ()


DIARY = """Part 1

Day 1

It rained the whole time and nobody at all wanted to leave the house, for
Day 2 was expected to be much better than all the days before it had been.

Day 2
The storm

Chapter 7

The roof flew off.

Part 2

* * *

The calm

Nothing happened.
"""


def test_only_the_typed_lines_begin_chapters(tmp_path):
    usual, _ = convert(tmp_path, DIARY)
    assert "#Part 1" in outline(usual) and "Day 1" in outline(usual)  # without the setting
    found, _ = convert(tmp_path, DIARY, part_lines=("Part 1",), chapter_lines=("Day 1", "***"), paragraphs="empty-line")
    assert outline(found) == [
        "#Part 1", "##Day 1", "It rained the whole time and nobody at all wanted to leave the house, for Day 2 was expected "
        "to be much better than all the days before it had been.", "##Day 2", "##The storm", "Chapter 7", "The roof flew off.",
        "#Part 2", "##The calm", "Nothing happened."]
    alone, _ = convert(tmp_path, DIARY, chapter_lines=("Day 1",))
    assert [line for line in outline(alone) if line[0] == "#"] == ["#Day 1", "#Day 2", "#The storm"]


def test_a_line_of_speech_after_signs_is_no_title(tmp_path):
    text = "Long text of the first scene, which goes on.\n\n* * *\n\n\"Who is there?\"\n\nNobody answered her.\n\n" \
           "* * *\n\nThe Morning After\n\nThe sun rose."
    assert outline(convert(tmp_path, text, chapter_lines=("* * *",), paragraphs="empty-line")[0]) == [
        "Long text of the first scene, which goes on.", "#* * *", '"Who is there?"', "Nobody answered her.",
        "#The Morning After", "The sun rose."]


def test_a_table_of_contents_holds_no_headings(tmp_path):
    names = [f"Day {n}" for n in range(1, 6)]
    page, _ = convert(tmp_path, "\n".join(names) + "\n\n" + "".join(f"{name}\n\nSome text.\n\n" for name in names),
                      chapter_lines=("Day 1",))
    assert [line for line in outline(page) if line[0] == "#"] == ["#" + name for name in names]


# ---------- paragraphs ----------
INDENTED = "   One goes on\nand on.\n   Two begins\nand ends.\n"


@pytest.mark.parametrize("text, paragraphs, expected", [
    (INDENTED, "line", ["One goes on", "and on.", "Two begins", "and ends."]),
    (INDENTED, "empty-line", ["One goes on and on. Two begins and ends."]),
    (INDENTED, "indent", ["One goes on and on.", "Two begins and ends."]),
    (INDENTED.replace("\n", "\n\n"), "indent", ["One goes on and on.", "Two begins and ends."]),  # an empty line after each
    (INDENTED.replace("   ", " "), "indent", ["One goes on and on.", "Two begins and ends."]),
    ("      " + INDENTED.replace("\n", "\n      "), "indent", ["One goes on and on.", "Two begins and ends."]),
    ("One is\nshort\n\nTwo is\ntoo", "empty-line", ["One is short", "Two is too"]),
    ("One is\nshort\n\nTwo is\ntoo", "indent", ["One is short", "Two is too"]),
    ("          One\n          Two", "line", ["One", "Two"]),  # no quote, although far from the edge
])
def test_what_begins_a_paragraph(tmp_path, text, paragraphs, expected):
    assert outline(convert(tmp_path, text, paragraphs=paragraphs)[0]) == expected


# ---------- the language ----------
def test_the_chosen_language_takes_the_place_of_the_stated_one(tmp_path):
    body = '<section><p>Bonjour - dit-il.</p><p xml:lang="en">Oui</p><p xml:lang="de">Ja</p></section>'
    book = FB2.format(body=body)
    out = tmp_path / "out.docx"
    (tmp_path / "in.fb2").write_text(book, encoding="utf-8")
    m.convert_file(tmp_path / "in.fb2", out, options=m.Options(language="fr"))
    with zipfile.ZipFile(out) as zf:
        assert 'w:val="fr-FR"' in zf.read("word/styles.xml").decode()
        text = zf.read("word/document.xml").decode()
    assert "en-US" not in text and "de" in text
    page, _ = convert(tmp_path, '<html lang="en"><body><p>Bonjour</p></body></html>', name="in.html", language="pt-BR")
    assert "<lang>pt-BR</lang>" in page
    assert "<lang>it</lang>" in convert(tmp_path, "Ciao", language="it")[0]


def test_a_book_without_a_description_gets_the_language(tmp_path):
    book = '<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><body><section><p>Oui</p></section></body></FictionBook>'
    page, _ = convert(tmp_path, book, "html", "in.fb2", language="fr")
    assert 'lang="fr"' in page and "Oui" in page


# ---------- replacements ----------
BODY = """<title><p>Get it at www.site.com</p></title><section><title><p>One grey</p></title>
<p>A gr<strong>ey c</strong>at.</p><p>Get it at <a l:href="http://www.site.com">www.site.com</a></p>
<cite><p>Get it at www.site.com</p></cite><p>Greyish\u00a0sky and <emphasis>Get it at www.site.com</emphasis> more<a l:href="#n1" type="note">1</a></p>
<table><tr><td>grey</td><td>Get it at www.site.com</td></tr></table></section>"""


def test_replacements_in_every_part_of_a_book(tmp_path):
    page, notes = convert(tmp_path, FB2.format(body=BODY), "html", "in.fb2", replacements=(
        ("Get it at www.site.com", ""), ("grey", "gray"), ("Greyish sky", "Clouds"), ("1", "7")))
    assert "site.com" not in page and "Grey book" in page  # small and capital letters are told apart
    assert "A gray<strong> c</strong>at." in page and "Clouds and more" in page and "A gray note." in page
    assert page.count("<td") == 2 and "blockquote" not in page.split("</style>")[-1]
    assert ">1</a>" in page and ">7</a>" not in page  # the number of a note
    assert notes == ["Replacements made: 10."]
    text, _ = convert(tmp_path, FB2.format(body=BODY), "txt", "in.fb2", replacements=(("grey", "gray"),), replace_ignore_case=True)
    assert "grey" not in text.lower() and "One gray" in text


@pytest.mark.parametrize("fmt", [f for f in m.ALL_FORMATS if f != "fb2"])
def test_every_format_can_be_written_when_everything_is_taken_out(tmp_path, fmt):
    src = tmp_path / "in.fb2"
    src.write_text(FB2.format(body="<section><title><p>gone</p></title><p>gone</p></section><section><p>left</p></section>"),
                   encoding="utf-8")
    out = tmp_path / ("out" + m.ending(fmt))
    m.convert_file(src, out, report=[], options=m.Options(replacements=(("gone", ""), ("Grey book", ""))))
    assert out.stat().st_size > 0


def test_a_heading_and_a_quote_of_several_lines_can_be_taken_out(tmp_path):
    body = "<section><title><p>Read more at</p><p>site.com</p></title><p>Text.</p><cite><p>Read more at</p><p>site.com</p>" \
           "</cite><p>The end.</p></section>"
    page, notes = convert(tmp_path, FB2.format(body=body), "html", "in.fb2", replacements=(("Read more at", ""), ("site.com", "")))
    assert "Text." in page and "The end." in page and "blockquote" not in page.split("</style>")[-1]
    assert notes == ["Replacements made: 4."]


def test_the_ways_of_finding(tmp_path):
    def found(find, new, **ways):
        return outline(convert(tmp_path, "Cat, cat, concat. (a+b)\n\nEnd", replacements=((find, new),), **ways)[0])[0]
    assert found("cat", "dog") == "Cat, dog, condog. (a+b)"
    assert found("cat", "dog", replace_whole_words=True) == "Cat, dog, concat. (a+b)"
    assert found("cat", "dog", replace_whole_words=True, replace_ignore_case=True) == "dog, dog, concat. (a+b)"
    assert found("(a+b)", r"\1") == r"Cat, cat, concat. \1"  # ordinary texts have no special signs
    assert found(r"(\w)at\b", r"\1ow", replace_patterns=True) == "Cow, cow, concow. (a+b)"
    assert found(r"(?i)CAT", "dog", replace_patterns=True, replace_whole_words=True) == "dog, dog, concat. (a+b)"


def test_each_replacement_finds_what_the_earlier_ones_wrote(tmp_path):
    page, notes = convert(tmp_path, "one\n\nEnd", replacements=(("one", "two"), ("two", "three"), ("End", "End")))
    assert outline(page) == ["three", "End"] and notes == ["Replacements made: 2."]


@pytest.mark.parametrize("find, new", [("(a", ""), ("a", r"\1"), ("(a)", r"\g<b>"), ("*", "")])
def test_a_wrong_regular_expression_is_refused(find, new):
    with pytest.raises(ValueError, match="replacement 2"):
        m.Options(replacements=(("a", "b"), (find, new)), replace_patterns=True)
    m.Options(replacements=((find, new),))  # as an ordinary text it is fine


def test_an_endless_regular_expression_is_stopped(tmp_path, monkeypatch):
    monkeypatch.setattr(fb2_replace, "LONGEST", 1)
    begun = time.monotonic()
    with pytest.raises(m.ConversionError, match="too long") as problem:
        convert(tmp_path, "a" * 60 + "b\n\nEnd", replacements=(("(a+)+$", ""),), replace_patterns=True)
    assert time.monotonic() - begun < 20 and not (tmp_path / "out.fb2").exists()
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(str(problem.value)).startswith("Замены")


@pytest.mark.parametrize("rows, patterns", [
    ([("e", "e" * 1000)] * 3, False), ([("e", "e" * 1000)] * 3, True), ([("(.+)", r"\1" * 200)] * 3, True), ([("x*", "ab" * 500)], True)])
def test_replacements_that_make_the_text_far_too_long(tmp_path, monkeypatch, rows, patterns):
    """Three rows of e -> a thousand e make a billion letters of one."""
    begun = time.monotonic()
    with pytest.raises(m.ConversionError, match="far too long") as problem:
        convert(tmp_path, "The reader reads here. " * 600, replacements=tuple(rows), replace_patterns=patterns)
    assert time.monotonic() - begun < 20 and not (tmp_path / "out.fb2").exists()
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(str(problem.value)).startswith("Файл не конвертирован: после замен")


@pytest.mark.parametrize("patterns", [False, True])
def test_long_new_texts_that_a_book_can_hold(tmp_path, patterns):
    page, notes = convert(tmp_path, "The end. " * 500, replacements=(("end", "x" * 1000), ("x", "yz")), replace_patterns=patterns)
    assert page.count("yz") == 500_000 and notes == ["Replacements made: 500500."]


@pytest.mark.parametrize("wrong", [{"paragraphs": "x"}, {"language": "French!"}, {"replacements": ((" ", "x"),)},
                                   {"chapter_lines": ("",)}, {"replacements": (("a", "b" * 1001),)}])
def test_unusable_rules_are_refused(wrong):
    with pytest.raises(ValueError):
        m.Options(**wrong)


def test_the_name_of_a_result_follows_the_replacements(tmp_path):
    src = tmp_path / "in.fb2"
    src.write_text(FB2.format(body="<section><p>x</p></section>"), encoding="utf-8")
    rules = m.Options(replacements=(("Grey", "Red"),)).rules()
    assert m.plan_batch([src], tmp_path, "txt", "{title}", rules=rules)[0][1].name == "Red book.txt"


def test_command_line(tmp_path):
    (tmp_path / "in.txt").write_text(DIARY, encoding="utf-8")
    done = subprocess.run([sys.executable, str(Path(m.__file__)), "in.txt", "out.fb2", "--part-lines", "Part 1", "--chapter-lines",
                           "Day 1; ***", "--paragraphs", "empty-line", "--language", "fr", "--replace", r"\broof\b", "house",
                           "--replace-patterns"], cwd=tmp_path, capture_output=True, text=True, timeout=120)
    assert done.returncode == 0 and "Replacements made: 1." in done.stderr and "Warning" not in done.stderr
    page = (tmp_path / "out.fb2").read_text(encoding="utf-8")
    assert "##The calm" in outline(page) and "The house flew off." in page and "<lang>fr</lang>" in page


# ---------- the preview ----------
RUSSIAN = "Глава первая\n\n    Он вышел из дома рано утром и пошёл к реке, где его уже ждали.\n"


def test_preview_of_a_text_file(tmp_path):
    path = tmp_path / "in.txt"
    path.write_bytes(RUSSIAN.encode("koi8-r"))
    book = TextFile(path)
    shown, notes = book.look()
    assert shown == RUSSIAN.strip("\n") and notes[0][1] == {"encoding": "KOI8-R"}
    assert book.look("windows-1251") == (RUSSIAN.encode("koi8-r").decode("cp1251").strip("\n"), [])
    assert book.look("utf-8")[1][0][1]["count"] > 0
    path.write_bytes(b"\xef\xbb\xbf" + RUSSIAN.encode())
    shown, notes = TextFile(path).look("koi8-r")
    assert shown == RUSSIAN.strip("\n") and "byte order mark" in notes[0][0]


def test_preview_goes_on_to_the_first_letters_that_tell_something(tmp_path):
    path = tmp_path / "in.txt"
    path.write_bytes(("plain\n" * 500 + RUSSIAN).encode("cp1251"))
    shown, _ = TextFile(path).look("windows-1251")
    assert "Глава первая" in shown and "\n…\n" in shown and shown.count("\n") < 200


def test_preview_of_a_book_and_a_page_shows_their_text(tmp_path):
    book, page = tmp_path / "in.fb2", tmp_path / "in.html"
    book.write_bytes(FB2.replace("utf-8", "windows-1251").format(body="<section><p>Он &amp; она</p></section>").encode("cp1251"))
    shown, notes = TextFile(book).look()
    assert shown.startswith("Он & она") and notes[0][1] == {"encoding": "Windows-1251"}
    page.write_bytes('<html><head><meta charset="koi8-r"><style>p{}</style></head><body><p>Он</p><p>она</p></body></html>'.encode("koi8-r"))
    shown, notes = TextFile(page).look()
    assert shown == "Он\nона" and notes[0][1] == {"encoding": "KOI8-R"}
    with zipfile.ZipFile(tmp_path / "in.fb2.zip", "w") as zf:
        zf.write(book, "in.fb2")
    assert can_show(tmp_path / "in.fb2.zip") and "она" in TextFile(tmp_path / "in.fb2.zip").look()[0]
    assert not can_show(tmp_path) and not can_show(tmp_path / "none.txt")


# ---------- Settings ----------
def test_settings_for_text_files(start, tmp_path):  # noqa: F811
    app = start()
    app.show_settings()
    win = app.settings_window
    app.paragraphs.set("An indent")
    app.chapter_lines.set("Day 1; Epilogue")
    app.part_lines.set("Part 1")
    app.book_language.set("French")
    options = app.options()
    assert (options.paragraphs, options.part_lines, options.chapter_lines, options.language) == (
        "indent", ("Part 1",), ("Day 1", "Epilogue"), "fr")
    (tmp_path / "in.txt").write_bytes(RUSSIAN.encode("koi8-r"))
    app.src.set(str(tmp_path / "in.txt"))
    win.preview_button.invoke()
    app.root.update()
    assert "Глава первая" in win.preview.text.get("1.0", "end") and "KOI8-R" in win.preview.note.text
    app.input_encoding.set("Windows-1251 (Cyrillic)")
    app.root.update()
    assert "Глава первая" not in win.preview.text.get("1.0", "end")
    app.blue_links.set(True)  # saves the choices
    again = start()
    assert again.options() == m.Options(blue_links=True)  # the others are not remembered
    app.usual_settings()
    assert app.options() == m.Options()


def test_replacements_in_settings(start, tmp_path):  # noqa: F811
    app = start()
    app.show_settings()
    win = app.settings_window
    assert not win.change_replacements.winfo_manager()
    app.replace.set(True)
    app.root.update()
    assert win.change_replacements.winfo_manager()
    box = win.replacements.box  # opened by itself, because the list was empty
    assert app.options() == m.Options()  # nothing to replace yet
    box.lines[0][0].insert(0, "(a")
    box.adding.invoke()
    box.lines[1][0].insert(0, "b")
    box.lines[1][1].insert(0, "c")
    assert app.options().replacements == (("(a", ""), ("b", "c")) and not win.replacements.problem.text
    app.replace_how["patterns"].set(True)
    app.root.update()
    assert win.replacements.problem.text.endswith("in line 1.") and app.wrong_replacement() == 1
    box.delete(box.lines[0])
    app.root.update()
    assert not win.replacements.problem.text
    expected = app.options()
    assert expected.replacements == (("b", "c"),) and expected.replace_patterns
    again = start()
    assert again.options() == expected
    again.show_settings()
    again.usual_settings()
    assert again.options() == m.Options() and again.replacements == [["b", "c"]]  # turned off, but not lost
    for _ in range(12):
        box.add_line()
    app.root.update()
    assert box.bar.winfo_manager()


def test_unusable_saved_replacements_are_not_taken(start, tmp_path):  # noqa: F811
    (tmp_path / "Konvertum").mkdir()
    for own in (5, {"rows": 5}, {"rows": [["a"], "ab", [1, 2], ["a", "b", "c"], ["x", "y"]], "patterns": "yes"}):
        (tmp_path / "Konvertum" / "settings.json").write_text(
            json.dumps({"settings": {"replace": True, "replacements": own}}), encoding="utf-8")
        app = start()
        assert app.replacements in ([], [["x", "y"]]) and not app.options().replace_patterns


def test_a_wrong_regular_expression_stops_the_start(start, tmp_path, monkeypatch):  # noqa: F811
    import fb2_gui
    app = start()
    (tmp_path / "in.txt").write_text("a", encoding="utf-8")
    app.src.set(str(tmp_path / "in.txt"))
    app.replacements = [["", ""], ["(a", ""]]
    app.replace_how["patterns"].set(True)
    app.replace.set(True)
    shown = []
    monkeypatch.setattr(fb2_gui.messagebox, "showwarning", lambda title, text, parent=None: shown.append(text))
    app.start()
    assert "line 2" in shown[0] and app.worker is None


def test_the_number_of_replacements_is_shown(start, tmp_path, monkeypatch):  # noqa: F811
    import fb2_gui
    app = start()
    app.fmt.set("html")
    for name in ("one", "two"):
        (tmp_path / f"{name}.txt").write_text("a grey cat\n\na grey dog", encoding="utf-8")
    app.replacements = [["grey", "gray"]]
    app.replace.set(True)
    shown = []
    for kind in ("showwarning", "showinfo", "showerror"):
        monkeypatch.setattr(fb2_gui.messagebox, kind, lambda title, text, parent=None: shown.append(text))

    def wait():
        end = time.monotonic() + 60
        while app.worker.is_alive() or app.result is None or str(app.button.cget("text")) != "Convert":
            app.root.update()
            time.sleep(0.01)
            assert time.monotonic() < end
    app.src.set(str(tmp_path / "one.txt"))
    app.start()
    wait()
    assert app.status.get().endswith("one.html\nReplacements made: 2") and not shown
    app.set_sources([tmp_path / "one.txt", tmp_path / "two.txt"])
    app.out.set(str(tmp_path / "out"))
    app.start()
    end = time.monotonic() + 60
    while not shown and time.monotonic() < end:
        app.root.update()
        time.sleep(0.01)
    assert "Replacements made: 4" in shown[0]
