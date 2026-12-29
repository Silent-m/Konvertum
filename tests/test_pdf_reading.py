"""Reading PDF files: the text comes back as paragraphs, headings and notes, and bad files do no harm."""
import json
import os
import re
import subprocess
import sys
import threading
import time
import zipfile
import zlib
from pathlib import Path
from types import SimpleNamespace

import pytest
from reportlab.lib.pdfencrypt import StandardEncryption
from reportlab.pdfgen import canvas

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_cancel  # noqa: E402
import fb2_i18n  # noqa: E402
import fb2_to_docx as m  # noqa: E402
import pdf_process  # noqa: E402

pytest.importorskip("pypdfium2")
WORDS = ("the quick brown fox jumps over a lazy dog while seven bright stars slowly rise above quiet hills and "
         "small rivers carry leaves toward the distant sea").split()


def text(n, length=60):
    """A sentence that differs for every n."""
    return f"Paragraph {n} says that " + " ".join(WORDS[(n * 7 + k * (n % 5 + 1)) % len(WORDS)] for k in range(length)) + "."


def paragraphs(root, body=0):
    return [" ".join("".join(p.itertext()).split()) for p in root.findall("{*}body")[body].iter("{*}p")]


def drawn(path, pages, **options):
    page = canvas.Canvas(str(path), pagesize=(595, 842), **options)
    for draw in pages:
        draw(page)
        page.showPage()
    page.save()
    return path


def raw_pdf(path, contents, resources, objects=()):
    """A PDF file of one page, written by hand; objects start at number 6."""
    packed = zlib.compress(contents)
    parts = [b"<</Type/Catalog/Pages 2 0 R>>", b"<</Type/Pages/Kids[3 0 R]/Count 1>>",
             b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Contents 5 0 R/Resources<<" + resources + b">>>>",
             b"<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>",
             b"<</Filter/FlateDecode/Length %d>>stream\n" % len(packed) + packed + b"\nendstream", *objects]
    out, places = bytearray(b"%PDF-1.5\n"), []
    for n, part in enumerate(parts, 1):
        places.append(len(out))
        out += b"%d 0 obj\n" % n + part + b"\nendobj\n"
    start = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(parts) + 1) + b"".join(b"%010d 00000 n \n" % p for p in places)
    path.write_bytes(out + b"trailer<</Size %d/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % (len(parts) + 1, start))
    return path


@pytest.fixture(scope="module")
def book(tmp_path_factory):
    """A book made into a PDF file by the program itself."""
    folder = tmp_path_factory.mktemp("book")
    chapters = "".join(f"<section><title><p>Chapter {c}</p></title>" + "".join(
        f"<p>{text(c * 20 + n)}</p>" + (f'<p>Here is a note<a l:href="#n{c}" type="note">[{c}]</a> in <emphasis>italic words'
                                        f"</emphasis> of chapter {c}.</p>" if n == 3 else "") for n in range(12)) + "</section>"
        for c in range(1, 5))
    notes = "".join(f'<section id="n{c}"><title><p>{c}</p></title><p>The text of note number {c}.</p></section>' for c in range(1, 5))
    src = folder / "book.fb2"
    src.write_text('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" '
                   'xmlns:l="http://www.w3.org/1999/xlink"><description><title-info><book-title>Test Book</book-title><lang>en'
                   f'</lang></title-info></description><body>{chapters}</body><body name="notes">{notes}</body></FictionBook>',
                   encoding="utf-8")
    m.convert_file(src, folder / "book.pdf")
    return folder / "book.pdf"


def test_the_program_reads_its_own_pdf_files(book):
    root, warnings = m.fb2_source(book)
    found = paragraphs(root)
    wanted = [text(c * 20 + n) for c in range(1, 5) for n in range(12)]
    assert [p for p in wanted if p not in found] == []
    titles = ["".join(t.itertext()).strip() for t in root.iter("{*}title")]
    assert [f"Chapter {c}" for c in range(1, 5) if f"Chapter {c}" not in titles] == []
    assert len([a for a in root.iter("{*}a") if a.get("type") == "note"]) == 4
    assert "The text of note number 3." in " ".join(paragraphs(root, 1))
    assert "italic words" in ["".join(e.itertext()).strip() for e in root.iter("{*}emphasis")]
    assert root.find(".//{*}book-title").text == "Test Book"
    assert any("Page numbers" in w for w in warnings)


def test_every_result_format(book, tmp_path):
    assert m.formats_for(book) == tuple(f for f in m.ALL_FORMATS if f != "pdf")
    assert m.default_output(book).name == "book.fb2"
    for fmt in m.formats_for(book):
        out = tmp_path / f"out{m.ending(fmt)}"
        m.convert_file(book, out)
        assert out.stat().st_size > 1000


def test_a_pdf_alone_in_a_zip_archive(book, tmp_path):
    with zipfile.ZipFile(tmp_path / "b.zip", "w") as zf:
        zf.write(book, "inside/book.pdf")
    assert text(25) in paragraphs(m.fb2_source(tmp_path / "b.zip")[0])


def test_two_columns_are_read_one_after_the_other(tmp_path):
    left, right = text(1, 330).split(), text(2, 330).split()

    def draw(page):
        for x, words in ((60, left), (310, right)):
            page.setFont("Times-Roman", 10)
            line, y = "", 780
            for word in words + [None]:
                if word is None or page.stringWidth(f"{line} {word}", "Times-Roman", 10) > 225:
                    page.drawString(x, y, line)
                    line, y = "", y - 12
                line = f"{line} {word}".strip()
    found = paragraphs(m.fb2_source(drawn(tmp_path / "two.pdf", [draw]))[0])
    assert " ".join(left) in found and " ".join(right) in found


def test_words_divided_at_line_ends(tmp_path):
    def draw(page):
        page.setFont("Times-Roman", 11)
        for n, line in enumerate(["The government of the island changed the constitu-", "tion twice, and a well-known figure-",
                                  "of-eight dance was forgotten by everybody there."]):
            page.drawString(72, 700 - 13 * n, line)
    found = " ".join(paragraphs(m.fb2_source(drawn(tmp_path / "h.pdf", [draw]))[0]))
    assert "constitution twice" in found and "well-known figure-of-eight dance" in found


def test_refused_files_say_why(tmp_path):
    from PIL import Image
    (tmp_path / "text.pdf").write_text("no PDF at all")
    (tmp_path / "cut.pdf").write_bytes(b"%PDF-1.4\n1 0 obj\n<</Type/Cat")
    picture = tmp_path / "page.png"
    Image.new("RGB", (600, 850), (200, 210, 190)).save(picture)
    drawn(tmp_path / "scan.pdf", [lambda page: page.drawImage(str(picture), 0, 0, 595, 842)] * 2)
    drawn(tmp_path / "locked.pdf", [lambda page: page.drawString(72, 700, "secret")], encrypt=StandardEncryption("word", "owner"))
    for name, reason in (("text", "is not a PDF file"), ("cut", "not a valid PDF file or is damaged"),
                         ("scan", r"\(a scan\)"), ("locked", "protected with a password")):
        with pytest.raises(m.ConversionError, match=reason):
            m.fb2_source(tmp_path / f"{name}.pdf")


def test_a_file_marked_against_copying_gets_a_message(tmp_path):
    lock = StandardEncryption("", "owner", canCopy=0)
    src = drawn(tmp_path / "marked.pdf", [lambda page: page.drawString(72, 700, "Some readable words.")], encrypt=lock)
    root, warnings = m.fb2_source(src)
    assert "Some readable words." in paragraphs(root) and any("do not allow it to be copied" in w for w in warnings)


@pytest.mark.skipif(sys.platform == "darwin", reason="no memory limit there")
def test_a_file_that_fills_the_memory_stops_only_its_reader(tmp_path):
    again = b"/A Do " * 20
    form = b"<</Type/XObject/Subtype/Form/BBox[0 0 600 800]/Resources<</XObject<</A %d 0 R>>/Font<</F1 4 0 R>>>>/Length %d>>stream\n%s\nendstream"
    objects = [form % (7 + n, len(again), again) for n in range(9)]
    last = b"BT /F1 9 Tf 50 700 Td (deep) Tj ET"
    src = raw_pdf(tmp_path / "deep.pdf", again, b"/XObject<</A 6 0 R>>", objects + [form % (15, len(last), last)])
    with pytest.raises(m.ConversionError, match="too much memory"):
        m.fb2_source(src)


def test_too_many_pages(tmp_path, monkeypatch):
    import pdf_to_fb2
    monkeypatch.setattr(pdf_to_fb2, "MAX_PAGES", 2)
    src = drawn(tmp_path / "p.pdf", [lambda page: page.drawString(72, 700, "text")] * 3)
    with pytest.raises(pdf_to_fb2.DocumentError, match="3 pages"):
        pdf_to_fb2.PdfReader("p.pdf", src.read_bytes())


def test_cancel_ends_the_reader(tmp_path, monkeypatch):
    src = drawn(tmp_path / "p.pdf", [lambda page: page.drawString(72, 700, "text")])
    started = []
    monkeypatch.setattr(pdf_process, "command", lambda folder: started.append(folder) or [sys.executable, "-c", "import time; time.sleep(60)"])
    threading.Timer(0.5, fb2_cancel.REQUEST.set).start()
    begin = time.monotonic()
    try:
        with pytest.raises(fb2_cancel.Cancelled):
            m.fb2_source(src)
    finally:
        fb2_cancel.REQUEST.clear()
    assert time.monotonic() - begin < 20 and not started[0].exists()


def test_the_messages_have_russian_versions(monkeypatch):
    from pdf_to_fb2 import PdfReader
    reader = object.__new__(PdfReader)
    reader.__dict__.update(damaged=True, dropped=1, locked=True, contents=4, unread=[1, 2], unknown=0, scans=2, hidden=1, table_pictures=3,
                           formula_pictures=5, sideways=9, notes_messages=[7], unknown_signs=4, crowded=[3], many_links=[5, 5],
                           marked=0, marked_breaks=False, annots=SimpleNamespace(files=2, crowded=[6]))
    messages = reader.warnings()
    reader.unread, reader.unknown = [], 20
    messages += [w for w in reader.warnings() if "\ufffd" in w]
    reader.unknown = 0
    messages += [w for w in reader.warnings() if "\ufffd" in w]
    reader.marked = 1
    messages += [w for w in reader.warnings() if "these marks were used" in w]
    messages.append("On this computer, the memory used for reading this PDF file could not be limited.")
    assert len(messages) == 20
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    name = "C:\\books\\a.pdf "
    messages += [name + end for end in (
        "is not a PDF file.", "is not a valid PDF file or is damaged.", "is protected with a password, so it cannot be converted.",
        "is protected with a password, and the password given is not right.",
        "could not be read: it is damaged or needs too much memory.", "has 6000 pages, more than can be converted (5000).",
        "holds only pictures of its pages (a scan) and no text, so there is nothing to convert. Reading such pages needs text "
        "recognition (OCR), which Konvertum does not do.")]
    for message in messages:
        said = fb2_i18n.message(message)
        assert said != message and "\\1" not in said and "(?:" not in said, message
        assert len([c for c in said if "а" <= c.lower() <= "я"]) > 5


def protected(path, words="Some readable words.", password="word"):
    return drawn(path, [lambda page: page.drawString(72, 700, words)], encrypt=StandardEncryption(password, "owner"))


def asking(monkeypatch, *answers):
    """Answers the questions for a password one after the other. Returns the list of questions."""
    asked, left = [], list(answers)
    monkeypatch.setattr(pdf_process, "PASSWORDS",
                        pdf_process.Passwords(lambda name, wrong: asked.append((Path(name).name, wrong)) or left.pop(0)))
    return asked


def test_a_protected_file_is_opened_with_its_password(tmp_path, monkeypatch):
    src, other = protected(tmp_path / "a.pdf"), protected(tmp_path / "b.pdf")
    kept = []
    run = m.run_stoppable
    monkeypatch.setattr(m, "run_stoppable", lambda cmd, env, timeout: (run(cmd, env, timeout), kept.extend(
        path.read_bytes() for path in Path(cmd[-1]).iterdir() if path.suffix == ".json"))[0])
    asked = asking(monkeypatch, "wrong", "word")
    assert "Some readable words." in paragraphs(m.fb2_source(src)[0])
    assert asked == [("a.pdf", False), ("a.pdf", True)]
    m.fb2_source(src), m.fb2_source(other)  # known now, and tried for the next file
    assert len(asked) == 2
    assert kept and not any(b"word\"" in text for text in kept) and pdf_process.PASSWORD not in os.environ
    pdf_process.PASSWORDS.clear()
    with pytest.raises(IndexError):
        pdf_process.PASSWORDS.ask("a.pdf", False)


def test_wrong_passwords_are_limited(tmp_path, monkeypatch):
    src = protected(tmp_path / "a.pdf")
    asked = asking(monkeypatch, *["wrong"] * 10)
    with pytest.raises(m.ConversionError, match="the password given is not right"):
        m.fb2_source(src)
    assert len(asked) == pdf_process.MAX_TRIES
    asked = asking(monkeypatch, None)
    for _ in range(2):  # asked once
        with pytest.raises(m.ConversionError, match="is protected with a password, so it"):
            m.fb2_source(src)
    assert len(asked) == 1


def test_password_on_the_command_line(tmp_path, monkeypatch, capsys):
    src = protected(tmp_path / "a.pdf", password="gr\u00fcn")
    monkeypatch.setattr(pdf_process, "PASSWORDS", None)
    for password, works in (("gr\u00fcn", True), ("rot", False)):
        monkeypatch.setattr(sys, "argv", ["x", str(src), str(tmp_path / "a.txt"), "--pdf-password", password])
        if works:
            m.main()
            assert "Some readable words." in (tmp_path / "a.txt").read_text(encoding="utf-8")
        else:
            with pytest.raises(SystemExit, match="not right"):
                m.main()


def test_damage_that_loses_text_gets_a_message(book):
    from pdf_to_fb2 import DocumentError, PdfReader, damaged
    data = book.read_bytes()
    assert not damaged(data)
    streams = [found.end() for found in re.finditer(rb"\bstream\r?\n", data)]
    middle = streams[len(streams) // 3]
    changed = data[:middle + 200] + bytes(50) + data[middle + 250:]
    missing = re.sub(rb"/Contents (\d)", rb"/Contents 9\1", data, count=1)
    for broken in (changed, missing, data[:-300], data.replace(b"endstream", b"endstrexm")):
        assert damaged(broken)
    reader = PdfReader("a.pdf", changed)
    assert "The PDF file is damaged" in reader.read()[3][0]
    with pytest.raises(DocumentError):
        PdfReader("a.pdf", data[:len(data) // 3])


def test_looking_for_damage_is_quick_and_bounded(monkeypatch):
    import pdf_to_fb2
    start = time.monotonic()
    for piece in (b"/Kids [", b"/Font<<", b"1 1 ", b"stream\n", b"1 0 obj\nstream\nendstream\n", b"9" * 99 + b" "):
        pdf_to_fb2.damaged(piece * (4_000_000 // len(piece)) + b"%%EOF")
    bomb = b"1 0 obj <</Filter/FlateDecode>>stream\n" + zlib.compress(bytes(50_000_000)) + b"endstream\n"
    monkeypatch.setattr(pdf_to_fb2, "MAX_UNPACKED", 100_000_000)
    assert not pdf_to_fb2.damaged(bomb * 1000 + b"%%EOF")
    assert time.monotonic() - start < 20


def test_note_and_page_number_of_a_single_page(tmp_path):
    src = tmp_path / "a.md"
    src.write_text("# Lamp\n\nThe lamp was lit every evening at six, and the wind was loud.[^1] Then it was quiet.\n\n"
                   "[^1]: The wind is described in the second volume.\n", encoding="utf-8")
    m.convert_file(src, tmp_path / "a.pdf")
    m.convert_file(tmp_path / "a.pdf", tmp_path / "a.txt")
    text = (tmp_path / "a.txt").read_text(encoding="utf-8")
    assert "loud.[1] Then" in text and text.rstrip().endswith("[1] The wind is described in the second volume.")


def test_the_reader_watches_its_own_memory(tmp_path):
    assert pdf_process.used_memory() > 1_000_000
    code = ("import sys; sys.path.insert(0, sys.argv[1]); import pdf_process; pdf_process.MEMORY_LIMIT = 1000; "
            "import threading; pdf_process.watch_memory(sys.argv[2], 'big.pdf', threading.Event()); print('went on')")
    done = subprocess.run([sys.executable, "-c", code, str(Path(pdf_process.__file__).parent), str(tmp_path)],
                          capture_output=True, text=True, timeout=60)
    assert done.returncode == 1 and "went on" not in done.stdout
    assert "big.pdf needs too much memory" in json.loads((tmp_path / "result.json").read_text(encoding="utf-8"))["error"]


@pytest.mark.parametrize("limited", [False, True])
def test_a_watch_that_fails_later_is_reported_and_goes_on(tmp_path, limited):
    (tmp_path / "job.json").write_text(json.dumps({"name": "a.pdf", "parent": os.getpid()}), encoding="utf-8")
    code = ("import sys, time; sys.path.insert(0, sys.argv[1]); import pdf_process as p; seen = []\n"
            "def used():\n    seen.append(1)\n    return None if len(seen) == 2 else 1\n"
            "def read(*_):\n    time.sleep(1.5)\n    return {'warnings': []}\n"
            f"p.used_memory, p.read, p.limit_memory = used, read, lambda: {limited}\n"
            "p.work(sys.argv[2]); print(len(seen))")
    done = subprocess.run([sys.executable, "-c", code, str(Path(pdf_process.__file__).parent), str(tmp_path)],
                          capture_output=True, text=True, timeout=60)
    assert int(done.stdout) > 3, done.stderr
    warnings = json.loads((tmp_path / "result.json").read_text(encoding="utf-8"))["warnings"]
    assert len(warnings) == (0 if limited else 1) and all("could not be limited" in w for w in warnings)


def alive(number):
    """True while the process with this number runs."""
    if sys.platform == "win32":
        found = subprocess.run(["tasklist", "/FI", f"PID eq {number}", "/NH", "/FO", "CSV"], capture_output=True, text=True)
        return f'"{number}"' in found.stdout
    state = Path(f"/proc/{number}/stat")
    if state.exists():
        return state.read_text().split()[2] != "Z"
    return subprocess.run(["ps", "-p", str(number)], capture_output=True).returncode == 0


def test_the_reader_ends_when_its_program_is_gone():
    code = ("import os, subprocess, sys\n"
            "inner = 'import sys, time; sys.path.insert(0, sys.argv[1]); import pdf_process; "
            "pdf_process.end_with(int(sys.argv[2])); time.sleep(60)'\n"
            "print(subprocess.Popen([sys.executable, '-c', inner, sys.argv[1], str(os.getpid())], "
            "stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL).pid)\n")
    program = subprocess.Popen([sys.executable, "-c", code, str(Path(pdf_process.__file__).parent)], stdout=subprocess.PIPE, text=True)
    reader = int(program.stdout.readline())
    program.wait(timeout=30)
    for _ in range(50):
        if not alive(reader):
            return
        time.sleep(0.2)
    if sys.platform != "win32":
        os.kill(reader, 9)
    raise AssertionError("the reader stayed behind")
