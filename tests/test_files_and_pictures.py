"""Pictures of every kind, results that cannot be written, names made from a book's details, PDF fonts
and carelessly made EPUB books. Run with: python -m pytest"""
import base64
import errno
import io
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from test_fb2_to_docx import fb2, make_epub, png  # noqa: E402

PIL = pytest.importorskip("PIL")
from PIL import Image  # noqa: E402


def with_picture(data, name="pic.jpg", kind="image/jpeg", padding=True):
    code = base64.b64encode(data).decode()
    if not padding:
        code = code.rstrip("=")
    return fb2(f'<section><p>Text</p><image l:href="#{name}"/></section>',
               extra=f'<binary id="{name}" content-type="{kind}">{code}</binary>')


def jpeg(width, height, orientation=None):
    out = io.BytesIO()
    image = Image.new("RGB", (width, height), "white")
    exif = Image.Exif()
    if orientation:
        exif[0x0112] = orientation
    image.save(out, "JPEG", exif=exif.tobytes())
    return out.getvalue()


# ---------- pictures ----------
def test_pictures_are_opened_only_as_the_kinds_books_use():
    eps = b"%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 10 10\nshowpage\n"
    with pytest.raises(Image.UnidentifiedImageError):
        m.open_image(eps)  # never handed to Ghostscript
    assert m.to_png_or_jpeg(eps)[0] is None
    with m.open_image(png(3, 2)) as image:
        assert image.format == "PNG"
    with m.open_image(jpeg(3, 2)) as image:
        assert image.format in ("JPEG", "MPO")


def test_picture_code_without_its_closing_signs_is_shown(tmp_path):
    data = png(5, 4)
    assert len(base64.b64encode(data).decode().rstrip("=")) % 4  # the code really lacks its "="
    src = tmp_path / "book.fb2"
    src.write_text(with_picture(data, "pic.png", "image/png", padding=False), encoding="utf-8")
    report = []
    out = m.convert_file(src, tmp_path / "book.docx", report=report)
    assert not report
    assert any(n.startswith("word/media/") for n in zipfile.ZipFile(out).namelist())


@pytest.mark.parametrize("fmt", ["docx", "pdf", "epub"])
def test_phone_photo_stands_upright(tmp_path, fmt):
    src = tmp_path / "book.fb2"
    src.write_text(with_picture(jpeg(40, 20, orientation=6)), encoding="utf-8")  # "turn right": really 20 x 40
    out = m.convert_file(src, tmp_path / f"book.{fmt}", options=m.Options())
    if fmt == "docx":
        shape = Document(out).inline_shapes[0]
        assert shape.height > shape.width
    elif fmt == "epub":
        with zipfile.ZipFile(out) as zf:
            name = next(n for n in zf.namelist() if n.endswith((".jpg", ".jpeg")))
            with Image.open(io.BytesIO(zf.read(name))) as image:
                assert image.size == (20, 40)
    else:
        assert out.stat().st_size > 0


def test_upright_photo_is_left_as_it_is():
    data = jpeg(40, 20, orientation=1)
    assert m.turned_upright(data) is None
    assert m.turned_upright(jpeg(40, 20)) is None


# ---------- results that cannot be written ----------
def test_result_open_in_word(tmp_path, monkeypatch):
    src = tmp_path / "book.fb2"
    src.write_text(fb2("<section><p>Hello</p></section>"), encoding="utf-8")
    out = tmp_path / "book.docx"
    out.write_bytes(b"an older result")

    def refused(a, b):
        raise PermissionError(13, "Permission denied")

    real_open = open

    def locked(path, mode="r", *args, **kwargs):
        if Path(path) == out and mode == "r+b":
            raise PermissionError(13, "Permission denied")
        return real_open(path, mode, *args, **kwargs)

    monkeypatch.setattr(m.os, "replace", refused)
    monkeypatch.setattr(m, "open", locked, raising=False)
    with pytest.raises(m.ConversionError, match=r"is open in another program \(for example Word\)\. Close it"):
        m.convert_file(src, out)
    assert out.read_bytes() == b"an older result"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.docx", "book.fb2"]


@pytest.mark.parametrize("exc, words", [
    (OSError(errno.ENOSPC, "No space left on device"), "the disk is full"),
    (OSError(errno.ENAMETOOLONG, "File name too long"), "too long"),
    (PermissionError(errno.EACCES, "Permission denied"), "access was refused"),
])
def test_file_problems_in_plain_words(exc, words):
    assert words in m.file_problem(exc)


def test_too_long_paths_that_windows_calls_missing():
    missing = OSError(errno.ENOENT, "The system cannot find the path specified")
    missing.winerror = 3  # what Windows often says instead of error 206
    assert "too long" in m.file_problem(missing, "x" * 260)
    assert "too long" not in m.file_problem(missing, "C:/short.docx")


def test_unreadable_files_of_a_folder_are_named(tmp_path, monkeypatch):
    for name in ("good.fb2", "bad.fb2"):
        (tmp_path / name).write_bytes(b"")
    (tmp_path / "closed").mkdir()
    lstat, scandir = m.os.lstat, m.os.scandir

    def no_lstat(path, **more):
        if str(path).endswith("bad.fb2"):
            raise OSError(errno.ENAMETOOLONG, "File name too long", str(path))
        return lstat(path, **more)

    def no_scandir(path):
        if str(path).endswith("closed"):
            raise PermissionError(errno.EACCES, "Permission denied", str(path))
        return scandir(path)
    inside = m.inside_folder
    monkeypatch.setattr(m, "inside_folder", lambda p, root: p.name != "bad.fb2" and inside(p, root))
    monkeypatch.setattr(m.os, "lstat", no_lstat)
    monkeypatch.setattr(m.os, "scandir", no_scandir)
    unread = []
    assert m.find_books([tmp_path], unread=unread) == [tmp_path / "good.fb2"]
    problems = {path.name: problem for path, problem in unread}
    assert "too long" in problems["bad.fb2"] and "access was refused" in problems["closed"]


def test_an_input_file_that_cannot_be_read_is_named(tmp_path):
    with pytest.raises(m.ConversionError, match="Cannot read .*gone.fb2: "):
        m.convert_file(tmp_path / "gone.fb2", tmp_path / "a.docx")


def test_file_problems_in_russian():
    import fb2_i18n
    old = fb2_i18n.language
    fb2_i18n.language = "ru"
    try:
        text = fb2_i18n.message(f"C:\\Книги\\a.docx could not be saved: {m.file_problem(OSError(errno.ENOSPC, 'x'))}")
        assert text == "Не удалось сохранить C:\\Книги\\a.docx: диск заполнен."
        assert fb2_i18n.message("Cannot read C:\\a.fb2: the disk is full.") == "Не удаётся прочитать C:\\a.fb2: диск заполнен."
        assert "Закройте его" in fb2_i18n.message(
            "C:\\a.docx is open in another program (for example Word). Close it there and convert again.")
    finally:
        fb2_i18n.language = old


# ---------- names from the book's details ----------
def test_slash_in_the_details_makes_no_folders():
    details = {"title": "Стихи / Poems", "authors": [{"first": "Анна", "last": "Петрова"}],
               "series": "Серия 1/2", "number": ""}
    assert m.name_from_pattern(r"{last} {first}\{title}", "x.fb2", details) == Path("Петрова Анна", "Стихи - Poems")
    assert m.name_from_pattern("{series}/{title}", "x.fb2", details) == Path("Серия 1-2", "Стихи - Poems")


@pytest.mark.parametrize("name", ["CONIN$", "conout$.txt", "COM¹", "lpt³.docx"])
def test_more_windows_device_names_are_made_safe(name):
    assert m.safe_part(name) == "_" + name


# ---------- PDF fonts ----------
def test_a_later_pdf_uses_its_own_font(tmp_path):
    fb2_pdf = pytest.importorskip("fb2_pdf")
    families = [f for f in ("liberation mono", "carlito", "liberation serif", "dejavu sans", "arial", "courier new")
                if f in fb2_pdf.font_index()]
    if len(families) < 2:
        pytest.skip("needs two fonts on this computer")
    src = tmp_path / "book.fb2"
    src.write_text(fb2("<section><p>Hello</p></section>", lang="en"), encoding="utf-8")
    from reportlab.pdfbase import pdfmetrics
    used = []
    for family in families[:2]:
        m.convert_file(src, tmp_path / f"{family}.pdf", options=m.Options(font=family))
        used.append(pdfmetrics.getFont("FbBody").face.filename)
    assert used[0] != used[1]


# ---------- carelessly made EPUB books ----------
def test_epub_whose_list_differs_from_its_files_in_capital_letters(tmp_path):
    src = make_epub(tmp_path / "book.epub", [("Chapter1.xhtml", "One", "<p>First page.</p>")])
    fixed = tmp_path / "careless.epub"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(fixed, "w") as zout:
        for info in zin.infolist():
            name = info.filename
            if name == "OEBPS/Chapter1.xhtml":
                name = "OEBPS\\chapter1.xhtml"  # small letters, and a Windows "\" between folders
            zout.writestr(name, zin.read(info.filename))
    out = m.convert_file(fixed, tmp_path / "careless.fb2")
    assert "First page." in " ".join(m.load_book(out).itertext())


def test_newer_kindle_book_is_named(tmp_path):
    src = tmp_path / "book.azw"
    src.write_bytes(b"CONT" + bytes(200))
    with pytest.raises(m.ConversionError, match=r"newer Kindle book \(KFX\)"):
        m.convert_file(src, tmp_path / "book.fb2")
