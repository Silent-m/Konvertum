"""Tests for the program's own RTF maker (fb2_rtf). Run with: python -m pytest"""
import base64
import io
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402
from test_fb2_to_docx import fb2, png  # noqa: E402

CHAPTERS = ('<section><title><p>Глава 1</p></title>'
            '<p>Первый абзац<a l:href="#n1" type="note">[1]</a>.</p></section>'
            "<section><title><p>Глава 2</p></title>"
            "<p>Второй {абзац} \\ с\u00a0пробелом 😀.</p></section>")
NOTE = "<section id=\"n1\"><title><p>1</p></title><p>Текст сноски.</p></section>"


def rtf(tmp_path, text, monkeypatch=None, **options):
    src = tmp_path / "book.fb2"
    src.write_text(text, encoding="utf-8")
    out = tmp_path / "book.rtf"
    report = []
    m.convert_file(src, out, report=report, options=m.Options(**options))
    data = out.read_bytes()
    assert data.isascii()
    return data.decode("ascii"), report


def balanced(data):
    depth = 0
    for match in re.finditer(r"\\[\\{}]|[{}]", data):
        token = match.group()
        if token == "{":
            depth += 1
        elif token == "}":
            depth -= 1
        assert depth >= 0
    return depth == 0


def test_rtf_is_made_without_libreoffice_by_default(tmp_path, monkeypatch):
    assert m.Options().rtf_maker == "builtin"
    with pytest.raises(ValueError):
        m.Options(rtf_maker="other")
    monkeypatch.setattr(m, "find_soffice", lambda: None)
    data, report = rtf(tmp_path, fb2(CHAPTERS, NOTE))
    assert data.startswith(r"{\rtf1\ansi") and balanced(data) and report == []
    assert r"\deflang1049" in data  # Russian, for spelling and hyphenation
    assert r"\hyphauto1" in data
    assert r"\u1043?\u1083?\u1072?\u1074?\u1072? 1" in data  # "Глава 1"


def test_rtf_special_characters(tmp_path):
    data, _ = rtf(tmp_path, fb2(CHAPTERS))
    assert r"\{\u1072?\u1073?\u1079?\u1072?\u1094?\}" in data  # "{абзац}"
    assert r" \\ \u1089?\~" in data  # backslash and non-breaking space
    assert r"\u-10179?\u-8704?" in data  # the emoji as two UTF-16 halves


def test_rtf_footnotes_and_contents(tmp_path):
    data, _ = rtf(tmp_path, fb2(CHAPTERS + CHAPTERS[CHAPTERS.index("<section><title><p>Глава 2"):], NOTE))
    assert data.count(r"{\footnote") == 1 and "[1]" not in data
    assert r"\u1058?\u1077?\u1082?\u1089?\u1090? \u1089?\u1085?\u1086?\u1089?\u1082?\u1080?" in data
    assert r'HYPERLINK \\l "_TocFb2_1"' in data and r"{\*\bkmkstart _TocFb2_1}" in data
    assert r'TOC \\o "1-3"' in data
    assert r"\outlinelevel0" in data and "heading 1;" in data
    data, _ = rtf(tmp_path, fb2(CHAPTERS, NOTE), footnotes=False, toc=False)
    # notes kept at the end: the note link leads to the note, and there is no table of contents
    assert r"{\footnote" not in data and r'HYPERLINK \\l "_Fb2Link_1"' in data and "_TocFb2" not in data


def test_rtf_pictures(tmp_path):
    from PIL import Image
    gif = io.BytesIO()
    Image.new("RGB", (8, 6), "red").save(gif, "GIF")
    jpeg = io.BytesIO()
    Image.new("RGB", (10, 4), "blue").save(jpeg, "JPEG")
    binaries = "".join(
        f'<binary id="{name}" content-type="image/x">{base64.b64encode(data).decode()}</binary>'
        for name, data in (("a.png", png(20, 10)), ("b.gif", gif.getvalue()), ("c.jpg", jpeg.getvalue())))
    body = ('<section><image l:href="#a.png"/><image l:href="#b.gif"/>'
            '<p>Строка <image l:href="#c.jpg"/> с рисунком.</p></section>')
    data, report = rtf(tmp_path, fb2(body, extra=binaries))
    assert data.count(r"\pngblip") == 2 and data.count(r"\jpegblip") == 1 and report == []
    assert r"\picw20\pich10" in data and r"\picw10\pich4" in data
    data, _ = rtf(tmp_path, fb2(body, extra=binaries), pictures=False)
    assert r"\pict" not in data


def test_rtf_joined_table_cells(tmp_path):
    table = ('<section><table><tr><th rowspan="2">Город</th><th colspan="2">Год</th></tr>'
             "<tr><td>1897</td><td>1926</td></tr><tr><td>Киев</td><td>1</td><td>2</td></tr></table></section>")
    data, _ = rtf(tmp_path, fb2(table))
    assert data.count(r"\row") == 3 and r"\clvmgf" in data and r"\clvmrg" in data
    first_row = re.search(r"\\trowd[^\n]*", data).group()
    assert first_row.count(r"\cellx") == 2  # the joined "Год" is one cell
    assert r"\clbrdrt\brdrs" in data  # the grid lines of Word's "Table Grid"


def test_rtf_settings(tmp_path):
    data, _ = rtf(tmp_path, fb2(CHAPTERS), font="Times New Roman", font_size=14, paper="a5", margins=1.5,
                  page_breaks=1)
    assert r"\froman\fcharset0\fprq2 Times New Roman;" in data
    assert "Calibri" not in data and r"\fs28" in data
    assert r"\paperw8391\paperh11906" in data and r"\margl850" in data
    assert r"\pagebb" in data


def test_rtf_with_libreoffice_chosen_but_missing(tmp_path, monkeypatch):
    import fb2_i18n
    monkeypatch.setattr(m, "find_soffice", lambda: None)
    src = tmp_path / "book.fb2"
    src.write_text(fb2(CHAPTERS), encoding="utf-8")
    with pytest.raises(m.ConversionError, match="--rtf-maker builtin") as error:
        m.convert_file(src, tmp_path / "book.rtf", options=m.Options(rtf_maker="libreoffice"))
    monkeypatch.setattr(fb2_i18n, "language", "ru")
    assert fb2_i18n.message(str(error.value)).endswith(
        "Кроме того, эта программа может создать файл RTF сама: --rtf-maker builtin (в интерфейсе: «Настройки»).")


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice is not installed")
def test_rtf_opens_in_libreoffice(tmp_path):
    data, _ = rtf(tmp_path, fb2(CHAPTERS, NOTE))
    profile = f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}"
    subprocess.run(["soffice", profile, "--headless", "--convert-to", "txt:Text (encoded):UTF8",
                    "--outdir", str(tmp_path), str(tmp_path / "book.rtf")],
                   check=True, capture_output=True, timeout=120)
    text = (tmp_path / "book.txt").read_text(encoding="utf-8-sig")
    assert "Глава 2" in text and "Второй {абзац} \\ с\u00a0пробелом 😀." in text
