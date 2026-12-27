"""The small reading marks over Japanese and Chinese words (ruby, furigana, pinyin) stay over their words in results that
can show them, and follow the word in brackets in the others. Nothing is lost or written twice."""
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree
from lxml import html as lxml_html

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent))
import book_extras as extras  # noqa: E402
import fb2_to_docx as m  # noqa: E402
from epub_to_fb2 import words_with_readings  # noqa: E402

PAGE = """<html lang="ja"><head><meta charset="utf-8"><title>試験</title></head><body>
<h1><ruby>第一章<rt>だいいっしょう</rt></ruby> 始まり</h1>
<p>これは<ruby>漢<rt>かん</rt>字<rt>じ</rt></ruby>と<ruby><rb>東</rb><rb>京</rb><rp>(</rp><rt>とう</rt><rt>きょう</rt><rp>)</rp></ruby>の
<b><ruby><rb>吾輩</rb><rp>（</rp><rt>わがはい</rt><rp>）</rp></ruby></b>は<ruby>猫<rt>ねこ</rt></ruby>である。</p>
<p>An <ruby>English<rt>eigo</rt></ruby> word, <ruby>中<rt>zhōng</rt>国<rt>guó</rt></ruby>。</p>
<table><tr><td><ruby>表<rt>ひょう</rt></ruby></td><td>普通</td></tr></table></body></html>"""
MARKS = [("第一章", "だいいっしょう"), ("漢", "かん"), ("字", "じ"), ("東", "とう"), ("京", "きょう"), ("吾輩", "わがはい"),
         ("猫", "ねこ"), ("English", "eigo"), ("中", "zhōng"), ("国", "guó"), ("表", "ひょう")]
IN_BRACKETS = ["第一章（だいいっしょう） 始まり", "これは漢字（かんじ）と東京（とうきょう）の", "吾輩（わがはい）", "猫（ねこ）である。",
               "An English (eigo) word, 中国（zhōng guó）。", "表（ひょう）"]


def read(src, result="docx"):
    with extras.using(result):
        return m.fb2_source(src)[0]


def marks(root):
    return [("".join(el.itertext()), el.get("reading")) for el in root.iter(extras.RUBY)]


@pytest.fixture
def page(tmp_path):
    src = tmp_path / "page.html"
    src.write_text(PAGE, encoding="utf-8")
    return src


@pytest.mark.parametrize("result", ["docx", "odt", "epub", "kepub.epub", "azw3"])
def test_marks_stay_over_their_words(page, tmp_path, result):
    out = tmp_path / f"out.{result}"
    m.convert_file(page, out)
    root = read(out)
    assert marks(root) == MARKS
    text = "".join("".join(body.itertext()) for body in root.iter("{*}body"))
    assert "これは漢字と東京の" in text and "かん" not in text  # a search finds the word


@pytest.mark.parametrize("result", ["fb2", "txt", "md", "rtf"])
def test_marks_in_brackets(page, tmp_path, result):
    out = tmp_path / f"out.{result}"
    m.convert_file(page, out)
    if result in ("fb2", "rtf"):
        text = "".join(m.fb2_source(out)[0].itertext()) if result == "rtf" else "".join(etree.parse(str(out)).getroot().itertext())
    else:
        text = out.read_text(encoding="utf-8")
    text = text.replace("**", "")
    for part in IN_BRACKETS:
        assert part in text
    assert text.count("わがはい") == 1


def test_web_page_and_epub_have_brackets_for_old_programs(page, tmp_path):
    epub = tmp_path / "a.epub"
    m.convert_file(page, epub)
    m.convert_file(epub, tmp_path / "a.html")
    text = (tmp_path / "a.html").read_text(encoding="utf-8")
    assert "<ruby>猫<rp>（</rp><rt>ねこ</rt><rp>）</rp></ruby>" in text
    assert re.search("<b>|<strong>", text) and "<title>試験</title>" in text


def test_word_file(page, tmp_path):
    out = tmp_path / "a.docx"
    m.convert_file(page, out)
    body = Document(out).element.body
    ruby = [el for el in body.iter("{*}ruby")]
    assert len(ruby) == len(MARKS)
    assert [el.tag.rsplit("}", 1)[1] for el in ruby[0]] == ["rubyPr", "rt", "rubyBase"]  # as the schema orders them
    values = {el.tag.rsplit("}", 1)[1]: next(iter(el.attrib.values())) for el in ruby[1][0]}
    assert int(values["hpsBaseText"]) == 2 * int(values["hps"]) == 22 and values["lid"] == "ja-JP"
    assert int(next(iter(ruby[0].find(".//{*}hpsBaseText").attrib.values()))) > 22  # the heading is larger


def test_pdf_file(page, tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    out = tmp_path / "a.pdf"
    m.convert_file(page, out)
    with pdfium.PdfDocument(out) as pdf:
        page = pdf[0].get_textpage()
        text = "".join(page.get_text_range().split())
        if "漢" not in text:
            pytest.skip("no Japanese font on this computer")
        assert "これは漢字と東京の吾輩は猫である。" in text.replace("\ufffe", "")
        assert "AnEnglishword," in text and "An English word," in page.get_text_range()
        for _, reading in MARKS:
            assert text.count(reading) >= 1

        def middle(sign):
            left, bottom, right, top = page.get_charbox(page.search(sign).get_next()[0])
            return (left + right) / 2, bottom, top
        word, mark = middle("猫"), middle("こ")
        mark = page.get_charbox(page.search("ねこ").get_next()[0])
        assert mark[1] > word[1] + 5 and abs((mark[0] + mark[2]) / 2 - word[0]) < 8


def test_long_paragraph_in_a_pdf_keeps_every_mark(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    src = tmp_path / "a.html"
    words = "".join(f"<ruby>漢字<rt>かんじ</rt></ruby>の{n}、「文」。" for n in range(1500))
    src.write_text(f'<html lang="ja"><meta charset="utf-8"><h1>章</h1><p>{words}</p></html>', encoding="utf-8")
    m.convert_file(src, tmp_path / "a.pdf")
    with pdfium.PdfDocument(tmp_path / "a.pdf") as pdf:
        lines = "\n".join(page.get_textpage().get_text_range() for page in pdf).replace("\r", "").split("\n")
    text = "".join("".join(lines).split())
    if "漢" not in text:
        pytest.skip("no Japanese font on this computer")
    assert text.count("漢字") == 1500
    assert sum(text.count(sign) for sign in "かんじ") == 4500
    assert not [line for line in lines if line[:1] in "、。」" and line] and not [line for line in lines if line.endswith("「")]


def test_a_word_longer_than_the_line(tmp_path):
    pdfium = pytest.importorskip("pypdfium2")
    src = tmp_path / "a.html"
    src.write_text('<html lang="ja"><meta charset="utf-8"><h1>章</h1><p>前<ruby>' + "漢字" * 200 + "<rt>よみ</rt></ruby>後"
                   "<ruby>字<rt>" + "nagai yomi " * 40 + "</rt></ruby></p></html>", encoding="utf-8")
    m.convert_file(src, tmp_path / "a.pdf")
    with pdfium.PdfDocument(tmp_path / "a.pdf") as pdf:
        text = "".join("".join(page.get_textpage().get_text_range() for page in pdf).split())
        if "漢" not in text:
            pytest.skip("no Japanese font on this computer")
        assert text.count("漢") == 200 and text.count("よ") == text.count("み") == 1 and text.count("yomi") == 40


def test_marks_in_a_note(tmp_path):
    src = tmp_path / "a.md"
    src.write_text("# 章\n\n本文[^1]です。\n\n[^1]: <ruby>註<rt>ちゅう</rt></ruby>の文。\n", encoding="utf-8")
    for result in ("docx", "epub", "odt"):
        m.convert_file(src, tmp_path / f"a.{result}")
        assert marks(read(tmp_path / f"a.{result}")) == [("註", "ちゅう")]
    m.convert_file(src, tmp_path / "a.pdf")


@pytest.mark.parametrize("source, found", [
    ("漢<rt>かん</rt>字<rt>じ</rt>", [("漢", "かん"), ("字", "じ")]),
    ("漢<rp>(<rt>かん<rp>)", [("漢", "かん")]),
    ("\n 漢字\n <rt>\nかんじ\n</rt>\n", [("漢字", "かんじ")]),
    ("<rb>漢</rb><rb>字</rb><rt>かん</rt><rt>じ</rt>", [("漢", "かん"), ("字", "じ")]),
    ("<rb>漢</rb><rb>字</rb><rt>かんじ</rt>", [("漢字", "かんじ")]),
    ("<rbc><rb>漢</rb><rb>字</rb></rbc><rtc><rt>かん</rt><rt>じ</rt></rtc><rtc><rt>han</rt><rt>zi</rt></rtc>",
     [("漢", "かん han"), ("字", "じ zi")]),
    ("私<rt>わたし</rt>は<rt></rt>学生<rt>がくせい</rt>", [("私", "わたし"), ("は", ""), ("学生", "がくせい")]),
    ("<span>漢<rt>かん</rt></span>字", [("漢", "かん"), ("字", "")]),
    ("漢<b>字</b><rt>かんじ</rt>", [("漢字", "かんじ")]),
    ("<rt>よみ</rt>", [("", "よみ")]),
])
def test_ways_to_write_a_mark_in_a_page(source, found):
    ruby = lxml_html.fromstring(f"<ruby>{source}</ruby>")
    assert [("".join(p if isinstance(p, str) else p.text_content() for p in parts), reading)
            for parts, reading in words_with_readings(ruby)] == found


def test_a_link_a_picture_and_dots(tmp_path):
    src = tmp_path / "a.html"
    src.write_text('<html lang="ja"><meta charset="utf-8"><h1>章</h1><p><ruby><a href="https://example.com/">辞書</a><rt>じしょ</rt></ruby>を'
                   '<ruby><img src="missing.png"><rt>こお</rt></ruby>ろぎ、<ruby>強調<rt>・・</rt></ruby>。</p></html>', encoding="utf-8")
    root = read(src)
    assert marks(root) == [("辞書", "じしょ"), ("強調", "・・")]
    assert next(root.iter(extras.RUBY)).getparent().tag.endswith("}a")
    text = "".join(root.find("{*}body").itertext())
    assert "こお" in text
    plain = m.fb2_source(src)[0]
    assert "・・" not in "".join(plain.itertext()) and "強調" in [el.text for el in plain.iter("{*}emphasis")]


TEXT = "題名\n作者 太郎\n\n吾輩《わがはい》は猫《ねこ》である。\n\n一番｜獰悪《どうあく》な※［＃「虫＋車」］《こお》ろぎとABC《エービーシー》。\n猫《ねこ》。\n"


def test_text_file(tmp_path):
    src = tmp_path / "t.txt"
    src.write_text(TEXT, encoding="utf-8")
    root = read(src)
    assert marks(root) == [("吾輩", "わがはい"), ("猫", "ねこ"), ("獰悪", "どうあく"), ("※［＃「虫＋車」］", "こお"),
                           ("ABC", "エービーシー"), ("猫", "ねこ")]
    text = "".join(root.find("{*}body").itertext())
    assert "一番獰悪な" in text and "《" not in text and "｜" not in text


def test_two_marks_that_follow_one_another_in_a_text_file(tmp_path):
    src = tmp_path / "t.txt"
    src.write_text("東《ひがし》京《きょう》へ行《い》く。\n", encoding="utf-8")
    assert marks(read(src)) == [("東", "ひがし"), ("京", "きょう"), ("行", "い")]
    assert "東京（ひがしきょう）へ行（い）く。" in "".join(m.fb2_source(src)[0].itertext())


def with_marks(root):
    """The paragraphs of the book with each reading after its word, as in a text file."""
    def text(el):
        inside = (el.text or "") + "".join(text(child) + (child.tail or "") for child in el)
        return f"{inside}《{el.get('reading')}》" if el.tag == extras.RUBY else inside
    return [text(p).replace("　", "") for section in root.find("{*}body").iter("{*}section")
            for p in section.iterfind(".//{*}p")]


def test_text_file_in_which_the_same_words_come_again(tmp_path):
    """The title is not in the text of the book, and the same line has one reading here and another there."""
    src = tmp_path / "t.txt"
    several = ["猫《ねこ》が来た。", "その猫《ねこ》が来た。", "その猫《ビョウ》が来た。", "猫《ねこ》が来た。", "生《なま》", "生《き》"] * 5
    src.write_text("猫《ねこ》が来た\n\n\n" + "\n\n".join(several) + "\n", encoding="utf-8")
    assert with_marks(read(src)) == several


def test_text_file_with_notes_that_follow_one_another_closely(tmp_path):
    src = tmp_path / "t.txt"
    several = [f"猫《{'ねこ' if n % 3 else 'ビョウ'}》の[1]" for n in range(400)]
    src.write_text("題名\n\n\n" + "\n\n".join(several) + "\n\n\nNotes\n\n[1] 猫《ねこ》\n", encoding="utf-8")
    assert [line.split("》")[0] for line in with_marks(read(src))[:400]] == [line.split("》")[0] for line in several]


def test_random_text_files_keep_every_mark(tmp_path):
    import random
    rng = random.Random(34)
    src = tmp_path / "t.txt"
    words = ["猫《ねこ》", "猫《ビョウ》", "東京《とうきょう》", "生《なま》", "生《き》"]
    others = ["の", "は、", "が来た。", "と言った。", "へ", "いいえ、", "その"]
    for _ in range(150):
        phrases = ["".join(rng.choices(others, k=rng.randint(1, 4))) + rng.choice(words) + "".join(
            rng.choices(others, k=rng.randint(1, 4))) for _ in range(3)]
        several = ["".join(rng.choices(phrases, k=rng.randint(1, 3))) for _ in range(rng.randint(5, 25))]
        head = rng.choice(["猫《ねこ》\n\n\n", "吾輩《わがはい》は猫《ねこ》である\n夏目《なつめ》漱石\n\n\n",
                           "Title: 猫\nAuthor: 東京\nLanguage: Japanese\n\n\n"])
        src.write_text(head + "\n\n".join(several) + "\n", encoding="utf-8")
        assert with_marks(read(src)) == several


@pytest.mark.parametrize("source, found", [
    ("<ruby><b>漢</b><i>字</i><rt>かん<b>じ</b></rt></ruby>", [("漢字", "かんじ")]),
    ("<ruby><b>漢<rt>かん</rt></b><i>字<rt>じ</rt></i></ruby>", [("漢", "かん"), ("字", "じ")]),
    ("<span><ruby><span>漢</span>字<rp>(</rp><rt><span>かん</span>じ</rt><rp>)</rp></ruby></span>", [("漢字", "かんじ")]),
])
def test_marks_over_words_in_several_formats(tmp_path, source, found):
    src = tmp_path / "page.html"
    src.write_text(f"<html><head><meta charset='utf-8'></head><body><p>前{source}後</p></body></html>", encoding="utf-8")
    root = read(src)
    assert marks(root) == found and "前漢字後" in "".join(root.itertext())


FIELD = 'EQ \\* jc2 \\* "Font:MS Mincho" \\* hps10 \\o\\ad(\\s\\up 9(かんじ),漢字)'


def test_field_of_older_word_files(tmp_path):
    assert extras.reading_field(FIELD) == ("漢字", "かんじ")
    assert extras.reading_field(r"EQ \o(\s\up 5(a),\s\do 3(b))") is None
    assert extras.reading_field(r"EQ \f(1,2)") is None
    doc = Document()
    par = doc.add_paragraph("前")
    w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    for part in ('<w:fldChar w:fldCharType="begin"/>', f"<w:instrText>{FIELD}</w:instrText>", '<w:fldChar w:fldCharType="separate"/>',
                 "<w:t>漢字</w:t>", '<w:fldChar w:fldCharType="end"/>', "<w:t>後</w:t>"):
        par._p.append(etree.fromstring(f"<w:r {w}>{part}</w:r>"))
    doc.save(tmp_path / "a.docx")
    root = read(tmp_path / "a.docx")
    assert marks(root) == [("漢字", "かんじ")] and "前漢字後" in "".join(root.itertext())


@pytest.mark.parametrize("result", ["", "漢字"])
def test_field_of_an_rtf_file(tmp_path, result):
    def code(text):
        return "".join(c if ord(c) < 128 else f"\\u{ord(c) if ord(c) < 32768 else ord(c) - 65536}?" for c in text)
    field = code(FIELD.replace("\\", "\\\\"))
    src = tmp_path / "a.rtf"
    src.write_text(r"{\rtf1\ansi " + code("前") + r"{\field{\*\fldinst {" + field + r"}}{\fldrslt {" + code(result) + "}}}"
                   + code("後") + r"\par}", encoding="ascii")
    root = read(src)
    assert marks(root) == [("漢字", "かんじ")] and "前漢字後" in "".join(root.itertext())
    assert "前漢字（かんじ）後" in "".join(m.fb2_source(src)[0].itertext())


def test_epub_with_a_mark_in_a_heading_has_plain_contents(page, tmp_path):
    out = tmp_path / "a.epub"
    m.convert_file(page, out)
    with zipfile.ZipFile(out) as z:
        nav = next(z.read(n).decode("utf-8") for n in z.namelist() if "nav" in n)
    assert "第一章 始まり" in nav and "<ruby" not in nav


def test_a_book_without_marks_is_read_as_before(tmp_path):
    src = tmp_path / "t.txt"
    line = "他读了《红楼梦》、《三国演义》和《西游记》。"
    src.write_text(line + "\n", encoding="utf-8")
    root = read(src)
    assert marks(root) == [] and line in "".join(root.itertext())


@pytest.mark.parametrize("body, wanted", [
    ("<p>one <rt>two three</p><p>four</p>", ["one", "two three", "four"]),  # outside a word
    ("<ruby>漢<rt>かん<p>two</p><p>three</p>", ["漢", "かん", "two", "three"]),  # never closed
    ("<p><ruby>漢<rp>two three</rp><rt>かん</rt></ruby> four</p>", ["漢", "two three", "かん", "four"]),  # no bracket
    ("<ul>one <ruby>two<rt>three</rt></ruby><li>four</li></ul>", ["one", "two", "three", "four"]),  # in no item
    ("<p><ruby><ruby>漢<rt>two</rt></ruby><rt>three</rt></ruby> four</p>", ["漢", "two", "three", "four"]),
    ("<p><ruby>漢<rt>" + "long text " * 50 + "end</p><p>four</p>", ["漢", "long text", "end", "four"]),
])
def test_false_reading_marks_hide_no_text(tmp_path, body, wanted):
    src = tmp_path / "page.html"
    src.write_text(f"<html><head><meta charset='utf-8'></head><body>{body}</body></html>", encoding="utf-8")
    m.convert_file(src, tmp_path / "page.txt")
    text = (tmp_path / "page.txt").read_text(encoding="utf-8")
    places = [text.index(part) for part in wanted]
    assert places == sorted(places)


def test_random_pages_with_reading_marks_lose_no_text(tmp_path):
    import random
    rng = random.Random(33)
    src = tmp_path / "page.html"
    for _ in range(150):
        parts, opened, count = [], [], 0
        for _ in range(rng.randint(5, 40)):
            if rng.random() < 0.6 or not opened:
                opened.append(rng.choice(["ruby", "rt", "rp", "rb", "rtc", "ruby", "rt", "p", "div", "b", "table", "td", "li"]))
                parts.append(f"<{opened[-1]}>")
            else:
                parts.append(f"</{opened.pop(rng.randrange(len(opened)))}>")
            count += 1
            parts.append(f" w{count}q ")
        src.write_text("<html><body><p>first</p>" + "".join(parts) + "</body></html>", encoding="utf-8")
        text = " ".join(m.fb2_source(src)[0].itertext())
        assert [n for n in range(1, count + 1) if f"w{n}q" not in text] == [], "".join(parts)


def test_a_word_part_that_was_not_closed_keeps_its_reading(tmp_path):
    src = tmp_path / "page.html"
    src.write_text("<html><head><meta charset='utf-8'></head><body><p>前<ruby><rb>漢<rt>かん</ruby>後</body></html>", encoding="utf-8")
    assert "前漢（かん）後" in "".join(m.fb2_source(src)[0].itertext())
