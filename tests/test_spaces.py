"""Spaces in the text: runs of ordinary spaces become one when a book or document is read, and, if chosen in
Settings, the spaces before commas or before all of , . ; : ! ? go (in French text the space before ; : ! ? stays).
Non-breaking spaces, program code and verse indents stay."""
import re
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import fb2_to_docx as m  # noqa: E402

FB2 = ('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
       '<description><title-info><book-title>Spaces</book-title><lang>en</lang></title-info></description>'
       '<body><section><title><p>Chapter  one </p></title>{}</section></body></FictionBook>')


def tidied(xml, punctuation="keep"):
    root = etree.fromstring("<body>" + xml + "</body>")
    m.tidy_spaces(root, punctuation=punctuation)
    return etree.tostring(root, encoding="unicode")[6:-7]


def book_texts(xml, lang, punctuation="all"):
    root = etree.fromstring(FB2.replace("<lang>en</lang>", f"<lang>{lang}</lang>").format(xml).encode())
    m.tidy_spaces(root, punctuation=punctuation)
    return ["".join(p.itertext()) for p in root.iter("{*}p")][1:]


@pytest.mark.parametrize("given, wanted", [
    ("<p>Two  spaces and   three, end.  </p>", "<p>Two spaces and three, end.</p>"),
    ("<p>x <strong> bold </strong> y</p>", "<p>x <strong>bold </strong>y</p>"),
    ("<p> <emphasis> a </emphasis> </p>", "<p><emphasis>a</emphasis></p>"),
    ("<p>tab\there\nand a line</p>", "<p>tab here and a line</p>"),
    ("<p>x<strong>b</strong>y</p>", "<p>x<strong>b</strong>y</p>"),  # nothing is put between words
    ("<p>A\u00a0\u00a0B  \u2003 C</p>", "<p>A\u00a0\u00a0B \u2003 C</p>"),  # special spaces stay
    ("<p>x <code>  a   b </code>  y</p>", "<p>x <code>  a   b </code> y</p>"),
    ("<p>a <image/> b</p>", "<p>a <image/> b</p>"),
    ("<v>   set in  line </v>", "<v>   set in line</v>"),  # the indent of a line of verse is meant
    ("<v>\n  Line <emphasis>x</emphasis> \n</v>", "<v>Line <emphasis>x</emphasis></v>"),
    ("<p>Hello , world !</p>", "<p>Hello , world !</p>"),  # punctuation only with the setting
])
def test_runs_of_spaces_become_one(given, wanted):
    assert tidied(given) == wanted


@pytest.mark.parametrize("given, wanted", [
    ("<p>Hello , world</p>", "<p>Hello, world</p>"),
    ("<p>one  ,  two , three ,</p>", "<p>one, two, three,</p>"),
    ("<p>(yes) , «да» , “so” ,</p>", "<p>(yes), «да», “so”,</p>"),
    ("<p><emphasis>word </emphasis>, next</p>", "<p><emphasis>word</emphasis>, next</p>"),
    ("<p>word <strong>, x</strong></p>", "<p>word<strong>, x</strong></p>"),
    ("<p>0 ,5 and a ,b and so ... , on</p>", "<p>0 ,5 and a ,b and so ... , on</p>"),  # may be meant
    ("<p>A\u00a0, b</p>", "<p>A\u00a0, b</p>"),
    ("<p>call <code>f(a , b)</code></p>", "<p>call <code>f(a , b)</code></p>"),
])
def test_the_space_before_a_comma_goes_when_chosen(given, wanted):
    assert tidied(given, "commas") == wanted
    other = given.replace(",", "!")
    assert tidied(other, "commas") == tidied(other)  # the other signs keep it


@pytest.mark.parametrize("given, wanted", [
    ("<p>Hello , world ! Is it ? Yes ; no : maybe . End .</p>", "<p>Hello, world! Is it? Yes; no: maybe. End.</p>"),
    ("<p>what ?! «yes» . “so” ; (no) :</p>", "<p>what?! «yes». “so”; (no):</p>"),
    ("<p>See .NET, 0 ,5, :) and so ... on</p>", "<p>See .NET, 0 ,5, :) and so ... on</p>"),  # not punctuation here
    ("<p>x <code>a ; b</code> and <emphasis>it </emphasis>!</p>", "<p>x <code>a ; b</code> and <emphasis>it</emphasis>!</p>"),
    ("<p>A\u00a0! b\u202f;</p>", "<p>A\u00a0! b\u202f;</p>"),  # non-breaking spaces are meant
])
def test_spaces_before_all_signs_go_when_chosen(given, wanted):
    assert tidied(given, "all") == wanted


def test_french_text_keeps_the_space_before_four_signs():
    assert book_texts("<p>Bonjour , monde ! Oui ; non : peut-être . Fin ?</p>", "fr") == [
        "Bonjour, monde ! Oui ; non : peut-être. Fin ?"]
    assert book_texts('<p>Hello , world !</p><p xml:lang="fr">Oui , vraiment ?</p>', "en") == [
        "Hello, world!", "Oui, vraiment ?"]
    assert book_texts("<p>Hello , world !</p><p>Je ne sais pas ce que vous dites ! Et alors ?</p>", "en") == [
        "Hello, world!", "Je ne sais pas ce que vous dites ! Et alors ?"]
    assert book_texts('<p xml:lang="en">Hello , world !</p>', "fr") == ["Hello, world!"]


def test_french_passages_in_a_russian_book():
    assert book_texts("<p>Он сказал : « Ну что ж , хорошо ! » Потом : Qu'est-ce que c'est ? Je ne sais pas ! "
                      "И ушёл .</p>", "ru") == [
        "Он сказал: « Ну что ж, хорошо! » Потом: Qu'est-ce que c'est ? Je ne sais pas ! И ушёл."]


def texts(path):
    return ["".join(p.itertext()) for p in etree.parse(str(path)).getroot().iter("{*}p")]


def word_file(tmp_path):
    doc = Document()
    doc.add_paragraph("Two  spaces and   three here.  ")
    p = doc.add_paragraph("x ")
    p.add_run(" bold ").bold = True
    p.add_run("  y , z .")
    path = tmp_path / "spaces.docx"
    doc.save(path)
    return path


@pytest.mark.parametrize("punctuation, wanted", [("keep", "x bold y , z ."), ("commas", "x bold y, z ."),
                                                  ("all", "x bold y, z.")])
def test_word_file_to_fb2(tmp_path, punctuation, wanted):
    out = tmp_path / "out.fb2"
    m.convert_file(word_file(tmp_path), out, options=m.Options(punctuation_spaces=punctuation))
    assert texts(out)[-2:] == ["Two spaces and three here.", wanted]


def test_web_page_to_fb2(tmp_path):
    src = tmp_path / "page.html"
    src.write_text("<html><body><p>x <b> bold </b> y  and <i> a word </i> , z.</p>"
                   "<pre>  kept   as   it is</pre></body></html>", encoding="utf-8")
    out = tmp_path / "out.fb2"
    m.convert_file(src, out)
    assert "x bold y and a word , z." in texts(out)
    m.convert_file(src, out, options=m.Options(punctuation_spaces="commas"))
    assert "x bold y and a word, z." in texts(out)


def test_fb2_book_to_other_formats(tmp_path):
    src = tmp_path / "book.fb2"
    src.write_text(FB2.format("<p>Two  spaces, and x <strong> bold </strong> y , z.  </p>"), encoding="utf-8")
    for ext in ("docx", "md", "txt", "html"):
        out = tmp_path / f"book.{ext}"
        m.convert_file(src, out, options=m.Options(punctuation_spaces="all"))
        if ext == "docx":
            xml = zipfile.ZipFile(out).read("word/document.xml").decode()
            text = "\n".join("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))
                             for p in re.findall(r"<w:p[ >].*?</w:p>", xml))
        else:
            text = re.sub(r"<[^>]+>", "", re.sub(r"(?s)<style.*?</style>", "", out.read_text(encoding="utf-8-sig")))
        assert re.search(r"Two spaces, and x \W*bold\W* y, z\.", text), ext
        assert not re.search(r"\S  +\S", text), ext


def test_the_setting_starts_with_keeping_them():
    assert m.Options().punctuation_spaces == "keep" and m.TIDYING.get() == ("keep", False)
    with pytest.raises(ValueError):
        m.Options(punctuation_spaces="some")


@pytest.mark.parametrize("given, wanted", [
    ("<p>( word ) and [ x ] and f( x ) .</p>", "<p>(word) and [x] and f(x).</p>"),
    ("<p>sad :( and ;( so ( see . )</p>", "<p>sad :( and ;( so (see.)</p>"),  # faces stay
])
def test_spaces_inside_brackets_go_with_the_last_choice(given, wanted):
    assert tidied(given, "all") == wanted
    assert tidied(given, "commas") == tidied(given)


def test_invisible_signs_and_joined_letters():
    assert tidied("<p>a\u200bb \ufeffc ﬁne ﬂow ﬀ ﬃ</p>") == "<p>ab c fine flow ff ffi</p>"
    kept = "<p>ไทย\u200bไทย 日本\u200b語 می\u200cخواهم क्\u200dष soft\u00adhyphen \u200fא</p>"
    assert tidied(kept) == kept  # what these scripts need, soft hyphens and direction marks stay
    assert tidied("<p><code>a\u200bﬁ</code></p>") == "<p><code>a\u200bﬁ</code></p>"


def _dashed(xml, lang):
    root = etree.fromstring(FB2.replace("<lang>en</lang>", f"<lang>{lang}</lang>").format(xml).encode())
    m.tidy_spaces(root, dashes=True)
    return [etree.tostring(p, encoding="unicode").split(">", 1)[1].rsplit("<", 1)[0] for p in root.iter("{*}p")][1:]


def test_hyphens_used_as_dashes():
    assert _dashed("<p>- Привет, - сказал он. - Да -- нет.</p><p>-- Ну что ж?</p>", "ru") == [
        "— Привет, — сказал он. — Да — нет.", "— Ну что ж?"]
    assert _dashed("<p>It was--as I said--late. So - it seems.</p>", "en") == ["It was—as I said—late. So — it seems."]
    assert _dashed("<p>Das ist - so.</p><p>- Ja!</p>", "de") == ["Das ist – so.", "– Ja!"]
    assert _dashed("<p><emphasis>word</emphasis> - <strong>next</strong>.</p>", "en") == [
        "<emphasis>word</emphasis> — <strong>next</strong>."]


def test_the_dash_the_book_uses_is_kept():
    # A Russian text with "–" keeps it, and its hyphens become "–" too.
    assert _dashed("<p>Это – правда.</p><p>- Да, - сказал он - конечно.</p>", "ru") == [
        "Это – правда.", "– Да, – сказал он – конечно."]
    # Most dashes decide, for the whole book.
    assert _dashed("<p>A – b – c.</p><p>D — e.</p><p>So - it.</p>", "de") == ["A – b – c.", "D — e.", "So – it."]
    assert _dashed("<p>A — b — c.</p><p>So - it.</p>", "de") == ["A — b — c.", "So — it."]
    # Ranges of figures are not dashes between words.
    assert _dashed("<p>1990–2000, 5–7.</p><p>So - it.</p>", "ru") == ["1990–2000, 5–7.", "So — it."]


def test_hyphens_that_stay():
    text = ("<p>5 - 3 = 2, 1990 - 2000, -5, ls --all, a well-known x-ray, <code>a - b -- c</code>.</p>"
            "<p>- milk</p><p>- 5 items</p><p>See https://a.org/x--y and <a>www.b-c.org/new--old</a> - ok.</p>")
    assert _dashed(text, "en") == ["5 - 3 = 2, 1990 - 2000, -5, ls --all, a well-known x-ray, "
                                   "<code>a - b -- c</code>.", "- milk", "- 5 items",
                                   "See https://a.org/x--y and <a>www.b-c.org/new--old</a> — ok."]
    root = etree.fromstring(FB2.format("<table><tr><td>a - b.</td></tr></table>").encode())
    m.tidy_spaces(root, dashes=True)
    assert "".join(root.find(".//{*}td").itertext()) == "a - b."


def test_dashes_start_off_and_follow_the_setting(tmp_path):
    src = tmp_path / "a.txt"
    src.write_text("Title\n\n- Hello , he said - yes.\n", encoding="utf-8")
    out = tmp_path / "a.fb2"
    m.convert_file(src, out)
    assert "- Hello , he said - yes." in texts(out)
    m.convert_file(src, out, options=m.Options(dashes=True, punctuation_spaces="all"))
    assert "— Hello, he said — yes." in texts(out)
