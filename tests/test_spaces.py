"""Spaces in the text: runs of ordinary spaces become one when a book or document is read, and, if chosen in
Settings, the spaces before commas or before all of , . ; : ! ? go (in French text the space before ; : ! ? stays).
Non-breaking spaces, program code and verse indents stay."""
import re
import sys
import time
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
    ("<v>   set in  line </v>", "<v>\u00a0\u00a0\u00a0set in line</v>"),  # the indent of a line of verse is meant
    ("<v>  <emphasis>set</emphasis> in</v>", "<v>\u00a0\u00a0<emphasis>set</emphasis> in</v>"),
    ("<v>\tset in</v>", "<v>\u00a0\u00a0\u00a0\u00a0set in</v>"),
    ("<v> Line</v>", "<v>Line</v>"),  # one space is a slip of the hand
    ("<v>    </v>", "<v></v>"),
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
    ("<p>0 ,5 and a ,b and so ... , on</p>", "<p>0 ,5 and a, b and so ... , on</p>"),  # may be meant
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
    ("<p>Really (yes ?) [no !]</p>", "<p>Really (yes?) [no!]</p>"),
    ("<p>At 12 : 30, 3 : 1 ; see : 5</p>", "<p>At 12 : 30, 3 : 1; see: 5</p>"),  # times and scores
    ("<p>A\u00a0! b\u202f;</p>", "<p>A\u00a0! b\u202f;</p>"),  # non-breaking spaces are meant
])
def test_spaces_before_all_signs_go_when_chosen(given, wanted):
    assert tidied(given, "all") == wanted


def test_french_text_gets_non_breaking_spaces_before_four_signs():
    assert book_texts("<p>Bonjour , monde ! Oui ; non : peut-être . Fin ?</p>", "fr") == [
        "Bonjour, monde\u00a0! Oui\u00a0; non\u00a0: peut-être. Fin\u00a0?"]
    assert book_texts('<p>Hello , world !</p><p xml:lang="fr">Oui , vraiment ?</p>', "en") == [
        "Hello, world!", "Oui, vraiment\u00a0?"]
    assert book_texts("<p>Hello , world !</p><p>Je ne sais pas ce que vous dites ! Et alors ?</p>", "en") == [
        "Hello, world!", "Je ne sais pas ce que vous dites\u00a0! Et alors\u00a0?"]
    assert book_texts('<p xml:lang="en">Hello , world !</p>', "fr") == ["Hello, world!"]


def test_french_passages_in_a_russian_book():
    assert book_texts("<p>Он сказал : « Ну что ж , хорошо ! » Потом : Qu'est-ce que c'est ? Je ne sais pas ! "
                      "И ушёл .</p>", "ru") == [
        "Он сказал: «Ну что ж, хорошо!» Потом: Qu'est-ce que c'est\u00a0? Je ne sais pas\u00a0! И ушёл."]
    assert book_texts("<p>Он сказал : « Je ne sais pas ce que vous dites ! » И ушёл .</p>", "ru") == [
        "Он сказал: «\u00a0Je ne sais pas ce que vous dites\u00a0!\u00a0» И ушёл."]


@pytest.mark.parametrize("lang, given, wanted", [
    ("ru", "Он сказал : « Привет ! » и « Пока », « Bonjour ».", "Он сказал: «Привет!» и «Пока», «Bonjour»."),
    ("ru", "„ Да “ и “ нет ”, ‹ так ›", "„Да“ и “нет”, ‹так›"),
    ("pl", "„ Tak ” i „ Nie ”", "„Tak” i „Nie”"),
    ("de", "„ Ja ! “, ‚ Nein ‘ und „ Er sagte ‚ Halt ‘ “ .", "„Ja!“, ‚Nein‘ und „Er sagte ‚Halt‘“."),
    ("en", "“ Yes , ” he said . “ It ’s ‘ so ’ ”", "“Yes,” he said. “It ’s ‘so’”"),
    ("en", "“ ‘ Don’t , the boys’ dog , go ’ ”", "“‘Don’t, the boys’ dog, go’”"),
    ("en", "said ,“so” there", "said ,“so” there"),
    ("en", "rock ’ n ’ roll, ‘tis so ’ and a “ b, 5 ” long", "rock ’ n ’ roll, ‘tis so ’ and a “b, 5” long"),
    ("ru", "слово “ и „ нет", "слово “ и „ нет"),
    ("fr", "“ Oui ”, « Il dit : “ non ! ” »", "“~Oui~”, «~Il dit~: “~non~!~”~»"),
    ("ru", "Он : “ Je ne sais pas ce que vous dites ! ” И “ Нет ! ”",
     "Он: “~Je ne sais pas ce que vous dites~!~” И “Нет!”"),
    ("ru", "« Книга « Мир » тут »", "«Книга «Мир» тут»"),
    ("ru", "« <strong>Да </strong>»<emphasis> и « нет</emphasis> »", "«<strong>Да</strong>»<emphasis> и «нет</emphasis>»"),
    ("ru", "слова ». Потом « Нет » и « без конца", "слова ». Потом «Нет» и « без конца"),  # signs without a pair
    ("ru", "« Он сказал: je ne sais pas ce que vous dites »", "«Он сказал: je ne sais pas ce que vous dites»"),
    ("ru", "«\u00a0Да\u202f» « » ( « Да » )", "«\u00a0Да\u202f» « » («Да»)"),
    ("ru", "<code>« a »</code> x", "<code>« a »</code> x"),
    ("de", "»Wort« und »Haus« und » Hof « und", "»Wort« und »Haus« und »Hof« und"),
    ("de", "« Wort » und « Haus »", "«Wort» und «Haus»"),
    ("en", "»Wort« und »Haus«", "»Wort« und »Haus«"),
    ("sv", "»Ord» och »hus»", "»Ord» och »hus»"),
])
def test_spaces_inside_quotation_marks_go(lang, given, wanted):
    root = etree.fromstring(FB2.replace("<lang>en</lang>", f"<lang>{lang}</lang>").format(f"<p>{given}</p>").encode())
    m.tidy_spaces(root, punctuation="commas")
    text = etree.tostring(list(root.iter("{*}p"))[1], encoding="unicode")
    assert text.split(">", 1)[1].rsplit("<", 1)[0] == re.sub(" ,(?!“)", ",", given)  # commas only
    m.tidy_spaces(root, punctuation="all")
    text = etree.tostring(list(root.iter("{*}p"))[1], encoding="unicode")
    assert text.split(">", 1)[1].rsplit("<", 1)[0] == wanted.replace("~", "\u00a0")


@pytest.mark.parametrize("lang, given, commas, wanted", [
    ("ru", "слово ,слово ;да .Нет !Что ?Так :вот", "слово, слово ;да .Нет !Что ?Так :вот",
     "слово, слово; да. Нет! Что? Так: вот"),
    ("en", "<strong>word </strong>,word ;so", "<strong>word</strong>, word ;so", "<strong>word</strong>, word; so"),
    ("en", "see .html, :name, !important, ?name, 1 ,5 a ,5 5 ,a", None, None),
    ("en", "go ,www.a.org or a ,b@c.org", "go, www.a.org or a, b@c.org", "go, www.a.org or a, b@c.org"),
    ("en", "https://a.org/a ,b <code>a ,b</code>", "https://a.org/a, b <code>a ,b</code>", "https://a.org/a, b <code>a ,b</code>"),
    ("fr", "mot ,mot ;mot", "mot, mot ;mot", "mot, mot ;mot"),
])
def test_space_on_the_wrong_side_of_a_sign(lang, given, commas, wanted):
    for choice, result in (("keep", given), ("commas", commas or given), ("all", wanted or given)):
        root = etree.fromstring(FB2.replace("<lang>en</lang>", f"<lang>{lang}</lang>").format(f"<p>{given}</p>").encode())
        m.tidy_spaces(root, punctuation=choice)
        text = etree.tostring(list(root.iter("{*}p"))[1], encoding="unicode")
        assert text.split(">", 1)[1].rsplit("<", 1)[0] == result


@pytest.mark.parametrize("given, wanted", [
    ("« Oui ! », dit-il. (Quoi ?) Ah... ! Quoi ?!", "«~Oui~!~», dit-il. (Quoi~?) Ah...~! Quoi~?!"),
    ("Oui! «Non» et 12:30, 12:30 ; fin", "Oui! «Non» et 12:30, 12:30~; fin"),  # none is added
    ("A\u202f! B\u00a0; C\u2009:", "A\u202f! B~; C\u2009:"),  # special spaces stay
    ("Bien :) et :-) à https://a.fr/x?y=1;z ou a@b.fr ?", "Bien :) et :-) à https://a.fr/x?y=1;z ou a@b.fr~?"),
    ("<strong>Oui </strong>! « <emphasis>mot</emphasis> »", "<strong>Oui~</strong>! «~<emphasis>mot</emphasis>~»"),
    ("mot ; <code>a ; b ! « c »</code> fin", "mot~; <code>a ; b ! « c »</code> fin"),
])
def test_french_spaces_only_where_a_space_is(given, wanted):
    root = etree.fromstring(FB2.replace("<lang>en</lang>", "<lang>fr</lang>").format(f"<p>{given}</p>").encode())
    before = etree.tostring(root)
    for choice in ("keep", "commas"):
        m.tidy_spaces(root, punctuation=choice)
        assert etree.tostring(root) == before.replace(b"one </p>", b"one</p>").replace(b"Chapter  one", b"Chapter one")
    m.tidy_spaces(root, punctuation="all")
    text = etree.tostring(list(root.iter("{*}p"))[1], encoding="unicode")
    assert text.split(">", 1)[1].rsplit("<", 1)[0] == wanted.replace("~", "\u00a0")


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


@pytest.mark.parametrize("lines", [
    ["First item. It has a second sentence.", "Second item."],
    ["First item. It has a second sentence.", "Second item"],
    ["Молоко. Купить два литра.", "Хлеб;", "Соль!"],
    ["Who pays?", "Who is asked?", "What is the goal?"],
    ["One.", "Two.", "Three.", "Four.", "Five.", "Six!", "Seven."],
    ["Fixed the pattern ?(a in lists.", "See /?x and !important."],
    ["Иванов, - директор", "Петров, - инженер"],
])
def test_items_of_a_list_keep_their_hyphen(lines):
    found = _dashed("".join(f"<p>- {line}</p>" for line in lines), "ru")
    assert all(line.startswith("- ") for line in found)


def test_dialogue_gets_dashes_line_by_line():
    # The signs of one line count for those beside it, also for one that ends with a colon.
    assert _dashed("<p>- Да, - сказал он.</p><p>- Нет.</p><p>- Слушай, - сказал он и прочёл:</p>", "ru") == [
        "— Да, — сказал он.", "— Нет.", "— Слушай, — сказал он и прочёл:"]
    # Lines without a sign of their own follow the rest of the book; the list stays.
    assert _dashed("<p>- Кто там?</p><p>Он ждал.</p><p>- Я. Открой.</p><p>- Сейчас.</p><p>Он взял:</p>"
                   "<p>- хлеб;</p><p>- соль. Немного.</p><p>Потом:</p><p>- Пора!</p>", "ru") == [
        "— Кто там?", "Он ждал.", "— Я. Открой.", "— Сейчас.", "Он взял:", "- хлеб;", "- соль. Немного.",
        "Потом:", "— Пора!"]


def test_dialogue_in_verse():
    # The sentence may end some lines further on.
    root = etree.fromstring(FB2.format("<poem><stanza><v>- Скажи, сосед, ведь не напрасно</v><v>Горел огонь?</v>"
                                       "<v>- Да, было ясно.</v></stanza></poem>").encode())
    m.tidy_spaces(root, dashes=True)
    assert [v.text for v in root.iter("{*}v")] == [
        "— Скажи, сосед, ведь не напрасно", "Горел огонь?", "— Да, было ясно."]


def test_verse_that_is_set_in_and_starts_with_a_hyphen():
    root = etree.fromstring(FB2.format("<poem><stanza><v>One</v><v>    - Two!</v></stanza></poem>").encode())
    m.tidy_spaces(root, dashes=True)
    assert [v.text for v in root.iter("{*}v")] == ["One", "\u00a0\u00a0\u00a0\u00a0— Two!"]


def test_paragraph_of_very_many_formatted_parts():
    # The work grows with the length of the paragraph, not with its square.
    started = time.process_time()
    assert tidied("<p>" + "<strong>a</strong> , b " * 20000 + "</p>", "all").startswith("<p><strong>a</strong>, b <strong>")
    assert time.process_time() - started < 20


def test_dashes_start_off_and_follow_the_setting(tmp_path):
    src = tmp_path / "a.txt"
    src.write_text("Title\n\n- Hello , - he said - yes.\n", encoding="utf-8")
    out = tmp_path / "a.fb2"
    m.convert_file(src, out)
    assert "- Hello , - he said - yes." in texts(out)
    m.convert_file(src, out, options=m.Options(dashes=True, punctuation_spaces="all"))
    assert "— Hello, — he said — yes." in texts(out)


def test_dashes_in_an_fb2_book_with_lines_of_dialogue(tmp_path):
    """An FB2 book is read by a library that does not tell what stands before a paragraph."""
    src, out = tmp_path / "a.fb2", tmp_path / "a.txt"
    src.write_text('<?xml version="1.0" encoding="utf-8"?><FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">'
                   "<description><title-info><book-title>Talk</book-title><lang>en</lang></title-info></description>"
                   "<body><section><p>They met - at last.</p><p>- Hello, - he said.</p><p>- Is it you?</p></section></body>"
                   "</FictionBook>", encoding="utf-8")
    m.convert_file(src, out, options=m.Options(dashes=True), report=[])
    assert "They met — at last.\r\n— Hello, — he said.\r\n— Is it you?\r\n" in out.read_bytes().decode()
