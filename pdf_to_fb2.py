"""PDF to FictionBook 2 (.fb2): the pages become the text of one web page, which html_to_fb2 makes into a book.

A PDF file holds no paragraphs, chapters or notes, only letters at places on a page. This reader works
them out again: letters become words and lines, columns are found, lines become paragraphs, words
divided at line ends are joined, page numbers and repeated page headers are left out, footnotes are
linked to their marks, headings are found from the bookmarks or from the size of the letters, tables
drawn with lines become tables, and drawings, formulas on lines of their own and tables that cannot be
read become pictures. PDFium (the PDF part of the Chrome browser) reads the file itself. All of this runs in
a process of its own, see pdf_process.
"""
import base64
import ctypes
import functools
import io
import math
import re
import unicodedata
import zlib
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from itertools import product
from statistics import median
from typing import NamedTuple

from lxml import etree
from PIL import ImageChops, ImageStat

import book_extras
import fb2_bidi
import fb2_cancel
import pdf_annots
import pdf_contents
import pdf_grid
import pdf_lists
import pdf_look
import pdf_words
import pdf_marks
import pdf_heads
import pdf_ledger
import pdf_pages
import pdf_process
import pdf_rtl
import pdf_scans
import pdf_shapes
import pdf_sideways
import pdf_tables
from epub_to_fb2 import MARK
from html_to_fb2 import EPUB_NS, DocumentError, Pictures
from page_pictures import sized
from sign_shapes import closest
from symbol_fonts import sign
from zip_limits import ElementBudget

MAX_PAGES = 5000
MAX_PAGE_LINKS = 5000
CELL = 2.0  # points: the height of the strips in which the lines of a page are looked up
MAX_PAGE_LETTERS = 200_000  # letters on one page: a dense newspaper page has about 20,000
MAX_LETTERS = 20_000_000  # letters in the whole file
MAX_PAGE_OBJECTS = 200_000  # lines, pictures and pieces of text on one page
MAX_PICTURE_SIDE = 2400  # pixels of a drawn picture
SOFT, FAINT = 0.002, 0.0003  # of a large grey picture: soft shades, and faint marks on white; with more, it gets 16 greys and not about 4
MIDTONES = 0.15  # of a large picture: one with less grey is text or line drawing, not a photograph
LEAST_DRAWN = 40  # letters that are only drawn, on a page kept as a picture for them
LEAST_DRAWN_PART = 12  # the same for a part of a page

LIGATURES = {0xFB00: "ff", 0xFB01: "fi", 0xFB02: "fl", 0xFB03: "ffi", 0xFB04: "ffl", 0xFB05: "st", 0xFB06: "st"}
TEX_CODES = {11: "ff", 12: "fi", 13: "fl", 14: "ffi", 15: "ffl", 16: "ı", 25: "ß", 26: "æ", 27: "œ", 28: "ø", 29: "Æ",
             30: "Œ", 31: "Ø", 123: "–", 124: "—", 92: "“", 34: "”"}  # letters of the older TeX fonts
BOLD_NAME = re.compile(r"bold|black|heavy|-medi\b|medi$|cmbx|sfbx|cmssbx|[-,_]bd\b|demi|semibold", re.I)
ITALIC_NAME = re.compile(r"ital|obli|[-,_]it\b|cmti|cmsl|sfti|sfsl|slant|kursiv", re.I)
MATH_NAME = re.compile(r"cmmi|cmsy|cmex|msam|msbm|eufm|rsfs|cambria ?math|mathematicalpi|mt ?extra|mtmi|mtsy|"
                       r"symbolmt|^symbol|math|stix.*(sym|size)|txsy|txex|rmtmi|lmmi|lmsy|lmex|mtex|esint|wasy|"
                       r"^adv(mt_|macmth|p4c4|ps?sym|pi\d|els-ent)", re.I)
# The signs of the TeX fonts whose PDF files give only their numbers.
BARS = re.compile(r"code[-_ ]?(?:128|39|93)|bar[-_ ]?code|\bean[-_ ]?(?:8|13)|data[-_ ]?matrix|pdf[-_ ]?417|qr[-_ ]?code", re.I)  # letters drawn as bars
TEX_FONTS = {
    "sy": dict(enumerate("−·×∗÷⋄±∓⊕⊖⊗⊘⊙○∘•≍≡⊆⊇≤≥⪯⪰∼≈⊂⊃≪≫≺≻←→↑↓↔↗↘≃⇐⇒⇑⇓⇔↖↙∝′∞∈∋△▽̸ꞌ∀∃¬∅ℜℑ⊤⊥ℵ")) | {
        91: "∪", 92: "∩", 93: "⊎", 94: "∧", 95: "∨", 96: "⊢", 97: "⊣", 98: "⌊", 99: "⌋", 100: "⌈", 101: "⌉", 102: "{",
        103: "}", 104: "⟨", 105: "⟩", 106: "|", 107: "‖", 108: "↕", 109: "⇕", 110: "\\", 111: "≀", 112: "√", 113: "⨿",
        114: "∇", 115: "∫", 116: "⊔", 117: "⊓", 118: "⊑", 119: "⊒", 120: "§", 121: "†", 122: "‡", 123: "¶"},
    "mi": dict(enumerate("ΓΔΘΛΞΠΣΥΦΨΩαβγδϵζηθικλμνξπρστυϕχψωεϑϖϱςφ")) | {
        58: ".", 59: ",", 60: "<", 61: "/", 62: ">", 64: "∂", 96: "ℓ", 123: "ı", 124: "ȷ", 125: "℘"},
    "ex": dict(enumerate("()[]⌊⌋⌈⌉{}⟨⟩|‖/\\()()[]⌊⌋⌈⌉{}⟨⟩/\\()[]⌊⌋⌈⌉{}⟨⟩/\\/\\")) | {
        68: "⟨", 69: "⟩", **dict(enumerate("⨆⨆∮∮⨀⨀⨁⨁⨂⨂∑∏∫⋃⋂⨄⋀⋁∑∏∫⋃⋂⨄⋀⋁∐∐ˆˆˆ˜˜˜[]⌊⌋⌈⌉{}√√√√√", 70))},
    "am": {3: "□", 4: "■", 44: "≲", 38: "≳", 46: "≲", 88: "✓", 54: "⩽", 62: "⩾"},
}
LATER_CODES = {27: "ff", 28: "fi", 29: "fl", 30: "ffi", 31: "ffl"}  # and of the newer ones
JOINED = {"ff": "ﬀ", "fi": "ﬁ", "fl": "ﬂ", "ffi": "ﬃ", "ffl": "ﬄ"}
HIDDEN = -2  # stands for the code of a letter that the file calls a space
PAIR = -1  # stands for the code of a joined pair of letters of which only the first is known
DRAWN_CODES = {127: "-", 0x2104: "]"}  # signs of fonts without a name
FALSE_SIGNS = {"¼": "=", "½": "[", "þ": "+", "ð": "(", "Þ": ")"}
COMMON_WORDS = ("the of and to in that is was for with le la les de des et un une que est der die das und ist nicht "
                "и в не на что с как это он el los las y por il che di per una").split()
VOWELS = frozenset("aeiouyæøœıαεηιουωаеёиоуыэюяіїє")
DISGUISED = re.compile(r"^(?:[A-Z][a-z]{5})?Adv")  # fonts of a typesetting program that give their signs the numbers of other letters
# What the letters of the small fonts of that program can stand for.
UNDER_LETTERS = {"a": "α", "b": "β", "c": "γ", "d": "δ", "e": "ε", "g": "γ", "k": "κ", "l": "μλ", "m": "μ", "p": "π", "r": "ρ", "s": "σ", "t": "τ",
                 "u": "°", "w": "ω", "x": "χ§", "y": "†", "z": "‡", "¢": "·", "§": "±", "¡": "−", "£": "×", "¤": "∗", "D": "Δ", "0": "′", "9": "′×", "6": "×±", "B": "“", "^": "”", "&": "•", "€": "¨"}
LOOKS = {"“": '"', "”": '"', "¨": '"'}  # signs without a shape of their own
DINGBATS = re.compile(r"(wingdings|webdings)[ -]?([23]?)", re.I)
SYMBOL_FONT = re.compile(r"(?:^|_)(symbol|wingdings|webdings|zapfdingbats)", re.I)
END = tuple(".!?:;…»”\"")
LABEL = re.compile(r"^(?:\[\d{1,3}\]|\(?\d{1,3}[.)]|\(?[a-zа-я][.)]|[•·▪◦●○■□➢✓–])$", re.I)
NOTE_START = re.compile(r"^[\[(]?(\d{1,3}|[*∗†‡§¶]{1,3})[\])]?[.]?")
SMALL_DIGITS = "⁰¹²³⁴⁵⁶⁷⁸⁹"  # letters of their own, with which some files print the marks of their notes
LETTER_GROUPS = re.compile(f"[{SMALL_DIGITS}]+|[^\\W_{SMALL_DIGITS}]+|.", re.S)
# Page numbers, also those whose signs have no meaning in the file or look like the letters l and o.
LONG_FILE = 12  # pages; from then on, the height of the headers on the pages is known well
PAGE_DIGITS = re.compile(r"\d+(?!\d*\ufffd)|(?<![^\W\d_])[lo\d]*\ufffd[lo\d\ufffd]*|\ufffd+")
BARE_MARK = re.compile(r"^[\[({]?(?:\d{1,4}|[*†‡]{1,3}|[a-z])[\])}]?$", re.I)
EQUATION_NUMBER = re.compile(r"^\(\d{1,3}(?:\.\d{1,3})*[a-z]?['′]?\)[.,]?$")
PREFIX = re.compile(r"^(светло|темно|тёмно|бледно|ярко|северо|юго|вице|экс|штабс|обер|унтер|кое)$")
KEEP_HYPHEN = re.compile(r"(?:^(?:кое|по|во|в|из|non|self|multi|semi|demi|celui|celle|ceux|quelques?|peut|au|là|ci)$)", re.I)
HYPHEN_TAIL = re.compile(r"^(?:то|либо|нибудь|таки|ка|де|ci|là|même|mêmes|je|tu|il|elle|ils|elles|on|nous|vous|le|la|les|lui|"
                         r"leur|moi|toi|ce|t|y|en|dire)\b", re.I)
SECOND_PART = re.compile(r"^(?:based|related|specific|(?:in)?dependent|free|like|type|term|level|order|scale|derived|induced|driven|treated|"
                         r"associated|corrected|assigned|adjusted|controlled|reported|matched|resistant|sensitive|positive|negative|"
                         r"containing|mediated|defined|shaped|sized|oriented|weighted|averaged|making|wide)s?$")  # health-related
NOT_FIRST = re.compile(r"^(more|how|there|where|here|with|some|any|every|no|other|further|never|mean|like|through|it|him|her|them|"
                       r"our|your|my|al|can|to|in|on|up|an|be|for|fore|after|back|side|out|over|under|micro|bio|photo|hydro|"
                       r"electro|thermo|neuro|immuno|cardio|psycho|socio|geo|tele|auto|homo|hetero|iso|para|peri|hyper|hypo|super|"
                       r"sub|inter|intra|trans|ultra|infra|poly|mono|semi)$")  # more-over is one word
PREFIXES = re.compile(r"^(geno|pheno|proto|stereo|arche|sero|nano|meso|gray|grey|multi|cyto|histo|chemo|radio|eco|endo|exo|ecto|"
                      r"meta|anti|counter|non|pre|post|pro|dis|mis|cor|un|re|de|co)$")  # pheno-type too
CLOSED = re.compile(r"^(highlight|workflow|workshop|workplace|workload|network|framework|database|dataset|feedback|baseline|"
                    r"guideline|lifetime|lifespan|lifestyle|wavelength|software|hardware|website|keyword|worldwide|nationwide|"
                    r"downstream|download|downward|upstream|upward|forward|backward|toward|straightforward|counterpart|"
                    r"shortcoming|drawback|breakdown|setup|layout|standpoint|viewpoint|endpoint|checkpoint|widespread|timeline|"
                    r"deadline|landscape|bandwidth|classroom|household|healthcare|childhood|likelihood|neighbo|benchmark|"
                    r"bottleneck|breakthrough|cornerstone|footnote|foothold|hallmark|handbook|landmark|mainstream|newsletter|"
                    r"notebook|offspring|pathway|payload|pipeline|roadmap|safeguard|screenshot|spreadsheet|textbook|trademark|"
                    r"whitespace)")  # two words written as one
ENDINGS = re.compile(r"^(ment|ments|tion|tions|sion|sions|ness|ally|able|ible|less|ship|ships|hood|ward|wards|wise|ings?|tial|"
                     r"tive|ture|ular|ical|ized|ised|izing|ation|ations|ality|ities|ance|ence|ences|ances)$")  # the ends of words, no words
TENS = re.compile(r"^(twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety)-(one|two|three|four|five|six|seven|eight|nine)$")
COMPOUND = re.compile(  # words that always have a hyphen, whatever the rest of the book tells; the first part ends at it
    r"^(?:(?:vingt|trente|quarante|cinquante|soixante|quatre-vingt)-(?:deux|trois|quatre|cinq|six|sept|huit|neuf|dix|onze|douze|treize|"
    r"quatorze|quinze|seize)|(?:soixante-|quatre-vingt-)?dix-(?:sept|huit|neuf)|quatre-vingts?|"
    r"après-(?:midi|demain)|avant-(?:hier|garde|propos|derni(?:er|ère)s?|coureurs?)|est-à(?:-dire)?|"
    r"(?:au|par|ci|là)-(?:dessus|dessous|devant|dedans|dehors|delà|deçà|bas|haut|contre|après|joint)|"
    r"(?:grands?|arrière-grands?)-(?:mères?|pères?|parents|tantes?|oncles?|chose|peine)|petits?-(?:fils|enfants|neveux?)|petites?-filles?|"
    r"beaux?-(?:frères?|pères?|fils|parents|arts)|belles?-(?:mères?|sœurs?|filles?|lettres)|"
    r"vis-à(?:-vis)?|rendez-vous|moi-même|sur-le(?:-champ)?|quelques-(?:uns|unes)|"
    r"\w+ez-(?:vous|moi|le|la|les|lui|leur|nous|y|en)|\w+s-tu|\w+-t-(?:il|elle|on|ils|elles)|\w+-[dl]['’]\w+.*|"
    r"из-(?:за|под))$")
CAPTION = re.compile(r"^(?:fig\.|figure|table|scheme|chart|рис\.|рисунок|таблица|табл\.|tableau|abb\.|abbildung|tabelle)\s*\S{0,3}\d", re.I)
LEADERS = re.compile(r"(?:\.\s?){4,}\s*(?:\d+|\b[ivxlc]+)\s*$|(?:\.\s?){8,}$")  # . . . . . 12, as in a printed table of contents
CONTENTS = re.compile(r"^(contents|table of contents|содержание|оглавление|table des matières|sommaire|inhaltsverzeichnis|inhalt)$", re.I)


LISTED_CAPTION = re.compile(  # "Figure 3: The house ..... 12" in a list of figures or tables
    r"^(?:fig(?:ure|\.)?|table|tab\.|illustration|abbildung|abb\.|tabelle|tableau|figura|tabla|рис(?:унок|\.)|табл(?:ица|\.)|"
    r"иллюстрация|схема)\s*[\dA-ZА-Я]", re.I)
CAPTION_START = re.compile(  # "Figure 3. The house", unlike "Figure 3 shows" at the start of a line of the text
    r"^(?:(?:supplementary |extended data )?(?:fig\.|figure|table|scheme|chart)|рис\.|рисунок|таблица|табл\.|tableau|abb\.|abbildung|tabelle)"
    r"\s*(?-i:[A-ZА-Я])?\d+[a-z]?\s*(?:[.:|]|[—–]\s)\s*(?-i:[A-ZÀ-ÞА-Я(])", re.I)
FRAMED_CAPTION = re.compile(r"^(?:fig\.|figure|scheme|chart|рис\.|рисунок|abb\.|abbildung)\s*\d+[a-z]?[.:|]?\s+(?-i:[A-ZÀ-ÞА-Я(\[])", re.I)
NAMED_TABLE = re.compile(r"^(?:table|tab\.|таблица|табл\.|tableau|tabelle)\s*\d+[.:|]?\s+(?-i:[A-ZÀ-ÞА-Я(\[])", re.I)
UNIT = re.compile(r"(?:^|[\d\s/·×.(])(?:[kcdmµμn]?m|ft|in)$")
TABLE_NUMBER = re.compile(r"^(?:t ?a ?b ?l ?e|tab\.|таблица|табл\.|tableau|tabelle)\s*(?:[A-ZА-Я]?\d|[IVX]+\b)", re.I)
FIGURES = re.compile(r"^[(\[<>≤≥~∼±+−–-]*\s?\d|^(?:[-–—−]+|n/?a|ns|✓|yes|no)$", re.I)  # what stands in a column of numbers


class Word:
    __slots__ = ("text", "x0", "x1", "y", "size", "bold", "italic", "math", "space", "link", "raised", "picture", "box", "edges", "tag", "look", "marks", "paint", "face")

    def __init__(self, text, x0, x1, y, size, bold, italic, math, space):
        self.text, self.x0, self.x1, self.y, self.size = text, x0, x1, y, size
        self.bold, self.italic, self.math, self.space = bold, italic, math, space
        self.link = None  # an address, a Goal, or [(first letter, end, address or Goal)] if only a part of the word is a link
        self.edges = None  # the places of the letters, until the links of the page are read
        self.raised = ""
        self.tag = None  # the heading, paragraph or cell to which the file itself counts the word
        self.box = None  # the whole place of that picture on the page
        self.picture = None  # a sign or formula inside a line that is kept as a picture
        self.look = 0  # struck out, underlined or highlighted, see pdf_annots
        self.marks = None  # [(number of a comment, "start", "end" or "here")]
        self.paint = self.face = None  # its colour and font, if the result keeps the look of the pages, see pdf_look


class Goal(NamedTuple):
    """The place in the file that a link leads to, and the text of the link; x and y are None where the file does
    not tell them."""
    page: int
    x: float | None
    y: float | None
    label: str = ""


SMALL_LETTERS = dict(zip("aeinorstul", (0.556, 0.556, 0.222, 0.556, 0.556, 0.333, 0.5, 0.278, 0.556, 0.222)))  # how wide they are in Arial


class Line:
    __slots__ = ("words", "x0", "x1", "y", "size", "column", "page", "left", "right", "text", "pitch", "note", "key", "top_gap", "mono")
    kind = "line"

    def __init__(self, words, page):
        self.words = words
        self.page = page
        self.note = None
        self.settle()

    def settle(self):
        words = self.words
        self.x0 = min(w.x0 for w in words)
        self.x1 = max(w.x1 for w in words)
        by_size = Counter()
        for w in words:
            by_size[round(w.size * 2) / 2] += len(w.text)
        self.size = by_size.most_common(1)[0][0]
        main = [w for w in words if abs(w.size - self.size) < 0.6] or words
        self.y = median([w.y for w in main])
        self.text = line_text(words)
        if self.text.isupper() and len(by_size) > 1:  # small capitals: the line is as large as its first letters
            first = [w for w in words if 1.15 * self.size < w.size < 1.45 * self.size and abs(w.y - self.y) < 0.5 and w.text[:1].isalpha()]
            if len(first) > 1 and sum(len(w.text) for w in first) < 2.5 * len(first):
                self.size = max(round(w.size * 2) / 2 for w in first)

    @property
    def top(self):
        return self.y + 0.75 * self.size

    @property
    def bottom(self):
        return self.y - 0.25 * self.size

    def share(self, name):
        total = sum(len(w.text) for w in self.words) or 1
        return sum(len(w.text) for w in self.words if getattr(w, name)) / total


class Facing:
    """A copy of a line with other places, for the decisions on paragraphs."""
    words = x0 = x1 = y = size = column = page = left = right = text = pitch = None


class Area:
    """A table or a picture on a page."""
    __slots__ = ("kind", "x0", "x1", "bottom", "top", "page", "data", "column", "left", "right", "rows", "number", "limits", "ruled", "before",
                 "after")

    def __init__(self, kind, box, page, data=None):
        self.kind = kind
        self.x0, self.bottom, self.x1, self.top = box
        self.page, self.data = page, data
        self.number = ""
        self.limits = None  # the borders of the columns of a table
        self.ruled = False  # True if lines around all the cells tell the rows and columns
        self.before, self.after = [], []  # the lines over and under a table that is printed sideways beside other text

    @property
    def y(self):
        return (self.top + self.bottom) / 2


def line_text(words):
    out = []
    for n, w in enumerate(words):
        if n and gap_between(words[n - 1], w):
            out.append(" ")
        out.append(w.text)
    return "".join(out)


DOTS = re.compile(r"(?<![.\s])\s?\.\s\.\s\.(?!\s?\.)")  # an ellipsis set as three dots with spaces


ACCENTS = {"´": "\u0301", "`": "\u0300", "¨": "\u0308", "ˆ": "\u0302", "˜": "\u0303", "¸": "\u0327", "˘": "\u0306", "ˇ": "\u030c",
           "˚": "\u030a", "˝": "\u030b", "¯": "\u0304", "˙": "\u0307"}
# Figures of the old style and small capitals have numbers of their own in many fonts (from Adobe's list of the names of signs).
OWN_FORMS = {code: chr(code - 0xF700) for code in (0xF721, 0xF724, 0xF726, *range(0xF730, 0xF73A), 0xF73F, 0xF760, *range(0xF761, 0xF77B),
                                                  0xF7A1, 0xF7A2, 0xF7A8, 0xF7AF, 0xF7B4, 0xF7B8, 0xF7BF, *range(0xF7E0, 0xF7F7),
                                                  *range(0xF7F8, 0xF800))} | {0xF6F9: "ł", 0xF6FA: "œ", 0xF6FD: "š", 0xF6FF: "ž"}
# Joined letters of the fonts Junicode, and the letters that a Polish edition of it gives under the number of their place in the font.
JUNICODE = {0xEECA: "fr", 0xEECB: "ft", 0xEECC: "fü", 0xEECD: "fy", 0xEECE: "fft", 0xEED0: "fty", 0xF1BC: "fö"}
JUNICODE_PLACES = {0xC17: "j"} | {0xC1A + n: letter for n, letter in enumerate("ąćęłńśźż")}
PAIRS = {code: unicodedata.normalize("NFKC", chr(code)) for code in (*range(0x1C7, 0x1CD), *range(0x1F1, 0x1F4))}  # nj, lj and dz as one sign
# The numbers of the accents in the newer and in the older TeX fonts.
HIGH_CODES = dict(enumerate("`´ˆ˜¨˝˚ˇ˘¯˙")) | {16: "“", 17: "”", 18: "`", 19: "´", 20: "ˇ", 21: "˘", 22: "¯", 23: "˚", 94: "ˆ", 95: "˙",
                                               125: "˝", 126: "˜", 127: "¨"}
ALONE = {"˜": "~", "ˆ": "^", "˚": "°"}
MARKS = ACCENTS | {"\ufffd": "\u0338", "\u20d7": "\u20d7", "\u0301": "\u0301", "\u0308": "\u0308", "\u0338": "\u0338", "\u0302": "\u0302", "\u0304": "\u0304", "\u0303": "\u0303", "\u0307": "\u0307"}
ACCENT = re.compile("([" + "".join(ACCENTS) + r"])([^\W\d_])")
RING = re.compile(r"(?<![^\W\d_])\u030a")
SLAVONIC = re.compile("([\u0300\u0301])(\u0486)")  # the breathing of Church Slavonic is written before the accent


def accents(text):
    """Letters whose accents are printed separately before them, as older TeX files do, become one letter each."""
    if "\u030a" in text:  # a ring over no letter: 20 ˚C
        text = RING.sub("°", text)
    if not ACCENT.search(text):
        return text

    def one(m):
        letter = {"ı": "i", "ȷ": "j"}.get(m.group(2), m.group(2))
        whole = unicodedata.normalize("NFC", letter + ACCENTS[m.group(1)])
        return whole if len(whole) == 1 else m.group()
    return ACCENT.sub(one, text)


def western(run, n):
    """The letter of a German or Danish word inside a Russian text, as in "Straße" and "smørrebrød", or "" if it is Russian."""
    char, x0, x1 = run[n][:3]
    near = 0.4 * (x1 - x0)  # and not across a space
    before = run[n - 1][0] if n and x0 - run[n - 1][2] < near else ""
    after = run[n + 1][0] if n + 1 < len(run) and run[n + 1][1] - x1 < near else ""
    if char < "\xc0" or not (before.isascii() and before.islower()) or not (
            after.isascii() and after.islower() or char == "\xff" and not after.isalpha()):
        return ""
    return {"\xff": "ß", "\xf7": "œ", "\xd7": "Œ"}.get(char, char)  # where the TeX fonts have them


def gap_between(a, b):
    """True if there is a space between two neighbouring words of a line."""
    if a.space is True:
        return True
    return b.x0 - a.x1 > (a.space or 0.16) * min(max(a.size, b.size), 1.4 * min(a.size, b.size))


def link_part(w, x0, x1):
    """The part of the word w between x0 and x1, as (first letter, end): whole groups of letters or digits, and
    single signs."""
    if not w.edges or len(w.edges) != len(w.text):
        return (0, len(w.text)) if x0 - 1 <= (w.x0 + w.x1) / 2 <= x1 + 1 else (0, 0)
    inside = [m.span() for m in LETTER_GROUPS.finditer(w.text)
              if x0 - 0.5 <= w.x0 + (w.edges[m.start()] + w.edges[m.end() - 1]) / 2 <= x1 + 0.5]
    return (inside[0][0], inside[-1][1]) if inside else (0, 0)


def link_words(w, first, last, target):
    """Make the letters of the word w from first to last a link to target."""
    if first == 0 and last == len(w.text):
        w.link = target
        return
    parts = [p for p in w.link if p[1] <= first or p[0] >= last] if isinstance(w.link, list) else []
    if len(parts) < 100:
        w.link = sorted([*parts, (first, last, target)], key=lambda p: p[0])


def answers(item, name):
    """True if a line begins with the name that a link has, or is the caption with that number."""
    if not name or not isinstance(item, Line):
        return False
    return bool(re.match(r"\W*(?:[^\W\d_]+\.?\s*)?" + re.escape(name) + r"(?![^\W_])", item.text, re.I)) or \
        plain(item.text).startswith(plain(name)) and not name[-1].isdigit()


def reach(item):
    """How far a line, or the column it stands in, a table or a picture reaches to the left and to the right."""
    if isinstance(item, Area) or item.right <= item.left:
        return item.x0, item.x1
    return min(item.x0, item.left), max(item.x1, item.right)


def union(a, b):
    return min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])


def common(a, b):
    """The part that two boxes share, or None."""
    box = max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3])
    return box if box[0] < box[2] and box[1] < box[3] else None


def touch(a, b, room=0):
    return a[0] - room <= b[2] and b[0] - room <= a[2] and a[1] - room <= b[3] and b[1] - room <= a[3]


def clusters(boxes, room):
    """Boxes that touch each other, joined: [(box, members)]. Sweeps from left to right."""
    order = sorted(range(len(boxes)), key=lambda n: boxes[n][0])
    parent = list(range(len(boxes)))

    def find(n):
        while parent[n] != n:
            parent[n] = parent[parent[n]]
            n = parent[n]
        return n
    strips = defaultdict(list)  # height on the page -> boxes there that can still touch the next one
    tall, most = [], 200 if len(boxes) < 20000 else 60

    def compare(others, n, box):
        """The boxes of others that reach as far as box; those that touch it are joined with it."""
        others = [m for m in others if boxes[m][2] + room >= box[0]]
        if len(others) > most:  # a dense drawing: compare with one box for each group instead
            groups = {}
            for m in others:
                r = find(m)
                if r not in groups or boxes[m][2] > boxes[groups[r]][2]:
                    groups[r] = m
            others = others[-most // 2:] + list(groups.values())[:most // 2]
        for m in others:
            if touch(boxes[m], box, room):
                parent[find(m)] = find(n)
        others.append(n)
        return others
    for count, n in enumerate(order):
        if count % 1000 == 0:
            fb2_cancel.check()
        box = boxes[n]
        first, last = int((box[1] - room) // 24), int((box[3] + room) // 24)
        if last - first > 12:
            for k in range(first, last + 1):
                if k in strips:
                    strips[k] = compare(strips[k], n, box)[:-1]
            tall = compare(tall, n, box)
        else:
            tall = compare(tall, n, box)[:-1]
            for k in range(first, last + 1):
                strips[k] = compare(strips[k], n, box)
    out = {}
    for n, box in enumerate(boxes):
        r = find(n)
        if r in out:
            out[r][1].append(n)
            out[r] = (union(out[r][0], box), out[r][1])
        else:
            out[r] = (box, [n])
    return list(out.values())


def put(box, matrices):
    """A box in a drawing that was put into others, in the measures of the page."""
    for ma, mb, mc, md, me, mf in matrices:
        xs = [ma * x + mc * y + me for x in (box[0], box[2]) for y in (box[1], box[3])]
        ys = [mb * x + md * y + mf for x in (box[0], box[2]) for y in (box[1], box[3])]
        box = min(xs), min(ys), max(xs), max(ys)
    return box


def little_seen(box, window):
    """True if a window shows less than a third of the height or width of a box."""
    return min(box[2], window[2]) - max(box[0], window[0]) < 0.3 * (box[2] - box[0]) or \
        min(box[3], window[3]) - max(box[1], window[1]) < 0.3 * (box[3] - box[1])


def prose(words):
    """True for lines of a text in one or more columns, unlike the short entries of a table."""
    rows = PdfReader.pieces(words)
    long = sum(1 for p in rows if sum(len(w.text) for w in p) > 26)
    levels = len({round(p[0].y) for p in rows})
    if sum(1 for p in rows if sum(len(w.text) for w in p) > 38) >= 5:
        return True
    return levels >= 6 and long > 0.5 * len(rows) and long / levels > 0.6


class Locked(DocumentError):
    """The file needs a password, or another one."""


# What a page needs to show its text, as the objects of the file name each other.
NEEDED = re.compile(rb"/(?:Contents|Kids|Pages|ToUnicode|FontFile[23]?|DescendantFonts|FontDescriptor|Font)\s*"
                    rb"(\[[\d\sR]*\]|\d+\s+\d+\s+R|<<[^<>]*>>)")
NAMED = re.compile(rb"\b(\d{1,8})\s+\d+\s+R\b")
OBJECT = re.compile(rb"(?<![\d.])(\d{1,8})\s+\d{1,5}\s+obj\b")
MAX_UNPACKED = 512 * 1024 ** 2  # bytes unpacked in looking for damage


def damaged(data):
    """True if the PDF file data has lost something: its end, a part that others name, or some bytes of a packed part.
    PDFium says nothing then and leaves the text out. The parts of a file with a password cannot be looked at."""
    if b"%%EOF" not in data[-2048:]:
        return True
    if b"/Encrypt" in data:
        return False
    there, needed = set(), set()
    at, left = 0, MAX_UNPACKED

    def look(part):
        there.update(map(int, OBJECT.findall(part)))
        for names in NEEDED.findall(part):
            needed.update(map(int, NAMED.findall(names)))
    for start in re.finditer(rb"\bstream\r?\n", data):
        if start.start() < at:
            continue  # inside the part before
        fb2_cancel.check()
        look(data[at:start.start()])
        head = data[max(at, start.start() - 2000):start.start()]
        head = head[max(head.rfind(b" obj"), 0):]
        end = data.find(b"endstream", start.end())
        if end < 0:
            return True
        at = end + 9
        if re.search(rb"/Length\s+0\b(?!\s+\d+\s+R)", head) and end - start.end() < 3:
            continue  # nothing was packed
        if b"FlateDecode" not in head or re.search(rb"/Image\b|ASCIIHex|LZW|RunLength|Crypt", head) or left <= 0:
            continue
        packed = data[start.end():end]
        listed = b"/ObjStm" in head  # a part that holds other parts
        found = []
        try:
            if b"ASCII85" in head:
                packed = base64.a85decode(packed.strip().removesuffix(b"~>"))
            unpack = zlib.decompressobj()
            while packed and left > 0 and not unpack.eof:
                piece = unpack.decompress(packed, 1 << 20)
                packed = unpack.unconsumed_tail
                left -= len(piece)
                if listed:
                    found.append(piece)
            if left > 0 and (not unpack.eof or len(unpack.unused_data) > 100):
                return True
        except (ValueError, zlib.error):
            return True
        if listed:
            part = b"".join(found)
            first = re.search(rb"/First\s+(\d{1,9})", head)
            first = int(first.group(1)) if first else 0
            there.update(map(int, re.findall(rb"\d{1,9}", part[:first])[::2]))
            look(part[first:])
    look(data[at:])
    return left > 0 and not needed <= there


LIST_NUMBER = re.compile(r"([IVXLC]{1,7}|\d{1,3})(?:[.)]|$)")  # of an entry in a list of chapters


class PdfReader:
    chosen = None  # the numbers in the file of the pages that are read, if not all are
    places = None  # the same, counted from 0, as long as the reader is there

    def __init__(self, src, data, password=None, pages="", look=False):
        """pages: those to read, as pdf_pages.ranges() takes them; "" for all. look: the result is to look like the pages, see pdf_look."""
        import pypdfium2
        import pypdfium2.raw as raw
        self.pdfium, self.raw = pypdfium2, raw
        self.src = src
        try:
            self.doc = pypdfium2.PdfDocument(data, password=password)
        except pypdfium2.PdfiumError as exc:
            if "password" in str(exc).lower():
                raise Locked(f"{src} is protected with a password, so it cannot be converted." if password is None else
                             f"{src} is protected with a password, and the password given is not right.") from exc
            raise DocumentError(f"{src} is not a valid PDF file or is damaged.") from exc
        if len(self.doc) > 10 * MAX_PAGES:  # also too many to choose some of them
            raise DocumentError(f"{src} has {len(self.doc)} pages, more than can be converted ({MAX_PAGES}).")
        count = len(self.doc)
        try:
            self.chosen = pdf_pages.chosen(pages, count, src)
        except ValueError as exc:
            raise DocumentError(str(exc)) from exc
        if self.chosen:
            self.places = [number - 1 for number in self.chosen]
            pdf_pages.keep(self.doc, self.chosen)
        if len(self.doc) > MAX_PAGES:
            raise DocumentError(f"{src} has {len(self.doc)} pages, more than can be converted ({MAX_PAGES}).")
        self.file_pages = count  # those of the whole file
        self.locked = not raw.FPDF_GetDocPermissions(self.doc) & 0x10  # the file asks not to copy its text
        self.damaged = damaged(data)
        self.pictures = Pictures()
        self.sizes = {}  # name of a picture -> (width, height) in points, as the page shows it
        self.list_looks = set()  # colour and size of the signs drawn in front of the entries of lists
        self.depths = {}  # name of a picture in a line -> how far it reaches below that line, in points
        self.fonts = {}
        self.plain_codes = None  # whether the letters of fonts without a name can be believed; not known yet
        self.russian_codes = False  # letters of such fonts have the numbers of Windows-1251
        self.turned_once = self.beside_text = False
        self.skew = None  # the slant of a whole page that is being read again, in degrees
        self.slants = Counter()
        self.listed = set()  # ids of the lines of a list of chapters in two columns
        self.starts = set()  # the first lines of blocks that stand side by side
        self.code = set()  # lines of program listings
        self.known_page, self.known = None, {}  # the letters of the page looked at last, see same_shape
        self.ledgers = set()  # ids of the tables that find_ledgers() found
        self.checks = 0  # pages drawn to look at the shapes of letters
        self.pages = []  # for each page: (width, height, items)
        self.letters = 0
        self.unknown = 0  # letters without a known meaning
        self.unknown_signs = 0  # signs without a known meaning that the result shows
        self.moved = None  # {number of a letter: its place} for a page with text from right to left
        self.mirrored = False  # the page is written from right to left and read as its mirror image
        self.goals = {}  # Goal -> the line, table or picture at that place, once find_goals has looked
        self.small_marks = False  # the marks of notes are printed with letters such as ²
        self.tried = 0  # words looked at for links
        self.crowded, self.many_links = [], []  # pages with more drawn parts or links than are read
        self.sideways = 0
        self.bars = []
        self.scans = 0  # pages that are only a picture
        self.scan_letters = 0  # the few letters on such pages, such as a stamp
        self.hidden = 0  # pages with invisible text laid over a scan
        self.drawn_pages = []  # pages kept as pictures because their text is only drawn
        self.drawn_parts = set()  # other pages on which some text is only drawn
        self.drawn_letters = 0
        self.covered = {}  # number of a page -> the box of everything on it
        self.sheets = None  # [(width, height, box)] of the pages, if each of them is kept as a picture
        self.unread = []  # pages kept as pictures because their letters have no meaning
        self.table_pictures = self.formula_pictures = 0
        self.notes_messages = []
        self.last_grid = None  # (number of the page, borders of the columns) of the last table with lines around all cells
        self.contents_before = None  # the last page with a table of contents that pdf_contents has read
        self.many_columns = []  # the places between three or more columns of the last such page
        self.gutters = Counter()
        self.own_marks = pdf_marks.Marks(raw)
        self.annots = pdf_annots.Annots(self)
        self.look = pdf_look.Look(self) if look and pdf_look.fits_paper(self.doc) else None
        self.tags = {}  # address of a piece of text on the page -> its Block
        self.marked_breaks = self.marked_pages = False  # whether the marks of the file tell its paragraphs, also over pages
        self.marked = 0  # headings, tables and pages put right by the marks

    # ---------- reading a page ----------
    def window(self, obj):
        """The box outside which an object is cut off, in the measures of its own bounds, or None."""
        raw = self.raw
        clip = raw.FPDFPageObj_GetClipPath(obj)
        paths = raw.FPDFClipPath_CountPaths(clip) if clip else 0
        out = None
        x, y = ctypes.c_float(), ctypes.c_float()
        for n in range(min(max(paths, 0), 20)):
            count = raw.FPDFClipPath_CountPathSegments(clip, n)
            if not 3 <= count <= 200:
                continue
            xs, ys = [], []
            for k in range(count):
                raw.FPDFPathSegment_GetPoint(raw.FPDFClipPath_GetPathSegment(clip, n, k), x, y)
                xs.append(x.value), ys.append(y.value)
            box = min(xs), min(ys), max(xs), max(ys)
            out = box if out is None else (max(out[0], box[0]), max(out[1], box[1]), min(out[2], box[2]), min(out[3], box[3]))
        return out

    def cut_off(self, obj):
        """True for text of which nothing or little is seen, as in a page of which only a part was put into this one."""
        window = self.window(obj)
        if window is None:
            return False
        a, b, c, d = (ctypes.c_float() for _ in range(4))
        if not self.raw.FPDFPageObj_GetBounds(obj, a, b, c, d):
            return False
        return little_seen((a.value, b.value, c.value, d.value), window)

    def cut_in_forms(self, page):
        """The addresses of the texts that belong to a drawing put into the page and lie outside the part of it that is shown."""
        raw, out = self.raw, set()
        left = [MAX_PAGE_OBJECTS]
        a, b, c, d = (ctypes.c_float() for _ in range(4))
        m = raw.FS_MATRIX()

        def walk(count, get, holder, matrices, windows):
            for n in range(count):
                left[0] -= 1
                if left[0] < 0:
                    return
                if n % 2000 == 0:
                    fb2_cancel.check()
                obj = get(holder, n)
                kind = raw.FPDFPageObj_GetType(obj)
                if kind == raw.FPDF_PAGEOBJ_FORM and len(matrices) < 6 and raw.FPDFPageObj_GetMatrix(obj, m):
                    window = self.window(obj)
                    walk(raw.FPDFFormObj_CountObjects(obj), raw.FPDFFormObj_GetObject, obj, [(m.a, m.b, m.c, m.d, m.e, m.f)] + matrices,
                         windows + [put(window, matrices)] if window else windows)
                elif kind == raw.FPDF_PAGEOBJ_TEXT and windows and raw.FPDFPageObj_GetBounds(obj, a, b, c, d):
                    box = put((a.value, b.value, c.value, d.value), matrices)
                    if box[2] > box[0] and any(little_seen(box, w) for w in windows):
                        out.add(ctypes.cast(obj, ctypes.c_void_p).value)
        walk(raw.FPDFPage_CountObjects(page.raw), raw.FPDFPage_GetObject, page.raw, [], [])
        return out

    def font(self, textpage, n):
        raw = self.raw
        flags = ctypes.c_int()
        size = raw.FPDFText_GetFontInfo(textpage, n, None, 0, flags)
        name = ""
        if 0 < size < 1000:
            buf = ctypes.create_string_buffer(size)
            raw.FPDFText_GetFontInfo(textpage, n, buf, size, flags)
            name = buf.value.decode("utf-8", "replace")
        weight = raw.FPDFText_GetFontWeight(textpage, n)
        key = (name, flags.value, weight)
        if key not in self.fonts:
            plain = name.split("+", 1)[-1]
            if self.look:
                self.look.kinds.setdefault(plain, flags.value)
            told = 650 <= weight < 1000 and not re.match(r"(cm|sf|lm|ec|eu|ms|tex)[a-z]*\d*", plain, re.I)
            self.fonts[key] = SimpleFont(plain, bool(BOLD_NAME.search(plain)) or told,
                                         bool(ITALIC_NAME.search(plain) or flags.value & 64),
                                         bool(MATH_NAME.search(plain)), bool(SYMBOL_FONT.search(plain)))
        return self.fonts[key]

    def read_words(self, page, textpage, turn):
        """The words of a page: letters next to each other on one line, in the order of the file."""
        raw = self.raw
        count = raw.FPDFText_CountChars(textpage)
        if count > MAX_PAGE_LETTERS:
            raise DocumentError(f"{self.src} has a page with {count} letters, too many to convert.")
        self.letters += max(count, 0)
        if self.letters > MAX_LETTERS:
            raise DocumentError(f"{self.src} has too much text to convert.")
        box = raw.FS_RECTF()
        ox, oy = ctypes.c_double(), ctypes.c_double()
        matrix = raw.FS_MATRIX()
        objects, drawn_fonts, heights = {}, {}, defaultdict(float)
        capitals, fonts_of = defaultdict(list), {}  # a font without a name -> how high its capitals are, in parts of its size
        runs, run = [], []
        tags = {}  # id of a run -> its Block
        paints = {}  # id of a run -> its colour
        last = None
        skip = -1
        seen = {}
        bad = 0
        self.tall = []  # large signs of formulas: (left edge, height, box)
        self.turned_letters = []  # those printed sideways, as pdf_sideways has them
        charbox = raw.FPDFText_GetCharBox
        left, right, low, high = (ctypes.c_double() for _ in range(4))
        places = Counter()  # how many letters begin at a point
        spots = {}  # number of a letter that moved: the point where it began before
        slants, pivots = self.slants, {}
        wide = []  # letters f and T: (width, left, right, run, number, font, code, object, place in the run)
        doubts = []  # letters to be told by their shape: (run, place in it, number in the page, font)
        unicode_of, origin, loose = raw.FPDFText_GetUnicode, raw.FPDFText_GetCharOrigin, raw.FPDFText_GetLooseCharBox
        generated, object_of = raw.FPDFText_IsGenerated, raw.FPDFText_GetTextObject
        moved = self.moved  # the letters of a page with text from right to left, in the order of reading
        for n in range(count) if moved is None else moved:
            if n % 5000 == 0:
                fb2_cancel.check()
            if generated(textpage, n):
                continue
            obj = object_of(textpage, n)
            key = ctypes.cast(obj, ctypes.c_void_p).value if obj else None
            known = objects.get(key) if key else None
            if known is None:
                raw.FPDFText_GetMatrix(textpage, n, matrix)
                scale = (matrix.c ** 2 + matrix.d ** 2) ** 0.5 or 1
                size = raw.FPDFText_GetFontSize(textpage, n) * scale
                exact = math.degrees(math.atan2(-matrix.b, matrix.a)) + turn
                slant = (exact + 45) % 90 - 45  # how far the line leans from the nearest of the four directions
                slant = round(slant, 1) if abs(slant) >= 0.7 else 0
                hidden = bool(obj) and raw.FPDFTextObj_GetTextRenderMode(obj) == 3
                font = self.font(textpage, n)
                if abs(size) < 2 and obj:  # a font of drawn letters, whose size is known only from the letters
                    font = drawn_fonts.setdefault(ctypes.cast(raw.FPDFTextObj_GetFont(obj), ctypes.c_void_p).value,
                                                  SimpleFont(font.name, font.bold, font.italic, font.math, font.symbol))
                    font.drawn = True
                elif 0.12 < abs(matrix.c) < 0.6 * abs(matrix.d) and abs(matrix.b) < 0.01 * abs(matrix.a) and not font.italic:
                    font = self.slanted(font)  # upright letters pushed over
                known = (font, abs(size), round(exact / 90) * 90 % 360, hidden, bool(obj) and (key in self.cut_objects or self.cut_off(obj)), slant,
                         self.tags.get(key) if self.tags else None, self.look.paint(textpage, n) if self.look else None)
                if key:
                    objects[key] = known
            font, size, sideways, hidden, cut, slant, tag, paint = known
            code = unicode_of(textpage, n)
            if cut:
                self.seen_objects.add(key)
                continue
            italic_sign = False
            if 0xD800 <= code < 0xDC00:  # a sign of the higher Unicode pages comes in two parts
                second = unicode_of(textpage, n + 1) if n + 1 < count else 0
                if 0xDC00 <= second < 0xE000:
                    whole = 0x10000 + (code - 0xD800 << 10) + second - 0xDC00
                    skip = n + 1
                    code = whole
                    if 0x1D400 <= whole <= 0x1D7FF:  # letters of formulas
                        code = ord(unicodedata.normalize("NFKC", chr(whole))[0])
                        italic_sign = "ITALIC" in unicodedata.name(chr(whole), "")
            elif n == skip:
                continue
            if code > 32 and code != 160 or code == 2:  # 2: a hyphen at a line end; a sign without meaning may be reported as a space
                self.seen_objects.add(key)
            if not origin(textpage, n, ox, oy) or not loose(textpage, n, box):
                continue
            if sideways:
                self.sideways += code > 32
                self.lying[sideways] += code > 32
                if sideways != 180 and code >= 32 and moved is None and size >= 2:
                    x, y = self.shown(turn, ox.value, oy.value) if turn else (ox.value, oy.value)
                    ends = [self.shown(turn, *corner)[1] if turn else corner[1] for corner in ((box.left, box.bottom), (box.right, box.top))]
                    self.turned_letters.append(pdf_sideways.Letter(
                        " " if code == 160 else "-" if code == 0x2010 else LIGATURES.get(code) or PAIRS.get(code) or chr(code), x, y,
                        max(ends) if sideways == pdf_sideways.UP else min(ends), size, font, sideways))
                continue
            x, y = ox.value, oy.value
            x0, x1 = min(box.left, box.right), max(box.left, box.right)
            if turn:
                x, y, x0, x1 = self.turned(turn, x, y, box)
            elif x0 < x < x0 + 0.3 * abs(size) and x < x1:
                x0 = x  # the tail of j and of a slanted f reaches under the letter before, also over a space
            wide_as = x1 - x0
            if moved:
                spots[n] = round(x, 1), round(y, 1)
                own_char, x0, x1, y = moved[n]
                x = x0
                code = ord(own_char) if own_char != "\ufffd" else code
            if slant:  # a line that leans is laid flat: a whole leaning page around its middle, a single label where it begins
                slants[slant] += code > 32
                whole = self.skew is not None and abs(slant - self.skew) < 1.5
                px, py = (self.width / 2, self.height / 2) if whole else pivots.setdefault(key, (x, y))
                lean = math.radians(slant)
                dx, dy, across = x - px, y - py, x1 - x0
                x, y = px + dx * math.cos(lean) - dy * math.sin(lean), py + dx * math.sin(lean) + dy * math.cos(lean)
                x0 = x
                x1 = x + max(0.0, across - size * abs(math.sin(lean))) / math.cos(lean)
            if code in (0x02, 0xAD, 0x2010):
                char = "-"
            elif code in LIGATURES:
                char = LIGATURES[code]
            elif code in OWN_FORMS and not font.symbol and not font.math:
                char = OWN_FORMS[code]
            elif code in PAIRS:
                char = PAIRS[code]
            elif font.junicode and (code in JUNICODE or code in JUNICODE_PLACES and raw.FPDFText_HasUnicodeMapError(textpage, n) == 1):
                char = JUNICODE.get(code) or JUNICODE_PLACES[code]
                code = ord(char) if len(char) == 1 else code  # not the f of "fr", which is as wide as both letters
            elif font.symbol and 0xF000 <= code <= 0xF0FF:
                char = sign(re.sub(r"(MT|-Regular|,.*)$", "", font.name), code) or chr(code)
            elif font.symbol and 32 < code < 256 and DINGBATS.search(font.name):
                char = sign(DINGBATS.search(font.name)[1] + (" " + DINGBATS.search(font.name)[2]).rstrip(), code) or chr(code)
            else:
                char = chr(code) if 0 < code < 0x110000 and not 0xD800 <= code < 0xE000 else ""
            odd = raw.FPDFText_HasUnicodeMapError(textpage, n) == 1
            if self.look and not font.name and size > 2 and key and (48 <= code < 58 or 65 <= code < 91) and not turn:
                drawn = ctypes.cast(raw.FPDFTextObj_GetFont(obj), ctypes.c_void_p).value
                if len(capitals[drawn]) < 30 and charbox(textpage, n, left, right, low, high):
                    capitals[drawn].append((high.value - low.value) / size)
            doubt = font.doubtful and (code > 32 and code != 160 or not font.name and code in (9, 10, 13))
            if not font.name and code in DRAWN_CODES:
                char = DRAWN_CODES[code]
            elif (odd or font.tex == "ex" and code < 32) and font.tex and code in TEX_FONTS[font.tex]:
                char = TEX_FONTS[font.tex][code]
                self.seen_objects.add(key)
                if font.tex == "ex" and not turn and charbox(textpage, n, left, right, low, high):  # these hang from their line
                    middle = (low.value + high.value) / 2
                    y = middle - 0.25 * size
                    self.tall.append((x0, y, (left.value, low.value, right.value, high.value)))
            elif odd and code in TEX_CODES and font.name and (not font.name or font.name.lower().startswith(("cm", "sf", "ec"))):
                char = TEX_CODES[code]
            elif not char or code < 32 and (odd or doubt or code not in (2, 9, 10, 13)) or code == 0xFFFD or \
                    0xE000 <= code <= 0xF8FF and char == chr(code):
                doubt = True
                char = "\ufffd"
            elif code == 0xA4:
                doubt = True  # often the number of the euro sign
            if code == 32 and not odd and not slant and not font.tex and size > 2 and charbox(textpage, n, left, right, low, high) and \
                    right.value - left.value > 0.05 * size and high.value - low.value > 0.05 * size and \
                    not (n and raw.FPDFText_GetCharOrigin(textpage, n - 1, left, low) and
                         abs(left.value - ox.value) < 0.01 and abs(low.value - oy.value) < 0.01):  # one sign for "à "
                doubt, char, code = True, "\ufffd", HIDDEN  # a letter that the file calls a space
            if italic_sign:
                font = self.slanted(font)
            if hidden:
                self.page_hidden += 1
            if code in (102, 84) and font.name and size > 2 and x1 > x0 and not turn:  # f, T
                width = (wide_as if moved else x1 - x0) / size
                font.narrow[code] = min(font.narrow.get(code, 9), width)
                wide.append((width, x, x1, len(runs), n, font, code, key))
            places[spots.get(n) or (round(x, 1), round(y, 1))] += 1
            place = (char, round(x * 2), round(y * 2))
            if char.strip() and n - seen.get(place, n) > 3:
                continue  # a letter printed twice at one place to look bold ("ff" of a ligature stands there too)
            seen[place] = n
            if size < 2:
                heights[id(font)] = max(heights[id(font)], abs(box.top - box.bottom))
                size = 9
            if last is None or abs(y - last[1]) > 0.08 * size or abs(size - last[2]) > 0.3 or font is not last[3] or \
                    tag is not last[4] or paint != last[5] or not -0.6 * size < x0 - last[0] < 3 * size:
                run = []
                runs.append((run, font, size))
                if tag:
                    tags[id(run)] = tag
                paints[id(run)] = paint
                if self.look and not font.name and key:
                    fonts_of[id(run)] = ctypes.cast(raw.FPDFTextObj_GetFont(obj), ctypes.c_void_p).value
            if doubt:
                doubts.append((run, len(run), n, font, code, key))
            if wide and wide[-1][4] == n:
                wide[-1] = (*wide[-1][:3], run, *wide[-1][4:], len(run))
            run.append((char, x0, x1, y))
            last = (x1, y, size, font, tag, paint)
        runs = [(run, font, heights[id(font)] / 0.93 if heights.get(id(font)) else size) for run, font, size in runs]
        if capitals:  # the letters of a drawn font can have any height at the same size
            shares = {drawn: median(high) / 0.72 for drawn, high in capitals.items() if len(high) > 2}
            shares = {drawn: share for drawn, share in shares.items() if 0.3 < share < 0.8 or 1.25 < share < 3}
            runs = [(run, font, size * shares.get(fonts_of.get(id(run)), 1)) for run, font, size in runs]
        slim = set()  # fonts without a name whose letters are narrower than those of Arial
        for drawn in set(fonts_of.values()):
            letters = [(c[2] - c[1], SMALL_LETTERS[c[0]] * size) for run, font, size in runs if fonts_of.get(id(run)) == drawn for c in run if c[0] in SMALL_LETTERS]
            if len(letters) > 20 and sum(a for a, _ in letters) < 0.92 * sum(b for _, b in letters):
                slim.add(drawn)
        faces = self.even_fonts(runs, fonts_of, slim)
        for width, x, x1, run, n, font, code, key, at in (found for found in wide if len(found) == 9):
            # A joined pair such as "fi" or "Th" for which the file tells only the first letter.
            if width > 1.3 * font.narrow[code] and width > (0.45 if code == 102 else 0.85) and \
                    font.narrow[code] < 0.45 * (1 if code == 102 else 1.7) and \
                    places[spots.get(n) or (round(x, 1), round(run[at][3], 1))] < 2:  # else the file told both letters
                if code == 84:
                    run[at] = ("Th", *run[at][1:])
                else:
                    doubts.append((run, at, n, font, PAIR, key))
        if doubts:
            sizes = {id(run): size for run, _, size in runs}
            bad += self.tell_shapes(page, textpage, doubts, sizes)
        letters = [c for run, _, _ in runs for c in run if c[0].isalpha()]
        if self.russian_codes or len(letters) > 40 and \
                sum(1 for c in letters if "\xc0" <= c[0] <= "\xff") > 0.6 * len(letters):
            # Russian letters under the numbers of Windows-1251, which the file does not tell.
            for run, _, _ in runs:
                run[:] = [(western(run, n) or c[0].encode("latin-1").decode("cp1251", "replace"), *c[1:])
                          if "\xa0" <= c[0] <= "\xff" else c for n, c in enumerate(run)]
            bad = sum(1 for run, _, _ in runs for c in run if c[0] == "\ufffd")
        self.unknown += bad
        self.page_bad = bad
        self.page_letters = sum(1 for run, _, _ in runs for c in run if c[0].strip())
        self.join_marks(runs)
        self.cut_tails(runs)
        words = []
        for _, font, _ in runs:
            font.pairs = set()
        last = None
        for run, font, size in runs:
            for a in run if font.italic else ():  # the second letter of a joined pair such as "fi" begins where the first does
                if last and a[0].strip() and last[0].strip() and abs(a[1] - last[1]) < 0.02 * size and abs(a[3] - last[3]) < 0.1:
                    font.pairs.update((last[1:], a[1:]))
                last = a
            for a, b in zip(run, run[1:]) if font.italic else ():
                if a[0].strip() and b[0].strip() and a[1:] not in font.pairs and len(font.steps_of[a[0]]) < 200:
                    font.steps_of[a[0]].append((b[1] - a[1]) / size)
        for run, font, size in runs:
            made = self.split_run(run, font, size)
            if BARS.search(font.name) or self.is_bars(page, run, size):
                for word in made:
                    word.math = "bars"
            if id(run) in tags:
                for w in made:
                    w.tag = tags[id(run)]
            for w in made if self.look else ():
                w.paint, w.face = paints[id(run)], font.name or faces.get(fonts_of.get(id(run)), "")
            words += made
        for x0, y, box in self.tall:
            for w in words:
                if w.x0 - 0.1 <= x0 <= w.x1 and abs(w.y - y) < 0.1:
                    w.box = union(w.box, box) if w.box else box
        tall = sorted((w for w in words if w.box and w.text in ("|", "‖")), key=lambda w: (round(w.x0), -w.y))
        for a, b in zip(tall, tall[1:]):  # upright strokes made of pieces
            if a.text == b.text and abs(a.x0 - b.x0) < 0.5 and -1 < a.box[1] - b.box[3] < 1.5:
                b.box = union(a.box, b.box)
                b.y = (b.box[1] + b.box[3]) / 2 - 0.25 * b.size
                a.text = ""
        return [w for w in words if w.text]

    def even_fonts(self, runs, fonts_of, slim):
        """{font without a name: a name that tells what its letters are like}. All letters of a typewriter are equally wide."""
        faces, steps = dict.fromkeys(slim, "Arial Narrow"), defaultdict(list)
        for run, font, size in runs if self.look else ():
            if font.name:
                continue
            steps[fonts_of.get(id(run))] += [(a[0], (b[1] - a[1]) / size) for a, b in zip(run, run[1:]) if a[0].strip() and b[0].strip()]
        for drawn, found in steps.items():
            usual = median([step for _, step in found]) if found else 0
            if len({sign for sign, _ in found}) > 7 and usual > 0.3 and sum(1 for _, step in found if abs(step - usual) < 0.03 * usual) > 0.9 * len(found):
                faces[drawn] = f"Mono {usual:.2f}"
        return faces

    def is_bars(self, page, run, size):
        """True if these letters, which make no sense as text, look like the lines of a bar code."""
        letters = [c for c in run if c[0].strip()]
        if len(letters) < 6 or self.turn or sum(1 for c in letters if "\x80" <= c[0][0] <= "\xff" or c[0] == "\ufffd") < 0.6 * len(letters):
            return False
        scale, (left, foot, _, _) = 4, page.get_cropbox()
        x0, x1, y = letters[0][1] - left, letters[-1][2] - left, letters[0][3] - foot
        width, height = page.get_size()
        edges = x0, y + 0.15 * size, width - x1, height - y - 0.5 * size
        if min(edges) < 0 or x1 - x0 < 30 or size > 100:
            return False
        picture = page.render(scale=scale, crop=edges, grayscale=True, may_draw_forms=False).to_pil().convert("L").point(lambda v: 255 * (v > 127))
        wide, high = picture.size
        if high < 3:
            return False
        first = picture.crop((0, 0, wide, 1)).tobytes()
        if sum(a != b for a, b in zip(first, first[1:])) < 2 * len(letters):
            return False
        return all(sum(a != b for a, b in zip(first, picture.crop((0, k, wide, k + 1)).tobytes())) < 0.03 * wide for k in range(1, high))

    @staticmethod
    def join_marks(runs):
        """Accents and strokes of formulas that are printed over a letter or a sign become one letter with it."""
        for n, (run, font, size) in enumerate(runs):
            for at in range(len(run) - 1, -1, -1):
                mark, a, b, y = run[at]
                if mark not in MARKS:
                    continue
                best = None
                for other, _, large in runs[max(0, n - 3):n + 4]:
                    first = max(0, at - 3) if other is run else 0
                    last = at + 4 if other is run else 4 if other is not runs[n - 1][0] or not n else len(other)
                    near = range(max(first, last - 8), min(last, len(other)))
                    if len(run) == 1 and mark in ACCENTS and len(other) > 1:  # printed apart from its line, as over capitals
                        near = range(len(other))
                    for k in near:
                        sign, x0, x1, level = other[k]
                        if other is run and k == at or len(sign) != 1 or sign in MARKS or not (
                                sign.isalpha() if mark in ACCENTS or MARKS[mark] != "\u0338" else sign in "=∈∋≡<>≤≥⊂⊃⊆⊇∼≈≅∃|∥→←↔⇒"):
                            continue
                        far = abs(a + b - x0 - x1) / 2
                        if b - a > 1.2 * large or sign not in "ıȷ" and b - a > 1.7 * (x1 - x0) and any(
                                abs(q[3] - level) < 0.5 and a - 0.5 < (q[1] + q[2]) / 2 < b + 0.5 for q in (*other[max(0, k - 1):k], *other[k + 1:k + 2])):
                            continue  # over several letters
                        if MARKS[mark] == "\u0338":  # the stroke has no width of its own
                            far = min(far, abs(a - x0), abs(b - x0))
                        if far < 0.33 * large and -0.1 * large < y - level < 0.8 * large and (best is None or far < best[0]):
                            best = far, other, k
                if best:
                    _, other, k = best
                    sign, x0, x1, level = other[k]
                    other[k] = unicodedata.normalize("NFC", {"ı": "i", "ȷ": "j"}.get(sign, sign) + MARKS[mark]), x0, x1, level
                    del run[at]

    @staticmethod
    def slanted(font):
        """The same font as italic."""
        if font.slanted is None:
            font.slanted = SimpleFont(font.name, font.bold, True, font.math, font.symbol)
        return font.slanted

    def tell_shapes(self, page, textpage, doubts, sizes):
        """Find the letters in doubt by the way they look. Gives the number of those that stay unknown."""
        raw = self.raw
        a, b, c, d = (ctypes.c_double() for _ in range(4))
        x, y = ctypes.c_double(), ctypes.c_double()
        number = self.checks
        picture, scale, height, corner = None, 6, page.get_size()[1], page.get_cropbox()
        found = []
        empty = set()  # the signs without any ink: real spaces, drawn as an empty picture
        for run, at, n, font, code, _ in doubts:
            size = sizes[id(run)]
            if self.turn and (abs(corner[0]) > 1 or abs(corner[1]) > 1) or not raw.FPDFText_GetCharBox(textpage, n, a, b, c, d) or \
                    not raw.FPDFText_GetCharOrigin(textpage, n, x, y) or not 0.5 < size < 200:
                found.append(None)
                continue
            box = a.value - corner[0], c.value - corner[1], b.value - corner[0], d.value - corner[1]
            level = y.value - corner[1]
            if self.turn:
                (left, foot), (right, top), (_, level) = (self.shown(self.turn, *p) for p in (
                    (a.value, c.value), (b.value, d.value), (x.value, y.value)))
                box = min(left, right), min(foot, top), max(left, right), max(foot, top)
            key = (code, number, n) if code == PAIR else code  # "fi" and "fl" can be equally wide
            if code in (0xFFFD, HIDDEN) or 0 <= code < 32:  # several signs can share such a number
                key = code, round((box[2] - box[0]) / size * 12), round((box[3] - box[1]) / size * 12), round((box[1] - level) / size * 12)
            if key not in font.shapes and len(font.shapes) < (400 if code != PAIR else 5000):
                if picture is None and self.checks < 200 and self.width * self.height < 2e6:
                    self.checks += 1
                    picture = page.render(scale=scale, grayscale=True, may_draw_forms=False).to_pil().convert("L")
                likely = []
                if picture is not None and 0.2 < box[2] - box[0] < 100 and 0.1 < box[3] - box[1] < 100:
                    left, top = int(box[0] * scale) - 1, int((height - box[3]) * scale) - 1
                    part = picture.crop((left, top, int(box[2] * scale) + 2, int((height - box[1]) * scale) + 2))
                    likely = closest(part, size * scale, (height - level) * scale - top)
                    if code < 32 and DINGBATS.search(font.name) and (known := list_sign(part)):
                        likely = [(0, known)]
                font.shapes[key] = likely
            if code == HIDDEN and key not in font.empty and picture is not None:
                x0, y0, x1, y1 = (round(v * scale) for v in (box[0], height - box[3], box[2], height - box[1]))
                inner = picture.crop((x0 + 2, y0 + 1, max(x0 + 3, x1 - 2), max(y0 + 2, y1 - 1))).getextrema()
                if inner[1] - inner[0] < 20:
                    font.empty.add(key)
            if key in font.empty:
                empty.add(len(found))
            found.append(key)
        unknown = 0
        maths = {}
        hidden = defaultdict(list)  # the letters called spaces, for each piece of text on the page
        for number, ((run, at, n, font, code, obj), key) in enumerate(zip(doubts, found)):
            char = run[at][0]
            if number in empty:
                run[at] = (" ", *run[at][1:])
                self.seen_objects.add(obj)
                continue
            likely = font.shapes.get(key) if key is not None else None
            if code == PAIR:
                pairs = [(far, sign) for far, sign in likely or [] if sign in JOINED.values()]
                if pairs:
                    run[at] = (unicodedata.normalize("NFKC", min(pairs)[1]), *run[at][1:])
            elif char == "¤":
                if any(sign == "€" and far < 0.35 for far, sign in likely or []):
                    run[at] = ("€", *run[at][1:])
            elif char == "\ufffd":
                char = likely[0][1] if likely and likely[0][0] == 0 and likely[0][1] in "▪•✓" else sure(likely)
                if not char and font.name and picture is not None and key is not None:
                    char = self.same_shape(textpage, n, font, picture, scale, corner, height)
                if not font.name and code in (*TEX_CODES, 27):
                    told = {sign: far for far, sign in likely or []}
                    if code == 13 and told.get("c", 9) < min(0.35, told.get("ﬂ", 9)):
                        char = "c"
                    pair = [] if char == "c" else [s for s in (LATER_CODES.get(code), TEX_CODES.get(code)) if s]
                    if pair and char not in pair:  # joined letters look much alike
                        near = [(told[JOINED[s]], s) for s in pair if JOINED.get(s) in told]
                        char = min(near)[1] if near and min(near)[0] < 0.35 else char or pair[-1]
                if not font.name and code in HIGH_CODES and key is not None:
                    char = self.high_sign(textpage, n, run, at, code, sizes[id(run)]) or char
                if not font.name and code == 25 and char in ("l", "i", "I", "ı") and self.is_low(textpage, n, sizes[id(run)]):
                    char = "ı"  # an accent stands over it
                if char == "x" and font.math and likely[0][0] + 0.05 > next((far for far, s in likely if s == "×"), 9):
                    char = "×"
                if char and code == HIDDEN:
                    hidden[obj].append((run, at, char))
                elif char:
                    self.seen_objects.add(obj)
                    run[at] = (char, *run[at][1:])
                elif code == HIDDEN:
                    maths[obj] = font.math
                    hidden[obj].append((run, at, " "))
                elif not font.math:
                    unknown += 1
            elif code >= 192 and code < 256 and not font.name:
                if not self.believable():
                    unknown += 1
            elif self.under_letter(font, char, likely):
                run[at] = (self.under_letter(font, char, likely), *run[at][1:])
            elif font.disguised():
                told = {sign: far for far, sign in likely or []}
                if likely and likely[0][0] < 0.23 and told.get(char, 9) - likely[0][0] > 0.08:
                    char = likely[0][1]
                    if char.isascii() and char.isalnum() and not font.name:
                        unknown += 1
                    run[at] = (char, *run[at][1:])
                elif char in FALSE_SIGNS and font.name:
                    run[at] = (FALSE_SIGNS[char], *run[at][1:])
            elif not font.name and not self.believable():
                unknown += 1
        for obj, letters in hidden.items():
            whole = obj in self.seen_objects or all(char != " " for _, _, char in letters)
            if whole:
                self.seen_objects.add(obj)
            for run, at, char in letters:  # a formula read only in part is better kept as a picture
                if whole and char == " " and not maths[obj]:
                    char, unknown = "\ufffd", unknown + 1
                run[at] = (char if whole else " ", *run[at][1:])
        return unknown

    @staticmethod
    def under_letter(font, char, likely):
        """The Greek letter or sign that a small font of signs gives the number of a Latin letter, or None."""
        if char not in UNDER_LETTERS or not likely or not DISGUISED.match(font.name) or len(font.shapes) > 8 and not font.disguised():
            return None
        far = {sign: distance for distance, sign in likely}
        own = far.get(char, 9)
        best, sign = min((far.get(LOOKS.get(s, s), 9), s) for s in UNDER_LETTERS[char])
        if own > 0.28 and best < 0.45 and (best <= own and best < likely[0][0] + 0.08 or best < own - 0.3):
            return sign
        return "Δ" if char == "D" and own > 0.3 and len(font.shapes) == 1 else None

    def same_shape(self, textpage, n, font, picture, scale, corner, height):
        """The letter that looks exactly like letter n and is printed on the same page in a font of the same name, or None."""
        raw = self.raw
        a, b, c, d, x, y = (ctypes.c_double() for _ in range(6))

        def place(k):
            """(size, box around the place of the letter) in the unit of the page."""
            if not raw.FPDFText_GetCharBox(textpage, k, a, b, c, d) or not raw.FPDFText_GetCharOrigin(textpage, k, x, y):
                return None
            return raw.FPDFText_GetFontSize(textpage, k), a.value - x.value, c.value - y.value, b.value - x.value, d.value - y.value

        def cut():
            left, top = (a.value - corner[0]) * scale, (height - d.value + corner[1]) * scale
            return picture.crop((round(left) - 1, round(top) - 1, round(left + (b.value - a.value) * scale) + 1,
                                 round(top + (d.value - c.value) * scale) + 1))
        if self.known_page != self.page_number:
            self.known_page, self.known = self.page_number, defaultdict(dict)
            for k in range(min(raw.FPDFText_CountChars(textpage), 20_000)):
                code = raw.FPDFText_GetUnicode(textpage, k)
                if 32 < code < 0x2000 and raw.FPDFText_HasUnicodeMapError(textpage, k) != 1 and (found := place(k)):
                    self.known[self.font(textpage, k).name].setdefault((chr(code), tuple(round(v, 1) for v in found)), cut())
        own = place(n)
        if not own:
            return None
        shape, best = cut(), {}
        for (char, there), other in self.known[font.name].items():
            if all(abs(p - q) < 0.02 * own[0] + 0.06 for p, q in zip(own, there)):
                same = other.resize(shape.size) if other.size != shape.size else other
                far = ImageStat.Stat(ImageChops.difference(shape, same)).mean[0] / 255
                best[char] = min(far, best.get(char, 9))
        order = sorted(best, key=best.get)
        return order[0] if order and best[order[0]] < 0.09 and (len(order) < 2 or best[order[1]] > 1.4 * best[order[0]] + 0.01) else None

    def is_low(self, textpage, n, size):
        a, b, c, d = (ctypes.c_double() for _ in range(4))
        return bool(self.raw.FPDFText_GetCharBox(textpage, n, a, b, c, d)) and d.value - c.value < 0.55 * size

    def high_sign(self, textpage, n, run, at, code, size):
        """An accent or a quotation mark of a TeX font without a name: small and high above the line. Else ""."""
        raw = self.raw
        a, b, c, d, x, y = (ctypes.c_double() for _ in range(6))
        if not raw.FPDFText_GetCharBox(textpage, n, a, b, c, d) or not raw.FPDFText_GetCharOrigin(textpage, n, x, y) or \
                c.value - y.value < 0.36 * size or not 0 < d.value - c.value < 0.42 * size:
            return ""
        char = HIGH_CODES[code]
        middle = (run[at][1] + run[at][2]) / 2
        if char in ALONE and len(run) > 1 and not any(
                k != at and c[0].isalpha() and abs((c[1] + c[2]) / 2 - middle) < 0.33 * size for k, c in enumerate(run[max(0, at - 3):at + 4], max(0, at - 3))):
            return ALONE[char]
        return ACCENTS.get(char, char) if char in "´¨¯" else char  # these three could be taken for Russian letters later on

    def believable(self):
        """True if the letters of fonts without a name make words: their numbers are then those of the usual letters."""
        if self.plain_codes is None:
            words = Counter()
            for number in range(min(len(self.doc), 12)):
                fb2_cancel.check()
                textpage = self.doc[number].get_textpage()
                text = textpage.get_text_range()
                if text.count("\r") < 0.8 * len(text):
                    words.update(re.findall(r"[^\W\d_]+", text.lower()))
            total = sum(words.values())
            usual = sum(words[w] for w in COMMON_WORDS)
            russian = sum(times for w, times in words.items() if re.fullmatch("[à-ÿ]{3,}", w))
            self.russian_codes = russian > 20 and russian > 0.3 * total
            self.plain_codes = total > 0 and (usual > 0.08 * total or self.russian_codes or like_words(words))
        return self.plain_codes

    def shown(self, turn, x, y):
        """The place on the page as it is shown."""
        w, h = self.raw_size
        return (y, w - x) if turn == 90 else (w - x, h - y) if turn == 180 else (h - y, x)

    def turned(self, turn, x, y, box):
        """Coordinates of a page that is shown turned."""
        points = [self.shown(turn, *corner) for corner in ((box.left, box.bottom), (box.right, box.top))]
        nx, ny = self.shown(turn, x, y)
        return nx, ny, min(p[0] for p in points), max(p[0] for p in points)

    @staticmethod
    def cut_tails(runs):
        """A slanted f reaches over the space after it: let it end where the next letter of its word usually begins."""
        for run, font, size in runs:
            for a, b in zip(run, run[1:]):
                if a[0] == "f" and font.italic and b[0].isalpha() and b[0] not in "fj":
                    font.steps[round((b[1] - a[1]) / size, 2)] += 1
        for run, font, size in runs:
            step = next(iter(font.steps.most_common(1)), None) if font.italic else None
            if step and step[1] > 2 and 0.15 < step[0] < 0.45:
                for n, c in enumerate(run):
                    double = any(b[0] == "f" and abs(b[1] - c[1]) < 0.42 * size for b in (*run[max(0, n - 1):n], *run[n + 1:n + 2]))
                    if c[0] == "f" and not double and c[2] - c[1] < 1.2 * font.narrow.get(102, 9) * size:  # "ff" can be one sign
                        run[n] = (c[0], c[1], min(c[2], c[1] + step[0] * size), *c[3:])

    @staticmethod
    def split_run(run, font, size):
        gaps = [b[1] - a[2] for a, b in zip(run, run[1:]) if a[0].strip() and b[0].strip()]
        spread = 0
        if len(gaps) >= 4:
            spread = max(0, sorted(gaps)[len(gaps) // 4])  # letters set apart: the usual gap is no space
        limit = 0.16 * size + spread * 1.3
        wide, hidden = [g for g in gaps if g > limit], False
        if wide:
            limit = min(limit, max(0.09 * size + spread * 1.3, 0.5 * median(wide)))
        if len(gaps) >= 8 and font.italic:  # the boxes of slanted letters can reach over the next letter, and so hide a space
            usual, high = median(gaps), sorted(gaps)[int(0.8 * len(gaps))]
            if usual < -0.15 * size and high - usual < 0.04 * size:
                limit, hidden = usual + 0.2 * size, True
        narrow = limit / size * 0.98 if limit < 0.16 * size and not hidden else hidden
        after_f = usual if hidden else 0  # its box was cut already, so the next letter does not reach into it
        out, letters = [], []

        def step(letter):
            """How far the next letter of a slanted font usually begins after this one, or None."""
            if not font.italic or hidden or not hasattr(font, "steps_of") or letter[1:] in getattr(font, "pairs", ()):
                return None
            known = sorted(font.steps_of.get(letter[0], ()))
            return known[len(known) // 4] * size if len(known) > 3 else None

        def close(space):
            if letters:
                parts = [[]]
                for c, after in zip(letters, letters[1:] + [None]):
                    parts[-1].append(c[0])
                    if after and c[0] in ACCENTS and (c[1] + c[2]) / 2 < after[1] - 0.08 * size and not (
                            # It does not stand over the letter ("the cow´s"), but "K´arm´an" and "K¨onig" are clear.
                            c[0] in "¨´" and after[0] in "aeiouAEIOU" and after[1] - c[2] < 0.03 * size and
                            not (c[0] == "´" and re.fullmatch("[cdjlmnst]|qu", "".join(x[0] for x in letters[:letters.index(c)])))):
                        parts.append([])
                word = Word("".join(accents("".join(part)) for part in parts), letters[0][1], max(c[2] for c in letters), letters[0][3],
                            size, font.bold, font.italic, font.math, space)
                if len(word.text) == sum(len(c[0]) for c in letters):
                    word.edges = [(c[1] + c[2]) / 2 - word.x0 for c in letters for _ in c[0]]
                out.append(word)
                letters.clear()
            elif out and space is True:
                out[-1].space = True
        for char in run:
            if not char[0].strip():
                # A space further away stands after a raised figure or a letter of another font: "x² and".
                close(True if not letters or char[1] - letters[-1][2] < 0.2 * size else narrow)
                continue
            usual_step = step(letters[-1]) if letters else None
            if letters and usual_step and char[1] - letters[-1][1] > usual_step + 0.17 * size + spread:
                a, x0, x1, y = letters[-1]
                letters[-1] = a, x0, max(x0 + 0.1, min(x1, x0 + usual_step)), y
                close(True)
            elif letters and char[1] - letters[-1][2] > limit - (after_f if letters[-1][0] == "f" else 0):
                close(narrow)  # what stands in the gap can be a letter of another font
            letters.append(char)
        if letters and letters[-1][2] - letters[-1][1] > (step(letters[-1]) or float("inf")) + 0.15 * size:  # its box reaches over a space after it
            a, x0, x1, y = letters[-1]
            letters[-1] = a, x0, max(x0 + 0.1, min(x1, x0 + step(letters[-1]))), y
        close(False)
        return out

    @staticmethod
    def whole_numbers(words):
        """Put small numbers together whose digits are written one by one, as in the marks of some notes."""
        usual = median([w.size for w in words]) if words else 0
        for k in range(len(words) - 1, 0, -1):
            a, b = words[k - 1], words[k]
            if a.size < 0.87 * usual and a.text.isdigit() and b.text.isdigit() and not a.space and a.tag is b.tag and \
                    abs(a.y - b.y) < 0.1 and abs(a.size - b.size) < 0.1 and abs(b.x0 - a.x1) < 0.1 * a.size:
                if a.edges and b.edges:
                    a.edges = a.edges + [b.x0 - a.x0 + x for x in b.edges]
                a.text, a.x1, a.space = a.text + b.text, b.x1, b.space
                del words[k]

    def without_spikes(self, obj, box, count):
        """The box of a drawn line. PDFium adds room for very long tips at its sharp corners, as in the curves of a chart, which are not drawn."""
        raw, m, width = self.raw, self.raw.FS_MATRIX(), ctypes.c_float()
        fill, stroke = ctypes.c_int(), ctypes.c_int()
        if not (raw.FPDFPath_GetDrawMode(obj, fill, stroke) and stroke.value and raw.FPDFPageObj_GetMatrix(obj, m) and
                raw.FPDFPageObj_GetStrokeWidth(obj, width)):
            return box
        x, y, xs, ys = ctypes.c_float(), ctypes.c_float(), [], []
        for n in range(count):
            segment = raw.FPDFPath_GetPathSegment(obj, n)
            if segment and raw.FPDFPathSegment_GetPoint(segment, x, y):
                xs.append(m.a * x.value + m.c * y.value + m.e), ys.append(m.b * x.value + m.d * y.value + m.f)
        if not xs:
            return box
        room = width.value * max(abs(m.a) + abs(m.c), abs(m.b) + abs(m.d))
        near = max(box[0], min(xs) - room), max(box[1], min(ys) - room), min(box[2], max(xs) + room), min(box[3], max(ys) + room)
        return near if max(abs(p - q) for p, q in zip(box, near)) > 2 * room + 1 and near[0] <= near[2] and near[1] <= near[3] else box

    def read_objects(self, page):
        """(horizontal lines, upright lines, drawings, pictures) of a page, as boxes."""
        raw = self.raw
        across, down, drawn, images = [], [], [], []
        left, points = [MAX_PAGE_OBJECTS], [100_000]
        a, b, c, d = (ctypes.c_float() for _ in range(4))
        m = raw.FS_MATRIX()
        shapes = pdf_shapes.Shapes(raw, self.placed)
        texts = under = 0  # pieces of text on the page, and those over which a picture as large as the page is laid
        self.dots = []  # small squares and dots, which can stand in front of the entries of a list
        wide, high = ctypes.c_uint(), ctypes.c_uint()

        def walk(count, get, holder, matrices, depth, windows):
            nonlocal texts, under
            for n in range(count):
                left[0] -= 1
                if left[0] < 0:
                    if left[0] == -1:
                        self.crowded.append(self.page_number + 1)
                    return
                if n % 2000 == 0:
                    fb2_cancel.check()
                obj = get(holder, n)
                kind = raw.FPDFPageObj_GetType(obj)
                texts += kind == raw.FPDF_PAGEOBJ_TEXT
                silent = kind == raw.FPDF_PAGEOBJ_TEXT  # letters that PDFium cannot tell are not in its text
                if silent and ctypes.cast(obj, ctypes.c_void_p).value in self.seen_objects:
                    continue
                if kind == raw.FPDF_PAGEOBJ_FORM:
                    if depth < 6 and raw.FPDFPageObj_GetMatrix(obj, m):
                        window = self.window(obj)
                        walk(raw.FPDFFormObj_CountObjects(obj), raw.FPDFFormObj_GetObject, obj,
                             [(m.a, m.b, m.c, m.d, m.e, m.f)] + matrices, depth + 1,
                             windows + [self.placed(window, matrices)] if window else windows)
                    continue
                if not raw.FPDFPageObj_GetBounds(obj, a, b, c, d):
                    continue
                box = (a.value, b.value, c.value, d.value)
                if kind == raw.FPDF_PAGEOBJ_PATH and (count := raw.FPDFPath_CountSegments(obj)) > 2 and points[0] >= count:
                    points[0] -= count
                    box = self.without_spikes(obj, box, count)
                window = self.window(obj)
                if window:
                    box = max(box[0], window[0]), max(box[1], window[1]), min(box[2], window[2]), min(box[3], window[3])
                    if box[0] > box[2] or box[1] > box[3]:
                        continue
                box = self.placed(box, matrices)
                for window in windows:
                    box = max(box[0], window[0]), max(box[1], window[1]), min(box[2], window[2]), min(box[3], window[3])
                w, h = box[2] - box[0], box[3] - box[1]
                if silent:
                    if w > 0.7 and h > 0.3 and raw.FPDFTextObj_GetTextRenderMode(obj) != 3:
                        self.silent.append(box)
                    continue
                if w > 0 and h > 0 and kind == raw.FPDF_PAGEOBJ_PATH:
                    fill, stroke = ctypes.c_int(), ctypes.c_int()
                    if raw.FPDFPath_GetDrawMode(obj, fill, stroke) and fill.value:
                        shapes.add(obj, box, matrices, functools.partial(common, box))
                flat = kind == raw.FPDF_PAGEOBJ_IMAGE and raw.FPDFImageObj_GetImagePixelSize(obj, wide, high) and wide.value == high.value == 1
                if self.look and kind == raw.FPDF_PAGEOBJ_IMAGE and min(w, h) < 2.5 and max(w, h) > 20 and wide.value * high.value < 1e6:
                    self.look.picture_line(obj, box)
                if w < 0 or h < 0 or w * h > 0.8 * self.width * self.height and (kind != raw.FPDF_PAGEOBJ_IMAGE or flat):
                    if self.look and kind == raw.FPDF_PAGEOBJ_PATH and w > 0.95 * self.width and h > 0.95 * self.height:
                        self.look.paper(obj)
                    continue
                if self.look and kind == raw.FPDF_PAGEOBJ_PATH:
                    self.look.drawing(obj, box, matrices)
                if 1.5 < w < 14 and 0.8 * w < h < 1.25 * w:
                    look = (wide.value, high.value) if kind == raw.FPDF_PAGEOBJ_IMAGE else self.colour(obj)
                    self.dots.append((box, (look, round(w)), flat or kind == raw.FPDF_PAGEOBJ_PATH and raw.FPDFPath_CountSegments(obj) in (4, 5)))
                if kind == raw.FPDF_PAGEOBJ_IMAGE and not flat:
                    if w * h > 0.75 * self.width * self.height and not raw.FPDFPageObj_HasTransparency(obj):
                        under = texts
                    if w > 6 and h > 6:
                        images.append((box, obj))
                    elif h < 2 < w:
                        across.append(box)
                    continue
                fill, stroke = ctypes.c_int(), ctypes.c_int()
                if kind == raw.FPDF_PAGEOBJ_PATH:
                    raw.FPDFPath_GetDrawMode(obj, fill, stroke)
                    if not fill.value and not stroke.value:
                        continue
                    if not stroke.value and h > 2 and w > 2:
                        r, g, bl, al = (ctypes.c_uint() for _ in range(4))
                        raw.FPDFPageObj_GetFillColor(obj, r, g, bl, al)
                        if min(r.value, g.value, bl.value) > 250 or al.value == 0:
                            continue  # white on white
                if h < 2.5 and w > 6 or h < 0.9 and w > 2.5:
                    across.append(box)
                elif w < 2.5 and h > 6:
                    down.append(box)
                else:
                    segments = raw.FPDFPath_CountSegments(obj) if kind == raw.FPDF_PAGEOBJ_PATH else 50
                    if segments in (4, 5) and stroke.value and not fill.value and w > 8 and h > 8:
                        x0, y0, x1, y1 = box
                        across.extend([(x0, y0, x1, y0 + .5), (x0, y1 - .5, x1, y1)])
                        down.extend([(x0, y0, x0 + .5, y1), (x1 - .5, y0, x1, y1)])
                    else:
                        frames = self.frames(obj, matrices) if 5 < segments <= 60 else None
                        if frames is None:
                            drawn.append((box, segments))
                        for x0, y0, x1, y1 in frames or ():
                            if y1 - y0 < 2.5:
                                across.append((x0, y0, x1, y1))
                            elif x1 - x0 < 2.5:
                                down.append((x0, y0, x1, y1))
                            else:
                                across.extend([(x0, y0, x1, y0 + .5), (x0, y1 - .5, x1, y1)])
                                down.extend([(x0, y0, x0 + .5, y1), (x1 - .5, y0, x1, y1)])
        walk(raw.FPDFPage_CountObjects(page), raw.FPDFPage_GetObject, page, [], 0, [])
        self.drawn_rows = shapes.rows()
        if under > 0.5 * texts:  # recognised text that lies under the picture of a scan
            self.page_hidden = max(self.page_hidden, self.page_letters)
        return across, down, drawn, images

    def colour(self, obj):
        """The colour with which a shape is filled."""
        parts = [ctypes.c_uint() for _ in range(4)]
        self.raw.FPDFPageObj_GetFillColor(obj, *parts)
        return tuple(p.value for p in parts)

    def put_signs(self, words, drawn, images):
        """Give the entries of lists the signs that are drawn in front of them. Returns what else is drawn."""
        signs = pdf_shapes.list_signs(self.dots, words, self.list_looks)
        for sign, box, behind in signs:
            words.append(Word(sign, box[0], box[2], behind.y, behind.size, False, False, False, False))
        gone = {box for _, box, _ in signs}
        return [d for d in drawn if d[0] not in gone], [i for i in images if i[0] not in gone]

    def placed(self, box, matrices):
        """A box of an object as a place on the page."""
        box = put(box, matrices)
        if self.turn:
            w, h = self.raw_size
            x0, y0, x1, y1 = box
            box = {90: (y0, w - x1, y1, w - x0), 180: (w - x1, h - y1, w - x0, h - y0), 270: (h - y1, x0, h - y0, x1)}[self.turn]
        return max(box[0], 0), max(box[1], 0), min(box[2], self.width), min(box[3], self.height)

    def frames(self, obj, matrices):
        """The boxes of a drawing that has only frames and straight lines, as around the cells of a table; else None."""
        raw = self.raw
        if raw.FPDFPageObj_GetType(obj) != raw.FPDF_PAGEOBJ_PATH:
            return None
        m, x, y = raw.FS_MATRIX(), ctypes.c_float(), ctypes.c_float()
        if not raw.FPDFPageObj_GetMatrix(obj, m):
            return None
        boxes, points = [], []
        for n in range(raw.FPDFPath_CountSegments(obj) + 1):
            segment = raw.FPDFPath_GetPathSegment(obj, n)
            kind = raw.FPDFPathSegment_GetType(segment) if segment else raw.FPDF_SEGMENT_MOVETO
            if kind == raw.FPDF_SEGMENT_MOVETO and points:
                if len(points) > 1:
                    boxes.append((min(a for a, b in points), min(b for a, b in points),
                                  max(a for a, b in points), max(b for a, b in points)))
                points = []
            if segment and raw.FPDFPathSegment_GetPoint(segment, x, y):
                point = m.a * x.value + m.c * y.value + m.e, m.b * x.value + m.d * y.value + m.f
                moved = abs(point[0] - points[-1][0]) + abs(point[1] - points[-1][1]) if points else 1
                if moved < 0.3:
                    continue  # a corner that is "rounded" by nothing
                if kind not in (raw.FPDF_SEGMENT_MOVETO, raw.FPDF_SEGMENT_LINETO) or \
                        points and min(abs(point[0] - points[-1][0]), abs(point[1] - points[-1][1])) > 0.5 or len(points) > 5:
                    return None
                points.append(point)
        boxes = [self.placed(b, [(1, 0, 0, 1, 0, 0)] + matrices) for b in boxes]
        return [b for b in boxes if max(b[2] - b[0], b[3] - b[1]) > 6]

    # ---------- pictures ----------
    def mirror(self, box):
        """The box on the mirrored page (see pdf_rtl), or back."""
        return self.width - box[2], box[1], self.width - box[0], box[3]

    def render(self, page, box, scale=None, room=1.5):
        """The part of the page inside box, with room points around it, as a picture of the book; its name or None."""
        if self.mirrored:
            box = self.mirror(box)
        x0, y0, x1, y1 = max(0, box[0] - room), max(0, box[1] - room), min(self.width, box[2] + room), \
            min(self.height, box[3] + room)
        if x1 - x0 < 2 or y1 - y0 < 2:
            return None
        scale = min(scale or 3, MAX_PICTURE_SIDE / max(x1 - x0, y1 - y0))
        bitmap = page.render(scale=scale, crop=(x0, y0, self.width - x1, self.height - y1), may_draw_forms=False)
        image = bitmap.to_pil().convert("RGB")
        out = io.BytesIO()
        colors, kind = image.getcolors(4096), "PNG"
        large = image.width * image.height > 1_000_000
        if colors is None:
            kind = "JPEG"
        elif max(abs(c[0] - c[1]) + abs(c[1] - c[2]) for _, c in colors) < 8:
            image = image.convert("L")
            if large:
                levels = few_greys(image.histogram(), 4)
                if levels and soft(image, levels):
                    levels = few_greys(image.histogram(), 16)
                if levels:
                    image = image.point(levels).quantize(16, dither=0)
                elif len(colors) > 64:
                    kind = "JPEG"  # a photograph without colours
        elif len(colors) <= 256:
            image = image.quantize(256, dither=0)  # the same colours, in a smaller file
        how = {"quality": 80 if large else 88, "optimize": True} if kind == "JPEG" else {"optimize": large}
        image.save(out, kind, dpi=(72 * scale, 72 * scale), **how)
        name = self.pictures.add(out.getvalue(), "picture")
        self.sizes[name] = x1 - x0, y1 - y0
        return name

    def render_alone(self, number, box, letters, ground):
        """(name, box) of a picture, clear between its lines, of what is drawn in a box on a page without all that stands around and behind it.
        letters: only the text there. ground: only what the picture under the whole page shows, if that is little. None if there is nothing."""
        raw, page = self.raw, self.doc[number]
        width, height = page.get_size()

        def choose(count, get, holder, matrices, depth):
            for n in range(count):
                obj = get(holder, n)
                kind, sides = raw.FPDFPageObj_GetType(obj), [ctypes.c_float() for _ in range(4)]
                if kind == raw.FPDF_PAGEOBJ_FORM and depth < 6:
                    m = raw.FS_MATRIX()
                    raw.FPDFPageObj_GetMatrix(obj, m)
                    choose(raw.FPDFFormObj_CountObjects(obj), raw.FPDFFormObj_GetObject, obj, [(m.a, m.b, m.c, m.d, m.e, m.f)] + matrices, depth + 1)
                    continue
                shown = raw.FPDFPageObj_GetBounds(obj, *sides)
                if shown:
                    x0, y0, x1, y1 = put([side.value for side in sides], matrices)
                    whole = (x1 - x0) * (y1 - y0) > 0.75 * width * height
                    if ground:
                        shown = whole and kind == raw.FPDF_PAGEOBJ_IMAGE
                    else:
                        shown = not whole and (kind == raw.FPDF_PAGEOBJ_TEXT) == letters and box[0] - 2 < (x0 + x1) / 2 < box[2] + 2 and \
                            box[1] - 2 < (y0 + y1) / 2 < box[3] + 2
                raw.FPDFPageObj_SetIsActive(obj, bool(shown))
        try:
            choose(raw.FPDFPage_CountObjects(page), raw.FPDFPage_GetObject, page, [], 0)
            scale = min(2 if ground else 4, MAX_PICTURE_SIDE / max(box[2] - box[0] + 3, box[3] - box[1] + 3))
            edges = max(0, box[0] - 1.5), max(0, box[1] - 1.5), max(0, width - box[2] - 1.5), max(0, height - box[3] - 1.5)
            image = page.render(scale=scale, crop=edges, fill_color=(255, 255, 255, 0), may_draw_forms=False, maybe_alpha=True, force_bitmap_format=raw.FPDFBitmap_BGRA
                                ).to_pil().convert("RGBA")
        finally:
            page.close()
        if ground:  # white paper shows nothing
            pale = image.convert("RGB").convert("L").point(lambda v: 0 if v > 244 else 255)
            image.putalpha(ImageChops.multiply(image.getchannel("A"), pale))
        alpha = image.getchannel("A")
        place = alpha.point(lambda v: 255 * (v > 20)).getbbox()
        if not place or ground and sum(alpha.histogram()[21:]) > 0.06 * image.width * image.height:
            return None
        image = image.crop(place)
        out = io.BytesIO()
        image.save(out, "PNG", dpi=(72 * scale, 72 * scale), optimize=True)
        name = self.pictures.add(out.getvalue(), "picture")
        top = height - edges[3]
        return name, (edges[0] + place[0] / scale, top - place[3] / scale, edges[0] + place[2] / scale, top - place[1] / scale)

    def is_ground(self, obj):
        """True if a picture as large as the page only gives it its colours."""
        raw = self.raw
        w, h = ctypes.c_uint(), ctypes.c_uint()
        if not raw.FPDFImageObj_GetImagePixelSize(obj, w, h) or w.value * h.value > 30_000_000:
            return False
        bitmap = raw.FPDFImageObj_GetBitmap(obj)
        if not bitmap:
            return False
        made = self.pdfium.PdfBitmap.from_raw(bitmap)  # frees the bitmap itself when it is no longer used
        return pdf_shapes.is_plain(made.to_pil())

    def image(self, page, box, obj):
        """The picture of an image object: its own JPEG file where that is all there is to it."""
        raw = self.raw
        if raw.FPDFImageObj_GetImageFilterCount(obj) == 1 and not self.turn:
            buf = ctypes.create_string_buffer(40)
            raw.FPDFImageObj_GetImageFilter(obj, 0, buf, 40)
            meta = raw.FPDF_IMAGEOBJ_METADATA()
            m = raw.FS_MATRIX()
            raw.FPDFPageObj_GetMatrix(obj, m)
            if buf.value == b"DCTDecode" and raw.FPDFImageObj_GetImageMetadata(obj, page, meta) and \
                    meta.colorspace in (1, 2, 4, 5, 7) and m.a > 0 and m.d > 0 and abs(m.b) + abs(m.c) < .01 and \
                    not raw.FPDFPageObj_HasTransparency(obj):
                size = raw.FPDFImageObj_GetImageDataRaw(obj, None, 0)
                if 0 < size < 64 * 1024 * 1024:
                    data = ctypes.create_string_buffer(size)
                    raw.FPDFImageObj_GetImageDataRaw(obj, data, size)
                    if data.raw[:2] == b"\xff\xd8":
                        name = self.pictures.add(data.raw, "picture")
                        self.sizes[name] = box[2] - box[0], box[3] - box[1]
                        return name
        w, h = ctypes.c_uint(), ctypes.c_uint()
        scale = 3
        if raw.FPDFImageObj_GetImagePixelSize(obj, w, h) and box[2] > box[0]:
            scale = min(max(w.value / (box[2] - box[0]), 1), 6)
        return self.render(page, box, scale, 0)

    # ---------- one page ----------
    def read_page(self, number):
        raw = self.raw
        self.page_number = number
        page = self.annots.read(self.doc[number], number)
        self.turn = page.get_rotation()
        self.width, self.height = page.get_size()
        self.raw_size = (self.height, self.width) if self.turn in (90, 270) else (self.width, self.height)
        # Positions are counted from the corner of the visible part of the page.
        self.page_hidden = 0
        self.seen_objects, self.silent = set(), []
        pieces, marked_tables = self.own_marks.read(page)
        self.tags = self.own_marks.objects(page, pieces)
        self.cut_objects = self.cut_in_forms(page)
        textpage = page.get_textpage()
        lying = self.sideways
        counted = self.letters, self.unknown
        self.lying, self.slants = Counter(), Counter()
        words = self.read_words(page, textpage, self.turn)
        slant, leaning = self.slants.most_common(1)[0] if self.slants else (0, 0)
        if leaning > 20 and leaning > 0.5 * sum(len(w.text) for w in words) and not self.lying:
            # The whole page leans, as a scanned page does: lay all of it flat at once.
            self.letters, self.unknown = counted
            self.seen_objects, self.silent, self.slants, self.skew = set(), [], Counter(), slant
            try:
                words = self.read_words(page, textpage, self.turn)
            finally:
                self.skew = None
        mirrored = pdf_rtl.is_mirrored(words)
        self.mirrored = bool(mirrored)
        crop = page.get_cropbox()
        if mirrored is not None:
            shift = crop[0] if (abs(crop[0]) > 1 or abs(crop[1]) > 1) and not self.turn else 0
            self.letters, self.unknown = counted
            self.seen_objects, self.silent, self.page_hidden = set(), [], 0
            self.sideways, self.lying, self.slants = lying, Counter(), Counter()
            self.moved = pdf_rtl.places(raw, textpage, self.width + 2 * shift if mirrored else None,
                                        functools.partial(self.turned, self.turn) if self.turn else None)
            try:
                words = self.read_words(page, textpage, self.turn)
            finally:
                self.moved = None
        way, count = self.lying.most_common(1)[0] if self.lying else (0, 0)
        if count > 300 and count > 2 * sum(len(w.text) for w in words) and not self.turned_once:
            # Most of the page, such as a wide table, is printed sideways: read it like that.
            textpage.close()
            page.set_rotation((self.turn - way) % 360)
            page.close()
            self.letters, self.unknown = counted
            self.sideways = lying
            self.turned_once = True
            try:
                return self.read_page(number)
            finally:
                self.turned_once = False
        aside = (self.turn - way) % 360 if count > 300 and not self.turned_once else None
        self.whole_numbers(words)
        across, down, drawn, images = self.read_objects(page)
        self.frame = self.turn, self.raw_size, 0, 0
        if (abs(crop[0]) > 1 or abs(crop[1]) > 1) and not self.turn:
            dx, dy = crop[0], crop[1]
            self.frame = self.turn, self.raw_size, dx, dy
            for w in words:
                w.x0, w.x1, w.y = w.x0 - dx, w.x1 - dx, w.y - dy

            def move(b):
                return b[0] - dx, b[1] - dy, b[2] - dx, b[3] - dy
            across, down = [move(b) for b in across], [move(b) for b in down]
            drawn, images = [(move(b), s) for b, s in drawn], [(move(b), o) for b, o in images]
            self.silent = [move(b) for b in self.silent]
            self.drawn_rows = [(move(b), n) for b, n in self.drawn_rows]
            self.dots = [(move(b), look, square) for b, look, square in self.dots]
        if self.mirrored:
            across, down = [self.mirror(b) for b in across], [self.mirror(b) for b in down]
            drawn, images = [(self.mirror(b), s) for b, s in drawn], [(self.mirror(b), o) for b, o in images]
            self.silent = [self.mirror(b) for b in self.silent]
            self.drawn_rows = [(self.mirror(b), n) for b, n in self.drawn_rows]
            self.dots = [(self.mirror(b), look, square) for b, look, square in self.dots]
        if self.look:
            dx, dy = self.frame[2:]

            def place(b):
                b = b[0] - dx, b[1] - dy, b[2] - dx, b[3] - dy
                return self.mirror(b) if self.mirrored else b
            self.look.drawn(number, place if dx or dy or self.mirrored else None)
        words = [w for w in words if -2 < w.x1 and w.x0 < self.width + 2 and -2 < w.y < self.height + 2]
        self.page_letters = sum(len(w.text) for w in words)
        self.read_links(page, words)
        area = self.width * self.height
        drawn, images = self.put_signs(words, drawn, images)
        full = [i for i in images if (i[0][2] - i[0][0]) * (i[0][3] - i[0][1]) > 0.75 * area]
        if full and 0 < self.page_letters <= 200 and not self.page_hidden:
            grounds = [i for i in full if self.is_ground(i[1])]  # they only colour the page
            full, images = [i for i in full if i not in grounds], [i for i in images if i not in grounds]
        items = []
        if self.page_letters and self.page_bad > 0.12 * self.page_letters and self.page_letters > 20 or len(self.silent) > 5000:
            self.unread.append(number + 1)
            self.sideways = lying
            name = self.render(page, (0, 0, self.width, self.height), 2)
            if name:
                items.append(Area("picture", (0, 0, self.width, self.height), number, name))
            return self.finish_page(page, textpage, items, [])
        seen = [b for b, _ in self.drawn_rows + drawn + images] + across + down + [
            (w.x0, w.y - 0.25 * w.size, w.x1, w.y + 0.8 * w.size) for w in words]
        if seen:
            self.covered[number] = (max(0, min(b[0] for b in seen)), max(0, min(b[1] for b in seen)),
                                    min(self.width, max(b[2] for b in seen)), min(self.height, max(b[3] for b in seen)))
        count = sum(n for _, n in self.drawn_rows)
        if count >= LEAST_DRAWN and self.page_letters < 30:
            name = self.render(page, self.covered[number], 3)
            if name:
                self.drawn_pages.append(number)
                self.drawn_letters += count
                self.sideways = lying
                items.append(Area("picture", self.covered[number], number, name))
                return self.finish_page(page, textpage, items, [])
        on_scan, images_of_scan = [], True
        shown = [common(b, (0, 0, self.width, self.height)) for b, _ in images]  # some scans are stored in strips
        if self.page_letters < 30 and (full or sum((b[2] - b[0]) * (b[3] - b[1]) for b in shown if b) > 0.75 * area):
            self.scans += 1
            self.scan_letters += self.letters - counted[0]  # counted as self.letters is, with the spaces
            self.covered[number] = 0, 0, self.width, self.height
        if full and self.page_hidden > 0.5 * max(1, self.page_letters):
            self.hidden += 1
            images = []
            pdf_scans.even_type(words)
            scale = min(1, (6e6 / area) ** 0.5)  # a sheet as large as a poster is looked at in less detail
            seen = pdf_scans.pictures(page.render(scale=scale, may_draw_forms=False).to_pil(), words, self.height, scale)
            on_scan = [Area("picture", box, number, name) for box in seen if (name := self.render(page, box))]
        elif full and self.page_letters > 200:
            images_of_scan = False
            images = [i for i in images if i not in full]  # a background under the text
        words = self.keep_silent(page, words)
        words = self.fractions(page, words, across)
        self.annots.give(number, words, self.on_page)
        pdf_annots.drawn_marks(words, self.join_rules(across + [b for b, _ in drawn if b[3] - b[1] < 4 < b[2] - b[0]], 4))
        rules = self.join_rules(across)
        if items := self.contents_page(page, words, number):
            self.finish_page(page, textpage, items, rules)
            return None
        charts = on_scan + self.find_box_charts(page, words, drawn, number) + self.find_bars(page, words, number)
        everything, words = words, [w for w in words if not any(inside(w, a) for a in charts)]
        if self.look:
            self.look.linked(words)
        edges = self.look.edge_boxes(number, drawn, across, down, words) if self.look else []
        in_edges = [w for w in words if any(inside_box(w, b) for b in edges)]  # they are no cells of the table beside them
        every = across, down, drawn, rules
        if edges:
            words = [w for w in words if not any(w is x for x in in_edges)]
            across, down = ([r for r in lines if not any(inside_box_of(r, b) for b in edges)] for lines in (across, down))
            rules = self.join_rules(across)
            drawn = [(b, n) for b, n in drawn if not any(inside_box_of(b, e) for e in edges)]
        tables = self.find_ruled_tables(words, across, down, images, drawn, number)
        ledgers = self.find_ledgers(words, tables, number)
        whole = [t for t in ledgers if all(len(row) == t.rows[0] for row in t.rows[1])]
        tables += [t for t in ledgers if t not in whole]
        frames = pdf_grid.frames(across, down)
        free = [f for f in frames if not any(touch(f, (t.x0, t.bottom, t.x1, t.top), -1) for t in tables)]
        if more := self.find_frame_charts(page, words, across + down, drawn, free, number):
            charts += more
            words = [w for w in words if not any(inside(w, a) for a in more)]
            tables = [t for t in tables if not any(touch((t.x0, t.bottom, t.x1, t.top), (a.x0, a.bottom, a.x1, a.top)) for a in more)]
        tables += [t for t in self.find_tables(page, words, rules, down, images, number, tables) if not self.frames_drawing(t, drawn)]
        tables += [t for t in self.find_loose_tables(page, words, rules, down, tables, number) if self.is_level(t)]
        # one without empty cells is only needed where the others find no table
        tables += [t for t in whole if not any(touch((t.x0, t.bottom, t.x1, t.top), (o.x0, o.bottom, o.x1, o.top)) for o in tables)]
        tables = [t for t in tables if id(t) in self.ledgers or not self.is_diagram(t, drawn) and not self.is_list(t)]
        tables = self.without_legends(tables, drawn, frames)
        if len(self.doc) < 4 and not self.mirrored:
            tables += self.find_fields(words, tables + charts, number)
        for table in [t for t in tables if id(t) not in self.ledgers]:
            self.fill_frame(table, tables, words, images, frames)
            self.open_head(table, [w for w in words if not any(inside(w, t) for t in tables)])
        tables = self.find_marked_tables(marked_tables, words, rules, down, images, tables, number)
        across, down, drawn, rules = every
        words = words + in_edges
        if aside is None and not self.mirrored and not self.beside_text and tables:
            dx, dy = self.frame[2:]
            for letter in self.turned_letters if dx or dy else ():
                letter.x, letter.y, letter.far = letter.x - dx, letter.y - dy, letter.far - dy
            self.sideways -= pdf_sideways.place(tables, self.turned_letters, self.join_rules(across, 4), down, words, Word)
        areas = tables + charts
        if self.beside_text:
            self.around(words, areas, number)
            words = []
        else:
            areas += self.find_pictures(page, everything, across, down, drawn, images, areas, number, frames)
            if not self.page_hidden:
                areas += self.find_drawn_text(page, everything, areas, number)
            areas = self.join_pictures(page, everything, areas, number)
        if self.look:
            self.look.keep_rest(number, drawn, images, areas, bool(full) and not images_of_scan)
        words = [w for w in words if not any(inside(w, a) for a in areas)]
        self.bars = self.title_bars(words, drawn, across, down)
        items = self.layout(page, words, areas, number)
        self.join_numbers(items)
        self.finish_page(page, textpage, items, rules)
        if aside is not None:
            self.read_aside(number, aside, count)

    def contents_page(self, page, words, number):
        """What is on a page with a printed table of contents whose page numbers stand in front of the names, or None."""
        if self.contents_before != number - 1 and not any(
                CONTENTS.match(" ".join(w.text for w in row).strip(" :.")) for row in pdf_contents.rows_of(words)[:5]):
            return None
        found = pdf_contents.entries(words)
        if not found:
            return None
        self.contents_before = number
        listed, above, under = found
        items = self.layout(page, above, [], number) if above else []
        self.columns += 1
        for line in (Line(part, number) for part in listed):
            line.left, line.right, line.pitch, line.column = line.x0, line.x1, 1.25 * line.size, (number, self.columns)
            items.append(line)
        return items + (self.layout(page, under, [], number) if under else [])

    @staticmethod
    def join_numbers(items):
        """The large number of a chapter that stands beside its name becomes the first word of the name."""
        lines = [i for i in items if isinstance(i, Line)]
        for line in lines:
            w = line.words[0]
            rest = line.words[1:]
            if not re.fullmatch(r"\d{1,3}|[IVXLC]{1,7}", w.text):
                continue
            name = [n for n in lines if n is not line and w.y - 0.6 * n.size < n.y < w.y + w.size and w.x1 + 0.3 * n.size < n.x0 < w.x1 + 8 * n.size]
            if rest and rest[0].x0 > w.x1 + 0.3 * rest[0].size:
                name.append(line)
            if not name or not all(1.5 * n.words[-1].size < w.size for n in name) or len({n.words[-1].size for n in name}) > 1:
                continue
            first = max(name, key=lambda n: n.y)
            if not re.search(r"[^\W\d_]{2}", first.text) or first is line:
                continue
            line.words = rest
            w.size, w.y, w.space, w.raised = first.size, first.y, True, ""
            first.words.insert(0, w)
            first.settle()
            if rest:
                line.settle()
            else:
                items.remove(line)

    def read_aside(self, number, turn, count):
        """A table printed sideways on a page with other text goes after that text."""
        page = self.doc[number]
        page.set_rotation(turn)
        page.close()
        kept = self.letters, self.unknown, self.sideways, self.page_letters, self.page_bad
        self.turned_once = self.beside_text = True
        try:
            self.read_page(number)
        finally:
            self.turned_once = self.beside_text = False
            self.letters, self.unknown, self.sideways, self.page_letters, self.page_bad = kept
        tables = [i for i in self.pages.pop().items if isinstance(i, Area) and i.kind == "table"]
        if tables:
            self.sideways -= sum(len(w.text) for t in tables for line in t.before + t.after for w in line.words) + sum(
                len(w.text) for t in tables for row in t.rows[1] for cell in row.values() for w in cell[1] if w)
            self.pages[-1].items.extend(tables)

    def around(self, words, tables, number):
        """Give the tables of a page that is read sideways their title and the notes under them."""
        words = [w for w in words if not any(inside(w, t) for t in tables)]
        for table in tables:
            own = [w for w in words if table.x0 - 5 < (w.x0 + w.x1) / 2 < table.x1 + 5]
            for lines, end, way in (table.before, table.top, 1), (table.after, table.bottom, -1):
                near, last = [], end
                for w in sorted((w for w in own if (w.y - end) * way > -0.3 * w.size), key=lambda w: way * w.y):
                    if abs(w.y - last) > 3.5 * w.size:
                        break
                    near.append(w)
                    last = w.y
                if near:
                    out = []
                    self.column(self.pieces(near), [], out, number)
                    lines += out[0]
                    for line in lines:
                        line.column = number, 1000 + way  # a column of its own
                    gone = set(map(id, near))
                    words = [w for w in words if id(w) not in gone]
                    own = [w for w in own if id(w) not in gone]

    def keep_silent(self, page, words):
        """Signs that have no meaning in the file, as formulas made in Word often have, become small pictures
        in the line where they stand."""
        marked = [w for w in words if fb2_bidi.RTL.search(w.text)]  # vowel marks that the file tells with their letter
        self.silent = [b for b in self.silent if not any(
            w.x0 - 2 < (b[0] + b[2]) / 2 < w.x1 + 2 and w.y - 0.5 * w.size < (b[1] + b[3]) / 2 < w.y + w.size for w in marked)]
        if self.silent and not self.turn and len(self.silent) < 2000 and self.width * self.height < 2e6:
            picture = page.render(scale=4, grayscale=True, may_draw_forms=False).to_pil().convert("L")

            def inked(b):
                x0, y0, x1, y1 = (round(v * 4) for v in (b[0], self.height - b[3], b[2], self.height - b[1]))
                low, high = picture.crop((x0 + 1, y0, max(x0 + 2, x1 - 1), max(y0 + 1, y1))).getextrema()
                return high - low > 20
            self.silent = [b for b in self.silent if inked(b)]
        if not self.silent:
            return words
        out, gone = [], set()
        usual = median([w.size for w in words]) if words else 10
        wide = [(b[0] - 5, b[1] - 1.5, b[2] + 5, b[3] + 1.5) for b in self.silent]
        parts = [(b[0] + 5, b[1] + 1.5, b[2] - 5, b[3] - 1.5) for b, _ in clusters(wide, 0)]
        for _ in range(3):  # parts beside each other without a word between them are one formula
            parts.sort()
            joined = []
            for b in parts:
                for k, a in enumerate(joined):
                    shared = min(a[3], b[3]) - max(a[1], b[1])
                    if shared > 0.4 * min(a[3] - a[1], b[3] - b[1]) and b[0] - a[2] < 22 and a[0] - b[2] < 22 and not any(
                            a[2] - 1 < (w.x0 + w.x1) / 2 < b[0] + 1 and max(a[1], b[1]) - 2 < w.y + 2 < min(a[3], b[3]) + 2
                            and len(w.text) > 1 for w in words):
                        joined[k] = union(a, b)
                        break
                else:
                    joined.append(b)
            parts = joined
        for box in parts:
            if box[2] - box[0] > 0.9 * self.width and box[3] - box[1] > 0.5 * self.height:
                continue
            for _ in range(2):
                for w in words:
                    if id(w) not in gone and box[0] - 2 <= (w.x0 + w.x1) / 2 <= box[2] + 2 and \
                            box[1] - 1 <= w.y + 0.3 * w.size <= box[3] + 1 and \
                            (len(w.text) < 4 or w.math or w.x0 > box[0] - 1 and w.x1 < box[2] + 1):
                        gone.add(id(w))
                        box = union(box, (w.x0, w.y - 0.2 * w.size, w.x1, w.y + 0.75 * w.size))
            name = self.render(page, box, 4)
            if not name:
                self.unknown += 1
                continue
            near = [w for w in words if id(w) not in gone and box[1] - 2 <= w.y <= box[3] and
                    (abs(w.x0 - box[2]) < 40 or abs(box[0] - w.x1) < 40)]
            level = min(near, key=lambda w: abs(w.y - (box[1] + 0.25 * usual))) if near else None
            word = Word("\ufffc", box[0], box[2], level.y if level else box[1] + 0.25 * usual, level.size if level else usual,
                        False, False, False, True)
            word.picture, word.box = name, box
            self.depths[name] = word.y - max(0, box[1] - 1.5)
            self.formula_pictures += 1
            out.append(word)
        return [w for w in words if id(w) not in gone] + out

    def fractions(self, page, words, across):
        """Fractions and roots inside a line, found by their bars, become small pictures in that line."""
        bars = [b for b in across if 2 < b[2] - b[0] < 0.25 * self.width]
        if len(bars) > 3000 or not any(w.math for w in words):
            return words
        pieces, last = set(), None  # of a longer line that is drawn in parts
        for b in sorted(across, key=lambda b: (round(b[1]), b[0])):
            if last and round(b[1]) == round(last[1]) and last[0] + 2 < b[0] < last[2] + 0.8 and b[2] > last[2] + 2:
                pieces.update((last, b))
            last = b
        bars = [b for b in bars if b not in pieces]
        rows = sorted(words, key=lambda w: w.y)
        heights = [w.y for w in rows]
        found, roots = self.piles(rows, heights), set()
        for x0, y0, x1, y1 in bars:
            y = (y0 + y1) / 2
            near = rows[bisect_left(heights, y - 16):bisect_right(heights, y + 12)]
            over = [w for w in near if w.x0 < x1 - 0.5 and w.x1 > x0 + 0.5]
            root = [w for w in near if "√" in w.text and abs(w.x1 - x0) < 2.5 and -4 < w.y - y < 14]
            over = [w for w in over if w not in root]
            above = [w for w in over if 0 <= w.y - y < 0.75 * w.size]
            below = [w for w in over if 0 < y - w.y < (1.15 if w.size > 8.5 or not w.math else 1.45) * w.size and w not in above]
            exact = below and sum(len(w.text) for w in below) < 8 and all(w.math or w.size < 8.5 for w in below) and \
                any(w.math and 0.55 * w.size < y - w.y < w.size for w in below) and abs(min(w.x0 for w in below) - x0) < 2.5 and abs(max(w.x1 for w in below) - x1) < 2.5
            if (root or exact) and any(w.x0 < x0 - 2.5 or w.x1 > x1 + 2.5 or root and not w.math for w in above):
                above = []  # the line above
            if not all(w.x0 > x0 - 2.5 and w.x1 < x1 + 2.5 for w in above + below):
                continue
            if exact and not above and not root:
                if len(below) == 1 and len(below[0].text) == 1 and below[0].text.isalpha():
                    below[0].text += "\u0304"
                    continue
                root = below  # a line over several letters
                below = below[:]
            if not below or not (above or root) or sum(len(w.text) for w in above + below) > 40:
                continue
            if not any(w.math for w in above + below + root) and not all(
                    re.match(r"^[\d.,+−-]+$", w.text) or w.italic and len(w.text) < 4 for w in above + below):
                continue
            if max(w.x1 for w in above + below + root) - min(w.x0 for w in above + below + root) < 0.8 * (x1 - x0) - 3:
                continue  # a line between the rows of a table
            parts = above + below + [w for w in root if w not in below]
            box = (min([x0] + [w.x0 for w in parts]), min(w.y - 0.25 * w.size for w in below),
                   max([x1] + [w.x1 for w in parts]), max([y + 1] + [w.y + 0.75 * w.size for w in above]))
            found.append(box)
            roots.update(id(w) for w in root if "√" in w.text)
        gone, out = set(), []
        for box, _ in clusters(found, 0.5):
            for w in rows[bisect_left(heights, box[1]):bisect_right(heights, box[3])]:  # a power of the whole
                if box[3] - box[1] > 2 * w.size and -0.5 < w.x0 - box[2] < 0.3 * w.size and w.y > (box[1] + box[3]) / 2 and len(w.text) < 4:
                    box = union(box, (w.x0, w.y, w.x1, w.y + 0.75 * w.size))
            inner = [w for w in words if id(w) not in gone and box[0] - 1 <= (w.x0 + w.x1) / 2 <= box[2] + 1 and
                     box[1] - 1 <= w.y + (0 if id(w) in roots else 0.25 * w.size) <= box[3] + 1]
            name = self.render(page, box, 4)
            if not inner or not name:
                continue
            gone.update(map(id, inner))
            near = [w for w in words if id(w) not in gone and box[1] - 1 <= w.y <= box[3] and
                    (abs(w.x0 - box[2]) < 60 or abs(box[0] - w.x1) < 60)]
            size = max([w.size for w in near] or [w.size for w in inner])
            near = [w for w in near if w.size > 0.95 * size]
            level = min(near, key=lambda w: min(abs(w.x0 - box[2]), abs(box[0] - w.x1))).y if near else (box[1] + box[3]) / 2 - 0.25 * size
            word = Word("\ufffc", box[0], box[2], level, size, False, False, True, False)
            word.picture, word.box = name, box
            self.depths[name] = word.y - max(0, box[1] - 1.5)
            self.formula_pictures += 1
            out.append(word)
        return [w for w in words if id(w) not in gone] + out

    def piles(self, rows, heights):
        """Boxes of the parts of formulas that cannot be written with one index and one power: indices of indices,
        and letters above each other in large brackets."""
        found = []

        def near(w, up, down):
            return rows[bisect_left(heights, w.y - down):bisect_right(heights, w.y + up)]
        for w in rows:
            if w.box and w.text in ("(", "[", "{", "|", "‖", "⟨", "⌊", "⌈") and w.box[3] - w.box[1] > 1.15 * w.size:
                size = w.size
                same = [v for v in near(w, 0.5 * size, 0.5 * size) if v is not w and v.box and v.x0 > w.x0 and v.x0 - w.x1 < 12 * size and
                        v.text.strip(",.") in (")", "]", "}", "|", "‖", "⟩", "⌋", "⌉")]
                if not same:
                    continue
                end = min(same, key=lambda v: v.x0)
                inner = [v for v in near(w, 1.5 * size, 1.5 * size) if v.x0 > w.x1 - 1 and v.x1 < end.x0 + 1 and
                         w.box[1] - 1 < v.y + 0.2 * v.size < w.box[3] + 1]
                off = [v for v in inner if abs(v.y - w.y) > 0.22 * size]
                if off and (len(off) == len(inner) or any(v.size > 0.85 * size for v in off)):
                    found.append(union(w.box, end.box))
            if w.box and w.text in ("ˆ", "˜"):
                under = [v for v in near(w, 0, 1.2 * w.size) if v is not w and v.x0 < w.x1 and v.x1 > w.x0 and v.y < w.box[1]]
                if under and len(under) < 5:
                    found.append((min(v.x0 for v in under), min(v.y - 0.25 * v.size for v in under), max(v.x1 for v in under), w.box[3]))
        for w in rows:
            if not w.math and not w.text.isdigit() and not (w.italic and len(w.text) < 3) or w.size > 8 or w.picture:
                continue
            beside = [v for v in near(w, w.size, w.size) if -0.3 * v.size < w.x0 - v.x1 < 0.3 * v.size]
            script = [v for v in beside if 1.15 * w.size < v.size < 1.6 * w.size and v.y != w.y]
            for v in script:
                bases = [u for u in near(v, 0.8 * v.size, 0.8 * v.size) if u.size > 1.25 * v.size and u.x0 < v.x0 and v.x0 - u.x1 < 6 * v.size and
                         0.1 * v.size < abs(u.y - v.y)]
                if not bases or not (v.math or w.math or v.italic):
                    continue
                base = max(bases, key=lambda u: u.x1)
                parts = [base] if len(base.text) < 7 and v.x0 - base.x1 < 0.3 * base.size else []
                edge = max(w.x1, v.x1)
                small = sorted((u for u in near(base, 0.9 * base.size, 0.6 * base.size) if u.size < 0.82 * base.size and u.x0 > base.x1 - 0.2 * base.size),
                               key=lambda u: u.x0)
                for u in small:
                    if u.x0 - max([p.x1 for p in parts] or [v.x1]) < 0.3 * v.size or u is w or u is v:
                        parts.append(u)
                if v in parts and w in parts and len(parts) < 25:
                    found.append((min(u.x0 for u in parts), min(u.y - 0.25 * u.size for u in parts),
                                  max(edge, max(u.x1 for u in parts)), max(u.y + 0.75 * u.size for u in parts)))
                break
        return found

    def finish_page(self, page, textpage, items, rules):
        self.pages.append(SimplePage(self.width, self.height, items, rules, self.frame, self.mirrored))
        textpage.close()
        page.close()

    def page_links(self, page):
        """[(box as a place in the file, target)] of the links of a page."""
        raw = self.raw
        pos, link = ctypes.c_int(0), raw.FPDF_LINK()
        rect = raw.FS_RECTF()
        found = []
        while raw.FPDFLink_Enumerate(page, pos, link):
            if len(found) >= MAX_PAGE_LINKS:
                self.many_links.append(self.page_number + 1)
                break
            target = self.link_target(link)
            if target and raw.FPDFLink_GetAnnotRect(link, rect):
                found.append(((rect.left, rect.bottom, rect.right, rect.top), target))
        return found

    def on_page(self, box):
        """A box as a place in the file as a box on the page as it is read."""
        (x0, y0), (x1, y1) = shown_at(self.frame, *box[:2]), shown_at(self.frame, *box[2:])
        place = min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)
        return self.mirror(place) if self.mirrored else place

    def read_links(self, page, words):
        """Give the words of the page the web addresses and the places in the file that they are links to."""
        links = self.annots.links.get(self.page_number)
        found = [(*self.on_page(box), target) for box, target in (self.page_links(page) if links is None else links)]
        ordered = sorted(words, key=lambda w: w.y + 0.2 * w.size)  # so that only the words at the height of a link are tried
        levels = [w.y + 0.2 * w.size for w in ordered]
        for x0, y0, x1, y1, target in found:
            first, last = bisect_left(levels, y0 - 2), bisect_right(levels, y1 + 1)
            self.tried += last - first
            if self.tried > 5_000_000:  # links laid over each other without end
                self.many_links.append(self.page_number + 1)
                break
            fb2_cancel.check()
            parts = [(w, *link_part(w, x0, x1)) for w in ordered[first:last] if w.x0 < x1 + 1 and w.x1 > x0 - 1]
            parts = [part for part in parts if part[1] < part[2]]
            if isinstance(target, Goal) and parts:
                target = target._replace(label="".join(w.text[a:b] for w, a, b in sorted(parts, key=lambda n: n[0].x0))[:60])
                self.goals[target] = None
            for part in parts:
                link_words(*part, target)
        self.part_marks(words)
        for w in words:
            w.edges = None

    def part_marks(self, words):
        """Marks of notes that are printed with letters such as ² and lead somewhere become words of their own."""
        pattern = re.compile(f"[{SMALL_DIGITS}]+")
        for w in words:
            if w.link and w.edges and pattern.search(w.text):
                self.small_marks = self.small_marks or any(
                    isinstance(link, Goal) and pattern.fullmatch(w.text[a:b])
                    for a, b, link in (w.link if isinstance(w.link, list) else [(0, len(w.text), w.link)]))
        if not self.small_marks:
            return
        out = []
        for w in words:
            spots = [m.span() for m in pattern.finditer(w.text)]
            if not spots or not w.edges or len(w.edges) != len(w.text):
                out.append(w)
                continue
            cuts = sorted({0, len(w.text), *(at for spot in spots for at in spot)})
            for a, b in zip(cuts, cuts[1:]):
                x0 = w.x0 + (w.edges[a - 1] + w.edges[a]) / 2 if a else w.x0
                x1 = w.x0 + (w.edges[b - 1] + w.edges[b]) / 2 if b < len(w.text) else w.x1
                part = Word(w.text[a:b], x0, x1, w.y, w.size, w.bold, w.italic, w.math, w.space if b == len(w.text) else False)
                links = w.link if isinstance(w.link, list) else [(0, len(w.text), w.link)] if w.link else []
                links = [(max(f, a) - a, min(t, b) - a, link) for f, t, link in links if f < b and t > a]
                part.tag = w.tag
                part.link = links[0][2] if links and links[0][:2] == (0, b - a) else links or None
                if (a, b) in spots:
                    part.text = part.text.translate(str.maketrans(SMALL_DIGITS, "0123456789"))
                    part.raised = "sup"
                out.append(part)
        words[:] = out

    def link_target(self, link):
        """The web address or the Goal of a link, or None."""
        raw = self.raw
        action = raw.FPDFLink_GetAction(link)
        kind = raw.FPDFAction_GetType(action) if action else 0
        if kind == raw.PDFACTION_URI:
            size = raw.FPDFAction_GetURIPath(self.doc, action, None, 0)
            if not 1 < size < 4000:
                return None
            buf = ctypes.create_string_buffer(size)
            raw.FPDFAction_GetURIPath(self.doc, action, buf, size)
            address = buf.value.decode("utf-8", "replace")
            return address if re.match(r"^(https?|ftp|mailto):", address, re.I) else None
        if kind not in (0, raw.PDFACTION_GOTO):
            return None  # another file or a program
        return self.goal(raw.FPDFLink_GetDest(self.doc, link) or action and raw.FPDFAction_GetDest(self.doc, action))

    def goal(self, dest):
        """The Goal of a destination of the file, or None."""
        raw = self.raw
        page = raw.FPDFDest_GetDestPageIndex(self.doc, dest) if dest else -1
        if not 0 <= page < len(self.doc):
            return None
        has_x, has_y, zoomed = ctypes.c_int(), ctypes.c_int(), ctypes.c_int()
        x, y, zoom = ctypes.c_float(), ctypes.c_float(), ctypes.c_float()
        if raw.FPDFDest_GetLocationInPage(dest, has_x, has_y, zoomed, x, y, zoom):
            place = x.value if has_x.value else None, y.value if has_y.value else None
        else:
            count, values = ctypes.c_ulong(), (ctypes.c_float * 4)()
            view = raw.FPDFDest_GetView(dest, count, values)
            place = None, None
            if view == raw.PDFDEST_VIEW_FITR and count.value == 4:
                place = values[0], max(values[1], values[3])
            elif view in (raw.PDFDEST_VIEW_FITH, raw.PDFDEST_VIEW_FITBH) and count.value:
                place = None, values[0]
        if any(v is not None and not -1e6 < v < 1e6 for v in place):
            place = None, None
        return Goal(page, *place)

    def find_goals(self):
        """Find the line, table or picture that each link inside the file leads to. entries: the lines that begin like
        an entry of a list and are named by a link."""
        steps = 5_000_000  # lines to look at in the whole file, so that links without end do no harm
        pages = {}
        for goal in self.goals:
            fb2_cancel.check()
            if goal.page not in pages:
                pages[goal.page] = [(i, i.top, *reach(i)) for i in self.pages[goal.page].items] \
                    if goal.page < len(self.pages) else []
            steps -= len(pages[goal.page])
            self.goals[goal] = None if steps < 0 else self.item_at(goal, pages[goal.page])
        self.entries = {id(line) for goal, line in self.goals.items() if goal.y is not None and isinstance(line, Line) and
                        re.match(r"[\[(]?[^\W_](?!\d*[\])][.,;:])", line.text) and not line.text[:1].islower() and
                        (answers(line, goal.label) or re.search(r"\d{4}", goal.label))}

    def item_at(self, goal, items):
        """The line, table or picture at a place that a link leads to."""
        def following():
            return next((p.items[0] for p in self.pages[goal.page + 1:goal.page + 4] if p.items), None)
        if not items:
            return following()
        page = self.pages[goal.page]
        x, y = None, page.height
        if goal.y is not None and (goal.x is not None or not page.frame[0]):
            x, y = shown_at(page.frame, goal.x or 0, goal.y)
            x = x if goal.x and not page.mirrored else None
        column = items
        if x is not None:
            column = [n for n in items if abs(n[2] - x) <= 30] or [n for n in items if n[2] <= x <= n[3]] or \
                [n for n in items if n[2] - 80 <= x <= n[3]] or items  # links name the left edge, or a place just before it
            left, right = min(n[2] for n in column), max(n[3] for n in column)
            chosen = set(map(id, column))
            column = [n for n in items if id(n) in chosen or left <= (n[2] + n[3]) / 2 <= right and isinstance(n[0], Area)] \
                if len(column) < len(items) else items
        for item, top, x0, x1 in column:
            if isinstance(item, Area) and item.bottom <= y <= top + 3 and (x is None or x0 - 10 <= x <= x1):
                return item
        below = max((n for n in column if n[1] <= y + (3 if isinstance(n[0], Area) else 0.3 * n[0].size)),
                    key=lambda n: n[1], default=(None,))[0]
        # Some files name the foot of the line, not its top; the line above can have its foot there too.
        level = next((n[0] for n in column if isinstance(n[0], Line) and -0.25 * n[0].size <= y - n[0].y <= 0.1 * n[0].size), None)
        name = re.search(r"[^\W_](?:.*[^\W_])?", goal.label)
        name = name.group() if name else ""
        if level is not None and (below is None or answers(level, name) and not answers(below, name)):
            return level
        if below is not None and (isinstance(below, Area) or not re.fullmatch(r"\d{1,4}(\.\d{1,3})*[a-z]?", name) or answers(below, name)):
            return below
        if name[:1].isdigit():  # the place is not exact: a formula or an entry of a list with this number stands near it
            near = [(abs(y - n[1]), k, n[0]) for k, n in enumerate(items) if isinstance(n[0], (Line, Area)) and
                    abs(y - n[1]) < 90 and (n[0].number if isinstance(n[0], Area) else n[0].text).rstrip(" .,").endswith(f"({name})")]
            entry = re.compile(r"^[\[(]?" + re.escape(name) + r"(?:[.)\]]|\s|$)")
            near = near or not goal.label.startswith("(") and [
                (y - n[1], k, n[0]) for k, n in enumerate(items)
                if isinstance(n[0], Line) and n[1] <= y + n[0].size and entry.match(n[0].text)]
            if near:
                return min(near)[2]
        if below is None:
            last = next(k for k in range(len(items) - 1, -1, -1) if items[k] is column[-1])
            return items[last + 1][0] if last + 1 < len(items) else following() or column[-1][0]
        return below

    def aim(self, w):
        """What the link on the word w leads to inside the file, or None."""
        link = w.link[0][2] if isinstance(w.link, list) else w.link
        return self.goals.get(link) if isinstance(link, Goal) else None

    @staticmethod
    def join_rules(across, least=20):
        """Horizontal lines, with the pieces of one line joined: [(x0, y, x1)]."""
        out = []
        for x0, y0, x1, y1 in sorted(across, key=lambda b: (round((b[1] + b[3]) / 4), b[0])):
            y = (y0 + y1) / 2
            if out and abs(out[-1][1] - y) < 1.5 and x0 <= out[-1][2] + 3:
                out[-1][2] = max(out[-1][2], x1)
            else:
                out.append([x0, y, x1])
        return [tuple(r) for r in out if r[2] - r[0] > least]

    # ---------- tables ----------
    def find_ruled_tables(self, words, across, down, images, drawn, number):
        """Tables with lines around all the cells."""
        out = []
        before, self.last_grid = self.last_grid, None
        for grid in pdf_grid.find(across, down, [b for b, segments in drawn if segments in (4, 5)]):
            fb2_cancel.check()
            inner = [w for w in words if inside_box(w, grid.box) and w.text.strip("\ufffd")]
            if not inner or sum(1 for b, obj in images if inside_box_of(b, grid.box)) > 1:
                continue
            strokes = [(b, segments) for b, segments in drawn if segments not in (4, 5) and min(b[2] - b[0], b[3] - b[1]) > 1 and inside_box_of(b, grid.box)]
            size = (grid.box[2] - grid.box[0]) * (grid.box[3] - grid.box[1])
            if len(strokes) < 2000 and any(sum(strokes[m][1] for m in members) > 40 and (b[2] - b[0]) * (b[3] - b[1]) > 0.25 * size
                                           for b, members in clusters([b for b, _ in strokes], 4)):
                continue  # a chart in a frame
            held = pdf_grid.share(grid, inner)
            if not held or grid.open and pdf_grid.is_loose(grid, held, lambda part: self.lines(part, number)):
                continue
            area = Area("table", grid.box, number)
            area.rows = len(grid.xs) - 1, pdf_grid.table_rows(
                grid, held, lambda part: self.lines(part, number), [(n.x - self.frame[2], n.y - self.frame[3]) for n in self.turned_letters])
            area.limits, area.ruled = grid.xs, True
            goes_on = before and before[0] == number - 1 and len(before[1]) == len(grid.xs) and \
                all(abs(a - b) < 3 for a, b in zip(before[1], grid.xs))
            full = [part for part in held.values() if part]
            letters = sum(len(w.text) for w in inner)
            filled = len(full) >= 0.4 * len(held) and letters >= 2.5 * len(full) and \
                sum(len(w.text) for w in inner if w.math) < 0.3 * letters
            if len(grid.ys) == 2 and letters < 40:
                filled = False  # two boxes of a drawing
            if goes_on or filled or self.has_caption(words, grid.box):
                out.append(area)
        if out:
            self.last_grid = number, min(out, key=lambda t: t.bottom).limits
        return out

    def find_ledgers(self, words, tables, number):
        """The entries of a statement or a bill, with their amounts."""
        if sum(1 for w in words if pdf_ledger.AMOUNT.search(w.text)) < 3:
            return []
        words = [w for w in words if not any(inside(w, t) for t in tables)]
        out = []
        for box, limits, rows in pdf_ledger.find(words, lambda box: not any(touch(box, (t.x0, t.bottom, t.x1, t.top)) for t in tables)):
            area = Area("table", box, number)
            area.rows, area.limits = (len(limits) - 1, rows), limits
            self.ledgers.add(id(area))
            out.append(area)
        return out

    def fill_frame(self, table, tables, words, images, frames):
        """A table of which only a part was found takes in the other rows in its frame."""
        if table.kind != "table" or table.ruled or not table.limits or len(table.limits) != table.rows[0] + 1 or table.rows[0] < 3:
            return
        box = table.x0, table.bottom, table.x1, table.top
        for x0, y0, x1, y1 in sorted(frames, key=lambda f: (f[2] - f[0]) * (f[3] - f[1])):
            if x0 - 3 < box[0] < x0 + 40 and x1 - 40 < box[2] < x1 + 3 and y0 - 3 < box[1] and box[3] < y1 + 3 and y1 - y0 > box[3] - box[1] + 8:
                break
        else:
            return
        whole = x0, y0, x1, y1
        if any(t is not table and touch(whole, (t.x0, t.bottom, t.x1, t.top)) for t in tables) or any(touch(whole, b) for b, _ in images):
            return
        limits = [x0, *table.limits[1:-1], x1]
        parts, fitting, count = [[], []], 0, 0  # the lines over and under what was found
        for piece in self.pieces([w for w in words if inside_box(w, whole) and not inside(w, table)]):
            middle = (piece[0].x0 + piece[-1].x1) / 2
            n = next((n for n, x in enumerate(limits[1:]) if middle < x), table.rows[0] - 1)
            fits = limits[n] - 3 <= piece[0].x0 and piece[-1].x1 <= limits[n + 1] + 3
            fitting, count = fitting + fits, count + 1
            parts[piece[0].y < box[1]].append((piece[0].y, n, piece))
        if not count or fitting < 0.9 * count:
            return
        for under, found in enumerate(parts):
            rows, last = [], None
            named = [y for y, n, _ in found if n == 0]
            for y, n, piece in sorted(found, key=lambda f: -f[0]):
                if last is None or last - y > 0.75 * piece[0].size and (
                        under or any(0 in row for row in rows) or any(abs(y - level) < 2 for level in named)):
                    rows.append({})
                cell = rows[-1].setdefault(n, [1, [], 1])
                cell[1].extend(([None] if cell[1] else []) + piece)
                last = y
            table.rows[1][:] = table.rows[1] + rows if under else rows + table.rows[1]
        table.x0, table.bottom, table.x1, table.top = whole
        table.limits = limits

    def without_legends(self, tables, drawn, frames):
        """The tables without those that explain the colours of a map or another large drawing: they stay in its picture."""
        small = [t for t in tables if t.kind == "table" and t.x1 - t.x0 < 0.4 * self.width and t.top - t.bottom < 0.3 * self.height]
        if not small:
            return tables
        maps = [box for box, members in clusters([b for b, _ in drawn], 4) if sum(drawn[m][1] for m in members) > 1000]
        maps += [f for f in frames if any(inside_box_of(m, f) for m in maps)]
        shades = [b for b, segments in drawn if segments in (4, 5) and b[2] - b[0] < 60 and b[3] - b[1] < 30]
        gone = [t for t in small if any(touch((t.x0, t.bottom, t.x1, t.top), box, 12) for box in maps) and
                sum(1 for b in shades if inside_box_of(b, (t.x0 - 2, t.bottom - 2, t.x1 + 2, t.top + 2))) > 2]
        return [t for t in tables if not any(t is g for g in gone)]

    @staticmethod
    def is_list(table):
        """True if all columns but the last one hold only the signs of a list."""
        if table.kind != "table" or table.rows[0] not in (2, 3) or table.ruled:
            return False
        signs = ["".join(w.text for w in cell[1] if w) for row in table.rows[1] for n, cell in row.items() if n + cell[0] < table.rows[0]]
        signs = [text for text in signs if text]
        return len(signs) > 1 and sum(1 for text in signs if re.fullmatch(r"[-–—•▪■●◦o✓➢*]+", text)) >= 0.9 * len(signs)

    def open_head(self, table, words):
        """The names of the columns can stand over the first line of a table: take them in."""
        if table.kind != "table" or not table.limits or len(table.limits) != table.rows[0] + 1:
            return
        drop_gaps(table)
        limits, top, row = table.limits, table.top, {}
        if len(limits) < 3:
            return
        for _ in range(4):
            near = [w for w in words if top - 1 < w.y < top + (1.4 if row else 2.2) * w.size and w.x1 > limits[0] and w.x0 < limits[-1]]
            if not near:
                break
            level = min(w.y for w in near)
            if level > 0.93 * self.height:
                break
            line, found = sorted((w for w in words if abs(w.y - level) < 1), key=lambda w: w.x0), {}
            for piece in self.pieces(line):
                inside_them = [n for n, (a, b) in enumerate(zip(limits, limits[1:])) if piece[0].x0 < b - 3 and piece[-1].x1 > a + 3]
                if not inside_them or piece[0].x0 < limits[0] - 3 or piece[-1].x1 > limits[-1] + 3 or inside_them[0] in found or \
                        row and (inside_them[0] not in row or len(inside_them) > row[inside_them[0]][0]):
                    found = {}
                    break
                found[inside_them[0]] = [len(inside_them), piece, 1]
            full = {n + k for n, cell in found.items() for k in range(cell[0])}
            if not found or not row and (len(found) < 2 or len(full) != sum(cell[0] for cell in found.values()) or
                                         not full >= set(range(1, len(limits) - 1))):
                break
            for n, cell in found.items():
                row[n] = [row[n][0], cell[1] + [None] + row[n][1], 1] if n in row else cell
            top = max(w.y for w in line) + 0.4 * line[0].size
            table.top = max(w.y + w.size for w in line)
        if row:
            table.rows[1].insert(0, row)

    @staticmethod
    def is_level(table):
        """False if the parts of most rows do not stand on one level: two blocks beside each other, and no table."""
        level = other = 0
        for row in table.rows[1] if table.kind == "table" else ():
            parts = [[w for w in cell[1] if w] for cell in row.values()]
            parts = [part for part in parts if part]
            for a, b in zip(parts, parts[1:]):
                sizes = a[0].size, b[0].size  # letters of two sizes seldom stand on one level by chance
                least = 0.02 if max(sizes) > 1.08 * min(sizes) else 0.1
                near = min(abs(v.y - w.y) for v in a[:200] for w in b[:200]) <= least * max(sizes)
                level, other = level + near, other + (not near)
        return level >= other

    @staticmethod
    def frames_drawing(table, drawn):
        """True for a frame around a drawing and its caption."""
        if table.kind != "table" or sum(1 for row in table.rows[1] for cell in row.values() if any(cell[1])) > 1:
            return False
        return sum(count for box, count in drawn if inside_box_of(box, (table.x0, table.bottom, table.x1, table.top))) > 100

    def find_tables(self, page, words, rules, down, images, number, ruled=()):
        out = []
        words = [w for w in words if not any(inside(w, t) for t in ruled)]
        rest = sorted((r for r in rules if r[2] - r[0] > 8 and not any(
            t.bottom - 3 < r[1] < t.top + 3 and t.x0 - 3 < (r[0] + r[2]) / 2 < t.x1 + 3 for t in ruled)), key=lambda r: -r[1])
        if len(rest) > 2000:  # a drawing, not a table
            return []
        groups = []
        for rule in rest:
            for group in groups:
                last = group[-1]
                if abs(last[0] - rule[0]) < 6 and abs(last[2] - rule[2]) < 6 and rule[2] - rule[0] > 60 and not any(
                        rule[1] < t.bottom + 3 and last[1] > t.top - 3 and t.x0 < rule[2] and t.x1 > rule[0] for t in ruled):
                    group.append(rule)
                    break
            else:
                groups.append([rule])
        for group in groups:
            if len(group) < 2:
                continue
            for part in self.table_parts(group, words):
                x0, x1 = min(r[0] for r in part), max(r[2] for r in part)
                top, bottom = part[0][1], part[-1][1]
                box = (x0, bottom, x1, top)
                if any(touch(box, (t.x0, t.bottom, t.x1, t.top)) for t in out) or top - bottom < 12:
                    continue
                if len(part) % 2 == 0 and any(self.is_hint(words, (x0, b[1], x1, a[1])) for a, b in zip(part[::2], part[1::2])) and not any(
                        x0 + 12 < d[0] < x1 - 12 and min(d[3], top) - max(d[1], bottom) > 6 for d in down):
                    continue  # one or several notes, each between two lines
                if not self.has_caption(words, box):
                    inside_it = [d for d in down if d[0] > x0 + 12 and d[2] < x1 - 12 and min(d[3], top) - max(d[1], bottom) > 6]
                    if top - bottom > 30 and not inside_it and all(min(top - r[1], r[1] - bottom) < 3 for r in part):
                        continue  # a frame around something
                    if sum(1 for b, obj in images if inside_box_of(b, box)) > 1:
                        continue  # pictures with text beside them
                while len(part) > 3 and part[-2][1] - bottom > 8:  # a note under the table, in the same frame
                    last = self.pieces([w for w in words if x0 - 3 <= w.x0 <= x1 + 3 and bottom < w.y < part[-2][1]])
                    heights = {round(p[0].y) for p in last}
                    if len(heights) < len(last) or sum(len(w.text) for p in last for w in p) < 25 or \
                            any(d[1] < part[-2][1] - 4 and d[3] > bottom + 4 and x0 + 12 < d[0] < x1 - 12 for d in down):
                        break
                    part = part[:-1]
                    bottom = part[-1][1]
                    box = (x0, bottom, x1, top)
                bottom = self.open_foot(words, part, rest, down)
                box = (x0, bottom, x1, top)
                inner = [w for w in words if x0 - 3 <= (w.x0 + w.x1) / 2 <= x1 + 3 and bottom < w.y + 0.2 * w.size < top]
                others = [r for r in rest if r not in part and x0 - 3 < r[0] and r[2] < x1 + 3 and bottom < r[1] < top and r[2] - r[0] > 20]
                table = self.table(page, inner, part, down, box, number, others)
                if table and (table.kind != "table" or self.is_filled(table) or self.has_caption(words, box)):
                    out.append(table)
        return out

    @staticmethod
    def is_hint(words, box):
        """True if between two lines there is a short title such as "Note" and under it a text, whose words can stand far apart in full lines."""
        lines = defaultdict(list)
        for w in words:
            if inside_box(w, box):
                lines[round(w.y / 3)].append(w)
        if len(lines) < 2:
            return False
        title, *others = (sorted(lines[y], key=lambda w: w.x0) for y in sorted(lines, reverse=True))
        if len(title) > 2 or title[0].x0 - box[0] > 12 or title[-1].x1 - box[0] > 0.3 * (box[2] - box[0]) or any(w.text[:1].isdigit() for w in title):
            return False
        first = min(w.x0 for line in others for w in line)
        return abs(first - title[0].x0) < 3 and any(
            line[-1].x1 - line[0].x0 > 0.85 * (box[2] - box[0]) and len(line) > 5 and
            max(b.x0 - a.x1 for a, b in zip(line, line[1:])) < 2.5 * line[0].size for line in others)

    def find_marked_tables(self, marked, words, rules, down, images, tables, number):
        """The tables of the page, with those that the file itself marks in place of what was found by the look."""
        out, kept = [], []
        for source in marked:
            found = pdf_marks.table_rows(source, words)
            if not found:
                continue
            count, rows, box = found
            own = {id(w) for row in rows for part in row.values() for w in part[1] if w}
            others = [w for w in words if id(w) not in own]

            def alone(b):
                area = Area("table", b, number)
                return not any(inside(w, area) for w in others)
            if not alone(box) or any(b[2] - b[0] > 20 and b[3] - b[1] > 20 and touch(b, box) for b, obj in images):
                continue
            for line in [(r[0], r[1], r[2], r[1]) for r in rules] + down:  # the lines around the cells
                if touch(line, box, 12) and alone(union(box, line)):
                    box = union(box, line)
            area = Area("table", box, number)
            area.rows = count, rows
            out.append((area, box, own))
        for old in tables if out else ():
            place = old.x0, old.bottom, old.x1, old.top
            near = [m for m in out if touch(m[1], place, -1)]
            those = [w for w in words if inside(w, old)]
            if near and sum(1 for w in those if any(id(w) in m[2] for m in near)) > 0.8 * len(those):
                continue
            out = [m for m in out if m not in near]  # what was found reaches further than the marks
            kept.append(old)
        self.marked += len(out)
        return kept + [m[0] for m in out] if out else tables

    @staticmethod
    def is_diagram(table, drawn):
        """True if curves and other shapes are drawn among the words: these are the labels of a diagram."""
        if table.kind != "table":
            return False
        x0, y0, x1, y1 = table.x0, table.bottom, table.x1, table.top
        shapes = 0
        if sum(1 for (a, b, c, d), segments in drawn if segments not in (4, 5) and x0 < a < c < x1 and y0 < b < d < y1 and max(c - a, d - b) < 8) > 200:
            return True  # the points of a chart
        for (a, b, c, d), segments in drawn:
            if segments not in (4, 5) and c - a > 8 and d - b > 8 and (c - a) * (d - b) < 0.8 * (x1 - x0) * (y1 - y0) and \
                    min(c, x1) - max(a, x0) > 0.5 * (c - a) and min(d, y1) - max(b, y0) > 0.5 * (d - b):
                shapes += 1
        return shapes > 2

    @staticmethod
    def has_caption(words, box):
        """True if "Table 1" stands right above or below."""
        near = [w for w in words if box[3] < w.y + 0.3 * w.size < box[3] + 45 or box[1] - 45 < w.y < box[1]]
        return any(TABLE_NUMBER.match(" ".join(w.text for w in near if abs(w.y - first.y) < 1 and 0 <= w.x0 - first.x0 < 70))
                   for first in near if first.text[:3].lower() in ("tab", "таб"))

    @staticmethod
    def is_filled(table):
        """False for the frame of a diagram or of a formula with a few letters in it."""
        count, rows = table.rows
        words = [[w for w in part[1] if w] for row in rows for part in row.values()]
        full = [part for part in words if part]
        letters = sum(len(w.text) for part in full for w in part)
        places = count * len(rows) - sum(part[0] - 1 for row in rows for part in row.values())
        return bool(full) and len(full) >= (0.4 if len(rows) > 1 else 0.6) * places and letters >= 2.5 * len(full) and \
            sum(len(w.text) for part in full for w in part if w.math) < 0.3 * letters

    def find_loose_tables(self, page, words, rules, down, tables, number):
        """Tables without lines around them, or with too few: rows of short parts that stand under each other.
        Only what is clearly a table is taken, everything else stays text."""
        words = [w for w in words if not any(inside(w, t) for t in tables)]
        if len(words) < 6:
            return []
        pieces = self.page_pieces(words)
        cuts = self.narrow_columns(pieces, full=0.8)
        gutter = None if cuts else self.gutter(pieces, 0, self.width)
        sides = [words] if not gutter else [[w for w in words if w.x1 <= gutter + 2], [w for w in words if w.x0 >= gutter - 2]]
        if cuts:  # text in three or more columns: a table stands in one of them or runs over the borders between them
            sides = [[] for _ in range(len(cuts) + 2)]
            for piece in pieces:
                k = bisect_left(cuts, piece[0].x0 + 2)
                sides[k if k == len(cuts) or max(w.x1 for w in piece) < cuts[k] + 2 else -1].extend(piece)
        out = self.loose_tables(page, sides, rules, down, number)
        if not out and not tables and not cuts and not gutter and len(pieces) > 40 and self.gutters:  # it may fill one of the two columns
            place, times = self.gutters.most_common(1)[0]
            gutter = self.gutter(pieces, 0, self.width, hint=place * 6) if times > 0.3 * number else None
            sides = [[w for w in words if w.x1 <= gutter + 2], [w for w in words if w.x0 >= gutter - 2]] if gutter else []
            if any(map(prose, sides)):
                out = self.loose_tables(page, sides, rules, down, number)
        return out

    def loose_tables(self, page, sides, rules, down, number):
        """The tables without lines in the columns of a page."""
        out = []
        for side in sides:
            if len(side) < 6:
                continue
            fb2_cancel.check()
            usual = median([w.size for w in side])
            rows = []
            for w in sorted((w for w in side if w.size >= 0.8 * usual and w.text.strip("\ufffd")), key=lambda w: -w.y):
                if rows and rows[-1][0].y - w.y < 0.45 * usual:
                    rows[-1].append(w)
                else:
                    rows.append([w])
            parts = []
            for row in rows:
                row.sort(key=lambda w: w.x0)
                pieces = [[row[0]]]
                for w in row[1:]:
                    if w.x0 - pieces[-1][-1].x1 > 0.9 * w.size:
                        pieces.append([])
                    pieces[-1].append(w)
                parts.append(pieces)
            n = 0
            while n < len(parts):
                if len(parts[n]) < 2:
                    n += 1
                    continue
                captioned = any(rows[k][0].y - rows[n][0].y < 5 * usual and TABLE_NUMBER.match(" ".join(w.text for w in rows[k][:3]))
                                for k in range(max(0, n - 4), n))
                last, near = self.table_end(parts, rows, n, usual)
                found = parts[n:last + 1]
                if near < last and not self.is_loose_table(found, usual, captioned):
                    last, found = near, parts[n:near + 1]
                if len(found) > 2 and self.is_loose_table(found, usual, captioned):
                    inner = [w for row in rows[n:last + 1] for w in row]
                    top, foot = max(w.y + 0.8 * w.size for w in inner), min(w.y - 0.3 * w.size for w in inner)
                    box = (min(w.x0 for w in inner) - 1, foot, max(w.x1 for w in inner) + 1, top)
                    inside_it = [w for w in side if inside_box(w, box)]
                    if self.cuts_frame(box, side, rules, down):
                        n += 1
                        continue
                    near = [r for r in rules if foot < r[1] < top and r[0] < box[2] and r[2] > box[0] and
                            r[2] - r[0] > 0.6 * (box[2] - box[0])]
                    before = self.table_pictures
                    table = self.table(page, inside_it, near, down, box, number)
                    if table and table.kind == "table":
                        out.append(table)
                    self.table_pictures = before
                    n = last + 1
                else:
                    n += 1 if len(found) < 3 else len(found)
        return out

    def find_fields(self, words, tables, number):
        """What a short form says as names and values: some lines with two columns that begin at the same places, or the names of
        several values with the values under them."""
        words = [w for w in words if not any(inside(w, t) for t in tables)]
        rows = []
        for w in sorted(words, key=lambda w: -w.y):
            if rows and rows[-1][0].y - w.y < 0.3 * w.size:
                rows[-1].append(w)
            else:
                rows.append([w])
        if len(rows) > 90:
            return []
        lines = []
        for row in rows:
            row.sort(key=lambda w: w.x0)
            pieces = [[row[0]]]
            for w in row[1:]:
                if w.x0 - pieces[-1][-1].x1 > 1.5 * w.size:
                    pieces.append([])
                pieces[-1].append(w)
            lines.append(pieces)

        def like(a, b):
            size = a[0][0].size
            return len(a) == len(b) > 1 and all(abs(p[0].x0 - q[0].x0) < 2 and abs(q[0].size - size) < 0.6 for p, q in zip(a, b)) and \
                0.9 * size < a[0][0].y - b[0][0].y < 3.4 * size
        out, n = [], 0
        while n < len(lines):
            m = n
            while m + 1 < len(lines) and like(lines[m], lines[m + 1]):
                m += 1
            part, size = lines[n:m + 1], lines[n][0][0].size
            n = m + 1
            if len(part) < 2:
                continue
            texts = [line_text(p) for line in part for p in line]
            count, apart = len(part[0]), (part[0][0][0].y - part[-1][0][0].y) / (len(part) - 1)
            named = sum(1 for line in part if line_text(line[0]).endswith(":")) > 0.5 * len(part)
            if max(map(len, texts)) > 50 or any(w.math for line in part for p in line for w in p) or any(map(LEADERS.search, texts)) or \
                    any(LABEL.match(line[0][0].text) for line in part) or not (apart > 1.6 * size or named and len(part) > 2):
                continue
            starts = [p[0].x0 for p in part[0]]
            rows = [{k: [1, list(p)] for k, p in enumerate(line)} for line in part]
            while n < len(lines) and len(lines[n]) == 1:  # the next lines of a value
                last, k = lines[n][0], next((k for k, x in enumerate(starts) if k and abs(x - lines[n][0][0].x0) < 2), None)
                if k is None or abs(last[0].size - size) > 0.6 or lines[n - 1][0][0].y - last[0].y > 1.5 * size or \
                        k + 1 < count and last[-1].x1 > starts[k + 1]:
                    break
                rows[-1][k][1] += [None] + list(last)
                n += 1
            held = [w for row in rows for cell in row.values() for w in cell[1] if w]
            box = min(starts) - 1, min(w.y for w in held) - 0.3 * size, max(w.x1 for w in held) + 1, max(w.y for w in held) + 0.8 * size
            if sum(1 for w in words if inside_box(w, box)) != len(held) or any(
                    touch(box, (t.x0, t.bottom, t.x1, t.top)) for t in tables + out):
                continue
            area = Area("table", box, number)
            area.rows = count, rows
            area.limits = [box[0] - 4] + [x - 3 for x in starts[1:]] + [box[2] + 4]
            out.append(area)
        return out

    @staticmethod
    def cuts_frame(box, words, rules, down):
        """True if only the left or the right part of these rows stands in a frame that holds more lines over or under them: the
        frame and what stands beside it are two texts."""
        for a in down:
            for b in down:
                if b[0] - a[2] < 30 or abs(a[1] - b[1]) > 3 or abs(a[3] - b[3]) > 3 or a[3] < box[3] or a[1] > box[1]:
                    continue
                if (a[0] < box[0] + 3) == (b[2] > box[2] - 3):
                    continue  # all of them, or a column in the middle
                if all(any(abs(r[1] - y) < 3 and r[0] < a[2] + 3 and r[2] > b[0] - 3 and r[2] - r[0] < 1.1 * (b[2] - a[0]) for r in rules)
                       for y in (a[1], a[3])) and any(a[0] < w.x0 and w.x1 < b[2] and a[1] < w.y < a[3] and
                                                      not box[1] <= w.y <= box[3] for w in words):
                    return True
        return False

    def table_end(self, parts, rows, n, usual):
        """The last row with several parts of what begins at row n, and the last one above the first wider gap."""
        last, m, near = n, n + 1, None
        while m < len(parts) and m - last < 3:
            if rows[m - 1][0].y - rows[m][0].y >= 2.6 * usual:
                close = any(0 < k < len(rows) and rows[k - 1][0].y - rows[k][0].y < 2.6 * usual for k in (m - 1, m + 1))
                if not close or not self.goes_on_below(parts, last, m, usual):  # not only wide gaps, as in a diagram
                    break
                near = last if near is None else near
            if len(parts[m]) > 1:
                last = m
            elif sum(len(w.text) for w in rows[m]) > 60:
                break
            m += 1
        return last, last if near is None else near

    @staticmethod
    def goes_on_below(parts, last, m, usual):
        """True if the rows under a wider gap, or under a heading that follows it, have the columns of the rows above."""
        above = [row for row in parts[max(0, last - 2):last + 1] if len(row) > 2]
        if not above or parts[last][0][0].y - parts[m][0][0].y > 5 * usual:
            return False
        below = next((row for row in parts[m:m + 2] if len(row) > 1), None)
        if below is None or any(sum(len(w.text) for w in row[0]) > 60 for row in parts[m:m + 2] if len(row) == 1):
            return False
        places = [(p[0].x0, p[-1].x1, (p[0].x0 + p[-1].x1) / 2) for row in above for p in row]
        same = sum(1 for p in below if any(min(abs(p[0].x0 - x0), abs(p[-1].x1 - x1), abs((p[0].x0 + p[-1].x1) / 2 - middle)) < 0.5 * usual
                                           for x0, x1, middle in places))
        return len(below) > 2 and same >= len(below) - 1 and abs(len(below) - len(above[-1])) < 2

    def is_loose_table(self, rows, usual, captioned):
        """True if the parts of these rows clearly stand in columns. captioned: "Table 1" stands above them."""
        several = [row for row in rows if len(row) > 1]
        if sum(map(len, rows)) > 2000 or len(several) < 3 or len(several) < 0.6 * len(rows):
            return False
        words = [w for row in rows for piece in row for w in piece]
        letters = sum(len(w.text) for w in words)
        if sum(len(w.text) for w in words if w.math) > 0.3 * letters:
            return False
        texts = [[" ".join(w.text for w in piece) for piece in row] for row in several]
        if letters / sum(map(len, rows)) > (60 if captioned else 34) or sum(1 for t in texts if LABEL.match(t[0]) and len(t) < 3) > 0.3 * len(texts) or \
                sum(1 for t in texts if LEADERS.search(" ".join(t)) or EQUATION_NUMBER.match(t[-1])) > 0.1 * len(texts):
            return False
        if sum(1 for t in texts if len(t) > 2 and len(set(t)) == 1) > 0.4 * len(texts):
            return False  # the numbers at the axes of drawings that stand side by side
        cuts = self.white_strips(rows, 0, 0, 1.0)
        if not cuts:
            return False
        columns = defaultdict(list)
        long = 0  # entries that reach into the next column: one in 25 rows is no matter
        for row, text in zip(several, texts):
            for piece, t in zip(row, text):
                first = sum(1 for c in cuts if c < piece[0].x0 + 1)
                if first != sum(1 for c in cuts if c < piece[-1].x1 - 1):
                    long += row is not several[0]
                    if long > 0.04 * len(several):
                        return False
                    continue
                columns[first].append((piece[0].x0, piece[-1].x1, t))
        if len(columns) < 2 or sum(map(len, columns.values())) < 0.6 * len(columns) * len(several):
            return False
        lengths = [sum(len(c[2]) for c in column) / len(column) for column in columns.values()]
        numbered = sum(1 for t in texts if any(re.match(r"^\[?\d{1,3}[\].]$", part) for part in t))
        if not captioned and (max(lengths) > 45 or sum(1 for k in lengths if k > 26) > 1) or \
                numbered > 0.2 * len(texts) and max(lengths) > 26 or sum(1 for t in texts if t[1][:1] == "=") > 0.5 * len(texts):
            return False  # text in columns, or a listing of a program
        figures = 0
        for n, column in columns.items():
            edges = [[c[0] for c in column], [c[1] for c in column], [(c[0] + c[1]) / 2 for c in column]]
            if max(sum(1 for x in edge if abs(x - median(edge)) < 0.35 * usual) for edge in edges) < 0.6 * len(column):
                return False
            figures += n > 0 and sum(1 for c in column if FIGURES.match(c[2])) > 0.6 * len(column)
        filled = sum(map(len, columns.values())) / (len(columns) * len(several))
        return figures > 0 and (captioned or len(several) > 3 or filled > 0.85) or \
            len(columns) > 2 and len(several) > 3 and filled > 0.8

    @staticmethod
    def under_heads(part, between, words):
        """True if the words under a line stand in three or more columns, each under one of the heads over that line. Such
        a table can have as many letters in its cells as a text."""
        if len(part) < 2 or not between:
            return False
        head = PdfReader.pieces([w for w in words if part[-1][1] < w.y < part[-2][1] and part[-1][0] - 3 <= w.x0 <= part[-1][2]])
        lines = defaultdict(list)
        for p in PdfReader.pieces(between):
            lines[round(p[0].y)].append(p)
        lines = [sorted(line, key=lambda p: p[0].x0) for line in lines.values()]
        if len(head) < 3 or len(lines) < 3 or not any(len(line) > 1 for line in lines):
            return False
        cuts = PdfReader.white_strips(lines, 0, 0, 0.8)
        columns = {bisect_left(cuts, p[0].x0 + 1) for p in head}
        across = sum(1 for p in head if bisect_left(cuts, p[0].x0 + 1) != bisect_left(cuts, max(w.x1 for w in p) - 1))
        return len(cuts) > 1 and not across and len(columns) >= max(3, len(cuts))

    @staticmethod
    def open_foot(words, part, rules, down):
        """The foot of a table. If there is only its head between the lines, as where it goes on overleaf, the rows of
        figures under the last line belong to it."""
        x0, x1, top, bottom = part[0][0], part[0][2], part[0][1], part[-1][1]
        ends = []
        for x in {round(d[0]) for d in down if x0 + 12 < d[0] < x1 - 12 and abs(d[1] - bottom) < 4}:
            low = bottom
            for d in sorted((d for d in down if abs(d[0] - x) < 2 and d[1] < bottom - 2), key=lambda d: -d[3]):
                if d[3] < low - 3:
                    break
                low = min(low, d[1])
            ends.append(low)
        ends.sort()
        if len(ends) > 1 and ends[1] < bottom - 12:  # the upright lines go on
            return ends[1]
        head = [w for w in words if x0 - 3 <= w.x0 <= x1 and bottom < w.y < top]
        if not head or len(PdfReader.pieces(head)) < 3 or len({round(w.y) for w in head if len(w.text) > 1}) > 4:
            return bottom
        size = median([w.size for w in head])
        under = next((r[1] for r in rules if r[1] < bottom - 3 and r[0] < x1 and r[2] > x0 and r[2] - r[0] > 0.5 * (x1 - x0)), -1)
        lines, y = [], bottom
        for p in PdfReader.pieces([w for w in words if under < w.y < bottom and x0 - 3 <= w.x0 <= x1]):
            if lines and y - p[0].y < 0.4 * size:
                lines[-1].append(p)
                continue
            if y - p[0].y > 2.6 * size or lines and len(lines[-1]) == 1 and sum(len(w.text) for w in lines[-1][0]) > 60:
                break
            y = p[0].y
            lines.append([p])
        while lines and sum(1 for p in lines[-1] if FIGURES.match(p[0].text)) < 2:
            lines.pop()
        found = [w for line in lines for p in line for w in p]
        return min(w.y - 0.4 * w.size for w in found) if found and PdfReader.rows_of_figures(found) else bottom

    @staticmethod
    def rows_of_figures(words):
        """True if most lines of these words are rows of a table: after a text of any length, figures in columns."""
        lines = defaultdict(list)
        for p in PdfReader.pieces(words):
            lines[round(p[0].y)].append(p)
        rows = [sorted((p for p in line if FIGURES.match(" ".join(w.text for w in p))), key=lambda p: p[0].x0) for line in lines.values()]
        several = [row for row in rows if len(row) > 1]
        if len(several) < 3 or len(several) < 0.5 * len(rows):
            return False
        usual, places = median([w.size for w in words]), [(p[0].x0 + p[-1].x1) / 2 for row in several for p in row]
        return sum(1 for x in places if sum(1 for z in places if abs(x - z) < usual) > 0.6 * len(several)) > 0.8 * len(places)

    @staticmethod
    def table_parts(group, words):
        """A set of equally wide lines divided where a caption or body text stands between two tables."""
        parts, part = [], [group[0]]
        for a, b in zip(group, group[1:]):
            between = [w for w in words if b[1] < w.y < a[1] and a[0] - 3 <= w.x0 <= a[2]]
            rows = Counter(round(w.y) for w in between)
            outside = [w for w in words if b[1] < w.y < a[1] and a[0] - 60 < w.x0 < a[0] - 3]
            text = " ".join(w.text for w in sorted(between, key=lambda w: (-round(w.y), w.x0))[:3])
            dense = 0
            for y in list(rows)[:200]:
                row = sorted((w for w in between if abs(w.y - y) < 2), key=lambda w: w.x0)
                if row and row[-1].x1 - row[0].x0 > 0.85 * (a[2] - a[0]) and \
                        max([q.x0 - p.x1 for p, q in zip(row, row[1:])] or [0]) < 1.0 * row[0].size:
                    dense += 1
                elif row and any(w.x0 < a[0] - 3 and abs(w.y - y) < 2 and 0 <= row[0].x0 - w.x1 < 0.6 * w.size for w in outside):
                    dense += 1  # the line began before the left edge
            starts = [min((w for w in between if round(w.y) == y), key=lambda w: w.x0) for y in list(rows)[:60]]
            if any(TABLE_NUMBER.match(" ".join(w.text for w in between if abs(w.y - s.y) < 1 and 0 <= w.x0 - s.x0 < 70)) for s in starts):
                dense = len(rows)
            if prose(between) and not PdfReader.under_heads(part, between, words) and not PdfReader.rows_of_figures(between) or (rows and dense > 0.5 * len(rows)) or re.match(r"^(table|таблица|табл|tableau|tabelle)\b", text, re.I) or not between and \
                    a[1] - b[1] > 40:
                parts.append(part)
                part = [b]
            else:
                part.append(b)
        parts.append(part)
        return [p for p in parts if len(p) >= 2]

    def table(self, page, words, rules, down, box, number, others=()):
        words = [w for w in words if w.text.strip("\ufffd")]  # pieces of large braces
        if len(words) < 4 or len(words) > 5000:
            return None
        x0, bottom, x1, top = box
        usual = median([w.size for w in words])
        rows = []
        small = []  # indices, powers and marks of notes: they go with the letters beside them
        for w in sorted(words, key=lambda w: -w.y):  # lines of the table
            if w.size < 0.8 * usual:
                small.append(w)
            elif rows and rows[-1][0].y - w.y < 0.45 * max(w.size, rows[-1][0].size):
                rows[-1].append(w)
            else:
                rows.append([w])
        lines = []
        for row in rows:
            row.sort(key=lambda w: w.x0)
            pieces = [[row[0]]]
            for w in row[1:]:
                before = pieces[-1][-1]
                between = [s for s in small if before.x1 - 1 < s.x0 and s.x1 < w.x0 + 1 and abs(s.y - w.y) < 0.8 * usual]
                if w.x0 - max([before.x1] + [s.x1 for s in between]) > 0.62 * w.size:
                    pieces.append([w])
                else:
                    pieces[-1].append(w)
            lines.append(pieces)
        if not lines:
            return None
        uprights = sorted({round(d[0]) for d in down if x0 - 3 <= d[0] <= x1 + 3 and d[1] < top and d[3] > bottom and
                           d[3] - d[1] > 6})
        total = sum(d[3] - d[1] for d in down if x0 - 3 <= d[0] <= x1 + 3 and d[1] >= bottom - 3 and d[3] <= top + 3)
        edges = []
        for u in uprights:
            if not edges or u - edges[-1] > 5:
                edges.append(u)
        inner = [e for e in edges if x0 + 12 < e < x1 - 12]
        latticed = bool(inner) and total > 0.5 * (top - bottom)
        if latticed:
            cuts = inner
            more = []  # some tables have an upright line beside the first column only
            for a, b in zip([x0 - 5] + inner, inner + [x1 + 5]):
                within = [part for part in ([p for p in line if a < p[0].x0 and p[-1].x1 < b] for line in lines) if part]
                if sum(1 for part in within if len(part) > 1) > 2 and self.rows_of_figures([w for part in within for p in part for w in p]):
                    more += self.white_strips(within, a, b)
            if more:
                cuts, latticed = sorted(inner + more), False
        else:
            if not any(len(p) > 1 for p in lines):
                return None
            cuts = self.white_strips(lines, x0, x1)
        if not cuts:
            return None
        self.part_heads(lines, cuts)
        limits = [x0 - 5] + cuts + [x1 + 5]
        length = sum(len(w.text) for w in words)
        pieces = sum(len(p) for p in lines)
        if length / max(pieces, 1) > 60 and len(cuts) == 1 and not inner:
            return None  # two columns of text between the line under the page header and one at the foot
        if all(len(line) == 1 and not inner for line in lines):
            return None
        cells, broken = self.table_cells(lines, small, limits, number)
        area = Area("table", box, number)
        if broken > 0.2 * pieces or len(cuts) > 40:
            name = self.render(page, box)
            if not name:
                return None
            self.table_pictures += 1
            area.kind, area.data = "picture", name
            return area
        if len(limits) == 3 and sum(1 for r in rules if bottom + 3 < r[1] < top - 3) < 2:
            sides = [[c[2].y for c in cells if c[0] == k and c[1] == 1] for k in (0, 1)]
            level = sum(1 for y in sides[0] if any(abs(y - z) < 0.3 * usual for z in sides[1]))
            if min(map(len, sides)) > 2 and level < 0.34 * min(map(len, sides)):
                return None  # two texts beside each other, as an example and what it gives: their lines do not meet
        partial = []  # lines under some of the columns only: (height, first column, last column)
        for r in others:
            under = [k for k in range(len(limits) - 1) if r[0] < limits[k] + 8 and r[2] > limits[k + 1] - 8]
            if under and bottom + 3 < r[1] < top - 3:
                partial.append((r[1], under[0], under[-1]))
        out = self.table_rows(cells, len(limits) - 1, [r[1] for r in rules], latticed, usual, partial)
        if not latticed:
            out = self.part_entries(out, usual)
        if len(out) < 2 and len(limits) < 4:
            return None
        area.rows = (len(limits) - 1, out)
        area.limits = limits
        return area

    @staticmethod
    def part_heads(lines, cuts):
        """Names of columns can stand so close that two of them look like one: they are parted at the border of the columns if
        the line over or under them has a name on either side of it."""
        for n, line in enumerate(lines[:6]):
            others = [other for m, other in enumerate(lines[:6]) if m != n and len(other) > 2 and
                      abs(other[0][0].y - line[0][0].y) < 1.7 * line[0][0].size]
            for k in range(len(line) - 1, -1, -1):
                piece = line[k]
                for place, cut in enumerate(cuts):
                    near = 0.5 * piece[0].size
                    at = next((m for m in range(1, len(piece)) if piece[m - 1].x1 <= cut + 1 and piece[m].x0 >= cut - near), None)
                    if at and len(line) > 2 and any(
                            not any(p[0].x0 < cut < p[-1].x1 for p in other) and
                            any(piece[0].x0 - 3 < p[-1].x1 < cut for p in other) and any(cut < p[0].x0 < piece[-1].x1 + 3 for p in other)
                            for other in others):
                        line[k:k + 1] = [piece[:at], piece[at:]]
                        if piece[at].x0 < cut + 1:
                            cuts[place] = (piece[at - 1].x1 + piece[at].x0) / 2
                        piece = piece[at:]
                        k += 1

    @staticmethod
    def part_entries(rows, usual):
        """Rows that hold several entries, each with its own date and figures on one line, divided into these entries."""
        out = []
        for row in rows:
            groups = {}
            for k, cell in row.items():
                parts = [[]]
                for w in cell[1]:
                    if w is None:
                        parts.append([])
                    else:
                        parts[-1].append(w)
                groups[k] = [part for part in parts if part]
            count = len(groups.get(0, ()))
            level = [part[0].y for part in groups.get(0, ())]
            told = [k for k, parts in groups.items() if len(parts) == count and all(
                abs(part[0].y - y) < 0.3 * usual and re.match(r"\d", part[0].text) for part, y in zip(parts, level))]
            if count < 2 or 0 not in told or len(told) < 4 or any(cell[0] > 1 and k in told for k, cell in row.items()) or \
                    any(a - b < 0.7 * usual for a, b in zip(level, level[1:])):
                out.append(row)
                continue
            foot = any(part[0].y > level[0] + 0.7 * usual for parts in groups.values() for part in parts)  # at the last line of each
            rest = {}
            new = [{} for _ in level]
            for k, parts in groups.items():
                for part in parts:
                    y = part[0].y
                    n = next((n for n, at in enumerate(level) if y > at - 0.3 * usual), count - 1) if foot else \
                        max([n for n, at in enumerate(level) if y < at + 0.3 * usual], default=0)
                    if foot and y < level[-1] - 0.7 * usual:  # what stands under the last figures is the head of what follows
                        add_part(rest, k, row[k][0], part)
                    else:
                        add_part(new[n], k, row[k][0], part)
            out += new + ([rest] if rest else [])
        return out

    def table_cells(self, lines, small, limits, number):
        """([(first column, columns taken, Line)], how many parts reach over a border of columns)"""
        places, broken = defaultdict(list), 0
        for n, line in enumerate(lines):
            for piece in line:
                a, b = piece[0].x0, piece[-1].x1
                first = next((k for k in range(len(limits) - 1) if min(a + 2, b) < limits[k + 1]), len(limits) - 2)
                last = first
                while last < len(limits) - 2 and b - 2 > limits[last + 1]:
                    last += 1
                if last > first and len(line) > 1 and n > 1:
                    broken += 1
                places[first, last].append((piece, []))
        for s in small:
            best = None
            for key, parts in places.items():
                for piece, more in parts:
                    if -0.6 * piece[0].size < s.y - piece[0].y < 0.8 * piece[0].size:
                        far = min(max(w.x0 - s.x1, s.x0 - w.x1, 0) for w in piece + more) + 0.2 * abs(s.y - piece[0].y)
                        if far < 1.2 * s.size + 3 and (best is None or far < best[0]):
                            best = far, more
            if best:
                best[1].append(s)
            else:
                middle = (s.x0 + s.x1) / 2
                first = next((k for k in range(len(limits) - 1) if middle < limits[k + 1]), len(limits) - 2)
                places[first, first].append(([s], []))
        cells = []
        for (first, last), parts in places.items():
            for line in self.lines([w for piece, more in parts for w in piece + more], number):
                cells.append((first, last - first + 1, line))
        return cells, broken

    @staticmethod
    def table_rows(cells, count, rules, latticed, usual, partial=()):
        """[{column: [columns taken, words]}]: the lines of the cells put together into rows."""
        cells.sort(key=lambda c: -c[2].y)
        levels = []
        for cell in cells:
            if levels and levels[-1][0][2].y - cell[2].y < 0.3 * usual:
                levels[-1].append(cell)
            else:
                levels.append([cell])
        heights = [median(c[2].y for c in level) for level in levels]
        bands = [sum(1 for r in rules if r > y) for y in heights]
        gaps = [a - b for a, b, m, n in zip(heights, heights[1:], bands, bands[1:]) if m == n and a - b > 0.7 * usual]
        ordered = sorted(gaps)
        limit = 0  # gaps up to here are those inside a row
        if len(ordered) > 3:
            step, place = max([(b / a, n) for n, (a, b) in enumerate(zip(ordered, ordered[1:]), 1)
                               if 2 <= n <= len(ordered) - max(2, 0.1 * len(ordered))] or [(0, 0)])
            if step > 1.1 and ordered[place - 1] < 1.6 * usual:
                limit = ordered[place - 1] + 0.01
        full = Counter(bands)
        close = sum(1 for n in full.values() if n <= 3) >= 0.8 * len(full) and len(full) > 2  # lines between all the rows
        flush = {}  # where the lines begin in the columns set flush left
        for column in {c[0] for c in cells}:
            starts = Counter(round(c[2].x0) for c in cells if c[0] == column)
            x, most = starts.most_common(1)[0]
            if most > 2 and most >= 0.5 * sum(starts.values()):
                flush[column] = x
        widest = defaultdict(float)
        for first, span, line in cells:
            if span == 1:
                widest[first] = max(widest[first], line.words[-1].x1 - line.x0)

        def wrapped(level, before):
            """True if the lines of a level go on with the texts above them: those are cut off at the edge of their columns."""
            above, count = {c[0]: c[2] for c in before if c[1] == 1}, 0
            for first, span, line in level:
                old = above.get(first)
                if old and len(old.text) > 11 and old.words[-1].x1 - old.x0 > 0.6 * widest[first] and \
                        (line.text[:1].islower() or re.search(r"[^\W\d_]-$", old.text) or old.text.endswith(",")):
                    count += 1
            return count > 1 and count >= 0.4 * len(level)

        def rest_of_name(level):
            """True if a level holds only the rest of what the last row is called."""
            old = ends.get(0)
            return len(level) == 1 and level[0][:2] == (0, 1) and old and len(out[-1]) > 1 and re.match(r"[^\W\d_]{2}", level[0][2].text) and \
                level[0][2].text[:1].islower() and \
                old.y - level[0][2].y < 1.6 * usual and len(old.text) > 11 and old.words[-1].x1 - old.x0 > 0.6 * widest[0]
        out, places = [], []  # places: the band between lines, the first and the last height of each row
        lows, ends = {}, {}  # the height of the last line in each column of the last row, and that line
        for n, level in enumerate(levels):
            now = {c[0] for c in level}
            joins = False
            if out and bands[n] == bands[n - 1]:
                gap = heights[n - 1] - heights[n]
                above, under = [r for r in rules if r > heights[n]], [r for r in rules if r < heights[n]]
                edge = min(above, default=1e9), max(under, default=-1e9)
                before = {c[0] for c in levels[n - 1]}
                told = {c[0] for c in level if FIGURES.match(c[2].text)}
                told_before = {c[0] for c in levels[n - 1] if FIGURES.match(c[2].text)}
                new = len(told & told_before) >= 2 or 0 in now and 0 in before and len(now) >= max(2, 0.6 * count)
                below = heights[n] - heights[n + 1] if n + 1 < len(levels) else 99
                unfinished = sum(1 for c in levels[n - 1] if c[2].text.endswith(("±", "(", "×", "/", "=")))
                if latticed and any(a <= c[0] <= b and heights[n] < y < lows.get(c[0], 0) for y, a, b in partial for c in level):
                    joins = False
                elif latticed and all(sum(1 for y, a, b in partial if a <= c[0] <= b and edge[0] > y > edge[1]) > 1 for c in level):
                    joins = True  # lines part the rows of these columns, and none lies between
                elif latticed and len(now) > 2 and now == before and len(told & told_before) > 1 and gap > 0.72 * usual and \
                        not any(c[2].text[:1] in "([±–-" or c[2].text.count(")") > c[2].text.count("(") for c in level if c[0] in told):
                    joins = False  # rows of figures that stand together between two lines
                elif len(now - {0}) > 1 and gap < 1.7 * usual and (0 not in now or rest_of_name([c for c in level if not c[0]])) and all(
                        not c[0] or c[2].text[:1] in "([" and c[0] in ends and re.match(r"[^\W_]|[-\u2212\u2013]\s?\d", ends[c[0]].text) and not re.search(r"[(\[]", ends[c[0]].text)
                        for c in level):
                    joins = True  # the range of each figure stands in brackets under it
                elif not (latticed and close) and not now & before and sum(
                        1 for c in level if c[0] in told and c[2].text[:1] not in "([±" and c[0] in ends and
                        FIGURES.match(ends[c[0]].text) and lows[c[0]] - c[2].y > 0.72 * usual) > (2 if latticed else 1):
                    joins = False  # new figures under those of the row, whatever stands beside and between them
                elif latticed and (close or not new or len(full) > 3 and len(told & told_before) < 2):
                    joins = True
                elif rest_of_name(level):
                    joins = True
                elif gap < 0.72 * usual:  # beside each other, but not on one height
                    again = [c for c in level if c[0] in out[-1] and c[0] in told]
                    joins = not now & before and not (0 in now and 0 in out[-1]) and gap < below + 0.1 * usual and \
                        (len(again) < 2 or all(c[2].text[:1] in "([±" for c in again))
                elif unfinished > 0.5 * len(levels[n - 1]):
                    joins = True
                elif bands[n] == bands[0] != bands[-1] and full[bands[0]] <= 4 and not told and gap < 1.45 * usual and now <= before and \
                        all(c[1] == 1 for c in level + levels[n - 1]):
                    joins = True  # headings of two lines, between the lines over and under them
                elif gap < 2.2 * usual and below > 0.72 * usual and not told and all(
                        c[0] in out[-1] and 0.5 * usual < c[2].x0 - out[-1][c[0]][1][0].x0 < 3 * usual and abs(out[-1][c[0]][1][0].x0 - flush.get(c[0], -99)) < 1.5
                        for c in level):
                    joins = True  # the next lines of the cells are set in
                elif gap < 1.6 * usual and wrapped(level, levels[n - 1]):
                    joins = True
                elif new and not (limit and gap <= limit and len(told & told_before) < 2):
                    joins = False
                elif limit:
                    joins = gap <= limit
                elif close:
                    joins = True
                else:
                    joins = gap < 1.45 * usual and now < before and (0 not in now or level[0][2].text[:1].islower())
            if joins:
                row = out[-1]
                places[-1][2] = heights[n]
            else:
                row, lows, ends = {}, {}, {}
                out.append(row)
                places.append([bands[n], heights[n], heights[n]])
            for first, span, line in level:
                lows[first], ends[first] = line.y, line
                if first in row:
                    row[first][1].append(None)
                    row[first][1].extend(line.words)
                    row[first][0] = max(row[first][0], span)
                else:
                    row[first] = [span, list(line.words)]
        start = 0
        for n in range(1, len(out) + 1):  # a cell beside several rows stands at their middle: it belongs to the first of them
            if n < len(out) and places[n][0] == places[start][0]:
                continue
            group = range(start, n)
            middle = (places[start][1] + places[n - 1][2]) / 2
            for column in range(count if n - start > 1 and len(rules) > 2 else 0):
                have = [k for k in group if column in out[k]]
                rest = [k for k in group if any(c != column for c in out[k])]
                if len(have) != 1 or len(rest) < 2 or any(c < column + out[have[0]][column][0] and c != column for k in group for c in out[k]
                                                           if k != have[0] and c > column):
                    continue
                k = have[0]
                words = [w for w in out[k][column][1] if w]
                centre = (max(w.y for w in words) + min(w.y for w in words)) / 2
                odd = (n - start) % 2 == 1 and k == start + (n - start) // 2  # beside the middle row of three or five
                if abs(centre - middle) < (0.6 if odd else 0.3) * usual and any(ch.isalnum() for w in words for ch in w.text):
                    cell = out[k].pop(column)
                    out[start][column] = cell[:2] + [n - start]
            start = n
        return [row for row in out if row] if any(not row for row in out) else out

    @staticmethod
    def white_strips(lines, x0, x1, least=0.45):
        """Places between the columns of a table without upright lines."""
        full = [p for p in lines if len(p) > 1]
        size = median([p[0][0].size for p in full])
        cover = defaultdict(int)
        spans = [[(p[0].x0, p[-1].x1) for p in line] for line in full]

        def heading(a, b):
            """True for the common heading of several columns."""
            return sum(1 for line in spans if sum(1 for c, d in line if a - 1.5 * size < (c + d) / 2 < b + 1.5 * size and
                                                  d - c < 0.8 * (b - a + 3 * size)) > 1) >= max(2, 0.3 * len(spans))
        few = sum(map(len, full)) < 2000
        over = len(full) > 3 and len(full[0]) <= 0.67 * len(full[1]) and any(  # the first line holds a heading of several columns
            any(a < c2 and b > d1 for (_, d1), (c2, _) in zip(spans[1], spans[1][1:])) for a, b in spans[0])
        for line in full[1:] if over else full:
            for piece in line:
                if few and heading(piece[0].x0, piece[-1].x1):
                    continue
                for x in range(int(piece[0].x0), int(piece[-1].x1) + 1):
                    cover[x] += 1
        limit = max(0, int(0.12 * len(full)))
        cuts, start = [], None
        first, last = min(p[0][0].x0 for p in full), max(p[-1][-1].x1 for p in full)
        for x in range(int(first), int(last) + 2):
            if cover[x] <= limit:
                start = x if start is None else start
            elif start is not None:
                if x - start >= least * size:
                    cuts.append((start + x) / 2)
                start = None
        return [c for c in cuts if first + 2 < c < last - 2]

    # ---------- drawings and pictures ----------
    def find_pictures(self, page, words, across, down, drawn, images, areas, number, frames=()):
        taken = [(a.x0 - a.ruled * 4, a.bottom - a.ruled * 4, a.x1 + a.ruled * 4, a.top + a.ruled * 4) for a in areas]

        def free(b):  # the pieces of the border of a table lie at its edge
            return not any(touch(b, t, -1) or t[0] - 2 <= b[0] and t[1] - 2 <= b[1] and b[2] <= t[2] + 2 and b[3] <= t[3] + 2 for t in taken)
        boxes, weight, objects = [], [], []
        for strip in {b for b, n in drawn if n in (4, 5) and self.is_strip(b, words, drawn, images)}:
            held = [b for b, _ in images if inside_box_of(b, strip)]
            whole = tuple(f(b[k] for b in held) for k, f in enumerate((min, min, max, max)))
            drawn = [(whole if b == strip else b, n) for b, n in drawn]
        for box, segments in drawn:
            if free(box):
                dot = max(box[2] - box[0], box[3] - box[1]) < 2  # the corner of a frame
                boxes.append(box), weight.append(0.25 if dot else 1 if segments <= 5 else 3), objects.append(None)
        for box in across + down:
            if free(box):
                boxes.append(box), weight.append(0.25), objects.append(None)
        for box, obj in images:
            if free(box):
                boxes.append(box), weight.append(100), objects.append(obj)
        out = []
        groups = []
        for box, members in clusters(boxes, 4):
            within = [t for t in words if inside_box(t, box)]
            if len(members) > 1 and self.has_phrases(within):
                # A page or a part of it in a frame: only what is drawn inside counts.
                rest = [m for m in members if weight[m] > 1]
                groups.extend((b, [rest[k] for k in part]) for b, part in clusters([boxes[m] for m in rest], 4))
            else:
                groups.append((box, members))
        for box, members in groups:
            w, h = box[2] - box[0], box[3] - box[1]
            heavy = sum(weight[m] for m in members)
            pictures = [m for m in members if objects[m] is not None]
            if len(pictures) == 1 and (len(members) == 1 or heavy < 103):
                box = boxes[pictures[0]]
                if min(w, h) < 8 or w * h < 150:
                    continue
                over = [t for t in words if inside_box(t, box)]
                if sum(len(t.text) for t in over) > 400 or not over:
                    name = self.image(page, box, objects[pictures[0]])
                else:
                    name = self.render(page, box, 3)
                if name:
                    area = Area("picture", box, number, name)
                    if sum(len(t.text) for t in over) > 400:  # text printed over a picture stays text
                        area.top = area.bottom = box[3]
                    out.append(area)
                continue
            if not pictures and (heavy < 6 or w < 30 or h < 25):
                continue
            if not pictures and self.is_shade(box, [boxes[m] for m in members if weight[m] > 1]) and any(inside_box(t, box) for t in words):
                continue
            if not pictures and all(weight[m] == 1 for m in members) and self.is_listing(box, [boxes[m] for m in members], words):
                continue
            if w * h > 0.85 * self.width * self.height and not pictures and heavy < 200:
                continue
            within = [t for t in words if inside_box(t, box)]
            text = sum(len(t.text) for t in within)
            if text > 300 and self.is_prose(within, w):
                continue  # a frame or shade behind text
            if text > 30:
                box = self.above_caption(box, within, [boxes[m] for m in members])
            cut = frames if heavy > 20 and w * h > 0.1 * self.width * self.height else ()
            if cut:  # the frame round a drawing and its caption would hide the caption
                named = [p for p in self.pieces(words) if FRAMED_CAPTION.match(line_text(p)) or CAPTION_START.match(line_text(p))]
                cut = [f for f in cut if not any(inside_box(p[0], f) for p in named)]
            while more := [f for f in cut if touch(box, f, -4) and union(box, f) != box and sum(
                    len(t.text) for t in words if inside_box(t, f)) < 300 and not any(
                    touch(f, t) for t in taken)]:  # frames that it would cut belong to it
                box = union(box, more[0])
            # The labels at the edges belong to the drawing too.
            wide = (box[0] - 14, box[1] - 12, box[2] + 14, box[3] + 6)
            for t in words:
                if inside_box(t, wide) and not inside_box(t, box) and len(t.text) <= 12 and \
                        self.is_label(t, words):
                    box = union(box, (t.x0, t.y - 0.25 * t.size, t.x1, t.y + 0.8 * t.size))
            name = self.render(page, box, 3)
            if name:
                out.append(Area("picture", box, number, name))
        return out

    def is_strip(self, box, words, drawn, images):
        """True for a coloured strip along most of the page with no more than a logo or two on it: only these are pictures."""
        if box[3] - box[1] < 0.5 * self.height or box[2] - box[0] > 0.4 * self.width or any(inside_box(w, box) for w in words):
            return False
        held = [b for b, _ in images if inside_box_of(b, box)]
        parts = [b for b, _ in drawn if b != box and touch(b, box)]
        return bool(held) and sum((b[2] - b[0]) * (b[3] - b[1]) for b in held) < 0.4 * (box[2] - box[0]) * (box[3] - box[1]) and \
            all(b[3] - b[1] > 0.9 * (box[3] - box[1]) or any(touch(b, h, 12) for h in held) for b in parts)

    def join_pictures(self, page, words, areas, number):
        """Pictures that stand side by side without a word between them become one, so that they stay side by side."""
        def box_of(a):
            return a.x0, a.bottom, a.x1, a.top
        pictures = [[box_of(a), [a]] for a in areas if a.kind == "picture" and a.top > a.bottom and a.top - a.bottom < 4 * (a.x1 - a.x0)]
        if not 1 < len(pictures) < 60:
            return areas
        others = [box_of(a) for a in areas if not any(a is p[1][0] for p in pictures)]
        n = 0
        while n < len(pictures):
            box, members = pictures[n]
            for m in range(n + 1, len(pictures)):
                other = pictures[m][0]
                whole = union(box, other)
                level = min(box[3], other[3]) - max(box[1], other[1])
                if self.look and max(box[0], other[0]) - min(box[2], other[2]) > 0.1 * self.width:
                    continue  # logos at both sides of a page: a table without lines keeps them there
                if (level > 0.3 * min(box[3] - box[1], other[3] - other[1]) or touch(box, other)) and not any(inside_box(w, whole) for w in words
                                                                                        if not inside_box(w, box) and not inside_box(w, other)) and \
                        not any(touch(whole, b) for b in others):
                    pictures[n] = [whole, members + pictures.pop(m)[1]]
                    n = -1
                    break
            n += 1
        out, gone = [], set()
        for box, members in pictures:
            if self.look and len(members) > 1:  # without the tops of the letters that stand under it or the ends of those over it
                for w in words:
                    low, high = w.y - 0.25 * w.size, w.y + 0.95 * w.size
                    if w.x0 < box[2] and w.x1 > box[0] and not inside_box(w, box):
                        if low < box[1] < high < box[1] + 0.2 * (box[3] - box[1]):
                            box = box[0], high, box[2], box[3]
                        elif low < box[3] < high and low > box[3] - 0.2 * (box[3] - box[1]):
                            box = box[0], box[1], box[2], low
            name = self.render(page, box, 3, 0 if self.look else 1.5) if len(members) > 1 else None
            if name:
                out.append(Area("picture", box, number, name))
                gone.update(map(id, members))
        return [a for a in areas if id(a) not in gone] + out

    def find_bars(self, page, words, number):
        """Barcodes written with the letters of a font: as letters they would say nothing."""
        boxes = [(w.x0, w.y - 0.25 * w.size, w.x1, w.y + 0.8 * w.size) for w in words if w.math == "bars"]
        out = []
        for box, _ in clusters(boxes, 3) if boxes else ():
            box = self.only_bars(page, box)
            name = self.render(page, box, 4, 0)
            if name:
                out.append(Area("picture", box, number, name))
        return out

    def only_bars(self, page, box):
        """The box of a bar code without what stands right over and under it: words, or the line of a frame."""
        scale, (x0, y0, x1, y1) = 4, box
        x0, y0, x1, y1 = max(0, x0), max(0, y0), min(self.width, x1), min(self.height, y1)
        if self.turn or self.mirrored or x1 - x0 < 10 or y1 - y0 < 2:
            return box
        picture = page.render(scale=scale, crop=(x0, y0, self.width - x1, self.height - y1), grayscale=True, may_draw_forms=False).to_pil().convert("L")
        wide, high = picture.size
        rows = [picture.crop((0, k, wide, k + 1)).point(lambda v: 255 * (v > 127)).tobytes() for k in range(high)]
        middle = rows[high // 2]
        if len(set(middle)) < 2:
            return box

        def same(row):
            return sum(a != b for a, b in zip(row, middle)) < 0.06 * wide
        top = low = high // 2
        while top and same(rows[top - 1]):
            top -= 1
        while low < high - 1 and same(rows[low + 1]):
            low += 1
        return (x0, y1 - (low + 1) / scale, x1, y1 - top / scale) if low - top > 0.3 * high else box

    def find_box_charts(self, page, words, drawn, number):
        """Drawings that show words in boxes beside and under each other, with rounded corners or as arrows. As text, the words
        of boxes that stand side by side would become one line."""
        boxes = []
        for box, segments in drawn:
            w, h = box[2] - box[0], box[3] - box[1]
            if segments > 5 and 40 < w < 0.9 * self.width and 15 < h < 0.5 * self.height and \
                    not any(all(abs(a - b) < 6 for a, b in zip(box, old)) for old in boxes) and \
                    0 < sum(len(t.text) for t in words if inside_box(t, box)) < 250:
                boxes.append(box)
            if len(boxes) > 200:
                return []
        out = []
        for box, members in clusters(boxes, 20) if len(boxes) > 3 else ():
            held = [boxes[m] for m in members]
            beside = sum(1 for n, a in enumerate(held) for b in held[:n] if abs(a[3] - b[3]) < 6 and (a[2] < b[0] + 2 or b[2] < a[0] + 2))
            within = [t for t in words if inside_box(t, box)]
            free = sum(len(t.text) for t in within if not any(inside_box(t, b) for b in held))
            if len(held) < 4 or beside < 2 or free > 0.3 * sum(len(t.text) for t in within):
                continue
            name = self.render(page, box, 3)
            if name:
                out.append(Area("picture", box, number, name))
        return out

    def find_frame_charts(self, page, words, lines, drawn, frames, number):
        """Drawings that show words in frames beside and under each other, with lines or arrows from one to another."""
        if len(frames) < 5:
            return []
        loose = []  # the lines that lead from a frame to another
        for line, arrow in [(line, False) for line in lines] + [(box, True) for box, segments in drawn if segments < 4]:
            a, b, c, d = line
            if max(c - a, d - b) < 8 or c - a > 0.7 * self.width or any(x0 - 3 < (a + c) / 2 < x1 + 3 and y0 - 3 < (b + d) / 2 < y1 + 3 for x0, y0, x1, y1 in frames):
                continue
            if arrow or any(touch(line, f, 16) for f in frames):
                loose.append(line)
        out = []
        for box, members in clusters(frames + loose, 24) if len(loose) > 1 else ():
            held = [frames[m] for m in members if m < len(frames)]
            beside = sum(1 for n, a in enumerate(held) for b in held[:n] if min(a[3], b[3]) > max(a[1], b[1]) and (a[2] < b[0] + 2 or b[2] < a[0] + 2))
            within = [t for t in words if inside_box(t, box)]
            free = sum(len(t.text) for t in within if not any(inside_box(t, b) for b in held))
            rules = [loose[m - len(frames)] for m in members if m >= len(frames)]
            under = defaultdict(set)  # lines of one width, one under another: those between the rows of a table
            for x0, y0, x1, y1 in rules:
                if y1 - y0 < 2 and x1 - x0 > 20:
                    under[round(x0), round(x1)].add(round(y0 / 4))
            if any(len(heights) > 4 for heights in under.values()):
                continue
            if len(held) < 5 or beside < 2 or len(rules) < 2 or free > 0.3 * sum(len(t.text) for t in within):
                continue
            name = self.render(page, box, 3)
            if name:
                out.append(Area("picture", box, number, name))
        return out

    @staticmethod
    def is_shade(box, parts):
        """True if each of these drawn parts fills the whole box: the frame or the coloured ground of a text."""
        return bool(parts) and all(c - a > 0.95 * (box[2] - box[0]) - 3 and d - b > 0.95 * (box[3] - box[1]) - 3 for a, b, c, d in parts)

    @staticmethod
    def is_listing(box, parts, words):
        """True for text on a coloured ground that is drawn line by line, such as a program listing: one part fills the whole box,
        and each of the others its whole width; or the lines fill the box together, with narrow strips at their sides."""
        wide, high = box[2] - box[0], box[3] - box[1]
        sides = [part for part in parts if part[2] - part[0] < 12 and min(part[0] - box[0], box[2] - part[2]) < 6]
        lines = [part for part in parts if part not in sides]
        if sides and len(lines) > 2 and all(c - a > 0.9 * wide - 14 and d - b < 40 for a, b, c, d in lines) and \
                sum(d - b for _, b, _, d in set(lines)) > 0.9 * high:
            rows = defaultdict(list)
            for t in words:
                if inside_box(t, box):
                    rows[round(t.y)].append(t)
            # remarks far behind the lines would be read as a text column of their own
            return sum(len(t.text) for row in rows.values() for t in row) >= 20 and not any(
                b.x0 - a.x1 > 5 * a.size for row in rows.values() for row in [sorted(row, key=lambda t: t.x0)] for a, b in zip(row, row[1:]))
        return len(parts) > 1 and any(d - b > 0.95 * high - 3 for a, b, c, d in parts) and \
            all(c - a > 0.9 * wide - 14 and (d - b < 40 or d - b > 0.95 * high - 3) for a, b, c, d in parts) and \
            sum(len(t.text) for t in words if inside_box(t, box)) >= 20

    def find_drawn_text(self, page, words, areas, number):
        """Text that is only drawn, and is not in a picture already: what stands at a picture, such as the words under a chart,
        becomes a part of it, and other lines that belong together become a picture of their own."""
        own = [(w.x0, w.y, w.x1, w.y + 0.6 * w.size) for w in words if not any(inside(w, a) for a in areas)]
        rows = [(b, n) for b, n in self.drawn_rows if not any(
            a.x0 <= b[0] and b[2] <= a.x1 and a.bottom <= b[1] and b[3] <= a.top or a.kind != "picture" and
            touch(b, (a.x0, a.bottom, a.x1, a.top)) for a in areas) and not any(touch(b, t) for t in own)]
        out = []
        for box, members in clusters([b for b, _ in rows], 7):
            near = sorted((a for a in areas if touch(box, (a.x0, a.bottom, a.x1, a.top), 26)), key=lambda a: (
                max(a.x0 - box[2], box[0] - a.x1, 0) + max(a.bottom - box[3], box[1] - a.top, 0)))
            if near and near[0].kind == "picture":
                picture = near[0]
                whole = union(box, (picture.x0, picture.bottom, picture.x1, picture.top))
                if picture.top > picture.bottom and not any(touch(whole, t) for t in own) and not any(
                        touch(whole, (a.x0, a.bottom, a.x1, a.top)) for a in areas if a is not picture):
                    name = self.render(page, whole, 3)
                    if name:
                        picture.data = name
                        picture.x0, picture.bottom, picture.x1, picture.top = whole
                    continue
            if sum(rows[m][1] for m in members) < LEAST_DRAWN:
                continue
            together = not near and not any(touch(box, t) for t in own)
            for part in [box] if together else [rows[m][0] for m in members if rows[m][1] >= LEAST_DRAWN_PART]:
                name = self.render(page, part, 3)
                if name:
                    out.append(Area("picture", part, number, name))
                    self.drawn_parts.add(number)
        return out

    def above_caption(self, box, words, parts):
        """The box of a picture that stands in a frame together with its caption, without the caption, which is text."""
        for piece in self.pieces(words):
            first, text = piece[0], " ".join(w.text for w in piece)
            if not FRAMED_CAPTION.match(text) or len(text) < 9:
                continue
            under = [p for p in self.pieces([w for w in words if w.y < first.y + 1]) if p[0].size < 1.5 * first.size]
            level = first.y + 0.95 * first.size
            if sum(len(w.text) for p in under for w in p) < 20 or box[3] - level < 30 or \
                    any(b[1] < first.y and b[3] < level + 2 and max(b[2] - b[0], b[3] - b[1]) > 7 and
                        b[2] - b[0] < 0.8 * (box[2] - box[0]) for b in parts) or \
                    len({round(p[0].x0 / 20) for p in under}) > 0.7 * len(under) > 2:  # something drawn, or labels, stand under it
                continue
            return box[0], level, box[2], box[3]
        return box

    @staticmethod
    def has_phrases(words):
        """True if these words are mostly sentences and not the labels of a drawing."""
        rows = defaultdict(list)
        for w in words:
            rows[round(w.y)].append(w)
        letters = 0
        for row in rows.values():
            row.sort(key=lambda w: w.x0)
            run = [row[0]]
            for w in row[1:] + [None]:
                if w and w.x0 - run[-1].x1 < 0.6 * w.size:
                    run.append(w)
                    continue
                if sum(1 for q in run if len(q.text) > 2 and q.text.strip(".,:;()").isalpha()) > 2:
                    letters += sum(len(q.text) for q in run)
                run = [w]
        return letters > 250 and letters > 0.5 * sum(len(w.text) for w in words)

    @staticmethod
    def is_label(word, words):
        """True if a word stands on a line of few letters, unlike a word of a paragraph."""
        near = [w for w in words if abs(w.y - word.y) < 1 and -60 < w.x0 - word.x0 < 60 and w is not word]
        close = [w for w in near if 0 <= w.x0 - word.x1 < 0.5 * word.size or 0 <= word.x0 - w.x1 < 0.5 * word.size]
        return len(close) == 0

    @staticmethod
    def is_prose(words, width):
        rows = defaultdict(list)
        for w in words:
            rows[round(w.y)].append(w)
        long = 0
        for row in rows.values():
            if sum(len(w.text) for w in row) > 30:
                long += 1
        return long >= 4 and long > 0.5 * len(rows)

    # ---------- columns and lines ----------
    @staticmethod
    def title_bars(words, drawn, across, down):
        """Coloured bars and flat frames with one line in them, such as the name of a chapter: [box]."""
        bars = []
        for box in [b for b, segments in drawn if segments in (4, 5)] + pdf_grid.frames(across, down):
            if 8 < box[3] - box[1] < 70 and box[2] - box[0] > 5 * (box[3] - box[1]):
                some = [w for w in words if box[1] < w.y < box[3] and box[0] < w.x0 and w.x1 < box[2]]
                if some and max(w.y for w in some) - min(w.y for w in some) < 0.3 * some[0].size:
                    bars.append(box)
        return bars

    def layout(self, page, words, areas, number):
        if self.width > 1.2 * self.height and (blocks := self.spread(words, areas)):
            out, self.columns = [], 0
            for some, those in blocks:
                items = []
                pieces = self.pieces(some)
                gutter = some and self.gutter(pieces, min(w.x0 for w in some), max(w.x1 for w in some))
                cuts = [gutter] if gutter else []
                self.arrange(self.cut_pieces(pieces, cuts), those, cuts, items, number)
                first = len(out)
                for part in items:
                    out += self.formulas(page, part, number) if part and not isinstance(part, Area) else [part] if part else []
                self.starts.update(line for line in out[first:first + 1] if isinstance(line, Line))
            return out
        pieces = self.page_pieces(words)
        gutter = self.gutter(pieces, 0, self.width)
        if gutter:
            self.gutters[round(gutter / 6)] += 1
        elif len(pieces) > 6 and self.gutters:
            place, times = self.gutters.most_common(1)[0]
            if times >= 1:
                gutter = self.gutter(pieces, 0, self.width, hint=place * 6)
        items = []
        self.columns = 0
        cuts = self.narrow_columns(pieces, self.many_columns)
        if cuts:
            self.many_columns = cuts
        cuts = cuts or [gutter] if cuts or gutter else []
        self.arrange(self.cut_pieces(pieces, cuts), areas, cuts, items, number)
        items = self.marked_order(items, words, areas, number)
        out = []
        for part in items:
            out += self.formulas(page, part, number) if part and not isinstance(part, Area) else [part] if part else []
        return out

    def spread(self, words, areas):
        """[(words, areas)] of the blocks of a wide page, such as two pages of a brochure printed side by side, in the order they
        are read: it is divided at its empty strips, again and again. [] if it has no blocks beside each other."""
        boxes = [((w.x0, w.y - 0.2 * w.size, w.x1, w.y + 0.75 * w.size), w) for w in words]
        boxes += [((a.x0, a.bottom, a.x1, a.top), a) for a in areas]
        if sum(len(w.text) for w in words) < 1200 or len(boxes) > 20_000:
            return []
        usual = median(w.size for w in words)

        def strips(part, side):
            """[(width, where it begins, where it ends)] of the strips that nothing runs over, across (0) or down (1)."""
            out, edge = [], None
            for box, _ in sorted(part, key=lambda b: b[0][side]):
                if edge is not None and box[side] > edge:
                    out.append((box[side] - edge, edge, box[side]))
                edge = box[side + 2] if edge is None else max(edge, box[side + 2])
            return out

        def sides(part, side, strip):
            middle = (strip[1] + strip[2]) / 2
            return [b for b in part if b[0][side + 2] <= middle], [b for b in part if b[0][side] >= middle]

        def two_columns(left, right):
            """False if the parts are the names and the texts of a list, or too little to be columns."""
            lines = []
            for part in (left, right):
                own = [b for b in part if isinstance(b[1], Word)]
                lines.append(self.pieces([b[1] for b in own]))
                if not own and not part or own and len(own) == len(part) and (
                        len({round(p[0].y) for p in lines[-1]}) < 3 or max(b[0][2] for b in own) - min(b[0][0] for b in own) < 5 * usual):
                    return False
            if not lines[0] or not lines[1]:
                return True
            heights = [p[0].y for p in lines[1]]
            beside = sum(any(abs(p[0].y - y) < 0.15 * usual for y in heights) for p in lines[0])
            return not (beside > 0.7 * len(lines[0]) and len(lines[0]) < 0.8 * len(lines[1]) and median(
                sum(len(w.text) for w in p) for p in lines[0]) < 20)

        def cuts_line(left, right):
            """True if a line in large letters, such as a title over both columns, goes on from one part into the other."""
            first = [b[1] for b in right if isinstance(b[1], Word) and b[1].size > 1.15 * usual]
            return any(isinstance(w, Word) and w.size > 1.15 * usual and any(
                abs(w.y - f.y) < 0.1 * w.size and abs(w.size - f.size) < 0.5 and -1 < f.x0 - w.x1 < 1.1 * w.size for f in first) for _, w in left)

        def down_cut(part, loose=False):
            """The two parts beside each other, or None. loose: pictures may reach over the strip between two columns of text."""
            text = [b for b in part if isinstance(b[1], Word)] if loose else part
            size = median([b[1].size for b in part if isinstance(b[1], Word)] or [usual])
            for strip in sorted(strips(text, 0), reverse=True)[:6]:
                if strip[0] < (0.55 if loose else 0.9) * size:
                    break
                found = sides(text, 0, strip)
                if not two_columns(*found) or cuts_line(*found):
                    continue
                if loose:
                    lines = [[p[-1].x1 - p[0].x0 for p in self.pieces([b[1] for b in side])] for side in found]
                    if min(map(len, lines)) < 5 or min(map(len, lines)) < 8 and min(map(median, lines)) < 12 * usual:
                        continue
                    for b in part:
                        if not isinstance(b[1], Word):
                            found[b[0][0] + b[0][2] > strip[1] + strip[2]].append(b)
                return found
            return None

        def divide(part, depth=0):
            if depth < 12 and len(part) > 5:
                for loose in (False, True):
                    if found := down_cut(part, loose):
                        return divide(found[0], depth + 1) + divide(found[1], depth + 1)
                    for strip in sorted(strips(part, 1), reverse=True)[:12]:
                        if strip[0] < 0.25 * usual:
                            break
                        under, over = sides(part, 1, strip)
                        if down_cut(over, loose) or down_cut(under, loose):
                            return divide(over, depth + 1) + divide(under, depth + 1)
            return [part]
        parts = divide(boxes)
        if len(parts) < 3:
            return []
        return [([b[1] for b in part if isinstance(b[1], Word)], [b[1] for b in part if not isinstance(b[1], Word)]) for part in parts]

    def marked_order(self, items, words, areas, number):
        """The columns of a page in the order that the marks of the file tell, if they tell another one than the look
        and if the parts of the page can be read in that order."""
        tagged = defaultdict(list)
        for w in words:
            if w.tag is not None and not w.tag.note:
                tagged[w.tag].append(w)
        if len(tagged) < 3 or sum(len(w.text) for part in tagged.values() for w in part) < 0.8 * sum(len(w.text) for w in words):
            return items
        blocks = sorted(tagged, key=lambda b: b.order)
        boxes = {b: pdf_marks.extent(tagged[b]) for b in blocks}
        way = [w.tag for part in items for line in part if isinstance(line, Line) for w in line.words if w.tag in boxes]
        way = [b for n, b in enumerate(way) if not n or b is not way[n - 1]]
        seen = [b.order for b in dict.fromkeys(way)]
        mixed = len(way) - len(seen) > 4  # lines that run from one part into another one beside it
        if all(a < b for a, b in zip(seen, seen[1:])) and not mixed or not pdf_marks.goes_well([boxes[b] for b in blocks]):
            return items
        if not mixed and pdf_marks.goes_well([boxes[b] for b in sorted(blocks, key=lambda b: seen.index(b.order) if b.order in seen else -1)]) and \
                self.columns < 3:
            return items  # both can be read: what stands beside the text is a matter of taste
        loose = [(pdf_marks.extent(piece), piece, None) for piece in self.pieces([w for w in words if w.tag not in boxes])]
        loose += [((a.x0, a.bottom, a.x1, a.top), None, a) for a in areas]
        runs = []  # [box, words, areas]: parts that stand one under the other with nothing beside them
        for n, block in enumerate(blocks):
            box = boxes[block]
            if runs:
                whole = union(runs[-1][0], box)
                before = boxes[blocks[n - 1]]
                if box[3] <= before[1] + 2 and not any(touch(whole, boxes[b]) for b in blocks if b not in runs[-1][3] and b is not block):
                    runs[-1][0] = whole
                    runs[-1][1] += tagged[block]
                    runs[-1][3].add(block)
                    continue
            runs.append([box, list(tagged[block]), [], {block}])
        for box, piece, area in loose:  # pictures, notes and what has no marks go with the text above them
            above = [r for r in runs if r[0][0] < box[2] and r[0][2] > box[0] and r[0][3] > box[3]]
            run = min(above, key=lambda r: abs(max(r[0][1], box[3]) - box[3])) if above else runs[0]
            if area:
                run[2].append(area)
            else:
                run[1].extend(piece)
        out = []
        for box, some, those, _ in runs:
            self.column(self.pieces(some), those, out, number)
        self.marked += 1
        return out

    @staticmethod
    def pieces(words):
        """Parts of lines: words on one line without a wide gap between them."""
        out = []
        order = sorted(words, key=lambda w: (-w.y, w.x0))
        rows = []
        for w in order:
            for row in rows[-3:]:
                if abs(row[0].y - w.y) < 0.12 * max(w.size, 6):
                    row.append(w)
                    break
            else:
                rows.append([w])
        for row in rows:
            row.sort(key=lambda w: w.x0)
            piece = [row[0]]
            for w in row[1:]:
                if w.x0 - max(p.x1 for p in piece[-3:]) > 1.0 * max(w.size, piece[-1].size):
                    out.append(piece)
                    piece = []
                piece.append(w)
            out.append(piece)
        return out

    def page_pieces(self, words):
        """The parts of the lines of a page. Where two columns stand so close to each other that their lines were taken
        for one, they are divided: the narrow gaps of nearly all of these lines are at one place."""
        pieces = self.pieces(words)
        between = sorted((b.x0 - a.x1) / (a.size or 1) for p in pieces for a, b in zip(p, p[1:]))
        least = max(0.55, 1.7 * between[len(between) // 2]) if between else 1  # in parts of the size of the letters
        gaps = []  # (left end, right end, number of the piece, number of the word after it)
        for n, piece in enumerate(pieces):
            edge = piece[0].x1
            for k, (a, b) in enumerate(zip(piece, piece[1:]), 1):
                if b.x0 - edge > least * max(a.size, b.size) and 0.25 * self.width < b.x0 < 0.75 * self.width:
                    gaps.append((edge, b.x0, n, k))
                edge = max(edge, b.x1)
        if len(gaps) < 6:
            return pieces
        places = Counter(round(right) for _, right, _, _ in gaps)
        x = max(places, key=lambda k: places[k - 1] + places[k] + places[k + 1]) - 1.5  # where the right column begins
        cuts = {n: k for left, right, n, k in gaps if left < x - 1 and x - 1 < right}
        wide = [n for n, piece in enumerate(pieces) if piece[0].x0 < x - 20 and piece[-1].x1 > x + 20]
        if len(cuts) < 6 or len(cuts) < 0.6 * len(wide) or self.gutter(pieces, 0, self.width):
            return pieces  # with a wider strip on the page, these are the gaps after the numbers of a list
        out = []
        for n, piece in enumerate(pieces):
            out += [piece[:cuts[n]], piece[cuts[n]:]] if n in cuts else [piece]
        found = self.gutter(out, 0, self.width)
        return out if found and abs(found - x) < 12 else pieces

    @staticmethod
    def gutter(pieces, x0, x1, hint=None):
        """The place of the empty strip between two columns of text, or None."""
        width = x1 - x0
        spans = [(p[0].x0, max(w.x1 for w in p), p[0].size, sum(len(w.text) for w in p)) for p in pieces]
        spans = [s for s in spans if s[3] > 2 and s[0] >= x0 - 1 and s[1] <= x1 + 1]
        if len(spans) < 8:
            return None
        best = None
        lefts, rights = sorted(s[1] for s in spans), sorted(s[0] for s in spans)
        places = range(int(x0 + 0.25 * width), int(x0 + 0.75 * width), 2) if hint is None else \
            range(hint - 14, hint + 16, 2)
        for x in places:
            left, right = bisect_right(lefts, x), len(rights) - bisect_left(rights, x)
            cross = len(spans) - left - right
            if min(left, right) < (6 if hint is None else 2):
                continue
            score = min(left, right) - cross
            if best is None or score > best[0]:
                best = (score, x, cross, x)
            elif score == best[0]:
                best = best[:3] + (x,)
        if best is None:
            return None
        x = (best[1] + best[3]) / 2
        left = [s for s in spans if s[1] <= x]
        right = [s for s in spans if s[0] >= x]
        if not left or not right or best[2] > (2.0 if hint else 1.2) * min(len(left), len(right)) + (6 if hint else 0):
            return None
        for side in (left, right):
            a, b = min(s[0] for s in side), max(s[1] for s in side)
            lengths = sorted(s[1] - s[0] for s in side)
            if hint is None and lengths[int(len(lengths) * 0.6)] < 0.6 * (b - a) or \
                    hint is not None and lengths[-1] < 0.25 * width:
                return None
            if sum(s[3] for s in side) < 12 * len(side):
                return None
        return x

    @staticmethod
    def narrow_columns(pieces, before=(), full=0.62):
        """The empty strips between three or more columns of text, or []. before: those of an earlier page, which need
        less proof when they fit this page as well. full: the part of the column that half of its lines fill at least."""
        spans = [(p[0].x0, max(w.x1 for w in p), sum(len(w.text) for w in p)) for p in pieces]
        spans = [s for s in spans if s[2] > 2]
        if len(spans) < (9 if before else 18):
            return []
        x0, x1 = min(s[0] for s in spans), max(s[1] for s in spans)
        crossed = defaultdict(int)  # how many parts of lines run over a place
        for a, b, _ in spans:
            for x in range(int(a), int(b) + 1):
                crossed[x] += 1
        few = min(0.12 * len(spans), max(3, 0.25 * max(crossed.values())))
        strips = []
        for x in range(int(x0) + 30, int(x1) - 29):
            if crossed[x] <= few:
                if strips and strips[-1][-1] == x - 1:
                    strips[-1].append(x)
                else:
                    strips.append([x])
        places = []
        for strip in strips:  # the emptiest place of each strip
            least = min(crossed[x] for x in strip)
            low = [x for x in strip if crossed[x] == least]
            if len(low) > 3:
                places.append((low[0] + low[-1]) / 2)

        def sound(cuts, proof):
            """True if text in lines of about one length stands between all the cuts."""
            sides = [x0 - 1] + cuts + [x1 + 1]
            widths, starts = [], []
            for a, b in zip(sides, sides[1:]):
                own = [s for s in spans if s[0] >= a - 1 and s[1] <= b + 1]
                if len(starts) > 1 and b == sides[-1] and 0 < len(own) < proof:
                    # The text ends at the top of the last column, which begins as far from the one before as that from its own.
                    left, right = min(s[0] for s in own), max(s[1] for s in own)
                    step = (starts[-1] - starts[0]) / (len(starts) - 1)
                    return max(widths) < 1.3 * min(widths) and abs(left - starts[-1] - step) < 0.08 * step and \
                        right - left < 1.1 * max(widths)
                if len(own) < proof or sum(s[2] for s in own) < 14 * len(own):
                    return False
                left, right = min(s[0] for s in own), max(s[1] for s in own)
                lengths = sorted(s[1] - s[0] for s in own)
                if lengths[int(0.5 * len(lengths))] < full * (right - left):
                    return False
                widths.append(right - left)
                starts.append(left)
            return len(cuts) > 1 and max(widths) < 1.3 * min(widths)
        if before and all(crossed[int(x)] <= 2 * few for x in before) and sound(list(before), 3):
            return list(before)
        for count in range(min(len(places), 5), 1, -1):
            step = (x1 - x0) / (count + 1)  # the columns are about equally wide
            near = [sorted((x for x in places if abs(x - x0 - k * step) < 0.35 * step), key=lambda x: abs(x - x0 - k * step))[:4]
                    for k in range(1, count + 1)]
            for cuts in product(*near):
                if sound(list(cuts), 6):
                    return list(cuts)
        return []

    @staticmethod
    def cut_pieces(pieces, cuts):
        """Lines of two columns were taken for one where a large heading begins near the border: divide them."""
        for x in cuts:
            out = []
            for p in pieces:
                k = next((n for n, w in enumerate(p) if w.x0 >= x), 0)
                a, b = p[k - 1], p[k]
                if k and max(w.x1 for w in p[:k]) <= x and abs(a.size - b.size) > 0.1 * a.size and b.x0 - a.x1 > 0.8 * min(a.size, b.size):
                    out += [p[:k], p[k:]]
                else:
                    out.append(p)
            pieces = out
        return pieces

    def arrange(self, pieces, areas, cuts, out, number):
        """Put the parts of a page in reading order. cuts: the places between the columns. What runs across all columns
        divides them."""
        if not cuts:
            self.blocks(pieces, areas, out, number)
            return
        across, columns = [], [[] for _ in range(len(cuts) + 1)]
        edges = min((p[0].x0 for p in pieces), default=0), max((p[-1].x1 for p in pieces), default=0)
        bars = [b for b in self.bars if b[0] < min(cuts[0] - 20, edges[0] + 30) and b[2] > max(cuts[-1] + 20, edges[1] - 30)]
        partly = []  # what runs across some of the columns only
        sizes = Counter()
        for p in pieces:
            sizes[round(p[0].size * 2) / 2] += sum(len(w.text) for w in p)
        usual = max((size for size, n in sizes.items() if n >= 0.25 * sizes.total()), default=max(sizes, default=0))  # of the text
        texts = [(p[0].x0, max(w.x1 for w in p), p[0].y) for p in pieces]
        for part in [*pieces, *areas]:
            if isinstance(part, Area):
                a, b, y, room = part.x0, part.x1, part.y, 6
            else:
                a, b, y, room = part[0].x0, max(w.x1 for w in part), part[0].y, 2
            column = next((k for k in range(len(cuts) + 1) if (not k or a >= cuts[k - 1] - room) and (k == len(cuts) or b <= cuts[k] + room)), None)
            if bars and not isinstance(part, Area) and any(c[1] < y and y + 0.6 * part[0].size < c[3] and c[0] < a and b < c[2] for c in bars):
                across.append((part, y))
            elif column is not None:
                if not isinstance(part, Area) and part[0].size >= 1.15 * usual and self.is_page_title(part, column, cuts, texts, areas):
                    across.append((part, y))
                else:
                    columns[column].append((part, y))
            elif (a >= cuts[0] - room or b <= cuts[-1] + room) and (isinstance(part, Area) or any(
                    (c <= a - 2 and d <= a or c >= b) and abs(z - y) < 1.5 * part[0].size for c, d, z in texts)):
                partly.append((part, y, a, b))
            else:
                across.append((part, y))
        if partly and not [x for x in cuts if not any(a < x - 2 and b > x + 2 for _, _, a, b in partly)]:
            across += [i[:2] for i in partly]
            partly = []
        # Short pieces in the middle of a line that runs across the columns (after a wide gap) go with it.
        levels = [(y, p[0].size) for p, y in across if not isinstance(p, Area)]
        for side in columns:
            for item in list(side):
                if not isinstance(item[0], Area) and any(
                        abs(item[1] - y) < 1 or item[0][0].size < 0.87 * size and -0.3 * size < item[1] - y < 0.7 * size
                        for y, size in levels):
                    side.remove(item)
                    across.append(item)
        across.sort(key=lambda i: -(i[0].top if isinstance(i[0], Area) else i[1]))
        bands, band = [], []
        inside_columns = [i[1] for side in [*columns, partly] for i in side]
        for item in across:  # neighbours without column text between them are one band
            if band:
                high = min((i[0].bottom if isinstance(i[0], Area) else i[1]) for i in band)
                low = item[0].top if isinstance(item[0], Area) else item[1]
                if any(low < y < high for y in inside_columns):
                    bands.append(band)
                    band = []
            band.append(item)
        if band:
            bands.append(band)
        top = float("inf")

        def split(items):
            return [i[0] for i in items if not isinstance(i[0], Area)], [i[0] for i in items if isinstance(i[0], Area)]

        def side_parts(high, low):
            wide = [i for i in partly if low <= i[1] < high]
            free = next((x for x in cuts if not any(a < x - 2 and b > x + 2 for _, _, a, b in wide)), None) if wide else None
            if free is None:
                for side in columns:
                    self.blocks(*split([i for i in side if low <= i[1] < high]), out, number)
                return
            place = cuts.index(free)
            for some, those, right in ((columns[:place + 1], cuts[:place], False), (columns[place + 1:], cuts[place + 1:], True)):
                items = [i for side in some for i in side if low <= i[1] < high] + [i for i in wide if (i[2] > free - 3) == right]
                self.arrange(*split(items), those, out, number)
        for band in bands:
            y = max(i[1] for i in band)
            side_parts(top, y)
            self.blocks(*split(band), out, number)
            top = y
        side_parts(top, -float("inf"))

    @staticmethod
    def is_page_title(part, column, cuts, texts, areas):
        """True for a heading over all columns that is short enough to stand in one of them: nothing stands beside it."""
        size, y = part[0].size, part[0].y
        x0, x1 = part[0].x0, part[-1].x1
        if any(a.bottom < y + 1.8 * size and a.top > y - size and (a.x1 < x0 or a.x0 > x1) for a in areas):
            return False
        others = [t for t in texts if t[1] <= x0 or t[0] >= x1]
        if any(y - 0.9 * size < t[2] < y + 1.4 * size for t in others):
            return False
        left, right = min(t[0] for t in texts), max(t[1] for t in texts)
        if abs(x0 + x1 - left - right) < 2 * size:  # in the middle of the page
            return True
        if column or abs(x0 - left) > 3 or min(w.size for w in part) < 0.9 * size:
            return False
        # The columns end above it, about even, and begin again below it at one height.
        sides = [[t[2] for t in texts if t[1] <= cuts[0] + 2], [t[2] for t in others if t[0] >= cuts[0] - 2]]
        above = [min((t for t in side if t > y), default=None) for side in sides]
        below = [max((t for t in side if t < y), default=None) for side in sides]
        return None not in above + below and abs(above[0] - above[1]) < 1.6 * size and abs(below[0] - below[1]) < 1.6 * size

    def blocks(self, pieces, areas, out, number, depth=0):
        """Blocks of text that stand side by side, as the addresses at the top of a letter, are read one after the other."""
        numbered = self.numbered_columns(pieces) if depth < 8 else None
        found = numbered or (self.beside(pieces, areas) if depth < 8 else None)
        if not found:
            self.column(pieces, areas, out, number)
            return
        x, high, low = found
        groups = [([], []) for _ in range(4)]  # above, left, right, below
        for n, some in enumerate((pieces, areas)):
            for one in some:
                y, x0 = (one.y, one.x0) if n else (one[0].y, one[0].x0)
                groups[0 if y > high else 3 if y < low else 1 if x0 < x else 2][n].append(one)
        for n, part in enumerate(groups):
            if part[0] or part[1]:
                place = len(out)
                self.blocks(part[0], part[1], out, number, depth + 1)
                self.starts.update([i for i in out[place] if isinstance(i, Line)][:1])
                if numbered and n in (1, 2):
                    self.listed.update(id(i) for some in out[place:] for i in some if isinstance(i, Line))
                elif numbered and n == 0:  # the heading over the list has the width of both columns
                    for line in (i for some in out[place:] for i in some if isinstance(i, Line)):
                        line.left, line.right = min(p[0].x0 for p in pieces), max(p[-1].x1 for p in pieces)

    @staticmethod
    def numbered_columns(pieces):
        """(x between them, top, foot) of two columns whose numbers go on from the foot of the left one to the top of the
        right one, as in a list of chapters, or None. Such lines often stand at the same heights, as the rows of a table do."""
        if not 8 <= len(pieces) <= 300:
            return None
        numbers = []
        for p in pieces:
            m = LIST_NUMBER.match(p[0].text)
            if m:
                numbers.append((p[0].y, p[0].x0, max(w.x1 for w in p), int(m[1]) if m[1].isdigit() else book_extras.roman(m[1]), m[1].isdigit()))
        numbers.sort(key=lambda n: -n[0])
        if sum(n[4] for n in numbers) < 0.5 * len(numbers):  # Roman ones, or else the page number is not one of them
            numbers = [n for n in numbers if not n[4]]
        elif numbers and numbers[-1][3] != max(n[3] for n in numbers):
            numbers.pop()
        if not 6 <= len(numbers) <= 200:
            return None
        size = median([p[0].size for p in pieces])
        for x in sorted({n[1] for n in numbers}):
            sides = [[n for n in numbers if n[1] < x], [n for n in numbers if n[1] >= x]]
            if min(map(len, sides)) < 3:
                continue
            told = [n[3] for side in sides for n in side]
            if told != list(range(told[0], told[0] + len(told))) or abs(sides[0][0][0] - sides[1][0][0]) > 1.5 * size:
                continue
            high, last = max(sides[0][0][0], sides[1][0][0]), min(n[0] for n in numbers)
            spans = [(p[0].x0, max(w.x1 for w in p)) for p in pieces if last - 1 < p[0].y < high + 1]
            # The lines can stand in the middle of their column: find the place between the columns that fewest of them cross.
            place = min(range(int(max(n[2] for n in sides[0])), int(min(n[1] for n in sides[1])) + 1),
                        key=lambda k: (sum(1 for a, b in spans if a < k < b), abs(k - x)), default=None)
            if place is None or any(a < place < b for a, b in spans):
                continue
            low = last
            for y in sorted((p[0].y for p in pieces if p[0].y < last - 1 and not p[0].x0 < place < p[-1].x1), reverse=True):
                if low - y < 2 * size:  # the lines of the last entry
                    low = y
            return place, high + 1, low - 1
        return None

    @staticmethod
    def beside(pieces, areas):
        """(x between them, top, foot) of the largest two blocks that stand side by side, or None. Lines that go on
        at the same height on the other side are rows, not blocks."""
        if not 4 <= len(pieces) <= 300:
            return None
        size = median([p[0].size for p in pieces])
        boxes = sorted([(p[0].y, p[0].x0, max(w.x1 for w in p), sum(len(w.text) for w in p if not w.math), p[0].size) for p in pieces] +
                       [(a.y, a.x0, a.x1, 0, a.top - a.bottom) for a in areas], reverse=True)
        places = {}
        for n, (y, x0, x1, letters, own) in enumerate(boxes):
            if letters > 3 and any(b[3] > 3 and b[2] < x0 - size for b in boxes[max(0, n - 6):n + 7]):
                places.setdefault(round(x0 / 3), x0)
        best = None
        for x in list(places.values())[:40]:
            runs, run = [], []
            for b in boxes:
                if b[1] < x - 1 and b[2] > x - 0.9 * size:
                    runs.append(run)
                    run = []
                else:
                    run.append(b)
            for run in runs + [run]:
                sides = [[b for b in run if b[1] < x - 1 and b[3]], [b for b in run if b[1] >= x - 1 and b[3]]]
                if min(map(len, sides)) < 2:
                    continue
                high, low = min(s[0][0] for s in sides), max(s[-1][0] for s in sides)  # the height that both have
                for turn in range(2):  # and the lines that go on above and below it
                    for side in sides:
                        for a, b in list(zip(side, side[1:]))[::-1]:
                            if a[0] > high >= b[0] - 1 and a[0] - b[0] < 1.7 * size:
                                high = a[0]
                        for a, b in zip(side, side[1:]):
                            if b[0] < low <= a[0] + 1 and a[0] - b[0] < 1.7 * size:
                                low = b[0]
                sides = [[b for b in side if low - 1 <= b[0] <= high + 1] for side in sides]
                rows = [len({round(b[0]) for b in side}) for side in sides]
                if min(rows) < 2 or min(sum(b[3] for b in side) for side in sides) < 20:
                    continue
                few, many = sorted(sides, key=len)
                same = sum(1 for b in few if any(abs(b[0] - c[0]) < 1 for c in many))
                if same >= 0.5 * len(few) or max(rows) < 3:
                    continue
                count = len(few) - same, len(many)
                if best is None or count > best[0]:
                    best = count, (x - 1, high + 1, low - 1)
        return best and best[1]

    def column(self, pieces, areas, out, number):
        """The lines of one column, from the top down."""
        words = [w for p in pieces for w in p]
        if not words and not areas:
            return
        lines = self.lines(words, number)
        self.columns += 1
        if lines:
            body = Counter()
            for line in lines:
                body[line.size] += len(line.text)
            size = body.most_common(1)[0][0]
            same = [n for n in lines if abs(n.size - size) < 0.6] or lines
            left = Counter(round(n.x0) for n in same)
            starts = sorted(n.x0 for n in same)
            edge = starts[0]
            for x in sorted(left):  # the first left edge that several lines share
                if sum(left[k] for k in (x - 1, x, x + 1)) >= max(2, 0.15 * len(same)):
                    edge = x - 0.5
                    break
            ends = sorted(n.x1 for n in same)
            right = ends[min(len(ends) - 1, int(0.92 * len(ends)))]
            gaps = [a.y - b.y for a, b in zip(same, same[1:]) if 0.8 * size < a.y - b.y < 2.6 * size]
            pitch = sorted(gaps)[int(0.4 * len(gaps))] if gaps else 1.25 * size
            for line in lines:
                line.left, line.right, line.pitch = edge, right, pitch
            # Captions and other parts in smaller letters have edges of their own.
            n = 0
            while n < len(lines):
                m = n
                while m + 1 < len(lines) and abs(lines[m + 1].size - lines[n].size) < 0.3 and \
                        lines[m].y - lines[m + 1].y < 2 * lines[n].size:
                    m += 1
                part = lines[n:m + 1]
                if abs(lines[n].size - size) > 0.4 and len(part) > 1:
                    own = [a.y - b.y for a, b in zip(part, part[1:])]
                    for line in part:
                        line.left, line.right = min(q.x0 for q in part), max(q.x1 for q in part)
                        line.pitch = min(own)
                n = m + 1
        items = lines + list(areas)
        for item in areas:
            item.left = item.right = 0
        for item in items:
            item.column = (number, self.columns)
        level = {}  # pictures that begin at nearly the same height stand beside each other
        for area in sorted(areas, key=lambda a: a.top):
            level[id(area)] = next((y for y in level.values() if area.top - y < 8), area.top)
        items.sort(key=lambda i: (-(level[id(i)] if isinstance(i, Area) else i.y), i.x0))
        for area in areas:  # lines beside a picture have a shorter measure
            beside = [n for n in lines if area.bottom - 0.5 * n.size < n.y < area.top + 0.3 * n.size]
            for side in ([n for n in beside if n.x1 <= area.x0 + 3], [n for n in beside if n.x0 >= area.x1 - 3]):
                if len(side) > 1:
                    for line in side:
                        line.left, line.right = min(n.x0 for n in side), max(n.x1 for n in side)
        # A picture beside or between lines of a paragraph is put after the paragraph later on.
        out.append(items)

    @staticmethod
    def lines(words, number):
        """Words of one column joined into lines, with raised and lowered letters and large first letters."""
        rows = []
        if not words:
            return []
        usual = Counter(round(w.size * 2) / 2 for w in words for _ in w.text).most_common(1)[0][0]
        initials = PdfReader.initials(words, usual)
        order = sorted((w for w in words if id(w) not in initials), key=lambda w: (-w.size, -w.y))
        tries = Counter()
        # So that a page of very many short lines is not slow, the lines are looked up by their height on the page
        # and the words of a line by their place in it.
        levels = defaultdict(list)  # a strip of the page, CELL high -> the lines that reach into it

        def close(w):
            """The lines that may take the word w, in the order in which they were begun."""
            reach = 0.12 * w.size + 0.3
            found = {}
            for strip in range(int((w.y - reach) // CELL), int((w.y + reach) // CELL) + 1):
                for row in levels.get(strip, ()):
                    found[row[5]] = row
            return [found[n] for n in sorted(found)]

        def beside(row, w):
            """The words of the line that stand near the ends of the word w."""
            step = row[2]
            found = {}
            for strip in range(int((w.x0 - 0.5 * step) // step), int((w.x1 + 0.5 * step) // step) + 1):
                for o in row[6].get(strip, ()):
                    found[id(o)] = o
            return found.values()

        def put(row, w):
            step = row[2]
            for strip in range(int(w.x0 // step), int(w.x1 // step) + 1):
                row[6][strip].append(w)

        for count, w in enumerate(order):  # small letters that touch nothing yet are put at the end of the list and tried again
            if count % 2000 == 0:
                fb2_cancel.check()
            # Large words first; smaller ones are attached to the line that they touch.
            best = None
            near = close(w)
            for row in near:
                y, size = row[1], row[2]
                if abs(w.y - y) < 0.12 * max(size, w.size) + 0.3:
                    if best is None or abs(w.y - y) < best[0]:
                        best = (abs(w.y - y), row)
            if best is None and w.text.strip():
                for row in near:
                    y, size = row[1], row[2]
                    if w.size < 0.87 * size and y - 0.55 * size < w.y < y + 0.75 * size and size < 2.2 * w.size and (
                            y < w.y and 0 <= row[3] - w.x1 < size and re.fullmatch(r"\d{1,3}|[*†‡§]{1,2}", w.text) or  # the number of a note
                            any(-0.4 * size < w.x0 - o.x1 < 0.45 * size or -0.4 * size < o.x0 - w.x1 < 0.35 * size
                                for o in beside(row, w) if o.size > w.size * 1.1 or abs(o.y - w.y) < 0.5)):
                        distance = abs(w.y - y)
                        if best is None or distance < best[0]:
                            best = (distance, row)
                if best:
                    y, size = best[1][1], best[1][2]
                    w.raised = "sup" if w.y > y + 0.12 * size else "sub" if w.y < y - 0.06 * size else ""
                else:  # a letter set a little lower inside a word, as in the names of TeX
                    row = next((row for row in near if len(w.text) < 3 and abs(w.size - row[2]) < 0.3 and 0 < row[1] - w.y < 0.3 * w.size and
                                any(-0.3 * w.size < w.x0 - o.x1 < 0.05 * w.size for o in beside(row, w))), None)
                    best = row and (0, row)
            elif w.size < 0.8 * best[1][2]:
                w.raised = "sup" if w.y > best[1][1] + 0.08 * best[1][2] else "sub" if w.y < best[1][1] - 0.04 * best[1][2] else ""
            if best is None and w.size < 0.87 * usual and tries[id(w)] < 2 and len(rows) > 1:
                tries[id(w)] += 1
                order.append(w)
                continue
            if best is None:
                row = [[w], w.y, w.size, w.x0, w.x1, len(rows), defaultdict(list)]
                rows.append(row)
                reach = 0.75 * w.size + 0.3
                for strip in range(int((w.y - reach) // CELL), int((w.y + reach) // CELL) + 1):
                    levels[strip].append(row)
            else:
                row = best[1]
                row[0].append(w)
                row[3], row[4] = min(row[3], w.x0), max(row[4], w.x1)
            put(row, w)
        for row in rows:  # marks and powers in letters hardly smaller than the text, raised just behind a word
            if len(row[0]) > 20 or not all(re.fullmatch(r"[a-z]|\d{1,3}|[*†‡§]{1,2}", w.text) for w in row[0]):
                continue
            for w in row[0][:]:
                for strip in range(int((w.y - 0.5 * w.size) // CELL), int(w.y // CELL) + 1):
                    other = next((m for m in levels.get(strip, ()) if m is not row and any(
                        0.2 * o.size < w.y - o.y < 0.5 * o.size and -0.1 * o.size < w.x0 - o.x1 < 0.25 * o.size and
                        0.8 * o.size < w.size < 1.3 * o.size for o in m[0])), None)
                    if other:
                        w.raised = "sup"
                        w.size = min(w.size, other[2])
                        other[0].append(w)
                        row[0].remove(w)
                        break
        out = []
        for row in rows:
            if not row[0]:
                continue
            for w in row[0]:
                if w.raised == "sup" and w.text in ("≪", "≫"):  # the quotation marks of older French TeX files
                    w.text, w.raised, w.math, w.size = "«" if w.text == "≪" else "»", "", False, row[2]
            row[0].sort(key=lambda w: w.x0)
            PdfReader.order_scripts(row[0])
            out.append(Line(row[0], number))
        out += [Line([w], number) for w in words if id(w) in initials]
        out.sort(key=lambda n: (-n.y, n.x0))
        # A large first letter that reaches over two or more lines belongs to the first of them.
        short = [line for line in out if len(line.text) <= 2 and line.text.strip("«“\"—").isalpha()]
        if short:
            levels = defaultdict(list)
            for m in out:
                levels[int(m.y // CELL)].append(m)
            gone = set()
            for line in short:
                beside = [m for strip in range(int((line.y - 2) // CELL), int((line.y + line.size) // CELL) + 1)
                          for m in levels.get(strip, ()) if m is not line and id(m) not in gone and
                          line.y - 2 <= m.y <= line.y + line.size and 0 <= m.x0 - line.x1 < 1.2 * m.size and
                          line.size > 1.7 * m.size]
                if len(beside) >= 1:
                    first = max(beside, key=lambda m: m.y)
                    size = first.size
                    letter = line.words[0]
                    letter.size, letter.y = size, first.y
                    letter.x1 = first.x0 if not letter.space else first.x0 - size
                    first.words.insert(0, letter)
                    first.settle()
                    for m in beside:
                        if m is not first:
                            m.x0 = line.x0
                    gone.add(id(line))
            out = [line for line in out if id(line) not in gone]
        return out

    @staticmethod
    def initials(words, usual):
        """The ids of the large letters at the beginning of a text that have two or more of its lines beside them."""
        found = set()
        large = [w for w in words if w.size > 1.7 * usual and len(w.text) <= 2 and w.text.strip("«“\"—").isalpha()]
        for w in large if len(large) <= 40 else ():  # more of them on a page are no first letters
            beside = [o for o in words if abs(o.size - usual) < 0.15 * usual and 0 <= o.x0 - w.x1 < 1.2 * usual and
                      w.y - 2 <= o.y <= w.y + w.size]
            if beside and max(o.y for o in beside) - min(o.y for o in beside) > 0.8 * usual and not any(
                    0 < w.x0 - o.x1 < 2 * w.size and abs(o.y - w.y) < 0.5 * w.size for o in words):
                found.add(id(w))
        return found

    @staticmethod
    def order_scripts(words):
        """Index and power at one letter stand above each other: first the whole index, then the whole power."""
        n = 0
        while n < len(words):
            m = n
            while m < len(words) and words[m].raised and not words[m].picture:
                m += 1
            part = words[n:m]
            kinds = {w.raised for w in part}
            if len(kinds) == 2:
                subs, sups = ([w for w in part if w.raised == kind] for kind in ("sub", "sup"))
                if subs[0].x0 < sups[-1].x1 and sups[0].x0 < subs[-1].x1:
                    words[n:m] = subs + sups
                    sups[-1].x1 = max(w.x1 for w in part)
            for k in range(n, m):  # a small raised ring is the sign of degrees
                w = words[k]
                if w.text == "A" and w.raised == "sup" and k and words[k - 1].text[-1:] == "L" and words[k + 1:k + 2] and words[k + 1].text[:1] == "T":
                    w.raised = ""  # LaTeX
                after = words[k + 1].text if k + 1 < len(words) else ""
                before = words[k - 1].text[-1:] if k else ""
                if w.raised == "sup" and (w.text in ("◦", "∘", "°", "○") and (before.isdigit() or after[:1] in ("C", "F")) or
                                          w.text in ("o", "O", "0") and before.isdigit() and re.match("[CF]\\b", after)):
                    w.text, w.raised, w.italic, w.math = "°", "", False, False
            n = max(m, n + 1)

    # ---------- formulas on lines of their own ----------
    def formulas(self, page, items, number):
        """Turn displayed formulas into pictures."""
        lines = [i for i in items if isinstance(i, Line)]
        if not lines or not any(w.math for line in lines for w in line.words):
            return items
        marks = {}
        for line in lines:
            marks[id(line)] = self.is_formula(line)
        out, n = [], 0
        while n < len(items):
            item = items[n]
            if not isinstance(item, Line) or marks[id(item)] < 2:
                out.append(item)
                n += 1
                continue
            first = n
            while first > 0 and isinstance(items[first - 1], Line) and marks[id(items[first - 1])] == 1 and \
                    items[first - 1].y - items[first].y < 1.6 * item.pitch and out and out[-1] is items[first - 1]:
                first -= 1
                out.pop()
            last = n
            while last + 1 < len(items) and isinstance(items[last + 1], Line) and marks[id(items[last + 1])] >= 1 and \
                    items[last].y - items[last + 1].y < 1.9 * item.pitch:
                last += 1
            group = items[first:last + 1]
            words = [w for line in group for w in line.words]
            numbers = [w for w in words if EQUATION_NUMBER.match(w.text) and w.x1 > item.right - 30]
            words = [w for w in words if w not in numbers]
            alone = [w for w in numbers if any(abs(w.y - v.y) < 2.5 * w.size for v in words)]
            if len(alone) == len(numbers):  # the number stays in the picture, at its place
                words += numbers
                numbers = []
            if not words:
                out += group
                n = last + 1
                continue
            box = (min(w.x0 for w in words), min(w.y - (0.35 if not w.math or w.box else 0.9) * w.size for w in words),
                   max(w.x1 for w in words), max(w.y + 0.95 * w.size for w in words))
            for w in words:
                if w.box:
                    box = union(box, w.box)
            above = [i for i in items[:first] if isinstance(i, Line)]
            below = [i for i in items[last + 1:] if isinstance(i, Line)]
            if above:
                box = (box[0], box[1], box[2], min(box[3], above[-1].y - 0.28 * above[-1].size))
            if below:
                box = (box[0], max(box[1], below[0].y + 0.78 * below[0].size), box[2], box[3])
            name = self.render(page, box, 4) if box[3] - box[1] > 4 else None
            if not name:
                out += group
            else:
                area = Area("formula", box, number, name)
                area.number = " ".join(w.text for w in sorted(numbers, key=lambda w: -w.y))
                area.column, area.left, area.right = item.column, item.left, item.right
                area.rows = " ".join(line.text for line in group)
                self.formula_pictures += 1
                out.append(area)
            n = last + 1
        return out

    @staticmethod
    def is_formula(line):
        """2 for a line that is a formula, 1 for one that can be a part of a formula beside it, 0 for text."""
        letters = sum(len(w.text) for w in line.words)
        math = sum(len(w.text) for w in line.words if w.math)
        real = [w for w in line.words if not w.math and not w.italic and re.match(r"^[^\W\d_]{4,}[,.;:]?$", w.text)]
        real += [w for w in line.words if w.italic and re.match(r"^[^\W\d_]{5,}[,.;:]?$", w.text)]
        off = line.x0 > line.left + 0.9 * line.size
        first = line.words[0]
        if off and not first.math and re.match(r"^[^\W\d_][^\W\d_]+$", first.text) and line.x0 < line.left + 3 * line.size and \
                line.x1 > line.right - 2 * line.size:
            return 0  # the first line of a paragraph
        if len(real) > 2 or len(real) > 0 and sum(len(w.text) for w in real) > 0.4 * letters:
            return 0
        if len(line.words) > 3 and not real and EQUATION_NUMBER.match(line.words[-1].text) and line.x1 > line.right - line.size and \
                line.words[-1].x0 - line.words[-2].x1 > 1.5 * line.size and "=" in line.text and math > 0:
            return 2
        if off and math >= 0.2 * letters and (letters > 2) and \
                (re.search(r"[=<>≤≥≈∼≡→∈⊂×±+−∑∫∏√]", line.text) or math > 0.4 * letters):
            return 2
        if letters <= 12 and off or math > 0.4 * letters or EQUATION_NUMBER.match(line.text):
            return 1
        return 0

    # ---------- the whole book ----------
    def measure(self):
        """The usual size of letters, and whether whole text is in bold or italic type."""
        sizes, bold, italic, total = Counter(), 0, 0, 0
        for page in self.pages:
            for item in page.items:
                if isinstance(item, Line):
                    count = len(item.text)
                    sizes[item.size] += count
                    total += count
                    bold += count * item.share("bold")
                    italic += count * item.share("italic")
        self.stacked = set()  # ids of short lines under each other that are no sentence, such as those of an address
        for page in self.pages:
            run = []
            for item in [*page.items, None]:
                line = item if isinstance(item, Line) else None
                last = run[-1] if run else None
                if last and not (line and line.column == last.column and abs(line.x0 - last.x0) < 1 and abs(line.size - last.size) < 0.3 and
                                 0 < last.y - line.y < 1.8 * line.size):
                    if len(run) > 2 and max(n.x1 - n.x0 for n in run) < 0.35 * page.width and all(
                            re.match(r"[^\W_]", n.text) and not n.text[0].islower() and not n.text.endswith(("-", ",", ";", ".")) for n in run):
                        self.stacked.update(map(id, run))
                    run = []
                if line:
                    run.append(line)
        for page in self.pages if len(self.pages) < 4 else ():  # short lines that all begin elsewhere, set right or in the middle
            lines = [i for i in page.items if isinstance(i, Line)]
            for three in zip(lines, lines[1:], lines[2:]):
                if all(a.column == b.column and abs(a.size - b.size) < 0.3 and 0 < a.y - b.y < 1.8 * a.size and
                       abs(a.x0 - b.x0) > 0.6 * a.size for a, b in zip(three, three[1:])) and \
                        max(i.x1 - i.x0 for i in three) < 0.4 * page.width and \
                        max(i.x0 + i.x1 for i in three) - min(i.x0 + i.x1 for i in three) < 1.5 * three[0].size and not any(i.text.endswith(("-", ".", ",")) for i in three):
                    self.stacked.update(map(id, three))
        self.flush = set()  # (page, size, place) where many lines end: the right edge of justified text
        for number, page in enumerate(self.pages):
            ends = Counter((item.size, round(item.x1)) for item in page.items if isinstance(item, Line) and len(item.text) > 30)
            many = Counter(size for size, _ in ends.elements())
            for size, x in ends:
                if sum(ends[size, x + n] for n in (-1, 0, 1)) > max(3, 0.25 * many[size]):
                    self.flush.add((number, size, x))
        self.size = sizes.most_common(1)[0][0] if sizes else 10
        self.all_bold = total and bold > 0.6 * total
        self.all_italic = total and italic > 0.6 * total
        self.total = total

    @staticmethod
    def without_text(found, levels, count):
        """The headers without the beginning or the end of a text that is alike on some pages, such as a column of technical data
        or chapters that begin with the same words: the other lines of the text stand right beside it, or it is a line of a
        paragraph that goes on in the next line."""
        text = set()
        mine = {(f[0], f[1], f[2]) for f in found}
        pitches, rights = {}, {}
        exact = Counter((f[1], f[3].text) for f in found)
        for number, page in levels.items():
            gaps = [a[0].y - b[0].y for a, b in zip(page, page[1:]) if a[0].y - b[0].y < 2 * a[0].size]
            pitches[number] = median(gaps) if gaps else None
            rights[number] = max(line.words[-1].x1 for level in page for line in level)
        for number, end, rank, line, same, bare, _ in sorted(found, key=lambda f: -f[2]):
            page = levels[number][::-1] if end else levels[number]
            if bare or rank + 1 >= len(page):
                continue
            inner = Level(page[rank + 1])  # the next line towards the middle of the page
            near = abs(inner.words[0].x0 - line.words[0].x0) < 2 and abs(inner.size - line.size) < 0.6 and \
                abs(line.y - inner.y) < (1.15 * pitches[number] if pitches[number] else 1.3 * line.size)
            upper = inner if end else line
            if near and upper.words[-1].x1 > rights[number] - 2 * line.size and len(upper.text) > 60 and \
                    exact[end, upper.text] <= 0.5 * count:
                text.update({(number, end, rank), (number, end, rank + 1)})  # a paragraph of more than one line
            elif near and not end and same <= 0.5 * count and ((number, end, rank + 1) in text or (number, end, rank + 1) not in mine):
                text.add((number, end, rank))
        for number, end, rank in list(text):  # and what stands between a line of the text and the other text
            text.update((number, end, deeper) for deeper in range(rank + 1, 3))
        # one page alone can have a header close to its text
        def words(f):
            return f[1], re.sub(r"\d+", "#", plain(f[3].text))
        alike = Counter(words(f) for f in found if (f[0], f[1], f[2]) in text)
        return [f for f in found if (f[0], f[1], f[2]) not in text or alike[words(f)] < 0.9 * f[4]]

    def drop_headers(self):
        """Leave out page numbers and the lines repeated at the top or foot of the pages."""
        self.dropped = 0
        self.heads_lost = False  # something was left out that no header or footer of the result can show
        edges = []  # (page, end, line, text without numbers)
        whole_pages = {}  # page -> its lines from the top down
        for number, page in enumerate(self.pages):
            lines = [i for i in page.items if isinstance(i, Line)]
            if not lines:
                continue
            levels = []  # what stands on one level is one header, also when it was read as two columns
            for line in sorted(lines, key=lambda n: -n.y):
                if levels and abs(levels[-1][0].y - line.y) < 1.5:
                    levels[-1].append(line)
                else:
                    levels.append([line])
            whole_pages[number] = levels
            for end in (0, 1):
                for rank, level in enumerate(levels[::-1][:3] if end else levels[:3]):
                    y = level[0].y
                    if y < 0.17 * page.height if end else y > 0.83 * page.height:
                        level.sort(key=lambda n: n.x0)
                        whole = Level(level)
                        if re.match(r"\[\d+\]\s*\S", whole.text):
                            continue  # an entry of a list of literature
                        edges.append((number, end, rank, whole, PAGE_DIGITS.sub("#", whole.text.replace("#", "\1").replace("\ufffc", "\ufffd")).strip().lower()))
        same = defaultdict(set)
        spots, exact = defaultdict(set), defaultdict(set)
        for number, end, rank, line, key in edges:
            same[(end, key)].add(number)
            exact[line.text].add(number)
            spots[(end, round(line.y / 3))].add(number)
        printed = defaultdict(set)  # page number printed minus the place of the page in the file -> pages
        for number, end, rank, line, key in edges:
            for value in page_numbers(line.text):
                printed[(end, value - self.place(number))].add(number)
        count = len(self.pages)
        gone, found, numbered_here = set(), [], {}
        notes = [self.notes_top(page) for page in self.pages]
        named = self.named_heads(edges, count)
        for number, end, rank, line, key in edges:
            bare = re.fullmatch(r"\W*(?:(?:page|стр\.?|p\.|seite)\s*)?(#|[ivxlcdm]{1,7})\W*(?:(?:of|из|/|sur|von)\s*#)?\W*", key)
            numbered = any(len(printed[(end, value - self.place(number))]) >= min(3, max(2, count - 1)) for value in page_numbers(line.text))
            repeated = len(same[(end, key)]) >= (2 if count < 6 else 3) and len(key) > 1 and len(key) < 200
            steady = len(spots[(end, round(line.y / 3))] | spots[(end, round(line.y / 3) + 1)] |
                         spots[(end, round(line.y / 3) - 1)]) >= 0.3 * count
            wide = any(b.x0 - a.x1 > 1.8 * line.size for a, b in zip(line.words, line.words[1:]))
            head = len(line.text) < 130 and steady and (wide or len(same[(end, key)]) > 1 or
                                                        not end and page_numbers(line.text))
            foot = rank == 0 and (bare or steady and len(same[(end, key)]) > max(2, 0.2 * count) and not NOTE_START.match(line.text))
            if end and line.y < notes[number] and not foot and len(exact[line.text]) < 0.5 * count + 1:
                continue  # a footnote, even if many are alike ("Ibid., p. 12")
            if rank <= 2 and (numbered and (bare or head or repeated) or
                              bare and steady and count > 2 or (number, end, rank) in named or
                              repeated and (steady or len(same[(end, key)]) > 0.25 * count or numbered or rank == 0 and "#" in key)):
                found.append((number, end, rank, line, len(same[(end, key)]), bool(rank == 0 and bare and numbered),
                              bool(bare and numbered or re.search(r"[^\W\d_]{3}", line.text) or
                                   numbered and re.fullmatch(r"[^\W\d_]{1,2}\W?\d+", line.text.strip()))))
        # In a long file, lines of the text at the top or foot of a page can be alike or hold a fitting number too. But where
        # the headers stand, there is nothing else.
        at, other = Counter(), Counter()  # (end, height in points) -> the lines found there, and all that are there
        for lines, heights in ((found, at), (edges, other)):
            for _, end, _, line, *_ in lines:
                heights[end, round(line.y)] += 1

        def sure(end, line):
            """How much of what stands at the height of the line are headers."""
            near = [(end, round(line.y) + n) for n in (-1, 0, 1)]
            return sum(at[n] for n in near) / max(sum(other[n] for n in near), 1)
        if count >= LONG_FILE:
            found = [f for f in found if f[5] or f[:3] in named or f[2] == 0 and f[4] > 0.25 * count or sure(f[1], f[3]) >= 0.5]
        found = self.without_text(found, whole_pages, count)
        places = defaultdict(list)  # the same words -> where and how large they are
        for _, end, _, line, *_ in found:
            places[end, plain(line.text)].append((line.y, line.size))

        def title(end, line):
            """True if the words of the line are a header on other pages, but stand lower and larger here: the title of a chapter."""
            there = places[end, plain(line.text)]
            y, size = (median(values) for values in zip(*there)) if len(there) > 2 else (line.y, line.size)
            return not end and line.size > 1.15 * size and y - line.y > size
        def numbered_title(f):
            """True for the title of a chapter that differs from the others only by its number: "Chapter 3" in larger letters at
            the top of the page where the chapter begins, and on no other."""
            number, end, rank, line = f[:4]
            return not end and rank == 0 and line.size > 1.15 * self.size and len(exact[line.text]) < 3 and \
                f[4] <= 0.6 * count and re.search(r"[^\W\d_]{3}", line.text) and page_numbers(line.text) and not any(
                    len(printed[(end, value - self.place(number))]) > 2 for value in page_numbers(line.text))
        numbered_titles = {f[3].text for f in found if numbered_title(f)}  # and their names in a list of contents
        found = [f for f in found if not title(f[1], f[3]) and not numbered_title(f) and not (
            f[2] > 0 and not f[1] and f[3].text in numbered_titles) and not (
            # "3 The house" in large letters at the top of a page
            not f[1] and f[3].size > 1.3 * self.size and not f[5] and len(exact[f[3].text]) < 3)]
        ranks = {}  # the title of a chapter under a header that says the same is no header
        for number, end, rank, line, *_ in found:
            said = (number, end, plain(line.text))
            ranks[said] = min(rank, ranks.get(said, rank))
        outer = {}
        for f in found:
            outer[f[:2]] = min(f[2], outer.get(f[:2], f[2]))
        # and what stands under a header without a word is the end of a sentence; only "a   b" are signs of a chart
        found = [f for f in found if f[2] == ranks[f[0], f[1], plain(f[3].text)] and (
            f[6] or f[2] == outer[f[:2]] or re.fullmatch(r"[^\W\d_](?:\s+[^\W\d_])*", f[3].text.strip()))]
        taken = {(f[0], f[1], f[2]) for f in found}
        sizes = {(end, height): Counter(f[3].size for f in found if f[1] == end and abs(f[3].y - height) <= 1.5)
                 for end, height in {(f[1], round(f[3].y)) for f in found}} if count >= LONG_FILE else {}
        second = {(number, end): line.y for number, end, rank, line, _ in edges if rank == 1}
        for number, end, rank, line, key in edges:  # "Page 2" on the second of two pages
            said = re.search(r"(?:^|\s)(?:page|стр\.?|страница|seite|p\.)\s*(\d{1,4})\b|^\W*(\d{1,4})\W*$", line.text, re.I)
            if said and self.place(number) and rank == 0 and (number, end, rank) not in taken and len(line.text) < 130 and \
                    int(said[1] or said[2]) == self.place(number) + 1 and abs(second.get((number, end), 0) - line.y) > 2 * line.size:
                found.append((number, end, rank, line, 1, True, True))
                taken.add((number, end, rank))
                printed[end, 1].update(range(4))
        for number, end, rank, line, key in edges:  # the header of a short chapter, which comes only once or twice
            usual = sizes.get((end, round(line.y)))
            if usual and rank == 0 and (number, end, rank) not in taken and sum(usual.values()) >= 0.3 * count and \
                    line.size in usual and len(line.text) < 130 and \
                    abs(second.get((number, end), 0) - line.y) > 2 * line.size and sure(end, line) >= 0.8:
                found.append((number, end, rank, line, 1, False, True))
        for number, end, rank, line, _, _, words in found:
            gone.update(map(id, line.lines))
            if not words and rank > outer[number, end]:
                continue
            numbered_here.setdefault(number, ([], []))[end].append(line)
        self.running = {number: tuple(sorted(lines, key=lambda n: -n.y) for lines in ends) for number, ends in numbered_here.items()}
        self.printed = printed
        marks = defaultdict(list)  # the same small picture at one place of the pages, such as a sign of the publisher
        for page in self.pages:
            for area in page.items:
                if isinstance(area, Area) and area.kind == "picture" and area.top - area.bottom < 0.12 * page.height and \
                        (area.bottom > 0.85 * page.height or area.top < 0.15 * page.height):
                    marks[self.pictures.files.get(area.data, area.data), round(area.x0 / 4), round(area.bottom / 4)].append(area)
        for areas in marks.values():
            if len(areas) >= max(3, 0.4 * count):
                gone.update(map(id, areas))
                self.heads_lost = True
        self.margins = 0
        if not self.look:
            gone |= self.margin_pictures()
        if self.hidden > 0.5 * count:
            pages = {n: (self.pages[n].height, [line for level in levels for line in level]) for n, levels in whole_pages.items()}
            more = {id(line) for lines in pdf_scans.headers(pages, self.size).values() for line in lines} - gone
            self.heads_lost = self.heads_lost or bool(more)
            gone |= more
        for page in self.pages:
            kept = [i for i in page.items if id(i) not in gone]
            self.dropped += len(page.items) - len(kept)
            page.items = kept

    @staticmethod
    def named_heads(edges, count):
        """{(page, end, rank)} of headers without a number that name the chapter at one side and the section at the other: the whole
        line may come only once, but it stands at the height of all others, and one side of it is the same on several pages."""
        found, level = set(), defaultdict(list)
        for number, end, rank, line, _ in edges:
            if not end and rank == 0 and len(line.text) < 160:
                level[round(line.y)].append((number, line))
        for y, lines in level.items():
            lines = lines + level.get(y + 1, [])
            sides = {number: [" ".join(w.text for w in group) for group in (groups[0], groups[-1])]
                     for number, line in lines for groups in [pdf_heads.groups_of(line)] if len(groups) > 1}
            if len(sides) < max(5, 0.4 * count):
                continue
            often = [Counter(said[side] for said in sides.values()) for side in (0, 1)]
            if any(sum(n for n in names.values() if n > 2) >= 0.7 * len(sides) for names in often):
                found.update((number, 0, 0) for number in sides)
        return found

    def margin_pictures(self):
        """The ids of pictures that stand beside the text at one place of many pages, such as an index at the edge of the paper."""
        places = defaultdict(list)
        for page in self.pages:
            lines = [i for i in page.items if isinstance(i, Line)]
            for area in page.items:
                if isinstance(area, Area) and area.kind == "picture" and lines and area.x1 - area.x0 < 0.15 * page.width and \
                        (area.x0 > max(n.x1 for n in lines) or area.x1 < min(n.x0 for n in lines)) and \
                        (area.x1 > 0.93 * page.width or area.x0 < 0.07 * page.width):
                    places[round(area.x0 / 4), round(area.x1 / 4)].append(area)
        found = [areas for areas in places.values() if len(areas) >= max(5, 0.1 * len(self.pages))]
        self.margins = sum(map(len, found))
        return {id(area) for areas in found for area in areas}

    @staticmethod
    def notes_top(page):
        """The height of the short line above the footnotes of a page; 0 if there is none."""
        lines = sorted((i for i in page.items if isinstance(i, Line)), key=lambda n: -n.y)
        for x0, y, x1 in sorted((r[:3] for r in page.rules), key=lambda n: n[1]):
            below = next((line for line in lines if line.y < y), None)
            if below and y < 0.6 * page.height and x1 - x0 < 0.75 * (below.right - below.left) and abs(x0 - below.left) < 25 \
                    and NOTE_START.match(below.text):
                return y
        return 0

    def join_tables(self):
        """Tables that go on over several pages."""
        tables = [item for page in self.pages for item in page.items if isinstance(item, Area) and item.kind == "table" and item.rows]
        if self.look:
            self.look.parts_of_rows = {id(row): table for table in tables for row in table.rows[1]}
            self.look.words_of_rows = {id(row): self.look.words_in(row) for table in tables for row in table.rows[1]}
        moved = pdf_tables.join_tables(self.pages, Area)
        beside = pdf_tables.join_columns(self.pages, Area) if not self.look else {}  # each part keeps its place
        moved = {**{key: beside.get(id(table), table) for key, table in moved.items()}, **beside}
        if self.look:
            self.look.last_parts = {id(moved[id(table)]): table for table in tables if id(table) in moved}
            there = {id(item) for page in self.pages for item in page.items}
            for table in tables:
                if id(table) not in there:
                    self.look.moved_tables[table.page].append(table)
        for goal, item in self.goals.items():
            self.goals[goal] = moved.get(id(item), item)

    def find_lists(self):
        """Lists of literature and notes at the end of the book or of its chapters."""
        lines = [i for page in self.pages for i in page.items if isinstance(i, Line)]
        self.lists = lists = pdf_lists.find_lists(lines, self.note_label)
        self.entries |= lists.entries
        own = {id(w) for _, _, line, _, _ in lists.links for w in line.words if w.link}
        for entry, number, line, first, last in lists.links:
            words = pdf_lists.words_at(line, first, last)
            if any(id(w) in own for w, _, _ in words):
                continue
            goal = Goal(entry.page, None, entry.y, f"entry {number}")
            self.goals[goal] = entry
            for w, a, b in words:
                link_words(w, a, b, goal)
        gone = lists.gone | {id(line) for lines, _ in lists.notes for line in lines}
        for page in self.pages if gone else ():
            page.items = [i for i in page.items if id(i) not in gone]

    def find_notes(self):
        """Take the footnotes from the foot of the columns and link them to their marks."""
        self.notes = {}  # id -> list of lines
        self.refs = {}  # id of a word -> note
        for number, (lines, word) in enumerate(self.lists.notes, 1):  # those from the end of the book or the chapter
            self.notes[f"note-end-{number}"] = lines
            self.refs[id(word)] = f"note-end-{number}"
        last_note = None
        for number, page in enumerate(self.pages):
            columns = defaultdict(list)
            for item in page.items:
                if isinstance(item, Line) and id(item) not in self.lists.taken:
                    columns[item.column].append(item)
            taken = {}
            for column in columns.values():
                column.sort(key=lambda n: -n.y)
                foot = None  # a page number that drop_headers could not know, as in a file of one page
                if len(column) > 1 and re.fullmatch(r"\d{1,4}", column[-1].text.strip()) and \
                        column[-2].y - column[-1].y > 1.5 * column[-1].size:
                    foot = column.pop()
                start = len(column)
                while start > 0 and column[start - 1].size <= 0.93 * self.size and \
                        (start == len(column) or column[start - 1].y - column[start].y < 2.2 * column[start].size):
                    start -= 1
                rules = [r for r in page.rules if r[2] - r[0] < 0.75 * (column[0].right - column[0].left) + 5 and
                         abs(r[0] - column[0].left) < 25]
                rule = [r for r in rules if r[1] < 0.6 * page.height]
                told = self.notes_rule(page, column, rules, last_note) if start == len(column) else None
                if told:
                    rule = [told]
                if start == len(column) and rule:  # notes in letters of the usual size, under a line
                    y = min(r[1] for r in rule)
                    below = [n for n, line in enumerate(column) if line.y < y]
                    if below and (NOTE_START.match(column[below[0]].text) or told):
                        start = below[0]
                block = column[start:]
                if not block or start == 0 and last_note is None:
                    continue
                if start and column[start - 1].y - block[0].y < 1.02 * column[start - 1].size:
                    continue
                note = None
                found = []
                for line in block:
                    label = self.note_label(line)
                    if label:
                        note = (label, [line])
                        found.append(note)
                    elif note:
                        note[1].append(line)
                    elif last_note and line is block[0] and rule:
                        note = (None, [line])
                        found.append(note)
                    else:
                        break
                marks = self.marks(page, set(map(id, block)))
                if foot is not None and found:
                    taken[id(foot)] = True
                for label, lines in found:
                    if label is None:
                        self.notes[last_note] += lines
                        for line in lines:
                            taken[id(line)] = True
                        continue
                    word = self.mark_of(lines, marks.get(label, []))
                    if word is None and len(label) == 2 and label.isdigit():  # a mark after a letter in italics, which looks like a power
                        word = self.mark_of(lines, self.marks(page, set(map(id, block)), True).get(label, []))
                    if word is None and number:  # a note that did not fit on the page of its mark
                        before = self.marks(self.pages[number - 1], set())
                        word = self.mark_of(lines, before.get(label, []))
                    if word is None or not any(line.text.strip(" .)]") != label for line in lines):  # no text of its own
                        continue
                    key = f"note-{number + 1}-{len(self.notes) + 1}"
                    self.notes[key] = lines
                    self.refs[id(word)] = key
                    last_note = key
                    for line in lines:
                        taken[id(line)] = True
            page.items = [i for i in page.items if id(i) not in taken]
            if self.goals:
                self.linked_notes(number, page)
        if self.goals and self.notes:  # more marks that lead to the same note
            owner = {id(line): key for key, lines in self.notes.items() for line in lines}
            for page in self.pages:
                for words in self.marks(page, set()).values():
                    for w in words:
                        if id(w) not in self.refs and w.raised == "sup" and id(self.aim(w)) in owner:
                            self.refs[id(w)] = owner[id(self.aim(w))]

    def notes_rule(self, page, column, rules, last_note):
        """The line over the notes of a column where they have letters of the usual size, even if they fill most of the page."""
        for rule in sorted(rules, key=lambda r: -r[1]):
            below = [line for line in column if line.y < rule[1]]
            if abs(rule[0] - column[0].left) > 3 or rule[2] - rule[0] < 50 or not below or len(below) == len(column) and not last_note:
                continue
            known = self.marks(page, set(map(id, below)), True)
            if any(line.words[0].raised == "sup" and self.note_label(line) in known for line in (below if last_note else below[:1])):
                return rule
        return None

    def linked_notes(self, number, page):
        """Take the notes that were not found by their look, but have a link that leads to them from their mark."""
        starts = {}
        for item in page.items:
            for w in item.words if isinstance(item, Line) else ():
                note = self.aim(w) if w.raised == "sup" and id(w) not in self.refs else None
                if isinstance(note, Line) and note.page == item.page and note.y < item.y and note.size < 0.95 * item.size and \
                        note.words[0].raised == "sup" and self.note_label(note) == w.text.strip("[](){}.,;:"):
                    starts.setdefault(id(note), []).append(w)
        taken, last = set(), None
        for item in page.items:
            if id(item) in starts:
                last = f"note-{number + 1}-{len(self.notes) + 1}"
                self.notes[last] = [item]
                self.refs.update(dict.fromkeys(map(id, starts[id(item)]), last))
            elif last and isinstance(item, Line) and self.follows(self.notes[last][-1], item):
                self.notes[last].append(item)
            else:
                last = None
                continue
            taken.add(id(item))
        page.items = [i for i in page.items if id(i) not in taken]

    @staticmethod
    def follows(a, b):
        """True if b can be the next line of a note after its line a."""
        return b.column == a.column and abs(a.size - b.size) < 0.3 and 0 < a.y - b.y < 1.6 * a.size and b.words[0].raised != "sup"

    def mark_of(self, lines, marks):
        """The first free one of the marks that can lead to the note: one that is a link leads where the link does."""
        free = [w for w in marks if id(w) not in self.refs]
        note = set(map(id, lines))
        aimed = next((w for w in free if id(self.aim(w)) in note), None)
        return aimed or next((w for w in free if self.aim(w) is None), None)

    @staticmethod
    def note_label(line):
        first = line.words[0]
        m = NOTE_START.match(line.text)
        if not m:
            return None
        if first.raised == "sup" or first.size < 0.87 * line.size or re.match(r"^\W*\d{1,3}\W?$", first.text) or \
                not m.group(1).isdigit():
            return m.group(1)
        m = re.match(r"^(\d{1,3})(?=[^\W\d])", first.text)  # the number stands close to the first word
        return m.group(1) if m else None

    @staticmethod
    def marks(page, skip, powers=False):
        """{text of a mark: its words}; with powers, also numbers of two digits that look like a power."""
        out = defaultdict(list)
        for item in page.items:
            if not isinstance(item, Line) or id(item) in skip:
                continue
            for before, w in zip([None, *item.words], item.words):
                if before and w.raised == "sup" and w.x0 - before.x1 < 0.2 * w.size and (
                        not powers or len(w.text.strip(".,;:)")) < 2) and (before.raised == "sub" or len(before.text) == 1 and (before.math or before.italic)):
                    continue  # a power
                if before and w.raised == "sup" and w.text.rstrip(".,;)") in ("2", "3") and UNIT.search(before.text):
                    continue  # m², km³
                m = re.fullmatch(r"[\[(]?(\d{1,3}|[*∗†‡§¶]{1,3})[\])]?[.,;:]?", w.text)
                if m and (w.raised == "sup" or w.text[0] in "[("):
                    out[m.group(1)].append(w)
                else:
                    m = re.search(r"[^\W\d]([*∗†‡]{1,3})$", w.text)
                    if m:
                        out[m.group(1)].append(w)
        return out

    def weigh_marks(self):
        """Find out whether the paragraphs that the file marks agree with what is seen on its pages."""
        letters = marked = parts = wrong = odd = over = 0
        last = None
        for page in self.pages:
            for item in page.items:
                if not isinstance(item, Line):
                    continue
                tag = item.words[0].tag
                letters += len(item.text)
                marked += len(item.text) if tag else 0
                before = last and last.words[-1].tag
                if tag and before and not tag.cell and not tag.note:
                    full = last.x1 > last.right - 2 * last.size
                    if last.page != item.page:
                        over += before.after and tag.before
                    elif last.column == item.column:
                        if tag is not before:
                            parts += 1
                            wrong += full and item.text[:1].islower() and not last.text.endswith((*END, ",")) and \
                                abs(last.size - item.size) < 0.3 and last.y - item.y < 1.3 * item.pitch
                        else:
                            odd += last.text.endswith(END) and item.text[:1].isupper() and (
                                last.y - item.y > 1.35 * item.pitch or full and last.x0 - last.left < 0.3 * last.size and
                                0.6 * item.size < item.x0 - item.left < 4 * item.size)
                last = item
        self.marked_breaks = marked > 0.6 * letters and parts > 2 and wrong <= 0.05 * parts and odd <= 0.1 * parts
        self.marked_pages = self.marked_breaks and over > 0

    def told(self, a, b):
        """Whether line b begins a new paragraph after line a by the marks of the file; None if they do not tell it."""
        one, two = a.words[-1].tag, b.words[0].tag
        if not self.marked_breaks or not one or not two or one.note or two.note:
            return None
        if a.page != b.page:
            return False if one.after and two.before else True if self.marked_pages else None
        if one is not two:
            return True
        word = b.words[0]
        room = a.right - a.x1 - 0.3 * b.size
        # A line may end early inside a paragraph, as in a poem or an address.
        return None if room > word.x1 - word.x0 + 2 * b.size else False

    def marked_headings(self):
        """{id of a line: (level, group)} for the headings that the file marks, and how many they are."""
        found, total = defaultdict(list), 0
        for page in self.pages:
            for item in page.items:
                if isinstance(item, Line):
                    total += len(item.text)
                    tag = item.words[0].tag
                    if tag and tag.level and not tag.cell:
                        found[tag].append(item)
        found = {tag: lines for tag, lines in found.items() if re.search(r"[^\W_]", "".join(n.text for n in lines))}

        def fits(tag, lines):
            """False for what cannot be a heading: a sentence of the text, lines far from each other or parts of lines."""
            text = " ".join(n.text for n in lines)
            return len(text) <= 250 and not (len(text) > 80 and (text.rstrip().endswith((".", ",", ";")) or text[:1].islower())) and \
                all(0 < a.y - b.y < 3 * max(a.size, b.size) for a, b in zip(lines, lines[1:])) and \
                sum(len(w.text) for n in lines for w in n.words if w.tag is not tag) <= 0.2 * len(text)
        good = {tag: lines for tag, lines in found.items() if fits(tag, lines)}
        if sum(len(n.text) for lines in found.values() for n in lines) > 0.25 * total or len(good) < 0.85 * len(found):
            return {}, 0  # whole text under the marks of headings
        return {id(n): (tag.level, group) for group, (tag, lines) in enumerate(good.items(), 1) for n in lines}, len(good)

    def outline(self):
        """The bookmarks: {page: [(level, title without spaces, title)]}."""
        out = defaultdict(list)
        count = 0
        try:
            for mark in self.doc.get_toc(max_depth=8):
                count += 1
                if count > 20000:
                    break
                dest = mark.get_dest()
                title = " ".join(mark.get_title()[:1000].split())
                page = dest.get_index() if dest else None
                if plain(title) and page is not None:
                    out[page].append((mark.level + 1, plain(title), title))
        except (self.pdfium.PdfiumError, ValueError):
            pass
        return out

    def find_headings(self):
        """{id of a line: (level, group)} for lines that are headings."""
        self.heads, group = self.marked_headings()
        matched = marked = group
        self.marked += marked
        titles = defaultdict(str)  # (page, heading) -> its text
        for page in self.pages if marked else ():
            for item in page.items:
                if id(item) in self.heads:
                    titles[item.page, self.heads[id(item)][1]] += plain(item.text)
        titles = {(page, title) for (page, _), title in titles.items()}
        toc = self.outline()
        for number, marks in toc.items():
            if not 0 <= number < len(self.pages):
                continue
            for level, key, title in marks:
                done = any(at == number and (title.endswith(key) or key.endswith(title)) for at, title in titles)
                for at in (number, number + 1):
                    if done or at >= len(self.pages):
                        break
                    lines = [i for i in self.pages[at].items if isinstance(i, Line) and id(i) not in self.heads]
                    for n, line in enumerate(lines):
                        text = plain(line.text)
                        if not text or len(text) < 2 and len(key) > 2 or LEADERS.search(line.text):  # ... 12: a printed contents line
                            continue
                        bare = re.sub(r"^[\divxlc.]+", "", text) or text
                        if not (key.startswith(text) or key.startswith(bare) and len(bare) > 3 or text.endswith(key) and
                                len(text) < len(key) + 9):
                            continue
                        size, used, joined = line.size, [line], text
                        for more in lines[n + 1:n + 6]:
                            if joined.endswith(key) or abs(more.size - size) > 4 or used[-1].y - more.y > 3 * size:
                                break
                            if not key.endswith(joined + plain(more.text)) and joined + plain(more.text) not in key:
                                break
                            used.append(more)
                            joined += plain(more.text)
                        if len(joined) < 0.6 * len(key) and line.size <= self.size * 1.05 and line.share("bold") < 0.6:
                            continue
                        group += 1
                        matched += 1
                        for u in used:
                            self.heads[id(u)] = (min(level, 6), group)
                        done = True
                        break
        self.bookmarks = sum(len(v) for v in toc.values())
        deepest = max([v[0] for v in self.heads.values()] or [0])
        # By the look: larger letters, or a short line in bold that stands alone.
        candidates = []
        deeper = set()  # parts of a section: "A. Method" in italics
        for page in self.pages:
            lines = [i for i in page.items if isinstance(i, Line)]
            for n, line in enumerate(lines):
                if id(line) in self.heads or id(line) in self.listed or len(line.text) > 160 or not re.search(r"[^\W\d_]|\d", line.text) or \
                        re.match(r"^\(?(?:[A-Za-z]|[ivx]{1,4})\)(?:\s+\(?(?:[A-Za-z]|[ivx]{1,4})\))*$", line.text.strip()):
                    continue  # (a) and (b) stand at the parts of a picture
                if re.fullmatch(r"[IVXLC\d]+\.?\s+[IVXLC\d]+\.?", line.text.strip()) and any(
                        b.x0 - a.x1 > 4 * line.size for a, b in zip(line.words, line.words[1:])):
                    continue  # the numbers of two chapters in a contents page with two columns
                before = lines[n - 1] if n else None
                gap = before is None or before.column != line.column or before.y - line.y > 1.25 * line.pitch or \
                    id(before) in self.heads or before.size > line.size + 0.6
                large = line.size > 1.12 * self.size and (re.search(r"[^\W\d_]", line.text) or line.size > 1.3 * self.size)
                bold = line.share("bold") > 0.9 and not self.all_bold and line.size >= 0.95 * self.size
                width = line.right - line.left
                short = line.x1 - line.x0 < 0.8 * width or line.x1 < line.right - 3 * line.size
                aside, rest = line.x0 - line.left, line.right - line.x1
                middle = min(aside, rest) > 0.8 * line.size and abs(aside - rest) < 3
                caps = line.text.isupper() and len(re.findall(r"[^\W\d_]", line.text)) > 3 and (short or middle) and \
                    max(w.size for w in line.words) >= 0.98 * self.size  # small capitals count with their first letters
                if caps and before is not None and candidates and candidates[-1][0] is before and candidates[-1][1] == 0 and \
                        before.text.isupper() and before.column == line.column and abs(before.size - line.size) < 0.3 and \
                        abs(before.x0 + before.x1 - line.x0 - line.x1) < 2 * line.size:
                    gap = True  # the next line of a heading in the middle
                part = line.x1 < line.right - 1.5 * line.size and line.share("italic") > 0.9 and abs(line.size - self.size) < 0.6 and \
                    re.match(r"(?:[A-Z]\.|\d{1,2}(?:\.\d{1,2})+\.?)\s+[^\W\d_a-zа-я]", line.text) and line.text.rstrip()[-1:] not in ".:"
                if part:
                    deeper.add(id(line))
                if LEADERS.search(line.text) or line.share("math") > 0.3 or re.match(r"^(fig|figure|table|рис|таблица|табл|tableau)\b", line.text, re.I):
                    continue
                if large:
                    candidates.append((line, round(line.size), True, before))
                elif (bold or caps or part) and gap and line.words[0].text not in "•▪●➢✓" and not line.text.rstrip().endswith((",", ";")) and len(line.text) < 120:
                    after = lines[n + 1] if n + 1 < len(lines) else None
                    inline = after is not None and after.column == line.column and after.size == line.size and \
                        not short and not caps and not part and after.share("bold") < 0.5 and line.y - after.y < 1.2 * line.pitch
                    if not inline and (short or caps or part) or line.text[:1].isdigit() and not inline:
                        candidates.append((line, 0, False, before))
        if marked > 2 and marked >= 0.5 * len(candidates):  # the makers marked all headings: other short lines are none
            candidates = [c for c in candidates if c[2] or not c[0].page or not c[0].words[0].tag or c[0].words[0].tag.cell]
        if matched >= 10 and matched - marked >= 0.6 * self.bookmarks and matched >= 0.05 * len(self.pages):
            # the bookmarks name the headings of the whole file: what is no larger than its text and looks like none of them is none
            known = {look_of(i) for page in self.pages for i in page.items if isinstance(i, Line) and id(i) in self.heads}
            candidates = [c for c in candidates if c[2] or look_of(c[0]) in known]
        # A book whose text is mostly in "large" letters has no such headings.
        weights = Counter()
        for line, size, large, _ in candidates:
            weights[size] += len(line.text)
        if len(self.pages) < 5:
            plain_ones, sentences = self.plain_lines(), set()
            if sum(1 for c in candidates if id(c[0]) in plain_ones) > 0.3 * len(candidates):
                for (a, *_), (b, _, _, before) in zip(candidates[::-1][1:], candidates[::-1]):  # sentences, with all their lines
                    if b.text.endswith((".", "-")) or id(b) in sentences:
                        sentences.update([id(b)] + [id(a)] * (a is before and look_of(a) == look_of(b)))
                candidates = [c for c in candidates if id(c[0]) not in plain_ones and id(c[0]) not in sentences]
                weights = Counter()
                for line, size, _, _ in candidates:
                    weights[size] += len(line.text)
            # In a letter or a form nearly every line can be larger than the small print: those are no headings.
            while len(weights) > 1:
                kinds = {id(c[0]): c[1] for c in candidates if c[1] in weights}
                flow = [kinds.get(id(i)) for page in self.pages for i in page.items if isinstance(i, Line)] + [-1]
                heads = [(a, b) for a, b in zip(flow, flow[1:]) if a is not None and a != b]
                if len(heads) < 4 or sum(1 for a, b in heads if b is not None) <= 0.4 * len(heads):
                    break
                del weights[min(weights)]
            # Nor are the names of what is to be filled in or found there: "Date: 1 May".
            candidates = [c for c in candidates if c[1] in weights and id(c[0]) not in self.stacked and
                          id(c[0]) not in plain_ones and (c[1] > 1.3 * self.size or ":" not in c[0].text) and re.search(r"[^\W\d_]", c[0].text)]
        sizes = sorted((s for s in weights if s and weights[s] < 0.12 * max(self.total, 1500)), reverse=True)
        chapter = [s for s in sizes if sum(1 for c in candidates if c[1] == s) > 1] or sizes
        levels = {}
        for s in sizes:
            levels[s] = 1 if s >= chapter[0] else min(1 + chapter.index(s) if s in chapter else 2, 4)
        base = 0 if not matched else min(deepest, 3)
        lowest = max(list(levels.values()) or [0])
        previous = None
        like = defaultdict(float)  # level of the marked headings -> the size of their letters
        for page in self.pages if marked > 2 else ():
            for item in page.items:
                if id(item) in self.heads and self.heads[id(item)][1] <= marked:
                    like[self.heads[id(item)][0]] = max(like[self.heads[id(item)][0]], item.size)
        depths = Counter()  # level of a bookmark minus the parts of its number: 3.2.1 is a heading of the third level
        for marks in toc.values():
            for level, _, title in marks:
                number = re.match(r"\d{1,3}(?:\.\d{1,3})*(?=\.?\s)", title)
                if number:
                    depths[level - number[0].count(".") - 1] += 1
        shift, same = depths.most_common(1)[0] if depths else (0, 0)
        shift = shift if same >= 8 and same >= 0.9 * depths.total() else None
        looks = defaultdict(list)
        for line, size, large, before in candidates:
            if size and size not in levels:
                continue
            level = levels[size] if size else lowest + 1 + (id(line) in deeper)
            if marked > 2:  # as deep as the marked headings in letters of about this size
                level = min(like, key=lambda k: (abs(like[k] - line.size), k))
            else:
                level = min(level + base if matched >= 3 and line.page > 0 else level, 6)
            number = re.match(r"\d{1,3}(?:\.\d{1,3})+(?=\.?\s)", line.text) if shift is not None else None
            if number:
                level = min(max(number[0].count(".") + 1 + shift, 1), 6)
            if previous is not None and previous[0] is before and previous[1] == size and before is not None and id(line) not in deeper and \
                    (before.column == line.column or before.page == line.page and before.x0 - 2 < line.x0 < before.x1) and 0 < before.y - line.y < 1.7 * max(line.size, 1) * 1.2 and \
                    not re.match(r"\d{1,2}(?:\.\d{1,2})*\.?\s+[^\W\d_]", line.text):
                pass  # the next line of the same heading
            else:
                group += 1
            self.heads[id(line)] = (level, group)
            looks[group].append(line)
            previous = (line, size)
        for lines in looks.values():  # sentences in large letters
            if sum(len(line.text) for line in lines) > 200 and lines[-1].text.rstrip()[-1:] in ".!?":
                for line in lines:
                    del self.heads[id(line)]
        said = defaultdict(list)
        for page in self.pages:
            for line in page.items:
                if id(line) in self.heads:
                    said[self.heads[id(line)][1]].append(line)
        for lines in said.values():
            if CONTACT.match(" ".join(line.text for line in lines).strip()):
                for line in lines:
                    del self.heads[id(line)]

    # ---------- paragraphs ----------
    def plain_lines(self):
        """The ids of lines in a letter or form that are no headings, though larger than the small print: the first line of
        a few that look the same, such as the name over an address, and the last words at the foot of the page."""
        found = set()
        for page in self.pages:
            lines = [i for i in page.items if isinstance(i, Line)]
            run = []
            for line in [*lines, None]:
                last = run[-1] if run else None
                if last and line and line.column == last.column and abs(line.x0 - last.x0) < 1 and look_of(line) == look_of(last) and \
                        0 < last.y - line.y < 2.7 * line.size:
                    run.append(line)
                    continue
                if len(run) > 2 and max(i.x1 - i.x0 for i in run) < 0.45 * page.width:
                    found.update(map(id, run))
                run = [line]
            foot = [i for i in lines if i.y < 0.1 * page.height]
            if 0 < len(foot) < 4 and len(lines) > 8 and len(page.items) and page.items[-1] is foot[-1]:
                found.update(map(id, foot))
        return found

    def backwards(self, line):
        """True if line ends at its left edge as it is read, so that the room for a next word is there: a single line
        that runs the other way than its page, from right to left on a page from left to right or the other way round.
        Such lines that follow each other were laid out as a whole, so they end at the right again."""
        page = self.pages[line.page] if line.page < len(self.pages) else None
        mirrored = bool(page and page.mirrored)
        if not mirrored and not fb2_bidi.RTL_LETTERS.search(line.text):
            return False
        rtl, other = fb2_bidi.counts(line.text)
        if (rtl > other) == mirrored:
            return False
        lines = [i for i in page.items if isinstance(i, Line)]
        at = next((n for n, i in enumerate(lines) if i is line), None)
        for n in (at - 1, at + 1) if at is not None else ():
            if 0 <= n < len(lines) and 0 < abs(lines[n].y - line.y) < 2 * line.size:
                near_rtl, near_other = fb2_bidi.counts(lines[n].text)
                if (near_rtl > near_other) == (rtl > other):
                    return False
        return True

    def facing(self, line):
        """line as it is read: a line that runs the other way than its page is turned round, so that it starts at the
        left and ends at the right like the others."""
        if not self.backwards(line):
            return line
        turned = Facing()
        for name in Line.__slots__:
            setattr(turned, name, getattr(line, name, None))
        turned.x0, turned.x1 = line.left + line.right - line.x1, line.left + line.right - line.x0
        return turned

    @staticmethod
    def is_entry(a, b, first):
        """True if b begins the next entry of a list: after an "o" that serves as a bullet, or a number such as 4773Z that stands
        where that of the entry before stands."""
        word, after = b.words[:2]
        if word.text == "o" and after.x0 - word.x1 > 0.6 * b.size:
            return True
        code = re.compile(r"\d{3,5}[A-Z]?")
        return bool(code.fullmatch(word.text) and code.fullmatch(first.words[0].text)) and abs(b.x0 - first.x0) < 1 and \
            len(word.text) == len(first.words[0].text) and (after.x0 - word.x1 > 0.6 * b.size or a is not first and a.x0 > first.x0 + b.size)

    def is_break(self, a, b, para):
        """True if line b starts a new paragraph after line a."""
        if id(b) in self.verse or b in self.code:
            return True
        told = self.told(a, b)
        if told is not None:
            return told
        if id(a) in self.stacked and id(b) in self.stacked:
            return True
        if a.column == b.column and abs(a.x0 - b.x0) < 1 and a.words[0].text == b.words[0].text in ("*", "#", "//", "--", ";"):
            return True  # lines of a comment in a program
        if a.column == b.column and len(b.words) > 1 and self.is_entry(a, b, para[0]):
            return True
        if id(a) in self.listed:  # "IV." and the name of the chapter under it
            return id(b) not in self.listed or bool(LIST_NUMBER.match(b.words[0].text)) or a.y < b.y
        if LEADERS.search(a.text):  # an entry of a printed table of contents ends here
            return True
        if a.column == b.column and b.words[0].text == "-" == para[0].words[0].text and len(b.words) > 1 and abs(b.x0 - para[0].x0) < 1:
            return True
        if a.column == b.column and re.match(r"[•■▪●➢✓◆]\s?[^\W\d_]{2}", b.text):
            return True
        if abs(a.size - b.size) > 0.08 * max(a.size, b.size) + 0.3:
            # only references to the literature in small letters can stand alone on the last line of a paragraph
            return not (a.size > b.size > 0.5 * a.size and a.column == b.column and a.y - b.y < 1.25 * a.pitch and len(b.text) < 40 and
                        re.match(r"[(\[].*[)\]][.,;:]?$", b.text) and not a.text.endswith(tuple(".!?")))
        if b in self.starts and (b.text[:1].isupper() or b.text[:1].isdigit()) and not a.text.endswith("-"):
            return True  # the first line of a block beside or under another
        if id(b) in self.entries and a.text.endswith((*END, "]", ")", *"0123456789")):
            return True  # links lead here, as to the entries of a list of literature
        if a.column != b.column and (
                b.words[0].bold and b.share("bold") > 0.6 and a.share("bold") < 0.1 and a.text.endswith(END) or
                (a.share("bold") > 0.9) != (b.share("bold") > 0.9) and (a.text.endswith(END) or a.size < 0.95 * b.size) or
                b.words[0].raised == "sup" and len(b.words) > 1 and (LABEL.match(b.words[0].text) or b.words[0].text[:1] in "([*")):
            return True  # a small heading after the last words of a page; a note under it
        a, b, first = self.facing(a), self.facing(b), self.facing(para[0])
        size = b.size
        same = a.column == b.column
        if (FRAMED_CAPTION.match(b.text) or NAMED_TABLE.match(b.text)) and b.words[0].bold and \
                (FRAMED_CAPTION.match(first.text) or NAMED_TABLE.match(first.text)):
            return True  # the caption of a picture and the title of the next table
        if CAPTION_START.match(b.text) and (not same or b.words[0].bold and not a.words[-1].bold or a.y - b.y > 1.15 * b.pitch or a.y < b.y):
            return True
        if same:
            pitch = min(max(b.pitch, 0.95 * size), 1.12 * self.pitches.get(b.size, 99))
            if a.y - b.y > 1.25 * pitch or a.y - b.y < 0.3 * size:
                return True
            if b.x0 > first.x0 + size and any(abs(w.x0 - b.x0) < 0.15 * size and w.x0 - v.x1 > 0.5 * size
                                              for v, w in zip(para[0].words, para[0].words[1:])):
                return False  # the text beside a word in front of it, as in a list of abbreviations
            shift = b.x0 - b.left
            back = a.x0 - a.left
            label = LABEL.match(first.words[0].text)
            if label and len(para) >= 1 and b.x0 > first.x0 + 0.5 * size and (len(para) == 1 or abs(b.x0 - a.x0) < 0.6 * size):
                return False
            if len(para) > 1 and b.x0 < a.x0 - 0.8 * size and (label or a.x0 > first.x0 + 0.5 * size):
                return True  # back to the edge after an indented rest
            if LABEL.match(b.words[0].text) and (label or b.words[0].text in "•▪●■➢✓") and abs(b.x0 - first.x0) < 1.5 * size:
                return True
            if shift > 0.6 * size and b.x0 > a.x0 + 0.5 * size:
                centred = abs((b.x0 + b.x1) - (a.x0 + a.x1)) < 1.2 * size and back > 0.6 * size
                hanging = len(para) == 1 and back < 0.3 * size and self.hangs(b)
                return not centred and not hanging
            if shift > 0.6 * size and back > 0.6 * size and len(para) == 1 and abs(b.x0 - a.x0) < 0.5 * size and \
                    self.indents.get(b.column) and (
                        a.text.endswith(END) or not a.text.endswith("-") and a.x1 - a.x0 < 0.65 * (a.right - a.left)):
                return True  # one paragraph of a single full line after another
        full = same and (a.page, a.size, round(a.x1)) in self.flush and len(a.text) > 30  # it ends where the lines beside it end
        if full and not re.search(r"[.!?:;…][»”\")\]]*$", a.text) and abs(b.x0 - a.x0) < 0.3 * size:
            return False
        # A line that had room for the next word was the last one of its paragraph.
        word = b.words[0]
        room = a.right - a.x1 - 0.3 * size
        if room > word.x1 - word.x0 + 0.3 * size and not a.text.endswith("-") and not (
                b.text[:1].islower() and not a.text.endswith(END) and a.x1 - a.x0 > 0.45 * (a.right - a.left)):
            return True
        if not same:
            if not any(c.isalpha() for line in para for c in line.text):
                return True  # only a number
            shift = b.x0 - b.left
            if shift > 0.6 * size and self.indents.get(b.column, True):
                return True
            if a.text.endswith(END) and not self.indents.get(b.column) and room > 0.3 * size and not b.text[:1].islower():
                return True
        return False

    def find_verse(self):
        """Lines of verse: in a row of lines nearly all begin with a capital letter, and most of them end where there was
        room for the next word. The longest ones reach the edge and would otherwise be taken for lines of a paragraph."""
        self.verse = set()
        lines = [i for page in self.pages for i in page.items if isinstance(i, Line) and id(i) not in self.heads]
        pairs = []  # (line, begins with a capital letter, the line before ended early)
        for a, b in zip(lines, lines[1:]):
            start = re.search(r"[^\W\d_]", b.text)
            word = b.words[0]
            alike = abs(a.size - b.size) < 0.3 and not b.text.isupper()
            item = b.words[0].text[:1] in "•▪●■➢✓-"  # the items of a list begin with capital letters too
            pairs.append((b, alike and bool(start) and start.group().isupper() and not item, alike and not a.text.endswith("-") and
                          a.right - a.x1 > word.x1 - word.x0 + 0.6 * b.size))
        capitals, early = [0], [0]
        for _, capital, ended in pairs:
            capitals.append(capitals[-1] + capital)
            early.append(early[-1] + ended)
        for n, (b, capital, _) in enumerate(pairs):
            for first in (n - 7, n - 4, n):  # the eight pairs before, around and after
                first = max(0, min(first, len(pairs) - 8))
                last = min(len(pairs), first + 8)
                if capital and last - first == 8 and capitals[last] - capitals[first] >= 7 and early[last] - early[first] >= 4:
                    self.verse.add(id(b))
        if len(self.verse) < 0.5 * len(lines):  # a book of verse; lists of names or of literature look much the same
            self.verse = self.poems()

    def poems(self):
        """Lines of the poems inside a book of prose. A poem stands apart from the text or further in, its lines begin
        with a capital letter, and many of them end where the next word had room even in the width of the poem itself."""
        found = set()
        edges = {}  # the left edge of the text in the usual size, for each column
        for page in self.pages:
            for line in page.items:
                if isinstance(line, Line) and abs(line.size - self.size) < 0.4:
                    edges.setdefault(line.column, Counter())[round(line.x0)] += 1
        alike = defaultdict(Counter)  # the same for all left pages and all right pages
        for (number, place), places in edges.items():
            alike[number % 2, place].update(places)
        for (number, place), places in edges.items():
            own, usual = places.most_common(1)[0][0], alike[number % 2, place].most_common(1)[0][0]
            # a page with a long poem can have hardly any other text than first lines of paragraphs
            edges[number, place] = usual if 0 < own - usual < 3 * self.size else own
        ends = {}  # and its right edge
        for page in self.pages:
            for line in page.items:
                if isinstance(line, Line) and abs(line.size - self.size) < 0.4:
                    ends[line.column] = max(ends.get(line.column, 0), line.right)
        for page in self.pages:  # a page that a poem fills
            for line in page.items:
                if isinstance(line, Line) and line.column not in edges and alike.get((line.column[0] % 2, line.column[1])):
                    edges[line.column] = alike[line.column[0] % 2, line.column[1]].most_common(1)[0][0]
                    ends[line.column] = max((x for (number, place), x in ends.items() if place == line.column[1] and
                                             (number - line.column[0]) % 2 == 0), default=0)
        parts = []  # (further in than the text, lines), in the order of the book; None where something else stands between
        for page in self.pages:
            run = []
            for item in [*page.items, None]:
                before = run[-1] if run else None
                if before is not None and isinstance(item, Line) and id(item) not in self.heads and item.column == before.column and \
                        abs(item.size - before.size) < 0.3 and 0.8 * item.size < before.y - item.y < 2.6 * item.size:
                    run.append(item)
                    continue
                parts += self.poem_parts(run, edges)
                run = [item] if isinstance(item, Line) and id(item) not in self.heads else []
                if item is not None and not run:
                    parts.append(None)
        poem = []  # the stanzas of a poem, also over a page, as they are judged together
        for part in [*parts, None]:
            if poem and part and self.same_poem(poem[-1], part):
                poem.append(part)
                continue
            for lines in ([line for _, lines in poem for line in lines], *(lines for _, lines in poem)) if poem else ():
                self.poem_lines(lines, poem[0][0], ends, found)
            poem = [part] if part else []
        return found

    @staticmethod
    def same_poem(a, b):
        """True if two parts that follow each other look like stanzas of one poem."""
        def capitals(lines):
            return sum(1 for line in lines if (re.search(r"\w", line.text) or line.text)[0].isupper())
        (further, one), (further_too, two) = a, b
        return further == further_too and len(one) > 1 and len(two) > 1 and abs(one[0].size - two[0].size) < 0.3 and \
            (one[0].column == two[0].column or one[-1].y < two[0].y) and \
            abs(min(line.x0 for line in one) - min(line.x0 for line in two)) < 0.5 * one[0].size and \
            all(capitals(lines) >= 0.75 * len(lines) for lines in (one, two))

    def poem_parts(self, run, edges):
        """[(further in than the text, lines)]: lines that follow each other, divided where a poem can begin or end.
        Lines that are neither further in nor divided have None there."""
        if not run:
            return []
        edge = edges.get(run[0].column, run[0].left)
        parts, part = [], [run[0]]  # the lines further in than the text, and those between wider gaps
        usual = min((a.y - b.y for a, b in zip(run, run[1:])), default=0)
        inner = [line.x0 - edge > 1.2 * line.size for line in run]
        for n in range(1, len(run) - 1):  # the first line of a paragraph after a poem that stands further in than it does
            if inner[n - 1] and inner[n] and not inner[n + 1] and run[n].x0 < min(line.x0 for line in run[max(0, n - 3):n]) - 0.5 * run[n].size:
                inner[n] = False
        for n, line in enumerate(run[1:], 1):
            if inner[n] != inner[n - 1] or not inner[n] and run[n - 1].y - line.y > 1.25 * usual:
                parts.append((inner[n - 1], part))
                part = []
            part.append(line)
        parts.append((inner[-1], part))
        return parts if len(parts) > 1 or inner[0] else [(None, run)]

    def poem_lines(self, part, further, ends, found):
        """Add the lines of part to found if they are a poem; further as poem_parts tells it."""
        if len(part) < 4:
            return
        right = max(line.x1 for line in part)
        capital, early, short = [], 0, 0
        for n, line in enumerate(part):
            start = re.search(r"\w", line.text)
            capital.append(bool(start) and start.group().isupper())
            if n:
                word = line.words[0]
                room = word.x1 - word.x0 + 0.6 * line.size
                early += right - part[n - 1].x1 > room
                short += max(ends.get(part[n - 1].column, 0), part[n - 1].right) - part[n - 1].x1 > room
        text = " ".join(line.text for line in part)
        figures = sum(ch.isdigit() for ch in text)
        others = [w for line in part for w in re.findall(r"[^\W\d_]+", line.text)[1:]]
        least = 0.5
        if sum(1 for w in others if w[0].isupper()) > 0.4 * len(others):  # names of people and of places
            if further is None:
                return
        elif sum(capital) > 0.9 * len(part):  # the lines of a narrow poem can be equally long, but the page has room for more
            least = 0 if short > 0.9 * (len(part) - 1) else 0.3 if len(part) > 7 else 0.5
        if sum(capital) < 0.8 * len(part) or early < least * (len(part) - 1) or figures > 0.02 * len(text) or \
                len(text) < 14 * len(part) or text.isupper() or \
                sum(1 for line in part if line.text[:1] in "—–-„«“\"\\<") > 0.3 * len(part) or any(LABEL.match(line.words[0].text) for line in part):
            return
        found.update(id(line) for line, big in zip(part, capital) if big)

    def hangs(self, line):
        """True in a column where most lines stand further to the right than the first line of each item."""
        return self.hanging.get(line.column, False)

    def column_styles(self):
        self.indents, self.hanging = {}, {}
        groups = defaultdict(list)
        gaps = defaultdict(Counter)  # size of the letters -> how far apart the lines of a paragraph are
        for page in self.pages:
            for item in page.items:
                if isinstance(item, Line) and id(item) not in self.heads:
                    groups[item.column].append(self.facing(item))  # an English line on a Hebrew page is not set in
        for lines in groups.values():
            for a, b in zip(lines, lines[1:]):
                if a.size == b.size and a.x1 > a.right - 2 * a.size and b.x0 - b.left < 0.5 * b.size and \
                        0.8 * a.size < a.y - b.y < 2.6 * a.size:
                    gaps[a.size][round((a.y - b.y) * 2) / 2] += 1
        self.pitches = {size: found.most_common(1)[0][0] for size, found in gaps.items() if sum(found.values()) > 2}
        counts = [sum(1 for n in lines if n.x0 - n.left > 0.6 * n.size) for lines in groups.values()]
        usual = 0.04 * sum(map(len, groups.values())) < sum(counts) <= 0.6 * sum(map(len, groups.values()))
        for key, lines in groups.items():
            inside = [n for n in lines if n.x0 - n.left > 0.6 * n.size]
            self.indents[key] = 0 < len(inside) <= 0.6 * len(lines) or usual
            starts = [b for a, b in zip(lines, lines[1:]) if b.x0 > a.x0 + 0.6 * b.size and a.x1 > a.right - 1.5 * a.size]
            whole = sum(1 for a, b in zip(lines, lines[1:]) if a.x0 - a.left > 0.6 * a.size and a.x1 > a.right - 1.5 * a.size and
                        b.x0 - b.left < 0.3 * b.size)  # full lines set in with the next one at the edge begin paragraphs
            self.hanging[key] = len(inside) > 0.4 * len(lines) and len(starts) > 1 and whole < 0.6 * len(starts)

    def flow(self):
        """The parts of the book in order: ("head", level, lines), ("text", lines), ("table"/"picture"/"formula", area)."""
        out = []
        last = None  # the last paragraph, while it can go on
        main = None  # the last paragraph in letters of the usual size: it can go on after a picture and its caption
        pending = None  # the paragraph before a picture or a table
        held = None  # the same, once the caption of that picture or table has followed
        told_apart = None  # the last caption
        group = None
        for page in self.pages:
            labels = self.picture_labels(page)
            for item in page.items:
                if isinstance(item, Area):
                    if item.before or item.after:
                        for lines in item.before, item.after:
                            if lines is item.after:
                                out.append((item.kind, item))
                            for n, line in enumerate(lines):
                                if n and not self.is_break(lines[n - 1], line, out[-1][1]):
                                    out[-1][1].append(line)
                                else:
                                    out.append(("text", [line]))
                        group = None
                        continue
                    if item.kind == "formula":
                        out.append((item.kind, item))
                        last = None
                    else:
                        out.append((item.kind, item))
                        pending = pending or held or main
                        if last is told_apart:
                            last = None  # the caption stands over it
                    group = None
                    continue
                head = self.heads.get(id(item))
                if head:
                    if group == head[1]:
                        out[-1][2].append(item)
                    else:
                        out.append(("head", head[0], [item]))
                    group, last, main = head[1], None, None
                    continue
                group = None
                if id(item) in labels:  # the sentence before it goes on after it, as after the picture
                    out.append(("text", [item]))
                    continue
                usual = abs(item.size - self.size) < 0.4
                if last is not None and last is told_apart and last[-1].column == item.column and not self.is_break(last[-1], item, last):
                    last.append(item)  # the second line of a caption
                elif usual and main is not None and main is not last and main[-1].column != item.column and \
                        not main[-1].text.endswith(END) and item.x0 - item.left < 0.6 * item.size and \
                        not self.is_break(main[-1], item, main):
                    last = main
                    last.append(item)
                elif last is not None and not self.is_break(last[-1], item, last):
                    last.append(item)
                elif usual and held is not None and held is not last and item.text[:1].islower() and \
                        not held[-1].text.endswith(END) and item.x0 - item.left < 0.6 * item.size and \
                        abs(held[-1].size - item.size) < 0.4 and held[-1].x1 > held[-1].right - 3 * item.size:
                    last = main = held  # the sentence goes on under a picture or a table and what is written at it
                    last.append(item)
                    held = pending = None
                else:
                    last = [item]
                    out.append(("text", last))
                    caption = CAPTION_START.match(item.text)
                    if caption:
                        held = pending or held or main
                        told_apart = last
                    elif pending is not None and CAPTION.match(item.text):
                        held = pending
                    elif len(item.text) > 40 and usual:
                        held = pending = None
                    if usual and not caption:
                        main = last
        return out

    @staticmethod
    def picture_labels(page):
        """The lines of a page that name the parts of the picture under them, such as "a   b" or "1 h   3 h   6 h": one letter,
        or a few signs that stand far apart, right over a picture and not under a line of text. They belong to no sentence."""
        pictures = [i for i in page.items if isinstance(i, Area) and i.kind == "picture"]
        lines = [i for i in page.items if isinstance(i, Line)] if pictures else []
        found = set()
        for line in lines:
            words, room = sorted(line.words, key=lambda w: w.x0), 0
            if len(words) > 1 and max(b.x0 - a.x1 for a, b in zip(words, words[1:])) <= max(1.8 * line.size, 12) or \
                    len(line.text) > (40 if len(words) > 1 else 2):
                continue
            if len(words) == 1:  # one letter, which may stand at the corner of the picture
                room = 3 * line.size
            if any(0 <= line.y - p.top < 1.6 * line.size and line.x0 < p.x1 and p.x0 - room < line.x1 for p in pictures) and not any(
                    0 < o.y - line.y < 1.6 * max(o.size, line.size) and line.x0 < o.x1 and o.x0 < line.x1 for o in lines):
                found.add(id(line))
        return found

    # ---------- words divided at line ends ----------
    def learn_words(self):
        self.vocabulary = Counter()
        for page in self.pages:
            cut = False  # the line before ended with a divided word
            for item in page.items:
                if isinstance(item, Line):
                    words = item.text.split()[1 if cut else 0:]
                    cut = item.text.endswith("-")
                    for w in words[:-1] if cut else words:
                        self.vocabulary[w.strip(".,;:!?()[]«»“”\"'’").lower()] += 1
        self.english = self.language() == "en"
        self.hyphen_parts = Counter()  # "anti-" and "-based" of the words with hyphens
        for word, count in self.vocabulary.items():
            parts = word.split("-")
            if len(parts) > 1 and all(parts):
                self.hyphen_parts[parts[0] + "-"] += count
                self.hyphen_parts["-" + parts[-1]] += count

    def joined(self, left, right):
        """How the parts of a word divided at a line end belong together: "" or "-"."""
        a = re.split(r"[\s(\[«“\"’']", left)[-1].rstrip("-").lower()
        b = re.match(r"[\w\-’']*", right).group().lower()
        if not a or not b or a[-1:].isdigit() or right[:1].isdigit():
            return "-"
        if fb2_bidi.RTL.search(a) and not fb2_bidi.RTL.search(b):
            return "-"  # a Hebrew prefix before a foreign name
        whole, divided = self.vocabulary[a + b], self.vocabulary[a + "-" + b]
        if whole or divided:
            return "" if whole >= divided else "-"
        if right[:1].isupper():
            return "" if left.rstrip("-")[-1:].isupper() and right[:2].isupper() else "-"
        name = re.split(r"[\s(\[«“\"’'/]", left)[-1].rstrip("-")
        if len(name) > 1 and name[-1].isupper() and not b[:1].isupper() and (self.vocabulary[b] or name[-2].isupper() and len(b) > 3):
            return "-"  # DNA-binding, mRNA-based
        if re.match(r"(of|to|the|in|and|by|on|or|up|off|de|du|la|le|на|под)-", b):  # figure-of-eight
            return "-"
        if a == b or PREFIX.match(a) or a == "по" and re.search(r"(ски|цки|ому|ему|ьи)$", b):
            return "-"
        if "://" in a or TENS.match(a + "-" + b) or COMPOUND.match(a + "-" + b):
            return "-"
        if a.isascii() and a.isalpha() and len(a) > 3 and SECOND_PART.match(b) and not NOT_FIRST.match(a) and not PREFIXES.match(a):
            return "-"  # long-term, health-related
        if self.english and a.isalpha() and len(a) > 2 and not PREFIXES.match(a) and not NOT_FIRST.match(a) and \
                (b in pdf_words.LAST or a in pdf_words.FIRST and len(b) > 3 and not ENDINGS.match(b)):
            return "-"  # custom-written, closed-loop
        if len(b) > 3 and self.vocabulary[b] and not ENDINGS.match(b):  # the second part is a word of this book
            if "-" in a.strip("-"):
                return "-"  # mixed-material-products
            parts = self.hyphen_parts
            if self.english and a.isalpha() and (len(a) > 3 and self.vocabulary[a] or parts["-" + b] or parts[a + "-"]) and \
                    not NOT_FIRST.match(a) and not CLOSED.match(a + b):
                return "-"  # so is the first one, or one of them stands at a hyphen elsewhere: high-frequency
        if KEEP_HYPHEN.match(a) and len(a) > 2 or HYPHEN_TAIL.match(b) and self.vocabulary[a]:
            return "-"
        return ""

    # ---------- writing the page ----------
    def runs(self, lines, plain_text=False):
        """[(text, format)] of the lines of a paragraph; format is a tuple (link or note, sup/sub, bold, italic,
        struck out and the like)."""
        out, late = [], []
        usual = self.look.usual(lines) if self.look else None

        def add(text, form):
            if out and out[-1][1] == form:
                out[-1][0].append(text)
            else:
                out.append(([text], form))

        def between(before, w):
            """The format of the space between the last word and w: a line under or through words ends with the last of them."""
            return (*NO_FORM[:5], before[5]) if before[0] or before[1] else (*before[:4], before[4] & w.look, before[5])
        for n, line in enumerate(lines):
            if n:
                before = "".join(out[-1][0][-3:]) if out else ""
                if before.endswith("-") and len(before) > 1 and before[-2:-1].isalpha() and line.text[:1].isalnum():
                    whole = lines[n - 1].text
                    if self.joined(whole, line.text) == "":
                        out[-1][0][-1] = out[-1][0][-1][:-1]
                elif before.endswith(("—", "–")) and before[-2:-1].isalnum() and line.text[:1].isalnum():
                    pass
                elif out and self.look and (plain_text and self.look.ends_here(lines[n - 1], line) or line.text.startswith(TICK_BOXES)):
                    add("*", ("mark:line", "", False, False, 0, ""))
                elif out:
                    add(" ", between(out[-1][1], line.words[0]))
            for k, w in enumerate(line.words):
                look = (w.raised, w.bold and not plain_text and (not self.all_bold or self.look is not None),
                        w.italic and not plain_text and (not self.all_italic or self.look is not None), w.look,
                        self.look.letters(w, usual) if self.look and not plain_text else "")
                if id(w) in self.refs:
                    parts = [(w.text, ("#" + self.refs[id(w)], "", False, False, 0, ""))]
                elif w.picture:
                    parts = [(w.text, ("img:" + w.picture, "", False, False, 0, ""))]
                else:
                    parts = [(piece, (link, *look)) for piece, link in self.linked(w)]
                if self.look and id(w) in self.look.tabs:
                    add("*", ("mark:tab", "", False, False, 0, ""))
                elif k and gap_between(line.words[k - 1], w):
                    before, form = out[-1][1] if out else NO_FORM, parts[0][1]
                    wide = (w.x0 - line.words[k - 1].x1) / max(w.size, 1) if len(self.pages) < 4 and not self.look else 0
                    # two words at the left and the right edge of a form stay apart
                    some = self.look.spaces(lines, line, k) if self.look else 1
                    add("\u2003" * min(int(wide), 30) if wide > 5 else "\xa0" * (some - 1) + " ", before if before == form else between(before, w))
                for number, at in w.marks or ():
                    if at == "start":
                        add("*", (f"mark:comment {number} start", "", False, False, 0, ""))
                for piece, form in parts:
                    add(piece, form)
                late += [(number, at) for number, at in w.marks or () if at != "start"]
                if late and not (k == len(line.words) - 1 and n < len(lines) - 1 and w.text.endswith("-")):  # not inside a divided word
                    for number, at in late:
                        add("*", (f"mark:comment {number} {at}", "", False, False, 0, ""))
                    late = []
        return [(re.sub(r"(?<=…) (?=[»”),;:!?])", "", SLAVONIC.sub(r"\2\1", DOTS.sub("…", "".join(parts)))), form) for parts, form in out]

    def linked(self, w):
        """[(part of the word w, address or None)]"""
        def address(link):
            return self.addresses.get(link) if isinstance(link, Goal) else link
        if not isinstance(w.link, list):
            if self.in_notes and isinstance(w.link, Goal) and BARE_MARK.match(w.text):
                return [(w.text, None)]  # it would be taken for the number of the note itself
            return [(w.text, address(w.link))]
        out, at = [], 0
        for first, last, link in w.link:
            if self.in_notes and isinstance(link, Goal) and BARE_MARK.match(w.text[first:last]):
                link = None
            out += [(w.text[at:first], None), (w.text[first:last], address(link))]
            at = last
        return [part for part in [*out, (w.text[at:], None)] if part[0]]

    def write(self, parent, lines, plain_text=False):
        self.budget.spend()
        for text, (link, raised, bold, italic, look, style) in self.runs(lines, plain_text):
            if link == "mark:line":
                etree.SubElement(parent, "br")
                continue
            if link and link.startswith("mark:tab"):
                etree.SubElement(parent, "span", {MARK: "tab"})
                continue
            if link and link.startswith("mark:"):
                etree.SubElement(parent, "span", {MARK: link[5:]})
                continue
            text = clean(text)
            if not text.strip():
                add_text(parent, text)
                continue
            el = parent
            if link and link.startswith("img:"):
                img = etree.SubElement(parent, "img", src=link[4:])
                if link[4:] in self.depths:
                    img.set("style", f"vertical-align: {-self.depths[link[4:]]:.2f}pt")
                if link[4:] in self.sizes:
                    sized(img, *self.sizes[link[4:]])
                continue
            if link and link.startswith("#note-"):
                m = re.match(r"^(.*?)([\[(]?(?:\d{1,3}|[*∗†‡§¶]{1,3})[\])]?)([.,;:]?)$", text)
                before, mark, after = m.groups() if m else ("", text, "")
                add_text(parent, before)
                a = etree.SubElement(parent, "a", href=link)
                a.set(f"{{{EPUB_NS}}}type", "noteref")
                a.text = mark.strip("[]()")
                add_text(parent, after)
                continue
            if link:
                el = etree.SubElement(el, "a", href=clean(link))
            if style:
                el = etree.SubElement(el, "span", style=style)
            if bold:
                el = etree.SubElement(el, "b")
            if italic:
                el = etree.SubElement(el, "i")
            for bit, name in LOOKS_OF_WORDS:
                if look & bit:
                    el = etree.SubElement(el, name)
                    if name == "span":
                        el.set("style", "background-color:#ffff00")
            if raised:
                el = etree.SubElement(el, raised)
            add_text(el, text)

    def drop_contents(self, flow):
        """A printed table of contents: its page numbers mean nothing in the new file, which gets its own. Lists of figures and
        tables stay, without these numbers."""
        out, skipping, listed = [], False, set()
        self.contents = 0
        titles = {plain("".join(line.text for line in part[2])) for part in flow if part[0] == "head"}
        kept = {id(part) for part in self.caption_lists(flow)}
        flow = [part for part in flow if part[0] != "text" or part[1]]  # parts that caption_lists() joined to others
        for n, part in enumerate(flow):
            text = " ".join(line.text for line in (part[2] if part[0] == "head" else part[1])) if part[0] in ("head", "text") else ""
            if id(part) in kept:
                skipping = False
                out.append(part)
                continue
            if self.contents_before is not None and skipping and (part[-1][0] if isinstance(part[-1], list) else part[-1]).page > self.contents_before:
                skipping = False  # the pages of the list are known
            if CONTENTS.match(re.sub(r"(?<=\w)\s+pages?$", "", text.strip(" :."), flags=re.I)):
                following = [p for p in flow[n + 1:n + 9] if p[0] in ("text", "head")]
                known = sum(1 for p in following if plain("".join(x.text for x in (p[2] if p[0] == "head" else p[1]))) in titles)
                if following and known >= 0.6 * len(following) or sum(1 for p in following if re.search(r"\d\s*$", (p[2] if p[0] == "head" else p[1])[-1].text)) >= 0.5 * len(following) > 0:
                    skipping = True
                    continue
            if skipping and re.fullmatch(r"(?:pages?|стр(?:аницы?|\.)?|seiten?)\W*", text.strip(), re.I):
                continue  # what stands over the page numbers
            if skipping and part[0] == "head" and not LEADERS.search(text) and (
                    plain(text) in listed or any(id(p) in kept for p in flow[n + 1:n + 2])):
                skipping = False  # the first chapter itself, already seen in the list, or the heading of a list that stays
            lines = part[2] if part[0] == "head" else part[1] if part[0] == "text" else []
            if skipping and self.contents > 2 and lines and not LEADERS.search(text) and (
                    lines[-1].words[-1].raised == "sup" and len(lines[-1].words) > 1 or
                    len(text) > 80 and re.search(r"[^\W\d_]{2}[.!?]$", text) and plain(text) not in titles):
                skipping = False  # a sentence, or the mark of a note at its end: the text has begun
            entry = text and (LEADERS.search(text) or skipping and re.search(r"(\d|\b[ivxlc]+)\s*$", text) and len(text) < 1500 or
                              skipping and plain(text) in titles and plain(text) not in listed)
            if entry and (skipping or LEADERS.search(text)):
                listed.add(plain(re.sub(r"[\s.…]*(\d+|\b[ivxlc]+)\s*$", "", text)))
                listed.add(plain(text))  # "Chapter 1" in a list without page numbers
                self.contents += 1
                continue
            if skipping and (part[0] == "head" or listed and 0 < len(text) < 300) and flow[n + 1:] and flow[n + 1][0] == "text" and LEADERS.search(flow[n + 1][1][-1].text):
                continue  # a heading inside the list
            if skipping and len(text) > 300 or part[0] == "head" and self.contents:
                skipping = False
            out.append(part)
        if self.contents < 3 or not titles:
            self.contents = 0
            return flow
        return out

    @staticmethod
    def caption_lists(flow):
        """The entries of printed lists of figures and tables, at least two in a row. They lose the dots and the page number at
        their end, and the lines of an entry become one part; the parts left over have no lines."""
        found, row, waiting = [], [], None

        def end():
            if len(row) > 1:
                for parts in row:
                    whole = parts[0]
                    for more in parts[1:]:
                        whole[1].extend(more[1])
                        more[1].clear()
                    cut_leader(whole[1])
                    found.append(whole)
            row.clear()
        for part in flow:
            text = " ".join(line.text for line in part[1]) if part[0] == "text" else ""
            if text and len(text) < 500 and LISTED_CAPTION.match(text):
                if waiting:  # the one before had no end: no list
                    end()
                row.append([part])
                waiting = None if LEADERS.search(text) else part
                continue
            if waiting and text and LEADERS.search(text) and len(text) < 500 and len(row[-1]) < 4:
                row[-1].append(part)
                waiting = None
                continue
            if waiting:
                row.pop()
                waiting = None
            end()
        if waiting:
            row.pop()
        end()
        return found

    def body(self):
        body = etree.Element("body", nsmap={"epub": EPUB_NS})
        self.budget = ElementBudget(self.src)
        if self.look and self.sheets is None:
            self.look.give_back()
            self.look.take_strips()
            self.look.join_frames()
            self.look.widen_tables()
            self.look.part_blocks()
            self.look.part_frames()
        flow = self.flow()
        look = self.look if self.sheets is None else None
        if look:
            look.begin(flow)
        self.parts = pdf_heads.parts_of(self, flow)
        if look:
            self.contents = 0
            self.parts = look.with_strips(self.parts)
            sheets = pdf_look.Sheets(look, self.parts)
            body.set("style", look.body_style())
            waiting = []
        else:
            flow, waiting = self.drop_contents(flow), list(enumerate(self.parts))
        places = self.name_places(flow)
        self.in_notes = False
        written = []  # (page, height, element) of the parts of the text
        flow = look.with_lines(look.boxed(flow)) if look else flow
        groups = look.side_by_side(flow) if look else {}
        for part in flow:
            fb2_cancel.check()
            if id(part) in groups:
                if groups[id(part)]:
                    sheets.before(body, part)
                    self.write_beside(body, groups[id(part)], places, sheets)
                continue
            place = dict(places.get(id(part)) or ())
            if look:
                sheets.before(body, part)
                if part[0] == "box":
                    self.write_beside(body, look.lone_box(part), places, sheets)
                    continue
            count, passed = len(body), None
            while waiting and waiting[0][1]["at"] <= (part[-1][0] if isinstance(part[-1], list) else part[-1]).page:
                passed = waiting.pop(0)[0]
            if passed:  # the headers and footers are others from here on
                etree.SubElement(body, "hr", {pdf_process.PART: str(passed)})
                count += 1
            if part[0] == "head":
                if look:
                    place[book_extras.STYLE] = book_extras.joined(
                        book_extras.css(look.paragraph(part, sheets.above)), look.heading(part[2]))
                el = etree.SubElement(body, f"h{min(max(part[1], 1), 6)}", place)
                self.write(el, part[2], plain_text=True)
            elif part[0] == "text":
                if look:
                    place[book_extras.STYLE] = book_extras.css(look.paragraph(part, sheets.above))
                self.write(etree.SubElement(body, "p", place), part[1])
            elif part[0] == "table":
                if look:
                    sheets.room(body, part)
                elif len(body) and body[-1].tag == "table":  # Word would show two tables as one
                    etree.SubElement(body, "p").text = "\xa0"
                self.write_table(body, part[1], place)
            elif part[0] == "rule":
                etree.SubElement(body, "hr", {MARK: "space", book_extras.STYLE: look.line(part, sheets.above)})
            else:
                area = part[1]
                if look:
                    place[book_extras.STYLE] = look.picture(part, sheets.above)
                p = etree.SubElement(body, "p", place)
                img = etree.SubElement(p, "img", src=area.data)
                img.set("alt", area.rows if part[0] == "formula" else "")
                if area.data in self.sizes:
                    sized(img, *self.sizes[area.data])
                if area.number:
                    img.tail = " " + area.number
            if self.annots.comments and len(body) > count:
                first = part[-1][0] if isinstance(part[-1], list) else part[-1]
                written.append((first.page, first.y, body[-1]))
            if look:
                sheets.after(part)
        if look:
            sheets.finish(body)
            self.parts = sheets.parts
        self.in_notes = True
        for key, lines in self.notes.items():
            aside = etree.SubElement(body, "aside", id=key)
            aside.set(f"{{{EPUB_NS}}}type", "footnote")
            first = lines[0]
            m = NOTE_START.match(first.words[0].text)
            rest = first.words[0].text[m.end():] if m else first.words[0].text
            if rest:
                first.words[0].text = rest
                first.words[0].raised = ""
            else:
                first.words = first.words[1:]
            if first.words:
                first.settle()
            lines = [n for n in lines if n.words]
            if lines:
                self.write(etree.SubElement(aside, "p"), lines)
        if self.annots.comments:
            self.place_comments(body, written)
        return body

    def place_comments(self, body, written):
        """Every comment gets one place in the text: a stretch of words or a point. Those near which no words were
        written, as on a picture, stand at the end of the nearest paragraph."""
        found = defaultdict(list)
        for el in body.iter("span"):
            if (el.get(MARK) or "").startswith("comment "):
                found[int(el.get(MARK).split()[1])].append(el)

        def home(el):
            return next((p for p in el.iterancestors() if p.tag in ("td", "aside")), None)
        for number, marks in found.items():
            kinds = [el.get(MARK).split()[2] for el in marks]
            if kinds == ["here"] or kinds == ["start", "end"] and home(marks[0]) is home(marks[1]):
                continue
            for el in marks[:-1]:
                pdf_process.take_out(el)
            marks[-1].set(MARK, f"comment {number} here")
        for page in sorted(self.annots.marks) if written else ():
            for number, box in self.annots.unplaced(page, found):
                height = shown_at(self.pages[page].frame, *box[2:])[1]
                _, _, el = min(written, key=lambda n: (abs(n[0] - page) + 0.5 * (n[0] > page), abs(n[1] - height)))
                cells = el.findall(".//td") if el.tag == "table" else []
                etree.SubElement(cells[-1] if cells else el, "span", {MARK: f"comment {number} here"})

    def name_places(self, flow):
        """Give the parts of the book that links lead to a name, and these links their address. {id of a part: {"id": name}}"""
        self.addresses = {}
        aimed = defaultdict(list)
        for goal, item in self.goals.items():
            if item is not None:
                aimed[id(item)].append(goal)
        places = {}
        for part in flow if aimed else ():
            goals = [g for item in (part[-1] if isinstance(part[-1], list) else [part[-1]]) for g in aimed.get(id(item), ())]
            if goals:
                name = f"p-{len(places) + 1}"  # a name that the reader of the page does not take for a note
                places[id(part)] = {"id": name}
                self.addresses.update(dict.fromkeys(goals, "#" + name))
        return places

    def write_cell(self, td, lines, left, right):
        """The text of a cell between two upright lines, with its paragraphs."""
        parts = pdf_grid.paragraphs(lines, left, right)
        for part in parts:
            self.write(etree.SubElement(td, "p") if len(parts) > 1 else td, part)

    def write_beside(self, body, group, places, sheets=None, left=None, under=None):
        """Blocks that stand side by side become the cells of a table without lines, and what stands in a frame a cell with lines. group:
        as Look.side_by_side() gives it. In a cell, which begins at left, under is how far what stands above it reaches."""
        look, (top, limits, columns, frames) = self.look, group
        whole = [part for parts in columns for part in parts]
        around = look.around(whole, frames)
        if sheets:
            sheets.room(body, ("beside", around))
            left = look.box(look.first_of(whole[0]) if whole else around)[0]
        else:
            self.room_in_cell(body, under - around.top)
        # programs do not agree from where a table in a cell is set in if its own cells have room at their sides
        room = pdf_look.CELL_ROOM if sheets else 0
        table = etree.SubElement(body, "table", {book_extras.PLACE: book_extras.pt(limits[0] + room - left), book_extras.INSET: book_extras.pt(room)})
        book_extras.set_columns(table, [b - a for a, b in zip(limits, limits[1:])])
        row = etree.SubElement(table, "tr")
        if any(frames):
            book_extras.set_height(row, around.top - around.bottom)
        for left, right, parts, frame in zip(limits, limits[1:], columns, frames):
            td = etree.SubElement(row, "td")
            book_extras.set_edges(td, frame[1] if frame else {})
            if frame and frame[2]:
                td.set("style", "background-color:" + frame[2])
            self.write_parts(td, parts, places, top, left + room - pdf_look.CELL_ROOM, right - room + pdf_look.CELL_ROOM, frame)
        if sheets:
            sheets.after(("beside", around))

    @staticmethod
    def room_in_cell(td, room):
        """Room above a table in a cell, which it cannot have itself."""
        if room > 2:
            etree.SubElement(td, "p", {book_extras.STYLE: f"margin-top:0pt;margin-bottom:0pt;line-height:{book_extras.pt(min(room, 200))}"}).text = "\xa0"

    def write_parts(self, td, parts, places, under, left, right, frame=None):
        """The parts of the text in a cell between left and right. under: how far what stands above them reaches. frame: that of the cell."""
        look, inner = self.look, left + pdf_look.CELL_ROOM
        groups = look.side_by_side(parts)
        begins, ends = ([place(line) for part in parts for line in look.lines_of(part)] for place in (lambda line: line.x0, lambda line: line.x1))
        for part in parts:
            look.begins, look.ends = begins, ends
            if id(part) in groups:
                if groups[id(part)]:
                    group = groups[id(part)]
                    self.write_beside(td, group, places, None, inner, under)
                    under = look.around([p for some in group[2] for p in some], group[3]).bottom
                continue
            if part[0] == "blank":
                continue
            if part[0] == "rule":
                etree.SubElement(td, "p", {book_extras.STYLE: look.line(part, under, inner, right - pdf_look.CELL_ROOM)})
            elif part[0] == "box":
                self.write_beside(td, look.lone_box(part), places, None, inner, under)
            elif part[0] == "table":
                self.room_in_cell(td, under - part[1].top)
                box = look.around_box = frame[0] if frame else None
                if part[1].limits:  # not every program lets a table reach out of the room of its cell
                    part[1].limits = [min(max(x, inner), max(right - pdf_look.CELL_ROOM, inner + 1)) for x in part[1].limits]
                self.write_table(td, part[1], places.get(id(part)), inner)
                look.around_box = None
            else:
                p = etree.SubElement(td, "p", {**(places.get(id(part)) or {}), book_extras.STYLE: look.beside(part, under, left, right)})
                if isinstance(part[-1], list):
                    self.write(p, part[-1])
                else:
                    img = etree.SubElement(p, "img", src=part[1].data, alt=part[1].rows if part[0] == "formula" else "")
                    if part[1].data in self.sizes:
                        sized(img, *self.sizes[part[1].data])
            under = look.edges(part)[1]

    def write_table(self, body, area, place=None, begin=None):
        count, rows = area.rows
        table = etree.SubElement(body, "table", place)
        look = self.look
        if look:
            look.in_table = True
            area.limits = area.limits if area.limits and len(area.limits) == count + 1 else look.limits(area)
            levels = look.table(area)
            heights = look.heights(levels)
            look.in_ledger = id(area) in self.ledgers
            heights = look.pitches(rows, heights, levels)
            if area.limits:
                left = look.box(area)[0] if begin is None else begin
                look.inset(table, area, begin is not None)
                table.set(book_extras.PLACE, book_extras.pt(area.limits[0] - left + look.cell_room))
        if area.limits and len(area.limits) == count + 1:
            widths = [b - a for a, b in zip(area.limits, area.limits[1:])]
            sizes = [w.size for row in rows for cell in row.values() for w in cell[1] if w] if not look else ()
            if sizes:  # a table in small print becomes wider with the letters of the result
                room = max(0.8 * self.width, sum(widths))
                larger = min(max(10 / median(sizes), 1), room / sum(widths))
                widths = [width * larger for width in widths]
                widths = wide_enough(widths, rows, room)
            book_extras.set_columns(table, widths)
        held = {}
        for number, row in enumerate(rows):
            tr = etree.SubElement(table, "tr")
            if look:
                _, ys, n = levels[number]
                look.row_top = ys[n] if ys[n] is not None and ys[n + 1] is None else None
                look.row_step = heights[number] if ys[n] is None and ys[n + 1] is None else None
            if look and heights[number]:
                book_extras.set_height(tr, heights[number])
            at = 0
            held = {k: n - 1 for k, n in held.items() if n > 1}  # columns taken by a cell from a row above
            while at < count:
                if at in held and at not in row:
                    at += 1
                    continue
                td = etree.SubElement(tr, "td")
                if at not in row:
                    if look and area.limits:
                        look.dress(td, area, levels, number, 1, area.limits[at], area.limits[at + 1], [])
                    at += 1
                    continue
                span, words = row[at][:2]
                span = max(1, min(span, min([k for k in row if k > at] or [count]) - at))
                if span > 1:
                    td.set("colspan", str(span))
                if len(row[at]) > 2 and row[at][2] > 1:
                    td.set("rowspan", str(row[at][2]))
                    held.update({at + k: row[at][2] for k in range(span)})
                lines, line = [], []
                for w in words + [None]:
                    if w is None:
                        if line:
                            lines += self.lines(line, area.page)
                        line = []
                    else:
                        line.append(w)
                if look and area.limits:
                    left, right = area.limits[at], area.limits[at + span]
                    look.dress(td, area, levels, number, row[at][2] if len(row[at]) > 2 else 1, left, right, lines)
                    before = None
                    for some in pdf_grid.paragraphs(lines, left, right):
                        self.write(etree.SubElement(td, "p", {book_extras.STYLE: book_extras.css(look.cell_paragraph(some, before, left, right))}), some)
                        before = some
                elif area.ruled:
                    self.write_cell(td, lines, area.limits[at], area.limits[at + span])
                else:
                    self.write(td, lines)
                at += span
        if look:
            look.in_table = look.in_ledger = False
            look.row_top = look.row_step = None

    def details(self):
        meta = self.doc.get_metadata_dict()
        title = " ".join((meta.get("Title") or "")[:1000].split())
        if re.search(r"\.(docx?|indd|qxd|tex|dvi|pdf|rtf|pmd|p65)$|^(microsoft word|untitled|title|slide \d|arxiv:)|\d\.\.\d|^\S*[_\d]\S*$", title, re.I) or \
                len(title) < 3 or not re.search(r"[^\W\d_]{2}", title):
            title = ""
        author = " ".join((meta.get("Author") or "").split())
        authors = [a.strip() for a in re.split(r";|\band\b|,(?=\s*\w+\s+\w)", author) if a.strip()] if len(author) < 300 else []
        if not re.search(r"\s", author) or ":" in author:
            authors = []
        return {"title": title, "authors": authors, "language": self.language(),
                "date": re.sub(r"^D:(\d{4}).*", r"\1", meta.get("CreationDate") or "")[:4]}

    def language(self):
        """The language told from its commonest words, or "" if unsure."""
        common = {"en": "the of and to in that is was", "fr": "le la les de des et un une que est", "de": "der die das und ist nicht ein",
                  "ru": "и в не на что с как это он", "es": "el los las que y del una por", "it": "il che di per una della non"}
        total = sum(self.vocabulary.values()) or 1
        scores = {k: sum(self.vocabulary[w] for w in v.split()) / total for k, v in common.items()}
        best = max(scores, key=scores.get)
        return best if scores[best] > 0.05 else ""

    def read(self):
        """(text as an HTML body, details of the book, Pictures, warnings)."""
        count = len(self.doc)
        for number in range(count):
            fb2_cancel.check()
            try:
                self.read_page(number)
            except self.pdfium.PdfiumError:
                self.pages.append(SimplePage(1, 1, [], []))
                self.notes_messages.append(number + 1)
        if self.damaged and not self.letters and not self.scans:
            raise DocumentError(f"{self.src} is not a valid PDF file or is damaged.")
        if not self.letters and not self.pictures.files:
            raise DocumentError(f"{self.src} holds only pictures of its pages (a scan) and no text, so there is nothing "
                                f"to convert. Reading such pages needs text recognition (OCR), which Konvertum does not do.")
        if self.drawn_letters and self.letters < 0.02 * self.drawn_letters or \
                self.scans and self.letters - self.scan_letters < 30:
            self.keep_pages()
        self.measure()
        self.drop_headers()
        self.weigh_marks()
        self.find_goals()
        self.join_tables()
        self.find_lists()
        self.find_notes()
        self.measure()
        self.find_headings()
        self.column_styles()
        self.find_verse()
        self.learn_words()
        info = self.details()
        body = self.body()
        self.unknown_signs = sum(text.count("\ufffd") for text in body.itertext())
        warnings = self.warnings()
        self.doc.close()
        return body, info, self.pictures, warnings

    def keep_pages(self):
        """Hardly a letter of the file can be read, because its text is drawn or its pages are scans: each page that is not empty becomes one picture.
        All of them show the same part of their pages, so that nothing moves from one page to the next."""
        self.pictures, self.sheets = Pictures(), []
        shown = defaultdict(list)  # size of a page -> the boxes of what is on such pages
        for number, box in self.covered.items():
            shown[round(self.pages[number].width), round(self.pages[number].height)].append(box)
        for number, page in enumerate(self.pages):
            fb2_cancel.check()
            page.items, page.rules = [], []
            if number not in self.covered:
                continue
            boxes = shown[round(page.width), round(page.height)]
            if self.covered[number] == (0, 0, page.width, page.height):
                boxes = [self.covered[number]]  # a scan, which fills its page
            box = (min(b[0] for b in boxes), self.covered[number][1], max(b[2] for b in boxes), max(b[3] for b in boxes))
            self.width, self.height, self.mirrored = page.width, page.height, False
            source = self.doc[number]
            name = self.render(source, box, 3)
            source.close()
            if name:
                page.items.append(Area("picture", box, number, name))
                self.sheets.append((page.width, page.height, box))

    def place(self, number):
        """The place in the file, counted from 0, of a page that is read."""
        return self.places[number] if self.places else number

    def warnings(self):
        if self.chosen:  # the messages name the pages by their numbers in the file
            self.unread, self.crowded, self.many_links, self.annots.crowded, self.notes_messages = (
                [self.chosen[n - 1] for n in pages] for pages in (
                    self.unread, self.crowded, self.many_links, self.annots.crowded, self.notes_messages))
            self.drawn_pages, self.drawn_parts = ([self.chosen[n] - 1 for n in pages] for pages in (self.drawn_pages, self.drawn_parts))
            self.chosen = None  # once is enough
        out = ["The PDF file is damaged: some of its text or pictures may be missing."] if self.damaged or self.notes_messages else []
        if self.sheets is not None:
            why = "is a scan: it holds only pictures of its pages and no text" if self.scans >= len(self.drawn_pages) else \
                "holds no letters: its text is only drawn as shapes"
            return out + [f"This PDF file {why}. The pages are kept as pictures ({len(self.sheets)}), and their text cannot be edited, "
                          f"searched or copied. That would need text recognition (OCR), which Konvertum does not do."]
        out += ["The PDF file marks its headings, paragraphs or tables, and these marks were used. The rest was determined "
                "from the appearance of the pages. Please check the result." if self.marked or self.marked_breaks else
                "Paragraphs, headings and notes were determined from the appearance of the pages, because the PDF file "
                "does not mark them. Please check the result."]
        if self.dropped:
            out.append(pdf_process.HEADS_LEFT_OUT)
        if self.margins:
            out.append(f"Pictures repeated at the edge of the pages were left out: {self.margins}.")
        if self.locked:
            out.append("The creators of this PDF file do not allow it to be copied. Use the result only as they permit.")
        if self.contents:
            out.append(pdf_process.CONTENTS_LEFT_OUT)
        if self.unread:
            out.append(f"The file does not say which letters are on {len(self.unread)} page(s), so these pages are "
                       f"kept as pictures: {', '.join(map(str, self.unread[:10]))}{' …' if len(self.unread) > 10 else ''}.")
        elif self.unknown > 10:
            out.append(f"{self.unknown} letter(s) could not be identified and are shown as \ufffd.")
        if self.drawn_pages:
            pages = [n + 1 for n in self.drawn_pages]
            out.append(f"Page(s) whose text is drawn as shapes and not stored as letters are kept as pictures: "
                       f"{', '.join(map(str, pages[:10]))}{' …' if len(pages) > 10 else ''}.")
        if self.drawn_parts:
            pages = [n + 1 for n in sorted(self.drawn_parts)]
            out.append(f"Page(s) with some text that is drawn as shapes and not stored as letters; it is kept as pictures: "
                       f"{', '.join(map(str, pages[:10]))}{' …' if len(pages) > 10 else ''}.")
        if self.scans:
            out.append(f"{self.scans} page(s) are only pictures (scans) and are kept as pictures.")
        if self.annots.files:
            out.append(f"Files attached to the PDF file were left out: {self.annots.files}.")
        if self.hidden:
            out.append(f"{self.hidden} page(s) are scans with recognised text, which may contain mistakes.")
        if self.table_pictures:
            out.append(f"{self.table_pictures} table(s) could not be read and are kept as pictures.")
        if self.formula_pictures:
            out.append(f"{self.formula_pictures} formula(s) are kept as pictures.")
        if self.unknown_signs and not self.unread and self.unknown <= 10:  # else one of the messages above tells it
            out.append(f"{self.unknown_signs} sign(s) could not be identified and are shown as \ufffd.")
        if self.crowded:
            pages = sorted(set(self.crowded))
            out.append(f"Page(s) with too many drawn parts to read them all, so pictures or drawings may be missing: "
                       f"{', '.join(map(str, pages[:10]))}{' …' if len(pages) > 10 else ''}.")
        if self.many_links:
            pages = sorted(set(self.many_links))
            out.append(f"Page(s) with too many links to keep them all: {', '.join(map(str, pages[:10]))}{' …' if len(pages) > 10 else ''}.")
        if self.annots.crowded:
            pages = sorted(self.annots.crowded)
            out.append(f"Page(s) with too many comments, marks or form fields to keep them all: "
                       f"{', '.join(map(str, pages[:10]))}{' …' if len(pages) > 10 else ''}.")
        if self.sideways > 5:
            out.append(f"{self.sideways} letter(s) of text written sideways were left out.")
        if self.notes_messages:
            out.append(f"Damaged page(s) could not be read: {', '.join(map(str, self.notes_messages[:10]))}.")
        return out


def like_words(words):
    """True if the Counter of words looks like text of some language written with Latin, Greek or Cyrillic letters:
    nearly every word has a vowel and the words are of usual length. Letters under wrong numbers do not pass."""
    long = {w: times for w, times in words.items() if len(w) >= 3}
    total = sum(long.values())
    if total < 150 or len(long) < 40:
        return False
    plain = {w: unicodedata.normalize("NFD", w) for w in long}
    voiced = sum(times for w, times in long.items() if any(c in VOWELS for c in plain[w]))
    mean = sum(len(w) * times for w, times in long.items()) / total
    vowels = sum(times * sum(c in VOWELS for c in plain[w]) for w, times in long.items())
    letters = sum(times * sum(c.isalpha() for c in plain[w]) for w, times in long.items())
    return voiced > 0.97 * total and 4 <= mean <= 9.5 and 0.3 < vowels / max(1, letters) < 0.6


# An address on the Internet or a telephone number alone is no heading.
CONTACT = re.compile(r"(?:(?:https?://|www\.)\S+|\S+@\S+\.\w+|(?:tél|tel|phone|fax|тел)\w*\W+\+?\d[\d\s().-]{5,}.{0,40})$", re.I)


def drop_gaps(table):
    """Leave out the columns of a table that are only the gap between two lines."""
    for n in range(table.rows[0] - 1, -1, -1):
        if table.rows[0] > 2 and table.limits[n + 1] - table.limits[n] < 9 and not any(
                any(cell[1]) if c == n else c < n < c + cell[0] for row in table.rows[1] for c, cell in row.items()):
            middle = (table.limits[n] + table.limits[n + 1]) / 2
            table.limits = [*table.limits[:n], middle, *table.limits[n + 2:]]
            table.rows = table.rows[0] - 1, [{c - (c > n): cell for c, cell in row.items() if c != n} for row in table.rows[1]]


def list_sign(part):
    """The sign that the picture of a letter of a font of signs shows at the beginning of an entry of a list: "▪", "•", "✓" or
    None."""
    wide, high = part.size
    if wide < 5 or high < 5:
        return None
    dots = list(part.getdata())
    ground = sorted(dots[:wide] + dots[-wide:] + dots[::wide] + dots[wide - 1::wide])[wide + high]
    far = max(abs(v - ground) for v in dots)
    if far < 60:
        return None
    rows = [[x for x in range(wide) if abs(dots[y * wide + x] - ground) > 0.5 * far] for y in range(high)]
    rows = [row for row in rows if row]
    left, right = min(row[0] for row in rows), max(row[-1] for row in rows)
    across, down = right - left + 1, len(rows)
    full = sum(map(len, rows)) / (across * down)
    if 0.75 < across / down < 1.33 and full > 0.7:
        return "▪" if len(rows[0]) > 0.75 * across or full > 0.9 else "•"
    lowest = (sum(rows[-1]) / len(rows[-1]) - left) / across
    highest = (sum(rows[0]) / len(rows[0]) - left) / across
    if full < 0.5 and 0.15 < lowest < 0.5 and highest > 0.8 and min(across, down) > 6:
        return "✓"
    return None


def sure(likely):
    """The sign that a shape stands for, or None if it can be another one as well."""
    if not likely or likely[0][0] > 0.25:
        return None
    alike = ("−–-—", "∗*⋆", "°◦", "′'", "~∼", "·•", "ΔΔ△", "vνυ∨", "oοO0", "μμ", "×x", "l|I1", "Ω", "ωϖ", "pρ", "⊂⊆", "≤⩽≲", "≥⩾≳", "=≡", "/∕", "cс")
    best = likely[0][1]
    second = next((far for far, sign in likely[1:] if not any(best in a and sign in a for a in alike)), 9)
    return best if second - likely[0][0] > (0.025 if likely[0][0] < 0.2 else 0.08) else None


class SimpleFont:
    __slots__ = ("name", "bold", "italic", "math", "symbol", "drawn", "shapes", "tex", "doubtful", "narrow", "told", "slanted", "junicode", "steps",
                 "empty", "steps_of", "pairs")

    def __init__(self, name, bold, italic, math, symbol):
        self.name, self.bold, self.italic, self.math, self.symbol = name, bold, italic, math, symbol
        self.drawn = False
        self.junicode = "junicode" in name.lower()
        self.shapes = {}  # number of a letter -> the signs it looks like, see closest
        self.steps_of = defaultdict(list)  # letter of a slanted font -> how far after it the next one begins, in parts of the size
        self.pairs = set()  # letters of the page read last that are joined in one sign, such as "fi"
        self.empty = set()  # those of shapes that are drawn without any ink
        self.told = 0, False
        self.steps = Counter()  # how far after a slanted f the next letter begins, in parts of the size
        self.narrow = {}  # the smallest width of the letters f and T
        self.slanted = None  # the same font for letters that are italic by their meaning
        found = re.match(r"(?:cm|lm|mt|bbm|euler)?(sy|mi|bsy|mib)\d|(msam)|(cmex|lmex|lmmathextension)\d", name, re.I)
        self.tex = "" if not found else "am" if found.group(2) else "ex" if found.group(3) else "sy" if "sy" in name.lower() else "mi"
        self.doubtful = not name or bool(DISGUISED.match(name))

    def disguised(self):
        """True if most of the letters of the font looked at do not look like what the file calls them."""
        if self.told[0] == len(self.shapes):
            return self.told[1]
        wrong = right = 0
        for code, likely in self.shapes.items():
            if isinstance(code, int) and likely and code < 192:
                own = next((far for far, sign in likely if sign == chr(code)), 9)
                if own - likely[0][0] > 0.08 and likely[0][0] < 0.23:
                    wrong += 1
                else:
                    right += 1
        self.told = len(self.shapes), wrong > right
        return wrong > right


class SimplePage:
    __slots__ = ("width", "height", "items", "rules", "frame", "mirrored")

    def __init__(self, width, height, items, rules, frame=(0, (0, 0), 0, 0), mirrored=False):
        self.width, self.height, self.items, self.rules = width, height, items, rules
        self.mirrored = mirrored  # see pdf_rtl
        self.frame = frame  # how places in the file become places on the page, see shown_at


def shown_at(frame, x, y):
    """A place in the measures of the file as a place on the page as it is read."""
    turn, (w, h), dx, dy = frame
    if turn == 90:
        return y, w - x
    if turn == 180:
        return w - x, h - y
    if turn == 270:
        return h - y, x
    return x - dx, y - dy


ROMAN = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100}


def cut_leader(lines):
    """Take the dots and the page number off the end of an entry of a printed list."""
    while lines:
        words = lines[-1].words
        while words:
            text = re.sub(r"[\s.…]*$", "", words[-1].text) if "." in words[-1].text or "…" in words[-1].text else ""
            dots = re.search(r"(?:[.…]\s?){3,}\s*(?:\d+|[ivxlc]+)?\s*$", words[-1].text)
            if dots and words[-1].text[:dots.start()].strip():
                words[-1].text = words[-1].text[:dots.start()].rstrip()
                break
            if not dots and text and not re.fullmatch(r"\d+|[ivxlc]+", text):
                break
            if not dots and not text and not re.fullmatch(r"[\s.…]*(?:\d+|[ivxlc]+)?[\s.…]*", words[-1].text):
                break
            words.pop()
        if words:
            lines[-1].settle()
            return
        lines.pop()


def few_greys(histogram, count):
    """For a large picture that is text or line drawing: [the grey to show instead] of each grey, so that few are left and the
    file is small. count: of the greys from black to white that the edges of letters get; greys that fill an area or a thin line
    stay as they are. None for a photograph."""
    total = sum(histogram)
    flat = []  # the edges of letters have all greys alike, but an area or a line has one that stands out
    for grey in range(1, 255):
        near = sorted(histogram[max(grey - 4, 1):grey] + histogram[grey + 1:min(grey + 5, 255)])
        if histogram[grey] > max(5 * near[len(near) // 2], 0.0003 * total):
            flat.append(grey)
    apart = []
    for grey in sorted(flat, key=lambda grey: -histogram[grey]):
        if all(abs(grey - other) > 12 for other in apart):  # the eye takes closer ones for the same
            apart.append(grey)
    flat = apart[:16 - count]
    if sum(histogram[24:232]) - sum(histogram[grey] for grey in flat if 24 <= grey < 232) >= MIDTONES * total:
        return None
    edges = [round(n * 255 / (count - 1)) for n in range(count)]
    kept = sorted({grey for grey in edges if grey in (0, 255) or all(abs(grey - other) > 30 for other in flat)} | set(flat))
    return [min(kept, key=lambda grey: abs(grey - n)) for n in range(256)]


def soft(image, levels):
    """True if a grey picture has soft shades, unlike the edges of letters, that would be seen to change with these levels."""
    from PIL import ImageChops, ImageFilter
    step = ImageChops.subtract(image.filter(ImageFilter.MaxFilter(3)), image.filter(ImageFilter.MinFilter(3)))
    calm = step.point([255 * (n < 40) for n in range(256)])

    def share(changed):
        return ImageChops.multiply(calm, image.point([255 * changed(n) for n in range(256)])).histogram()[255] / (image.width * image.height)
    return share(lambda n: abs(levels[n] - n) > 12) > SOFT or share(lambda n: n < levels[n] - 12 and levels[n] == 255) > FAINT


def look_of(line):
    return line.size, line.share("bold") > 0.9, line.share("italic") > 0.9, line.text.isupper()


def page_numbers(text):
    """The numbers, also Roman ones, at the start and at the end of a line."""
    out = []
    for found in re.findall(r"^\W*(\d{1,4}(?!\d)|[ivxlc]{1,8}\b|[IVXLC]{1,8}$)|\b(\d{1,4}|[ivxlc]{1,8}|(?<=\s)[IVXLC]{1,8})\W*$", text):
        value = found[0] or found[1]
        if value.isdigit():
            out.append(int(value))
        else:
            parts = [ROMAN[c] for c in value.lower()]
            out.append(10000 + sum(-a if a < b else a for a, b in zip(parts, parts[1:] + [0])))
    return out


class Level:
    """The lines that stand on one level of a page."""

    def __init__(self, lines):
        self.lines = lines
        self.words = [w for line in lines for w in line.words]
        self.y, self.size = lines[0].y, lines[0].size
        self.text = " ".join(line.text for line in lines)


TICK_BOXES = ("\u2610", "\u2611", "\u2612")  # with which a line begins that is no more of the sentence before it
NO_FORM = (None, "", False, False, 0, "")
LOOKS_OF_WORDS = (pdf_annots.STRUCK, "s"), (pdf_annots.UNDER, "u"), (pdf_annots.LIGHT, "span")


def plain(text):
    return re.sub(r"[\W_]+", "", text).lower()


def clean(text):
    return re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", text)


def add_text(el, text):
    if not text:
        return
    if len(el):
        el[-1].tail = (el[-1].tail or "") + text
    else:
        el.text = (el.text or "") + text


def wide_enough(widths, rows, room):
    """The widths of the columns so that none is narrower than its longest word, if the others can spare that much. The
    letters of the PDF file are mostly smaller than those of the result. room: the width of the page."""
    for letter in (12, 11, 10, 9):
        least = [0] * len(widths)
        for row in rows:
            for k, cell in row.items():
                if cell[0] == 1:
                    longest = max(((w.x1 - w.x0) / w.size for w in cell[1] if w), default=0) * letter
                    least[k] = max(least[k], longest + 14 if longest < 0.25 * room or len(widths) < 3 else 0)
        lack = sum(max(b - a, 0) for a, b in zip(widths, least))
        spare = sum(max(a - b, 0) for a, b in zip(widths, least))
        more = min(max(room - sum(widths), 0), max(lack - spare, 0))  # the table becomes wider only if it must
        if not lack:
            return widths
        if lack <= spare + more:
            part = (lack - more) / spare if spare else 0
            return [b if width < b else width - (width - b) * part for width, b in zip(widths, least)]
    return widths


def add_part(row, k, span, words):
    """Put words into cell k of a row, under those that it has."""
    if k in row:
        row[k][1] += [None] + words
    else:
        row[k] = [span, list(words)]


def inside_box_of(a, b):
    """True if the middle of box a lies in box b."""
    return b[0] < (a[0] + a[2]) / 2 < b[2] and b[1] < (a[1] + a[3]) / 2 < b[3]


def inside_box(w, box):
    return box[0] <= (w.x0 + w.x1) / 2 <= box[2] and box[1] <= w.y + 0.25 * w.size <= box[3]


def inside(w, area):
    return area.top > area.bottom and inside_box(w, (area.x0 - 3, area.bottom, area.x1 + 3, area.top))
