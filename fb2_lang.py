"""Passages in another language inside a book, such as French passages in a Russian novel.

A book has one language in its description. Word, LibreOffice and e-book readers hyphenate and check
spelling by the language of each piece of text, so a passage in another language is marked with its
own: from the book's own mark (xml:lang) where it has one, or else found from its words. A passage is
marked only when its language is clear: at least two words (eight letters) in the other alphabet, with common words
of one language among them (such as "et", "que", "the", "und"). Single words, such as names, are
left as they are.
"""
import re

XML_LANG = "{http://www.w3.org/XML/1998/namespace}lang"

CYRILLIC_LANGS = {"ru", "uk", "be", "bg", "kk", "sr", "mk"}

# Short, common words of each language; a passage is given the language whose words it has most.
COMMON = {
    "fr": set("le la les un une des du de et est sont ne pas que qui je vous il elle nous ils mon ma mes "
              "ce cette ces sur dans avec pour par mais ou au aux son sa ses leur plus tout très bien "
              "oui non c'est j'ai n'est qu'il votre vos notre être avoir fait comme si quel quelle où dieu".split()),
    "en": set("the and of to is are was were not that which who you he she we they my his her this "
              "these with for by but or in on at from have has had be been it its very all yes no "
              "what your our will would there".split()),
    "de": set("der die das und ist sind nicht dass ich sie wir ihr mein dein sein mit für von aber oder "
              "auf aus bei ein eine einen dem den des zu wie auch noch nur so ja nein was".split()),
    "it": set("il lo gli una di da e è sono non che chi io lei noi voi mio mia questo questa con per ma "
              "nel nella del della degli sul come anche più tutto sì".split()),
    "es": set("el los las una del y es son no que quien yo usted nosotros mi este esta con para por pero "
              "en sobre como muy todo sí también más".split()),
}
# More languages, for a whole book that does not name its own. They are not used for single passages: too many of
# their words are also words of the languages above.
MORE = {
    "pt": set("o a os as um uma de do da dos das em no na nos nas e é são não que eu você ele ela nós com por para mas "
              "ou ao à se seu sua como mais já muito tudo quando foi era".split()),
    "nl": set("de het een en van is zijn niet dat ik je hij zij wij met voor door maar of op uit bij aan te ook naar "
              "er wat nog als om haar hem was had deze dit geen".split()),
    "sv": set("och att det som en ett den är inte jag du han hon vi ni de på av för med till från om men var hade "
              "sig så han sin när eller åt mig".split()),
    "da": set("og at det som en et den er ikke jeg du han hun vi på af for med til fra om men var havde sig så sin "
              "når eller efter blev mig hvad".split()),
    "no": set("og at det som en et den er ikke jeg du han hun vi på av for med til fra om men var hadde seg så sin "
              "når eller etter ble meg hva".split()),
    "fi": set("ja on ei että se hän oli minä sinä me te he mutta kun niin kuin joka mitä tämä hänen ole myös nyt jo "
              "vaan sitten siitä mikä".split()),
    "hu": set("a az és hogy nem egy is ez volt de csak mint meg ki már még ha én te ő mi azt el van most aki mert "
              "vagy volna sem".split()),
    "pl": set("i w na z się nie to że do jest jak ale co o za po tak już ja ty on ona był była tym od przez pan czy "
              "go jego mnie".split()),
    "cs": set("a v na se je že to s z do i o jak ale by si tak za jsem jeho co by po už když nebo jen aby byl bylo "
              "ten pro mu".split()),
}
LONG_CODES = {  # the three-letter codes that some books give, and the usual ones
    "eng": "en", "rus": "ru", "ukr": "uk", "bel": "be", "ger": "de", "deu": "de", "fre": "fr", "fra": "fr", "ita": "it",
    "spa": "es", "por": "pt", "dut": "nl", "nld": "nl", "swe": "sv", "dan": "da", "nor": "no", "fin": "fi", "hun": "hu",
    "pol": "pl", "cze": "cs", "ces": "cs", "bul": "bg", "srp": "sr", "est": "et", "lav": "lv", "lit": "lt", "heb": "he",
    "jpn": "ja", "chi": "zh", "zho": "zh", "lat": "la", "gre": "el", "ell": "el", "tur": "tr", "kaz": "kk",
    "ara": "ar", "per": "fa", "fas": "fa", "urd": "ur"}
SCRIPTS = (  # languages known by their letters; Japanese comes before Chinese, whose signs it uses too
    ("ja", re.compile("[\u3040-\u30ff]")), ("zh", re.compile("[\u4e00-\u9fff]")), ("ko", re.compile("[\uac00-\ud7a3]")),
    ("el", re.compile("[\u0370-\u03ff\u1f00-\u1fff]")), ("he", re.compile("[\u05d0-\u05ea]")),
    ("ar", re.compile("[\u0621-\u064a\u0671-\u06d5]")))
ARABIC_LETTERS = (("ur", re.compile("[\u0679\u0688\u0691\u06ba\u06d2]")), ("fa", re.compile("[\u067e\u0686\u0698\u06af]")))
LETTERS = {  # letters that only some of these languages use
    "fr": set("éèêëàâçœîïôûùÿ"), "de": set("äöüß"), "es": set("ñ¿¡áíóú"), "it": set("ìò"),
}
WORD = re.compile(r"[^\W\d_]+(?:['’][^\W\d_]+)?")
LATIN = re.compile(r"^[a-zA-Z\u00c0-\u024f'’]+$")
CYRILLIC = re.compile(r"^[\u0400-\u04ff'’]+$")
HAS_LATIN, HAS_CYRILLIC = re.compile("[a-zA-Z\u00c0-\u024f]"), re.compile("[\u0400-\u04ff]")
MIN_LETTERS = 8  # shorter passages, such as "O, E" in a formula, are left as they are
BETWEEN = re.compile(r"^[\s\d.,;:!?«»\"“”„()\[\]—–\-…/*'’]*$")  # what may stand between the words of a passage


def main_script(lang):
    """"cyrl" or "latn" for a book's language code, or None when the book has no known language."""
    code = (lang or "").split("-")[0].lower()
    if not code:
        return None
    return "cyrl" if code in CYRILLIC_LANGS else "latn"


def latin_language(words):
    """The language of a passage of Latin letters, or None when it is not clear."""
    lower = [w.lower().replace("’", "'") for w in words]
    scores = {code: sum(1 for w in lower if w in common) for code, common in COMMON.items()}
    letters = set("".join(lower))
    for code, own in LETTERS.items():
        if letters & own:
            scores[code] += 1
    best = max(scores, key=scores.get)
    ranked = sorted(scores.values(), reverse=True)
    if ranked[0] == 0 or ranked[0] == ranked[1]:
        return None
    return best


def book_language(text):
    """The language of a whole book or page in Latin letters that does not name it."""
    words = WORD.findall(text)
    lower = [w.lower().replace("’", "'") for w in words]
    every = {**COMMON, **MORE}
    shares = {code: sum(1 for w in lower if w in common) for code, common in every.items()}
    best = max(shares, key=shares.get)
    letters = len(re.findall(r"[^\W\d_]", text))
    for code, own in SCRIPTS:
        if len(own.findall(text)) > 0.2 * letters:
            for other, more in ARABIC_LETTERS if code == "ar" else ():  # letters that Arabic itself does not have
                if len(more.findall(text)) > 0.01 * letters:
                    return other
            return code
    if best in MORE and shares[best] >= 20 and len(MORE[best].intersection(lower)) >= 6 and \
            shares[best] > 1.15 * max(shares[code] for code in COMMON):
        return best
    code = latin_language(words)
    # A page of a handbook can repeat a sign such as "e", which is a word in Italian.
    return code if code and len(COMMON[code].intersection(w.lower() for w in words)) >= 4 else "en"


def cyrillic_language(words):
    letters = set("".join(words).lower())
    if letters & set("іїєґ"):
        return "uk"
    if "ў" in letters:
        return "be"
    return "ru"


def passages(text, book_lang):
    """The parts of text in another language than the book's: a list of (start, end, language code)."""
    script = main_script(book_lang)
    if not script or not text or not (HAS_LATIN if script == "cyrl" else HAS_CYRILLIC).search(text):
        return []
    found = []
    words = [(m.start(), m.end(), m.group()) for m in WORD.finditer(text)]
    group = []

    def close():
        if len(group) >= 2 and sum(len(w) for _, _, w in group) >= MIN_LETTERS:
            names = [w for _, _, w in group]
            code = latin_language(names) if script == "cyrl" else cyrillic_language(names)
            if code and code != (book_lang or "").split("-")[0].lower():
                found.append((group[0][0], group[-1][1], code))
        group.clear()

    foreign = LATIN if script == "cyrl" else CYRILLIC
    for start, end, word in words:
        if foreign.match(word):
            if group and not BETWEEN.match(text[group[-1][1]:start]):
                close()
            group.append((start, end, word))
        elif not word.isdigit():
            close()
    close()
    return found
