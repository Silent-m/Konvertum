"""Encodings of the text files the program reads: the encoding a user can choose in the settings, and
a count of the characters that could not be read, so that a damaged letter is never silently lost."""
import codecs
import contextvars
import re
import unicodedata

# The choices offered in the settings: "" lets the program find the encoding itself.
INPUT_ENCODINGS = ("", "utf-8", "utf-16-le", "utf-16-be", "windows-1251", "koi8-r", "koi8-u", "cp866",
                   "iso-8859-5", "mac-cyrillic", "windows-1252", "cp850", "windows-1250", "iso-8859-2", "cp852",
                   "windows-1257", "windows-1253", "windows-1254", "windows-1255", "iso-8859-8", "windows-1256",
                   "windows-1258", "shift-jis", "euc-jp", "gb18030", "big5", "euc-kr")
# The form of an encoding that Windows writes, with more signs than the one Python knows by the usual name.
CODECS = {"shift-jis": "cp932", "euc-jp": "euc_jp", "big5": "cp950", "euc-kr": "cp949"}
NAMES = {  # by the name Python gives the encoding
    "utf-8": "UTF-8", "utf-8-sig": "UTF-8", "utf-16": "UTF-16", "utf-16-le": "UTF-16 LE", "utf-16-be": "UTF-16 BE",
    "cp1250": "Windows-1250", "cp1251": "Windows-1251", "cp1252": "Windows-1252", "cp1253": "Windows-1253",
    "cp1254": "Windows-1254", "cp1255": "Windows-1255", "cp1256": "Windows-1256",
    "cp1257": "Windows-1257", "cp1258": "Windows-1258",
    "cp850": "DOS 850", "cp852": "DOS 852", "cp866": "DOS 866", "iso8859-2": "ISO 8859-2", "iso8859-5": "ISO 8859-5",
    "iso8859-8": "ISO 8859-8",
    "koi8-r": "KOI8-R", "koi8-u": "KOI8-U", "mac-cyrillic": "Mac Cyrillic",
    "cp932": "Shift JIS", "shift_jis": "Shift JIS", "euc_jp": "EUC-JP", "gb18030": "GB18030",
    "big5": "Big5", "cp950": "Big5", "cp949": "EUC-KR", "euc_kr": "EUC-KR",
}

# The encoding chosen for the conversion that runs now (set by convert_file and plan_batch); "" if none.
CHOSEN = contextvars.ContextVar("chosen_encoding", default="")


def name(codec):
    """The usual name of an encoding, as people know it: "Windows-1251", "UTF-8"."""
    try:
        return NAMES.get(codecs.lookup(codec).name, codec.upper())
    except (LookupError, ValueError):
        return codec.upper()


def check(codec):
    """codec if it is one of the choices; raises ValueError otherwise."""
    if codec not in INPUT_ENCODINGS:
        raise ValueError("input encoding must be one of " + ", ".join(c or '"" (automatic)' for c in INPUT_ENCODINGS))
    return codec


def chosen():
    return CHOSEN.get()


class using:
    """with using(codec): ... reads text files in codec ("" = find it automatically)."""

    def __init__(self, codec):
        codec = check(codec or "")
        self.codec = CODECS.get(codec, codec)

    def __enter__(self):
        self.token = CHOSEN.set(self.codec)
        return self

    def __exit__(self, *exc):
        CHOSEN.reset(self.token)


# Letters and signs that real UTF-8 text is made of. A few letters of another encoding can by chance also
# be valid UTF-8 ("Сё" in Windows-1251), but they then stand for rare signs such as U+0478 or U+07FB.
# Signs beyond U+FFFF take four bytes in a row that a one-byte encoding very seldom gives.
USUAL_RANGES = ((0x00A0, 0x024F), (0x0300, 0x036F), (0x0370, 0x03FF), (0x0400, 0x045F), (0x0490, 0x04FF),
                (0x2000, 0x20CF), (0x2100, 0x218F), (0x2190, 0x23FF), (0x2460, 0x27BF), (0x3000, 0x9FFF),
                (0xAC00, 0xD7AF), (0xFB00, 0xFB4F), (0xFE30, 0xFE4F), (0xFF00, 0xFFFF), (0x10000, 0x10FFFF))
WORDS = re.compile("[\u05b0-\u05ea\u0620-\u06d5]{3,}")  # Hebrew and Arabic; other encodings give a few such signs at most
MANY = 20  # so many letters beyond ASCII leave no doubt about valid UTF-8


def looks_like_utf8(text):
    """True if text, valid UTF-8, also reads like UTF-8 text: it has many letters beyond ASCII, or the few it
    has are usual ones. False for a few bytes of a one-byte encoding that only happen to be valid UTF-8."""
    rare = 0
    usual = 0
    for ch in WORDS.sub("\u00a0", text):
        code = ord(ch)
        if code < 0x80:
            continue
        if any(low <= code <= high for low, high in USUAL_RANGES):
            usual += 1
        else:
            rare += 1
        if usual + rare >= MANY:
            return True
    return not rare


# Encodings that no book uses but that a file could name to do harm: decoding punycode takes time that grows
# with the square of the text, and the others write "<" in ways that would hide the number of tags.
NOT_FOR_BOOKS = {"punycode", "idna", "utf-7", "unicode-escape", "raw-unicode-escape", "undefined"}


def is_for_books(name):
    """True if name is an encoding of text that a file may ask for."""
    try:
        info = codecs.lookup(name)
    except (LookupError, ValueError):
        return False
    return info.name.replace("_", "-") not in NOT_FOR_BOOKS


def decode(raw, codec):
    """(text, number of characters that could not be read and became the sign U+FFFD)."""
    text = raw.decode(codec, errors="replace")
    count = text.count("\ufffd")
    if count:  # the sign may also be in the file itself, written there on purpose
        plain = {"utf-8-sig": "utf-8", "utf-16": "utf-16-be" if raw.startswith(b"\xfe\xff") else "utf-16-le"}
        try:
            count -= raw.count("\ufffd".encode(plain.get(codecs.lookup(codec).name, codec)))
        except (UnicodeError, LookupError):
            pass
    if codec.lower() in ("windows-1258", "cp1258"):  # Vietnamese: a letter and its tone mark are written apart there
        text = unicodedata.normalize("NFC", text)
    return text, max(count, 0)


def replaced_note(count, codec=None):
    """The report line for count characters that could not be read."""
    if not count:
        return []
    where = f" as {name(codec)}" if codec else ""
    return [f"{count} character(s) could not be read{where} and were replaced with the sign \ufffd."]
