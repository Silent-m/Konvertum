"""Encodings of the text files the program reads: the encoding a user can choose in the settings, and
a count of the characters that could not be read, so that a damaged letter is never silently lost."""
import codecs
import contextvars

# The choices offered in the settings: "" lets the program find the encoding itself.
INPUT_ENCODINGS = ("", "utf-8", "utf-16-le", "utf-16-be", "windows-1251", "koi8-r", "koi8-u", "cp866",
                   "iso-8859-5", "mac-cyrillic", "windows-1252", "windows-1250")
NAMES = {
    "utf-8": "UTF-8", "utf-8-sig": "UTF-8", "utf-16": "UTF-16", "utf-16-le": "UTF-16 LE", "utf-16-be": "UTF-16 BE",
    "windows-1251": "Windows-1251", "cp1251": "Windows-1251", "koi8-r": "KOI8-R", "koi8_r": "KOI8-R",
    "koi8-u": "KOI8-U", "cp866": "DOS 866", "iso-8859-5": "ISO 8859-5", "mac-cyrillic": "Mac Cyrillic",
    "windows-1252": "Windows-1252", "cp1252": "Windows-1252", "windows-1250": "Windows-1250", "cp850": "DOS 850",
}

# The encoding chosen for the conversion that runs now (set by convert_file and plan_batch); "" if none.
CHOSEN = contextvars.ContextVar("chosen_encoding", default="")


def name(codec):
    """The usual name of an encoding, as people know it: "Windows-1251", "UTF-8"."""
    return NAMES.get(codec.lower(), codec.upper())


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
        self.codec = check(codec or "")

    def __enter__(self):
        self.token = CHOSEN.set(self.codec)
        return self

    def __exit__(self, *exc):
        CHOSEN.reset(self.token)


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
    return text, max(count, 0)


def replaced_note(count, codec=None):
    """The report line for count characters that could not be read."""
    if not count:
        return []
    where = f" as {name(codec)}" if codec else ""
    return [f"{count} character(s) could not be read{where} and were replaced with the sign \ufffd."]
