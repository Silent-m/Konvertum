"""What the user types in the boxes for the input and the output file, made into a usable path. It can also be pasted:
Windows copies a path with quotation marks around it, or with an invisible sign before it."""
import re
import sys
from pathlib import Path

from fb2_to_docx import ALL_FORMATS, FILE_KINDS, RESERVED_NAMES, default_output, ending, format_of, with_format

INVISIBLE = "\u200b\u200e\u200f\u202a\u202b\u202c\u202d\u202e\u2060\u2066\u2067\u2068\u2069\ufeff"
CONTROL = re.compile("[\x00-\x1f\x7f\ud800-\udfff]")
NOT_IN_NAMES = re.compile(r'[<>:"|?*]')  # in Windows
LONGEST_NAME = 255  # letters of one file or folder name
KNOWN_ENDINGS = tuple(suffix for kind in FILE_KINDS.values() for suffix in kind)


def path_text(text):
    """The path in what was typed or pasted, without the quotation marks and invisible signs around it."""
    around = " \t\r\n\xa0" + INVISIBLE
    text = text.strip(around)
    if len(text) > 1 and text[0] == text[-1] == '"':
        text = text[1:-1].strip(around)
    return CONTROL.sub("", text)


def is_folder(path):
    """Path.is_dir, also for a path that the system refuses to look at."""
    try:
        return Path(path).is_dir()
    except (OSError, ValueError):
        return False


def is_there(path):
    try:
        return Path(path).exists()
    except (OSError, ValueError):
        return False


def fault(path, windows=sys.platform == "win32"):
    """What makes a path unusable, as (what, name, sign), or None: "sign" (a sign that Windows does not allow in names),
    "name" (a name that it keeps for itself) or "long"."""
    for name in path.parts[1:] if path.anchor else path.parts:
        if len(name) > LONGEST_NAME or not windows and len(name.encode("utf-8", "replace")) > LONGEST_NAME:
            return "long", name, ""
        wrong = NOT_IN_NAMES.search(name) if windows else None
        if wrong:
            return "sign", name, wrong.group()
        if windows and RESERVED_NAMES.match(name):
            return "name", name, ""
    return None


def beside(path, folder):
    """A path typed without its folder is meant to be in folder, not where the program happens to have been started."""
    return path if path.is_absolute() else Path(folder) / path


def output_file(text, src, fmt):
    """The result for src when text was typed as its name: in a folder that was typed, with the ending of fmt if
    none was typed."""
    text = path_text(text)
    path = beside(Path(text), src.parent)
    if text.endswith(("/", "\\")) or is_folder(path) or not path.name:  # no name: a drive or a shared folder that is not there
        return path / default_output(src, fmt).name
    return with_ending(path, fmt)


def with_ending(path, fmt):
    """path with the ending of fmt added if it has none. "Vol. 2" has none; a name that ends like another kind of file
    is left alone, and the conversion says what is wrong."""
    if path.suffix.lower() == ".kepub":
        return with_format(path, "kepub")
    if format_of(path) in ALL_FORMATS or path.suffix.lower() in KNOWN_ENDINGS:
        return path
    return path.with_name(path.name + ending(fmt))


def other_format(text, fmt):
    """The text in the box for the output file after another format was chosen. A folder stays as it is."""
    path = Path(path_text(text))
    if not path.name or text.rstrip().endswith(("/", "\\")) or is_folder(path):
        return text
    known = format_of(path) in ALL_FORMATS or path.suffix.lower() in (*KNOWN_ENDINGS, ".kepub")
    return str(with_format(path, fmt) if known else with_ending(path, fmt))
