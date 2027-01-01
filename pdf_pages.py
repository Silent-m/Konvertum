"""The pages of a PDF file that are to be converted, as the user types them: "5-20" or "1, 3, 10-15"."""
import contextvars
import re

ALL = ("", "all")
MAX_LENGTH = 300  # letters of the text
CHOSEN = contextvars.ContextVar("pdf_pages", default="")  # for the conversion that runs now


class using:
    """with using("5-20"): ... reads only these pages of a PDF file."""

    def __init__(self, text):
        self.text = text

    def __enter__(self):
        self.token = CHOSEN.set(self.text)
        return self

    def __exit__(self, *exc):
        CHOSEN.reset(self.token)


def ranges(text):
    """[(first, last)] of the pages in text, counted from 1; last is None for "20-", up to the end; [] for all pages.
    ValueError, with a message for the user, if the text cannot be understood."""
    text = text.strip()
    if text.lower() in ALL:
        return []
    found = []
    for part in re.split("[,;]", text[:MAX_LENGTH + 1]):
        part = part.strip()
        m = re.fullmatch(r"([0-9]{1,9})(?:\s*([-–—])\s*([0-9]{1,9})?)?", part)
        if not m or len(text) > MAX_LENGTH:
            raise ValueError(f'These pages cannot be understood: "{part if len(part) <= 40 else part[:39] + "…"}". '
                             f'Type them like this: 5-20 or 1, 3, 10-15.')
        first = int(m[1])
        last = int(m[3]) if m[3] else None if m[2] else first
        if first == 0 or last == 0:
            raise ValueError("There is no page 0: the first page of the file is page 1.")
        if last is not None and last < first:
            raise ValueError(f"The pages {first}-{last} are in the wrong order. Did you mean {last}-{first}?")
        found.append((first, last))
    return found


def shown(pages):
    """Page numbers as a short text: "3, 7-9"."""
    runs = []
    for page in pages:
        if runs and page == runs[-1][1] + 1:
            runs[-1][1] = page
        else:
            runs.append([page, page])
    words = [str(a) if a == b else f"{a}-{b}" for a, b in runs]
    return ", ".join(words[:10]) + (" …" if len(words) > 10 else "")


def chosen(text, count, name):
    """The numbers of the pages in text, in the order of the file name, which has so many; None for all of them."""
    found, missing = set(), []
    for first, last in ranges(text):
        found.update(range(first, min(count, last or count) + 1))
        if max(first, last or 0) > count:
            missing.append((max(first, count + 1), last or first))
    if missing:
        words = ", ".join(dict.fromkeys(str(a) if a == b else f"{a}-{b}" for a, b in sorted(missing)))
        raise ValueError(f"{name} has {count} page(s). It has no page(s) {words}.")
    return sorted(found) if found and len(found) < count else None


def keep(doc, pages):
    """Take all pages but these out of the opened PDF file doc (the file on the disk stays as it is). Bookmarks and links that
    lead to the others then lead nowhere."""
    wanted, kept = set(pages), 0
    for number in range(1, len(doc) + 1):  # from the first page on: taking out a page near the start of a long file is fast
        if number in wanted:
            kept += 1
        else:
            del doc[kept]
