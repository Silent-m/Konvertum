#!/usr/bin/env python3
"""Convert FB2 (FictionBook 2) books to EPUB, Kobo, Kindle, DOCX, ODT, RTF, PDF, TXT, HTML or Markdown,
and the other way round: FB3 books, EPUB books, Kindle books (.mobi, .prc, .azw, .azw3), comic books (.cbz),
Word, ODT, RTF, PDF, plain text (.txt), web page (.html) and Markdown (.md) files to FB2, or through FB2 to any
of the other formats.

EPUB, RTF and PDF files are made by this program itself; LibreOffice can be chosen to make them instead.

Usage:
    python fb2_to_docx.py book.fb2 [output.docx|output.rtf|output.pdf|output.epub|output.txt|output.html|output.md]
    python fb2_to_docx.py -f pdf book.fb2
    python fb2_to_docx.py book.docx [output.fb2|output.pdf|output.epub|...]
    python fb2_to_docx.py book.txt [output.fb2|output.docx|output.epub|...]
    python fb2_to_docx.py book.epub [output.fb2|output.docx|output.rtf|output.pdf|output.txt|output.html|output.md]
    python fb2_to_docx.py book.mobi [output.fb2|output.epub|output.docx|output.rtf|output.pdf|output.txt|...]
    python fb2_to_docx.py books/ -o converted --names "{last} {first}\\{title}"
"""
import argparse
import base64
import bisect
import collections
import contextvars
import copy
import dataclasses
import functools
import hashlib
import html
import io
import itertools
import os
import re
import shutil
import signal
import stat
import string
import subprocess
import sys
import tempfile
import time
import zipfile
import zlib
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from docx.blkcntnr import BlockItemContainer
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.image.image import Image as WordImage
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.oxml.shape import CT_Inline
from docx.oxml.table import CT_Tbl
from docx.parts.story import StoryPart
from docx.shape import InlineShape
from docx.shared import Cm, Emu, Inches, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

import book_extras as extras
import docx_extras
import fb2_bidi
import fb2_cancel
import office_math
from fb2_update import outside_environment
import fb2_changes
import fb2_encoding
from fb2_cancel import Cancelled  # noqa: F401 (the window takes it from here)
import fb2_lang
import fb2_pictures
import fb2_replace
import fb2_rules
import pdf_pages
from fb2_lang import LONG_CODES, XML_LANG, passages
from zip_limits import RepeatedPictures, TooManyElements, check_elements, check_tree, open_zip

__version__ = "1.1.1"
__date__ = "2027-01-01"  # the release date of this version, shown in the About window and by --version
MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
          "November", "December")


def release_date(months=MONTHS):
    """The release date in words, such as "19 December 2026"."""
    year, month, day = (int(part) for part in __date__.split("-"))
    return f"{day} {months[month - 1]} {year}"
# In the order in which they are shown everywhere: e-books, documents, simple text.
FORMATS = ("epub", "kepub", "azw3", "docx", "odt", "rtf", "pdf", "txt", "html", "md")
WORD_SUFFIXES = (".docx", ".docm", ".dotx", ".dotm")  # .docm and .dotm: with macros, which are left out; .dotx: a template
# What an EPUB book can become: an FB2 book (the first choice) or the formats an FB2 book can become.
EPUB_FORMATS = ("fb2", "kepub", "azw3", "docx", "odt", "rtf", "pdf", "txt", "html", "md")
KINDLE_FORMATS = ("fb2", "epub", "kepub", "docx", "odt", "rtf", "pdf", "txt", "html", "md")  # what a Kindle book can become
KINDLE_SUFFIXES = (".mobi", ".prc", ".azw", ".azw3")
ALL_FORMATS = ("fb2",) + FORMATS  # every format the program writes
# The format chosen when the one wanted cannot be had: the first of these that can.
USUAL_FORMATS = ("docx", "odt", "rtf", "pdf", "epub", "kepub", "azw3", "txt", "html", "md")
KOBO_ENDING = ".kepub.epub"  # of the name of a Kobo book: with .epub alone a Kobo takes it for an ordinary EPUB book
# Other files that are read into an FB2 book: web pages, Markdown, plain text and RTF.
DOCUMENT_KINDS = {".html": "html", ".htm": "html", ".xhtml": "html", ".md": "md", ".markdown": "md",
                  ".txt": "txt", ".rtf": "rtf", ".cbz": "cbz", ".odt": "odt", ".fodt": "odt", ".pdf": "pdf",
                  ".doc": "doc", ".dot": "doc", ".fb3": "fb3"}
DOCUMENT_NAMES = {"fb3": "FB3 book", "cbz": "comic book", "html": "web page", "md": "Markdown file", "txt": "text file",
                  "rtf": "RTF file", "odt": "ODT file", "doc": "old Word document", "pdf": "PDF file", "word": "Word file", "epub": "EPUB book", "kindle": "Kindle book"}
TEXT_ENCODINGS = ("utf-8", "utf-8-bom", "windows-1251", "koi8-r", "utf-16")  # for .txt output
TEXT_LOOKS = ("documents", "all", "never")  # the files whose colours, fonts and text sizes are kept
WORD_PROCESSOR_KINDS = ("word", "doc", "odt", "rtf")  # the "documents" of TEXT_LOOKS, as kind_of() names them
EPUB_MAKERS = ("libreoffice", "builtin")
EPUB_SPACINGS = ("standard", "1.5", "double", "reader")  # line spacing of the program's own EPUB
PDF_MAKERS = ("libreoffice", "builtin")
RTF_MAKERS = ("libreoffice", "builtin")
FEWEST_PIXELS, MOST_PIXELS = 300, 10_000  # of the longer side that larger pictures can be reduced to
PAPER_SIZES = {  # width and height in cm
    "a4": (21, 29.7),
    "a5": (14.8, 21),
    "b5": (17.6, 25),
    "letter": (21.59, 27.94),
}
PAGE_WIDTH, PAGE_HEIGHT, MARGIN = Cm(21), Cm(29.7), Cm(2)  # A4, the default
MAX_IMAGE_WIDTH = PAGE_WIDTH - 2 * MARGIN
MAX_IMAGE_HEIGHT = int((PAGE_HEIGHT - 2 * MARGIN) * 0.9)  # leave room for the paragraph's spacing
MAX_SPAN = 63  # Word tables have at most 63 columns
MAX_COLUMNS = 63
DEFAULT_FONT_SIZE = 11  # points; the size of body text in Word's default template
THUMBNAIL_SIZE = 256  # pixels, the longer side of the cover picture Windows Explorer shows
MAX_FB2_SIZE = 512 * 1024 * 1024  # unpacked size limit for zipped input (zip bomb guard)
INLINE_TAGS = {
    "strong": "bold",
    "emphasis": "italic",
    "strikethrough": "strike",
    "sup": "superscript",
    "sub": "subscript",
    "code": "code",
}
# FB2 <lang> holds a bare language code; Word wants a language-region tag.
LANG_TAGS = {
    "ru": "ru-RU", "uk": "uk-UA", "be": "be-BY", "en": "en-US", "de": "de-DE", "fr": "fr-FR",
    "es": "es-ES", "it": "it-IT", "pl": "pl-PL", "bg": "bg-BG", "cs": "cs-CZ", "kk": "kk-KZ",
    "pt": "pt-PT", "nl": "nl-NL", "fi": "fi-FI", "sv": "sv-SE", "lv": "lv-LV", "lt": "lt-LT",
    "et": "et-EE", "he": "he-IL", "ar": "ar-SA", "fa": "fa-IR", "ur": "ur-PK", "ja": "ja-JP", "zh": "zh-CN",
    "hu": "hu-HU", "da": "da-DK", "no": "nb-NO", "nb": "nb-NO", "nn": "nn-NO", "el": "el-GR", "ro": "ro-RO", "ko": "ko-KR",
}
FOOTNOTES_XML = (
    f"<w:footnotes {nsdecls('w')}>"
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
    'w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" '
    'w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    "</w:footnotes>"
)
FOOTNOTE_STYLES_XML = (
    f'<w:style {nsdecls("w")} w:type="paragraph" w:styleId="FootnoteText">'
    '<w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/>'
    '<w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>',
    f'<w:style {nsdecls("w")} w:type="character" w:styleId="FootnoteReference">'
    '<w:name w:val="footnote reference"/><w:basedOn w:val="DefaultParagraphFont"/>'
    '<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>',
)
NOTE_KINDS = {  # kind of notes: (type of the part, its relation to the text)
    "footnote": (CT.WML_FOOTNOTES, RT.FOOTNOTES), "endnote": (CT.WML_ENDNOTES, RT.ENDNOTES)}
TOC_LABELS = {"ru": "Содержание", "uk": "Зміст", "be": "Змест", "fr": "Table des matières", "de": "Inhalt",
              "es": "Índice", "it": "Indice", "pl": "Spis treści",
              "he": "תוכן העניינים", "ar": "المحتويات", "fa": "فهرست مطالب", "ur": "فہرست"}
NOTE_HEADINGS = {"ru": "Примечания", "uk": "Примітки", "be": "Заўвагі", "fr": "Notes", "de": "Anmerkungen", "es": "Notas",
                 "it": "Note", "pl": "Przypisy", "he": "הערות", "ar": "الهوامش", "fa": "یادداشت‌ها", "ur": "حواشی"}
INFO_LABELS = {  # the book information page, in the book's own language
    "en": {"series": "Series", "book": "book", "translator": "Translated by", "publisher": "Published by"},
    "ru": {"series": "Серия", "book": "книга", "translator": "Перевод", "publisher": "Издание"},
    "uk": {"series": "Серія", "book": "книга", "translator": "Переклад", "publisher": "Видання"},
    "be": {"series": "Серыя", "book": "кніга", "translator": "Пераклад", "publisher": "Выданне"},
    "fr": {"series": "Série", "book": "tome", "translator": "Traduit par", "publisher": "Éditeur"},
    "de": {"series": "Reihe", "book": "Band", "translator": "Übersetzt von", "publisher": "Verlag"},
    "es": {"series": "Serie", "book": "libro", "translator": "Traducción de", "publisher": "Editorial"},
    "it": {"series": "Serie", "book": "libro", "translator": "Traduzione di", "publisher": "Editore"},
    "pl": {"series": "Seria", "book": "tom", "translator": "Przekład", "publisher": "Wydawca"},
}
TOC_LEVELS = 3  # heading levels listed in the table of contents by default
ALL_LEVELS = 9  # "all": Word headings go down to level 9
LINK_COLOR = RGBColor(0x05, 0x63, 0xC1)  # Word's usual hyperlink blue
# The only kinds of link that are made clickable in every format: web pages, file servers, e-mail
# and phone numbers. Others (javascript:, file:, data: and so on) stay plain text.
WEB_LINK = re.compile(r"^(https?://|ftp://|mailto:|tel:)", re.I)
URL_UNSAFE = re.compile(r'[\x00-\x20"<>\\^`{|}\x7f]')
LIBREOFFICE_URL = "https://www.libreoffice.org/download/"
CODE_FONT = "Courier New"  # of program code in a Word document
BROKEN_LINE = re.compile(r"(?<![ \t])[ \t]*[\r\n][ \t\r\n]*")
WHITESPACE = re.compile(r"[ \t\r\n]+")  # not \s, which would also swallow non-breaking spaces


def local(tag):
    """Strip the XML namespace from a tag name."""
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def get_href_raw(el):
    """The link target of el as written, with its "#"."""
    for key, value in el.attrib.items():
        if local(key) == "href":
            return value
    return None


def get_href(el):
    for key, value in el.attrib.items():
        if local(key) == "href":
            return value.lstrip("#")
    return None


def web_address(href):
    """The address of a web link that may be made clickable, or None. Spaces, quotes and the like
    are written as %XX, so the address cannot break out of the file's markup."""
    href = (href or "").strip()
    if not WEB_LINK.match(href) or len(href) > 2048:
        return None
    return URL_UNSAFE.sub(lambda m: "%%%02X" % ord(m.group()), href)


def clean(text):
    return WHITESPACE.sub(" ", text)


def hard_spaces(text):
    """Program code for where several spaces in a row would become one: only the last of them can break the line, and
    none at the start."""
    text = re.sub(" +(?= )", lambda m: "\xa0" * len(m.group()), extras.clean_code(text))
    return "\xa0" + text[1:] if text.startswith(" ") else text


def shown_text(text):
    """clean(text) for a result that shows ordinary spaces in a row, which stay if the user wants to keep all spaces."""
    if fb2_rules.now().all_spaces:
        return BROKEN_LINE.sub(" ", text).replace("\t", " ")
    return clean(text)


def plain_text(el):
    return clean("".join(el.itertext())).strip(" ")


NOTE_MARK = re.compile(r"\s*[\[({]?\s*(?:(?:note|footnote|fn|прим|примечание|сноска|сн)(?![^\W\d_])\.?\s*)?"
                       r"(?:\d{1,4}(?:[.-]\d{1,3})?|[*†‡§]+|[¹²³⁰⁴-⁹]+|\w|[ivxlc]{1,6})?\s*[\])}]?\.?\s*$", re.I)


MARK_PLACE = re.compile(r"\[\0\]|\(\0\)|\0")  # where title_text left out a mark, with brackets that hold only it


def is_mark(link):
    """True if the text of a link to a note is only its mark, such as [1] or *, which a footnote number replaces.
    Words that lead to a note stay in the text."""
    return NOTE_MARK.match("".join(link.itertext())) is not None


def title_text(title):
    """The text of a title in one line, without the marks of its notes: for tables of contents."""
    def text(el):
        if local(el.tag) == "a" and el.get("type") == "note" and is_mark(el):
            return "\0"
        return (el.text or "") + "".join(text(c) + (c.tail or "") for c in el)
    lines = [p for p in title if local(p.tag) == "p"]
    return " ".join(t for t in (clean(MARK_PLACE.sub("", text(p))).strip(" ") for p in lines) if t) or \
        " ".join(plain_text(p) for p in lines)


def find(el, *path):
    """Find a descendant by local tag names, ignoring namespaces."""
    for name in path:
        if el is None:
            return None
        el = next((c for c in el if local(c.tag) == name), None)
    return el


def own_lang(el):
    """The language that the book marks on el (xml:lang), as a bare code such as "fr", or None."""
    code = el.get(XML_LANG) if hasattr(el, "get") else None
    code = (code or "").strip().split("-")[0].split("_")[0].lower()
    return code if re.fullmatch(r"[a-z]{2,3}", code) else None


def word_lang(code):
    """Word language tag for an FB2 <lang> value, or None."""
    code = (code or "").strip().replace("_", "-")
    if not code:
        return None
    return LANG_TAGS.get(code.lower(), code)


def as_endnotes(xml):
    """The XML for footnotes as that for endnotes."""
    return xml.replace("footnote", "endnote").replace("Footnote", "Endnote")


def is_code(run):
    """Whether the run is program code, as put_run makes it."""
    fonts = run.find(f"{qn('w:rPr')}/{qn('w:rFonts')}")
    return fonts is not None and fonts.get(qn("w:ascii")) == CODE_FONT


def footnote_mark_run(mark, own=""):
    """A run holding a reference to a note (mark="footnoteReference" or "endnoteReference") or the note's own number
    (mark="footnoteRef" or "endnoteRef"). own: the mark typed by hand that it has instead."""
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rstyle = OxmlElement("w:rStyle")
    rstyle.set(qn("w:val"), "EndnoteReference" if mark.startswith("endnote") else "FootnoteReference")
    rpr.append(rstyle)
    run.append(rpr)
    if not own or mark.endswith("Reference"):
        run.append(OxmlElement(f"w:{mark}"))
    if own:
        if mark.endswith("Reference"):
            run[-1].set(qn("w:customMarkFollows"), "1")
        run.append(OxmlElement("w:t"))
        run[-1].text = own
    return run


class NotesPart(StoryPart):
    """The footnotes or endnotes of a Word document, which can hold pictures."""
    last_id = 0
    last_note = 0

    @property
    def next_id(self):
        self.last_id += 1
        return self.last_id


NOTE_BOOKMARKS = 900_000_000  # the numbers of the bookmarks round the marks of notes begin after this one


MAX_IMAGE_PIXELS = 40_000_000  # Pillow refuses pictures over twice this (decompression bombs)


# The picture kinds that books use. Pillow knows many more (EPS, WMF and others); some of them hand the
# data to other programs (EPS to Ghostscript), so a book's picture is never opened as one of those.
PICTURE_KINDS = ("JPEG", "MPO", "PNG", "GIF", "BMP", "DIB", "WEBP", "TIFF", "ICO")


def open_image(data):
    from PIL import Image
    from PIL import (BmpImagePlugin, GifImagePlugin, IcoImagePlugin, JpegImagePlugin,  # noqa: F401
                     MpoImagePlugin, PngImagePlugin, TiffImagePlugin, WebPImagePlugin)
    Image.MAX_IMAGE_PIXELS = MAX_IMAGE_PIXELS
    return Image.open(io.BytesIO(data), formats=[k for k in PICTURE_KINDS if k in Image.OPEN])


def tidy_pictures(root):
    """Prepare the pictures of the book root before it is written: the code of a picture that lacks its
    closing "=" signs gets them (readers show such pictures), a photo with a note "turn me" (as
    phones save them) is turned, so that it stands upright in every format, and a picture that the book
    holds several times is kept only once."""
    for el in root.iter():
        if local(el.tag) != "binary" or not el.text:
            continue
        fb2_cancel.check()
        text = "".join(el.text.split())
        if len(text) % 4 in (2, 3):
            el.text = text = text + "=" * (-len(text) % 4)
        if not text.startswith("/9j/"):  # JPEG pictures only
            continue
        try:
            data = base64.b64decode(text)
            upright = turned_upright(data)
        except Exception:  # a damaged picture is reported when it is used
            continue
        if upright is not None:
            el.text = base64.b64encode(upright).decode("ascii")
            el.set("content-type", "image/jpeg")
    join_copies(root)


def join_copies(root):
    """Keep a picture that the book holds under several names only once."""
    binaries = [el for el in root if local(el.tag) == "binary" and el.get("id") and el.text]
    names = collections.Counter(el.get("id") for el in binaries)
    first, same = {}, {}  # {digest of a picture: its name}, {name of a copy: name of the first one}
    for el in binaries:
        name = el.get("id")
        if names[name] > 1:
            continue  # which of the two is shown is not decided here
        digest = hashlib.sha256("".join(el.text.split()).encode("utf-8", "replace")).digest()
        if first.setdefault(digest, name) != name:
            same[name] = first[digest]
            root.remove(el)
    for el in root.iter() if same else ():
        if local(el.tag) == "image":
            for key, value in list(el.attrib.items()):
                if local(key) == "href" and value.lstrip("#") in same:
                    el.set(key, "#" + same[value.lstrip("#")])


def reduce_pictures(root, limit):
    """Give the very large pictures of the book root fewer pixels: limit is for the longer side. A picture that would
    not take clearly less space, or that cannot be read, stays as it is. A reduced one is as large on the page as before."""
    for el in root:
        if local(el.tag) != "binary" or not el.text:
            continue
        fb2_cancel.check()
        try:
            data = base64.b64decode(el.text)
            packed = fb2_pictures.reduced(data, limit, resolution(data))
        except Exception:  # a damaged picture is reported when it is used; Cancel (not an Exception) goes through
            continue
        if packed is not None:
            el.text = base64.b64encode(packed).decode("ascii")
            el.set("content-type", fb2_pictures.kind_of(packed))


def resolution(data):
    """The resolution that Word takes the picture to have: (dots per inch across, down)."""
    try:
        shown = WordImage.from_blob(data)
        return shown.horz_dpi, shown.vert_dpi
    except Exception:  # a kind of picture that Word does not know
        return 72, 72


def turned_upright(data):
    """The JPEG picture data turned as its note "turn me" (EXIF orientation) says, or None if it needs
    no turning."""
    try:
        from PIL import ImageOps
    except ImportError:
        return None
    with open_image(data) as image:
        if image.getexif().get(0x0112, 1) not in (2, 3, 4, 5, 6, 7, 8):
            return None
        turned = ImageOps.exif_transpose(image)
        out = io.BytesIO()
        extra = {"icc_profile": image.info["icc_profile"]} if image.info.get("icc_profile") else {}
        turned.save(out, "JPEG", quality=95, **extra)
        turned.close()
        return out.getvalue()


def loads_fully(data):
    """False if Pillow is installed and finds the picture damaged or cut off."""
    try:
        from PIL import Image
    except ImportError:
        return True
    try:
        with open_image(data) as image:
            image.load()
    except Image.UnidentifiedImageError:
        return True  # unknown to Pillow; let python-docx decide
    except Exception:
        return False
    return True


def too_many_pixels(data):
    """True if the picture's own header states more than twice MAX_IMAGE_PIXELS (80 million) pixels.
    Only the header is read, nothing is unpacked: this is for JPEG pictures, which are passed on to the
    result as they are (also when cut off), so that a result never carries a picture too large to show."""
    try:
        from PIL import Image
    except ImportError:
        return False
    try:
        with open_image(data):
            return False
    except Image.DecompressionBombError:
        return True
    except Exception:
        return False


TOO_MANY_PIXELS = "is far too large (more than 80 million pixels), so it was left out for safety."


def to_png_or_jpeg(data, dpi=None):
    """Re-encode a picture that Word cannot take: a photo as JPEG, anything else without loss as PNG.

    Returns (bytes, note) on success, where note describes a partial rescue or is None,
    and (None, problem) when the picture cannot be used.
    """
    fb2_cancel.check()  # pictures can take a while
    import drawing
    if drawing.kind_of(data):  # SVG, EMF or WMF
        try:
            return drawing.draw(data).data, None
        except drawing.DrawingError as exc:
            return None, str(exc)
    try:
        from PIL import Image, ImageFile
    except ImportError:
        return None, "is in a format that Word cannot show, so it was left out."
    note = None
    # Pillow's switch for cut-off pictures is shared by the whole program. It is switched on below only
    # for a moment; should Cancel ever have stopped a conversion inside that moment, it is set right here.
    ImageFile.LOAD_TRUNCATED_IMAGES = False
    images = []  # every picture object made here, closed at the end to free its memory at once
    try:
        image = open_image(data)
        images.append(image)
        try:
            image.load()
        except Image.DecompressionBombError:
            raise
        except OSError:  # cut off: keep what is there
            ImageFile.LOAD_TRUNCATED_IMAGES = True
            try:
                image = open_image(data)
                images.append(image)
                image.load()
            finally:
                ImageFile.LOAD_TRUNCATED_IMAGES = False
            note = "is cut off in the book file; the part that is there is shown."
        fb2_cancel.check()
        return fb2_pictures.pack(image, data, dpi), note
    except Image.DecompressionBombError:
        return None, TOO_MANY_PIXELS
    except Exception:  # Cancel (not an Exception) goes through
        return None, "is damaged or in an unknown format, so it was left out."
    finally:
        for image in images:
            image.close()


# Paragraph styles of the program's own, each looking exactly like the style it is based on. They mark
# what Word has no style for, so that a poem or a subtitle is known again when the file is read back.
BOOK_STYLES = {"Verse": "Normal", "Verse Quote": "Quote", "Poem Title": "Normal", "Text Author": "Normal",
               "Section Subtitle": "Normal"}


@dataclasses.dataclass
class Options:
    """Conversion settings."""
    footnotes: bool = True  # notes become Word footnotes; False keeps them as a section at the end
    notes: str = "document"  # where they stand in DOCX, ODT, RTF and PDF files: "document" (as the document has them; those of
    # e-books at the foot of the page), "page" (all at the foot of the page) or "end" (all at the end)
    headers: bool = True  # False leaves out headers, footers and page numbers
    comments: bool = True  # False leaves out the comments in the margin
    pdf_pages: str = ""  # the pages of a PDF file to convert, such as "5-20" or "1, 3, 10-15"; "" for all
    toc: bool = True  # False: no table of contents, whatever "contents" says
    # Table of contents before the first chapter: "auto" (an e-book with enough headings and a document that had one itself, see
    # extras.wants_contents), "always" (every file with headings) or "never".
    contents: str = "auto"
    toc_levels: int = TOC_LEVELS  # heading levels in the table of contents: 1 to 9 (9 = all)
    page_breaks: int = 0  # 0: never; N: start every heading of level 1 to N on a new page
    pictures: bool = True  # False leaves out every picture, the cover included
    title_page: bool = True  # False leaves out the cover and the title and authors at the start of an e-book
    blue_links: bool = False  # table of contents links in blue and underlined
    font: str = ""  # one font for all text; "" is that of the document (see text_look), or Calibri with headings in Cambria
    font_size: float = DEFAULT_FONT_SIZE  # body text in points; headings grow in proportion
    size_chosen: bool = False  # font_size is the user's choice even if it is the usual one: that of the document gives way
    margins: float = 2.0  # page margins in cm
    paper: str = "a4"  # a key of PAPER_SIZES
    margins_chosen: bool = False  # margins is the user's choice even if it is the usual one: those of the document give way
    paper_chosen: bool = False  # the same for paper
    document_page: bool = True  # the paper size and margins of a Word, RTF or ODT file, where it says them and none are chosen
    info_page: bool = False  # a page with the annotation, series, translator and publisher
    cover_thumbnail: bool = False  # the cover as the picture Windows Explorer shows for the file
    text_encoding: str = "utf-8"  # for .txt output: a name in TEXT_ENCODINGS
    epub_maker: str = "builtin"  # this program's own EPUB maker; "libreoffice" uses LibreOffice
    pdf_maker: str = "builtin"  # this program's own PDF maker; "libreoffice" uses LibreOffice
    epub_spacing: str = "standard"  # line spacing of the program's own EPUB: a name in EPUB_SPACINGS
    rtf_maker: str = "builtin"  # this program's own RTF maker; "libreoffice" uses LibreOffice
    input_encoding: str = ""  # encoding of text, Markdown, web page and FB2 files read; "" finds it itself
    deleted_text: bool = False  # keep text deleted with Track Changes in Word, RTF and ODT files, struck out
    text_look: str = "documents"  # whose colours, fonts and text sizes are kept: "documents" (Word, ODT, RTF and PDF files), "all"
    # (also web pages and e-books) or "never"; True and False, as in earlier versions, are "all" and "never"
    all_spaces: bool = False  # keep spaces in a row and at the start of a paragraph, except in web pages, e-books and PDF
    punctuation_spaces: str = "keep"  # "commas" or "all": take out spaces before punctuation (PUNCTUATION_SPACES)
    dashes: bool = False  # hyphens used as dashes ("word - word", "-- " at the start of dialogue) become dashes
    picture_limit: int = 0  # larger pictures are reduced to this many pixels: FEWEST_PIXELS to MOST_PIXELS; 0: never
    comic_pages: bool = False  # comic books as PDF: only the pictures, each on a page of its own size
    paragraphs: str = "auto"  # what begins a paragraph in a text file: a name in fb2_rules.PARAGRAPHS
    part_lines: tuple = ()  # beginnings of the lines that begin a part or a chapter in a text file, such as "Day 1", in
    chapter_lines: tuple = ()  # which a number stands for any number; without them they are found automatically
    language: str = ""  # the language of the book, such as "fr"; "" takes what the file says
    replacements: tuple = ()  # (find, replace with), made in the text in this order
    replace_ignore_case: bool = False
    replace_whole_words: bool = False
    replace_patterns: bool = False  # the texts to find are regular expressions

    def __post_init__(self):
        self.font = (self.font or "").strip()
        if len(self.font) > 64 or re.search(r"[\x00-\x1f<>&\"]", self.font):
            raise ValueError("font must be a plain font name")
        if not 6 <= self.font_size <= 72:
            raise ValueError("font_size must be 6 to 72 points")
        if isinstance(self.text_look, bool):
            self.text_look = "all" if self.text_look else "never"
        if self.text_look not in TEXT_LOOKS:
            raise ValueError("text_look must be one of " + ", ".join(TEXT_LOOKS))
        fb2_encoding.check(self.input_encoding)
        if self.notes not in extras.NOTE_PLACES:
            raise ValueError("notes must be one of " + ", ".join(extras.NOTE_PLACES))
        pdf_pages.ranges(self.pdf_pages)
        if self.punctuation_spaces not in PUNCTUATION_SPACES:
            raise ValueError("punctuation_spaces must be one of " + ", ".join(PUNCTUATION_SPACES))
        if self.text_encoding not in TEXT_ENCODINGS:
            raise ValueError("text_encoding must be one of " + ", ".join(TEXT_ENCODINGS))
        if self.epub_maker not in EPUB_MAKERS:
            raise ValueError("epub_maker must be one of " + ", ".join(EPUB_MAKERS))
        if self.epub_spacing not in EPUB_SPACINGS:
            raise ValueError("epub_spacing must be one of " + ", ".join(EPUB_SPACINGS))
        if self.pdf_maker not in PDF_MAKERS:
            raise ValueError("pdf_maker must be one of " + ", ".join(PDF_MAKERS))
        if self.rtf_maker not in RTF_MAKERS:
            raise ValueError("rtf_maker must be one of " + ", ".join(RTF_MAKERS))
        if self.picture_limit and not FEWEST_PIXELS <= self.picture_limit <= MOST_PIXELS:
            raise ValueError(f"picture_limit must be 0 or a number from {FEWEST_PIXELS} to {MOST_PIXELS}")
        if self.paragraphs not in fb2_rules.PARAGRAPHS:
            raise ValueError("paragraphs must be one of " + ", ".join(fb2_rules.PARAGRAPHS))
        if len(self.part_lines) + len(self.chapter_lines) > fb2_rules.MAX_MARKS or \
                any(not mark.strip() or len(mark) > fb2_rules.MARK_LENGTH for mark in (*self.part_lines, *self.chapter_lines)):
            raise ValueError(f"part_lines and chapter_lines may hold {fb2_rules.MAX_MARKS} beginnings of up to "
                             f"{fb2_rules.MARK_LENGTH} letters")
        if self.language and not fb2_rules.LANGUAGE.fullmatch(self.language):
            raise ValueError('language must be a code such as "fr" or "pt-BR"')
        if len(self.replacements) > fb2_replace.MAX_ROWS or any(
                not find.strip() or max(len(find), len(new)) > fb2_replace.MAX_LENGTH for find, new in self.replacements):
            raise ValueError(f"replacements may hold {fb2_replace.MAX_ROWS} pairs of texts of up to "
                             f"{fb2_replace.MAX_LENGTH} letters, and the text to find must not be empty")
        wrong = fb2_replace.wrong_row(self.rules())
        if wrong:
            raise ValueError(f"there is a mistake in the regular expression of replacement {wrong}")
        if self.paper not in PAPER_SIZES:
            raise ValueError("paper must be one of " + ", ".join(PAPER_SIZES))
        if not 0.5 <= self.margins <= min(PAPER_SIZES[self.paper]) / 4:
            raise ValueError("margins do not fit the paper")
        if self.contents not in ("auto", "always", "never"):
            raise ValueError("contents must be auto, always or never")
        if not 1 <= self.toc_levels <= ALL_LEVELS:
            raise ValueError(f"toc_levels must be 1 to {ALL_LEVELS}")
        if not 0 <= self.page_breaks <= ALL_LEVELS:
            raise ValueError(f"page_breaks must be 0 to {ALL_LEVELS}")

    def rules(self):
        """The rules set by hand for reading the files."""
        return fb2_rules.Rules(self.paragraphs, tuple(self.part_lines), tuple(self.chapter_lines), self.language,
                               tuple(map(tuple, self.replacements)), self.replace_ignore_case, self.replace_whole_words,
                               self.replace_patterns, self.all_spaces)


def people(info, tag):
    """The authors or translators in info, as dicts of first, middle, last and nickname."""
    found = []
    for a in (c for c in info if local(c.tag) == tag) if info is not None else ():
        parts = {local(n.tag): plain_text(n) for n in a}
        names = [parts.get(k, "") for k in ("first-name", "middle-name", "last-name")]
        if any(names) or parts.get("nickname"):
            found.append({"first": names[0], "middle": names[1], "last": names[2],
                          "nickname": parts.get("nickname", "")})
    return found


def full_name(person):
    return " ".join(n for n in (person["first"], person["middle"], person["last"]) if n) or person["nickname"]


def book_info(root):
    """Title, authors, series, translators, annotation and publisher of a book."""
    info = find(root, "description", "title-info")
    title_el = find(info, "book-title")
    sequences = [{"name": clean(s.get("name") or ""), "number": clean(s.get("number") or "")}
                 for s in (info if info is not None else ()) if local(s.tag) == "sequence"]
    sequences = [s for s in sequences if s["name"]]
    publish = find(root, "description", "publish-info")
    pub = {}
    for key in ("publisher", "city", "year", "isbn"):
        el = find(publish, key)
        pub[key] = plain_text(el) if el is not None else ""
    seq = find(info, "sequence")
    return {
        "title": plain_text(title_el) if title_el is not None else "",
        # "Unknown" is what the readers of other formats write for a file that names no author.
        "authors": [person for person in people(info, "author") if full_name(person) != "Unknown"],
        "series": clean(seq.get("name") or "") if seq is not None else "",
        "number": clean(seq.get("number") or "") if seq is not None else "",
        "sequences": sequences,
        "translators": [n for n in map(full_name, people(info, "translator")) if n],
        "annotation": find(info, "annotation"),
        "publish": pub,
    }


class HeadHolder:
    """A header, a footer, a table cell in one, or a note, as Converter.table takes what it puts a table into."""

    def __init__(self, holder, width, part=None):
        self.holder, self.width, self.part = holder, width, part

    def add_table(self, rows, cols):
        if hasattr(self.holder, "tag"):  # the element of a note
            made = CT_Tbl.new_tbl(rows, cols, self.width)
            self.holder.append(made)
            return Table(made, self.part)
        return BlockItemContainer.add_table(self.holder, rows, cols, self.width)  # a cell would add a paragraph after it


class Converter:
    def __init__(self, root, footnotes=True, toc=True, options=None):
        if options is None:
            options = Options(footnotes=footnotes, toc=toc)
        self.options = options
        footnotes, toc = options.footnotes, options.toc
        self.root = root
        self.doc = Document()
        docx_extras.quick_pictures(self.doc)
        self.web_addresses = {}  # part of the document -> its WebAddresses
        self.sect_pr = self.doc.element.body.sectPr
        self.style_ids = {}  # name of a style -> the name for it in the file, None for the usual one
        self.styles = {}
        self.target = None  # the <w:footnote> or <w:endnote> being written, or None for the document body
        self.note_parts = {}  # "footnote" or "endnote" -> the part that holds them, made on first use
        self.target_part = None  # the one that holds the note being written
        self.in_link = False  # inside a clickable web link (links cannot be nested)
        # The binary elements themselves: their base64 text is read and decoded only on use, so unused or
        # corrupt images cost nothing and no second copy of every picture's text is held.
        self.binaries = {
            b.get("id"): b
            for b in root
            if local(b.tag) == "binary" and b.get("id")
        }
        self.bodies = [b for b in root if local(b.tag) == "body"]
        # Sections that note links can point to: those with an id in the additional bodies.
        self.notes = {}
        if footnotes:
            for body in self.bodies[1:]:
                for sec in body.iter():
                    if local(sec.tag) == "section" and sec.get("id"):
                        self.notes.setdefault(sec.get("id"), sec)
        self.used_notes = set()
        self.note_marks = {}  # section of a note -> [the run with its mark, what this shows, the name of the bookmark round it or None]
        self.note_counts, self.notes_marked = {}, 0  # (kind of notes, part) -> how many have a number; how many have such a bookmark
        self.notes_at_end = not footnotes  # then note links lead to the notes, kept at the end of the book
        self.end_notes = set() if footnotes else {sec.get("id") for body in self.bodies[1:] for sec in body.iter()
                                                  if local(sec.tag) == "section" and sec.get("id")}
        # Places in the book that its own links lead to (not notes, which become footnotes): each gets a
        # bookmark, and the link leads to it, as links between chapters do in EPUB books and web pages.
        here = {el.get("id") for body in self.bodies[:1 if footnotes else None] for el in body.iter()
                if el.get("id") and el.get("id") not in self.notes}
        targets = {}  # in the order of the links; a dict, so that a book with many links is read quickly
        for body in self.bodies:
            for a in body.iter():
                href = get_href(a) if local(a.tag) == "a" else None
                if href and (a.get("type") != "note" or not footnotes) and href in here and href not in targets \
                        and (get_href_raw(a) or "").startswith("#"):
                    targets[href] = None
        self.anchors = {target: f"_Fb2Link_{n}" for n, target in enumerate(targets, 1)}
        self.links = dict(self.anchors)  # link target: bookmark name; anchors keeps those not yet placed
        self.waiting_anchors = []  # bookmarks for the next paragraph of the book
        self.toc = toc
        self.toc_levels = options.toc_levels
        self.at_page_start = True  # nothing written on the current page yet
        self.page_waits = False  # what comes next begins on a new page
        self.in_main_body = False
        self.toc_anchors = []  # bookmark names for the chapter headings still to come
        self.lang = None
        self.lang_marks = []  # languages that the book marks on the parts being written (xml:lang)
        width, height = PAPER_SIZES[options.paper]
        self.page_width, self.page_height, self.margin = Cm(width), Cm(height), Cm(options.margins)
        self.max_image_width = self.page_width - 2 * self.margin
        self.max_image_height = int((self.page_height - 2 * self.margin) * 0.9)
        self.pages = extras.pages_of(root)  # number of a part -> the shape of its pages
        self.papers = extras.papers(root)  # number of a part -> its paper, if it is that of the document
        self.take_paper(1)
        self.cover_data = None  # the cover picture's bytes, for the file's thumbnail
        self.beside = []  # [(picture, side)] of the pictures that stand beside the next paragraph
        self.pictures_beside = self.picture_count = 0
        self.end_forms = {}  # number of a section of the document, counted from 1 -> how its endnotes are numbered
        self.parts = [1]  # for each section of the document, the number of the part of the book that it holds
        self.lists = docx_extras.Lists(self.doc)
        self.comments = docx_extras.Comments(self.doc, root)
        self.warnings = []  # problems the user should know about, in plain words
        self.warned = set()
        self.sizes = {}  # name of a paragraph style: its text size
        self.packed = {}  # {name: a BMP or TIFF picture packed well}
        self.sound = set()  # pictures already unpacked once and found whole

    def warn(self, href, problem):
        """Record a problem with a picture, once per picture and problem."""
        if (href, problem) in self.warned:
            return
        self.warned.add((href, problem))
        name = href if len(href) <= 60 else href[:57] + "..."
        message = f'Picture "{name}" {problem}'
        self.warnings.append(message)

    def add_picture(self, run, el, **size):
        """Put the picture of an <image> element into run; return the shape, or None."""
        if not self.options.pictures:
            return None  # left out on request, without a note
        width, height = extras.picture_size(el)
        if width and height and "height" in size:  # a small picture in a line of text, as large as it was
            scale = min(1, self.max_image_width / Pt(width), self.max_image_height / Pt(height))
            size = {"width": int(Pt(width) * scale), "height": int(Pt(height) * scale)}
        href = get_href(el) or "(no name)"
        shape = self.picture_shape(run, href, size)
        if shape is not None and size and shape.width > self.max_image_width:  # a very wide one would leave the page
            shape.height = max(1, int(shape.height * self.max_image_width / shape.width))
            shape.width = int(self.max_image_width)
        if shape is not None and size and height and extras.reach(el):
            docx_extras.lower(run, extras.reach(el, shape.height / Pt(height)))
        if shape is not None and el.get("alt"):
            shape._inline.docPr.set("descr", clean(el.get("alt")))
        return shape

    def shape(self, run, data, size):
        """The picture data put into run, in the text or in a footnote."""
        part = self.doc.part if self.target is None else self.target_part  # notes have a list of pictures of their own
        link, image = part.get_or_add_image(io.BytesIO(data))
        self.picture_count += 1  # python-docx would look through the whole document for the next free number
        inline = CT_Inline.new_pic_inline(self.picture_count, link, image.filename, *image.scaled_dimensions(**size))
        inline.set("distL", "0")  # LibreOffice takes some room at both sides if this is not said
        inline.set("distR", "0")
        run._r.add_drawing(inline)
        return InlineShape(inline)

    def smaller(self, href, data):
        """BMP and TIFF pictures, which Word shows but which are hardly packed, as PNG or JPEG of the same size on the
        page; any other picture as it is."""
        if not data.startswith((b"BM", b"II*\0", b"MM\0*")):
            return data
        if href not in self.packed:
            self.packed[href] = data
            try:
                shown = WordImage.from_blob(data)
                packed = to_png_or_jpeg(data, (shown.horz_dpi, shown.vert_dpi))[0]
                if packed and len(packed) < len(data):
                    again = WordImage.from_blob(packed)
                    if (again.width, again.height) == (shown.width, shown.height):
                        self.packed[href] = packed
            except Exception:  # Cancel (not an Exception) goes through
                pass
        return self.packed[href]

    def head_picture(self, run, logo, part, width, height):
        """Put the picture of a header or footer, an extras.Logo, into the run in this part of the file, not larger than
        width and height; return it, or None."""
        self.target, self.target_part = run._r, part
        try:
            shape = self.add_picture(run, logo.element(ET.Element))
        finally:
            self.target = self.target_part = None
        if shape is None:
            run._r.getparent().remove(run._r)
            return None
        scale = min(1, width / Pt(logo.width), height / Pt(logo.height))
        shape.width, shape.height = int(Pt(logo.width) * scale), int(Pt(logo.height) * scale)
        return shape

    def picture_shape(self, run, href, size):
        text = self.binary_text(href)
        if not text:
            self.warn(href, "is missing from the book file, so it was left out.")
            return None
        try:
            data = base64.b64decode(text)
        except ValueError:
            data = b""
        if data.startswith(b"\xff\xd8") and too_many_pixels(data):
            self.warn(href, TOO_MANY_PIXELS)
            return None
        if data.startswith(b"\xff\xd8") or href in self.sound or loads_fully(data):  # Word shows a cut-off JPEG as far as it goes
            self.sound.add(href)
            data = self.smaller(href, data)
            try:
                return self.shape(run, data, size)
            except Exception:
                pass  # a format Word cannot take: try to convert it
        packed, problem = to_png_or_jpeg(data)
        if packed is not None:
            try:
                shape = self.shape(run, packed, size)
            except Exception:
                problem = "is damaged or in an unknown format, so it was left out."
            else:
                if problem:
                    self.warn(href, problem)
                return shape
        self.warn(href, problem)
        return None

    def style(self, name):
        if name not in self.styles:
            if name in BOOK_STYLES and name not in self.doc.styles:
                from docx.enum.style import WD_STYLE_TYPE
                added = self.doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
                added.base_style = self.doc.styles[BOOK_STYLES[name]]
                added.quick_style = True
            self.styles[name] = self.doc.styles[name]
        return self.styles[name]

    def place_anchors(self, p):
        """Put the bookmarks that wait for the next paragraph into the paragraph p."""
        for name in self.waiting_anchors:
            for kind in ("bookmarkStart", "bookmarkEnd"):
                mark = OxmlElement(f"w:{kind}")
                mark.set(qn("w:id"), str(100000 + int(name.rsplit("_", 1)[-1])))
                if kind == "bookmarkStart":
                    mark.set(qn("w:name"), name)
                p.append(mark)
        self.waiting_anchors = []

    def new_par(self, style=None):
        """Append an empty paragraph to the body or to the footnote being written."""
        p = OxmlElement("w:p")
        if self.target is None:
            self.place_anchors(p)
        if self.target is None:
            # Document.add_paragraph searches the whole body for <w:sectPr> on every call,
            # which makes long books take quadratic time.
            self.sect_pr.addprevious(p)
            self.at_page_start = False
            if self.page_waits:
                self.page_waits = False
                Paragraph(p, self.doc._body).paragraph_format.page_break_before = True
        else:
            self.target.append(p)
            if style is None or style in BOOK_STYLES:
                style = "endnote text" if self.target_part is self.note_parts.get("endnote") else "footnote text"
        par = Paragraph(p, self.doc._body)
        if style:
            # "par.style = ..." compares with the usual style of the document, which is found anew every time.
            if style not in self.style_ids:
                par.style = self.style(style)
                self.style_ids[style] = p.style
            p.style = self.style_ids[style]
        return par

    @staticmethod
    def line_under(par, line="1"):
        """Draw a line across the page under the paragraph par, as Word does for "---". line: as extras.RULE has it."""
        docx_extras.set_borders(par, {"bottom": line if extras.EDGE.match(line) else extras.USUAL_RULE})

    def heading(self, text, level, title=None):
        """Add a heading. title: the <title> element of the text, for formulas, comments and notes in it."""
        lines = [p for p in title if local(p.tag) == "p"] if title is not None else ()
        letters = extras.heading_letters(lines)
        rooms = docx_extras.rooms_of(extras.looks(lines[0].get(extras.STYLE)) if lines else {})
        sides = {side: line for p in lines for side, line in extras.frame(p.get(extras.STYLE)).items()}
        shown = extras.own_level(title, level)
        broken = self.root.get(extras.PLACED) and len(lines) > 1  # its lines end where they did
        if title is not None and not broken and not any(el.tag in (extras.MATH, extras.COMMENT, extras.RUBY) or
                                         local(el.tag) == "a" and self.is_note(el) for el in title.iter()):
            title = None

        def add_text(par):
            if title is None:
                return par.add_run(text)
            for n, p in enumerate(p for p in title if local(p.tag) == "p" and plain_text(p)):
                if n and self.root.get(extras.PLACED):
                    par.add_run().add_break()
                elif n:
                    par.add_run(" ")
                self.add_title_runs(par, p)
        if self.toc and level >= 1 and self.target is None:
            self.toc = False  # once, right before the first chapter heading
            self.table_of_contents()
        new_page = (self.in_main_body and self.target is None and not self.at_page_start and 1 <= level <= self.options.page_breaks
                    and not (self.root.get(extras.PLACED) and docx_extras.begins_page(self.sect_pr))) or self.page_waits
        if self.toc_anchors and 1 <= level <= self.toc_levels and self.target is None:
            name = self.toc_anchors.pop(0)
            par = self.new_par("Title" if level == 0 else f"Heading {min(shown, 9)}")
            par.paragraph_format.page_break_before = new_page or None
            if not level and not sides and self.root.get(extras.PLACED):
                docx_extras.no_line(par)
            for kind in ("bookmarkStart", "bookmarkEnd"):
                mark = OxmlElement(f"w:{kind}")
                mark.set(qn("w:id"), name.rsplit("_", 1)[-1])
                if kind == "bookmarkStart":
                    mark.set(qn("w:name"), name)
                    par._p.append(mark)
                    add_text(par)  # the text sits inside the bookmark
                else:
                    par._p.append(mark)
            docx_extras.set_borders(par, sides, rooms)
            docx_extras.set_heading_look(par, letters, self.root.get(extras.PLACED) and not sides)
            self.align_heading(par, lines, self.root.get(extras.PLACED))
            return par
        par = self.new_par("Title" if level == 0 else f"Heading {min(shown, 9)}")
        par.paragraph_format.page_break_before = new_page or None
        add_text(par)
        if not level and not sides and self.root.get(extras.PLACED):
            docx_extras.no_line(par)
        if level or sides != {"bottom": ""}:  # the style Title has a line of its own there
            docx_extras.set_borders(par, sides, rooms)
        docx_extras.set_heading_look(par, letters, self.root.get(extras.PLACED) and not sides)
        self.align_heading(par, lines, self.root.get(extras.PLACED))
        return par

    @staticmethod
    def align_heading(par, lines, placed=False):
        """Put a heading in the middle or on the right if the document has it there. lines: the paragraphs of the title. placed: they
        tell all of its place."""
        if placed and lines:
            docx_extras.set_par_look(par, extras.without(lines[0].get(extras.STYLE), "background-color", "border", "border-lines"))
            return
        places = {extras.looks(p.get(extras.STYLE)).get("text-align") for p in lines}
        if len(places) == 1 and places <= {"center", "right"}:
            par.alignment = docx_extras.ALIGN[places.pop()]

    def add_title_runs(self, par, el):
        """The text of a heading without the looks of its parts, but with formulas, comments and footnotes."""
        if el.text:
            par.add_run(shown_text(el.text))
        for child in el:
            if child.tag == extras.COMMENT:
                self.comments.place(par, child)
            elif child.tag == extras.RUBY:
                self.ruby(par, child, frozenset())
            elif local(child.tag) == "a" and self.is_note(child) and self.footnote(par, child):
                pass
            elif child.tag != extras.MATH or not self.formula(par, child):
                self.add_title_runs(par, child)
            if child.tail:
                par.add_run(shown_text(child.tail))

    def page_break(self):
        self.page_waits = False
        if self.root.get(extras.PLACED):
            par = self.new_par()
            par.paragraph_format.page_break_before = True
            docx_extras.small_line(par)
        else:
            self.new_par().add_run().add_break(WD_BREAK.PAGE)
        self.at_page_start = True

    # ---------- page and language ----------
    def setup_page(self, lang):
        section = self.doc.sections[0]
        section.page_width, section.page_height = self.page_width, self.page_height
        section.left_margin = section.right_margin = self.margin
        section.top_margin = section.bottom_margin = self.margin
        settings = self.doc.settings.element
        tab_stop = settings.find(qn("w:defaultTabStop"))
        if tab_stop is not None and extras.hyphenates(self.root):  # the schema puts autoHyphenation right after it
            tab_stop.addnext(OxmlElement("w:autoHyphenation"))
        self.lang = lang
        if lang:
            self.doc.core_properties.language = lang  # EPUB readers take the language from here
        if lang:
            for el in self.doc.styles.element.xpath("w:docDefaults/w:rPrDefault/w:rPr/w:lang"):
                el.set(qn("w:val"), lang)
            theme_lang = settings.find(qn("w:themeFontLang"))
            if theme_lang is not None:
                theme_lang.set(qn("w:val"), lang)

    # ---------- table of contents ----------
    def toc_entries(self, el, depth):
        """(level, text, level in the document) of the section headings under el, as the table of contents lists them."""
        entries = []
        for child in el:
            if local(child.tag) == "section":
                title = find(child, "title")
                text = title_text(title) if title is not None else ""
                if text and depth + 1 <= self.toc_levels:
                    entries.append((depth + 1, text, extras.own_level(title, depth + 1)))
                entries += self.toc_entries(child, depth + 1)
        return entries

    def field_run(self, par, kind=None, instr=None):
        run = OxmlElement("w:r")
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText")
            el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            el.text = instr
        run.append(el)
        par._p.append(run)

    def table_of_contents(self):
        """A Word TOC field, pre-filled with the chapter titles. In a book, a page break follows it; the text of a document goes
        on under it, or on a new page if the document itself begins one there.

        The entries are clickable links without page numbers. Nothing asks Word to update the
        field on opening, because Word's question about it alarms readers; updating it by hand
        (right-click > Update Field) adds the page numbers.
        """
        if not extras.wants_contents(self.root, self.options):
            return
        entries = self.toc_entries(self.bodies[0], 0)
        deepest = max(self.toc_levels, *(shown for *_, shown in entries))
        lang = (self.lang or "").split("-")[0].lower()
        document = bool(self.root.get(extras.DOCUMENT))
        waits = document and self.page_waits
        if document:
            self.page_waits = False
        self.new_par("TOC Heading").add_run(TOC_LABELS.get(lang, "Contents"))
        last = len(entries) - 1
        for i, (level, text, _) in enumerate(entries):
            par = self.new_par()
            par.paragraph_format.left_indent = Cm(0.75 * (level - 1))
            par.paragraph_format.space_after = 0
            if i == 0:
                self.field_run(par, "begin")
                self.field_run(par, instr=f' TOC \\o "1-{deepest}" \\h \\z \\u ')
                self.field_run(par, "separate")
            name = f"_TocFb2_{i + 1}"
            self.toc_anchors.append(name)
            link = OxmlElement("w:hyperlink")  # clickable even before Word updates the field
            link.set(qn("w:anchor"), name)
            link.set(qn("w:history"), "1")
            run = par.add_run(text)
            if self.options.blue_links:
                run.font.color.rgb = LINK_COLOR
                run.font.underline = True
            link.append(run._r)
            par._p.append(link)
            if i == last:
                self.field_run(par, "end")
        if document:
            par.paragraph_format.space_after = Pt(12)
            self.page_waits = waits
        else:
            self.page_break()

    # ---------- footnotes ----------
    def notes_part(self, kind, form=None):
        """The part of the document for its notes of this kind. form: how endnotes are numbered, one of extras.NUMBERS."""
        if kind not in self.note_parts:
            made = as_endnotes if kind == "endnote" else str
            content, relation = NOTE_KINDS[kind]
            part = NotesPart(PackURI(f"/word/{kind}s.xml"), content, parse_xml(made(FOOTNOTES_XML)), self.doc.part.package)
            self.doc.part.relate_to(part, relation)
            for xml in FOOTNOTE_STYLES_XML:
                self.doc.styles.element.append(parse_xml(made(xml)))
            settings = self.doc.settings.element
            pr = parse_xml(made(f'<w:footnotePr {nsdecls("w")}>' + (f'<w:numFmt w:val="{form}"/>' if form else "")
                                + '<w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>'))
            # The schema puts footnotePr and endnotePr right before compat.
            after = settings.find(qn("w:endnotePr"))
            after = after if after is not None else settings.find(qn("w:compat"))
            if after is not None:
                after.addprevious(pr)
            self.note_parts[kind] = part
        return self.note_parts[kind]

    def footnote(self, par, link, fmt=None):
        """Turn a note link into a Word footnote or endnote; return False if it cannot be one. fmt: the look of words
        that lead to the note, None in a heading."""
        sec = self.notes.get(get_href(link))
        if sec in self.used_notes and sec in self.note_marks:
            # a note that already has its footnote: only its mark comes again
            # (copying it for every reference would let a small book grow without limit)
            self.note_words(par, link, fmt, extras.own_mark(sec))
            self.mark_again(par, sec)
            return True
        if sec is None or self.target is not None or sec in self.used_notes:
            # unknown target, or a note inside a note
            return False
        form = extras.endnote(sec)
        kind = "endnote" if form else "footnote"
        part = self.notes_part(kind, form)
        own = extras.own_mark(sec)
        if form:
            self.end_forms.setdefault(len(self.parts), form)
        fn = OxmlElement(f"w:{kind}")
        part.last_note += 1
        fn.set(qn("w:id"), str(part.last_note))
        part.element.append(fn)
        self.target, self.target_part = fn, part
        try:
            self.block(sec, 0)
            if not len(fn) or fn[-1].tag == qn("w:tbl"):
                self.new_par()
            if fn[0].tag == qn("w:tbl"):  # the number of the note needs a paragraph
                self.new_par()
                fn.insert(0, fn[-1])
        finally:
            self.target = self.target_part = None
        first = fn[0]
        anchor = first.find(qn("w:pPr"))
        space = OxmlElement("w:r")
        space.append(OxmlElement("w:t"))
        space[0].text = " "
        space[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if anchor is None:
            first.insert(0, space)
            first.insert(0, footnote_mark_run(f"{kind}Ref", own))
        else:
            anchor.addnext(space)
            anchor.addnext(footnote_mark_run(f"{kind}Ref", own))
        ref = footnote_mark_run(f"{kind}Reference", own)
        ref[1].set(qn("w:id"), fn.get(qn("w:id")))
        self.used_notes.add(sec)
        self.note_words(par, link, fmt, own)
        par._p.append(ref)
        shown = own
        if not own:
            again = "again" in self.pages.get(self.parts[-1], extras.Pages()).notes.split()
            part_number = len(self.parts) if form and again else 0
            self.note_counts[kind, part_number] = self.note_counts.get((kind, part_number), 0) + 1
            shown = extras.page_number(self.note_counts[kind, part_number], form or "")
        self.note_marks[sec] = [ref, shown, None]
        return True

    def note_words(self, par, link, fmt, own):
        """The words that lead to a note, if there are more than its mark."""
        if not own and not is_mark(link):
            if fmt is None:
                self.add_title_runs(par, link)
            else:
                self.add_runs(par, link, fmt)

    def mark_again(self, par, sec):
        """Another mark of the same note: a cross-reference to the first one, which Word keeps up to date."""
        ref, shown, name = self.note_marks[sec]
        if name is None:
            self.notes_marked += 1
            self.note_marks[sec][2] = name = f"_Ref{NOTE_BOOKMARKS + self.notes_marked}"
            for kind in ("bookmarkEnd", "bookmarkStart"):
                mark = OxmlElement(f"w:{kind}")
                mark.set(qn("w:id"), str(NOTE_BOOKMARKS + self.notes_marked))
                if kind == "bookmarkStart":
                    mark.set(qn("w:name"), name)
                    ref.addprevious(mark)
                else:
                    ref.addnext(mark)
        self.field_run(par, "begin")
        self.field_run(par, instr=f" NOTEREF {name} \\f \\h ")
        self.field_run(par, "separate")
        run = footnote_mark_run("endnoteRef" if ref[1].tag == qn("w:endnoteReference") else "footnoteRef")
        run[-1].getparent().remove(run[-1])
        run.append(OxmlElement("w:t"))
        run[-1].text = shown
        par._p.append(run)
        self.field_run(par, "end")

    def fully_used(self, el):
        """True if el holds notes and every one of them became a footnote."""
        ids = [s for s in el.iter() if local(s.tag) == "section" and s.get("id") in self.notes]
        return bool(ids) and all(s in self.used_notes for s in ids)

    # ---------- inline content ----------
    def put(self, par, text, fmt):
        """Add text to par as runs formatted as fmt says. A passage in another language than the
        book's, as the book marks it or as fb2_lang finds it, is marked with its own language."""
        text = extras.clean_code(text) if "code" in fmt else shown_text(text)
        if not text:
            return
        book = (self.lang or "").split("-")[0].lower()
        marked = self.lang_marks[-1] if self.lang_marks else None
        if marked:
            self.put_run(par, text, fmt, None if marked == book else marked)
            return
        at = 0
        for start, end, code in passages(text, self.lang):
            if start > at:
                self.put_run(par, text[at:start], fmt)
            self.put_run(par, text[start:end], fmt, code)
            at = end
        if at < len(text):
            self.put_run(par, text[at:], fmt)

    def put_run(self, par, text, fmt, lang=None):
        run = par.add_run()
        if "\xad" in text:  # soft hyphens become Word's own optional hyphens
            for n, piece in enumerate(text.split("\xad")):
                if n:
                    run._r.append(OxmlElement("w:softHyphen"))
                if "\t" in piece or "\n" in piece or "\r" in piece:
                    helper = par.add_run(piece)
                    for child in list(helper._r):
                        run._r.append(child)
                    helper._r.getparent().remove(helper._r)
                elif piece:
                    run._r.add_t(piece)
        elif "\t" in text or "\n" in text or "\r" in text:
            run.text = text  # tabs and line breaks become Word's own elements
        else:
            run._r.add_t(text)  # what run.text does for plain text, without its letter-by-letter loop
        if "bold" in fmt:
            run.bold = True
        if "italic" in fmt:
            run.italic = True
        if "strike" in fmt:
            run.font.strike = True
        if "superscript" in fmt:  # superscript and subscript share one XML element
            run.font.superscript = True
        elif "subscript" in fmt:
            run.font.subscript = True
        if "code" in fmt:
            run.font.name = CODE_FONT
        if "link" in fmt and not self.root.get(extras.PLACED):  # a web link looks as Word shows one: blue and underlined
            run.font.color.rgb = LINK_COLOR
            run.font.underline = True
        for look in fmt:
            if isinstance(look, tuple):
                docx_extras.set_text_look(run, look[1])
        if lang:
            mark = OxmlElement("w:lang")
            mark.set(qn("w:val"), word_lang(lang))
            run._r.get_or_add_rPr().append(mark)

    def add_runs(self, par, el, fmt=frozenset()):
        own = own_lang(el)
        if own:
            self.lang_marks.append(own)
        try:
            self.add_runs_of(par, el, fmt)
        finally:
            if own:
                self.lang_marks.pop()

    def add_runs_of(self, par, el, fmt):
        if el.text:
            self.put(par, el.text, fmt)
        for child in el:
            tag = local(child.tag)
            if tag == "image":
                run = par.add_run()
                if self.add_picture(run, child, height=Inches(0.25)) is None:
                    run._r.getparent().remove(run._r)
            elif tag == "a" and self.is_note(child) and self.footnote(par, child, fmt):
                pass  # the link text, such as [1], is replaced by Word's footnote number
            elif tag == "a" and not self.is_note(child) and not self.in_link and web_address(get_href(child)):
                self.web_link(par, child, fmt)
            elif tag == "a" and (not self.is_note(child) or self.notes_at_end) and not self.in_link \
                    and get_href(child) in self.links:  # a note link leads to the note at the end, raised as before
                note = self.is_note(child) or get_href(child) in self.end_notes
                self.web_link(par, child, fmt | {"superscript"} if note else fmt,
                              anchor=self.links[get_href(child)])
            elif child.tag == extras.COMMENT:
                self.comments.place(par, child)
            elif child.tag == extras.MATH and self.formula(par, child):
                pass
            elif child.tag == extras.RUBY:
                self.ruby(par, child, fmt)
            elif child.tag == extras.TAB:
                self.put_run(par, "\t", fmt)
            elif child.tag == extras.LOOK:
                before = next((entry for entry in fmt if isinstance(entry, tuple)), ("look", ""))
                self.add_runs(par, child, fmt - {before} | {("look", extras.joined(before[1], child.get("style")))})
            else:
                new_fmt = fmt
                if tag in INLINE_TAGS:
                    new_fmt = fmt | {INLINE_TAGS[tag]}
                elif tag == "a" and self.is_note(child):
                    new_fmt = fmt | {"superscript"}
                self.add_runs(par, child, new_fmt)
            if child.tail:
                self.put(par, child.tail, fmt)

    def formula(self, par, el):
        """Add the formula el as a real one; False if it cannot be, and its text is to be written."""
        math = office_math.from_text(el.get("mathml"))
        made = office_math.mathml_to_word(math) if math is not None else None
        if made is None or not len(made):
            return False
        if math.get("display") == "block" and not (el.tail or "").strip() and el.getprevious() is None and \
                el.getnext() is None and local(el.getparent().tag) == "p" and not (el.getparent().text or "").strip():
            made = office_math.o("oMathPara", made)  # alone in its paragraph: large, in the middle of the page
        par._p.append(made)
        return True

    def ruby(self, par, el, fmt):
        """Add a word with a reading mark over it, or with the reading in brackets if the word holds more than text."""
        word, reading = "".join(el.itertext()), el.get("reading") or ""
        before = next(reversed(par._p), None)
        self.add_runs(par, el, fmt)
        if not extras.is_plain_word(el):
            self.put(par, reading.join(extras.brackets(word)), fmt)
            return
        runs = list(par._p if before is None else before.itersiblings())
        self.put(par, reading, fmt - {"link"})
        marks = list(runs[-1].itersiblings())
        look = next((entry[1] for entry in fmt if isinstance(entry, tuple)), "")
        size = extras.length(extras.looks(look), "font-size") or self.size_of(par)
        par._p.append(docx_extras.ruby(runs, marks, size, "ja-JP" if docx_extras.KANA.search(reading) else
                                       word_lang(self.lang) if self.lang else "zh-CN"))

    def size_of(self, par):
        """The size of the text of a paragraph in points, as its style gives it."""
        from docx.enum.style import WD_STYLE_TYPE
        first = next(iter(par._p), None)  # not par._p.pPr, which looks through the whole paragraph if there is none
        style = first.pStyle if first is not None and first.tag == qn("w:pPr") else None
        name = style.val if style is not None else ""
        if name not in self.sizes:
            styles = self.doc.styles.element
            style, seen = styles.get_by_id(name) if name else styles.default_for(WD_STYLE_TYPE.PARAGRAPH), 0
            while style is not None and seen < 20 and (style.rPr is None or style.rPr.sz_val is None):
                style, seen = style.base_style, seen + 1
            default = styles.xpath("w:docDefaults/w:rPrDefault/w:rPr/w:sz/@w:val")
            self.sizes[name] = style.rPr.sz_val.pt if style is not None and seen < 20 else int(default[0]) / 2 if default else 10
        return self.sizes[name]

    def is_note(self, link):
        """True for a link to a note: marked as one, or leading to a note section (FB2 allows the mark
        to be left out, and EPUB books and web pages made from such a book show it as a note too)."""
        return link.get("type") == "note" or (get_href(link) in self.notes
                                              and (get_href_raw(link) or "").startswith("#"))

    def web_link(self, par, el, fmt, anchor=None):
        """A clickable link to a web page, e-mail address or phone number; or, with anchor, to the
        bookmark of that name in the book."""
        before = next(reversed(par._p), None)
        self.in_link = True
        try:
            self.add_runs(par, el, fmt | {"link"})
        finally:
            self.in_link = False
        added = list(par._p if before is None else before.itersiblings())
        if not added:
            return
        if anchor:
            link = OxmlElement("w:hyperlink")
            link.set(qn("w:anchor"), anchor)
        else:
            part = self.target_part if self.target is not None else self.doc.part
            if part not in self.web_addresses:
                self.web_addresses[part] = docx_extras.WebAddresses(part)
            rid = self.web_addresses[part].number(web_address(get_href(el)))
            # The footnotes part does not name the "r:" prefix at its top, so a link there names it itself.
            prefixes = {"w": qn("w:p")[1:].split("}")[0], "r": qn("r:id")[1:].split("}")[0]}
            link = OxmlElement("w:hyperlink", nsdecls=prefixes if self.target is not None else None)
            link.set(qn("r:id"), rid)
        link.set(qn("w:history"), "1")
        for child in added:
            link.append(child)
        par._p.append(link)

    def para(self, el, style=None, align=None, fmt=frozenset()):
        item = extras.list_item(el.get(extras.LIST))
        par = self.new_par("List Paragraph" if item and style is None else style)
        if item:
            el = docx_extras.without_label(el)
        self.add_runs(par, el, fmt)
        # Drop the indentation of pretty-printed source files: the spaces at the very start and end of the
        # paragraph, also when it starts or ends with a link (a space next to a link inside it stays).
        runs = list(par._p.iter(qn("w:r")))
        if runs:
            first, last = runs[0].find(qn("w:t")), runs[-1].find(qn("w:t"))
            if first is not None and first.text and not is_code(runs[0]) and not fb2_rules.now().all_spaces:
                first.text = first.text.lstrip(" ")
            if last is not None and last.text:
                last.text = last.text.rstrip(" ")
        if align is not None:
            par.alignment = align
        self.set_place(par, el, item)
        return par

    def set_place(self, par, el, item):
        """The alignment, indents and list of a paragraph, if the book has any for the element el."""
        if item:
            self.lists.put(par, item)
        if el.get(extras.STYLE):
            docx_extras.set_par_look(par, el.get(extras.STYLE))

    # ---------- block content ----------
    def image(self, el):
        """Add a block image, centered unless the document gives it another place; return True if one was added."""
        par = self.new_par()
        pic = self.add_picture(par.add_run(), el)
        if pic is None:
            par._element.getparent().remove(par._element)  # drop the empty paragraph
            return False
        if extras.FREE_FORM.match(el.get(extras.FREE) or "") and all(extras.picture_size(el)):
            (x, y), (width, height) = map(float, el.get(extras.FREE).split()[:2]), extras.picture_size(el)
            base = "par" if el.get(extras.FREE).endswith("text") else "top"
            pic.width, pic.height = Pt(width), Pt(height)
            docx_extras.small_line(par)
            self.pictures_beside += 1
            docx_extras.free_anchor(pic._inline, extras.Logo.of("-", "", width, height, "left", x, base, y, ""), self.pictures_beside, 0, 0)
            return True
        self.fit(pic, el)
        room = Emu(self.max_image_width).pt
        side, left, right = extras.picture_place(el, Emu(pic.width or 0).pt, room, self.rtl_book)
        par.alignment = docx_extras.ALIGN[side]
        if left:
            par.paragraph_format.left_indent = Pt(left)
        if right:
            par.paragraph_format.right_indent = Pt(right)
        if self.root.get(extras.PLACED):
            look = extras.looks(el.get(extras.STYLE))
            par.paragraph_format.space_before = Pt(extras.length(look, "margin-top"))
            par.paragraph_format.space_after = Pt(extras.length(look, "margin-bottom"))
            par.paragraph_format.line_spacing = 1
        return True

    @functools.cached_property
    def rtl_book(self):
        return fb2_bidi.directions(self.root)[1]

    def fit(self, pic, el):
        """Give the picture pic the size that the element el says, but not more than the page has room for."""
        width, height = extras.picture_size(el)
        if width and height:
            pic.width, pic.height = Pt(width), Pt(height)
        elif width and pic.width:
            pic.width, pic.height = Pt(width), int(pic.height * Pt(width) / pic.width)
        if pic.width and pic.height:
            # it had that size on such a page; a line is a little higher than its picture
            whole = self.paper_height - Pt(11) if width and height and not self.beside else 0
            most = max(self.max_image_height, whole) * (0.3 if self.target is not None else 1)  # a footnote shares its page
            scale = min(1, self.max_image_width / pic.width, most / pic.height)
            if scale < 1:
                pic.width, pic.height = int(pic.width * scale), int(pic.height * scale)

    def put_beside(self, par):
        """Put the pictures that wait for it into the paragraph par, whose text flows round them."""
        first = next((el for el in par._p if el.tag == qn("w:r")), None)
        below = {}  # where the next picture at each side begins: several stand one under another
        for el, side in self.beside:
            run = par.add_run()
            pic = self.add_picture(run, el)
            if pic is None:
                par._p.remove(run._r)
                continue
            self.fit(pic, el)
            self.pictures_beside += 1
            top = below.get(side, 0)
            below[side] = top + int(pic.height) + docx_extras.GAP
            docx_extras.stand_beside(pic._inline, side, self.pictures_beside, top)
            if first is not None:
                first.addprevious(run._r)
        self.beside = []

    paper_height = 0  # the room for text on a page with the paper of the document

    def take_paper(self, part):
        """Write for the pages of the part of the document with this number."""
        pages, paper = self.pages.get(part, extras.Pages()), self.papers.get(part)
        if paper is not None:
            room = self.max_image_width = Pt(paper.width - paper.left - paper.right)
            self.paper_height = Pt(paper.height - paper.top - paper.bottom)
            self.max_image_height = int(self.paper_height * 0.9)
        else:
            room = (self.page_height if pages.turned else self.page_width) - 2 * self.margin
            self.paper_height = 0
            self.max_image_width = self.page_width - 2 * self.margin  # as before a part with a paper of its own
            self.max_image_height = int((self.page_height - 2 * self.margin) * 0.9)
        self.room = int((room - Pt(int(pages.gap)) * (int(pages.columns) - 1)) / int(pages.columns)) if pages.columns and pages.gap else \
            int(room / int(pages.columns) * 0.93) if pages.columns else room  # the width of the text

    def new_part(self, el):
        """Begin a part of the document with headers and footers of its own."""
        number, new_page = extras.part_of(el)
        if number == 0:
            if not self.at_page_start:
                self.page_waits = True
            return
        if new_page:
            self.page_waits = False
        if docx_extras.end_part(self.sect_pr, new_page, self.root.get(extras.PLACED)):
            self.parts.append(number)
            self.at_page_start = self.at_page_start or new_page
        else:
            self.parts[-1] = number
        self.take_paper(number)

    def head_table(self, el, holder, room, write):
        """Put the table el into a header or footer, or a cell of a table there; see docx_extras.add_heads."""
        self.table(el, HeadHolder(holder, room), write)

    def table(self, el, into=None, write=None):
        """Add a table to the document, or to the table cell into. write(cell, element of the cell): writes the content of
        the cells in another way than as text."""
        rows = [r for r in el if local(r.tag) == "tr"]
        if not rows:
            return
        if self.target is not None and into is None:  # inside a footnote or endnote
            if len(self.target) and self.target[-1].tag == qn("w:tbl"):
                self.new_par()  # two tables would become one
            self.table(el, HeadHolder(self.target, self.room, self.doc._body), write)
            style = "EndnoteText" if self.target_part is self.note_parts.get("endnote") else "FootnoteText"
            for p in self.target[-1].iter(qn("w:p")):
                if p.pPr is None or p.pPr.pStyle is None:
                    p.get_or_add_pPr().get_or_add_pStyle().val = style
            return
        if self.page_waits and into is None:  # a table cannot begin a page by itself
            self.page_break()
        if into is None:
            self.at_page_start = False
        places, cols = table_layout(rows)
        table = self.doc.add_table(rows=len(rows), cols=cols) if into is None else into.add_table(len(rows), cols)
        table.style = "Table Grid"
        room = Emu(self.room if into is None else into.width or self.room).pt
        paper = self.papers.get(self.parts[-1]) if into is None and self.root.get(extras.PLACED) else None
        if paper is not None and not self.pages.get(self.parts[-1], extras.Pages()).columns:  # it may reach into the margin, as it did
            room = max(room, paper.width - paper.left - (extras.table_indent(el) or 0) - 6)
        if into is not None and self.root.get(extras.PLACED) and el.get(extras.INSET):  # a PDF file tells how wide it is
            room = 2000
        if self.waiting_anchors:
            self.place_anchors(table._tbl.tr_lst[0].tc_lst[0].p_lst[0])
        if len(places) == sum(len(row_el) for row_el in rows) and \
                not any(rowspan > 1 or colspan > 1 for _, _, _, rowspan, colspan in places):
            for row_el, row in zip(rows, table.rows):
                for cell_el, cell in zip(row_el, row.cells):  # one cell lookup per row
                    fmt = frozenset({"bold"}) if local(cell_el.tag) == "th" else frozenset()
                    self.fill_cell(cell, cell_el, fmt, write)
            docx_extras.set_table_shape(table, el, cols, room)
            return
        cells = table._cells  # looked up once: python-docx goes through the whole table for each table.cell()
        for cell_el, r, c, rowspan, colspan in places:  # joined cells, as colspan and rowspan ask
            fb2_cancel.check()
            cell = cells[r * cols + c]
            if rowspan > 1 or colspan > 1:
                cell = cell.merge(cells[(r + rowspan - 1) * cols + c + colspan - 1])
            fmt = frozenset({"bold"}) if local(cell_el.tag) == "th" else frozenset()
            self.fill_cell(cell, cell_el, fmt, write)
        docx_extras.set_table_shape(table, el, cols, room)

    def fill_cell(self, cell, cell_el, fmt, write=None):
        fill = cell_el.get(extras.FILL) or ""
        if extras.COLOR.match(fill):
            cell._tc.get_or_add_tcPr().append(docx_extras.shading(fill))
        docx_extras.set_cell_lines(cell, cell_el)
        if write is not None:
            write(cell, cell_el)
            return
        if not extras.has_parts(cell_el):
            self.add_runs(cell.paragraphs[0], cell_el, fmt)
            return
        used = False  # the paragraph that every cell starts and must end with
        for kind, part, *look in extras.cell_parts(cell_el):
            if kind == "table":
                if used is False:
                    first = cell.paragraphs[0]._p
                    first.getparent().remove(first)
                self.table(part, into=cell)  # adds an empty paragraph behind itself
                used = None
                continue
            par = cell.add_paragraph() if used else cell.paragraphs[-1]
            used = True
            item = extras.list_item(look[1])
            if item:
                extras.take_label(part)
            self.add_runs(par, part, fmt)
            part.set(extras.STYLE, look[0] or "")
            self.set_place(par, part, item)

    def block(self, el, depth, style=None, headings=True):
        """Add the children of el. Section titles become headings only if headings is True."""
        own = own_lang(el)
        if own:
            self.lang_marks.append(own)
        try:
            self.block_of(el, depth, style, headings)
        finally:
            if own:
                self.lang_marks.pop()

    def block_of(self, el, depth, style, headings):
        for child in el:
            fb2_cancel.check()
            tag = local(child.tag)
            if child.get("id") in self.anchors and self.target is None:  # once, should the id be given twice
                self.waiting_anchors.append(self.anchors.pop(child.get("id")))
            if tag == "section":
                if self.target is None and self.fully_used(child):
                    continue  # all its notes are already footnotes
                self.block(child, depth + 1, headings=headings)
            elif tag == "title":
                if self.target is not None:
                    continue  # a note's own label; Word numbers footnotes itself
                text = " ".join(shown_text("".join(p.itertext())).strip(" ") for p in child if local(p.tag) == "p")
                if not text:
                    continue
                if local(el.tag) == "body" and depth == 0 and extras.skips_title(self.root, self.options):
                    continue  # the book's own title block, left out on request
                if local(el.tag) == "body" or (headings and local(el.tag) == "section"):
                    self.heading(text, depth, child)
                else:  # poem, stanza and note titles stay out of the navigation pane
                    own = "Poem Title" if style is None and local(el.tag) in ("poem", "stanza") else style
                    for p in child:
                        if local(p.tag) == "p":
                            self.para(p, own, WD_ALIGN_PARAGRAPH.CENTER, frozenset({"bold"}))
            elif tag == "p":
                par = self.para(child, style, WD_ALIGN_PARAGRAPH.JUSTIFY)
                if self.beside and self.target is None:
                    self.put_beside(par)
            elif tag == "v":  # a style of their own, so that the lines are known as verse when read back
                self.para(child, "Verse" if style is None else "Verse Quote" if style == "Quote" else style)
            elif tag == "subtitle":
                self.para(child, "Section Subtitle", align=WD_ALIGN_PARAGRAPH.CENTER, fmt=frozenset({"bold"}))
            elif tag == "empty-line":
                if self.root.get(extras.PLACED) and not child.get(extras.STYLE) and not child.get(extras.RULE):
                    continue  # only FB2 wants one there
                par = self.new_par()
                if child.get(extras.RULE):
                    self.line_under(par, child.get(extras.RULE))
                self.set_place(par, child, None)
                if self.root.get(extras.PLACED) and child.get(extras.STYLE):  # just so much room, or an empty page
                    look = extras.looks(child.get(extras.STYLE))
                    docx_extras.small_line(par, extras.length(look, "line-height"))
                    if "begin" in look:
                        par.add_run().add_break(WD_BREAK.COLUMN)
                    if "border" in look:  # a line across the page keeps its room
                        par.paragraph_format.space_before = Pt(extras.length(look, "margin-top"))
            elif tag == "image":
                side = extras.beside(child, Emu(self.max_image_width).pt) if self.target is None else None
                if side:
                    self.beside.append((child, side))
                else:
                    self.image(child)
            elif child.tag == extras.PART and self.target is None:
                self.new_part(child)
            elif tag in ("epigraph", "cite"):
                self.block(child, depth, "Quote")
            elif tag in ("poem", "annotation"):
                self.block(child, depth, style)
            elif tag == "stanza":
                self.block(child, depth, style)
                self.new_par()
            elif tag in ("text-author", "date"):
                self.para(child, style or "Text Author", WD_ALIGN_PARAGRAPH.RIGHT, frozenset({"italic"}))
            elif tag == "table":
                self.table(child)

    # ---------- document ----------
    def convert(self):
        info = find(self.root, "description", "title-info")
        details = book_info(self.root)
        book_title = details["title"]
        authors = [n for n in map(full_name, details["authors"]) if n]

        self.doc.core_properties.title = core_text(book_title)
        self.doc.core_properties.author = core_text(", ".join(authors))
        lang_el = find(info, "lang")
        self.setup_page(word_lang(lang_el.text if lang_el is not None else None))

        if self.options.cover_thumbnail:
            self.cover_data = self.cover_bytes(find(info, "coverpage")) or self.first_picture()
        cover = find(info, "coverpage") if self.options.title_page else None
        if cover is not None:
            added = [self.image(img) for img in cover if local(img.tag) == "image"]
            if any(added):
                self.page_break()
        if self.options.info_page:
            self.info_page(details)

        for i, body in enumerate(self.bodies):
            if i == 0:
                self.in_main_body = True
                if find(body, "title") is None and extras.adds_title(self.root, self.options):
                    if book_title and not extras.nameless(self.root):
                        self.heading(book_title, 0, extras.book_title(self.root))
                    if authors:
                        par = self.new_par()
                        par.add_run(", ".join(authors))
                        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self.block(body, 0)
                self.toc_anchors = []  # later bodies are not in the table of contents
                self.in_main_body = False
                continue
            if self.fully_used(body):
                continue  # every note became a footnote
            self.page_break()
            if find(body, "title") is None and body.get("name") == "notes":
                self.heading(NOTE_HEADINGS.get((self.lang or "").split("-")[0].lower(), "Notes"), 1)
            self.block(body, 1, headings=False)
        self.comments.finish()
        docx_extras.add_heads(self.doc, self.root, self.parts, self.head_picture, self.head_table)
        if self.root.get(extras.PLACED):
            docx_extras.even_spaces(self.doc)
        docx_extras.set_endnotes(self.doc, self.root, self.parts, self.end_forms)
        self.set_fonts()
        found, rtl_book = fb2_bidi.directions(self.root)
        if found:
            docx_extras.set_directions(self.doc, [part.element for part in self.note_parts.values()], rtl_book)
        if self.cover_data:
            add_thumbnail(self.doc, self.cover_data)
        return self.doc

    # ---------- book information page ----------
    def info_page(self, details):
        """A page with the annotation, series, translators and publisher, if the book has any."""
        labels = INFO_LABELS.get((self.lang or "").split("-")[0].lower(), INFO_LABELS["en"])
        lines = []
        for seq in details["sequences"]:
            text = seq["name"] + (", " + labels["book"] + " " + seq["number"] if seq["number"] else "")
            lines.append((labels["series"], text))
        if details["translators"]:
            lines.append((labels["translator"], ", ".join(details["translators"])))
        publish = details["publish"]
        place = ", ".join(v for v in (publish["publisher"], publish["city"], publish["year"]) if v)
        if place:
            lines.append((labels["publisher"], place))
        if publish["isbn"]:
            lines.append(("ISBN", publish["isbn"]))
        annotation = details["annotation"]
        if not lines and annotation is None:
            return
        for label, text in lines:
            par = self.new_par()
            par.paragraph_format.space_after = 0
            par.add_run(label + ": ").bold = True
            par.add_run(text)
        if annotation is not None:
            if lines:
                self.new_par()
            self.block(annotation, 0, headings=False)
        if annotation is not None:  # Windows Explorer shows it as the file's comments
            self.doc.core_properties.comments = core_text(" ".join(
                plain_text(p) for p in annotation.iter() if local(p.tag) in ("p", "v")))
        if details["sequences"]:
            self.doc.core_properties.subject = core_text(lines[0][1])
        self.page_break()

    # ---------- fonts ----------
    def set_fonts(self):
        """Apply the standard fonts, or the chosen font and size, to every style."""
        docx_extras.standard_fonts(self.doc, self.options.font)
        styles = self.doc.styles.element
        if self.options.font:
            for fonts in styles.iter(qn("w:rFonts")):
                if any(k.endswith("Theme") or k.endswith("theme") for k in map(str, fonts.attrib)):
                    for key in list(fonts.attrib):
                        if key.endswith("Theme") or key.endswith("theme"):
                            del fonts.attrib[key]
                    for side in ("ascii", "hAnsi", "cs", "eastAsia"):
                        fonts.set(qn(f"w:{side}"), self.options.font)
        if self.options.font_size != DEFAULT_FONT_SIZE:
            factor = self.options.font_size / DEFAULT_FONT_SIZE
            for tag in ("w:sz", "w:szCs"):
                for size in styles.iter(qn(tag)):
                    half_points = int(size.get(qn("w:val")))
                    size.set(qn("w:val"), str(max(2, round(half_points * factor))))

    def binary_text(self, href):
        """The base64 text of the picture href in the book, or ""."""
        el = self.binaries.get(href)
        return (el.text or "") if el is not None else ""

    def first_picture(self):
        """The bytes of the picture at the start of a document, or None."""
        first = next((el for el in self.bodies[0].iter() if local(el.tag) in ("image", "p", "table", "subtitle", "v")), None) \
            if self.bodies and self.root.get(extras.DOCUMENT) else None
        return self.cover_bytes([first]) if first is not None else None

    def cover_bytes(self, cover):
        """The cover picture's bytes, or None if the book has no usable cover."""
        if cover is None:
            return None
        for img in cover:
            if local(img.tag) == "image":
                text = self.binary_text(get_href(img) or "")
                if text:
                    try:
                        return base64.b64decode(text)
                    except ValueError:
                        return None
        return None


def core_text(text):
    """text for a document property (title, author, comments...), which Word files hold up to 255
    characters long; a longer text is cut at a space and ends in "…"."""
    if len(text) <= 255:
        return text
    cut = text[:254]
    if " " in cut[200:]:
        cut = cut[:cut.rindex(" ")]
    return cut.rstrip() + "…"


def thumbnail_jpeg(data):
    """A small JPEG of a picture for the file's thumbnail, or None if it cannot be made."""
    try:
        with open_image(data) as im:
            im.thumbnail((THUMBNAIL_SIZE, THUMBNAIL_SIZE))
            out = io.BytesIO()
            im.convert("RGB").save(out, "JPEG", quality=85)
            return out.getvalue()
    except ImportError:  # no Pillow: a JPEG cover is used as it is
        return data if data.startswith(b"\xff\xd8") and len(data) <= 2_000_000 else None
    except Exception:
        return None


def add_thumbnail(doc, data):
    """Store a picture as the document's thumbnail, which Windows Explorer can show."""
    jpeg = thumbnail_jpeg(data)
    if jpeg is None:
        return
    package = doc.part.package
    for rel in package.rels.values():
        if rel.reltype == RT.THUMBNAIL and not rel.is_external:
            rel.target_part._blob = jpeg  # Word's template already holds a blank-page thumbnail
            return
    package.relate_to(Part(PackURI("/docProps/thumbnail.jpeg"), "image/jpeg", jpeg, package), RT.THUMBNAIL)


def span(cell_el, name):
    """A cell's colspan or rowspan: a whole number from 1 to MAX_SPAN, 1 if missing or wrong."""
    try:
        return max(1, min(int(cell_el.get(name) or 1), MAX_SPAN))
    except ValueError:
        return 1


def with_cell(cell_el, more):
    """A copy of the table cell cell_el with the text and markup of the cell more added after a space."""
    cell_el = copy.deepcopy(cell_el)
    children = list(cell_el)
    if children:
        children[-1].tail = (children[-1].tail or "") + " " + (more.text or "")
    else:
        cell_el.text = (cell_el.text or "") + " " + (more.text or "")
    for child in more:
        cell_el.append(copy.deepcopy(child))
    return cell_el


def table_layout(rows):
    """Where each cell of a table goes, with joined cells: ([(cell, row, column, rowspan,
    colspan)], number of columns). A cell takes the first free place in its row, as in HTML. Word
    tables have at most MAX_COLUMNS columns: cells past the last one join their row's last cell."""
    taken = set()  # (row, column) places already covered by a cell
    places = []
    for r, row_el in enumerate(rows):
        c = 0
        for cell_el in row_el:
            while (r, c) in taken:
                c += 1
            rowspan = min(span(cell_el, "rowspan"), len(rows) - r)
            colspan = span(cell_el, "colspan")
            if c + colspan > MAX_COLUMNS:
                colspan = max(1, MAX_COLUMNS - c)
            if c >= MAX_COLUMNS or any((r + i, c + j) in taken for i in range(rowspan) for j in range(colspan)):
                rowspan = colspan = 1  # overlaps another joined cell: keep it a plain cell
                while (r, c) in taken:
                    c += 1
            if c >= MAX_COLUMNS and places:  # no room left in the row: the text goes into its last cell
                places[-1] = (with_cell(places[-1][0], cell_el),) + places[-1][1:]
                continue
            taken.update((r + i, c + j) for i in range(rowspan) for j in range(colspan))
            places.append((cell_el, r, c, rowspan, colspan))
            c += colspan
    # Columns are where cells start; a colspan reaching past the last one is cut back, so a sloppy
    # colspan="9" in a three-column table does not add six empty columns.
    cols = max((c + 1 for _, _, c, _, _ in places), default=1)
    places = [(cell_el, r, c, rowspan, min(colspan, cols - c)) for cell_el, r, c, rowspan, colspan in places]
    return places, cols


class ConversionError(Exception):
    """A conversion problem that can be reported to the user."""


def zip_books(path):
    """Names of the FB2, EPUB and Kindle books inside the zip archive path, in archive order; [] if path
    is not a zip archive. Odd names (absolute, with "..", or Mac resource copies) are skipped."""
    path = Path(path)
    if path.suffix.lower() != ".zip" or not path.is_file():
        return []
    try:
        with open_zip(path) as zf:
            names = zf.namelist()
    except (OSError, zipfile.BadZipFile):
        return []
    return [n for n in names if n.lower().endswith((".fb2", ".epub") + KINDLE_SUFFIXES)
            and not n.startswith(("/", "__MACOSX/")) and ".." not in n.split("/")
            and ":" not in n and "\\" not in n]


def holds_books(path):
    """True for a zip archive with several books, which is converted like a folder."""
    return len(zip_books(path)) > 1


def zip_member(src):
    """(archive, member name) when src names a book inside a zip archive, such as
    stories.zip/a.fb2 from find_books; otherwise None."""
    src = Path(src)
    if src.exists():
        return None
    for parent in src.parents:
        if parent.suffix.lower() == ".zip" and parent.is_file():
            return parent, src.relative_to(parent).as_posix()
    return None


def read_fb2(path):
    inside = zip_member(path)
    if inside is not None:
        archive, name = inside
        with open_zip(archive) as zf:
            if zf.getinfo(name).file_size > MAX_FB2_SIZE:
                raise ConversionError(f"{name} inside {archive} is too large to convert")
            return zf.read(name)
    if zipfile.is_zipfile(path):
        with open_zip(path) as zf:
            name = next((n for n in zf.namelist() if n.lower().endswith(".fb2")), None)
            if name is None:
                if len(zip_documents(path)) > 1:
                    raise ConversionError(f"{path} holds several texts or web pages and no book. Unpack the archive, "
                                          "then convert its files.")
                raise ConversionError(f"No .fb2 file found inside {path}")
            if zf.getinfo(name).file_size > MAX_FB2_SIZE:
                raise ConversionError(f"{name} inside {path} is too large to convert")
            return zf.read(name)
    if Path(path).stat().st_size > MAX_FB2_SIZE:
        raise ConversionError(f"{path} is too large to convert")
    return Path(path).read_bytes()


XML_DECLARATION = re.compile(rb"^\s*<\?xml[^>]*?encoding\s*=\s*[\"']([A-Za-z0-9._-]+)[\"'][^>]*\?>")
MAX_DECLARATION = 1000  # bytes at the start of the file where the declaration is looked for
ENTITY = re.compile(r"&(#[0-9]+;|#[xX][0-9a-fA-F]+;|[A-Za-z][A-Za-z0-9]*;)?")
CONTROL_CHARS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")
XML_ENTITIES = {"amp", "lt", "gt", "quot", "apos"}


def repair_xml(raw):
    """Fix common faults of hand-made FB2 files; return (text, list of what was fixed).

    Handles a wrong or missing encoding declaration, a bare "&", HTML entities such as
    &nbsp; and invisible control characters. Structural errors (unclosed tags) are not fixed.
    """
    fixes = []
    match = XML_DECLARATION.match(raw, 0, MAX_DECLARATION)
    declared = match.group(1).decode("ascii") if match else None
    text = None
    for encoding in [declared, "utf-8", "guess"]:
        if encoding == "guess":
            from html_to_fb2 import guess_encoding  # Russian or Western European letters
            encoding = guess_encoding(raw)
        if not encoding or not fb2_encoding.is_for_books(encoding):
            continue
        try:
            text = raw.decode(encoding)
        except (LookupError, UnicodeDecodeError):
            continue
        if encoding != (declared or "utf-8"):
            if declared:
                fixes.append(f"the text was read as {encoding}, not as {declared} as the file claims")
            else:
                fixes.append(f"the file does not say its encoding; it was read as {encoding}")
        break
    if text is None:
        text = raw.decode("utf-8", errors="replace")
        fixes.append("some unreadable characters were replaced")
    text = text.lstrip("\ufeff")
    text = re.sub(r"^\s*<\?xml[^>]*\?>", "", text)  # the declaration no longer applies

    counts = {"amp": 0, "html": 0, "control": 0}

    def entity(m):
        name = m.group(1)
        if name is None:
            counts["amp"] += 1
            return "&amp;"
        if name.startswith("#"):
            digits = name[2:-1] if name[1] in "xX" else name[1:-1]
            code = 0 if len(digits) > 20 else int(digits, 16 if name[1] in "xX" else 10)  # 0: no character
            if code in (9, 10, 13) or 0x20 <= code <= 0xD7FF or 0xE000 <= code <= 0xFFFD or 0x10000 <= code <= 0x10FFFF:
                return m.group(0)
            counts["control"] += 1  # the code of a character that XML forbids, such as &#0;
            return ""
        if name[:-1] in XML_ENTITIES:
            return m.group(0)
        char = html.unescape(m.group(0))
        if char == m.group(0):  # unknown name: keep the text as written
            counts["amp"] += 1
            return "&amp;" + name
        counts["html"] += 1
        return char

    text = ENTITY.sub(entity, text)
    if counts["amp"]:
        fixes.append(f'{counts["amp"]} stray "&" sign(s) were kept as text')
    if counts["html"]:
        fixes.append(f"{counts['html']} web-page character code(s) such as &nbsp; were replaced")
    text, n = CONTROL_CHARS.subn("", text)
    n += counts["control"]
    if n:
        fixes.append(f"{n} invisible control character(s) were removed")
    return text, fixes


# "<!ENTITY" with any zero bytes between its letters, so that a UTF-16 book (with or without a byte-order
# mark) is checked too, without making a copy of the whole file with its zero bytes taken out.
ENTITY_DECLARATION = re.compile(b"\\x00*".join(re.escape(bytes([c])) for c in b"<!ENTITY"), re.I)
ENTITIES_REFUSED = "the file declares XML entities, which FB2 books never use; refused for safety"


def parse_fb2(raw, report=None):
    """Parse FB2 bytes; if they are not valid XML, try repair_xml before giving up."""
    # FB2 books never declare entities. Refusing them blocks "billion laughs" memory bombs
    # on Python builds whose XML parser has no protection of its own.
    if ENTITY_DECLARATION.search(raw):
        raise ET.ParseError(ENTITIES_REFUSED)
    fixes = []
    match = XML_DECLARATION.match(raw, 0, MAX_DECLARATION)
    if fb2_encoding.chosen():
        return chosen_encoding_fb2(raw, match, report)
    if match and saved_as_utf8(raw, match.group(1).decode("ascii")):
        fixes.append(f"the text was read as utf-8, not as {match.group(1).decode('ascii')} as the file claims")
        raw = raw[:match.start(1)] + b"utf-8" + raw[match.end(1):]
    try:
        root = ET.fromstring(raw)  # honours the file's declared encoding
    except (ET.ParseError, LookupError, ValueError) as first_error:  # ValueError: a multi-byte encoding
        text, more = repair_xml(raw)
        if re.search("<!ENTITY", text, re.I):  # one that shows only after an unusual encoding is decoded
            raise ET.ParseError(ENTITIES_REFUSED) from None
        try:
            root = ET.fromstring(text)
        except ET.ParseError:
            raise first_error from None
        fixes += more or ["minor fixes"]
    if fixes:
        message = "The book file had errors and was repaired: " + "; ".join(fixes) + "."
        if report is not None:
            report.append(message)
    return root


def short_language(root):
    """Write a language given by its three-letter code, such as "rus", with the usual short one: Word and e-readers
    know no other, and the words of the program itself in the book, such as "Contents", go by it."""
    lang = find(root, "description", "title-info", "lang")
    if lang is not None:
        code, *region = (lang.text or "").strip().split("-", 1)
        if code.lower() in LONG_CODES:
            lang.text = "-".join([LONG_CODES[code.lower()], *region])


def chosen_encoding_fb2(raw, match, report):
    """Parse FB2 bytes in the encoding chosen in the settings (a byte order mark still wins)."""
    if raw.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff")):
        codec = "utf-8-sig" if raw.startswith(b"\xef") else "utf-16"
    else:
        codec = fb2_encoding.chosen()
    text, lost = fb2_encoding.decode(raw, codec)
    text = re.sub(r"^\s*<\?xml[^>]*\?>", "", text.lstrip("\ufeff"))
    if re.search("<!ENTITY", text, re.I):
        raise ET.ParseError(ENTITIES_REFUSED)
    notes = fb2_encoding.replaced_note(lost, codec)
    declared = match.group(1).decode("ascii") if match else "utf-8"
    if fb2_encoding.name(declared) != fb2_encoding.name(codec):
        notes.insert(0, f"The book was read as {fb2_encoding.name(codec)}, as chosen in Settings, "
                        f"although the file says {fb2_encoding.name(declared)}.")
    try:
        root = ET.fromstring(text)
    except ET.ParseError:
        text, more = repair_xml(text.encode("utf-8"))
        root = ET.fromstring(text)
        notes.append("The book file had errors and was repaired: " + "; ".join(more or ["minor fixes"]) + ".")
    if report is not None:
        report.extend(notes)
    return root


def saved_as_utf8(raw, declared):
    """True if a book that says it uses a one-byte encoding such as windows-1251 is really saved as UTF-8,
    as some programs do. Russian text in windows-1251 is practically never also valid UTF-8; a few letters
    that happen to be valid UTF-8 read as rare signs, and then the declared encoding is kept."""
    if declared.lower().replace("_", "-").startswith(("utf", "ucs", "us-ascii", "ascii")) or raw.isascii():
        return False
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        return False
    return fb2_encoding.looks_like_utf8(text)


CELL_BLOCKS = {"p", "v", "subtitle", "title", "text-author", "date", "table", "tr", "td", "th", "poem", "stanza",
               "cite", "epigraph", "section", "annotation", "empty-line"}


def flatten_cells(root):
    """An FB2 table cell holds only text, pictures and inline marks. Some books put paragraphs or even
    whole tables into a cell; their text is kept as the cell's text, in order, with a space between
    the parts, so every format shows the same thing. Books without such cells are not changed."""
    for cell in [el for el in root.iter() if local(el.tag) in ("td", "th")]:
        changed = False
        while True:
            block = next((el for el in cell.iter() if el is not cell and local(el.tag) in CELL_BLOCKS), None)
            if block is None:
                break
            fb2_cancel.check()
            unwrap(cell, block)
            changed = True
        if changed and not fb2_rules.now().all_spaces:  # no space at the very start or end of the cell
            cell.text = (cell.text or "").lstrip() or None
            if len(cell):
                cell[-1].tail = (cell[-1].tail or "").rstrip() or None
            elif cell.text:
                cell.text = cell.text.rstrip()


FB2_BLOCKS = {"section", "title", "epigraph", "image", "annotation", "p", "poem", "subtitle", "cite", "empty-line",
              "table", "text-author", "stanza", "v", "date"}
FB2_INLINE = {"strong", "emphasis", "style", "a", "strikethrough", "sub", "sup", "code", "image"}
FB2_KNOWN = FB2_BLOCKS | FB2_INLINE | {"body", "tr", "td", "th"}
TEXT_HOLDERS = {"p", "v", "subtitle", "text-author", "date", "td", "th"} | FB2_INLINE  # hold text, not blocks
NOT_INLINE = (FB2_BLOCKS | {"tr", "td", "th"}) - FB2_INLINE
BLOCK_HOLDERS = {"body", "section", "title", "epigraph", "annotation", "cite", "poem", "stanza", "table", "tr"}


SPACE_RUN = re.compile(r"[ \t\r\n]+")
ANY_SPACES = re.compile(r"[ \t\r\n\xa0]+")
SPACED_BLOCKS = {"p", "v", "subtitle", "text-author", "td", "th"}
# Spaces before punctuation marks: kept (the default), taken out before commas only, or before all of , . ; : ! ?
# (and inside brackets: "( word )").
PUNCTUATION_SPACES = ("keep", "commas", "all")
# An ordinary space between a word (or a closing bracket or quotation mark) and such a sign that ends there: the sign
# is followed by a space, the end, another of the signs or a closing quotation mark. So "Hello , world" and "(yes) ."
# lose it, but " ,5", " .NET", " :)" and " ..." keep it.
SPACE_BEFORE = {
    "commas": re.compile(r"(?<=[^\W_]|[)\]}»”’“‘›\"']) (?=(,)(?:$|[\s,.;:!?»”’›\"']|[“‘](?!\w)))"),
    "all": re.compile(r"(?<=[^\W_]|[)\]}»”’“‘›\"']) (?!(?<=\d ): \d)"  # not "12 : 30"
                      r"(?=(,|\.(?!\.)|[;:!?])(?:$|[\s,.;:!?»”’›\"']|[“‘](?!\w)|(?<=[!?])[)\]]))"),
}
# The space stands on the wrong side: "word ,word". In Latin letters only for , and ; because ".html", ":name",
# "!important" and "?name" are written so on purpose.
WRONG_SIDE = {
    "commas": re.compile(r"(?<=[^\W\d_]) (?=,[^\W\d_])"),
    "all": re.compile(r"(?<=[^\W\d_]) (?=[,;][^\W\d_]|[.:!?][^\W\d_A-Za-z\u00c0-\u024f])"),
}
# The space after an opening bracket that a word follows, and before a closing one that a word or a sign ends; not
# in a smiling or sad face such as ":( ".
BRACKET_SPACE = re.compile(r"(?<![:;=][(\[])(?<=[(\[]) (?=[^\W_]|[«“‘\"'])|(?<=[^\W_]|[.!?»”’\"']) (?=[)\]])")
FRENCH = ("fr", "fre", "fra")  # French puts a space before ; : ! ? on purpose
# The ordinary spaces of French text that become non-breaking ones, so that no line starts with the sign: before
# ; : ! ? and inside « ». Not in " :)". The plain non-breaking space is taken, not the narrow one, which many
# fonts and older encodings lack.
FRENCH_SPACE = re.compile(r"(?<=\S) (?=[;:!?]+(?:$|[\s,.…»”’\"'\]])|[!?]+\)|»)|(?<=«) (?=\S)")
FRENCH_END = re.compile(r"(?: ?[;:!?.,…])* ?[»”“›’]")  # what may follow the last word of a French passage in quotation marks
# Signs that only disturb searching: zero-width spaces (kept between letters of scripts written without spaces, such
# as Thai, where they show where a line may break) and byte order marks inside the text. The joiners that Arabic,
# Persian and Indian scripts need (U+200C, U+200D), direction marks and soft hyphens stay.
ZERO_WIDTH = re.compile("\ufeff|(?<![\u0e00-\u0eff\u0f00-\u0fff\u1000-\u109f\u1780-\u17ff\u3040-\u30ff\u3400-\u9fff])"
                        "\u200b|\u200b(?![\u0e00-\u0eff\u0f00-\u0fff\u1000-\u109f\u1780-\u17ff\u3040-\u30ff\u3400-\u9fff])")
# Letters joined into one sign, as old PDF files and scans have them: the plain letters, so that searching finds them.
LIGATURES = str.maketrans({"\ufb00": "ff", "\ufb01": "fi", "\ufb02": "fl", "\ufb03": "ffi", "\ufb04": "ffl",
                           "\ufb06": "st"})
# Hyphens used as dashes: " - " and " -- " between words, "word--word", and "- " at the start of a line of dialogue.
# Not between figures ("5 - 3", "1990 - 2000"), not a minus ("-5"), not "--option", not "- " that starts an item of
# a list (see dialogue_lines), not in tables or program code.
SPACED_DASH = re.compile(r"(?<=[^\W\d_]|[.,;:!?…»”’)\]\"']) (-{1,3}) (?=[^\W\d_]|[«“‘(\"'])")
JOINED_DASH = re.compile(r"(?<=[^\W\d_])(--|---)(?=[^\W\d_])")
DIALOGUE_DASH = re.compile(r"[ \xa0]*(-{1,3}) (?=[^\W\d_]|[«“‘\"'¿¡…]|\.\.)")
SAID = re.compile(r"[^\W_][»”\"']?[,.!?…]+[»”\"']? ?[-–—]{1,3} (?=[^\W\d_])")  # "- Yes, - he said. - Of course."
ASKED = re.compile(r"[^\W_][»”\"']?[!?]+[.…]*(?:[»”\"')]*(?:\s|$))")  # "Why?", not "?(a" or "/?x"
SENTENCE_END = re.compile(r"[.!?…][»”’\"')\]]*(?:\s*\[\w{1,4}\])*$")  # also with the number of a note after it
# A book that already has dashes between words keeps to the one it has more often (see dash_of_book). Otherwise:
# languages whose dash between words is the short one, with spaces ("Wort – Wort"); the others take the long one.
EN_DASH_LANGS = {"de", "fr", "nl", "da", "sv", "no", "nb", "nn", "fi", "is", "cs", "sk", "pl", "hu", "et", "lv", "lt",
                 "sl", "hr", "ro", "ca"}
TIDYING = contextvars.ContextVar("tidying", default=("keep", False))  # (punctuation_spaces, dashes) of this conversion


class tidying:
    """with tidying("commas", True): ... the books read lose the spaces before commas (see PUNCTUATION_SPACES) and
    get dashes for the hyphens used as dashes."""

    def __init__(self, punctuation="keep", dashes=False):
        self.chosen = (punctuation, bool(dashes))

    def __enter__(self):
        self.token = TIDYING.set(self.chosen)
        return self

    def __exit__(self, *exc):
        TIDYING.reset(self.token)


def tidy_spaces(root, punctuation=None, dashes=None, keep=False):
    """Runs of ordinary spaces inside a paragraph become one space, also where they meet at the edge of a bold or
    italic part ("x <strong> bold </strong> y"); the spaces at the start and end of a paragraph go. Non-breaking and
    other special spaces stay, and so does everything inside <code>. Words that were apart stay apart. Zero-width
    leftovers go and joined letters ("ﬁ") become plain ones.
    punctuation and dashes (by default the settings of this conversion) may also take out the spaces before
    punctuation marks (see PUNCTUATION_SPACES; in French text the space before ; : ! ? becomes a non-breaking one)
    and put dashes for the hyphens used as dashes.
    keep: the spaces in a row and at the start of a paragraph stay (see harden_spaces for what follows). Those at the end
    go, and those at the start of a heading, whose place its style sets."""
    chosen = TIDYING.get()
    punctuation = chosen[0] if punctuation is None else punctuation
    dashes = chosen[1] if dashes is None else dashes
    lang = find(root, "description", "title-info", "lang") if local(root.tag) == "FictionBook" else None
    book_lang = own_lang({XML_LANG: (lang.text or "") if lang is not None else ""})
    blocks = []  # (block, its language)

    headings = set()

    def look(element, lang, heading=False):
        lang = own_lang(element) or lang
        heading = heading or local(element.tag) in ("title", "subtitle", "text-author")
        if local(element.tag) in SPACED_BLOCKS:
            blocks.append((element, lang))
            if heading:
                headings.add(element)
            return
        for child in element if element.tag != extras.HEAD else ():
            if isinstance(child.tag, str):
                look(child, lang, heading)
    look(root, book_lang)
    for block, lang in blocks:
        pieces = pieces_of(block, keep)
        if keep and plain_spaces(pieces, block in headings):
            if punctuation in SPACE_BEFORE:
                rewrite(pieces, lambda whole, first: spaces_before(whole, punctuation, lang, book_lang), keep)
            continue
        spaced, started = True, False  # the text so far ends with a space; anything but spaces came
        last = None  # the place of the last text that ends with a space
        indent = None  # the place of the spaces that set in a line of verse
        for element, side in pieces:
            if side is None:
                spaced, started, last = False, True, None
                continue
            text = getattr(element, side)
            if not text:
                continue
            text = ZERO_WIDTH.sub("", text).translate(LIGATURES)
            kept = ""
            if not started and local(block.tag) == "v":  # a line of verse may be set in with spaces on purpose
                start = re.match(r"[ \t]*", text).group().replace("\t", "    ")
                rest = text.lstrip(" \t")
                if len(start) > 1 and rest[:1] not in ("\n", "\r"):  # hard spaces, which every format keeps
                    kept, text, indent = "\xa0" * len(start), rest, (element, side)
            text = SPACE_RUN.sub(" ", text)
            if spaced and text.startswith(" "):
                text = text[1:]
            text = kept + text
            if text:
                started = started or bool(text.strip())
                spaced = text.endswith(" ")
                last = (element, side) if spaced else None
            setattr(element, side, text)
        if indent is not None and not started:  # there is nothing else in the line
            setattr(*indent, "")
        if last is not None:  # the space at the end of the paragraph
            element, side = last
            setattr(element, side, getattr(element, side)[:-1])
        if punctuation in SPACE_BEFORE:
            rewrite(pieces, lambda whole, first: spaces_before(whole, punctuation, lang, book_lang))
    if dashes:
        book_dash = dash_of_book(blocks)
        spoken = dialogue_lines([block for block, _ in blocks], keep, root)
        for block, lang in blocks:
            if local(block.tag) not in ("td", "th"):
                dash = book_dash or ("–" if lang in EN_DASH_LANGS else "—")
                rewrite(pieces_of(block),
                        lambda whole, first: hyphens_to_dashes(whole, first and block in spoken, dash), keep)


def plain_spaces(pieces, heading):
    """Put the spaces of a paragraph in order for the setting that keeps them all: rows of them stay, as ordinary spaces, so
    that replacements and the like find them as they are typed; a tab is four, and a line break of the file is one.
    Non-breaking spaces stay as they are.
    Returns False, with nothing done, if the paragraph has no text."""
    if not any(side and (getattr(el, side) or "").strip() for el, side in pieces):
        return False
    runs, run = [], []  # the texts between the parts that are not touched
    for el, side in pieces:
        if side is None:
            runs.append(run)
            run = []
        elif getattr(el, side):
            setattr(el, side, ZERO_WIDTH.sub("", getattr(el, side)).translate(LIGATURES))
            run.append((el, side))
    runs.append(run)
    for n, run in enumerate(runs):
        whole = "".join(getattr(el, side) for el, side in run)
        changes = []
        for found in ANY_SPACES.finditer(whole):
            row = found.group()
            starts, ends = n == 0 and not found.start(), n == len(runs) - 1 and found.end() == len(whole)
            broken = "\n" in row or "\r" in row
            new = SPACE_RUN.sub(" ", row) if broken else row.replace("\t", "    ")
            if ends:
                new = new.rstrip(" ")
            if starts and (broken or heading):
                new = new.lstrip(" ")
            if new != row:
                changes.append((*found.span(), new))
        if changes:
            fb2_replace.change_run(run, changes)
    return True


def trim_notes(root):
    """Take out the spaces at the start of each note: in a document they stand between its number and its text."""
    for body in root:
        for section in body.iter() if local(body.tag) == "body" and body.get("name") else ():
            first = next((p for p in section if local(p.tag) == "p"), None) if local(section.tag) == "section" else None
            for el, side in pieces_of(first, True) if first is not None else ():
                if side is None:
                    break
                setattr(el, side, (getattr(el, side) or "").lstrip(" \xa0" + extras.KEPT) or None)
                if getattr(el, side):
                    break


def harden_spaces(el):
    """Mark the spaces of the book that are to stay, so that nothing takes them out until the result is written."""
    if local(el.tag) in SPACED_BLOCKS:
        extras.hard_rows(pieces_of(el, True))
    elif el.tag != extras.HEAD:
        for child in el:
            if isinstance(child.tag, str):
                harden_spaces(child)


def one_space(whole):
    """(whole with one space for each row of them, also with non-breaking ones among them, the place in whole of each sign of
    it and of its end)"""
    shown, places, at = [], [], 0
    for found in re.finditer("[ \xa0]{2,}", whole):
        if " " not in found.group():
            continue
        shown += whole[at:found.start()], " "
        places += range(at, found.start() + 1)
        at = found.end()
    shown.append(whole[at:])
    places += range(at, len(whole) + 1)
    return "".join(shown), places


def pieces_of(block, keep=False):
    """The texts of a paragraph as (element, "text" or "tail") in the order of reading; (element, None) stands for a
    part that is not touched: program code or a picture; with keep also a tab and a new paragraph in a table cell."""
    left = ("code", "image", "tab", "par") if keep else ("code", "image")
    pieces = []

    def walk(element, top=False):
        if not isinstance(element.tag, str) or local(element.tag) in left:
            pieces.append((element, None))
        else:
            pieces.append((element, "text"))
            for child in element:
                walk(child)
        if not top:
            pieces.append((element, "tail"))
    walk(block, top=True)
    return pieces


ADDRESS = re.compile(r"(?:\b[a-z][a-z0-9+.-]*://|\bwww\.)\S+|[\w.+-]+@[\w-]+\.[\w.-]+", re.I)  # left as written


BOOK_DASH = re.compile(r"(?:^|\s)([–—])(?=\s)")  # a dash between words or at the start of a line of dialogue


def dash_of_book(blocks):
    """The dash that the book itself uses between words: "–" or "—", whichever it has more often, so that the
    hyphens put right do not mix the two; None when it has neither as often as the other."""
    found = collections.Counter(found.group(1) for block, _ in blocks
                                for found in BOOK_DASH.finditer("".join(block.itertext())))
    if found["–"] != found["—"]:
        return "–" if found["–"] > found["—"] else "—"
    return None


def rewrite(pieces, changes, keep=False):
    """Changes the texts of one paragraph as one text, also where a change spans parts, such as
    "<emphasis>word </emphasis>, next". changes(whole, first) gives [(start, end, new text)] for each run of texts
    with no code or picture between them; first is True for the run at the start of the paragraph. Web and mail
    addresses written in the text are not changed. keep: rows of spaces count as one space each."""
    run, first = [], True  # (element, side) whose texts follow one another
    for element, side in pieces + [(None, None)]:
        if side is not None:
            if getattr(element, side):
                run.append((element, side))
            continue
        whole = "".join(getattr(e, s) for e, s in run)
        if fb2_rules.now().all_spaces:
            whole = whole.replace(extras.KEPT, "\xa0")
        whole, places = one_space(whole) if keep else (whole, None)
        borders = [border for found in ADDRESS.finditer(whole) for border in found.span()]  # start, end, start, end ...
        found = [(start, end, new) for start, end, new in (changes(whole, first) if whole else ())
                 if not (bisect.bisect_right(borders, start) % 2 or bisect.bisect_left(borders, end) % 2)]
        if places:
            found = [(places[start], places[end], new) for start, end, new in found]
        if found:
            fb2_replace.change_run(run, found)
        run, first = [], False


def french_parts(text, lang, book_lang):
    """The parts of a paragraph's text that are French, as [(start, end)]: all of it when it or the book is
    marked French, French passages found by their words in a book in another alphabet, or the whole paragraph
    when its words are clearly French in a book in Latin letters that is not marked with another language."""
    if lang in FRENCH:
        return [(0, len(text))]
    if lang != book_lang:  # the paragraph is marked with its own language
        return []
    if fb2_lang.main_script(book_lang) == "cyrl":
        parts = []
        for start, end, code in fb2_lang.passages(text, book_lang):
            if code == "fr":  # with the quotation marks around it
                closing = FRENCH_END.match(text, end)
                parts.append((start - 2 if re.search("[«“„‹‘] $", text[max(start - 2, 0):start]) else start, closing.end() if closing else end))
        return parts
    words = fb2_lang.WORD.findall(text)
    if (fb2_lang.latin_language(words) == "fr"
            and len(fb2_lang.COMMON["fr"].intersection(w.lower() for w in words)) >= 2):
        return [(0, len(text))]
    return []


REVERSED_QUOTES = {"de", "da", "hu", "pl", "cs", "sk", "sl", "hr", "sr"}  # languages that may write »word«


def quote_pairs(text, lang, opening, closing):
    """The pairs of such signs in text, as [(place of the first, place of the second)], also those inside others. A
    sign without its other half is left out."""
    signs = [found.start() for found in re.finditer(f"[{opening}{closing}]", text)]
    if signs and text[signs[0]] == closing and opening in "«‹" and lang in REVERSED_QUOTES:
        opening, closing = closing, opening  # »word«
    pairs, opened = [], []
    for at in signs:
        before, after = text[at - 1:at], text[at + 1:at + 2]  # not across the start: text[-1:0] is empty
        if text[at] in opening and not (text[at] in closing and opened and not after.isalnum()):
            if not before.isalnum():  # not the closing sign of »word«
                opened.append(at)
        elif text[at] in closing and opened and not after.isalnum():
            if text[at] == "’" and before != " ":  # an apostrophe
                continue
            pairs.append((opened.pop(), at))
    return pairs


def inside_quotes(text, lang):
    """The places of the ordinary spaces on the inner side of quotation marks, "« word »", as a list of places for
    each pair."""
    pairs = quote_pairs(text, lang, "«", "»") + quote_pairs(text, lang, "‹", "›")
    if "„" in text:  # „word“ or „word”; then “word” may stand inside or beside it
        low = quote_pairs(text, lang, "„", "“”")
        taken = {at for pair in low for at in pair}
        rest = "".join("\0" if n in taken else sign for n, sign in enumerate(text))
        pairs += low + quote_pairs(rest, lang, "“", "”")
    else:
        pairs += quote_pairs(text, lang, "“", "”")
    # ’ is mostly an apostrophe: only "‘ word ’", with both spaces.
    pairs += [(start, end) for start, end in quote_pairs(text, lang, "‘", "’") if text[start + 1] == " "]
    pairs += [(start, end) for start, end in quote_pairs(text, lang, "‚", "‘") if text[start + 1] == " "]
    return [[place for place in (start + 1, end - 1) if text[place] == " "]
            for start, end in pairs if text[start + 1:end].strip()]


def spaces_before(whole, punctuation, lang, book_lang):
    """The spaces before punctuation marks (see SPACE_BEFORE) in whole, as changes for rewrite; with "all", also
    the spaces inside brackets and quotation marks. A space on the wrong side of the sign ("word ,word") goes to the
    other side. In French parts the space before ; : ! ? and inside quotation marks becomes a non-breaking one."""
    french = french_parts(whole, lang, book_lang) if punctuation == "all" else []

    def is_french(at):
        return any(start <= at <= end for start, end in french)
    changes = {}  # place of the space -> what it becomes
    moved = []
    for found in SPACE_BEFORE[punctuation].finditer(whole):
        if not (found.group(1) in ";:!?" and is_french(found.start())):
            changes[found.start()] = ""
    for found in WRONG_SIDE[punctuation].finditer(whole):
        at = found.start()
        if not (whole[at + 1] in ";:!?" and is_french(at)):
            changes[at] = ""
            moved.append((at + 1, at + 2, whole[at + 1] + " "))
    if punctuation == "all":
        for found in BRACKET_SPACE.finditer(whole):
            changes[found.start()] = ""
        for start, end in french:
            for found in FRENCH_SPACE.finditer(whole, start):
                if found.start() > end:
                    break
                changes[found.start()] = "\u00a0"
        for places in inside_quotes(whole, lang):  # a pair that is only partly French is not French
            new = "\u00a0" if all(map(is_french, places)) else ""
            changes.update((at, new) for at in places)
    return moved + [(at, at + 1, new) for at, new in changes.items()]


def dialogue_lines(blocks, keep=False, root=None):
    """The paragraphs and lines of verse that start with a hyphen as lines of dialogue, not as items of a list.
    Those that follow one another are looked at together. They are dialogue if they have its signs: words of the
    narrator set off inside ("- Yes, - he said."), a question or an exclamation. They are a list if as many of them do
    not end as sentences do. With neither ("- One. Two." or "- Yes. I know.") they are taken for what the
    rest of the book has more of, and the hyphen stays if that does not tell. "-- " does not start items of a list."""
    groups, group = [], []
    before = None  # the block before this one
    # what stands directly before each part of the book: an FB2 book is read by a library that does not tell
    earlier = {el: first for parent in (root.iter() if root is not None else ()) for first, el in zip(parent, parent[1:])}
    for block in blocks:
        follows = before is not None and earlier.get(block) is before
        text = "".join(block.itertext())
        if keep:
            text = one_space(SPACE_RUN.sub(" ", text))[0]
        elif fb2_rules.now().all_spaces:
            text = text.replace(extras.KEPT, "\xa0")
        starts = local(block.tag) not in ("td", "th") and DIALOGUE_DASH.match(text)
        if starts:
            if not (group and follows):
                group = []
                groups.append(group)
            group.append([block, text, len(starts.group(1))])
        elif group and follows and local(block.tag) == local(before.tag) == "v":
            group[-1][1] += " " + text  # the sentence goes on in the next line of verse
        else:
            group = []
        before = block
    spoken, unsure, seen = set(), [], collections.Counter()
    for group in groups:
        # A colon at the end tells nothing: "- Listen, - he said and read out:" or "- Fruit:".
        ended = [text for _, text, _ in group if SENTENCE_END.search(text) or text.rstrip().endswith(":")]
        bare = len(group) - len(ended)
        said = sum(1 for text in ended if SAID.search(text))
        asked = sum(1 for text in ended if ASKED.search(text))
        if len(group) > 1 and not said and all(text.rstrip().endswith("?") for text in ended) and not bare:
            # perhaps a list of questions
            kind = None
        elif said + asked > bare and 6 * (said + asked) >= len(group):  # not one "!" in a long list
            kind = True
        else:
            kind = False if bare else None
        if kind is None:
            unsure.append(group)
        else:
            seen[kind] += 1
        spoken.update(block for block, text, hyphens in group
                      if kind or (hyphens > 1 and re.search(r"[.!?…](?:\W|$)", text)))
    if seen[True] > seen[False]:
        spoken.update(block for group in unsure for block, _, _ in group)
    return spoken


def hyphens_to_dashes(whole, spoken, dash):
    """The hyphens used as dashes in whole, as changes for rewrite (see SPACED_DASH). spoken: whole starts a line
    of dialogue."""
    changes = [(found.start(1), found.end(1), dash) for found in SPACED_DASH.finditer(whole)]
    changes += [(found.start(), found.end(), "—") for found in JOINED_DASH.finditer(whole)]
    start = DIALOGUE_DASH.match(whole) if spoken else None
    if start:
        changes.append((start.start(1), start.end(1), dash))
    return changes


def tidy_blocks(root):
    """Repair three faults of the book's text, in place, and return what was repaired (a list of messages):
    a paragraph inside a paragraph becomes paragraphs one after another, parts with names that FB2 does
    not have (such as <div>) are read as their contents, and text that stands outside paragraphs, table
    cells or lines of verse gets one of its own, so nothing of it is lost. A book without such faults is
    not changed."""
    found = {"unknown": set(), "nested": False, "loose": False}
    for body in [el for el in root if local(el.tag) == "body"]:
        if any(local(el.tag) not in FB2_KNOWN or (local(el.tag) == "p" and is_holding_blocks(el))
               for el in body.iter()):
            tidy_children(body, found)
    for el in list(root.iter()):
        if local(el.tag) in BLOCK_HOLDERS and is_holding_text(el):
            found["loose"] = True
            wrap_text(el)
    messages = []
    if found["unknown"]:
        shown = ", ".join(f"<{n}>" for n in sorted(found["unknown"])[:5])
        messages.append(f"Parts of the book that do not exist in the FB2 format ({shown}) were read as ordinary text.")
    if found["nested"]:
        messages.append("Paragraphs nested in others were made separate.")
    if found["loose"]:
        messages.append("Text that was outside the paragraphs was put into separate paragraphs.")
    return messages


def is_holding_text(el):
    """True if text or its marks stand directly in el, which should hold blocks only."""
    name = local(el.tag)
    if (el.text or "").strip():
        return True
    for child in el:
        kind = local(child.tag)
        if (child.tail or "").strip() or kind in FB2_INLINE and kind != "image" \
                or kind in ("td", "th") and name != "tr" or kind == "tr" and name != "table":
            return True
    return False


def wrap_text(el):
    """Put what is_holding_text finds in el into paragraphs; in a table into cells and rows, in a stanza
    into lines."""
    name = local(el.tag)
    space = el.tag[:-len(name)]
    pieces = paragraphs(el, el.tag)
    if name in ("table", "tr", "stanza"):
        for piece in pieces:
            if local(piece.tag) == "p":
                piece.tag = space + ("v" if name == "stanza" else "td")
    elif name == "poem":  # its text is in stanzas
        for i, piece in enumerate(pieces):
            if local(piece.tag) == "p":
                piece.tag = space + "v"
                pieces[i] = ET.Element(space + "stanza")
                pieces[i].append(piece)
    rows, last = [], None  # cells outside a row, and rows outside a table, get one
    for piece in pieces:
        kind = local(piece.tag)
        if kind in ("td", "th") and name != "tr" or kind == "tr" and name != "table":
            if last is None:
                last = ET.Element(space + ("tr" if name == "table" else "table"))
                rows.append(last)
            if kind != "tr" and name != "table":
                if not len(last):
                    ET.SubElement(last, space + "tr")
                last[-1].append(piece)
            else:
                last.append(piece)
        else:
            rows.append(piece)
            last = None
    el[:] = rows
    el.text = None


def is_holding_blocks(el):
    return any(local(c.tag) in FB2_BLOCKS - FB2_INLINE for c in el)


def tidy_children(el, found):
    """Rebuild the children of el in one pass (so that very many of them take no long time)."""
    holder = local(el.tag) in TEXT_HOLDERS
    out = Content(el)
    for child in list(el):
        tidy_children(child, found)
        name = local(child.tag)
        tail, child.tail = child.tail, None
        if name not in FB2_KNOWN:
            found["unknown"].add(name)
            if holder:  # an inline mark: its text stays where it is
                out.splice(child)
            elif is_holding_blocks(child):  # a group of blocks: they take its place, loose text as paragraphs
                for piece in paragraphs(child, el.tag):
                    out.add(piece)
            else:  # text among the blocks: it becomes a paragraph
                child.tag = child.tag[:-len(name)] + "p" if child.tag.endswith(name) else "p"
                child.attrib.clear()
                out.add(child)
        elif name == "p" and not holder and is_holding_blocks(child):
            found["nested"] = True
            for piece in paragraphs(child, child.tag):
                out.add(piece)
        else:
            out.add(child)
        out.text(tail)
    out.finish()


class Content:
    """The new text and children of an element, collected in order."""

    def __init__(self, el):
        self.el, self.lead, self.children = el, el.text, []

    def add(self, child):
        self.children.append(child)

    def text(self, text):
        if not text:
            return
        if self.children:
            last = self.children[-1]
            last.tail = (last.tail or "") + text
        else:
            self.lead = (self.lead or "") + text

    def splice(self, child):
        self.text(child.text)
        for grandchild in list(child):
            tail, grandchild.tail = grandchild.tail, None
            self.add(grandchild)
            self.text(tail)

    def finish(self):
        self.el[:] = self.children
        self.el.text = self.lead


def paragraphs(el, tag):
    """The children of el as blocks one after another: its blocks as they are, and the text and inline
    marks between them as paragraphs (with the tag of a paragraph, tag)."""
    p_tag = tag[:-len(local(tag))] + "p" if "}" in tag else "p"
    pieces, current = [], None

    def text_piece():
        nonlocal current
        if current is None:
            current = ET.Element(p_tag)
            pieces.append(current)
        return current

    def add_text(text):
        if not (text or "").strip() and current is None:
            return
        piece = text_piece()
        if len(piece):
            piece[-1].tail = (piece[-1].tail or "") + (text or "")
        else:
            piece.text = (piece.text or "") + (text or "")
    add_text(el.text)
    for child in list(el):
        tail, child.tail = child.tail, None
        if local(child.tag) in NOT_INLINE or current is None and local(child.tag) == "image" and not (tail or "").strip():
            pieces.append(child)
            current = None
        else:
            text_piece().append(child)
        add_text(tail)
    return pieces


def unwrap(top, el):
    """Replace el, somewhere inside top, by its own content, with a space before and after it."""
    parent = next(p for p in top.iter() if el in list(p))
    index = list(parent).index(el)
    text = " " + (el.text or "")
    if index:
        prev = parent[index - 1]
        prev.tail = (prev.tail or "") + text
    else:
        parent.text = (parent.text or "") + text
    children = list(el)
    tail = " " + (el.tail or "")
    parent.remove(el)
    for offset, child in enumerate(children):
        parent.insert(index + offset, child)
    if children:
        children[-1].tail = (children[-1].tail or "") + tail
    elif index:
        parent[index - 1].tail = (parent[index - 1].tail or "") + tail
    else:
        parent.text = (parent.text or "") + tail


def is_word(src):
    """True for a Word file, which is read into an FB2 book."""
    return Path(src).suffix.lower() in WORD_SUFFIXES


def is_epub(src):
    """True for an EPUB book, which is converted to FB2 or, through FB2, to the other formats.
    A zip archive holding just one EPUB book counts as that book."""
    src = Path(src)
    if src.suffix.lower() == ".zip":
        books = zip_books(src)
        return len(books) == 1 and books[0].lower().endswith(".epub")
    return src.suffix.lower() == ".epub"


def is_kindle(src):
    """True for a Kindle book (.mobi, .prc, .azw, .azw3), which is converted like an EPUB book.
    A zip archive holding just one Kindle book counts as that book."""
    src = Path(src)
    if src.suffix.lower() == ".zip":
        books = zip_books(src)
        return len(books) == 1 and books[0].lower().endswith(KINDLE_SUFFIXES)
    return src.suffix.lower() in KINDLE_SUFFIXES


def is_kobo(src):
    """True for a Kobo book (.kepub.epub), which is read like any EPUB book. A zip archive holding just one Kobo
    book counts as that book."""
    src = Path(src)
    if src.suffix.lower() == ".zip":
        books = zip_books(src)
        return len(books) == 1 and books[0].lower().endswith(KOBO_ENDING)
    return src.name.lower().endswith(KOBO_ENDING)


def ending(fmt):
    """The end of the name of a file in the format fmt."""
    return KOBO_ENDING if fmt == "kepub" else "." + fmt


def format_of(path):
    """The format that the name of a result asks for ("" for .kepub alone, which no Kobo opens)."""
    name = Path(path).name.lower()
    return "kepub" if name.endswith(KOBO_ENDING) else Path(name).suffix.lstrip(".").replace("kepub", "")


def with_format(path, fmt):
    """path with the end of its name changed to that of the format fmt."""
    path = Path(path)
    if format_of(path) == "kepub":
        path = path.with_suffix("")
    return path.with_suffix(ending(fmt))


def is_ebook(src):
    """True for an EPUB or Kindle book: it becomes FB2, or through FB2 any of the other formats."""
    return is_epub(src) or is_kindle(src)


def zip_documents(path):
    """Names of the web pages, Markdown, text and RTF files inside the zip archive path; [] if it holds books."""
    path = Path(path)
    if path.suffix.lower() != ".zip" or not path.is_file() or zip_books(path):
        return []
    try:
        with open_zip(path) as zf:
            return [n for n in zf.namelist() if Path(n).suffix.lower() in DOCUMENT_KINDS
                    and not n.startswith(("/", "__MACOSX/")) and ".." not in n.split("/")
                    and ":" not in n and "\\" not in n]
    except (OSError, zipfile.BadZipFile):
        return []


def zip_document(path):
    """The name of the one web page, Markdown, text or RTF file inside the zip archive path, if it holds
    no books and just that one such file; otherwise None."""
    names = zip_documents(path)
    return names[0] if len(names) == 1 else None


def document_kind(src):
    """"html", "md", "txt" or "rtf" for a web page, Markdown, plain text or RTF file (also alone in a zip
    archive), otherwise None."""
    src = Path(src)
    if src.suffix.lower() == ".zip":
        inner = zip_document(src)
        return DOCUMENT_KINDS[Path(inner).suffix.lower()] if inner else None
    return DOCUMENT_KINDS.get(src.suffix.lower())


def is_document(src):
    """True for a web page, a Markdown, plain text or RTF file: it is read into an FB2 book, and becomes
    that book or, through it, any other format."""
    return document_kind(src) is not None


def kind_of(src):
    """The kind of a file that is first read into an FB2 book: "word", "epub", "kindle", "html", "md",
    "txt" or "rtf"; None for an FB2 book."""
    if is_word(src):
        return "word"
    if is_epub(src):
        return "epub"
    if is_kindle(src):
        return "kindle"
    return document_kind(src)


def is_other(src):
    """True for a Word file, an EPUB or Kindle book, a web page, a Markdown, text or RTF file: a file that
    is first read into an FB2 book."""
    return is_word(src) or is_ebook(src) or is_document(src)


def formats_for(src):
    """The formats src can become. A file that is read into an FB2 book can
    become that book or any other format except its own."""
    kind = kind_of(src)
    if kind is None:
        return FORMATS
    if kind == "kindle":  # an older one can become a newer one
        return KINDLE_FORMATS if Path(src).suffix.lower() == ".azw3" else ALL_FORMATS
    if Path(src).suffix.lower() in (".docm", ".dotx", ".dotm", ".fodt"):  # not quite a DOCX or ODT file
        return ALL_FORMATS
    own = "kepub" if is_kobo(src) else {"word": "docx"}.get(kind, kind)
    return tuple(f for f in ALL_FORMATS if f != own)


def books_for(books, fmt):
    """Those of many books that are converted to fmt: the others are in that format already. Without fmt, each has its own."""
    return [b for b in books if output_format(b, fmt) == fmt] if fmt else list(books)


def output_format(src, fmt):
    """The format of the result for src: fmt if src can become it, otherwise src's usual format
    (FB2 for any file that is read into an FB2 book, DOCX for an FB2 book)."""
    allowed = formats_for(src)
    return fmt if fmt in allowed else "fb2" if "fb2" in allowed else "docx"


def default_output(src, fmt=None):
    """Output path next to src, without the .fb2/.zip (or .fb3, .docx, .epub, .mobi...) extensions."""
    src = Path(src)
    fmt = output_format(src, fmt)
    return src.with_name(re.sub(r"(\.fb[23]|(?:\.kepub)?\.epub|\.mobi|\.prc|\.azw3?|\.html?|\.xhtml|\.md|\.markdown|\.txt|\.rtf|\.cbz|\.f?odt|\.pdf)?"
                                r"(\.zip)?$|\.doc[xm]?$", "", src.name,
                                count=1, flags=re.I)
                         + ending(fmt))


REGISTRY_PLACES = (  # (key, value) where Windows records LibreOffice's install; "" is the key's own value
    (r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe", ""),
    (r"SOFTWARE\LibreOffice\UNO\InstallPath", ""),
    (r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath", ""),
)


def registry_soffice():
    """LibreOffice's program as recorded in the Windows registry (for the whole computer or only for
    this user), for installs outside the usual folders; None elsewhere or if nothing is recorded."""
    try:
        import winreg
    except ImportError:
        return None
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for key, value in REGISTRY_PLACES:
            try:
                with winreg.OpenKey(root, key) as handle:
                    recorded = winreg.QueryValueEx(handle, value)[0]
            except OSError:
                continue
            if not isinstance(recorded, str) or not recorded.strip():
                continue
            path = Path(os.path.expandvars(recorded.strip().strip('"')))
            if path.is_dir():
                path = path / "soffice.exe"
            if path.name.lower() == "soffice.exe" and path.is_absolute() and path.is_file():
                return str(path)
    return None


def run_stoppable(cmd, env, timeout):
    """Run another program (LibreOffice, or this program as a reader of PDF files) and return its finished process, with its output as text.
    Cancel stops it at once: the program and every program it started are ended, and Cancelled is
    raised."""
    windows = sys.platform == "win32"
    process = subprocess.Popen(
        cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, errors="replace", env=env,
        stdin=subprocess.DEVNULL,  # a windowed .exe has no stdin
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0),
        start_new_session=not windows,  # its own process group, which can be ended as a whole
    )
    deadline = time.monotonic() + timeout
    try:
        while True:
            try:
                out, err = process.communicate(timeout=0.25)
                return subprocess.CompletedProcess(cmd, process.returncode, out, err)
            except subprocess.TimeoutExpired:
                fb2_cancel.check()
                if time.monotonic() > deadline:
                    raise subprocess.TimeoutExpired(cmd, timeout) from None
    except BaseException:
        end_program_tree(process)
        raise


def end_program_tree(process):
    """End process and the programs it started (soffice starts the office program itself)."""
    try:
        if sys.platform == "win32":
            taskkill = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "taskkill.exe"
            subprocess.run([str(taskkill), "/T", "/F", "/PID", str(process.pid)], stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL, timeout=30,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        else:
            os.killpg(process.pid, signal.SIGKILL)
    except (OSError, subprocess.SubprocessError):
        pass
    process.kill()  # in case the above was not possible
    try:
        process.communicate(timeout=10)
    except subprocess.TimeoutExpired:  # a program that left the group still holds the output open
        for pipe in (process.stdout, process.stderr):
            pipe.close()
        process.wait()


def find_soffice():
    """LibreOffice's program: first in the usual install folders, then where Windows records its
    install, then in the folders of the PATH. The current folder is never searched (Windows would
    otherwise look there first), so a program named soffice that happens to lie next to the books is
    never started."""
    for path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(path).is_file():
            return path
    recorded = registry_soffice()
    if recorded:
        return recorded
    folders = [d for d in os.environ.get("PATH", "").split(os.pathsep) if d and os.path.isabs(d)]
    names = ("soffice.exe", "soffice.com") if os.name == "nt" else ("soffice", "libreoffice")
    for name in names:
        for folder in folders:
            path = os.path.join(folder, name)
            if os.path.isfile(path) and os.access(path, os.X_OK):
                return path
    return None


def own_links(root):
    """Some programs write a link inside the book with the name of a file before it, such as "fb2://1/#n1": leave
    only "#n1", which every format understands."""
    links = [(a, key, value) for a in root.iter() if local(a.tag) == "a" for key, value in a.attrib.items()
             if local(key) == "href" and "#" in value.strip()[1:] and not WEB_LINK.match(value.strip())]
    if not links:
        return
    ids = {el.get("id") for el in root.iter() if el.get("id")}
    for a, key, value in links:
        place = value.strip().partition("#")[2]
        if place in ids:
            a.set(key, "#" + place)


def load_book(src, report=None):
    """Read and parse src (.fb2 or .fb2.zip); return the XML root."""
    try:
        raw = read_fb2(src)
        check_elements(raw, src)
        root = parse_fb2(raw, report)
        short_language(root)
        check_tree(root, src)  # a short tag such as <empty-line/> has one "<" sign only
        extras.drop(root)
        own_links(root)
        flatten_cells(root)
        for message in tidy_blocks(root):
            if report is not None:
                report.append(message)
        notes = by_rules(root)
        if report is not None:
            report += notes
        return root
    except TooManyElements as exc:
        raise ConversionError(str(exc)) from exc
    except (OSError, KeyError, EOFError, zipfile.BadZipFile, zlib.error,
            RuntimeError) as exc:  # RuntimeError: encrypted zip; zlib.error, EOFError: damaged zip
        raise ConversionError(f"Cannot read {src}: {read_problem(exc, src)}") from exc
    except (ET.ParseError, LookupError, ValueError) as exc:  # the last two: an encoding that cannot be read
        kind = Path(src).suffix.lower()
        if kind and kind not in (".fb2", ".zip", ".xml"):
            raise ConversionError(f"{src}: files of this type ({kind}) cannot be converted.") from exc
        raise ConversionError(f"{src} is not a valid FB2 file: {exc}") from exc


def word_book(src):
    """(FB2 tree, warnings) made from the Word file src."""
    from docx_to_fb2 import DocxError, docx_book
    try:
        return docx_book(src, __version__, INFO_LABELS)
    except (DocxError, TooManyElements) as exc:
        raise ConversionError(str(exc)) from exc
    except OSError as exc:
        raise ConversionError(f"Cannot read {src}: {read_problem(exc, src)}") from exc
    except MemoryError as exc:
        raise ConversionError(f"{src} is too large to convert: the computer ran out of memory.") from exc
    except RecursionError as exc:
        raise ConversionError(f"{src} is nested too deeply to convert.") from exc
    except Exception as exc:  # a damaged file can upset the Word reader in many unforeseen ways
        raise ConversionError(f"{src} is not a valid Word file: {type(exc).__name__}: {exc}") from exc


def ebook_data(src):
    """The bytes of an EPUB or Kindle book inside a zip archive, as a file object; None for a book
    that is a file of its own."""
    inside = zip_member(src)
    if inside is None and Path(src).suffix.lower() == ".zip":
        names = zip_books(src)
        inside = (Path(src), names[0]) if names else None
    if inside is None:
        return None
    archive, name = inside
    with open_zip(archive) as zf:
        if zf.getinfo(name).file_size > MAX_FB2_SIZE:
            raise ConversionError(f"{name} inside {archive} is too large to convert")
        return io.BytesIO(zf.read(name))


def epub_book(src):
    """(FB2 tree, warnings) made from the EPUB book src, which may also be inside a zip archive."""
    from epub_to_fb2 import EpubError, epub_book as read_epub
    return ebook(src, read_epub, EpubError, "EPUB book")


def kindle_book(src):
    """(FB2 tree, warnings) made from the Kindle book src, which may also be inside a zip archive."""
    from mobi_to_fb2 import MobiError, mobi_book
    return ebook(src, mobi_book, MobiError, "Kindle book")


def ebook(src, read, error, kind):
    try:
        return read(src, __version__, INFO_LABELS, data=ebook_data(src))
    except (error, TooManyElements) as exc:
        raise ConversionError(str(exc)) from exc
    except ConversionError:
        raise
    except MemoryError as exc:
        raise ConversionError(f"{src} is too large to convert: the computer ran out of memory.") from exc
    except RecursionError as exc:
        raise ConversionError(f"{src} is nested too deeply to convert.") from exc
    except (OSError, KeyError, EOFError, zipfile.BadZipFile, zlib.error,
            RuntimeError) as exc:  # RuntimeError: encrypted zip; zlib.error, EOFError: damaged zip
        raise ConversionError(f"Cannot read {src}: {read_problem(exc, src)}") from exc
    except Exception as exc:  # a damaged book can upset the reader in many unforeseen ways
        raise ConversionError(f"{src} is not a valid {kind}: {type(exc).__name__}: {exc}") from exc


def document_data(src):
    """The bytes of a web page, Markdown, text or RTF file inside a zip archive, as a file object; None for
    a file of its own."""
    inner = zip_document(src)
    if inner is None:
        return None
    with open_zip(src) as zf:
        if zf.getinfo(inner).file_size > MAX_FB2_SIZE:
            raise ConversionError(f"{inner} inside {src} is too large to convert")
        return io.BytesIO(zf.read(inner))


def document_book(src):
    """(FB2 tree, warnings) made from a web page, a Markdown, plain text or RTF file."""
    from html_to_fb2 import DocumentError, cbz_book, html_book, markdown_book
    kind = document_kind(src)
    if kind == "cbz":
        read = cbz_book
    elif kind == "txt":
        from txt_to_fb2 import txt_book as read
    elif kind == "rtf":
        from rtf_to_fb2 import rtf_book as read
    elif kind == "odt":
        from odt_to_fb2 import odt_book as read
    elif kind == "doc":
        from doc_to_fb2 import doc_book as read
    elif kind == "fb3":
        from fb3_to_fb2 import fb3_book as read
    elif kind == "pdf":
        from pdf_process import pdf_book
        read = functools.partial(pdf_book, run=run_stoppable)
    else:
        read = markdown_book if kind == "md" else html_book
    try:
        return read(src, __version__, INFO_LABELS, data=document_data(src))
    except (DocumentError, TooManyElements) as exc:
        raise ConversionError(str(exc)) from exc
    except ConversionError:
        raise
    except ImportError as exc:  # run from the source code without the Markdown package
        raise ConversionError("Reading Markdown files needs the Markdown package, which is not installed "
                              "(pip install markdown).") from exc
    except MemoryError as exc:
        raise ConversionError(f"{src} is too large to convert: the computer ran out of memory.") from exc
    except RecursionError as exc:
        raise ConversionError(f"{src} is nested too deeply to convert.") from exc
    except (OSError, zipfile.BadZipFile, zlib.error, RuntimeError) as exc:
        raise ConversionError(f"Cannot read {src}: {read_problem(exc, src)}") from exc
    except Exception as exc:  # a damaged file can upset the reader in many unforeseen ways
        raise ConversionError(f"{src} is not a valid {DOCUMENT_NAMES[kind]}: {type(exc).__name__}: {exc}") from exc


def fb2_source(src):
    """(FB2 tree, warnings) read from a Word file, an EPUB or Kindle book, a web page, or a Markdown,
    plain text or RTF file."""
    if is_epub(src):
        root, warnings = epub_book(src)
    elif is_kindle(src):
        root, warnings = kindle_book(src)
    elif is_document(src):
        root, warnings = document_book(src)
    else:
        root, warnings = word_book(src)
    try:
        check_tree(root, src)  # a plain text or RTF file, for example, has no markup to count first
    except TooManyElements as exc:
        raise ConversionError(str(exc)) from exc
    if kind_of(src) not in ("epub", "kindle", "fb3"):  # e-books name their authors themselves
        details_from_file_name(root, src)
    return root, warnings + by_rules(root, kind_of(src))


ONE_SPACE = ("epub", "kindle", "html", "pdf")  # these files show several ordinary spaces as one, or hold none


def by_rules(root, kind="fb2"):
    """Put the spaces of a book in order (see tidy_spaces) and apply the language and the replacements that the user has
    chosen. kind: what kind of file it was read from. Returns notes."""
    fb2_rules.set_language(root)
    keep = fb2_rules.now().all_spaces and kind not in ONE_SPACE
    if fb2_rules.now().all_spaces:
        trim_notes(root)
    if keep and kind in ("word", "fb2"):
        extras.free_kept(root)
    elif keep:  # the spaces that count are marked by now, the others only part words
        tidy_spaces(root, "keep", False)
        extras.change_sign(root, extras.KEPT, " ")
    tidy_spaces(root, keep=keep)
    try:
        made = fb2_replace.replace_in(root, run_stoppable)
    except fb2_replace.ReplaceError as exc:
        raise ConversionError(str(exc)) from exc
    if keep:
        harden_spaces(root)
    if made is None:
        return []
    if made and not keep:
        tidy_spaces(root, "keep", False)  # the spaces that stood around a text taken out
    return [f"Replacements made: {made}."]


FILE_NAME_PARTS = re.compile(r"^(.+?)\s+[-–—]\s+(.+)$")
NAME_WORD = re.compile(r"^(?:[A-ZÀ-ÞА-ЯЁІЇЄЎ][\w'’-]*\.?|[A-ZА-ЯЁ]\.(?:[A-ZА-ЯЁ]\.)*)$")
SURNAME_END = re.compile(r"(?:ов|ова|ев|ева|ёв|ин|ина|ын|ский|ская|цкий|цкая|ой|ых|их|енко|ук|юк)$")
GIVEN_NAMES = set("""Лев Иван Пётр Петр Александр Сергей Николай Михаил Фёдор Федор Антон Владимир Борис Алексей Андрей
    Дмитрий Юрий Виктор Василий Константин Евгений Максим Аркадий Илья Леонид Олег Павел Георгий Григорий Игорь Осип
    Даниил Вениамин Валентин Виталий Станислав Ярослав Вячеслав Генрих Эдуард Корней Самуил Венедикт Варлам Велимир
    Анна Мария Марина Анастасия Ольга Татьяна Елена Наталья Людмила Ирина Екатерина Светлана Зинаида Вера Надежда
    Любовь Галина Валентина Нина Белла Агния Лидия Дина Виктория Юлия Ксения""".split())


def authors_in(text):
    """The person names in text such as "Лев Толстой", "Толстой Лев", "Doyle, Arthur Conan" or "Ильф И., Петров Е.",
    as "First Last"; [] unless every part reads as a name of two to four words."""
    parts = [p.strip() for p in re.split(r";|&| и | and ", text) if p.strip()]
    if len(parts) == 1 and text.count(",") == 1 and len(text.split(",")[0].split()) == 1:
        last, first = (p.strip() for p in text.split(","))  # "Doyle, Arthur Conan"
        parts = [f"{first} {last}"]
    else:
        parts = [q.strip() for p in parts for q in p.split(",") if q.strip()]
    names = []
    for part in parts:
        words = part.split()
        if not 2 <= len(words) <= 4 or not all(NAME_WORD.match(w) for w in words):
            return []
        given_last = words[-1] in GIVEN_NAMES and words[0] not in GIVEN_NAMES
        surname_first = SURNAME_END.search(words[0].lower()) and not SURNAME_END.search(words[-1].lower()) \
            and words[0] not in GIVEN_NAMES
        if given_last or surname_first or all(w.endswith(".") for w in words[1:]):  # "Толстой Лев", "Ильф И."
            words = words[1:] + words[:1]
        names.append(" ".join(words))
    return names


def details_from_file_name(root, src):
    """Authors and title from a file name such as "Лев Толстой - Анна Каренина.docx", the way this program names
    its own results and many libraries name their files, when the file itself names no author and its title is
    only the file name."""
    info = find(root, "description", "title-info")
    title = find(info, "book-title") if info is not None else None
    if title is None or (title.text or "").strip() != Path(src).stem.strip():
        return
    people = [p for p in info if local(p.tag) == "author"]
    if any(plain_text(p).strip() not in ("", "Unknown") for p in people):
        return
    match = FILE_NAME_PARTS.match(Path(src).stem.strip())
    names = authors_in(match.group(1)) if match else []
    if not names or not match.group(2).strip():
        return
    ns = root.tag[:root.tag.index("}") + 1] if root.tag.startswith("{") else ""
    at = list(info).index(people[0]) if people else 0
    for p in people:
        info.remove(p)
    for n, name in enumerate(names):
        words = name.split()
        author = info.makeelement(ns + "author", {})
        for tag, value in (("first-name", words[0]), ("middle-name", " ".join(words[1:-1])), ("last-name", words[-1])):
            if value:
                part = author.makeelement(ns + tag, {})
                part.text = value
                author.append(part)
        info.insert(at + n, author)
    title.text = match.group(2).strip()


# Notes that tell of lost text. They are shown before the others, under a heading of their own.
LOST_TEXT = re.compile("|".join((
    r"(Page \".*\": )?A part of the page is too large to be read, so some of its text may be missing\.",
    r"Page \".*\" (unpacks to far more than its size|could not be read \(.*\)), so it was left out.*",
    r"\d+ page\(s\) are not stored in the book, so their text is missing: .*",
    r"\d+ part\(s\) of the book's text are damaged, so some text is missing\.",
    r"The PDF file is damaged: some of its text or pictures may be missing\.",
    r"Damaged page\(s\) could not be read: .*",
    r"The document has too many comments in the margin\. Comments left out: .*",
    r"Page\(s\) with too many comments, marks or form fields to keep them all: .*",
    r"\d+ letter\(s\) of text written sideways were left out\.")), re.S)


# The note that the whole result is only pictures of pages. It is shown before all others, as a warning.
ONLY_PICTURES = re.compile(r"This PDF file (is a scan|holds no letters): .* The pages are kept as pictures .*", re.S)


def only_pictures(notes):
    """True if one of the notes tells that the result has no text, only pictures of the pages."""
    return any(ONLY_PICTURES.fullmatch(note) for note in notes)


def lost_and_other(notes):
    """(the notes that tell of lost text, the other notes)."""
    lost = [note for note in notes if LOST_TEXT.fullmatch(note)]
    return lost, [note for note in notes if not LOST_TEXT.fullmatch(note)]


def print_notes(notes):
    """Write the notes about a converted file to the terminal, those about lost text first."""
    made, notes = fb2_replace.taken_from(notes)
    if made is not None:
        print(f"Replacements made: {made}.", file=sys.stderr)
    notes = sorted(notes, key=lambda note: not ONLY_PICTURES.fullmatch(note))
    lost, other = lost_and_other(notes)
    if lost:
        print("Some text is missing:", file=sys.stderr)
    for note in lost + other:
        print(f"Warning: {note}", file=sys.stderr)


def convert_file(src, out, footnotes=True, toc=True, report=None, options=None, root=None, leftovers=True):
    """Convert src (.fb2 or .fb2.zip) to out; the format follows out's extension.
    A Word file, an EPUB or Kindle book, a web page, a Markdown, text or RTF file is read into an FB2
    book; it is saved as that book (options do not apply), or converted from it to the other formats
    with the options.
    A Markdown file (.md) gets its pictures in a folder next to it, named like it with "_files" added.

    If report is a list, plain-language warnings (such as pictures left out) are added to it; without it they
    are printed. leftovers=False looks for no folders of unfinished conversions.

    options (an Options) holds all settings. Without it, footnotes=False keeps notes a
    separate section at the end, as in version 0.2.0, and toc=False adds no table of contents.
    root, if given, is the already parsed book, so src is not read again.
    """
    if options is None:
        options = Options(footnotes=footnotes, toc=toc)
    if report is None:
        report = []
        try:
            return convert_file(src, out, report=report, options=options, root=root, leftovers=leftovers)
        finally:
            print_notes(report)
    src, out = Path(src), Path(out)
    if os.path.exists(out) and out.resolve() == src.resolve():
        raise ConversionError("The output file must not be the input file.")
    # The result is first written under a temporary name and only then given its real name. So a failed
    # conversion never leaves a half-written file, and a file of the same name that is being replaced
    # stays as it was until the new one is complete. The temporary file is in a new folder of its own
    # inside the result's folder (so it is on the same disk), which only this program creates and, on
    # Linux and macOS, only its user can enter: nobody can put a link there that would make the program
    # write somewhere else.
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        work = Path(tempfile.mkdtemp(prefix=WORK_PREFIX, dir=out.parent))
    except OSError as exc:
        raise ConversionError(f"{out} could not be saved: {file_problem(exc, out)}") from exc
    part = work / f"result.part{KOBO_ENDING if format_of(out) == "kepub" else out.suffix}"
    part_files = part.with_name(part.stem + "_files")  # the pictures of a Markdown file
    IN_PROGRESS.add(part)
    kept = False  # the folder holds the only copy of the earlier result
    try:
        with (fb2_encoding.using(options.input_encoding), fb2_changes.using(options.deleted_text),
              fb2_rules.using(options.rules()), pdf_pages.using(options.pdf_pages),
              tidying(options.punctuation_spaces, options.dashes)):
            write_result(src, part, options, report, root, final=out)
        if not part.is_file():
            raise ConversionError(f"{out} could not be saved: the finished file disappeared before it got its name. "
                                  f"An antivirus program may have removed it.")
        fb2_cancel.last_check()  # a result that is not wanted any more does not take the place of an earlier one
        put_in_place(part, out, part_files)
    except EarlierKept:
        kept = True
        raise
    except MemoryError as exc:
        raise ConversionError(f"{src} is too large to convert: the computer ran out of memory.") from exc
    except OSError as exc:  # writing the result: the disk, the folder or the file refused
        if exc.filename is not None and str(exc.filename) == str(src):
            raise ConversionError(f"Cannot read {src}: {file_problem(exc, src)}") from exc
        raise ConversionError(f"{out} could not be saved: {file_problem(exc, out)}") from exc
    finally:
        if kept or remove_part(part):
            IN_PROGRESS.discard(part)
    if leftovers:
        report.extend(leftover_notes(out.parent))
    return out


IN_PROGRESS = set()  # temporary names of results being written, for clearing up after Cancel
WORK_PREFIX = "~konvertum-"  # the folders of unfinished results
LEFTOVER_AGE = 600  # seconds: a work folder untouched for this long belongs to no running conversion
NOTED_LEFTOVERS = set()  # leftover work folders already named, so a batch names each only once


def leftover_notes(folder):
    """Notes about work folders that an unfinished conversion (a power cut, a crash) left in folder.
    Such a folder may hold an earlier version of a result, so it is named, never removed."""
    notes = []
    try:
        found = sorted(p for p in Path(folder).iterdir() if p.name.startswith(WORK_PREFIX))
    except OSError:
        return notes
    for work in found:
        try:
            if not work.is_dir() or work.is_symlink() or time.time() - work.stat().st_mtime < LEFTOVER_AGE:
                continue
        except OSError:
            continue
        key = str(work.resolve())
        if key in NOTED_LEFTOVERS:
            continue
        NOTED_LEFTOVERS.add(key)
        notes.append(f'An unfinished conversion (for example during a power cut) left the folder "{work.name}" '
                     f'in {work.parent}. It may hold an earlier version of a result: look inside, keep what you '
                     f'need, then delete the folder.')
    return notes


LINK_TAGS = (0xA0000003, 0xA000000C)  # Windows reparse tags of a junction (mount point) and of a symbolic link


def is_link(path):
    """True for a link to another place: a symbolic link, or on Windows also a junction, which every
    Python version can tell here (os.path.isjunction exists only from Python 3.12). Other marks of the
    same kind, such as those of OneDrive files kept only online, do not make a file a link."""
    try:
        info = os.lstat(path)
    except OSError:
        return False
    if stat.S_ISLNK(info.st_mode):
        return True
    if not getattr(info, "st_file_attributes", 0) & getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x400):
        return False
    tag = getattr(info, "st_reparse_tag", None)
    return tag is None or tag in LINK_TAGS


def put_in_place(part, out, part_files):
    """Give the finished result part, and the pictures of a Markdown file in part_files, their real
    names. The pictures come first, so the Markdown file never points to pictures that are not there
    yet. Pictures of an earlier result with the same names are set aside first; if any step fails, the
    new pictures go back and the earlier ones are put back, so the earlier Markdown file and its
    pictures stay together as they were. Other files in the pictures folder are never touched. Cancel
    does not interrupt this step (see fb2_cancel.last_check)."""
    placed, kept = [], []  # new pictures put in place; earlier pictures set aside
    target = out.with_name(out.stem + "_files")
    old = part.with_name("earlier_files")
    try:
        if part_files.is_dir():
            if is_link(target) or (target.exists() and not target.is_dir()):
                raise ConversionError(f"{target} is not an ordinary folder (it may be a link to another "
                                      f"place), so the pictures were not put there.")
            target.mkdir(exist_ok=True)
            old.mkdir(exist_ok=True)
            for picture in sorted(part_files.iterdir()):
                dest = target / picture.name
                if os.path.lexists(dest):
                    os.replace(dest, old / picture.name)
                    kept.append(picture.name)
                os.replace(picture, dest)
                placed.append(picture.name)
        if part.exists():
            try:
                os.replace(part, out)
            except PermissionError:
                # Windows cannot replace a file that another program holds open (it can still be
                # written into, as earlier versions did); the new result is complete, so copy it in.
                # A link is never written through: that would change the file it points to instead.
                if is_link(out):
                    raise ConversionError(f"{out} is a link to another file and could not be replaced, "
                                          f"so the result was not saved.") from None
                copy_over(part, out)
    except BaseException:
        for name in reversed(placed):
            try:
                os.replace(target / name, part_files / name)
            except OSError:
                pass
        for name in kept:
            try:
                os.replace(old / name, target / name)
            except OSError:
                pass
        raise


def too_long_for_windows(path):
    """True for a path so long that Windows may say it does not exist: 260 characters with the end mark, or
    248 for a folder."""
    return path is not None and len(os.path.abspath(os.fspath(path))) >= 248


def file_problem(exc, path=None):
    """What went wrong with a file, in plain words, for the OSError exc; path is the file, if exc may not name it."""
    import errno
    win = getattr(exc, "winerror", None)
    if win in (32, 33):
        return "it is open in another program (for example Word). Close it there and convert again."
    missing = win in (2, 3) or win is None and sys.platform == "win32" and exc.errno == errno.ENOENT
    if win == 206 or exc.errno == errno.ENAMETOOLONG or missing and any(
            too_long_for_windows(p) for p in (path, exc.filename, exc.filename2) if not isinstance(p, int)):
        return "the folder path and the name together are too long for Windows. Choose a shorter name or folder."
    if win in (362, 388) or win is not None and 360 <= win <= 399:
        return "the folder is kept by a cloud service (such as OneDrive) that is not running or not reachable."
    if exc.errno == errno.ENOSPC or win == 112:
        return "the disk is full."
    if exc.errno in (errno.EACCES, errno.EPERM) or win == 5:
        return "access was refused (the folder may be read-only or protected, or the file may be open in " \
               "another program)."
    if exc.errno == errno.EROFS:
        return "the disk or folder can only be read, not written."
    return exc.strerror or str(exc)


def read_problem(exc, src):
    """What went wrong while src was read: a problem of the disk or folder in plain words, others as they are."""
    return file_problem(exc, src) if isinstance(exc, OSError) and exc.errno else exc


class EarlierKept(ConversionError):
    """The earlier result could not be put back. Its copy stays in the work folder, which the message names."""


def copy_over(part, out):
    """Copy part into the existing file out. If the copy fails half way, out gets its earlier
    contents back from a copy made first, so it is never left cut off."""
    try:
        with open(out, "r+b"):  # opened for writing only to check; nothing is changed yet
            pass
    except PermissionError:
        raise ConversionError(f"{out} is open in another program (for example Word). Close it there and "
                              f"convert again.") from None
    if os.stat(out).st_nlink > 1:  # the same file under another name too (a hard link), maybe the book itself
        raise ConversionError(f"{out} is the same file as another one on the disk (a hard link) and could not be "
                              f"replaced, so the result was not saved.")
    backup = part.with_name(f"earlier{out.suffix}")  # in the result's own temporary folder
    shutil.copyfile(out, backup)  # should this fail, out is still untouched
    try:
        shutil.copyfile(part, out)
    except BaseException:
        try:
            shutil.copyfile(backup, out)
        except BaseException:
            raise EarlierKept(f"{out} could not be replaced, and its earlier contents could not be put back; "
                              f"they are kept in {backup}") from None
        remove_backup(backup)
        raise
    remove_backup(backup)


def remove_backup(backup):
    """Remove the copy of the earlier contents. If that is refused (a virus scanner may be reading it), the
    result is saved all the same; the copy then goes with its folder, or stays there."""
    try:
        backup.unlink()
    except OSError:
        pass


def remove_part(part):
    """Remove a temporary result with its folder and pictures; True if nothing is left of them."""
    work = Path(part).parent
    try:
        if work.name.startswith(WORK_PREFIX):
            shutil.rmtree(work)
        else:  # a result of an older version, named ~XXXXXXXX.part.docx next to the real one
            part = Path(part)
            part_files = part.with_name(part.stem + "_files")
            if part.exists():
                part.unlink()
            if part_files.is_dir():
                shutil.rmtree(part_files)
    except FileNotFoundError:
        return True
    except OSError:
        return False
    return True


def base_look(options, root, fmt):
    """The options with the font and text size of the document itself, where the user has chosen none. A font or size that the
    user has chosen takes the place of all those in the book root; larger and smaller text stays larger and smaller. An e-book
    that is made from a document names no font for its ordinary text: that is for the e-reader to choose."""
    font, size = extras.family(root.get(extras.FONT)), extras.own_size(root)
    chosen = options.size_chosen or options.font_size != DEFAULT_FONT_SIZE
    extras.user_letters(root, bool(options.font), options.font_size / (size or 12) if chosen else 1)
    extras.settle_headings(root)
    if font and not options.font and not (options.text_look == "documents" and fmt in ("epub", "kepub", "azw3")):
        options = dataclasses.replace(options, font=font)
    if size and not chosen:
        options = dataclasses.replace(options, font_size=size)
    return options


def base_page(options, root):
    """Put the paper size and the margins that the user has chosen in the place of those of the document root."""
    size, margin = (tuple(side * 72 / 2.54 for side in PAPER_SIZES[options.paper]), options.margins * 72 / 2.54)
    extras.user_paper(root, size if options.paper_chosen or options.paper != Options.paper else None,
                      margin if options.margins_chosen or options.margins != Options.margins else None)


BOOK_KINDS = (None, "fb3", "epub", "kindle", "cbz")  # what kind_of gives for books; any other file is a document


def document_of(src):
    """What extras.DOCUMENT is to say of the file src: "office", "file", or "" for a book."""
    kind = kind_of(src)
    return "" if kind in BOOK_KINDS else "office" if kind in WORD_PROCESSOR_KINDS else "file"


def keeps_look(options, src, fmt=""):
    """True if the colours, fonts and text sizes of the file src are to be kept in a result of the kind fmt."""
    return options.text_look == "all" or options.text_look == "documents" and (
        kind_of(src) in WORD_PROCESSOR_KINDS or kind_of(src) == "pdf" and fmt in extras.WITH_PLACES)


COMMENTS_LEFT_OUT = re.compile(r"The document has (\d+ comment\(s\)|too many comments) in the margin\. .*", re.S)


def is_wanted_loss(text, options):
    """True if the note tells only that something was left out that the user has chosen to leave out."""
    from pdf_process import HEADS_LEFT_OUT
    return not options.headers and text in (HEADS_LEFT_OUT, extras.TOO_MANY_HEADS) or \
        not options.comments and COMMENTS_LEFT_OUT.fullmatch(text) is not None


def write_result(src, out, options, report, root, final=None):
    """The work of convert_file; the result is written to out."""
    fmt = format_of(out)
    if is_other(src):
        if fmt not in formats_for(src):
            allowed = formats_for(src)
            names = [{"md": "Markdown"}.get(f, f.upper()) for f in allowed]
            ends = [ending(f) for f in allowed]
            name = DOCUMENT_NAMES[kind_of(src)]
            article = "An" if name[0] in "AEIOURaeiou" else "A"
            raise ConversionError(f"{article} {name} can be converted to {', '.join(names[:-1])} or {names[-1]}; "
                                  f"the result's name must end in {', '.join(ends[:-1])} or {ends[-1]}.")
        look = keeps_look(options, src, fmt)
        maker = {"rtf": options.rtf_maker, "epub": options.epub_maker, "pdf": options.pdf_maker}.get(fmt)
        with extras.using("libreoffice" if maker == "libreoffice" else fmt, look, options.document_page,
                          "" if fmt == "fb2" else document_of(src),
                          ["heads"] * (not options.headers) + ["comments"] * (not options.comments)) as reading:
            root, warnings = fb2_source(src)
            reading.mark(root)
        warnings = [text for text in warnings if not is_wanted_loss(text, options)]
        if fmt == "txt" and only_pictures(warnings):
            raise ConversionError(f"{src} holds only pictures of its pages and no text, so it cannot be saved as TXT. In the other "
                                  f"formats, the pages are kept as pictures.")
        base_page(options, root)
        if look:
            extras.readable(root)
            options = base_look(options, root, fmt)
        if fmt not in ("txt", "fb2") and extras.wants_contents(root, options):  # the result has a table of contents of its own
            from pdf_process import CONTENTS_LEFT_OUT
            warnings = [text for text in warnings if text != CONTENTS_LEFT_OUT]
        if report is not None:
            report.extend(warnings)
        if fmt == "fb2":
            if options.all_spaces:
                extras.show_kept(root, fmt)
            tidy_pictures(root)
            if options.picture_limit:
                reduce_pictures(root, options.picture_limit)
            out.parent.mkdir(parents=True, exist_ok=True)
            from docx_to_fb2 import write_fb2
            write_fb2(root, out)
            return out
    if fmt not in FORMATS:
        raise ConversionError(f"Unsupported output format {out.suffix!r}; use .epub, .kepub.epub, .azw3, "
                              ".docx, .odt, .rtf, .pdf, .txt, .html or .md")
    if root is None:
        root = load_book(src, report)
    if options.all_spaces:
        extras.show_kept(root, fmt)
    tidy_pictures(root)
    comic = []
    if options.comic_pages and fmt == "pdf" and options.pictures and is_other(src) and kind_of(src) == "cbz":
        from fb2_comic import comic_pages, write_comic
        comic = comic_pages(root)  # measured before the pictures are reduced
    if options.picture_limit and options.pictures and fmt != "txt":
        reduce_pictures(root, options.picture_limit)
    if comic:
        out.parent.mkdir(parents=True, exist_ok=True)
        warnings = write_comic(root, comic, out, options)
        if warnings is not None:
            if report is not None:
                report.extend(warnings)
            return out
    if fmt in ("docx", "odt", "rtf", "pdf") and options.footnotes:
        extras.place_notes(root, options.notes)
    if (fmt in ("kepub", "azw3", "txt", "html", "md") or (fmt == "epub" and options.epub_maker == "builtin")
            or (fmt == "pdf" and options.pdf_maker == "builtin")):
        if fmt == "txt":
            from fb2_text import write_text as write
        elif fmt == "kepub":
            from fb2_kobo import write_kobo as write
        elif fmt == "azw3":
            from fb2_kindle import write_kindle as write
        elif fmt == "html":
            from fb2_html import write_html as write
        elif fmt == "md":
            from fb2_markdown import write_markdown

            def write(root, out, options):
                return write_markdown(root, out, options, final=final)
        elif fmt == "pdf":
            try:
                from fb2_pdf import write_pdf as write
            except ImportError as exc:  # run from the source code without the ReportLab package
                raise ConversionError(
                    "Making PDF files needs the ReportLab package, which is not installed (pip install "
                    "reportlab). Or choose LibreOffice: --pdf-maker libreoffice (in the interface: Settings).") from exc
        else:
            from fb2_epub import write_epub as write
        out.parent.mkdir(parents=True, exist_ok=True)
        try:
            warnings = write(root, out, options)
        except RecursionError as exc:
            raise ConversionError(f"{src} is nested too deeply to convert.") from exc
        except RepeatedPictures as exc:
            raise ConversionError(str(exc)) from exc
        if report is not None:
            report.extend(warnings)
        return out
    try:
        # E-book readers show their own table of contents, so EPUB gets none in the text.
        converter = Converter(root, options=dataclasses.replace(options, toc=options.toc and fmt != "epub"))
        doc = converter.convert()
        if report is not None:
            report.extend(converter.warnings)
    except RecursionError as exc:
        raise ConversionError(f"{src} is nested too deeply to convert.") from exc
    out.parent.mkdir(parents=True, exist_ok=True)
    if fmt == "docx":
        doc.save(out)
        return out
    if fmt == "odt":
        from fb2_odt import write_odt
        write_odt(doc, out, __version__)
        return out
    if fmt == "rtf" and options.rtf_maker == "builtin":
        from fb2_rtf import write_rtf
        try:
            write_rtf(doc, out)
        except RepeatedPictures as exc:
            raise ConversionError(str(exc)) from exc
        return out

    soffice = find_soffice()
    if soffice is None:
        hint = (f" Or let this program make the {fmt.upper()} file itself: --{fmt}-maker builtin "
                f"(in the interface: Settings)." if fmt in ("pdf", "epub", "rtf") else "")
        raise ConversionError(f"{fmt.upper()} output needs LibreOffice, which was not found. "
                              f"It is free: {LIBREOFFICE_URL}" + hint)
    with tempfile.TemporaryDirectory() as tmp:
        tmp_docx = Path(tmp) / "book.docx"
        doc.save(tmp_docx)
        cmd = [
            soffice,
            f"-env:UserInstallation={(Path(tmp) / 'profile').as_uri()}",  # works even if LibreOffice is open
            "--headless", "--convert-to", fmt, "--outdir", tmp, str(tmp_docx),
        ]
        try:
            result = run_stoppable(cmd, outside_environment(), timeout=300)
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise ConversionError(f"LibreOffice failed: {exc}") from exc
        produced = Path(tmp) / f"book.{fmt}"
        if not produced.exists():
            details = (result.stderr or result.stdout).strip()
            raise ConversionError(f"LibreOffice could not create the {fmt.upper()} file. {details}")
        shutil.move(str(produced), str(out))
    return out


# ---------- many books at once ----------
NAME_PATTERNS = (  # offered in the window; {file} keeps the input file's name
    "{file}",
    r"{last} {first}\{title}",
    "{last} {first} - {title}",
    r"{series}\{number} {title}",
)
NAME_FIELDS = ("file", "title", "author", "first", "middle", "last", "series", "number")
UNSAFE_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
RESERVED_NAMES = re.compile(r"^(con|prn|aux|nul|conin\$|conout\$|com[1-9¹²³]|lpt[1-9¹²³])(\..*)?$", re.I)
MAX_NAME_PART = 100


# Every kind of file the program reads, and the names of its files; folders are searched for the kinds chosen.
FILE_KINDS = {
    "fb2": (".fb2", ".zip"), "fb3": (".fb3",), "epub": (".epub",), "kindle": KINDLE_SUFFIXES, "cbz": (".cbz",),
    "word": WORD_SUFFIXES + (".doc",),  # not .dot, which other programs use for drawings
    "odt": (".odt", ".fodt"), "rtf": (".rtf",), "pdf": (".pdf",),
    "txt": (".txt",), "html": (".html", ".htm", ".xhtml"), "md": (".md", ".markdown"),
}
TEMPORARY_NAME = re.compile(r"^~\$|^~[0-9a-f]{8}\.part\.")  # Word's lock files, unfinished results of 0.18.0


def inside_folder(path, root):
    """True for a file found in the folder root that really is in it: links to files elsewhere on the
    computer are skipped, so that converting a folder never reads files outside it."""
    try:
        if path.is_symlink() or not path.is_file():
            return False
        path.resolve().relative_to(root)  # ValueError if it is outside root
        return True
    except (OSError, ValueError):
        return False


class TooManyFiles(Exception):
    """More files were found than may be converted at once."""


def files_in(folder, subfolders, unread):
    """Every file in folder, and in its subfolders if asked for, one by one, so that the search can stop at any
    moment. Links to other folders (Windows junctions too) are not followed, and the program's own unfinished folders are passed over.
    Folders that cannot be opened are added to unread, as in find_books."""
    def refused(exc):
        unread.append((Path(exc.filename), file_problem(exc)))

    for place, inner, names in os.walk(folder, onerror=refused):
        fb2_cancel.check()
        inner[:] = [d for d in inner if not d.startswith(WORK_PREFIX)
                    and not is_link(os.path.join(place, d))] if subfolders else []
        for name in names:
            yield Path(place, name)


def find_books(paths, kinds=("fb2",), subfolders=True, limit=None, unread=None):
    """The book files among paths; folders are searched, with their subfolders. In folders, only files of
    the kinds (names in FILE_KINDS) are found. A zip archive counts as an FB2 book; without that kind, the
    EPUB or Kindle books in it are found if their kind is asked for. With a limit, TooManyFiles is raised as
    soon as more files than that are found, so that a whole disk chosen by mistake is not searched to its end.
    unread, if given, is a list that gets (path, problem) for each folder and file that could not be opened."""
    unread = [] if unread is None else unread

    def count(books):
        if limit is not None and len(books) > limit:
            raise TooManyFiles(limit)

    suffixes = {suffix for kind in kinds for suffix in FILE_KINDS[kind]}
    packed = tuple(s for kind in ("epub", "kindle") if kind in kinds for s in FILE_KINDS[kind])
    suffixes |= {".zip"} if packed else set()
    others = any(kind != "fb2" for kind in kinds)
    books = []
    for path in map(Path, paths):
        if path.is_dir():
            root = path.resolve()
            found = []
            for p in files_in(path, subfolders, unread):
                fb2_cancel.check()
                if p.suffix.lower() not in suffixes or others and TEMPORARY_NAME.match(p.name):
                    continue
                if inside_folder(p, root):
                    found.append(p)
                    count(found)
                    continue
                try:
                    os.lstat(p)  # a link that leads elsewhere is there, a file with too long a path is not
                except OSError as exc:
                    unread.append((p, file_problem(exc, p)))
            found.sort()
        else:
            found = [path]
        for book in found:  # a zip archive with several books counts like a folder
            fb2_cancel.check()
            names = zip_books(book)
            if path.is_dir() and "fb2" not in kinds and book.suffix.lower() == ".zip":
                wanted = [n for n in names if n.lower().endswith(packed)]
                books += [book] if wanted and len(names) == 1 else [book / n for n in wanted]
            else:
                books += [book / n for n in names] if len(names) > 1 else [book]
            count(books)
    seen, unique = set(), []
    for book in books:
        key = book.resolve()
        if key not in seen:
            seen.add(key)
            unique.append(book)
    return unique


def safe_part(text):
    """One folder or file name made safe for Windows, Linux and macOS."""
    text = WHITESPACE.sub(" ", UNSAFE_CHARS.sub("_", text)).strip().rstrip(". ")
    text = text[:MAX_NAME_PART].rstrip(". ")
    if text in ("", ".", "..") or set(text) <= {"_", " "}:
        return ""
    return "_" + text if RESERVED_NAMES.match(text) else text


class Missing(str):
    """A detail that the book does not have: marked in the name, so that the signs around it can go too."""

    def __format__(self, spec):
        return format("", spec) if spec else "\x00"


def without_gaps(text):
    """One folder or file name without the signs left around missing details (\\x00):
    "Smith John - " without a title is "Smith John", and "My series (, 1)" is "My series (1)"."""
    if "\x00" not in text:
        return text
    text = re.sub(r"[#№]\s*\x00", "\x00", text)
    text = re.sub(r"([(\[])(?:\s*\x00[\s,;:.–—-]*)+", r"\1", text)  # just after an opening bracket
    text = re.sub(r"(?:[\s,;:.–—-]*\x00\s*)+([)\]])", r"\1", text)  # just before a closing one
    text = re.sub(r"\(\s*\)|\[\s*\]", "\x00", text)
    text = re.sub(r"^(?:\s*\x00[\s,;:.–—-]*)+", "", text)
    text = re.sub(r"(?:[\s,;:.–—-]*\x00\s*)+$", "", text)
    text = re.sub(r"[\s,;:.–—-]*\x00(?=\s*[,;:.–—-])", "", text)  # of the signs on both sides, one stays
    return re.sub(r"\x00\s*", "", text)


AUTHOR_FIELDS = {"author", "first", "middle", "last"}


def names_author(pattern):
    """True if the name pattern uses the author."""
    try:
        return any(field is not None and re.split(r"[.\[!:]", field)[0] in AUTHOR_FIELDS
                   for _, field, _, _ in string.Formatter().parse(pattern))
    except ValueError:  # not a valid pattern: name_from_pattern reports it
        return False


def without_author(details):
    """True if the details of a book name no author."""
    return not any(map(full_name, details["authors"]))


def name_from_pattern(pattern, src, details, tidy=False):
    r"""Relative output path (without extension) for a book, from a pattern such as
    r"{last} {first}\{title}". Unknown details become empty; "\" or "/" make folders.
    With tidy, the signs around unknown details are left out too."""
    first = details["authors"][0] if details["authors"] else {}
    values = {
        "file": default_output(src, "x").stem,
        "title": details["title"],
        "first": first.get("first", ""),
        "middle": first.get("middle", ""),
        "last": first.get("last", "") or first.get("nickname", ""),
        "series": details["series"],
        "number": details["number"],
    }
    values["author"] = " ".join(v for v in (values["last"], values["first"]) if v)
    # A "/" or "\" in the book's own details ("Poems / Стихи", "Part 1/2") is part of the name: only the
    # pattern's own ones make folders.
    values = {k: re.sub(r"[\\/]", "-", v) if isinstance(v, str) else v for k, v in values.items()}
    if tidy:
        values = {k: v if v else Missing() for k, v in values.items()}
    try:
        text = pattern.format_map(values)
    except (KeyError, ValueError, IndexError, AttributeError) as exc:
        raise ConversionError(
            f"The name pattern {pattern!r} is not valid. Use the fields "
            + ", ".join("{" + f + "}" for f in NAME_FIELDS) + ".") from exc
    parts = [safe_part(without_gaps(p)) for p in re.split(r"[\\/]", text)]
    parts = [p for p in parts if p]
    if not parts:
        return Path(values["file"])
    return Path(*parts)


NO_DETAILS = {"title": "", "authors": [], "series": "", "number": ""}


def needs_details(pattern):
    """True if the name pattern uses details of the book, not only the name of its file."""
    try:
        return any(field is not None and re.split(r"[.\[!:]", field)[0] != "file"
                   for _, field, _, _ in string.Formatter().parse(pattern))
    except ValueError:  # not a valid pattern: name_from_pattern reports it
        return True


def plan_batch(books, out_dir, fmt, pattern="{file}", input_encoding="", deleted_text=False, tidy=False,
               root=None, rules=None):
    """[(src, out, error)] for each book; names that clash get " (2)", " (3)"...
    Without out_dir, each result goes next to its book. Books are read here only if the pattern uses
    their details, and read again when converted, so a big folder does not fill the memory.
    input_encoding is the encoding chosen for text files ("" finds it); deleted_text is as in Options,
    tidy as in name_from_pattern. With root, the folder that was searched, the results are put in the same
    subfolders of out_dir as their books have in root. rules are those of Options.rules()."""
    with fb2_encoding.using(input_encoding), fb2_changes.using(deleted_text), fb2_rules.using(rules):
        return plan_of(books, out_dir, fmt, pattern, tidy, root)


def plan_of(books, out_dir, fmt, pattern, tidy=False, root=None):
    plan = []
    next_number = {}  # name of a result -> the number to try next, when many books have the same name
    # The books themselves are never written over, even if a result would get the same name.
    taken = {str(Path(book).resolve()).lower() for book in books}
    for src in map(Path, books):
        inside = zip_member(src)  # a book inside a zip archive: results go next to the archive
        base = Path(out_dir) if out_dir else (inside[0].parent if inside else src.parent)
        if out_dir and root is not None:
            base = base / (inside[0] if inside else src).parent.relative_to(root)
        fmt_here = output_format(src, fmt)
        try:
            if not needs_details(pattern):  # the book is read only once, when it is converted
                details = NO_DETAILS
            elif is_other(src):
                details = book_info(fb2_source(src)[0])
            else:
                details = book_info(load_book(src))
            if document_of(src) and names_author(pattern) and without_author(details):
                rel = name_from_pattern("{file}", src, details)  # few documents say who wrote them
            else:
                rel = name_from_pattern(pattern, src, details, tidy or without_author(details))
        except ConversionError as exc:
            plan.append((src, None, exc))
            continue
        out = base / rel.with_name(rel.name + ending(fmt_here))
        same = str(out).lower()
        n = next_number.get(same, 2)
        while str(out).lower() in taken or str(out.resolve()).lower() in taken:
            out = base / rel.with_name(f"{rel.name} ({n}){ending(fmt_here)}")
            n += 1
        next_number[same] = n
        taken.add(str(out).lower())
        taken.add(str(out.resolve()).lower())
        plan.append((src, out, None))
    return plan


def convert_many(plan, options=None, replace=True, progress=None, outcome=None, notes=None, run=None):
    """Convert the books of plan_batch. Returns (done, skipped, failed): lists of
    (src, out) and (src, message). progress(i, total, src) is called before each book.
    outcome, if given, is the three lists to fill, so they hold the books done so far even
    when the conversion is cancelled half way. notes, if given, is a list to which (src, warnings)
    is added for each converted book that has some; without it they are printed. run(job, src), if given, does
    job(), which converts src, and may return before it is done or raise Cancelled for this book alone."""
    def convert(src, out):
        try:
            report = []
            convert_file(src, out, report=report, options=options, leftovers=False)
            done.append((src, out))
            if notes is None:
                print_notes(report)
            elif report:
                notes.append((src, report))
        except (ConversionError, OSError) as exc:
            failed.append((src, str(exc)))
        except Exception as exc:  # an unforeseen fault in one book must not stop the others
            failed.append((src, f"{src_name(src)} could not be converted ({type(exc).__name__}: {exc})."))

    done, skipped, failed = outcome if outcome is not None else ([], [], [])
    for i, (src, out, error) in enumerate(plan):
        fb2_cancel.check()
        if progress:
            progress(i, len(plan), src)
        if out is None:
            failed.append((src, str(error)))
            continue
        if out.exists() and not replace:
            skipped.append((src, out))
            continue
        if run is None:
            convert(src, out)
            continue
        try:
            run(lambda src=src, out=out: convert(src, out), src)
        except Cancelled:
            fb2_cancel.check()  # everything was cancelled, not only this book
    return done, skipped, failed


def batch_notes(done):
    """Notes about leftover work folders in the folders of the results done by convert_many."""
    notes = []
    for folder in sorted({Path(out).parent for _, out in done}):
        notes += leftover_notes(folder)
    return notes


def src_name(src):
    return Path(src).name


def levels(text):
    return ALL_LEVELS if text == "all" else int(text)


def ask_password(given, name, wrong):
    """The password of the protected PDF file name: the one given with --pdf-password, or typed in the terminal."""
    if given is not None:
        return None if wrong else given
    if not (sys.stdin and sys.stdin.isatty()):
        return None
    import getpass
    print(("This password is not right. " if wrong else "") + f"{name} is protected with a password.", file=sys.stderr)
    return getpass.getpass("Password: ") or None


def picture_pixels(text):
    """The number of pixels given with --reduce-pictures."""
    if text.isascii() and text.isdigit() and FEWEST_PIXELS <= int("0" + text.lstrip("0")[:9]) <= MOST_PIXELS:
        return int(text)
    raise argparse.ArgumentTypeError(f"{text!r} is not a number from {FEWEST_PIXELS} to {MOST_PIXELS}")


def main():
    ap = argparse.ArgumentParser(
        description="Convert FB2 books to EPUB, Kobo (.kepub.epub), Kindle (.azw3), DOCX, ODT, RTF, PDF, TXT, HTML or "
                    "Markdown, and FB3, EPUB and Kindle (.mobi, .prc, .azw, .azw3) books, comic books (.cbz), Word (.docx, .doc), "
                    "ODT, RTF, PDF, plain text (.txt), web page (.html) and Markdown (.md) files to FB2 or, through "
                    "FB2, to the other formats",
        epilog="One file: fb2_to_docx.py book.fb2 [output.docx]. Many files: give several files "
               "or folders, and optionally -o FOLDER and --names PATTERN.")
    ap.add_argument("--version", action="version", version=f"Konvertum {__version__} ({release_date()})")
    ap.add_argument("input", nargs="+",
                    help="input .fb2 or .fb2.zip file(s) or folder(s), .fb3 and .epub book(s), Kindle book(s) (.mobi, .prc, "
                         ".azw, .azw3), comic book (.cbz), Word (.docx, .docm, .dotx, .dotm, .doc, .dot), ODT (.odt, .fodt), RTF (.rtf), "
                         "PDF (.pdf), plain text (.txt), web page (.html, .htm) or Markdown (.md) files; "
                         "for one file, an output file may follow, whose extension (.fb2, .epub, .kepub.epub, "
                         ".azw3, .docx, .odt, .rtf, .pdf, .txt, .html or .md) sets the format")
    ap.add_argument("-f", "--format", choices=ALL_FORMATS, default=None,
                    help="output format when no output file is given (default: docx for FB2 books and folders, fb2 for "
                         "all other files). Files that are in this format already are left alone")
    ap.add_argument("-o", "--out-dir", help="folder for the results when converting many files "
                                            "(default: next to each file)")
    ap.add_argument("--names", default="{file}",
                    help=r"name pattern for many files, e.g. '{last} {first}\{title}'; fields: "
                         + ", ".join("{" + f + "}" for f in NAME_FIELDS) + " (default: {file})")
    ap.add_argument("--skip-existing", action="store_true",
                    help="when converting many files, keep results that already exist")
    ap.add_argument("--all-kinds", action="store_true",
                    help="in folders, convert PDF files too, not only every other kind of file this program reads")
    ap.add_argument("--toc", choices=("auto", "always", "never"), default="auto",
                    help="table of contents: auto = an e-book with at least three headings gets one, a document only if it "
                         "had one itself; always = every file with headings gets one; never (default: auto)")
    ap.add_argument("--no-toc", action="store_true", help="the same as --toc never")
    ap.add_argument("--toc-levels", choices=("1", "2", "3", "all"), default="3",
                    help="heading levels listed in the table of contents (default: 3)")
    ap.add_argument("--page-breaks", choices=("never", "1", "2", "3", "all"), default="never",
                    help="start each heading of level 1 to N on a new page; "
                         "1 means each chapter (default: never)")
    ap.add_argument("--no-pictures", action="store_true", help="leave out all pictures")
    ap.add_argument("--no-title-page", action="store_true",
                    help="leave out the cover, and the title and authors at the start of an e-book")
    ap.add_argument("--blue-links", action="store_true",
                    help="show the table of contents links in blue and underlined")
    ap.add_argument("--no-footnotes", action="store_true",
                    help="keep notes as a separate section at the end instead of Word footnotes")
    ap.add_argument("--notes", choices=extras.NOTE_PLACES, default="document",
                    help="where the notes stand in DOCX, ODT, RTF and PDF files: as the document has them, with those of "
                         "e-books at the foot of the page (document, the default), all at the foot of the page (page) or all "
                         "at the end (end). In the other formats they always stand at the end")
    ap.add_argument("--no-headers", action="store_true",
                    help="leave out headers, footers and page numbers (only DOCX, ODT, RTF and PDF files have them)")
    ap.add_argument("--no-comments", action="store_true",
                    help="leave out comments (only DOCX, ODT, RTF and PDF files have them)")
    ap.add_argument("--font", default="",
                    help="one font for all text, e.g. 'Times New Roman' (default: that of the file, see "
                         "--text-look, or Calibri with headings in Cambria)")
    ap.add_argument("--font-size", type=float,
                    help="size of body text in points; headings grow in proportion (default: that of the file, see "
                         f"--text-look, or {DEFAULT_FONT_SIZE})")
    ap.add_argument("--document-page", action=argparse.BooleanOptionalAction, default=True,
                    help="take the paper size and margins from the document (Word, RTF and ODT files), unless --paper or "
                         "--margins is given (default: yes)")
    ap.add_argument("--margins", type=float,
                    help="page margins in cm (default: those of the document, see --document-page, or 2)")
    ap.add_argument("--paper", choices=tuple(PAPER_SIZES),
                    help="paper size (default: that of the document, see --document-page, or a4)")
    ap.add_argument("--info-page", action="store_true",
                    help="add a page with the annotation, series, translators and publisher")
    ap.add_argument("--cover-thumbnail", action="store_true",
                    help="store the cover as the picture Windows Explorer shows for a .docx file")
    ap.add_argument("--encoding", choices=TEXT_ENCODINGS, default="utf-8",
                    help="character encoding of .txt output (default: utf-8)")
    ap.add_argument("--input-encoding", choices=[c for c in fb2_encoding.INPUT_ENCODINGS if c], default="",
                    help="character encoding of the text, Markdown, web page and FB2 files read, if the "
                         "program cannot find it itself (default: found automatically)")
    ap.add_argument("--paragraphs", choices=fb2_rules.PARAGRAPHS, default="auto",
                    help="what begins a paragraph in text files: each line, an empty line or an indent "
                         "(default: found automatically)")
    ap.add_argument("--chapter-lines", default="", metavar="TEXT",
                    help="how the lines that begin a chapter in text files look, e.g. 'Day 1; Epilogue'; a number stands "
                         "for any number. Then only these lines and those of --part-lines count "
                         "(default: found automatically)")
    ap.add_argument("--part-lines", default="", metavar="TEXT",
                    help="the same for lines that begin a part, which holds chapters, e.g. 'Part 1'")
    ap.add_argument("--language", default="", metavar="CODE",
                    help="language of the book, e.g. en, ru or pt-BR, when the file states a wrong one; hyphenation and "
                         "the checking of spelling go by it (default: what the file states)")
    ap.add_argument("--replace", nargs=2, action="append", default=[], metavar=("FIND", "NEW"),
                    help="write NEW for FIND everywhere in the text; '' as NEW takes the text out, and a paragraph that is "
                         "empty then goes too. Can be given several times; the replacements are made in this order")
    ap.add_argument("--replace-ignore-case", action="store_true",
                    help="--replace finds small and capital letters alike")
    ap.add_argument("--replace-whole-words", action="store_true", help="--replace finds whole words only")
    ap.add_argument("--replace-patterns", action="store_true",
                    help=r"the FIND texts of --replace are regular expressions, as in Python; \1 in NEW stands for the "
                         "first group")
    ap.add_argument("--deleted-text", action="store_true",
                    help="keep text that was deleted with Track Changes in Word, RTF and ODT files, struck out "
                         "(default: left out)")
    looks = ap.add_mutually_exclusive_group()
    looks.add_argument("--text-look", action="store_const", const="all", default="documents",
                       help="keep the colours, fonts and text sizes of all files, also of web pages and e-books "
                            "(default: only those of Word, ODT and RTF files, and of PDF files that become DOCX, ODT or RTF files)")
    looks.add_argument("--no-text-look", action="store_const", const="never", dest="text_look", default="documents",
                       help="leave out the colours, fonts and text sizes of all files")
    ap.add_argument("--all-spaces", action="store_true",
                    help="keep several spaces in a row and the spaces at the start of a paragraph. Web pages, EPUB and Kindle "
                         "books show such spaces as one, and PDF files hold none, so nothing changes there "
                         "(default: several become one, and those at the start go)")
    ap.add_argument("--punctuation-spaces", choices=PUNCTUATION_SPACES, default="keep",
                    help="take out the spaces before commas only, or before all of , . ; : ! ? as in 'Hello , world !'; "
                         "in French text the space before ; : ! ? becomes a non-breaking one, and program code is never changed "
                         "(default: keep)")
    ap.add_argument("--dashes", action="store_true",
                    help="put dashes for hyphens used as dashes, as in 'word - word' or '- ' at the start of a line "
                         "of dialogue (default: left as they are)")
    ap.add_argument("--reduce-pictures", type=picture_pixels, default=0, metavar="PIXELS",
                    help=f"reduce larger pictures so that their longer side has this many pixels, from {FEWEST_PIXELS} to "
                         f"{MOST_PIXELS}; for example 2500 for large tablets and printing, 1700 for e-readers, 1200 for "
                         f"phones; smaller pictures stay as they are (default: all pictures stay as they are)")
    ap.add_argument("--comic-pages", action="store_true",
                    help="comic books (.cbz) as PDF: only the pictures, each on a page of its own size, without margins")
    ap.add_argument("--epub-maker", choices=EPUB_MAKERS, default="builtin",
                    help="make EPUB files with this program's own writer (builtin, the default), which "
                         "needs no LibreOffice, or with LibreOffice")
    ap.add_argument("--epub-spacing", choices=EPUB_SPACINGS, default="standard",
                    help="line spacing of EPUB files made by this program itself; 'reader' leaves it "
                         "to the e-book reader (default: standard)")
    ap.add_argument("--pdf-maker", choices=PDF_MAKERS, default="builtin",
                    help="make PDF files with this program's own writer (builtin, the default), which "
                         "needs no LibreOffice, or with LibreOffice")
    ap.add_argument("--rtf-maker", choices=RTF_MAKERS, default="builtin",
                    help="make RTF files with this program's own writer (builtin, the default), which "
                         "needs no LibreOffice, or with LibreOffice")
    ap.add_argument("--pdf-pages", default="", metavar="PAGES",
                    help="convert only these pages of a PDF file, e.g. 5-20, or 1,3,10-15, or 20- for all from page 20 on. "
                         "They are counted from the first page of the file. Only for one file (default: all pages)")
    ap.add_argument("--pdf-password", metavar="PASSWORD",
                    help="password of the protected PDF files. The terminal keeps it in its history, and other "
                         "programs on this computer can see it while the conversion runs: without this option "
                         "the program asks for it instead, and does not save it")
    args = ap.parse_args()

    import pdf_process
    pdf_process.PASSWORDS = pdf_process.Passwords(functools.partial(ask_password, args.pdf_password))
    try:
        options = Options(
            footnotes=not args.no_footnotes, notes=args.notes, headers=not args.no_headers, comments=not args.no_comments,
            pdf_pages=args.pdf_pages, toc=not args.no_toc, contents=args.toc, toc_levels=levels(args.toc_levels),
            page_breaks=0 if args.page_breaks == "never" else levels(args.page_breaks),
            pictures=not args.no_pictures, title_page=not args.no_title_page, blue_links=args.blue_links,
            font=args.font, font_size=DEFAULT_FONT_SIZE if args.font_size is None else args.font_size,
            size_chosen=args.font_size is not None, margins=Options.margins if args.margins is None else args.margins,
            margins_chosen=args.margins is not None, paper=args.paper or Options.paper, paper_chosen=args.paper is not None,
            document_page=args.document_page,
            info_page=args.info_page, cover_thumbnail=args.cover_thumbnail,
            text_encoding=args.encoding, epub_maker=args.epub_maker, pdf_maker=args.pdf_maker,
            epub_spacing=args.epub_spacing, rtf_maker=args.rtf_maker, input_encoding=args.input_encoding,
            deleted_text=args.deleted_text, text_look=args.text_look, all_spaces=args.all_spaces,
            punctuation_spaces=args.punctuation_spaces, dashes=args.dashes, picture_limit=args.reduce_pictures, comic_pages=args.comic_pages,
            paragraphs=args.paragraphs, part_lines=fb2_rules.marks_in(args.part_lines),
            chapter_lines=fb2_rules.marks_in(args.chapter_lines), language=args.language,
            replacements=tuple(map(tuple, args.replace)), replace_ignore_case=args.replace_ignore_case,
            replace_whole_words=args.replace_whole_words, replace_patterns=args.replace_patterns)
    except ValueError as exc:
        ap.error(str(exc))
    inputs = args.input
    single_out = None
    if (len(inputs) == 2 and format_of(inputs[1]) in FORMATS + ("fb2",)
            and not Path(inputs[0]).is_dir() and not Path(inputs[1]).is_dir() and not args.out_dir):
        inputs, single_out = inputs[:1], Path(inputs[1])
    if single_out is not None and holds_books(inputs[0]):
        ap.error(f"{inputs[0]} holds several books; give an output folder with -o instead of an output file")
    if pdf_pages.ranges(args.pdf_pages) and (len(inputs) > 1 or Path(inputs[0]).is_dir() or kind_of(inputs[0]) != "pdf"):
        ap.error("--pdf-pages can only be used with one PDF file")
    if (len(inputs) == 1 and not Path(inputs[0]).is_dir() and not args.out_dir
            and not holds_books(inputs[0])):
        if single_out is None and args.format and not books_for(inputs, args.format):
            sys.exit(f"{src_name(inputs[0])} is in the {args.format.upper()} format already, so there is nothing to convert.")
        out = single_out or default_output(inputs[0], args.format)
        try:
            convert_file(inputs[0], out, options=options)
        except (ConversionError, OSError) as exc:
            sys.exit(f"Error: {exc}")
        except Exception as exc:  # an unforeseen fault: a short message instead of a crash report
            sys.exit(f"Error: {src_name(inputs[0])} could not be converted ({type(exc).__name__}: {exc}).")
        print(f"Saved {out}")
        return

    unread = []
    kinds = tuple(kind for kind in FILE_KINDS if args.all_kinds or kind != "pdf")  # reading PDF files takes long
    found = find_books(inputs, kinds, unread=unread)
    if args.format is None and any(Path(name).is_dir() for name in inputs):
        args.format = "docx"
    for path, problem in unread:
        print(f"Warning: Cannot read {path}: {problem}", file=sys.stderr)
    books = books_for(found, args.format)
    if not books:
        if found:
            sys.exit(f"Only {args.format.upper()} files were found, so there is nothing to convert.")
        sys.exit("Error: no files that this program reads were found." + (
            "" if args.all_kinds else " PDF files in folders are converted with --all-kinds."))
    plan = plan_batch(books, args.out_dir, args.format, args.names, args.input_encoding,
                      args.deleted_text, rules=options.rules())
    notes = []
    shown = 0

    def show_notes():
        """The notes of the books converted since the last time, right after each book."""
        nonlocal shown
        for _, report in notes[shown:]:
            print_notes(report)
        shown = len(notes)

    def progress(i, n, src):
        show_notes()
        print(f"[{i + 1}/{n}] {src}", file=sys.stderr)

    done, skipped, failed = convert_many(plan, options, replace=not args.skip_existing, progress=progress, notes=notes)
    show_notes()
    for src, out in done:
        print(f"Saved {out}")
    for src, out in skipped:
        print(f"Kept existing {out}")
    for src, message in failed:
        print(f"Failed {src}: {message}", file=sys.stderr)
    for note in batch_notes(done):
        print(f"Warning: {note}", file=sys.stderr)
    lost = [(src, lost_and_other(report)[0]) for src, report in notes]
    if any(texts for _, texts in lost):  # once more at the end, where it is seen
        print("Some text is missing in:", file=sys.stderr)
        for src, texts in lost:
            for text in texts:
                print(f"{src}: {text}", file=sys.stderr)
    for src, report in notes:
        if only_pictures(report):
            print(f"Warning: the result has no text, only pictures of the pages: {src}", file=sys.stderr)
    if len(books) < len(found):
        print(f"Files already in {args.format.upper()} format, left unchanged: {len(found) - len(books)}", file=sys.stderr)
    print(f"{len(done)} converted, {len(skipped)} skipped, {len(failed)} failed.", file=sys.stderr)
    if failed:
        sys.exit(1)


if __name__ == "__main__":
    main()
