#!/usr/bin/env python3
"""Small graphical front end for fb2_to_docx.

Usage:
    python fb2_gui.py
"""
import gc
import math
import re
import sys

import pdf_process

if __name__ == "__main__" and pdf_process.asked(sys.argv[1:]):  # started by the program itself, to read one PDF file
    pdf_process.work(sys.argv[2])
    sys.exit()

import fb2_replace

if __name__ == "__main__" and fb2_replace.asked(sys.argv[1:]):  # the same, to find regular expressions in a book
    fb2_replace.work(sys.argv[2])
    sys.exit()

import threading
import tkinter as tk
import traceback
import webbrowser
from datetime import date
from pathlib import Path
from tkinter import filedialog, font as tkfont, scrolledtext, ttk

import fb2_cancel
import fb2_i18n
import fb2_names
import fb2_preview
import fb2_rules
import fb2_typed
import fb2_watch
import pdf_pages
from fb2_i18n import LANGUAGES, message, tr
from fb2_replace_box import ReplaceBox, wrong_line
import fb2_dialogs as messagebox  # own windows: the system's boxes ignore the chosen language
from fb2_dialogs import Hint, Tick, Words, group, keys_in_every_layout, let_copy
from fb2_to_docx import (
    ALL_LEVELS, DEFAULT_FONT_SIZE, ALL_FORMATS, FEWEST_PIXELS, FILE_KINDS, FORMATS, IN_PROGRESS, LIBREOFFICE_URL, Cancelled, Options,
    MONTHS, MOST_PIXELS, USUAL_FORMATS, __version__, convert_file, release_date, batch_notes, books_for, convert_many, document_of, lost_and_other, only_pictures, ONLY_PICTURES, default_output, ending, find_books, find_soffice,
    format_of, formats_for, holds_books, is_kobo, is_other, kind_of, name_from_pattern, plan_batch,
    remove_part, TooManyFiles, with_format, zip_member)
from fb2_update import PROJECT_URL, RELEASES_URL, UpdateError, is_newer, latest_version

TITLE = "Konvertum"
DESCRIPTION = ("A free converter for e-books and documents. It works with many formats, from FB2, EPUB and Kindle to Word "
               "and PDF, and has many settings. It needs neither the internet nor any other program.")
READY = {  # the line under the buttons once a file of each kind is chosen
    "word": "Ready. A Word file can become an FB2, EPUB, Kobo or Kindle book or an ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "fb3": "Ready. An FB3 book can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "epub": "Ready. An EPUB book can become an FB2, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "kobo": "Ready. A Kobo book can become an FB2, EPUB or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "kindle": "Ready. A Kindle book can become an FB2, EPUB or Kobo book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown "
              "file.",
    "html": "Ready. A web page can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT or Markdown file.",
    "md": "Ready. A Markdown file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT or HTML file.",
    "txt": "Ready. A text file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, HTML or Markdown file.",
    "cbz": "Ready. A comic book can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "pdf": "Ready. A PDF file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, TXT, HTML or Markdown file.",
    "rtf": "Ready. An RTF file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, PDF, TXT, HTML or Markdown file.",
    "doc": "Ready. An old Word document can become an FB2, EPUB, Kobo or Kindle book or a DOCX, ODT, RTF, PDF, TXT, HTML or "
           "Markdown file.",
    "odt": "Ready. An ODT file can become an FB2, EPUB, Kobo or Kindle book or a DOCX, RTF, PDF, TXT, HTML or Markdown file.",
}
TOC_CHOICES = {"1": 1, "2": 2, "3": 3, "All": ALL_LEVELS}
CONTENTS_CHOICES = {"Automatic": "auto", "Always": "always", "Never": "never"}  # see Options.contents
BREAK_CHOICES = {
    "Never": 0,
    "Each chapter": 1,
    "Chapters and level-2 headings": 2,
    "Headings of levels 1 to 3": 3,
}
NOTE_CHOICES = {"As in the file": "document", "At the foot of the page": "page", "All together at the end": "end"}
FONT_CHOICES = {  # "" keeps Word's standard fonts, as before
    "Standard (Calibri, headings Cambria)": "",
    "Times New Roman": "Times New Roman",
    "Georgia": "Georgia",
    "Cambria": "Cambria",
    "Palatino Linotype": "Palatino Linotype",
    "Book Antiqua": "Book Antiqua",
    "Constantia": "Constantia",
    "Arial": "Arial",
    "Verdana": "Verdana",
    "Calibri": "Calibri",
}
# With the first one, a document that is to keep its look keeps its own size too. The "11" chosen by the user is a text, so
# that it is told apart from the 11 that earlier versions saved for everybody.
SIZE_CHOICES = {f"Standard ({DEFAULT_FONT_SIZE})": DEFAULT_FONT_SIZE,
                **{str(n): str(n) if n == DEFAULT_FONT_SIZE else n for n in (10, 11, 12, 13, 14, 16, 18)}}
LOOK_CHOICES = {"In Word, ODT, RTF and PDF files": "documents", "In all files": "all", "Never": "never"}
# With the first of the margins and paper sizes, those of the document are used if they are wanted. They are told apart from
# the same ones chosen by the user as the font sizes are.
MARGIN_CHOICES = {
    "Standard (2 cm)": 2.0,
    "Narrow (1.5 cm)": 1.5,
    "Normal (2 cm)": "2",
    "Wide (2.5 cm)": 2.5,
    "Very wide (3 cm)": 3.0,
}
PAPER_CHOICES = {
    "Standard (A4)": "a4",
    "A4 (21 × 29.7 cm)": "A4",
    "A5 (14.8 × 21 cm)": "a5",
    "B5 (17.6 × 25 cm)": "b5",
    "US Letter (21.6 × 27.9 cm)": "letter",
}
PICTURE_CHOICES = {  # the longer side, in pixels, that larger pictures are reduced to; another number can be typed
    "No": 0,
    "To 2500 pixels": 2500,
    "To 1700 pixels": 1700,
    "To 1200 pixels": 1200,
}
ENCODING_CHOICES = {
    "UTF-8 (recommended)": "utf-8",
    "UTF-8 with BOM": "utf-8-bom",
    "Windows-1251 (Cyrillic)": "windows-1251",
    "KOI8-R (legacy Russian encoding)": "koi8-r",
    "UTF-16": "utf-16",
}
INPUT_ENCODING_CHOICES = {  # encoding of the text files read; the first one (automatic) is chosen at each start
    "Automatic (recommended)": "",
    "UTF-8": "utf-8",
    "UTF-16 LE": "utf-16-le",
    "UTF-16 BE": "utf-16-be",
    "Windows-1251 (Cyrillic)": "windows-1251",
    "KOI8-R (Russian)": "koi8-r",
    "KOI8-U (Ukrainian)": "koi8-u",
    "DOS 866 (Cyrillic)": "cp866",
    "ISO 8859-5 (Cyrillic)": "iso-8859-5",
    "Mac Cyrillic": "mac-cyrillic",
    "Windows-1252 (Western European)": "windows-1252",
    "DOS 850 (Western European)": "cp850",
    "Windows-1250 (Central European)": "windows-1250",
    "ISO 8859-2 (Central European)": "iso-8859-2",
    "DOS 852 (Central European)": "cp852",
    "Windows-1257 (Baltic)": "windows-1257",
    "Windows-1253 (Greek)": "windows-1253",
    "Windows-1254 (Turkish)": "windows-1254",
    "Windows-1255 (Hebrew)": "windows-1255",
    "ISO 8859-8 (Hebrew)": "iso-8859-8",
    "Windows-1256 (Arabic, Persian)": "windows-1256",
    "Windows-1258 (Vietnamese)": "windows-1258",
    "Shift JIS (Japanese)": "shift-jis",
    "EUC-JP (Japanese)": "euc-jp",
    "GB18030, GBK (Simplified Chinese)": "gb18030",
    "Big5 (Traditional Chinese)": "big5",
    "EUC-KR (Korean)": "euc-kr",
}
PARAGRAPH_CHOICES = {  # what begins a paragraph in a text file; see KEPT_IF_TICKED
    "Automatic (recommended)": "auto",
    "Each line": "line",
    "An empty line": "empty-line",
    "An indent": "indent",
}
LANGUAGE_CHOICES = {  # the language of the book; see KEPT_IF_TICKED. The list shows all but the first three by the alphabet
    "Automatic (recommended)": "", "English": "en", "Russian": "ru",
    "Arabic": "ar", "Belarusian": "be", "Bulgarian": "bg", "Chinese": "zh", "Czech": "cs", "Danish": "da", "Dutch": "nl",
    "Estonian": "et", "Finnish": "fi", "French": "fr", "German": "de", "Greek": "el", "Hebrew": "he", "Hungarian": "hu",
    "Italian": "it", "Japanese": "ja", "Kazakh": "kk", "Korean": "ko", "Latin": "la", "Latvian": "lv",
    "Lithuanian": "lt", "Norwegian": "no", "Persian": "fa", "Polish": "pl", "Portuguese": "pt", "Romanian": "ro",
    "Serbian": "sr", "Slovak": "sk", "Spanish": "es", "Swedish": "sv", "Turkish": "tr", "Ukrainian": "uk", "Urdu": "ur",
}
MARKS_LENGTH = 300  # letters in a box for the beginnings of chapter lines
EPUB_CHOICES = {
    "Konvertum": "builtin",  # the first one is chosen at the start
    "LibreOffice": "libreoffice",
}
SPACING_CHOICES = {  # line spacing of EPUB files made by this program itself
    "Standard": "standard",
    "1.5": "1.5",
    "Double": "double",
    "Let the e-book reader decide": "reader",
}
KIND_NAMES = {  # the kinds of files that can be looked for; all but UNTICKED are ticked at the start
    "fb2": "FB2", "fb3": "FB3", "epub": "EPUB", "kindle": "Kindle", "cbz": "Comics (CBZ)",
    "word": "Word", "odt": "ODT", "rtf": "RTF", "pdf": "PDF",
    "txt": "Text", "html": "Web pages", "md": "Markdown",
}
INPUT_TYPES = {  # the same kinds in the window of "Files…", in the order of its list
    "fb2": "FictionBook files", "fb3": "FB3 books", "epub": "EPUB books", "kindle": "Kindle books", "cbz": "Comic books",
    "word": "Word files", "odt": "ODT files", "rtf": "RTF files", "pdf": "PDF files",
    "txt": "Text files", "html": "Web pages", "md": "Markdown files",
}
UNTICKED = {"pdf"}  # a folder often holds PDF files that were made from its books
ASK_FROM = 20  # files found in a folder: from this number on, the program asks before it converts them
FILE_LIMIT, MOST_FILES = 1000, 5000  # files converted at once: the usual limit, and the highest that can be chosen
NAME_CHOICES = {  # how the results are named when many books are converted at once
    "Same base name as the input file": "{file}",
    "Author folder, then the title": r"{last} {first}\{title}",
    "Author - Title": "{last} {first} - {title}",
    "Series folder, then number and title": r"{series}\{number} {title}",
    "My own": "own",  # put together in Settings; see App.name_pattern
}


# The Settings choices kept between starts: name in the settings file -> the choices of that list, or
# None for a tick box. The values are saved, not the labels, so that a label worded differently in a
# later version still finds its choice.
REMEMBERED = {
    "toc_levels": TOC_CHOICES, "contents": CONTENTS_CHOICES, "breaks": BREAK_CHOICES, "notes_place": NOTE_CHOICES,
    "no_pictures": None, "no_title_page": None, "no_headers": None, "no_comments": None,
    "blue_links": None, "info_page": None, "cover_thumbnail": None, "deleted_text": None,
    "text_look": LOOK_CHOICES, "paper_of_document": None, "all_spaces": None, "punctuation": None, "dashes": None,
    "font": FONT_CHOICES,
    "font_size": SIZE_CHOICES, "margins": MARGIN_CHOICES, "paper": PAPER_CHOICES, "encoding": ENCODING_CHOICES,
    "epub_maker": EPUB_CHOICES, "epub_spacing": SPACING_CHOICES, "pdf_maker": EPUB_CHOICES,
    "rtf_maker": EPUB_CHOICES, "names": NAME_CHOICES, "subfolders": None, "keep_structure": None,
    "picture_limit": PICTURE_CHOICES, "comic_pages": None, "replace": None, "keep_all": None,
}
# The same for the choices that are kept only if the user ticks "Keep the settings": usually an encoding chosen for one
# odd file must not apply to the files of next month.
KEPT_IF_TICKED = {"input_encoding": INPUT_ENCODING_CHOICES, "paragraphs": PARAGRAPH_CHOICES, "book_language": LANGUAGE_CHOICES}
TYPED_KEPT_IF_TICKED = ("part_lines", "chapter_lines")


SHOWN_FORMATS = ALL_FORMATS  # in the order of the buttons of the main window
MIN_SHOWN = 2  # so that every file has a format it can become: a book cannot become its own format


def limit_typed(text):
    """True for what may stand in the box for the largest number of files: nothing yet, or 1 to MOST_FILES."""
    return text == "" or (text.isascii() and text.isdigit() and text[0] != "0" and int(text[:6]) <= MOST_FILES)


def saved_choice(saved, name, default):
    """The label (or tick) of a remembered Settings choice, or default when nothing usable is saved."""
    value, choices = saved.get(name), {**REMEMBERED, **KEPT_IF_TICKED}[name]
    if name == "picture_limit" and type(value) is int:
        return picture_choice(str(value)) or default
    if name == "contents" and value is None and saved.get("toc_levels") == 0:  # "None" among the levels in earlier versions
        value = "never"
    if name == "text_look" and value is True:  # ticked in an earlier version; unticked was the usual choice, and says nothing
        value = "all"
    if name == "punctuation" and value in ("commas", "all"):  # a list of choices in earlier versions
        value = True
    if name == "paper_of_document" and "document_paper" not in saved:  # unticked was the usual choice in an earlier version
        value = value or None
    if choices is None:
        return value if isinstance(value, bool) else default
    for label, choice in choices.items():
        if type(choice) is type(value) and choice == value:
            return label
    return default


def picture_choice(text):
    """What was typed in the box for very large pictures: a label of PICTURE_CHOICES, or another number of pixels, such as
    "2000". None if it is neither. The number may have a space or a comma for thousands and words around it."""
    for label in PICTURE_CHOICES:
        if text.strip().casefold() == tr(label).casefold():
            return label
    found = re.findall(r"(?<![-\d.,])(?:[1-9][0-9]?[ \xa0\u202f.,][0-9]{3}|[0-9]+)(?![.,]?\d)", text)
    number = int("0" + re.sub("[^0-9]", "", found[0]).lstrip("0")[:9]) if len(found) == 1 else None
    if number is None or number and not FEWEST_PIXELS <= number <= MOST_PIXELS:
        return None
    return next((label for label, pixels in PICTURE_CHOICES.items() if pixels == number), str(number))


def picture_pixels(choice):
    """The number of pixels for what picture_choice() returned."""
    return PICTURE_CHOICES[choice] if choice in PICTURE_CHOICES else int(choice)


def resource(name):
    """Path to a bundled file: next to this script, or unpacked by PyInstaller."""
    return Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / name


def logo_name(today=None):
    """The ISM logo for the day: the globe wears a Santa Claus hat from 25 December to 7 January."""
    today = today or date.today()
    festive = (today.month == 12 and today.day >= 25) or (today.month == 1 and today.day <= 7)
    return "ism_logo_santa.png" if festive else "ism_logo.png"


def center(win, parent):
    """Place a new window over the middle of its parent window, inside the screen."""
    win.withdraw()
    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
    y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
    x = max(0, min(x, win.winfo_screenwidth() - w))
    y = max(0, min(y, win.winfo_screenheight() - h - 40))
    win.geometry(f"+{x}+{y}")
    win.deiconify()


def fitting_width(box, texts):
    """The width, in letters, of a box in which the longest of the texts can be read in full."""
    font = tkfont.nametofont(str(box.cget("font")) or "TkTextFont")
    return math.ceil((max(map(font.measure, texts)) + px(4)) / font.measure("0"))


def choice_box(parent, var, keys, rows=10):
    """A drop-down list that shows the choices in the interface language but keeps the
    English key of the chosen one in var. It is as wide as its longest choice.

    rows: how many choices the open list shows without scrolling. never_blue keeps the list from staying blue
    after a click."""
    texts = [tr(k) for k in keys]
    box = ttk.Combobox(parent, values=texts, height=rows, state="readonly", takefocus=False)
    box.configure(width=fitting_width(box, texts))
    box.current(keys.index(var.get()))
    box.bind("<<ComboboxSelected>>", lambda event: var.set(keys[box.current()]))
    never_blue(box)
    return box


def never_blue(box):
    """Windows paints a drop-down list blue while it has the keyboard focus. So the list never takes the
    focus by itself (when a tab is shown or the Tab key is pressed), and gives it back to its window as soon
    as it is closed, whether a choice was made or not: no list is ever left blue."""
    def give_back():
        if not box.winfo_exists():
            return
        opened = box.tk.call("ttk::combobox::PopdownWindow", box)
        if not int(box.tk.call("winfo", "ismapped", opened)):
            box.selection_clear()
            if str(box.tk.call("focus")) == str(box):
                box.winfo_toplevel().focus_set()

    for event in ("<FocusIn>", "<ButtonRelease-1>", "<<ComboboxSelected>>"):
        box.bind(event, lambda event: box.after_idle(give_back), add="+")


def wheel_changes_nothing(root):
    """Turning the mouse wheel over a closed list or a box with a number would change the choice unnoticed. An open
    list is still scrolled with it."""
    for kind in ("TCombobox", "TSpinbox"):
        for event in root.bind_class(kind):
            if re.search(r"Wheel|Touchpad|Button-[4-7]>", event):
                root.unbind_class(kind, event)


class App:
    def __init__(self, root):
        self.root = root
        wheel_changes_nothing(root)
        root.protocol("WM_DELETE_WINDOW", self.close)
        self.closing = False  # the question whether to close Konvertum is open
        self.poll_error = None  # the last unexpected error while the conversion was watched
        root.title(TITLE)
        root.resizable(True, False)
        self.src = tk.StringVar()
        self.out = tk.StringVar()
        self.out_typed = False  # the output was typed after the input
        self.src.trace_add("write", lambda *_: setattr(self, "out_typed", False))
        self.out.trace_add("write", lambda *_: setattr(self, "out_typed", True))
        # The format and folders of the last conversion, remembered between starts.
        saved = fb2_i18n.load_settings()
        self.fmt = tk.StringVar(value=saved.get("format") if saved.get("format") in FORMATS else "docx")
        self.book_fmt = self.fmt.get()  # the format last chosen for FB2 books, kept while FB2 is chosen
        self.fb2_by_itself = False  # FB2 was chosen by the program, for an e-book
        self.input_dir = saved.get("input_folder") if isinstance(saved.get("input_folder"), str) else None
        self.output_dir = saved.get("output_folder") if isinstance(saved.get("output_folder"), str) else None
        self.names = tk.StringVar(value=next(iter(NAME_CHOICES)))
        self.own_name = tk.StringVar(value=fb2_names.FIRST_NAME)  # the name made with "My own"
        self.toc_levels = tk.StringVar(value="3")
        self.contents = tk.StringVar(value="Automatic")
        self.breaks = tk.StringVar(value="Never")
        self.no_pictures = tk.BooleanVar(value=False)
        self.no_title_page = tk.BooleanVar(value=False)
        self.notes_place = tk.StringVar(value=next(iter(NOTE_CHOICES)))
        self.no_headers = tk.BooleanVar(value=False)
        self.no_comments = tk.BooleanVar(value=False)
        self.pages = tk.StringVar(value=tr("All"))  # of the chosen PDF file; not remembered, not for later files
        self.blue_links = tk.BooleanVar(value=False)
        self.info_page = tk.BooleanVar(value=False)
        self.cover_thumbnail = tk.BooleanVar(value=False)
        self.deleted_text = tk.BooleanVar(value=False)
        self.text_look = tk.StringVar(value=next(iter(LOOK_CHOICES)))
        self.all_spaces = tk.BooleanVar(value=False)
        self.punctuation = tk.BooleanVar(value=False)
        self.dashes = tk.BooleanVar(value=False)
        self.picture_limit = tk.StringVar(value=next(iter(PICTURE_CHOICES)))
        self.comic_pages = tk.BooleanVar(value=False)
        self.font = tk.StringVar(value=next(iter(FONT_CHOICES)))
        self.font_size = tk.StringVar(value=next(iter(SIZE_CHOICES)))
        self.margins = tk.StringVar(value=next(iter(MARGIN_CHOICES)))
        self.paper = tk.StringVar(value=next(iter(PAPER_CHOICES)))
        self.paper_of_document = tk.BooleanVar(value=True)
        self.encoding = tk.StringVar(value=next(iter(ENCODING_CHOICES)))
        self.epub_maker = tk.StringVar(value=next(iter(EPUB_CHOICES)))
        self.epub_spacing = tk.StringVar(value=next(iter(SPACING_CHOICES)))
        self.pdf_maker = tk.StringVar(value=next(iter(EPUB_CHOICES)))
        self.rtf_maker = tk.StringVar(value=next(iter(EPUB_CHOICES)))
        self.keep_all = tk.BooleanVar(value=False)  # also keep the next five between starts; see KEPT_IF_TICKED
        self.input_encoding = tk.StringVar(value=next(iter(INPUT_ENCODING_CHOICES)))
        self.paragraphs = tk.StringVar(value=next(iter(PARAGRAPH_CHOICES)))
        self.part_lines = tk.StringVar()
        self.chapter_lines = tk.StringVar()
        self.book_language = tk.StringVar(value=next(iter(LANGUAGE_CHOICES)))
        self.replace = tk.BooleanVar(value=False)  # make the user's own replacements
        self.replacements = []  # [find, replace with]
        self.replace_how = {name: tk.BooleanVar(value=False) for name in ("ignore_case", "whole_words", "patterns")}
        # The format buttons shown in the main window: all of them unless some are unticked in Settings.
        self.shown = {fmt: tk.BooleanVar(value=True) for fmt in SHOWN_FORMATS}
        # The kinds of files that are looked for in a folder.
        self.kinds = {kind: tk.BooleanVar(value=kind not in UNTICKED) for kind in KIND_NAMES}
        self.subfolders = tk.BooleanVar(value=False)
        self.keep_structure = tk.BooleanVar(value=False)  # only used with subfolders
        self.file_limit = tk.StringVar(value=str(FILE_LIMIT))  # what the box shows; see limit()
        self.restore_settings(saved.get("settings"))
        self.status = tk.StringVar(value="")  # progress and results; empty until something happens
        self.sources = []  # files or folders chosen with the buttons
        self.sources_text = ""  # what the input box showed for them
        self.worker = None
        self.cancelling = False  # Cancel was pressed and the conversion is stopping
        self.confirmed = None  # output path whose replacement the Save as dialog already confirmed
        self.result = None
        self.unread = []  # files and folders that could not be opened in the search
        self.same_format = 0  # how many files are in the chosen format already
        self.notes = []  # (file, notes) for each of many converted files that has some
        self.progress = None  # (done, total) while converting many books
        self.single = True  # one file is converted
        self.watch = fb2_watch.Watch()  # the conversions of this press of Convert
        self.finishing = False  # of many files, only slow ones are still being converted
        self.slow = None  # the conversion that slow_window asks about
        self.slow_window = self.slow_words = None
        self.asking = threading.Lock()  # one question about a password at a time
        self.question = None  # what the conversion waits for: (text, list for the answer, event); see ask_password
        pdf_process.PASSWORDS = pdf_process.Passwords(self.ask_password)
        self.settings_window = None
        self.settings_tab = 0  # the Settings tab shown last
        self.frame = None
        self.build()

    def restore_settings(self, saved):
        """Put back the Settings choices of the last start, and remember every later change.
        Without saved choices (the first start) every setting keeps its usual default."""
        saved = saved if isinstance(saved, dict) else {}
        self.usual = {name: getattr(self, name).get() for name in REMEMBERED}
        for name in REMEMBERED:
            var = getattr(self, name)
            var.set(saved_choice(saved, name, var.get()))
            var.trace_add("write", lambda *_: self.save_choices())
        for name in (*KEPT_IF_TICKED, *TYPED_KEPT_IF_TICKED):
            var = getattr(self, name)
            self.usual[name] = var.get()
            if self.keep_all.get():
                text = saved.get(name)
                var.set(saved_choice(saved, name, var.get()) if name in KEPT_IF_TICKED
                        else text if isinstance(text, str) and len(text) <= MARKS_LENGTH else "")
            var.trace_add("write", lambda *_: self.keep_all.get() and self.save_choices())
        if fb2_names.usable(saved.get("own_name")):
            self.own_name.set(saved["own_name"])
        self.own_name.trace_add("write", lambda *_: self.save_choices())
        own = saved.get("replacements")
        if isinstance(own, dict):
            rows = own.get("rows")
            self.replacements = [list(row) for row in rows if isinstance(row, list) and len(row) == 2 and all(
                isinstance(text, str) and len(text) <= fb2_replace.MAX_LENGTH for text in row)][:fb2_replace.MAX_ROWS] \
                if isinstance(rows, list) else []
            for name, var in self.replace_how.items():
                var.set(own.get(name) is True)
        for var in self.replace_how.values():
            var.trace_add("write", lambda *_: self.save_choices())
        limit = saved.get("file_limit")
        self.last_limit = limit if type(limit) is int and 1 <= limit <= MOST_FILES else FILE_LIMIT
        self.file_limit.set(str(self.last_limit))
        self.file_limit.trace_add("write", lambda *_: self.limit() != self.last_limit and self.save_choices())
        shown = saved.get("formats")
        # A format that came with a newer version than the one that saved the choices is shown.
        known = saved.get("formats_known")
        known = known if isinstance(known, list) else [fmt for fmt in SHOWN_FORMATS if fmt not in ("kepub", "azw3")]
        shown = [fmt for fmt in shown if isinstance(fmt, str)] if isinstance(shown, list) else None
        if shown and len({f for f in shown if f in self.shown}) >= MIN_SHOWN:
            for fmt, var in self.shown.items():
                var.set(fmt in shown or fmt not in known)
        for var in self.shown.values():
            var.trace_add("write", lambda *_: self.shown_changed())
        kinds = saved.get("file_kinds")
        if isinstance(kinds, list) and any(kind in kinds for kind in KIND_NAMES):
            for kind, var in self.kinds.items():
                var.set(kind in kinds)
        for kind, var in self.kinds.items():
            var.trace_add("write", lambda *_, kind=kind: self.kinds_changed(kind))

    def ask_usual_settings(self):
        if messagebox.askyesno(TITLE, tr(
                "Restore the default settings?\n\nYour choices in Settings will be lost. The interface language and your list "
                "of replacements stay."), parent=self.settings_window, careful=True):
            self.usual_settings()

    def usual_settings(self):
        """Put every Settings choice back to how the program starts the first time. The list of replacements stays,
        because it was typed by hand, but it is turned off."""
        for name, value in self.usual.items():
            getattr(self, name).set(value)
        self.own_name.set(fb2_names.FIRST_NAME)
        for var in self.shown.values():
            var.set(True)
        for kind, var in self.kinds.items():
            var.set(kind not in UNTICKED)
        self.file_limit.set(str(FILE_LIMIT))
        self.settings_tab = self.settings_window.tabs.index("current")
        self.settings_window.destroy()
        self.show_settings()

    def save_choices(self):
        """Write the current Settings choices to the settings file."""
        values = {}
        for name, choices in REMEMBERED.items():
            value = getattr(self, name).get()
            values[name] = (bool(value) if choices is None else picture_pixels(value) if name == "picture_limit"
                            else choices[value])
        if self.keep_all.get():
            values.update({name: choices[getattr(self, name).get()] for name, choices in KEPT_IF_TICKED.items()})
            values.update({name: getattr(self, name).get() for name in TYPED_KEPT_IF_TICKED})
        values["document_paper"] = True  # from this version on, "paper_of_document" was unticked by the user
        values["own_name"] = self.own_name.get()
        values["replacements"] = {"rows": self.replacements,
                                  **{name: bool(var.get()) for name, var in self.replace_how.items()}}
        values["formats"] = [fmt for fmt, var in self.shown.items() if var.get()]
        values["formats_known"] = list(SHOWN_FORMATS)
        values["file_limit"] = self.last_limit = self.limit()
        values["file_kinds"] = list(self.folder_kinds())
        fb2_i18n.save_settings(settings=values)

    def shown_changed(self):
        """A format was ticked or unticked in Settings: at least MIN_SHOWN stay, the rest is remembered
        and the main window shows only the ticked formats."""
        ticked = [fmt for fmt, var in self.shown.items() if var.get()]
        if len(ticked) < MIN_SHOWN:
            for fmt, var in self.shown.items():  # the format just unticked comes back
                if not var.get() and fmt not in ticked:
                    var.set(True)
                    return
        self.save_choices()
        self.update_mode()

    def name_pattern(self):
        """How the output files are named when many files are converted at once (see name_from_pattern)."""
        choice = NAME_CHOICES[self.names.get()]
        return self.own_name.get() if choice == "own" else choice

    def limit(self):
        """How many files may be converted at once: the number in the box, or the last one while it holds none."""
        text = self.file_limit.get()
        return int(text) if limit_typed(text) and text else self.last_limit

    def folder_kinds(self):
        """The kinds of files that are looked for in a folder, and shown first by "Files…"."""
        return tuple(kind for kind, var in self.kinds.items() if var.get())

    def kinds_changed(self, changed):
        """A kind of file was ticked or unticked in Settings: at least one stays, and the choice is remembered."""
        if not self.folder_kinds():
            self.kinds[changed].set(True)  # the kind just unticked comes back
            return
        self.save_choices()
        self.update_mode()  # FB2 can be chosen for a folder of other files

    def build(self):
        """Create the menus and the main window's contents in the chosen language."""
        root = self.root
        if self.frame is not None:
            self.frame.destroy()
            self.menubar.destroy()
        menubar = self.menubar = tk.Menu(root)
        menubar.add_command(label=tr("Settings"), command=self.show_settings)
        help_menu = tk.Menu(menubar, tearoff=False)
        help_menu.add_command(label=tr("Readme"), command=self.show_readme)
        help_menu.add_command(label=tr("Check for updates…"), command=self.check_updates)
        help_menu.add_separator()
        help_menu.add_command(label=tr("About"), command=self.show_about)
        menubar.add_cascade(label=tr("Help"), menu=help_menu)
        root.config(menu=menubar)

        frame = self.frame = ttk.Frame(root, padding=10)
        frame.grid(sticky="nsew")
        root.columnconfigure(0, weight=1)
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text=tr("Input files:")).grid(row=0, column=0, sticky="w")
        box = self.src_box = ttk.Entry(frame, textvariable=self.src, width=50)
        box.grid(row=0, column=1, sticky="ew", padx=5)
        for event in ("<Return>", "<FocusOut>"):
            box.bind(event, lambda event: self.take_typed())
        buttons = ttk.Frame(frame)
        buttons.grid(row=0, column=2, sticky="ew")
        ttk.Button(buttons, text=tr("Files…"), command=self.pick_input).pack(side="left", fill="x", expand=True)
        ttk.Button(buttons, text=tr("Folder…"), command=self.pick_folder).pack(side="left", fill="x", expand=True)

        ttk.Label(frame, text=tr("Output format:")).grid(row=1, column=0, sticky="w", pady=5)
        formats = ttk.Frame(frame)
        formats.grid(row=1, column=1, sticky="w", padx=5)
        self.format_buttons = []
        for fmt in SHOWN_FORMATS:  # FB2 can be chosen for every file that is not an FB2 book
            button = ttk.Radiobutton(formats, text=fmt.upper(), value=fmt, variable=self.fmt,
                                     command=self.format_changed)
            self.format_buttons.append((fmt, button))  # shown by update_mode

        # Shown only for one PDF file, see update_mode.
        label = ttk.Label(frame, text=tr("Pages:"))
        label.grid(row=2, column=0, sticky="w", pady=(0, 5))
        box = self.pages_box = ttk.Entry(frame, textvariable=self.pages, width=20)
        box.grid(row=2, column=1, sticky="w", padx=5, pady=(0, 5))
        box.bind("<FocusIn>", lambda event: box.after_idle(lambda: box.winfo_exists() and box.select_range(0, "end")))
        self.pages_row = label, box
        for widget in self.pages_row:
            Hint(widget, tr("For example: 5-20 or 1, 3, 10-15. Count the pages from the first page of the file, whatever "
                            "numbers are printed on them."), px(360))
        if not self.chosen_pages():
            self.pages.set(tr("All"))  # in the language of the interface

        self.out_label = ttk.Label(frame, text=tr("Output file:"))
        self.out_label.grid(row=3, column=0, sticky="w")
        ttk.Entry(frame, textvariable=self.out, width=50).grid(row=3, column=1, sticky="ew", padx=5)
        self.out_button = ttk.Button(frame, text=tr("Save as…"), command=self.pick_output)
        self.out_button.grid(row=3, column=2, sticky="ew")

        ttk.Label(frame, textvariable=self.status).grid(row=4, column=0, columnspan=2, sticky="w", pady=(10, 0))
        self.button = ttk.Button(frame)
        self.button.grid(row=4, column=2, sticky="ew", pady=(10, 0))
        self.show_button(self.worker is not None and self.worker.is_alive())
        self.update_mode()

    def close(self):
        """The main window is being closed: during a conversion, ask first. The conversion goes on meanwhile."""
        if self.closing:
            return
        if self.worker is not None and self.worker.is_alive():
            self.closing = True
            try:
                if not messagebox.askyesno(TITLE, tr(
                        "A conversion is still running. Close Konvertum anyway?\n\nFiles that are not finished will not be "
                        "saved."), parent=self.root, careful=True):
                    return
            finally:
                self.closing = False
            self.stop_for_closing()
        self.root.destroy()

    def stop_for_closing(self):
        """Stop the conversion that is still running and clear away its half-written result, so that no work folder is
        left beside the books. A result that is being saved is completed first, because the work folder holds the copy of
        the earlier one. Any other conversion that does not stop in a few seconds is left alone."""
        worker = self.worker
        if worker is not None and worker.is_alive():
            self.root.withdraw()  # saving may take long on a slow disk
            self.watch.close()
            worker.join(fb2_watch.GRACE)
            self.clear_away()
            if not worker.is_alive():
                fb2_cancel.REQUEST.clear()

    def unexpected(self, kind, error, trace):
        """Tk calls this when an action of the interface fails in a way that was not foreseen: say so, instead of doing
        nothing."""
        try:
            if self.worker is None or not self.worker.is_alive():
                self.show_button(False)
                self.status.set("")
            place = traceback.extract_tb(trace)[-1:]
            where = "".join(f" ({Path(at.filename).name}, {at.lineno})" for at in place)
            messagebox.showerror(TITLE, tr("An unexpected error occurred, and the last action was not completed.\n\n{error}",
                                           error=f"{kind.__name__}: {str(error)[:500]}{where}"), parent=self.root)
        except tk.TclError:  # Konvertum has been closed meanwhile
            pass

    def show_button(self, working):
        """The Convert button; while a conversion runs it becomes the Cancel button."""
        if working:
            self.button.config(text=tr("Cancel"), command=self.cancel)
            self.button.state(["disabled"] if self.cancelling else ["!disabled"])
        else:
            self.button.config(text=tr("Convert"), command=self.start)
            self.button.state(["!disabled"])

    def show_report(self, report):
        messagebox.showwarning(TITLE, report_text(report), parent=self.root)

    def show_readme(self):
        try:
            name = "README.ru.md" if fb2_i18n.language == "ru" else "README.md"
            text = resource(name).read_text(encoding="utf-8")
        except OSError as exc:
            messagebox.showerror(TITLE, tr("Cannot open the Readme: {error}", error=exc), parent=self.root)
            return
        win = tk.Toplevel(self.root)
        win.title(tr("{title} – Readme", title=TITLE))
        box = scrolledtext.ScrolledText(win, wrap="word", width=90, height=30, padx=8, pady=8)
        box.insert("1.0", text)
        box.configure(state="disabled")
        box.pack(fill="both", expand=True)
        let_copy(box)
        center(win, self.root)
        box.focus_set()

    def show_about(self):
        win = tk.Toplevel(self.root)
        win.title(tr("About {title}", title=TITLE))
        win.resizable(False, False)
        win.transient(self.root)
        frame = ttk.Frame(win, padding=15)
        frame.pack(fill="both", expand=True)
        tabs = ttk.Notebook(frame)
        tabs.pack(fill="both", expand=True)
        win.tabs = tabs
        program = ttk.Frame(tabs, padding=15)
        maker = ttk.Frame(tabs, padding=15)
        tabs.add(program, text=TITLE)
        tabs.add(maker, text="ISM")

        Words(program, text=TITLE, font=("TkDefaultFont", 16, "bold")).pack(anchor="w")
        months = fb2_i18n.MONTHS_RU if fb2_i18n.language == "ru" else MONTHS
        Words(program, text=tr("Version {version}, {date}", version=__version__,
                               date=release_date(months))).pack(anchor="w", pady=(2, 10))
        Words(program, text=tr(DESCRIPTION), wraplength=px(380)).pack(anchor="w")
        link = Words(program, text=PROJECT_URL, foreground="blue", cursor="hand2")
        link.pack(anchor="w", pady=(10, 0))
        link.on_click(lambda: webbrowser.open(PROJECT_URL))

        for name in (logo_name(), "ism_logo.png"):
            try:
                win.logo = sized(tk.PhotoImage(file=str(resource(name))))  # kept so it is not garbage-collected
            except tk.TclError:
                continue  # logo not generated yet
            ttk.Label(maker, image=win.logo).pack(pady=(10, 10))
            break
        Words(maker, text="International Stupid Machines").pack()
        Words(maker, text=tr("All the rights belong to their owners")).pack(pady=(8, 0))

        ttk.Button(frame, text=tr("OK"), command=win.destroy).pack(pady=(12, 0))
        center(win, self.root)

    def check_updates(self, parent=None):
        """Ask GitHub for the newest version, in the background, and say what was found."""
        parent = parent if parent is not None and parent.winfo_exists() else self.root
        if getattr(self, "update_check", None) is not None and self.update_check.is_alive():
            return
        answer = {}

        def ask():
            try:
                answer["latest"] = latest_version()
            except UpdateError as exc:
                answer["error"] = str(exc)
        self.update_check = threading.Thread(target=ask, daemon=True)
        self.update_check.start()
        self.status.set(tr("Checking for updates…"))

        def wait():
            if self.update_check.is_alive():
                self.root.after(200, wait)
                return
            self.status.set("")
            where = parent if parent.winfo_exists() else self.root
            if "error" in answer:
                if messagebox.askyesno(TITLE, tr("GitHub could not be reached to check for updates ({error}). "
                                                 "Open the download page in your browser?",
                                                 error=tr(answer["error"])), parent=where):
                    webbrowser.open(RELEASES_URL)
            elif is_newer(answer["latest"], __version__):
                if messagebox.askyesno(TITLE, tr("Version {latest} is available; you have {version}. Open the "
                                                 "download page in your browser?", latest=answer["latest"],
                                                 version=__version__), parent=where):
                    webbrowser.open(RELEASES_URL)
            else:
                messagebox.showinfo(TITLE, tr("You have the latest version, {version}.", version=__version__),
                                    parent=where)
        wait()

    def show_settings(self):
        if self.settings_window is not None and self.settings_window.winfo_exists():
            self.settings_window.lift()
            return
        win = self.settings_window = tk.Toplevel(self.root)
        win.withdraw()  # shown only when it is laid out and in its place
        win.title(tr("{title} – Settings", title=TITLE))
        win.resizable(False, False)
        win.transient(self.root)
        frame = ttk.Frame(win, padding=15)
        frame.pack(fill="both", expand=True)
        tabs = ttk.Notebook(frame)
        tabs.grid(row=0, column=0, sticky="ew")
        main = ttk.Frame(tabs, padding=10)
        advanced = ttk.Frame(tabs, padding=10)
        texts = ttk.Frame(tabs, padding=10)
        tabs.add(main, text=tr("Main"))
        tabs.add(advanced, text=tr("Advanced"))
        tabs.add(texts, text=tr("Text files"))
        for tab in (main, advanced, texts):
            tab.columnconfigure(0, weight=1)  # the groups take the whole width of the larger tab
        win.tabs = tabs
        tabs.select(self.settings_tab)
        tabs.bind("<<NotebookTabChanged>>", lambda event: setattr(self, "settings_tab", tabs.index("current")))

        def line(parent, row, label, anchor="center"):
            """A line of its own in a group: the label, and right after it what is packed into the frame given back."""
            frame = ttk.Frame(parent)
            frame.grid(row=row, column=0, columnspan=2, sticky="w", pady=3)
            Words(frame, text=tr(label)).pack(side="left", anchor=anchor, padx=(0, 5))
            return frame

        def hint(widget, text):
            Hint(widget, text, px(360))

        book = group(main, tr("Output file"), (10, 5))
        book.grid(row=0, column=0, sticky="ew")
        Words(book, text=tr("Levels in the table of contents:")).grid(row=0, column=0, sticky="w")
        choice_box(book, self.toc_levels, list(TOC_CHOICES)).grid(row=0, column=1, sticky="w", padx=5, pady=3)
        Words(book, text=tr("Start on a new page:")).grid(row=1, column=0, sticky="w")
        choice_box(book, self.breaks, list(BREAK_CHOICES)).grid(row=1, column=1, sticky="w", padx=5, pady=3)
        words, box = Words(book, text=tr("Notes:")), choice_box(book, self.notes_place, list(NOTE_CHOICES))
        words.grid(row=2, column=0, sticky="w")
        box.grid(row=2, column=1, sticky="w", padx=5, pady=3)
        for widget in (words, box):
            hint(widget, tr("For DOCX, ODT, RTF and PDF files only: in the other formats, notes are always at the end. With "
                            "\"As in the file\", the notes of e-books stand at the foot of the page."))
        Tick(book, text=tr("Leave out pictures"), variable=self.no_pictures).grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(5, 0))
        for row, (label, var) in enumerate((("Leave out headers, footers and page numbers", self.no_headers),
                                            ("Leave out comments", self.no_comments)), 4):
            tick = Tick(book, text=tr(label), variable=var)
            tick.grid(row=row, column=0, columnspan=2, sticky="w")
            hint(tick, tr("For DOCX, ODT, RTF and PDF files only: the other formats never have them."))
        Tick(book, text=tr("Leave out the cover and the title page"), variable=self.no_title_page).grid(
            row=6, column=0, columnspan=2, sticky="w")
        Tick(book, text=tr("Make table-of-contents links blue and underlined"), variable=self.blue_links).grid(
            row=7, column=0, columnspan=2, sticky="w")
        Tick(book, text=tr("Add a page about the book: annotation, series, translator, publisher"),
                        variable=self.info_page).grid(row=8, column=0, columnspan=2, sticky="w")

        page = group(main, tr("Page and text"), (10, 5))
        page.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        for row, (label, var, keys) in enumerate((
                ("Font:", self.font, list(FONT_CHOICES)),
                ("Font size:", self.font_size, list(SIZE_CHOICES)),
                ("Margins:", self.margins, list(MARGIN_CHOICES)),
                ("Paper size:", self.paper, list(PAPER_CHOICES)),
                ("EPUB line spacing:", self.epub_spacing, list(SPACING_CHOICES)))):
            row += row == 4  # the paper of the document comes before it
            Words(page, text=tr(label)).grid(row=row, column=0, sticky="w")
            choice_box(page, var, keys).grid(row=row, column=1, sticky="w", padx=5, pady=3)
        paper = Tick(page, text=tr("Paper size and margins as in the document"), variable=self.paper_of_document)
        paper.grid(row=4, column=0, columnspan=2, sticky="w", pady=(0, 3))
        hint(paper, tr("A paper size or margins chosen above are used instead of those of the document."))

        many = group(main, tr("When converting many files at once"), (10, 5))
        many.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        Words(many, text=tr("File names:")).grid(row=0, column=0, sticky="w")
        naming = ttk.Frame(many)
        naming.grid(row=0, column=1, sticky="w", padx=5, pady=3)
        names = choice_box(naming, self.names, list(NAME_CHOICES))
        names.pack(side="left")
        names.bind("<<ComboboxSelected>>", lambda event: self.names.get() == "My own" and self.show_own_name(), add="+")
        change = win.change_name = ttk.Button(naming, text=tr("Change…"), command=self.show_own_name, takefocus=False)

        def show_change(*_):
            change.pack_forget()
            if self.names.get() == "My own":
                change.pack(side="left", padx=(5, 0))
        show_change()
        self.while_open(win, show_change, self.names)

        reading = group(advanced, tr("Input files"), (10, 5))
        reading.grid(row=0, column=0, sticky="ew")
        speech = line(reading, 0, "Language of the book:")
        first, *others = list(LANGUAGE_CHOICES)
        languages = [first, *others[:2], *sorted(others[2:], key=tr)]
        choice_box(speech, self.book_language, languages, rows=20).pack(side="left")
        hint(speech, tr("Choose it when the file states a wrong language: hyphenation, spell checking and "
                        "dashes depend on it."))
        deleted = Tick(reading, text=tr("Keep text deleted with Track Changes, struck out (Word, ODT and RTF files)"),
                       variable=self.deleted_text)
        deleted.grid(row=2, column=0, columnspan=2, sticky="w", pady=(5, 0))
        hint(deleted, tr("If this is not ticked, the deleted text is left out."))
        looks = line(reading, 3, "Keep colours, fonts and text sizes:")
        choice_box(looks, self.text_look, list(LOOK_CHOICES)).pack(side="left")
        hint(looks, tr("A font or font size chosen on the Main tab is used instead of that of the file."))
        spaces = Tick(reading, text=tr("Keep all spaces"), variable=self.all_spaces)
        spaces.grid(row=4, column=0, columnspan=2, sticky="w")
        hint(spaces, tr("Keeps several spaces in a row and spaces at the start of a paragraph. No effect on web pages, EPUB, "
                        "Kindle and PDF files."))
        Tick(reading, text=tr("Remove spaces before punctuation marks"),
                        variable=self.punctuation).grid(row=5, column=0, columnspan=2, sticky="w")
        Tick(reading, text=tr("Replace hyphens used as dashes with dashes"),
                        variable=self.dashes).grid(row=6, column=0, columnspan=2, sticky="w")
        own = ttk.Frame(reading)
        own.grid(row=7, column=0, columnspan=2, sticky="w")
        Tick(own, text=tr("Make my own replacements in the text"), variable=self.replace).pack(side="left")
        edit = win.change_replacements = ttk.Button(own, text=tr("Change…"), command=self.show_replacements, takefocus=False)

        def show_edit(*_):
            edit.pack_forget()
            if self.replace.get():
                edit.pack(side="left", padx=(8, 0))

        def ticked(*_):
            show_edit()
            if self.replace.get() and not self.replacements:
                win.after_idle(self.show_replacements)  # there is nothing to replace yet
        show_edit()
        self.while_open(win, ticked, self.replace)

        letters = group(texts, tr("Encoding"), (10, 5))
        letters.grid(row=0, column=0, sticky="ew")
        choosing = line(letters, 0, "Encoding of text files:")
        self.encoding_box(choosing).pack(side="left")
        hint(choosing, tr("For FB2, TXT, HTML and Markdown files whose letters come out wrong."))  # not for the button
        win.preview_button = ttk.Button(choosing, text=tr("Preview…"), command=self.show_preview, takefocus=False)
        win.preview_button.pack(side="left", padx=(5, 0))

        lines = group(texts, tr("Paragraphs and chapters in TXT files"), (10, 5))
        lines.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        Words(lines, text=tr("A new paragraph begins with:")).grid(row=0, column=0, sticky="w")
        choice_box(lines, self.paragraphs, list(PARAGRAPH_CHOICES)).grid(row=0, column=1, sticky="w", padx=5, pady=3)
        short = (win.register(lambda text: len(text) <= MARKS_LENGTH), "%P")
        win.mark_boxes = []
        for row, (label, var) in enumerate((("Lines that begin a part:", self.part_lines),
                                            ("Lines that begin a chapter:", self.chapter_lines)), 1):
            words = Words(lines, text=tr(label))
            words.grid(row=row, column=0, sticky="w")
            box = ttk.Entry(lines, textvariable=var, width=1, validate="key", validatecommand=short, takefocus=False)
            box.grid(row=row, column=1, sticky="ew", padx=5, pady=3)  # as wide as the list above
            win.mark_boxes.append(box)
            for widget in (words, box):
                hint(widget, tr("For example: Day 1; Epilogue. If both boxes are empty, the headings are found automatically."))
        folder = group(advanced, tr("Folders and many files"), (10, 5))
        folder.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        ticks = ttk.Frame(line(folder, 0, "Files to look for:", anchor="n"))
        ticks.pack(side="left")
        for place, (kind, var) in enumerate(self.kinds.items()):
            Tick(ticks, text=tr(KIND_NAMES[kind]), variable=var, takefocus=False).grid(
                row=place // 4, column=place % 4, sticky="w", padx=(0, 6))
        Tick(folder, text=tr("Include subfolders"), variable=self.subfolders).grid(
            row=1, column=0, columnspan=2, sticky="w")
        structure = win.structure = Tick(folder, text=tr("Keep the folder structure in the output folder"),
                                         variable=self.keep_structure)
        structure.grid(row=2, column=0, columnspan=2, sticky="w", padx=(20, 0))

        def show_structure(*_):
            structure.enable(self.subfolders.get())
        show_structure()
        self.while_open(win, show_structure, self.subfolders)
        most = line(folder, 3, "Largest number of files at once:")
        number = win.limit_box = ttk.Spinbox(most, textvariable=self.file_limit, from_=1, to=MOST_FILES, increment=100,
                                             format="%.0f", width=6, validate="key",
                                             validatecommand=(win.register(limit_typed), "%P"))
        number.pack(side="left")
        Words(most, text=tr("from 1 to {most}", most=MOST_FILES), foreground="gray").pack(side="left", padx=(6, 0))

        def leave_number(event):
            self.file_limit.set(str(self.limit()))  # an empty box shows the last number again
            number.selection_clear()
        number.bind("<FocusOut>", leave_number)
        number.bind("<Return>", lambda event: win.focus_set())

        files = group(advanced, tr("Output files"), (10, 5))
        files.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        words, box = Words(files, text=tr("Table of contents:")), choice_box(files, self.contents, list(CONTENTS_CHOICES))
        words.grid(row=0, column=0, sticky="w")
        box.grid(row=0, column=1, sticky="w", padx=5, pady=3)
        for widget in (words, box):
            hint(widget, tr("Automatic: an e-book gets a table of contents if it has at least three headings, a document only if "
                            "it had one itself. Always: every file with headings gets one."))
        for row, (label, var, keys) in enumerate((
                ("Make EPUB files with:", self.epub_maker, list(EPUB_CHOICES)),
                ("Make RTF files with:", self.rtf_maker, list(EPUB_CHOICES)),
                ("Make PDF files with:", self.pdf_maker, list(EPUB_CHOICES)),
                ("TXT file encoding:", self.encoding, list(ENCODING_CHOICES))), 1):
            words, box = Words(files, text=tr(label)), choice_box(files, var, keys)
            words.grid(row=row, column=0, sticky="w")
            box.grid(row=row, column=1, sticky="w", padx=5, pady=3)
        for widget in (words, box):  # of the encoding
            hint(widget, tr("UTF-8 with BOM is meant for older Windows programs, Windows-1251 for older e-book readers."))
        words, box = Words(files, text=tr("Reduce very large pictures:")), self.picture_box(win, files)
        words.grid(row=5, column=0, sticky="w")
        box.grid(row=5, column=1, sticky="w", padx=5, pady=3)
        for widget in (words, box):
            hint(widget, tr("2500 pixels are enough for large tablets and printing, 1700 for e-readers, 1200 for phones. You "
                            "can also type your own number for the longer side, from {least} to {most}.",
                            least=FEWEST_PIXELS, most=MOST_PIXELS))
        Tick(files, text=tr("Show the cover as the file thumbnail in Windows Explorer (DOCX only)"),
                        variable=self.cover_thumbnail).grid(row=7, column=0, columnspan=2, sticky="w", pady=(5, 0))
        Tick(files, text=tr("Comics (CBZ) as PDF: pages the size of the pictures, without margins"),
                        variable=self.comic_pages).grid(row=8, column=0, columnspan=2, sticky="w")

        window = group(main, tr("Interface"), (10, 5))
        window.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        Words(window, text=tr("Language:")).grid(row=0, column=0, sticky="w")
        codes = list(LANGUAGES)
        language = ttk.Combobox(window, values=list(LANGUAGES.values()), state="readonly", takefocus=False)
        language.configure(width=fitting_width(language, LANGUAGES.values()))
        language.current(codes.index(fb2_i18n.language))
        language.bind("<<ComboboxSelected>>", lambda event: self.set_language(codes[language.current()]))
        never_blue(language)
        language.grid(row=0, column=1, sticky="w", padx=5, pady=3)
        words = Words(window, text=tr("Output formats shown:"))
        words.grid(row=1, column=0, sticky="nw", pady=3)
        ticks = ttk.Frame(window)
        ticks.grid(row=1, column=1, sticky="w", padx=5, pady=3)
        for place, (fmt, var) in enumerate(self.shown.items()):
            Tick(ticks, text=fmt.upper(), variable=var, takefocus=False).grid(  # e-books, documents, simple text
                row=place // 4, column=place % 4, sticky="w", padx=(0, 6))
        for widget in (words, ticks):
            hint(widget, tr("Untick the formats you never use to hide them in the main window. At least two must stay ticked."))

        Tick(frame, text=tr("Keep the settings"), variable=self.keep_all).grid(
            row=4, column=0, sticky="w", pady=(10, 0))
        buttons = ttk.Frame(frame)
        buttons.grid(row=6, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(buttons, text=tr("Restore default settings"), command=self.ask_usual_settings).pack(side="left")
        def close():
            if self.take_picture_size():  # otherwise the window stays, and says what is wrong
                win.destroy()
        ttk.Button(buttons, text=tr("Close"), command=close).pack(side="right")
        win.protocol("WM_DELETE_WINDOW", close)
        center(win, self.root)
        win.after_idle(lambda: win.winfo_exists() and win.focus_set())  # nothing in the window has the focus

    def picture_box(self, win, parent):
        """The box for very large pictures: a list in which a number can be typed, too. It counts when the user leaves the
        box, presses Enter, closes the window or starts a conversion (see take_picture_size)."""
        box = win.picture_box = ttk.Combobox(parent, values=[tr(k) for k in PICTURE_CHOICES], takefocus=False)
        box.configure(width=fitting_width(box, box.cget("values")))
        win.picture_note = Words(parent, foreground="#a00000", wraplength=px(520))  # seen only when it has something to say

        def show(*_):
            choice = self.picture_limit.get()
            box.set(tr(choice) if choice in PICTURE_CHOICES else choice)
            box.selection_clear()
            win.picture_note.set("")
            win.picture_note.grid_remove()

        def select():
            """Select the text when the box is entered, so that typing replaces it."""
            if box.winfo_exists() and str(box.tk.call("focus")) == str(box):
                box.selection_range(0, "end")

        def released(event):  # the first click would only put the cursor into the text; the next ones do
            if box.entered:
                box.entered = False
                select()

        def entered(event):
            box.entered = True
            box.after_idle(select)
        box.entered = False
        show()
        self.while_open(win, show, self.picture_limit)
        box.bind("<FocusIn>", entered)
        box.bind("<ButtonRelease-1>", released)
        box.bind("<KeyPress>", lambda event: setattr(box, "entered", False))
        box.bind("<FocusOut>", lambda event: self.take_picture_size())
        box.bind("<Return>", lambda event: win.focus_set())
        box.bind("<<ComboboxSelected>>", lambda event: (self.take_picture_size(), box.after_idle(win.focus_set)))
        return box

    def take_picture_size(self):
        """Take over what stands in the box for very large pictures. If it is no usable number, the box shows the earlier
        choice again, a note under it says so, and the answer is False."""
        win = self.settings_window
        if win is None or not win.winfo_exists():
            return True
        choice = picture_choice(win.picture_box.get())
        if choice == self.picture_limit.get() and win.picture_box.get() in (choice, tr(choice)):
            return True
        self.picture_limit.set(choice or self.picture_limit.get())  # which also shows it in the box
        if choice is None:
            win.picture_note.set(tr("Type a number from {least} to {most}. The previous choice has been kept.",
                                    least=FEWEST_PIXELS, most=MOST_PIXELS))
            win.picture_note.grid(row=5, column=0, columnspan=2, sticky="w")
        return choice is not None

    def name_example(self):
        """What a converted file would be called with the name put together for "My own"."""
        name = f"{name_from_pattern(self.own_name.get(), 'my_book.fb2', fb2_names.example_details(), tidy=True)}.docx"
        return name if len(name) <= 70 else name[:69] + "…"  # so that it does not widen the window

    @staticmethod
    def while_open(win, show, *variables):
        """Call show at each change of the variables, until the window win is closed."""
        traces = [(var, var.trace_add("write", show)) for var in variables]
        win.bind("<Destroy>", lambda event: event.widget is win and [
            var.trace_remove("write", trace) for var, trace in traces], add="+")

    def show_own_name(self):
        """The small window in which the name for "My own" is put together. Every change counts at once."""
        settings = self.settings_window
        if getattr(settings, "own_name", None) is not None and settings.own_name.winfo_exists():
            settings.own_name.lift()
            return
        win = settings.own_name = tk.Toplevel(settings)
        win.withdraw()
        win.title(tr("Names of the output files"))
        win.resizable(False, False)
        win.transient(settings)
        frame = ttk.Frame(win, padding=15)
        frame.pack(fill="both", expand=True)
        Words(frame, text=tr("Click a button to add a detail of the book, or × to take it out. Between the "
                                 "details you can type any text."),
                  wraplength=px(480)).pack(anchor="w", pady=(0, 8))
        win.box = fb2_names.NameBox(frame, self.own_name)
        win.box.pack(fill="x")
        example = win.example = Words(frame)
        example.pack(anchor="w", pady=(10, 0))
        Words(frame, text=tr("A detail that a book does not have is left out."), foreground="gray",
                  wraplength=px(480)).pack(anchor="w", pady=(4, 0))
        ttk.Button(frame, text=tr("OK"), command=win.destroy).pack(anchor="e", pady=(12, 0))
        win.bind("<Escape>", lambda event: win.destroy())

        def show_example(*_):
            example.set(tr("For example: {example}", example=self.name_example()))
        show_example()
        self.while_open(win, show_example, self.own_name)
        center(win, settings)
        win.box.box.focus_set()

    def encoding_box(self, parent):
        """The list of encodings for the text files read."""
        encodings = list(INPUT_ENCODING_CHOICES)
        return choice_box(parent, self.input_encoding, encodings, rows=len(encodings))

    def show_preview(self):
        """The window that shows how the first text file chosen reads in the chosen encoding. The encoding can be
        changed there, and counts at once."""
        settings = self.settings_window
        if getattr(settings, "preview", None) is not None and settings.preview.winfo_exists():
            settings.preview.lift()
            return
        win = settings.preview = tk.Toplevel(settings)
        win.withdraw()
        win.title(tr("Preview of a text file"))
        win.transient(settings)
        frame = ttk.Frame(win, padding=15)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(2, weight=1)
        win.file = next((path for path in self.chosen() if fb2_preview.can_show(path)), None)
        Words(frame, text=tr("File:")).grid(row=0, column=0, sticky="w")
        name = win.name = Words(frame)
        name.grid(row=0, column=1, sticky="w", padx=5)
        Words(frame, text=tr("Encoding:")).grid(row=1, column=0, sticky="w")
        box = self.encoding_box(frame)
        box.grid(row=1, column=1, sticky="w", padx=5, pady=(3, 8))
        text = win.text = scrolledtext.ScrolledText(frame, width=80, height=20, wrap="none", font="TkFixedFont",
                                                    background="#ffffff", foreground="#000000", cursor="xterm")
        text.grid(row=2, column=0, columnspan=3, sticky="nsew")
        let_copy(text)
        across = ttk.Scrollbar(frame, orient="horizontal", command=text.xview)
        across.grid(row=3, column=0, columnspan=3, sticky="ew")
        text.configure(xscrollcommand=across.set)
        note = win.note = Words(frame, wraplength=px(560))
        note.grid(row=4, column=0, columnspan=3, sticky="w", pady=(8, 0))
        ttk.Button(frame, text=tr("OK"), command=win.destroy).grid(row=5, column=2, sticky="e", pady=(10, 0))

        def show(*_):
            box.current(list(INPUT_ENCODING_CHOICES).index(self.input_encoding.get()))  # it may be changed in Settings
            shown, words = "", tr("Choose a FB2, TXT, HTML or Markdown file.")
            if win.file is not None:
                try:
                    if getattr(win, "book", None) is None:
                        win.book = fb2_preview.TextFile(win.file)
                    shown, notes = win.book.look(INPUT_ENCODING_CHOICES[self.input_encoding.get()])
                    words = " ".join(tr(note, **values) for note, values in notes)
                except Exception as exc:  # a damaged file or one that has gone
                    words = message(str(exc))
            name.set(Path(win.file).name[:80] if win.file is not None else "")
            text.configure(state="normal")
            text.delete("1.0", "end")
            text.insert("1.0", shown)
            text.configure(state="disabled")
            note.set(words)

        def pick():
            path = filedialog.askopenfilename(parent=win, initialdir=self.start_dir(self.input_dir), filetypes=[
                (tr("Text files"), "*.txt *.md *.markdown *.html *.htm *.xhtml *.fb2 *.zip"), (tr("All files"), "*.*")])
            if path:
                win.file, win.book = Path(path), None
                show()
        win.pick = ttk.Button(frame, text=tr("Other file…"), command=pick, takefocus=False)
        win.pick.grid(row=0, column=2, rowspan=2, sticky="ne")
        win.bind("<Escape>", lambda event: win.destroy())
        show()
        self.while_open(win, show, self.input_encoding)
        center(win, settings)

    def show_replacements(self):
        """The window with the list of the user's own replacements. Every change counts at once."""
        settings = self.settings_window
        if settings is None or not settings.winfo_exists():
            return
        if getattr(settings, "replacements", None) is not None and settings.replacements.winfo_exists():
            settings.replacements.lift()
            return
        win = settings.replacements = tk.Toplevel(settings)
        win.withdraw()
        win.title(tr("My own replacements"))
        win.resizable(False, False)
        win.transient(settings)
        frame = ttk.Frame(win, padding=15)
        frame.pack(fill="both", expand=True)
        Words(frame, text=tr("The text on the left is replaced with the text on the right, from the first line to the last. "
                                 "Leave the right box empty to delete the text; a paragraph with nothing left in it is deleted too."),
                  wraplength=px(560)).pack(anchor="w", pady=(0, 8))

        def changed(rows):
            self.replacements = rows
            self.save_choices()
            check()
        win.box = ReplaceBox(frame, self.replacements, changed, px)
        win.box.pack(fill="x")
        for name, label in (("ignore_case", "Ignore the difference between capital and small letters"),
                            ("whole_words", "Find whole words only"),
                            ("patterns", "The texts on the left are regular expressions (for experts)")):
            Tick(frame, text=tr(label), variable=self.replace_how[name]).pack(anchor="w", pady=(8 if name == "ignore_case" else 0, 0))
        problem = win.problem = Words(frame, foreground="#a00000", wraplength=px(560))
        problem.pack(anchor="w", pady=(6, 0))
        ttk.Button(frame, text=tr("OK"), command=win.destroy).pack(anchor="e", pady=(6, 0))
        win.bind("<Escape>", lambda event: win.destroy())

        def check(*_):
            line = self.wrong_replacement()
            unused = next((n for n, (find, new) in enumerate(self.replacements, 1) if not find.strip() and (find or new)), None)
            problem.set(tr("There is a mistake in the regular expression in line {line}.", line=line) if line else
                        tr("Line {line} is not used: its left box holds no text.", line=unused) if unused else "")
        check()
        self.while_open(win, check, *self.replace_how.values())
        center(win, settings)
        win.box.focus_first()

    def replace_ways(self):
        return {name: bool(var.get()) for name, var in self.replace_how.items()}

    def wrong_replacement(self):
        """The number of the line whose regular expression has a mistake, or None."""
        return wrong_line(self.replacements, fb2_rules.Rules(**self.replace_ways()))

    def set_language(self, code):
        """Switch the interface language at once, and remember it for the next start."""
        if code == fb2_i18n.language:
            return
        fb2_i18n.save_language(code)
        self.settings_tab = self.settings_window.tabs.index("current")
        self.settings_window.destroy()
        self.status.set("")
        self.build()
        self.show_settings()

    def options(self):
        self.take_picture_size()
        return Options(
            contents=CONTENTS_CHOICES[self.contents.get()],
            toc_levels=TOC_CHOICES[self.toc_levels.get()],
            page_breaks=BREAK_CHOICES[self.breaks.get()],
            notes=NOTE_CHOICES[self.notes_place.get()],
            headers=not self.no_headers.get(),
            comments=not self.no_comments.get(),
            pdf_pages=self.chosen_pages() if self.is_one_pdf() else "",
            pictures=not self.no_pictures.get(),
            title_page=not self.no_title_page.get(),
            blue_links=self.blue_links.get(),
            font=FONT_CHOICES[self.font.get()],
            font_size=int(SIZE_CHOICES[self.font_size.get()]),
            size_chosen=self.font_size.get() != next(iter(SIZE_CHOICES)),
            margins=float(MARGIN_CHOICES[self.margins.get()]),
            margins_chosen=self.margins.get() != next(iter(MARGIN_CHOICES)),
            paper=PAPER_CHOICES[self.paper.get()].lower(),
            paper_chosen=self.paper.get() != next(iter(PAPER_CHOICES)),
            document_page=self.paper_of_document.get(),
            info_page=self.info_page.get(),
            cover_thumbnail=self.cover_thumbnail.get(),
            text_encoding=ENCODING_CHOICES[self.encoding.get()],
            epub_maker=EPUB_CHOICES[self.epub_maker.get()],
            epub_spacing=SPACING_CHOICES[self.epub_spacing.get()],
            pdf_maker=EPUB_CHOICES[self.pdf_maker.get()],
            rtf_maker=EPUB_CHOICES[self.rtf_maker.get()],
            input_encoding=INPUT_ENCODING_CHOICES[self.input_encoding.get()],
            deleted_text=self.deleted_text.get(),
            text_look=LOOK_CHOICES[self.text_look.get()],
            all_spaces=self.all_spaces.get(),
            punctuation_spaces="all" if self.punctuation.get() else "keep",
            dashes=self.dashes.get(),
            picture_limit=picture_pixels(self.picture_limit.get()),
            comic_pages=self.comic_pages.get(),
            paragraphs=PARAGRAPH_CHOICES[self.paragraphs.get()],
            part_lines=fb2_rules.marks_in(self.part_lines.get()),
            chapter_lines=fb2_rules.marks_in(self.chapter_lines.get()),
            language=LANGUAGE_CHOICES[self.book_language.get()],
            **self.replace_options(),
        )

    def replace_options(self):
        rows = tuple((find, new) for find, new in self.replacements if find.strip())
        if not self.replace.get() or not rows:
            return {}
        return {"replacements": rows, **{f"replace_{name}": on for name, on in self.replace_ways().items()}}

    def chosen(self):
        """The files and folders to convert, from the buttons or typed in the input box."""
        if self.sources and self.src.get().strip() == self.sources_text:
            return self.sources
        text = fb2_typed.path_text(self.src.get())
        return [Path(text)] if text and not fb2_typed.fault(Path(text)) else []

    def take_typed(self):
        """Take over a file or folder typed in the input box, as if it had been chosen with a button: the output is named
        after it, unless that was typed too. The format stays if the file can become it."""
        text, before = self.src.get().strip(), self.sources_text
        if not text or text == before or self.worker is not None and self.worker.is_alive():
            return
        sources = self.chosen()
        if not sources or not (fb2_typed.is_there(sources[0]) or zip_member(sources[0])):
            return  # Convert says what is wrong
        keep = self.out.get().strip() and (self.out_typed or not before)
        self.sources, self.sources_text = sources, str(sources[0])
        self.pages.set(tr("All"))
        self.src.set(self.sources_text)
        self.confirmed = None
        self.status.set("")
        self.update_mode()
        if not keep:
            self.name_output()

    def is_batch(self):
        sources = self.chosen()
        return len(sources) > 1 or any(p.is_dir() or holds_books(p) for p in sources)

    def others_only(self):
        """True when every chosen file is one that is read into an FB2 book (a Word file, an EPUB or Kindle
        book, a web page, a Markdown, text or RTF file), so FB2 can be chosen."""
        sources = self.chosen()
        return bool(sources) and all(is_other(p) and not p.is_dir() for p in sources)

    def documents_only(self):
        """True when every chosen file is a document, such as a Word file or a web page: it keeps the chosen format."""
        return self.others_only() and all(document_of(p) for p in self.chosen())

    def allowed_formats(self):
        """The formats that can be chosen for the chosen files: each can become FB2 or any format but its
        own. When FB2 books are chosen too, their formats apply. A file that is in the chosen format already is
        left alone (see run_search). Before a file is chosen, every format can be."""
        if not self.others_only():
            sources = self.chosen()
            if not sources:
                return ALL_FORMATS
            if self.other_kinds() and len(sources) == 1 and sources[0].is_dir():
                return ALL_FORMATS
            return FORMATS
        allowed = ALL_FORMATS
        for src in self.chosen():
            allowed = tuple(f for f in allowed if f in formats_for(src))
        return allowed

    def is_one_pdf(self):
        """True if one PDF file is chosen: only then can some of its pages be chosen."""
        sources = self.chosen()
        return len(sources) == 1 and not self.is_batch() and kind_of(sources[0]) == "pdf"

    def chosen_pages(self):
        """The pages typed for the PDF file, as Options.pdf_pages takes them; "" for all."""
        text = self.pages.get().strip()
        return "" if text.lower() in ("all", fb2_i18n.RU["All"].lower()) else text

    def update_mode(self):
        batch = self.is_batch()
        for widget in self.pages_row:
            widget.grid() if self.is_one_pdf() else widget.grid_remove()
        self.out_label.config(text=tr("Output folder:") if batch else tr("Output file:"))
        self.out_button.config(text=tr("Choose…") if batch else tr("Save as…"))
        allowed = self.allowed_formats()
        visible = [fmt for fmt, _ in self.format_buttons if self.shown[fmt].get()]
        if not any(fmt in allowed for fmt in visible):  # cannot happen with two formats shown; just in case
            visible = [fmt for fmt, _ in self.format_buttons]
        usable = [fmt for fmt in allowed if fmt in visible]
        if self.fmt.get() not in usable:
            first = ("pdf", "docx") if self.documents_only() else ("fb2",) if self.chosen() else ()
            usual = next(fmt for fmt in first + USUAL_FORMATS + ("fb2",) if fmt in usable)
            self.fmt.set(self.book_fmt if self.book_fmt in usable else usual)
        for fmt, button in self.format_buttons:
            button.pack_forget()
            if fmt in visible:
                button.pack(side="left", padx=(0, 10))
            button.state(["!disabled"] if fmt in allowed else ["disabled"])

    def set_sources(self, sources):
        self.pages.set(tr("All"))  # the pages chosen for one file mean nothing for the next
        self.sources = sources
        if len(sources) == 1:
            self.sources_text = str(sources[0])
        else:
            self.sources_text = tr("{count} files: ", count=len(sources)) + "; ".join(p.name for p in sources)
        self.src.set(self.sources_text)
        self.confirmed = None
        if self.documents_only():
            if self.fb2_by_itself and self.fmt.get() == "fb2":
                self.fmt.set(self.book_fmt)
        elif self.others_only():
            self.fb2_by_itself = self.fb2_by_itself or self.fmt.get() != "fb2"
            self.fmt.set("fb2")  # the usual result for every book that is not an FB2 book
        self.update_mode()
        self.name_output()
        if self.is_batch():
            self.status.set(tr("Ready. The names of the output files can be chosen in Settings."))
        else:
            self.status.set(tr(READY.get("kobo" if is_kobo(sources[0]) else kind_of(sources[0]), "Ready.")))
        self.update_mode()

    def name_output(self):
        """Put the usual output for the chosen files into its box."""
        first = self.sources[0]
        self.out.set(str((first if first.is_dir() else first.parent) if self.is_batch()
                         else default_output(first, self.fmt.get())))
        self.out_typed = False

    def input_types(self):
        """The kinds of files offered in the window of "Files…"; the first one is used when it opens. Once the
        ticks in Settings are changed, that one holds the ticked kinds."""
        def patterns(kinds):
            return " ".join("*" + suffix for kind in kinds for suffix in FILE_KINDS[kind])
        types = [(tr("All books and documents"), patterns(FILE_KINDS))]
        types += [(tr(name), patterns([kind])) for kind, name in INPUT_TYPES.items()]
        types.append((tr("All files"), "*.*"))
        ticked = self.folder_kinds()
        if set(FILE_KINDS) - set(ticked) not in (UNTICKED, set()):  # neither the usual ticks nor every kind
            types.insert(0, (tr("Kinds ticked in Settings"), patterns(ticked)))
        return types

    def pick_input(self):
        paths = filedialog.askopenfilenames(
            title=tr("Choose one or more books or documents"), parent=self.root, initialdir=self.start_dir(self.input_dir),
            filetypes=self.input_types(),
        )
        if paths:
            self.set_sources([Path(p) for p in paths])

    def pick_folder(self):
        title = ("Choose a folder with books or documents (subfolders are included)" if self.subfolders.get()
                 else "Choose a folder with books or documents (without its subfolders)")
        path = filedialog.askdirectory(title=tr(title), parent=self.root, initialdir=self.start_dir(self.input_dir))
        if path:
            self.set_sources([Path(path)])

    def format_changed(self):
        self.take_typed()
        fmt = self.fmt.get()
        self.fb2_by_itself = False
        if fmt in FORMATS:
            self.book_fmt = fmt
        makers = {"epub": self.epub_maker, "pdf": self.pdf_maker, "rtf": self.rtf_maker}
        builtin = fmt in makers and EPUB_CHOICES[makers[fmt].get()] == "builtin"
        if fmt in makers and not builtin and find_soffice() is None:
            question = {
                "epub": "LibreOffice is chosen in Settings for making EPUB files, but it is not installed on this "
                        "computer.\n\nMake them with Konvertum instead?",
                "pdf": "LibreOffice is chosen in Settings for making PDF files, but it is not installed on this "
                       "computer.\n\nMake them with Konvertum instead?",
                "rtf": "LibreOffice is chosen in Settings for making RTF files, but it is not installed on this "
                       "computer.\n\nMake them with Konvertum instead?"}[fmt]
            if messagebox.askyesno(TITLE, tr(question), parent=self.root):
                makers[fmt].set(next(k for k, v in EPUB_CHOICES.items() if v == "builtin"))
                builtin = True
        if fmt in makers and not builtin and find_soffice() is None:
            if messagebox.askyesno(TITLE, tr(
                    "{format} needs the free program LibreOffice, which is not installed on this computer.\n\n"
                    "Open the LibreOffice download page?", format=fmt.upper()), parent=self.root):
                webbrowser.open(LIBREOFFICE_URL)
            self.fmt.set("docx")
            fmt = "docx"
        if self.out.get().strip() and not self.is_batch():
            typed = self.out_typed
            self.out.set(fb2_typed.other_format(self.out.get().strip(), fmt))
            self.out_typed = typed

    def pick_output(self):
        self.take_typed()
        typed = fb2_typed.path_text(self.out.get())
        if self.is_batch():
            path = filedialog.askdirectory(title=tr("Choose the folder for the output files"), parent=self.root,
                                           initialdir=self.start_dir(typed) or self.start_dir(self.output_dir))
            if path:
                self.out.set(path)
            return
        fmt = self.fmt.get()
        current = Path(typed) if typed else None
        others = [f for f in self.allowed_formats() if f != fmt]
        types = [(tr("FB2 book") if f == "fb2" else tr("Markdown text") if f == "md"
                  else tr("{format} document", format=f.upper()), "*" + ending(f)) for f in [fmt] + others]
        kind = tk.StringVar(value=types[0][0])  # the kind of file chosen in the dialog
        path = filedialog.asksaveasfilename(
            title=tr("Save as"), parent=self.root,
            defaultextension=ending(fmt),
            filetypes=types, typevariable=kind,
            initialdir=current and self.start_dir(str(current.parent)) or self.start_dir(self.output_dir),
            initialfile=current.name if current else None,
        )
        if path:
            asked = path
            if kind.get() == tr("{format} document", format="KEPUB") and format_of(path) in ("epub", ""):
                path = str(with_format(path, "kepub"))  # some dialogs add only the last part of .kepub.epub
            ext = format_of(path)
            if ext in self.allowed_formats():
                self.fmt.set(ext)
                self.fb2_by_itself = False
                if ext in FORMATS:
                    self.book_fmt = ext
            self.out.set(path)
            self.confirmed = path if path == asked else None

    def busy(self, target, *args):
        self.result = None
        self.cancelling = self.finishing = False
        self.poll_error = None
        fb2_cancel.REQUEST.clear()
        self.watch = fb2_watch.Watch()
        self.worker = threading.Thread(target=target, args=args, daemon=True)
        self.worker.start()
        self.show_button(True)
        self.root.after(100, self.poll)

    def cancel(self):
        """Stop the running conversion. The conversion is asked to stop, and does so at its next
        check (each page, paragraph or picture; see fb2_cancel), where stopping is safe and leaves
        nothing behind. One that does not is stopped from outside (see fb2_watch)."""
        worker = self.worker
        if worker is None or not worker.is_alive() or self.cancelling or self.result is not None:
            return
        self.cancelling = True
        self.button.state(["disabled"])
        self.status.set(tr("Cancelling…"))
        fb2_cancel.REQUEST.set()

    def warn(self, text):
        messagebox.showwarning(TITLE, text, parent=self.root)

    def warn_about(self, path):
        """Say what is wrong with a path that cannot be used, and answer True; False if nothing is."""
        what, name, sign = fb2_typed.fault(path) or (None, "", "")
        name = name if len(name) <= 70 else name[:69] + "…"
        if what == "sign":
            self.warn(tr("{name}\n\nWindows does not allow this character in names: {sign}", name=name, sign=sign))
        elif what == "name":
            self.warn(tr("{name}\n\nWindows does not allow this name. Choose another one.", name=name))
        elif what == "long":
            self.warn(tr("{name}\n\nThis name is too long. Choose a shorter one.", name=name))
        return what is not None

    def start(self):
        self.take_typed()
        self.status.set("")
        self.update_mode()
        sources = self.chosen()
        if not sources:
            text = fb2_typed.path_text(self.src.get())
            if not (text and self.warn_about(Path(text))):
                self.warn(tr("Choose an input file or folder first."))
            return
        if len(sources) == 1 and not fb2_typed.is_there(sources[0]) and not zip_member(sources[0]):
            self.warn(tr("{path}\n\nThis file or folder was not found.", path=sources[0]))
            return
        wrong = self.wrong_replacement() if self.replace.get() else None
        if wrong:
            messagebox.showwarning(TITLE, tr(
                "There is a mistake in the regular expression in line {line} of your own replacements.\n\nCorrect it in "
                "Settings, on the Advanced tab, or turn the replacements off there.", line=wrong), parent=self.root)
            return
        if self.is_one_pdf():
            try:
                pdf_pages.ranges(self.chosen_pages())
            except ValueError as exc:
                self.warn(message(str(exc)))
                self.pages_box.focus_set()
                return
        options = self.options()
        self.single = not self.is_batch()
        if not self.single:
            first = sources[0]
            usual = first if first.is_dir() else first.parent
            out_dir = str(fb2_typed.beside(Path(fb2_typed.path_text(self.out.get())), usual))
            if self.warn_about(Path(out_dir)):
                return
            if fb2_typed.is_there(out_dir) and not fb2_typed.is_folder(out_dir):
                self.warn(tr("{path}\n\nThis is a file. Choose a folder for the output files.", path=out_dir))
                return
            self.show_output(out_dir)
            self.status.set(tr("Reading input files…"))
            self.busy(self.run_search, sources, self.fmt.get(), self.folder_kinds(), self.subfolders.get(),
                      self.limit(), self.plan_choices(sources, out_dir, options))
            return
        src, out = str(sources[0]), str(fb2_typed.output_file(self.out.get(), sources[0], self.fmt.get()))
        if self.warn_about(Path(out)):
            return
        self.show_output(out)
        if format_of(out) in self.allowed_formats():  # the ending that was typed counts
            self.fmt.set(format_of(out))
        if fb2_typed.is_there(out) and Path(out).resolve() == sources[0].resolve():
            self.warn(message("The output file must not be the input file."))
            return
        confirmed, self.confirmed = self.confirmed, None  # it counts for one conversion
        if Path(out).exists() and out != confirmed and not messagebox.askyesno(
                TITLE, tr("{path}\n\nThis file already exists. Replace it?", path=out), parent=self.root):
            return
        self.status.set(tr("Converting…"))
        self.busy(self.run, src, out, options)

    def show_output(self, out):
        """Show the output that is really used, if it was typed in another way."""
        if self.out.get() != out:
            typed = self.out_typed
            self.out.set(out)
            self.out_typed = typed

    def ask_password(self, name, wrong):
        """The password of the protected PDF file name, or None. Called by the conversion, which runs beside the
        window: the window asks in poll."""
        text = tr("{name} is protected with a password. Enter the password to convert the file. Konvertum does not save the password.", name=Path(name).name)
        answer, done = [], threading.Event()
        conversion = getattr(fb2_cancel.OWN, "conversion", None)
        with self.asking, fb2_watch.rest(conversion):
            self.question = (tr("Wrong password. Try again.") + "\n\n" + text if wrong else text), answer, done
            while not done.wait(0.1):
                fb2_cancel.check()
        if answer[0] is None and self.single:
            raise Cancelled
        return answer[0]

    def run(self, src, out, options):
        report = []
        try:
            self.result = ("ok", self.watch.run(lambda: convert_file(src, out, report=report, options=options), src,
                                                pictures=bool(options.picture_limit)), report)
        except Cancelled:
            self.result = ("cancelled", None, None)
        except Exception as exc:  # report every failure in the window
            self.result = ("error", str(exc), report)

    def other_kinds(self):
        """True if other files than FB2 books are looked for in a folder."""
        return self.folder_kinds() != ("fb2",)

    def plan_choices(self, sources, out_dir, options):
        """What run_plan needs besides the files, as chosen when Convert was pressed."""
        structure = sources[0].is_dir() and self.subfolders.get() and self.keep_structure.get()
        return {"out_dir": out_dir, "fmt": self.fmt.get(), "pattern": self.name_pattern(), "options": options,
                "tidy": self.names.get() == "My own", "root": sources[0] if structure else None}

    def run_search(self, sources, fmt, kinds, subfolders, limit, choices):
        """Find the files to convert. Those that are in the chosen format already are left alone: in a folder, they are
        often the results of an earlier conversion."""
        try:
            unread = []
            found = self.watch.run(lambda: find_books(sources, kinds, subfolders, limit, unread))
            books, folder = books_for(found, fmt), sources[0].is_dir()
            if not books:
                if found:
                    raise ValueError(tr("Only {format} files were found there, so there is nothing to convert.",
                                        format=fmt.upper()))
                text = tr("No .fb2 or .zip files were found there." if kinds == ("fb2",) else
                          "No files of the kinds ticked in Settings were found there.")
                if folder and not subfolders:
                    text += "\n\n" + tr("Subfolders were not searched. They can be included in Settings, on the "
                                        "Advanced tab.")
                if unread:
                    text += "\n\n" + unread_text(unread)
                raise ValueError(text)
            counts = {}
            if folder:
                for book in books:
                    kind = {None: "fb2", "doc": "word"}.get(kind_of(book), kind_of(book))
                    counts[kind] = counts.get(kind, 0) + 1
            self.result = ("found", (books, counts, len(found) - len(books), subfolders, unread), choices)
        except TooManyFiles:
            self.result = ("too many", tr(
                "More than {limit} files were found, so nothing was converted.\n\nChoose a smaller folder or fewer "
                "kinds of files. The largest number of files at once can be changed in Settings, on the Advanced tab.",
                limit=limit), None)
        except Cancelled:
            self.result = ("cancelled", None, None)
        except Exception as exc:
            self.result = ("error", str(exc), [])

    def ask_and_plan(self, books, counts, left, subfolders, unread, choices):
        """Before many files of a folder are converted, say how many were found and ask."""
        self.unread, self.same_format = unread, left  # named at the end, unless the question names them
        if counts and len(books) >= ASK_FROM:
            self.unread, self.same_format = [], 0
            lines = [tr("Files found in the folder and its subfolders: {count}" if subfolders else
                        "Files found in the folder, without its subfolders: {count}", count=len(books))]
            lines += [f"• {tr(KIND_NAMES[kind])}: {counts[kind]}" for kind in KIND_NAMES if kind in counts]
            lines += ["", tr("Convert them to {format}?", format=choices["fmt"].upper())]
            if left:
                lines.append(tr("Files already in {format} format, left unchanged: {count}",
                                format=choices["fmt"].upper(), count=left))
            if unread:
                lines += ["", unread_text(unread)]
            if not messagebox.askyesno(TITLE, "\n".join(lines), parent=self.root):
                self.status.set(tr("Nothing was converted."))
                return
        self.busy(self.run_plan, books, choices)

    def run_plan(self, books, choices):
        options = choices["options"]
        try:
            self.result = ("plan", self.watch.run(lambda: plan_batch(
                books, choices["out_dir"], choices["fmt"], choices["pattern"], options.input_encoding,
                options.deleted_text, choices["tidy"], choices["root"], options.rules())), options)
        except Cancelled:
            self.result = ("cancelled", None, None)
        except Exception as exc:
            self.result = ("error", str(exc), [])

    def run_many(self, plan, options, replace):
        def progress(i, total, src):
            if self.cancelling:  # the next book is not started after Cancel
                raise Cancelled
            self.progress = (i, total)
        outcome = ([], [], [])  # filled book by book, so it is known what was done before Cancel
        self.notes = []
        try:
            convert_many(plan, options, replace, progress, outcome, self.notes,
                         run=lambda job, src: self.watch.run(job, src, aside=True, pictures=bool(options.picture_limit)))
            self.progress, self.finishing = None, True
            self.watch.finish()
            self.result = ("many", outcome, None)
        except Cancelled:
            self.watch.wait()  # a slow file that goes on beside the others is ended too
            self.result = ("cancelled", outcome, len(plan))
        except Exception as exc:
            self.result = ("error", str(exc), [])
        finally:
            self.progress = None

    def ask_about_slow(self):
        """Show the question about a file that takes much longer than usual, and close it when the file is done. The
        conversions go on meanwhile."""
        if self.slow is not None and (
                self.slow.stop.is_set() or self.slow.saving or self.slow not in self.watch.running):
            self.slow_window.destroy()
            self.slow = None
        if self.slow is None:
            conversion = None if self.cancelling else self.watch.slow()
            if conversion is None:
                return
            self.slow = conversion
            self.slow_window, self.slow_words = messagebox.show(
                self.root, TITLE, self.slow_text(), "question",
                [("Keep waiting", True), ("Stop" if self.single else "Stop this file", False)], answered=self.slow_answer)
        elif self.slow_words.text != self.slow_text():
            self.slow_words.set(self.slow_text())

    def slow_text(self):
        parts = [tr("{name} has been converting for {minutes} min. This is much longer than usual for a file of this kind "
                    "and size.", name=Path(self.slow.src).name, minutes=int(self.slow.time // 60)),
                 tr("The file may be unusually difficult, or something may be wrong with it. If you stop, no result is "
                    "saved for this file.")]
        if not self.single and not self.finishing:
            parts.append(tr("The other files are being converted meanwhile."))
        return "\n\n".join(parts)

    def slow_answer(self, wait):
        conversion, self.slow = self.slow, None
        if wait:
            conversion.wait_longer()
        else:
            conversion.end()
            if self.single:
                self.cancelling = True  # there is nothing else to cancel
                self.button.state(["disabled"])
                self.status.set(tr("Stopping…"))

    def poll(self):
        """Look after the running conversion, ten times a second."""
        if self.closing:  # one question at a time
            self.root.after(100, self.poll)
            return
        try:
            self.look_after()
        except Exception as exc:
            if self.worker.is_alive():  # otherwise nothing would watch it any more
                self.root.after(100, self.poll)
                if repr(exc) == self.poll_error:
                    return  # it has been told already
                self.poll_error = repr(exc)
            raise

    def look_after(self):
        self.ask_about_slow()
        if self.worker.is_alive():
            if self.question:
                (text, answer, done), self.question = self.question, None
                answer.append(None if self.cancelling else messagebox.askpassword(TITLE, text, parent=self.root))
                done.set()
            if self.progress and not self.cancelling:
                i, total = self.progress
                self.status.set(tr("Converting file {number} of {total}…", number=i + 1, total=total))
            elif self.finishing and not self.cancelling and self.watch.running:
                self.status.set(tr("Still converting {name}…", name=Path(self.watch.running[0].src).name))
            elif self.cancelling:
                saving = next((c for c in list(self.watch.running) if c.saving), None)
                if saving is not None:
                    self.status.set(tr("{name} is already being saved…", name=Path(saving.src).name))
            self.root.after(100, self.poll)
            return
        self.cancelling = self.finishing = False
        self.show_button(False)
        if self.result is None:  # Cancel came after the work was done, while the thread was ending
            self.result = ("cancelled", None, None)
        kind, value, extra = self.result
        if kind not in ("found", "plan"):  # the work is finished
            pdf_process.PASSWORDS.clear()
        if kind == "cancelled":
            self.cancelled(value, extra)
            return
        if kind in ("ok", "many"):
            self.remember(value if kind == "ok" else (value[0][0][1] if value[0] else None))
        if kind == "ok":
            made, extra = fb2_replace.taken_from(extra)
            if lost_and_other(extra)[0]:
                text = tr("Saved {path} (some text is missing)", path=value)
            elif only_pictures(extra):
                text = tr("Saved {path} (only pictures of the pages, no text)", path=value)
            else:
                text = tr("Saved {path} (see the notes)" if extra else "Saved {path}", path=value)
            if made is not None:
                text += "\n" + tr("Replacements made: {count}", count=made)
            self.status.set(text)
            if extra:
                self.show_report(extra)
        elif kind == "found":
            self.ask_and_plan(*value, extra)
        elif kind == "too many":
            self.status.set(tr("Nothing was converted."))
            messagebox.showwarning(TITLE, value, parent=self.root)
        elif kind == "plan":
            self.ask_and_convert(value, extra)
        elif kind == "many":
            self.show_summary(*value)
        else:
            self.status.set(tr("Conversion failed."))
            messagebox.showerror(TITLE, message(value), parent=self.root)

    @staticmethod
    def start_dir(folder):
        """folder, if it still exists, for a file dialog to open in; otherwise the usual place."""
        return folder if folder and fb2_typed.is_folder(folder) else None

    def remember(self, out):
        """Keep the format and folders of a successful conversion for the next start."""
        if out is None:
            return
        sources = self.chosen()
        if sources:
            first = sources[0]
            self.input_dir = str(first if first.is_dir() else first.parent.resolve())
        self.output_dir = str(Path(out).parent.resolve())
        values = {"input_folder": self.input_dir, "output_folder": self.output_dir}
        if self.fmt.get() in FORMATS:  # FB2 is not kept: it is chosen by itself for Word files and EPUB books
            values["format"] = self.fmt.get()
        fb2_i18n.save_settings(**values)

    def ask_and_convert(self, plan, options):
        outputs = [out for _, out, _ in plan if out is not None]
        existing = [out for out in outputs if out.exists()]
        replace = True
        if existing:
            answer = messagebox.askyesnocancel(TITLE, tr(
                "{existing} of the {total} output files already exist, for example:\n{path}\n\n"
                "Yes: replace them.\nNo: keep them and convert only the others.\nCancel: convert nothing.",
                existing=len(existing), total=len(outputs), path=existing[0]), parent=self.root)
            if answer is None:
                self.status.set(tr("Nothing was converted."))
                return
            replace = answer
        self.status.set(tr("Converting {total} files…", total=len(plan)))
        self.busy(self.run_many, plan, options, replace)

    @staticmethod
    def clear_away():
        """Remove the half-written results of what was stopped."""
        gc.collect()  # lets go of files the stopped conversion still held open, so they can be removed
        for part in list(IN_PROGRESS):
            if remove_part(part):
                IN_PROGRESS.discard(part)

    def cancelled(self, outcome, total):
        """After Cancel: clear away the half-written result and say what was done."""
        self.clear_away()
        if outcome is None:
            self.status.set(tr("Cancelled. Nothing was saved."))
            if self.watch.left:
                messagebox.showwarning(TITLE, tr(LEFT), parent=self.root)
            return
        done, skipped, failed = outcome
        if done:
            self.remember(done[0][1])
        self.show_summary(done, skipped, failed, left=total - len(done) - len(skipped) - len(failed))

    def show_summary(self, done, skipped, failed, left=None):
        self.status.set(tr("{done} converted, {kept} skipped, {failed} failed.",
                           done=len(done), kept=len(skipped), failed=len(failed)))
        stopped = self.watch.stopped if left is None else []  # after Cancel they count as left unprocessed
        if stopped:
            self.clear_away()
            self.status.set(tr("{done} converted, {kept} skipped, {failed} failed, {stopped} stopped.",
                               done=len(done), kept=len(skipped), failed=len(failed), stopped=len(stopped)))
        lines = []
        if left is not None:  # cancelled half way
            self.status.set(tr("Cancelled: {done} converted, {kept} skipped, {failed} failed, {left} left unprocessed.",
                               done=len(done), kept=len(skipped), failed=len(failed), left=left))
            lines.append(tr("The conversion was cancelled. Files left unprocessed: {count}.", count=left))
        lines.append(tr("1 file was converted.") if len(done) == 1
                     else tr("{count} files were converted.", count=len(done)))
        if done:
            lines.append(tr("The first one: {path}", path=done[0][1]))
        if skipped:
            lines.append(tr("{count} existing output files were left unchanged.", count=len(skipped)))
        if failed:
            lines.append(tr("1 file could not be converted:") if len(failed) == 1
                         else tr("{count} files could not be converted:", count=len(failed)))
            lines += bullets([f"{src.name}: {message(problem)}" for src, problem in failed], MAX_REPORT_LINES)
        if self.same_format:
            lines.append(tr("Files already in {format} format, left unchanged: {count}",
                            format=self.fmt.get().upper(), count=self.same_format))
        if stopped:
            lines.append(tr("You stopped 1 file that took too long:") if len(stopped) == 1
                         else tr("You stopped {count} files that took too long:", count=len(stopped)))
            lines += bullets([Path(src).name for src in stopped], MAX_REPORT_LINES)
        counts = [fb2_replace.taken_from(report) for _, report in self.notes]
        self.notes = [(src, rest) for (src, _), (_, rest) in zip(self.notes, counts) if rest]
        if any(made is not None for made, _ in counts):
            lines.append(tr("Replacements made: {count}", count=sum(made or 0 for made, _ in counts)))
        lost, other = batch_report(self.notes)
        lines = lost + lines + other + [message(note) for note in batch_notes(done)]
        if self.unread:
            lines += ["", unread_text(self.unread)]
        if self.watch.left:
            lines += ["", tr(LEFT)]
        (messagebox.showwarning if failed or lost or stopped or self.unread or self.watch.left else messagebox.showinfo)(
            TITLE, "\n".join(lines), parent=self.root)


LEFT = ("The conversion could not be stopped completely. It continues in the background without saving anything and ends "
        "when you close Konvertum.")
MAX_REPORT_LINES = 15
MAX_UNREAD = 5
MAX_LOST = 10  # places where text is missing that are named one by one
MAX_NOTED = 5  # converted files whose other notes are named after many files
MAX_NOTE = 200  # letters of a note about one of many files


def unread_text(unread):
    """The files and folders that could not be opened in a search, as text for a dialog box."""
    lines = [tr("Files and folders that could not be opened and are left out: {count}", count=len(unread))]
    lines += ["• " + message(f"Cannot read {path}: {problem}") for path, problem in unread[:MAX_UNREAD]]
    if len(unread) > MAX_UNREAD:
        lines.append(tr("…and {count} more.", count=len(unread) - MAX_UNREAD))
    return "\n".join(lines)


def bullets(texts, limit, rest="…and {count} more."):
    """The first texts as lines of a list; the line rest tells how many follow."""
    lines = ["• " + text for text in texts[:limit]]
    if len(texts) > limit:
        lines.append("• " + tr(rest, count=len(texts) - limit))
    return lines


def report_text(report):
    """The warnings as a short message for a dialog box, those about lost text first."""
    alone = [note for note in report if ONLY_PICTURES.fullmatch(note)]
    if alone:
        rest = [note for note in report if note not in alone]
        return "\n".join([tr("Warning: the result has no text, only pictures of the pages."), "", *map(message, alone),
                          *(["", report_text(rest)] if lost_and_other(rest)[0] else
                            ["", tr("Other notes:"), "", *bullets([message(note) for note in rest], MAX_REPORT_LINES)] if rest else [])])
    lost, other = lost_and_other(report)
    if not lost:
        return "\n".join([tr("The file was converted, with these notes:"), "",
                          *bullets([message(note) for note in other], MAX_REPORT_LINES)])
    lines = [tr("The file was converted, but some text is missing:"), "",
             *bullets([message(note) for note in lost], MAX_LOST, "Text is also missing in {count} more places.")]
    if other:
        lines += ["", tr("Other notes:"), "", *bullets([message(note) for note in other], MAX_NOTED)]
    return "\n".join(lines)


def batch_report(notes):
    """The notes about single files after many were converted, as lines for a dialog box: about lost text, about the
    rest. Each file is named once, with its first note."""
    def line(src, texts):
        text = message(texts[0])
        if len(text) > MAX_NOTE:
            text = text[:MAX_NOTE].rsplit(" ", 1)[0] + " …"
        return f"{src.name}: {text}" + (" " + tr("(+{count} more)", count=len(texts) - 1) if len(texts) > 1 else "")

    alone = [Path(src).name for src, report in notes if only_pictures(report)]
    parted = [(Path(src), *lost_and_other([note for note in report if not ONLY_PICTURES.fullmatch(note)])) for src, report in notes]
    lost = [(src, texts) for src, texts, _ in parted if texts]
    other = [(src, texts) for src, missing, texts in parted if texts and not missing]
    lost_lines = other_lines = []
    if lost:
        lost_lines = [tr("Some text is missing in 1 file:") if len(lost) == 1 else
                      tr("Some text is missing in {count} files:", count=len(lost)),
                      *bullets([line(*entry) for entry in lost], MAX_LOST, "Text is also missing in {count} more files.")]
        lost_lines.append("")
    if alone:
        lost_lines = [tr("Warning: these files have no text in the result, only pictures of the pages (scans or drawn text):"),
                      *bullets(alone, MAX_LOST, "Other files with only pictures of the pages: {count}."), "", *lost_lines]
    if other:
        other_lines = ["", tr("Notes about the converted files:"),
                       *bullets([line(*entry) for entry in other], MAX_NOTED, "Files with notes that are not shown here: {count}.")]
    return lost_lines, other_lines


SCALE = 1.0  # screen points per pixel of the original design: 1.25 on a Windows screen set to 125%


def px(size):
    """A size in pixels, grown with the screen's scale setting."""
    return round(size * SCALE)


def sized(image):
    """The picture grown with the screen's scale setting (in steps of a quarter)."""
    quarters = round(SCALE * 4)
    if quarters <= 4:
        return image
    return image.zoom(quarters).subsample(4)


def sharp_on_windows():
    """Tell Windows that the program draws its window at the screen's own scale. Otherwise Windows,
    set to 125% or 150%, stretches the finished window like a picture, and its letters look blurry."""
    if sys.platform != "win32":
        return
    import ctypes
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # Windows 8.1 and newer
    except (AttributeError, OSError):
        try:
            ctypes.windll.user32.SetProcessDPIAware()  # Windows 7
        except (AttributeError, OSError):
            pass


def tick_box(size, border, fill, tick=None, gap=0):
    """A tick box picture: a square with a border of one point, and a tick in it if a colour is given;
    gap pixels on its right are left empty (see-through), as space before the label."""
    image = tk.PhotoImage(width=size + gap, height=size)
    line = max(1, round(size / 13))
    image.put(border, to=(0, 0, size, size))
    image.put(fill, to=(line, line, size - line, size - line))
    if tick:
        width = max(2, round(size / 7))
        points = [(round(size * 0.22), round(size * 0.50)), (round(size * 0.42), round(size * 0.70)),
                  (round(size * 0.78), round(size * 0.28))]
        for (x0, y0), (x1, y1) in zip(points, points[1:]):
            steps = max(abs(x1 - x0), abs(y1 - y0))
            for k in range(steps + 1):
                x, y = x0 + (x1 - x0) * k // steps, y0 + (y1 - y0) * k // steps
                image.put(tick, to=(x, y - width // 2, x + 1, y - width // 2 + width))
    return image


def white_tick_boxes(root):
    """Tick boxes drawn by the program itself, white with a dark tick, so that they look the same on
    every computer: Windows with Python 3.14 (Tk 9) draws them grey."""
    size, gap = px(13), px(5)
    images = {
        "normal": tick_box(size, "#333333", "#ffffff", gap=gap),
        "hot": tick_box(size, "#0067c0", "#ffffff", gap=gap),
        "selected": tick_box(size, "#333333", "#ffffff", "#000000", gap),
        "selected hot": tick_box(size, "#0067c0", "#ffffff", "#000000", gap),
        "disabled": tick_box(size, "#a0a0a0", "#f0f0f0", gap=gap),
        "selected disabled": tick_box(size, "#a0a0a0", "#f0f0f0", "#a0a0a0", gap),
    }
    root.tick_images = images  # kept so they are not garbage-collected
    style = ttk.Style(root)
    style.element_create("White.indicator", "image", images["normal"],
                         ("disabled", "selected", images["selected disabled"]), ("disabled", images["disabled"]),
                         ("active", "selected", images["selected hot"]), ("selected", images["selected"]),
                         ("active", images["hot"]), sticky="")
    style.layout("TCheckbutton", [("Checkbutton.padding", {"sticky": "nswe", "children": [
        ("White.indicator", {"side": "left", "sticky": ""}),
        ("Checkbutton.focus", {"side": "left", "sticky": "w", "children": [
            ("Checkbutton.label", {"sticky": "nswe"})]})]})])


def white_fields(root):
    """White drop-down boxes and text fields, as on Windows: the usual look of Tk on Linux draws the
    drop-down boxes grey. A box that cannot be used stays grey."""
    style = ttk.Style(root)
    style.configure("TEntry", fieldbackground="#ffffff")
    style.map("TCombobox", fieldbackground=[("disabled", style.lookup("TFrame", "background")),
                                            ("readonly", "#ffffff")])
    root.option_add("*TCombobox*Listbox.background", "#ffffff")


def main():
    global SCALE
    sharp_on_windows()
    root = tk.Tk()
    if sys.platform == "win32":
        try:
            SCALE = max(1.0, root.winfo_fpixels("1i") / 96)
        except tk.TclError:
            pass
    try:
        root.iconbitmap(default=str(resource("icon.ico")))  # Windows; also used by the Help windows
    except tk.TclError:
        try:  # Linux: Tk cannot load .ico there
            root.icon = tk.PhotoImage(file=str(resource("icon.png")))
            root.iconphoto(True, root.icon)
        except tk.TclError:
            pass  # icons not generated yet
    try:
        white_tick_boxes(root)
    except tk.TclError:
        pass  # the usual tick boxes of the system stay
    if sys.platform not in ("win32", "darwin"):
        white_fields(root)
    keys_in_every_layout(root)
    fb2_i18n.load_language()
    app = App(root)
    root.report_callback_exception = app.unexpected
    root.mainloop()
    app.watch.close()


if __name__ == "__main__":
    main()
