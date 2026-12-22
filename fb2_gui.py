#!/usr/bin/env python3
"""Small graphical front end for fb2_to_docx.

Usage:
    python fb2_gui.py
"""
import gc
import sys
import threading
import tkinter as tk
import webbrowser
from datetime import date
from pathlib import Path
from tkinter import filedialog, scrolledtext, ttk

import fb2_cancel
import fb2_i18n
from fb2_i18n import LANGUAGES, message, tr
import fb2_dialogs as messagebox  # own windows: the system's boxes ignore the chosen language
from fb2_to_docx import (
    ALL_LEVELS, DEFAULT_FONT_SIZE, FORMATS, KINDLE_FORMATS, IN_PROGRESS, LIBREOFFICE_URL, Cancelled, Options,
    MONTHS, __version__, convert_file, release_date, batch_notes, books_for, convert_many, default_output, find_books, find_soffice, formats_for, holds_books,
    is_other, kind_of, plan_batch, remove_part)
from fb2_update import PROJECT_URL, RELEASES_URL, UpdateError, is_newer, latest_version

TITLE = "Konvertum"
DESCRIPTION = ("A free e-book and document converter. It converts books and documents between FB2, EPUB, Kindle, "
               "DOCX, ODT, RTF, PDF, TXT, HTML and Markdown, keeping their chapters, footnotes, pictures, tables "
               "and table of contents. It works offline and needs no other program.")
READY = {  # the line under the buttons once a file of each kind is chosen
    "word": "Ready. A Word file can become an FB2 or EPUB book or an ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "epub": "Ready. An EPUB book can become an FB2 book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "kindle": "Ready. A Kindle book can become an FB2 or EPUB book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown "
              "file.",
    "html": "Ready. A web page can become an FB2 or EPUB book or a DOCX, ODT, RTF, PDF, TXT or Markdown file.",
    "md": "Ready. A Markdown file can become an FB2 or EPUB book or a DOCX, ODT, RTF, PDF, TXT or HTML file.",
    "txt": "Ready. A text file can become an FB2 or EPUB book or a DOCX, ODT, RTF, PDF, HTML or Markdown file.",
    "cbz": "Ready. A comic book can become an FB2 or EPUB book or a DOCX, ODT, RTF, PDF, TXT, HTML or Markdown file.",
    "rtf": "Ready. An RTF file can become an FB2 or EPUB book or a DOCX, ODT, PDF, TXT, HTML or Markdown file.",
    "doc": "Ready. An old Word document can become an FB2 or EPUB book or a DOCX, ODT, RTF, PDF, TXT, HTML or "
           "Markdown file.",
    "odt": "Ready. An ODT file can become an FB2 or EPUB book or a DOCX, RTF, PDF, TXT, HTML or Markdown file.",
}
TOC_CHOICES = {"1": 1, "2": 2, "3": 3, "All": ALL_LEVELS}
BREAK_CHOICES = {
    "Never": 0,
    "Each chapter": 1,
    "Chapters and level-2 headings": 2,
    "Headings of levels 1 to 3": 3,
}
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
SIZE_CHOICES = {str(n): n for n in (10, 11, 12, 13, 14, 16, 18)}
MARGIN_CHOICES = {
    "Narrow (1.5 cm)": 1.5,
    "Normal (2 cm)": 2.0,
    "Wide (2.5 cm)": 2.5,
    "Very wide (3 cm)": 3.0,
}
PAPER_CHOICES = {
    "A4 (21 × 29.7 cm)": "a4",
    "A5 (14.8 × 21 cm)": "a5",
    "B5 (17.6 × 25 cm)": "b5",
    "US Letter (21.6 × 27.9 cm)": "letter",
}
ENCODING_CHOICES = {
    "UTF-8 (recommended)": "utf-8",
    "UTF-8 with BOM (for older Windows programs)": "utf-8-bom",
    "Windows-1251 (Cyrillic, for older e-book readers)": "windows-1251",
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
    "Windows-1250 (Central European)": "windows-1250",
}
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
FOLDER_CHOICES = {  # what Folder… looks for; the first one is chosen at the start, as before
    "FB2 books only": False,
    "Every kind of file this program reads": True,
}
NAME_CHOICES = {  # how the results are named when many books are converted at once
    "Same base name as the input file": "{file}",
    "Author folder, then the title": r"{last} {first}\{title}",
    "Author - Title": "{last} {first} - {title}",
    "Series folder, then number and title": r"{series}\{number} {title}",
}
NAME_EXAMPLES = {
    "Same base name as the input file": "my_book.fb2 becomes my_book.docx",
    "Author folder, then the title": "Smith John\\My book.docx",
    "Author - Title": "Smith John - My book.docx",
    "Series folder, then number and title": "My series\\1 My book.docx",
}


# The Settings choices kept between starts: name in the settings file -> the choices of that list, or
# None for a tick box. The values are saved, not the labels, so that a label worded differently in a
# later version still finds its choice.
REMEMBERED = {
    "toc_levels": TOC_CHOICES, "breaks": BREAK_CHOICES, "no_pictures": None, "no_title_page": None,
    "blue_links": None, "info_page": None, "cover_thumbnail": None, "deleted_text": None, "font": FONT_CHOICES,
    "font_size": SIZE_CHOICES, "margins": MARGIN_CHOICES, "paper": PAPER_CHOICES, "encoding": ENCODING_CHOICES,
    "epub_maker": EPUB_CHOICES, "epub_spacing": SPACING_CHOICES, "pdf_maker": EPUB_CHOICES,
    "rtf_maker": EPUB_CHOICES, "folder_kinds": FOLDER_CHOICES, "names": NAME_CHOICES,
}


SHOWN_FORMATS = FORMATS + ("fb2",)  # in the order of the buttons of the main window
MIN_SHOWN = 2  # so that every file has a format it can become: a book cannot become its own format


def saved_choice(saved, name, default):
    """The label (or tick) of a remembered Settings choice, or default when nothing usable is saved."""
    value, choices = saved.get(name), REMEMBERED[name]
    if choices is None:
        return value if isinstance(value, bool) else default
    for label, choice in choices.items():
        if type(choice) is type(value) and choice == value:
            return label
    return default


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


def choice_box(parent, var, keys, width):
    """A drop-down list that shows the choices in the window language but keeps the
    English key of the chosen one in var.

    Windows paints a drop-down list blue while it has the keyboard focus, so the list never
    takes the focus by itself (when a tab is shown or the Tab key is pressed), and gives it
    back to its window as soon as a choice is made: no list is ever left blue."""
    box = ttk.Combobox(parent, values=[tr(k) for k in keys], width=width, state="readonly", takefocus=False)
    box.current(keys.index(var.get()))

    def chosen(event):
        var.set(keys[box.current()])
        box.selection_clear()
        box.winfo_toplevel().focus_set()
    box.bind("<<ComboboxSelected>>", chosen)
    return box


class App:
    def __init__(self, root):
        self.root = root
        root.title(TITLE)
        root.resizable(True, False)
        self.src = tk.StringVar()
        self.out = tk.StringVar()
        # The format and folders of the last conversion, remembered between starts.
        saved = fb2_i18n.load_settings()
        self.fmt = tk.StringVar(value=saved.get("format") if saved.get("format") in FORMATS else "docx")
        self.book_fmt = self.fmt.get()  # the format last chosen for FB2 books, kept while FB2 is chosen
        self.input_dir = saved.get("input_folder") if isinstance(saved.get("input_folder"), str) else None
        self.output_dir = saved.get("output_folder") if isinstance(saved.get("output_folder"), str) else None
        self.names = tk.StringVar(value=next(iter(NAME_CHOICES)))
        self.folder_kinds = tk.StringVar(value=next(iter(FOLDER_CHOICES)))
        self.toc_levels = tk.StringVar(value="3")
        self.breaks = tk.StringVar(value="Never")
        self.no_pictures = tk.BooleanVar(value=False)
        self.no_title_page = tk.BooleanVar(value=False)
        self.blue_links = tk.BooleanVar(value=False)
        self.info_page = tk.BooleanVar(value=False)
        self.cover_thumbnail = tk.BooleanVar(value=False)
        self.deleted_text = tk.BooleanVar(value=False)
        self.font = tk.StringVar(value=next(iter(FONT_CHOICES)))
        self.font_size = tk.StringVar(value=str(DEFAULT_FONT_SIZE))
        self.margins = tk.StringVar(value="Normal (2 cm)")
        self.paper = tk.StringVar(value=next(iter(PAPER_CHOICES)))
        self.encoding = tk.StringVar(value=next(iter(ENCODING_CHOICES)))
        self.epub_maker = tk.StringVar(value=next(iter(EPUB_CHOICES)))
        self.epub_spacing = tk.StringVar(value=next(iter(SPACING_CHOICES)))
        self.pdf_maker = tk.StringVar(value=next(iter(EPUB_CHOICES)))
        self.rtf_maker = tk.StringVar(value=next(iter(EPUB_CHOICES)))
        # Not remembered: an encoding chosen for one odd file must not apply to the files of next month.
        self.input_encoding = tk.StringVar(value=next(iter(INPUT_ENCODING_CHOICES)))
        # The format buttons shown in the main window: all of them unless some are unticked in Settings.
        self.shown = {fmt: tk.BooleanVar(value=True) for fmt in SHOWN_FORMATS}
        self.restore_settings(saved.get("settings"))
        self.status = tk.StringVar(value="")  # progress and results; empty until something happens
        self.sources = []  # files or folders chosen with the buttons
        self.sources_text = ""  # what the input box showed for them
        self.worker = None
        self.cancelling = False  # Cancel was pressed and the conversion is stopping
        self.confirmed = None  # output path whose replacement the Save as dialog already confirmed
        self.result = None
        self.progress = None  # (done, total) while converting many books
        self.settings_window = None
        self.settings_tab = 0  # the Settings tab shown last
        self.frame = None
        self.build()
        self.folder_kinds.trace_add("write", lambda *_: self.update_mode())  # FB2 for a folder of other files

    def restore_settings(self, saved):
        """Put back the Settings choices of the last start, and remember every later change.
        Without saved choices (the first start) every setting keeps its usual default."""
        saved = saved if isinstance(saved, dict) else {}
        self.usual = {name: getattr(self, name).get() for name in REMEMBERED}
        for name in REMEMBERED:
            var = getattr(self, name)
            var.set(saved_choice(saved, name, var.get()))
            var.trace_add("write", lambda *_: self.save_choices())
        shown = saved.get("formats")
        if isinstance(shown, list) and len({f for f in shown if f in self.shown}) >= MIN_SHOWN:
            for fmt, var in self.shown.items():
                var.set(fmt in shown)
        for var in self.shown.values():
            var.trace_add("write", lambda *_: self.shown_changed())

    def usual_settings(self):
        """Put every Settings choice back to how the program starts the first time."""
        for name, value in self.usual.items():
            getattr(self, name).set(value)
        for var in self.shown.values():
            var.set(True)
        self.input_encoding.set(next(iter(INPUT_ENCODING_CHOICES)))
        self.settings_tab = self.settings_window.tabs.index("current")
        self.settings_window.destroy()
        self.show_settings()

    def save_choices(self):
        """Write the current Settings choices to the settings file."""
        values = {}
        for name, choices in REMEMBERED.items():
            value = getattr(self, name).get()
            values[name] = bool(value) if choices is None else choices[value]
        values["formats"] = [fmt for fmt, var in self.shown.items() if var.get()]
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
        ttk.Entry(frame, textvariable=self.src, width=50).grid(row=0, column=1, sticky="ew", padx=5)
        buttons = ttk.Frame(frame)
        buttons.grid(row=0, column=2, sticky="ew")
        ttk.Button(buttons, text=tr("Files…"), command=self.pick_input).pack(side="left", fill="x", expand=True)
        ttk.Button(buttons, text=tr("Folder…"), command=self.pick_folder).pack(side="left", fill="x", expand=True)

        ttk.Label(frame, text=tr("Format:")).grid(row=1, column=0, sticky="w", pady=5)
        formats = ttk.Frame(frame)
        formats.grid(row=1, column=1, sticky="w", padx=5)
        self.format_buttons = []
        for fmt in FORMATS + ("fb2",):  # FB2 can be chosen for every file that is not an FB2 book
            button = ttk.Radiobutton(formats, text=fmt.upper(), value=fmt, variable=self.fmt,
                                     command=self.format_changed)
            self.format_buttons.append((fmt, button))  # shown by update_mode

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
        center(win, self.root)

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

        ttk.Label(program, text=TITLE, font=("TkDefaultFont", 16, "bold")).pack(anchor="w")
        months = fb2_i18n.MONTHS_RU if fb2_i18n.language == "ru" else MONTHS
        ttk.Label(program, text=tr("Version {version}, {date}", version=__version__,
                                   date=release_date(months))).pack(anchor="w", pady=(2, 10))
        ttk.Label(program, text=tr(DESCRIPTION), wraplength=px(380), justify="left").pack(anchor="w")
        link = ttk.Label(program, text=PROJECT_URL, foreground="blue", cursor="hand2")
        link.pack(anchor="w", pady=(10, 0))
        link.bind("<Button-1>", lambda event: webbrowser.open(PROJECT_URL))

        for name in (logo_name(), "ism_logo.png"):
            try:
                win.logo = sized(tk.PhotoImage(file=str(resource(name))))  # kept so it is not garbage-collected
            except tk.TclError:
                continue  # logo not generated yet
            ttk.Label(maker, image=win.logo).pack(pady=(10, 10))
            break
        ttk.Label(maker, text="International Stupid Machines").pack()
        ttk.Label(maker, text=tr("All the rights belong to their owners")).pack(pady=(8, 0))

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
        win.title(tr("{title} – Settings", title=TITLE))
        win.resizable(False, False)
        win.transient(self.root)
        frame = ttk.Frame(win, padding=15)
        frame.pack(fill="both", expand=True)
        tabs = ttk.Notebook(frame)
        tabs.grid(row=0, column=0, sticky="ew")
        main = ttk.Frame(tabs, padding=10)
        advanced = ttk.Frame(tabs, padding=10)
        tabs.add(main, text=tr("Main"))
        tabs.add(advanced, text=tr("Advanced"))
        win.tabs = tabs
        tabs.select(self.settings_tab)
        tabs.bind("<<NotebookTabChanged>>", lambda event: setattr(self, "settings_tab", tabs.index("current")))

        book = ttk.LabelFrame(main, text=tr("Output file"), padding=(10, 5))
        book.grid(row=0, column=0, sticky="ew")
        ttk.Label(book, text=tr("Levels in the table of contents:")).grid(row=0, column=0, sticky="w")
        choice_box(book, self.toc_levels, list(TOC_CHOICES), 6).grid(row=0, column=1, sticky="w", padx=5, pady=3)
        ttk.Label(book, text=tr("Start on a new page:")).grid(row=1, column=0, sticky="w")
        choice_box(book, self.breaks, list(BREAK_CHOICES), 30).grid(row=1, column=1, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(book, text=tr("Leave out pictures"), variable=self.no_pictures).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(5, 0))
        ttk.Checkbutton(book, text=tr("Leave out the cover and the title page"), variable=self.no_title_page).grid(
            row=3, column=0, columnspan=2, sticky="w")
        ttk.Checkbutton(book, text=tr("Make table-of-contents links blue and underlined"), variable=self.blue_links).grid(
            row=4, column=0, columnspan=2, sticky="w")
        ttk.Checkbutton(book, text=tr("Add a page about the book: annotation, series, translator, publisher"),
                        variable=self.info_page).grid(row=5, column=0, columnspan=2, sticky="w")

        page = ttk.LabelFrame(main, text=tr("Page and text"), padding=(10, 5))
        page.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        for row, (label, var, keys, width) in enumerate((
                ("Font:", self.font, list(FONT_CHOICES), 36),
                ("Font size:", self.font_size, list(SIZE_CHOICES), 6),
                ("Margins:", self.margins, list(MARGIN_CHOICES), 24),
                ("Paper size:", self.paper, list(PAPER_CHOICES), 30),
                ("EPUB line spacing:", self.epub_spacing, list(SPACING_CHOICES), 36))):
            ttk.Label(page, text=tr(label)).grid(row=row, column=0, sticky="w")
            choice_box(page, var, keys, width).grid(row=row, column=1, sticky="w", padx=5, pady=3)

        many = ttk.LabelFrame(main, text=tr("When converting many files at once"), padding=(10, 5))
        many.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        ttk.Label(many, text=tr("What to look for in a folder:")).grid(row=0, column=0, sticky="w")
        choice_box(many, self.folder_kinds, list(FOLDER_CHOICES), 36).grid(row=0, column=1, sticky="w", padx=5,
                                                                           pady=3)
        ttk.Label(many, text=tr("File names:")).grid(row=1, column=0, sticky="w")
        choice_box(many, self.names, list(NAME_CHOICES), 36).grid(row=1, column=1, sticky="w", padx=5, pady=3)
        example = ttk.Label(many, foreground="gray")
        example.grid(row=2, column=0, columnspan=2, sticky="w")

        def show_example(*_):
            example.config(text=tr("For example: {example}", example=tr(NAME_EXAMPLES[self.names.get()])))
        show_example()
        win.example_trace = self.names.trace_add("write", show_example)
        win.bind("<Destroy>", lambda event: event.widget is win and self.names.trace_remove(
            "write", win.example_trace))

        reading = ttk.LabelFrame(advanced, text=tr("Input files"), padding=(10, 5))
        reading.grid(row=0, column=0, sticky="ew")
        ttk.Label(reading, text=tr("Encoding of text files:")).grid(row=0, column=0, sticky="w")
        choice_box(reading, self.input_encoding, list(INPUT_ENCODING_CHOICES), 36).grid(
            row=0, column=1, sticky="w", padx=5, pady=3)
        ttk.Label(reading, text=tr("For TXT, Markdown, HTML and FB2 files whose letters come out wrong. A file that "
                                   "starts with a byte order mark (BOM) is always read by that mark. This choice is "
                                   "not remembered: at the next start it is Automatic again."),
                  foreground="gray", wraplength=px(520), justify="left").grid(row=1, column=0, columnspan=2, sticky="w")
        ttk.Checkbutton(reading, text=tr("Keep text deleted with Track Changes, struck out (Word, RTF and ODT files)"),
                        variable=self.deleted_text).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))

        files = ttk.LabelFrame(advanced, text=tr("Output files"), padding=(10, 5))
        files.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        for row, (label, var, keys) in enumerate((
                ("Make RTF files with:", self.rtf_maker, list(EPUB_CHOICES)),
                ("Make PDF files with:", self.pdf_maker, list(EPUB_CHOICES)),
                ("Make EPUB files with:", self.epub_maker, list(EPUB_CHOICES)),
                ("TXT file encoding:", self.encoding, list(ENCODING_CHOICES)))):
            ttk.Label(files, text=tr(label)).grid(row=row, column=0, sticky="w")
            choice_box(files, var, keys, 40).grid(row=row, column=1, sticky="w", padx=5, pady=3)
        ttk.Checkbutton(files, text=tr("Show the cover as the file thumbnail in Windows Explorer (DOCX only)"),
                        variable=self.cover_thumbnail).grid(row=4, column=0, columnspan=2, sticky="w", pady=(5, 0))

        window = ttk.LabelFrame(main, text=tr("Program window"), padding=(10, 5))
        window.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        ttk.Label(window, text=tr("Language:")).grid(row=0, column=0, sticky="w")
        codes = list(LANGUAGES)
        language = ttk.Combobox(window, values=list(LANGUAGES.values()), width=10, state="readonly",
                                takefocus=False)
        language.current(codes.index(fb2_i18n.language))
        language.bind("<<ComboboxSelected>>", lambda event: self.set_language(codes[language.current()]))
        language.grid(row=0, column=1, sticky="w", padx=5, pady=3)
        ttk.Label(window, text=tr("Formats shown:")).grid(row=1, column=0, sticky="w")
        ticks = ttk.Frame(window)
        ticks.grid(row=1, column=1, sticky="w", padx=5, pady=3)
        for fmt, var in self.shown.items():
            ttk.Checkbutton(ticks, text=fmt.upper(), variable=var, takefocus=False).pack(side="left", padx=(0, 6))
        ttk.Label(window, text=tr("Untick the formats you never use to hide them in the main window. At least two "
                                  "stay."), foreground="gray", wraplength=px(520), justify="left").grid(
            row=2, column=0, columnspan=2, sticky="w")

        ttk.Label(frame, text=tr("These settings apply to the next conversion and are remembered, except the "
                                 "encoding of text files."),
                  foreground="gray", wraplength=px(520), justify="left").grid(row=5, column=0, sticky="w", pady=(10, 0))
        buttons = ttk.Frame(frame)
        buttons.grid(row=6, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(buttons, text=tr("Restore default settings"), command=self.usual_settings).pack(side="left")
        ttk.Button(buttons, text=tr("Close"), command=win.destroy).pack(side="right")
        center(win, self.root)
        win.after_idle(lambda: win.winfo_exists() and win.focus_set())  # nothing in the window has the focus

    def set_language(self, code):
        """Switch the window language at once, and remember it for the next start."""
        if code == fb2_i18n.language:
            return
        fb2_i18n.save_language(code)
        self.settings_tab = self.settings_window.tabs.index("current")
        self.settings_window.destroy()
        self.status.set("")
        self.build()
        self.show_settings()

    def options(self):
        return Options(
            toc_levels=TOC_CHOICES[self.toc_levels.get()],
            page_breaks=BREAK_CHOICES[self.breaks.get()],
            pictures=not self.no_pictures.get(),
            title_page=not self.no_title_page.get(),
            blue_links=self.blue_links.get(),
            font=FONT_CHOICES[self.font.get()],
            font_size=SIZE_CHOICES[self.font_size.get()],
            margins=MARGIN_CHOICES[self.margins.get()],
            paper=PAPER_CHOICES[self.paper.get()],
            info_page=self.info_page.get(),
            cover_thumbnail=self.cover_thumbnail.get(),
            text_encoding=ENCODING_CHOICES[self.encoding.get()],
            epub_maker=EPUB_CHOICES[self.epub_maker.get()],
            epub_spacing=SPACING_CHOICES[self.epub_spacing.get()],
            pdf_maker=EPUB_CHOICES[self.pdf_maker.get()],
            rtf_maker=EPUB_CHOICES[self.rtf_maker.get()],
            input_encoding=INPUT_ENCODING_CHOICES[self.input_encoding.get()],
            deleted_text=self.deleted_text.get(),
        )

    def chosen(self):
        """The files and folders to convert, from the buttons or typed in the input box."""
        text = self.src.get().strip()
        if self.sources and text == self.sources_text:
            return self.sources
        return [Path(text)] if text else []

    def is_batch(self):
        sources = self.chosen()
        return len(sources) > 1 or any(p.is_dir() or holds_books(p) for p in sources)

    def others_only(self):
        """True when every chosen file is one that is read into an FB2 book (a Word file, an EPUB or Kindle
        book, a web page, a Markdown, text or RTF file), so FB2 can be chosen."""
        sources = self.chosen()
        return bool(sources) and all(is_other(p) and not p.is_dir() for p in sources)

    def allowed_formats(self):
        """The formats that can be chosen for the chosen files: each can become FB2 or any format but its
        own. When FB2 books are chosen too, their formats apply, and another file that cannot become the
        chosen format becomes FB2."""
        if not self.others_only():
            sources = self.chosen()
            if self.every_kind() and len(sources) == 1 and sources[0].is_dir():
                return FORMATS + ("fb2",)  # the folder's other files become FB2; its FB2 books stay as they are
            return FORMATS
        allowed = KINDLE_FORMATS
        for src in self.chosen():
            allowed = tuple(f for f in allowed if f in formats_for(src))
        return allowed

    def update_mode(self):
        batch = self.is_batch()
        self.out_label.config(text=tr("Output folder:") if batch else tr("Output file:"))
        self.out_button.config(text=tr("Choose…") if batch else tr("Save as…"))
        allowed = self.allowed_formats()
        visible = [fmt for fmt, _ in self.format_buttons if self.shown[fmt].get()]
        if not any(fmt in allowed for fmt in visible):  # cannot happen with two formats shown; just in case
            visible = [fmt for fmt, _ in self.format_buttons]
        usable = [fmt for fmt in allowed if fmt in visible]
        if self.fmt.get() not in usable:
            self.fmt.set(self.book_fmt if self.book_fmt in usable else usable[0])
        for fmt, button in self.format_buttons:
            button.pack_forget()
            if fmt in visible:
                button.pack(side="left", padx=(0, 10))
            button.state(["!disabled"] if fmt in allowed else ["disabled"])

    def set_sources(self, sources):
        self.sources = sources
        if len(sources) == 1:
            self.sources_text = str(sources[0])
        else:
            self.sources_text = tr("{count} files: ", count=len(sources)) + "; ".join(p.name for p in sources)
        self.src.set(self.sources_text)
        self.confirmed = None
        if self.others_only():
            self.fmt.set("fb2")  # the usual result for every file that is not an FB2 book
        self.update_mode()
        if self.is_batch():
            first = sources[0]
            self.out.set(str(first if first.is_dir() else first.parent))
            self.status.set(tr("Ready. The names of the output files can be chosen in Settings."))
        else:
            self.out.set(str(default_output(sources[0], self.fmt.get())))
            self.status.set(tr(READY.get(kind_of(sources[0]), "Ready.")))
        self.update_mode()

    def pick_input(self):
        paths = filedialog.askopenfilenames(
            title=tr("Choose one or more books or documents"), parent=self.root, initialdir=self.start_dir(self.input_dir),
            filetypes=[(tr("All books and documents"),
                        "*.fb2 *.zip *.docx *.docm *.doc *.odt *.epub *.mobi *.prc *.azw *.azw3 *.html *.htm *.xhtml *.md "
                        "*.markdown *.txt *.rtf *.cbz"),
                       (tr("FictionBook files"), "*.fb2 *.zip"),
                       (tr("Word files"), "*.docx *.docm *.doc"),
                       (tr("ODT files"), "*.odt"),
                       (tr("EPUB books"), "*.epub"),
                       (tr("Kindle books"), "*.mobi *.prc *.azw *.azw3"),
                       (tr("Web pages"), "*.html *.htm *.xhtml"),
                       (tr("Markdown files"), "*.md *.markdown"),
                       (tr("Text files"), "*.txt"),
                       (tr("RTF files"), "*.rtf"),
                       (tr("Comic books"), "*.cbz"), (tr("All files"), "*.*")],
        )
        if paths:
            self.set_sources([Path(p) for p in paths])

    def pick_folder(self):
        title = ("Choose a folder with books or documents (subfolders are included)" if self.every_kind()
                 else "Choose a folder with FB2 books (subfolders are included)")
        path = filedialog.askdirectory(title=tr(title), parent=self.root, initialdir=self.start_dir(self.input_dir))
        if path:
            self.set_sources([Path(path)])

    def format_changed(self):
        fmt = self.fmt.get()
        if fmt in FORMATS:
            self.book_fmt = fmt
        makers = {"epub": self.epub_maker, "pdf": self.pdf_maker, "rtf": self.rtf_maker}
        builtin = fmt in makers and EPUB_CHOICES[makers[fmt].get()] == "builtin"
        if fmt in makers and not builtin and find_soffice() is None:
            question = {
                "epub": "Making EPUB files with LibreOffice is chosen in Settings, but LibreOffice is not "
                        "installed on this computer.\n\nUse this program's own EPUB maker instead? "
                        "It needs no LibreOffice.",
                "pdf": "Making PDF files with LibreOffice is chosen in Settings, but LibreOffice is not "
                       "installed on this computer.\n\nUse this program's own PDF maker instead? "
                       "It needs no LibreOffice.",
                "rtf": "Making RTF files with LibreOffice is chosen in Settings, but LibreOffice is not "
                       "installed on this computer.\n\nUse this program's own RTF maker instead? "
                       "It needs no LibreOffice."}[fmt]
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
            self.out.set(str(Path(self.out.get().strip()).with_suffix("." + fmt)))

    def pick_output(self):
        if self.is_batch():
            path = filedialog.askdirectory(title=tr("Choose the folder for the output files"), parent=self.root,
                                           initialdir=self.out.get().strip() or self.start_dir(self.output_dir))
            if path:
                self.out.set(path)
            return
        fmt = self.fmt.get()
        current = Path(self.out.get().strip()) if self.out.get().strip() else None
        others = [f for f in self.allowed_formats() if f != fmt]
        types = [(tr("FB2 book") if f == "fb2" else tr("Markdown text") if f == "md"
                  else tr("{format} document", format=f.upper()), "*." + f) for f in [fmt] + others]
        path = filedialog.asksaveasfilename(
            title=tr("Save as"), parent=self.root,
            defaultextension="." + fmt,
            filetypes=types,
            initialdir=str(current.parent) if current else self.start_dir(self.output_dir),
            initialfile=current.name if current else None,
        )
        if path:
            ext = Path(path).suffix.lower().lstrip(".")
            if ext in self.allowed_formats():
                self.fmt.set(ext)
                if ext in FORMATS:
                    self.book_fmt = ext
            self.out.set(path)
            self.confirmed = path

    def busy(self, target, *args):
        self.result = None
        self.cancelling = False
        fb2_cancel.REQUEST.clear()
        self.worker = threading.Thread(target=target, args=args, daemon=True)
        self.worker.start()
        self.show_button(True)
        self.root.after(100, self.poll)

    def cancel(self):
        """Stop the running conversion. The conversion is asked to stop, and does so at its next
        check (each page, paragraph or picture; see fb2_cancel), where stopping is safe and leaves
        nothing behind."""
        worker = self.worker
        if worker is None or not worker.is_alive() or self.cancelling or self.result is not None:
            return
        self.cancelling = True
        self.button.state(["disabled"])
        self.status.set(tr("Cancelling…"))
        fb2_cancel.REQUEST.set()

    def start(self):
        self.update_mode()
        sources = self.chosen()
        if not sources:
            messagebox.showwarning(TITLE, tr("Choose an input file or folder first."), parent=self.root)
            return
        options = self.options()
        if self.is_batch():
            out_dir = self.out.get().strip()
            if not out_dir:
                first = sources[0]
                out_dir = str(first if first.is_dir() else first.parent)
                self.out.set(out_dir)
            self.status.set(tr("Reading input files…"))
            self.busy(self.run_plan, sources, out_dir, self.fmt.get(), NAME_CHOICES[self.names.get()], options,
                      self.every_kind())
            return
        src, out = str(sources[0]), self.out.get().strip()
        if not out:
            out = str(default_output(src, self.fmt.get()))
            self.out.set(out)
        if Path(out).exists() and out != self.confirmed and not messagebox.askyesno(
                TITLE, tr("{path}\n\nThis file already exists. Replace it?", path=out), parent=self.root):
            return
        self.status.set(tr("Converting…"))
        self.busy(self.run, src, out, options)

    def run(self, src, out, options):
        report = []
        try:
            self.result = ("ok", convert_file(src, out, report=report, options=options), report)
        except Cancelled:
            self.result = ("cancelled", None, None)
        except Exception as exc:  # report every failure in the window
            self.result = ("error", str(exc), report)

    def every_kind(self):
        """True if Folder… is to find every kind of file the program reads, not only FB2 books."""
        return FOLDER_CHOICES[self.folder_kinds.get()]

    def run_plan(self, sources, out_dir, fmt, pattern, options, every_kind=False):
        try:
            found = find_books(sources, every_kind=every_kind)
            books = books_for(found, fmt)
            if not books:
                if found:
                    raise ValueError(tr("Only FB2 books were found there, and they are FB2 files already."))
                raise ValueError(tr("No files that this program reads were found there." if every_kind
                                    else "No .fb2 or .zip files were found there."))
            self.result = ("plan", plan_batch(books, out_dir, fmt, pattern, options.input_encoding,
                                               options.deleted_text), options)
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
        try:
            self.result = ("many", convert_many(plan, options, replace, progress, outcome), None)
        except Cancelled:
            self.result = ("cancelled", outcome, len(plan))
        except Exception as exc:
            self.result = ("error", str(exc), [])
        finally:
            self.progress = None

    def poll(self):
        if self.worker.is_alive():
            if self.progress and not self.cancelling:
                i, total = self.progress
                self.status.set(tr("Converting file {number} of {total}…", number=i + 1, total=total))
            self.root.after(100, self.poll)
            return
        self.cancelling = False
        self.show_button(False)
        if self.result is None:  # Cancel came after the work was done, while the thread was ending
            self.result = ("cancelled", None, None)
        kind, value, extra = self.result
        if kind == "cancelled":
            self.cancelled(value, extra)
            return
        if kind in ("ok", "many"):
            self.remember(value if kind == "ok" else (value[0][0][1] if value[0] else None))
        if kind == "ok":
            self.status.set(tr("Saved {path} (see the notes)" if extra else "Saved {path}", path=value))
            if extra:
                self.show_report(extra)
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
        return folder if folder and Path(folder).is_dir() else None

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

    def cancelled(self, outcome, total):
        """After Cancel: clear away the half-written result and say what was done."""
        gc.collect()  # lets go of files the stopped conversion still held open, so they can be removed
        for part in list(IN_PROGRESS):
            if remove_part(part):
                IN_PROGRESS.discard(part)
        if outcome is None:
            self.status.set(tr("Cancelled. Nothing was saved."))
            return
        done, skipped, failed = outcome
        if done:
            self.remember(done[0][1])
        self.show_summary(done, skipped, failed, left=total - len(done) - len(skipped) - len(failed))

    def show_summary(self, done, skipped, failed, left=None):
        self.status.set(tr("{done} converted, {kept} kept, {failed} failed.",
                           done=len(done), kept=len(skipped), failed=len(failed)))
        lines = []
        if left is not None:  # cancelled half way
            self.status.set(tr("Cancelled: {done} converted, {kept} kept, {failed} failed, {left} left unprocessed.",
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
            lines += report_text([f"{src.name}: {message(problem)}" for src, problem in failed]).split("\n")[2:]
        lines += [message(note) for note in batch_notes(done)]
        (messagebox.showwarning if failed else messagebox.showinfo)(TITLE, "\n".join(lines), parent=self.root)


MAX_REPORT_LINES = 15


def report_text(report):
    """The warnings as a short message for a dialog box."""
    lines = [message(line) for line in report[:MAX_REPORT_LINES]]
    if len(report) > MAX_REPORT_LINES:
        lines.append(tr("…and {count} more.", count=len(report) - MAX_REPORT_LINES))
    return tr("The file was converted, with these notes:") + "\n\n" + "\n".join(
        "• " + line for line in lines)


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
    fb2_i18n.load_language()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
