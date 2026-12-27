"""The box in Settings in which a name for the output files is put together from the book's details.

The name is kept as a pattern of fb2_to_docx.name_from_pattern, such as "{author} - {title}", but the
window never shows it like that: each detail is a small block with its name, and the text between the
blocks is typed as usual.
"""
import string
import tkinter as tk
from tkinter import ttk

from fb2_i18n import tr

NAME_PARTS = {  # the details that can be chosen, in the order of their buttons
    "author": "Author", "last": "Last name", "first": "First name", "title": "Title",
    "series": "Series", "number": "Number in the series", "file": "Original name",
}
FIRST_NAME = "{file}"  # what the box holds until something else is put together
EXAMPLE_BOOK = {"last": "Smith", "first": "John", "title": "My book", "series": "My series"}
BLOCK = "#dbe9f9"


def pieces(pattern):
    """The pattern as a list of (field, "") and ("", text). ValueError if the box could not show it."""
    found = []
    for text, field, spec, conversion in string.Formatter().parse(pattern):
        if text:
            found.append(("", text))
        if field is not None:
            if field not in NAME_PARTS or spec or conversion:
                raise ValueError(field)
            found.append((field, ""))
    return found


def usable(pattern):
    """True for a saved pattern that the box can show."""
    try:
        return isinstance(pattern, str) and bool(pieces(pattern))
    except ValueError:
        return False


def example_details():
    """The details of an invented book, in the interface language, for the example under the box."""
    book = {key: tr(value) for key, value in EXAMPLE_BOOK.items()}
    return {"title": book["title"], "series": book["series"], "number": "1",
            "authors": [{"first": book["first"], "last": book["last"]}]}


class NameBox(ttk.Frame):
    """A one-line box for the name, with a button for each detail under it. var holds the pattern."""

    def __init__(self, parent, var, columns=4):
        super().__init__(parent)
        self.var = var
        self.blocks = {}  # name of a block's widget -> its field
        self.box = tk.Text(self, height=1, width=10, wrap="none", font="TkTextFont", relief="flat", borderwidth=0,
                           padx=4, pady=3, highlightthickness=1, highlightbackground="#8a8a8a",
                           highlightcolor="#0067c0", background="#ffffff", foreground="#000000",
                           insertbackground="#000000")
        self.box.grid(row=0, column=0, columnspan=columns, sticky="ew", pady=(0, 4))
        for place, (field, name) in enumerate(NAME_PARTS.items()):
            ttk.Button(self, text=tr(name), takefocus=False, command=lambda f=field: self.add(f)).grid(
                row=1 + place // columns, column=place % columns, sticky="ew")
        ttk.Button(self, text=tr("New folder"), takefocus=False, command=lambda: self.type_text("\\")).grid(
            row=1 + len(NAME_PARTS) // columns, column=len(NAME_PARTS) % columns, sticky="ew")
        for column in range(columns):
            self.columnconfigure(column, weight=1, uniform="names")
        for field, text in pieces(var.get()):
            if field:
                self.put_block(field)
            else:
                self.box.insert("end-1c", text)
        self.box.bind("<Return>", lambda event: "break")
        self.box.bind("<Tab>", self.leave)
        self.box.bind("<<Modified>>", self.changed)
        self.box.edit_modified(False)

    def leave(self, event):
        event.widget.tk_focusNext().focus_set()
        return "break"

    def put_block(self, field, where="end-1c"):
        block = tk.Frame(self.box, background=BLOCK, padx=3)
        name = tk.Label(block, text=tr(NAME_PARTS[field]), background=BLOCK, foreground="#000000", padx=0, pady=0,
                        borderwidth=0)
        cross = tk.Label(block, text="×", background=BLOCK, foreground="#555555", padx=0, pady=0, borderwidth=0,
                         cursor="hand2")
        name.pack(side="left")
        cross.pack(side="left", padx=(4, 0))
        self.blocks[str(block)] = field
        self.box.window_create(where, window=block, padx=1)
        name.bind("<Button-1>", lambda event: self.after_block(block))
        cross.bind("<Button-1>", lambda event: self.remove(block))

    def after_block(self, block):
        """A click on a block puts the cursor behind it."""
        self.box.mark_set("insert", f"{self.box.index(block)} +1c")
        self.box.focus_set()

    def remove(self, block):
        self.box.delete(self.box.index(block))
        self.box.focus_set()

    def clear_selection(self):
        if self.box.tag_ranges("sel"):  # what is selected is replaced, as when typing
            self.box.delete("sel.first", "sel.last")

    def add(self, field):
        self.clear_selection()
        self.put_block(field, "insert")
        self.box.see("insert")
        self.box.focus_set()

    def type_text(self, text):
        self.clear_selection()
        self.box.insert("insert", text)
        self.box.see("insert")
        self.box.focus_set()

    def pattern(self):
        """What the box holds, as a pattern."""
        found = []
        for kind, value, _ in self.box.dump("1.0", "end-1c", text=True, window=True):
            if kind == "window":
                found.append("{" + self.blocks[value] + "}")
            else:  # a pasted line end counts as a space; braces typed by hand are ordinary letters
                found.append(value.replace("\n", " ").replace("{", "{{").replace("}", "}}"))
        return "".join(found)

    def changed(self, event=None):
        if self.box.edit_modified():
            self.box.edit_modified(False)
            pattern = self.pattern()
            if pattern != self.var.get():
                self.var.set(pattern)
