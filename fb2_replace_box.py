"""The list in Settings in which the user types the replacements to be made in the text (see fb2_replace)."""
import tkinter as tk
from tkinter import ttk

import fb2_replace
import fb2_rules
from fb2_dialogs import Words
from fb2_i18n import tr

SHOWN = 8  # lines shown at once; a longer list is scrolled


def wrong_line(rows, ways):
    """The number of the line, from 1, whose regular expression has a mistake, or None. ways: a Rules that says how the
    texts are looked for."""
    for number, (find, new) in enumerate(rows, 1):
        if find.strip() and fb2_replace.wrong_row(fb2_rules.Rules(
                replacements=((find, new),), ignore_case=ways.ignore_case, whole_words=ways.whole_words,
                patterns=ways.patterns)):
            return number
    return None


class ReplaceBox(ttk.Frame):
    """Two columns of boxes, "Find" and "Replace with", with a button to add a line and one to delete each. changed(rows)
    is called after every change; px gives a size in pixels at the scale of the screen."""

    def __init__(self, parent, rows, changed, px):
        super().__init__(parent)
        self.changed = changed
        self.lines = []  # (frame, find, new)
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0, width=1, height=1,
                                background=ttk.Style(self).lookup("TFrame", "background") or None)
        self.bar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.bar.set)
        self.canvas.grid(row=0, column=0, sticky="ew")
        self.inside = ttk.Frame(self.canvas)
        self.canvas.create_window(0, 0, anchor="nw", window=self.inside)
        self.inside.columnconfigure((0, 1), weight=1)
        for column, text in enumerate(("Find", "Replace with")):
            Words(self.inside, text=tr(text)).grid(row=0, column=column, sticky="w", pady=(0, 2))
        self.short = (self.register(lambda text: len(text) <= fb2_replace.MAX_LENGTH), "%P")
        self.adding = ttk.Button(self, text=tr("Add a line"), takefocus=False, command=self.add_line)
        self.adding.grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.row = 0
        for find, new in rows or [("", "")]:
            self.put(find, new)
        self.fit()

    def put(self, find="", new=""):
        """A line of the list."""
        self.row += 1
        boxes = []
        for column, text in enumerate((find, new)):
            var = tk.StringVar(self, text)
            box = ttk.Entry(self.inside, textvariable=var, width=38, validate="key", validatecommand=self.short)
            box.var = var  # kept as long as the box
            box.grid(row=self.row, column=column, sticky="ew", padx=(0, 6), pady=2)
            var.trace_add("write", self.tell)
            box.bind("<FocusIn>", lambda event: self.show(event.widget), add="+")
            boxes.append(box)
        cross = ttk.Button(self.inside, text="×", width=2, takefocus=False)
        cross.grid(row=self.row, column=2, padx=(0, 2))
        line = (*boxes, cross)
        cross.configure(command=lambda: self.delete(line))
        self.lines.append(line)
        return line

    def add_line(self):
        line = self.put()
        self.fit()
        self.canvas.yview_moveto(1)
        line[0].focus_set()
        self.tell()

    def delete(self, line):
        self.lines.remove(line)
        for widget in line:
            widget.destroy()
        if not self.lines:  # one empty line always stays
            self.put()
        self.fit()
        self.tell()

    def fit(self):
        """Take the room for the lines, up to SHOWN of them."""
        self.adding.state(["disabled" if len(self.lines) >= fb2_replace.MAX_ROWS else "!disabled"])
        self.inside.update_idletasks()
        width, height = self.inside.winfo_reqwidth(), self.inside.winfo_reqheight()
        each = self.lines[0][0].winfo_reqheight() + 4
        extra = max(0, len(self.lines) - SHOWN) * each
        self.canvas.configure(width=width, height=height - extra, scrollregion=(0, 0, width, height))
        if extra:
            self.bar.grid(row=0, column=1, sticky="ns")
        else:
            self.bar.grid_remove()

    def show(self, box):
        """Scroll so that the box is seen, also when the Tab key leads to it."""
        whole = max(self.inside.winfo_height(), 1)
        top, bottom = (part * whole for part in self.canvas.yview())
        if box.winfo_y() < top:
            self.canvas.yview_moveto(box.winfo_y() / whole)
        elif box.winfo_y() + box.winfo_height() > bottom:
            self.canvas.yview_moveto((box.winfo_y() + box.winfo_height() - (bottom - top)) / whole)

    def rows(self):
        return [[find.var.get(), new.var.get()] for find, new, _ in self.lines]

    def tell(self, *_):
        rows = self.rows()
        self.changed(rows if any(find or new for find, new in rows) else [])

    def focus_first(self):
        self.lines[0][0].focus_set()
