"""Message and question windows whose buttons follow the language chosen in Settings.

The boxes of tkinter.messagebox are drawn by the operating system, so their buttons (Yes, No,
Cancel) follow the system's language. These windows take the same arguments and give the same
answers, so fb2_gui uses this module under the name messagebox.
"""
import sys
import tkinter as tk
from tkinter import ttk

from fb2_i18n import tr

WRAP = 460  # width of the text, in pixels


class Words(ttk.Frame):
    """Text that looks like a label, but can be selected with the mouse and copied (Ctrl+C or a right click,
    which shows nothing, so that no menu covers the text)."""

    def __init__(self, parent, text="", wraplength=None, foreground="", cursor="xterm"):
        super().__init__(parent)
        self.wraplength = wraplength
        style = ttk.Style(parent)
        background = style.lookup("TFrame", "background") or self.winfo_toplevel().cget("background")
        self.box = box = tk.Text(
            self, wrap="word" if wraplength else "none", width=1, height=1, font="TkDefaultFont", relief="flat",
            borderwidth=0, highlightthickness=0, padx=0, pady=0, background=background,
            foreground=foreground or "#000000", cursor=cursor, takefocus=False)
        box.bind("<Button-1>", lambda event: box.focus_set())  # so that Ctrl+C copies what is selected
        box.bind("<Control-KeyPress>", self.ctrl_key)
        box.bind("<Button-3>", lambda event: self.copy())
        self.winfo_toplevel().bind("<Button-1>", self.clicked, add="+")
        self.set(text)

    def set(self, text):
        """Show text, and take the room it needs."""
        self.text = text
        box = self.box
        box.configure(state="normal")
        box.delete("1.0", "end")
        box.insert("1.0", text)
        box.configure(state="disabled")  # it cannot be changed by typing
        label = ttk.Label(self, text=text, wraplength=self.wraplength or 0, justify="left")  # only to measure it
        width, height = label.winfo_reqwidth() + 2, label.winfo_reqheight()  # a little more than it needs
        label.destroy()
        box.place(x=0, y=0, width=width, height=height)
        if self.wraplength:  # the lines may be divided differently than in a label
            self.config(width=width, height=height)
            self.update_idletasks()
            height = int(box.tk.call(box, "count", "-update", "-ypixels", "1.0", "end"))
            box.place(height=height)
        self.config(width=width, height=height)

    def copy(self):
        box = self.box
        if box.tag_ranges("sel"):
            box.clipboard_clear()
            box.clipboard_append(box.get("sel.first", "sel.last"))

    def ctrl_key(self, event):
        """Ctrl+C and Ctrl+A, also while the keyboard is set to Russian letters."""
        key = event.keysym.lower()
        windows = sys.platform == "win32"
        if key in ("c", "cyrillic_es") or windows and event.keycode == 67:
            self.copy()
        elif key in ("a", "cyrillic_ef") or windows and event.keycode == 65:
            self.box.tag_add("sel", "1.0", "end-1c")
        else:
            return None
        return "break"

    def clicked(self, event):
        """A click anywhere else in the window: nothing stays selected here."""
        if self.box.winfo_exists() and event.widget is not self.box:
            self.box.tag_remove("sel", "1.0", "end")


class Tick(ttk.Frame):
    """A tick box whose text can be selected too: a click on the text ticks the box, as usual, and dragging
    the mouse over it selects it."""

    def __init__(self, parent, text, variable, takefocus=True):
        super().__init__(parent)
        self.button = ttk.Checkbutton(self, variable=variable, takefocus=takefocus)
        self.button.pack(side="left")
        self.words = Words(self, text, cursor="arrow")
        self.words.pack(side="left")
        box = self.words.box
        box.bind("<ButtonRelease-1>", self.released)
        box.bind("<Double-Button-1>", lambda event: self.button.invoke())  # takes back the first click: a
        box.bind("<Triple-Button-1>", lambda event: None)  # double click selects a word

    def enable(self, on):
        """Make the tick box usable, or grey."""
        self.button.state(["!disabled" if on else "disabled"])
        self.words.box.configure(foreground="#000000" if on else "gray")

    def released(self, event):
        box = self.words.box
        if not box.tag_ranges("sel") and 0 <= event.x < box.winfo_width() and 0 <= event.y < box.winfo_height():
            self.button.invoke()


def group(parent, text, padding):
    """A frame with a border and a title that can be selected."""
    frame = ttk.LabelFrame(parent, padding=padding)
    frame.configure(labelwidget=Words(
        frame, text, foreground=str(ttk.Style(parent).lookup("TLabelframe.Label", "foreground"))))
    return frame


def show(parent, title, text, icon, buttons, typed=None):
    """Show a window with text and buttons [(label, answer)], wait, and return the answer.
    Enter presses the button that has the focus (at first the first one); Esc or closing
    the window gives the last button's answer. typed: a variable for a field, whose letters are shown as dots."""
    win = tk.Toplevel(parent)
    win.withdraw()  # shown only when it is laid out and in its place
    win.title(title)
    win.resizable(False, False)
    answer = [buttons[-1][1]]

    def press(value):
        answer[0] = value
        win.destroy()

    frame = ttk.Frame(win, padding=15)
    frame.pack()
    try:
        ttk.Label(frame, image=f"::tk::icons::{icon}").grid(row=0, column=0, sticky="n", padx=(0, 12))
    except tk.TclError:
        pass  # this Tk has no such picture
    Words(frame, text, WRAP).grid(row=0, column=1, sticky="w")
    if typed is not None:
        field = ttk.Entry(frame, textvariable=typed, show="•", width=40)
        field.grid(row=1, column=1, sticky="w", pady=(10, 0))
        field.bind("<Return>", lambda event: press(buttons[0][1]))
    row = ttk.Frame(frame)
    row.grid(row=2, column=0, columnspan=2, sticky="e", pady=(15, 0))
    first = None
    for label, value in buttons:
        button = ttk.Button(row, text=tr(label), command=lambda v=value: press(v))
        button.pack(side="left", padx=(6, 0))
        button.bind("<Return>", lambda event, v=value: press(v))
        if first is None:
            first = button
    win.bind("<Escape>", lambda event: win.destroy())
    win.update_idletasks()
    if parent is not None and parent.winfo_viewable():
        win.transient(parent)
        x = parent.winfo_rootx() + (parent.winfo_width() - win.winfo_reqwidth()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - win.winfo_reqheight()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    win.deiconify()
    win.wait_visibility()
    win.grab_set()  # the main window waits for the answer
    (first if typed is None else field).focus_set()
    win.wait_window()
    return answer[0]


def showinfo(title, message, parent=None):
    show(parent, title, message, "information", [("OK", None)])


def showwarning(title, message, parent=None):
    show(parent, title, message, "warning", [("OK", None)])


def showerror(title, message, parent=None):
    show(parent, title, message, "error", [("OK", None)])


def askyesno(title, message, parent=None):
    """True for Yes; False for No or a closed window."""
    return show(parent, title, message, "question", [("Yes", True), ("No", False)])


def askyesnocancel(title, message, parent=None):
    """True for Yes, False for No; None for Cancel or a closed window."""
    return show(parent, title, message, "question", [("Yes", True), ("No", False), ("Cancel", None)])


def askpassword(title, message, parent=None):
    """The password typed; None for Cancel or a closed window."""
    typed = tk.StringVar(parent)
    return typed.get() if show(parent, title, message, "question", [("OK", True), ("Cancel", False)], typed) else None
