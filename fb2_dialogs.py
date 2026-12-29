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


SHORTCUTS = {"c": "<<Copy>>", "v": "<<Paste>>", "x": "<<Cut>>", "a": "<<SelectAll>>"}
RUSSIAN_KEYS = {"cyrillic_es": "c", "cyrillic_em": "v", "cyrillic_che": "x", "cyrillic_ef": "a"}  # the same keys
WINDOWS_KEYS = {67: "c", 86: "v", 88: "x", 65: "a"}  # the codes of the keys C, V, X and A on Windows


def shortcut(event):
    """The letter "c", "v", "x" or "a" of a key pressed together with Ctrl, or None for another key. The keyboard
    may be set to Russian or, on Windows, to any other language."""
    key = event.keysym.lower()
    if key in SHORTCUTS:
        return key
    if sys.platform != "win32":
        return RUSSIAN_KEYS.get(key)
    if event.char and event.char.isprintable() and key not in RUSSIAN_KEYS:
        return None  # the right Alt key, which Windows reports as Ctrl+Alt, types letters such as the Polish "ć"
    return RUSSIAN_KEYS.get(key) or WINDOWS_KEYS.get(event.keycode)


def keys_in_every_layout(root):
    """Ctrl+C, Ctrl+V, Ctrl+X and Ctrl+A in every text field also while the keyboard is set to Russian: Tk
    knows them only by their Latin letters."""
    def pressed(event):
        letter = shortcut(event)
        if letter is None or event.keysym.lower() in SHORTCUTS:
            return None  # another key, or one that Tk's own bindings know
        event.widget.event_generate(SHORTCUTS[letter])
        return "break"
    for kind in ("Text", "Entry", "TEntry", "TSpinbox", "TCombobox"):
        root.bind_class(kind, "<Control-KeyPress>", pressed, add="+")


def copy_selected(box):
    """Copy what is selected in a text box."""
    if box.tag_ranges("sel"):
        box.clipboard_clear()
        box.clipboard_append(box.get("sel.first", "sel.last"))


def let_copy(box):
    """Make the text of a box that cannot be typed in ready to be selected and copied: with Ctrl+C or a right
    click, which shows nothing, so that no menu covers the text. Ctrl+A selects everything."""
    def ctrl_key(event):
        letter = shortcut(event)
        if letter == "c":
            copy_selected(box)
        elif letter == "a":
            box.tag_add("sel", "1.0", "end-1c")
        else:
            return None
        return "break"
    box.configure(inactiveselectbackground=box.cget("selectbackground"))  # the selection always shows
    box.bind("<Button-1>", lambda event: box.focus_set())  # so that Ctrl+C copies what is selected
    box.bind("<Control-KeyPress>", ctrl_key)
    box.bind("<Button-3>", lambda event: copy_selected(box))


class Words(ttk.Frame):
    """Text that looks like a label, but can be selected with the mouse and copied (see let_copy)."""

    def __init__(self, parent, text="", wraplength=None, foreground="", cursor="xterm", font="TkDefaultFont"):
        super().__init__(parent)
        self.wraplength = wraplength
        self.font = font
        style = ttk.Style(parent)
        background = style.lookup("TFrame", "background") or self.winfo_toplevel().cget("background")
        self.box = box = tk.Text(
            self, wrap="word" if wraplength else "none", width=1, height=1, font=font, relief="flat",
            borderwidth=0, highlightthickness=0, padx=0, pady=0, background=background,
            foreground=foreground or "#000000", cursor=cursor, takefocus=False)
        let_copy(box)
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
        label = ttk.Label(self, text=text, wraplength=self.wraplength or 0, justify="left", font=self.font)
        width, height = label.winfo_reqwidth() + 2, label.winfo_reqheight()  # only to measure it; a little more
        label.destroy()
        box.place(x=0, y=0, width=width, height=height)
        if self.wraplength:  # the lines may be divided differently than in a label
            self.config(width=width, height=height)
            self.update_idletasks()
            height = int(box.tk.call(box, "count", "-update", "-ypixels", "1.0", "end"))
            box.place(height=height)
        self.config(width=width, height=height)

    def on_click(self, action):
        """Call action when the text is clicked, but not when the mouse was dragged over it to select it."""
        box = self.box

        def released(event):
            if not box.tag_ranges("sel") and 0 <= event.x < box.winfo_width() and 0 <= event.y < box.winfo_height():
                action()
        box.bind("<ButtonRelease-1>", released)

    def clicked(self, event):
        """A click anywhere else in the window: nothing stays selected here."""
        if self.box.winfo_exists() and event.widget is not self.box:
            self.box.tag_remove("sel", "1.0", "end")


class Hint:
    """A short explanation that appears when the mouse rests on a widget, and goes when it leaves or a button is pressed."""
    WAIT = 500  # milliseconds

    def __init__(self, widget, text, wraplength):
        self.widget, self.text, self.wraplength = widget, text, wraplength
        self.window = self.waiting = None
        inside = [widget]
        for part in inside:  # the parts of a frame, too: the mouse is over them, not over the frame
            inside.extend(part.winfo_children())
            part.bind("<Enter>", self.wait, add="+")
            part.bind("<Motion>", self.move, add="+")
            for event in ("<Leave>", "<ButtonPress>", "<KeyPress>", "<Destroy>"):
                part.bind(event, self.hide, add="+")

    def wait(self, event):
        self.hide()
        self.place = event.x_root, event.y_root
        self.waiting = self.widget.after(self.WAIT, self.show)

    def move(self, event):
        self.place = event.x_root, event.y_root

    def show(self):
        self.waiting = None
        win = self.window = tk.Toplevel(self.widget)
        win.withdraw()
        win.overrideredirect(True)  # no title bar
        tk.Label(win, text=self.text, wraplength=self.wraplength, justify="left", background="#ffffff",
                 foreground="#000000", relief="solid", borderwidth=1, padx=6, pady=4, font="TkDefaultFont").pack()
        win.update_idletasks()
        x, y = self.place
        width, height = win.winfo_reqwidth(), win.winfo_reqheight()
        if y + 20 + height > win.winfo_screenheight():
            y -= height + 30  # above the mouse
        win.geometry(f"+{max(0, min(x + 10, win.winfo_screenwidth() - width))}+{y + 20}")
        win.deiconify()
        win.lift()

    def hide(self, event=None):
        if self.waiting is not None:
            self.widget.after_cancel(self.waiting)
        if self.window is not None:
            self.window.destroy()
        self.window = self.waiting = None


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
        self.words.on_click(self.button.invoke)
        box.bind("<Double-Button-1>", lambda event: self.button.invoke())  # takes back the first click: a
        box.bind("<Triple-Button-1>", lambda event: None)  # double click selects a word

    def enable(self, on):
        """Make the tick box usable, or grey."""
        self.button.state(["!disabled" if on else "disabled"])
        self.words.box.configure(foreground="#000000" if on else "gray")


def group(parent, text, padding):
    """A frame with a border and a title that can be selected."""
    frame = ttk.LabelFrame(parent, padding=padding)
    frame.configure(labelwidget=Words(
        frame, text, foreground=str(ttk.Style(parent).lookup("TLabelframe.Label", "foreground"))))
    return frame


def show(parent, title, text, icon, buttons, typed=None, answered=None, careful=False):
    """Show a window with text and buttons [(label, answer)], wait, and return the answer.
    Enter presses the button that has the focus (at first the first one); Esc or closing
    the window gives the last button's answer. typed: a variable for a field, whose letters are shown as dots.
    answered: do not wait, but return (window, its Words) at once; answered(answer) is called when a button is
    pressed, and Esc or closing the window then gives the first button's answer. The main window stays usable.
    careful: the last button has the focus at first, so that Enter pressed in haste changes nothing."""
    win = tk.Toplevel(parent)
    win.withdraw()  # shown only when it is laid out and in its place
    win.title(title)
    win.resizable(False, False)
    answer = [buttons[-1][1]]

    def press(value):
        answer[0] = value
        win.destroy()
        if answered is not None:
            answered(value)

    frame = ttk.Frame(win, padding=15)
    frame.pack()
    try:
        ttk.Label(frame, image=f"::tk::icons::{icon}").grid(row=0, column=0, sticky="n", padx=(0, 12))
    except tk.TclError:
        pass  # this Tk has no such picture
    words = Words(frame, text, WRAP)
    words.grid(row=0, column=1, sticky="w")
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
        if first is None or careful:
            first = button
    win.bind("<Escape>", lambda event: win.destroy())
    if answered is not None:
        win.bind("<Escape>", lambda event: press(buttons[0][1]))
        win.protocol("WM_DELETE_WINDOW", lambda: press(buttons[0][1]))
    win.update_idletasks()
    if parent is not None and parent.winfo_viewable():
        win.transient(parent)
        x = parent.winfo_rootx() + (parent.winfo_width() - win.winfo_reqwidth()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - win.winfo_reqheight()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    win.deiconify()
    if answered is not None:
        first.focus_set()
        return win, words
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


def askyesno(title, message, parent=None, careful=False):
    """True for Yes; False for No or a closed window. careful: as in show."""
    return show(parent, title, message, "question", [("Yes", True), ("No", False)], careful=careful)


def askyesnocancel(title, message, parent=None):
    """True for Yes, False for No; None for Cancel or a closed window."""
    return show(parent, title, message, "question", [("Yes", True), ("No", False), ("Cancel", None)])


def askpassword(title, message, parent=None):
    """The password typed; None for Cancel or a closed window."""
    typed = tk.StringVar(parent)
    return typed.get() if show(parent, title, message, "question", [("OK", True), ("Cancel", False)], typed) else None
