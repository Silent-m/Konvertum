"""Message and question windows whose buttons follow the language chosen in Settings.

The boxes of tkinter.messagebox are drawn by the operating system, so their buttons (Yes, No,
Cancel) follow the system's language. These windows take the same arguments and give the same
answers, so fb2_gui uses this module under the name messagebox.
"""
import tkinter as tk
from tkinter import ttk

from fb2_i18n import tr

WRAP = 460  # width of the text, in pixels


def show(parent, title, text, icon, buttons):
    """Show a window with text and buttons [(label, answer)], wait, and return the answer.
    Enter presses the button that has the focus (at first the first one); Esc or closing
    the window gives the last button's answer."""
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
    ttk.Label(frame, text=text, wraplength=WRAP, justify="left").grid(row=0, column=1, sticky="w")
    row = ttk.Frame(frame)
    row.grid(row=1, column=0, columnspan=2, sticky="e", pady=(15, 0))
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
    first.focus_set()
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
