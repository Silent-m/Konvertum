#!/usr/bin/env python3
"""Small graphical front end for fb2_to_docx.

Usage:
    python fb2_gui.py
"""
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from fb2_to_docx import FORMATS, __version__, convert_file, default_output

TITLE = "FB2 Converter"


def resource(name):
    """Path to a bundled file: next to this script, or unpacked by PyInstaller."""
    return Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / name


class App:
    def __init__(self, root):
        self.root = root
        root.title(TITLE)
        root.resizable(True, False)
        self.src = tk.StringVar()
        self.out = tk.StringVar()
        self.fmt = tk.StringVar(value="docx")
        self.status = tk.StringVar(value="Choose an FB2 file.")
        self.worker = None
        self.confirmed = None  # output path whose replacement the Save as dialog already confirmed
        self.result = None

        menubar = tk.Menu(root)
        help_menu = tk.Menu(menubar, tearoff=False)
        help_menu.add_command(label="Readme", command=self.show_readme)
        help_menu.add_separator()
        help_menu.add_command(label="About", command=self.show_about)
        menubar.add_cascade(label="Help", menu=help_menu)
        root.config(menu=menubar)

        frame = ttk.Frame(root, padding=10)
        frame.grid(sticky="nsew")
        root.columnconfigure(0, weight=1)
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="Input:").grid(row=0, column=0, sticky="w")
        ttk.Entry(frame, textvariable=self.src, width=50).grid(row=0, column=1, sticky="ew", padx=5)
        ttk.Button(frame, text="Browse…", command=self.pick_input).grid(row=0, column=2, sticky="ew")

        ttk.Label(frame, text="Format:").grid(row=1, column=0, sticky="w", pady=5)
        formats = ttk.Frame(frame)
        formats.grid(row=1, column=1, sticky="w", padx=5)
        for fmt in FORMATS:
            ttk.Radiobutton(formats, text=fmt.upper(), value=fmt, variable=self.fmt,
                            command=self.format_changed).pack(side="left", padx=(0, 10))

        ttk.Label(frame, text="Output:").grid(row=2, column=0, sticky="w")
        ttk.Entry(frame, textvariable=self.out, width=50).grid(row=2, column=1, sticky="ew", padx=5)
        ttk.Button(frame, text="Save as…", command=self.pick_output).grid(row=2, column=2, sticky="ew")

        ttk.Label(frame, textvariable=self.status).grid(row=3, column=0, columnspan=2, sticky="w", pady=(10, 0))
        self.button = ttk.Button(frame, text="Convert", command=self.start)
        self.button.grid(row=3, column=2, sticky="ew", pady=(10, 0))

    def show_report(self, report):
        messagebox.showwarning(TITLE, report_text(report))

    def show_readme(self):
        try:
            text = resource("README.md").read_text(encoding="utf-8")
        except OSError as exc:
            messagebox.showerror(TITLE, f"Cannot open the Readme: {exc}")
            return
        win = tk.Toplevel(self.root)
        win.title(f"{TITLE} – Readme")
        box = scrolledtext.ScrolledText(win, wrap="word", width=90, height=30, padx=8, pady=8)
        box.insert("1.0", text)
        box.configure(state="disabled")
        box.pack(fill="both", expand=True)

    def show_about(self):
        win = tk.Toplevel(self.root)
        win.title(f"About {TITLE}")
        win.resizable(False, False)
        win.transient(self.root)
        frame = ttk.Frame(win, padding=20)
        frame.pack()
        try:
            win.logo = tk.PhotoImage(file=str(resource("ism_logo.png")))  # kept so it is not garbage-collected
            ttk.Label(frame, image=win.logo).pack(pady=(0, 10))
        except tk.TclError:
            pass  # logo not generated yet
        ttk.Label(frame, text=f"{TITLE} {__version__}").pack()
        ttk.Label(frame, text="International Stupid Machines").pack(pady=(2, 12))
        ttk.Button(frame, text="OK", command=win.destroy).pack()

    def pick_input(self):
        path = filedialog.askopenfilename(
            title="Choose an FB2 file",
            filetypes=[("FictionBook files", "*.fb2 *.zip"), ("All files", "*.*")],
        )
        if path:
            self.src.set(path)
            self.out.set(str(default_output(path, self.fmt.get())))
            self.status.set("Ready.")

    def format_changed(self):
        if self.out.get().strip():
            self.out.set(str(Path(self.out.get().strip()).with_suffix("." + self.fmt.get())))

    def pick_output(self):
        fmt = self.fmt.get()
        current = Path(self.out.get().strip()) if self.out.get().strip() else None
        others = [f for f in FORMATS if f != fmt]
        path = filedialog.asksaveasfilename(
            title="Save as",
            defaultextension="." + fmt,
            filetypes=[(f"{f.upper()} document", "*." + f) for f in [fmt] + others],
            initialdir=str(current.parent) if current else None,
            initialfile=current.name if current else None,
        )
        if path:
            ext = Path(path).suffix.lower().lstrip(".")
            if ext in FORMATS:
                self.fmt.set(ext)
            self.out.set(path)
            self.confirmed = path

    def start(self):
        src, out = self.src.get().strip(), self.out.get().strip()
        if not src:
            messagebox.showwarning(TITLE, "Choose an input file first.")
            return
        if not out:
            out = str(default_output(src, self.fmt.get()))
            self.out.set(out)
        if Path(out).exists() and out != self.confirmed and not messagebox.askyesno(
                TITLE, f"{out}\n\nThis file already exists. Replace it?"):
            return
        self.button.state(["disabled"])
        self.status.set("Converting…")
        self.result = None
        self.worker = threading.Thread(target=self.run, args=(src, out), daemon=True)
        self.worker.start()
        self.root.after(100, self.poll)

    def run(self, src, out):
        report = []
        try:
            self.result = ("ok", convert_file(src, out, report=report), report)
        except Exception as exc:  # report every failure in the window
            self.result = ("error", str(exc), report)

    def poll(self):
        if self.worker.is_alive():
            self.root.after(100, self.poll)
            return
        self.button.state(["!disabled"])
        kind, value, report = self.result
        if kind == "ok":
            self.status.set(f"Saved {value}" + (" (see the notes)" if report else ""))
            if report:
                self.show_report(report)
        else:
            self.status.set("Conversion failed.")
            messagebox.showerror(TITLE, value)


MAX_REPORT_LINES = 15


def report_text(report):
    """The warnings as a short message for a dialog box."""
    lines = report[:MAX_REPORT_LINES]
    if len(report) > MAX_REPORT_LINES:
        lines.append(f"…and {len(report) - MAX_REPORT_LINES} more.")
    return "The book was converted, with these notes:\n\n" + "\n".join(
        "• " + line for line in lines)


def main():
    root = tk.Tk()
    try:
        root.iconbitmap(default=str(resource("icon.ico")))  # Windows; also used by the Help windows
    except tk.TclError:
        try:  # Linux: Tk cannot load .ico there
            root.icon = tk.PhotoImage(file=str(resource("icon.png")))
            root.iconphoto(True, root.icon)
        except tk.TclError:
            pass  # icons not generated yet
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
