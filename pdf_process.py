"""Reading a PDF file in a process of its own.

PDF files come from strangers, and the library that opens them (PDFium) is a large program part written in C++.
A damaged or malicious file could make it stop, or fill the computer's memory. So the file is read by a second
copy of this program, which may use only a limited amount of memory: whatever happens to that copy, the program
itself goes on and says that the file could not be read. Cancel ends the copy at once.

The two exchange files in a temporary folder: job.json (what to read), then result.json, body.xml and the pictures.
"""
import gc
import json
import os
import re
import sys
import tempfile
import threading
import time
from pathlib import Path

import pdf_pages

MODE = "--read-pdf"  # how this program is told to be the second copy
MEMORY_LIMIT = 2 * 1024 ** 3  # bytes; a book of 5,000 pages needs about 1.4 GB
MAX_BODY = 512 * 1024 ** 2  # bytes of the text the second copy hands back
MAX_RESULT = 64 * 1024 ** 2  # bytes of the messages and the list of pictures
MAX_HOURS = 6
CONTENTS_LEFT_OUT = "The printed table of contents was left out."
HEADS_LEFT_OUT = "Page numbers and repeated page headers were left out."
LOOK_LEFT_OUT = "The fonts, colours and layout of this PDF file could not be kept."
PART = "data-pdf-part"  # attribute of an element that stands where a part with other headers and footers begins
NEW_PAGE = "page"  # the same attribute where only a new page begins
PASSWORD = "KONVERTUM_PDF_PASSWORD"  # the setting of the second copy that hands it the password, which is not written to a file
ROOM = 12  # points: a page needs a little more than the height of its picture
MAX_TRIES = 3  # wrong passwords for one file


class Passwords:
    """Gets the passwords of protected PDF files from the user, and keeps them until clear(). They are never saved.
    ask(name, wrong) returns a password or None; wrong is True if the one before was not right."""

    def __init__(self, ask):
        self.ask = ask
        self.clear()

    def clear(self):
        self.known = {}  # file -> its password, or None if the user did not give it
        self.last = None  # the last right one: files that belong together often have the same

    def tries(self, name):
        """The passwords to try for the file name, one by one."""
        if name in self.known:
            if self.known[name] is not None:
                yield self.known[name]
            return
        if self.last is not None:
            yield self.last
        for n in range(MAX_TRIES):
            password = self.ask(name, n > 0)
            if password is None:
                self.known[name] = None
                return
            yield password

    def right(self, name, password):
        self.known[name] = self.last = password


PASSWORDS = Passwords(lambda name, wrong: None)


# ---------- in the program itself ----------
def pdf_book(src, version="", labels=None, data=None, run=None):
    """(FB2 root, warnings) for the PDF file src; run(command, env, timeout) runs the second copy."""
    from book_extras import CONTENTS, PLACED, holds, places_wanted, tell
    from epub_to_fb2 import MARK
    from html_to_fb2 import MAX_DOCUMENT_SIZE, MAX_PICTURES_TOTAL, DocumentError, Pictures, page_book, read_document

    with tempfile.TemporaryDirectory(prefix="konvertum-pdf-", ignore_cleanup_errors=True) as folder:
        folder = Path(folder)
        if data is not None:  # a file inside a zip archive
            path = folder / "file.pdf"
            path.write_bytes(read_document(src, data))
        else:
            path = Path(src).resolve()
            if path.stat().st_size > MAX_DOCUMENT_SIZE:
                raise DocumentError(f"{src} is too large to convert")
        with open(path, "rb") as handle:
            if b"%PDF-" not in handle.read(2048):
                raise DocumentError(f"{src} is not a PDF file.")
        (folder / "job.json").write_text(json.dumps({"path": str(path), "name": str(src), "parent": os.getpid(),
                                                     "pages": pdf_pages.CHOSEN.get(), "look": places_wanted()}),
                                         encoding="utf-8")
        found = folder / "result.json"

        def read_apart(password=None):
            found.unlink(missing_ok=True)
            run(command(folder), None if password is None else dict(os.environ, **{PASSWORD: password}), MAX_HOURS * 3600)
            try:
                if found.stat().st_size > MAX_RESULT:
                    raise DocumentError(f"{src} is too large to convert")
                return json.loads(found.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                raise DocumentError(f"{src} could not be read: it is damaged or needs too much memory.") from None
        result = read_apart()
        if result.get("locked"):
            for password in PASSWORDS.tries(str(src)):
                password = password.replace("\0", "")[:1000]
                result = read_apart(password)
                if not result.get("locked"):
                    PASSWORDS.right(str(src), password)
                    break
        if result.get("error"):
            raise DocumentError(result["error"])
        pictures = Pictures()
        for n, (name, mtype) in enumerate(result["pictures"]):
            if not re.fullmatch(r"images/\d+\.\w+", name):
                continue
            path = folder / f"picture{n}"
            pictures.total += path.stat().st_size
            if pictures.total > MAX_PICTURES_TOTAL:
                raise DocumentError(f"{src} is too large to convert")
            pictures.files[name] = (path.read_bytes(), mtype)
        body = read_body(folder / "body.xml", str(src))
        if result.get("sheets"):
            lay_sheets(body, result["sheets"], pictures)
        if lay_heads(body, result.get("heads") or [], pictures) and not result.get("heads_lost"):
            result["warnings"] = [text for text in result["warnings"] if text != HEADS_LEFT_OUT]
        if holds("comments"):
            for n, (author, date, lines) in enumerate(result["comments"], 1):
                pictures.extras.set_comment(n, author, date, lines)
            pictures.extras.skipped = result["skipped"]
        else:
            pictures.comments = len(result["comments"]) + result["skipped"]
            for el in [el for el in body.iter("span") if (el.get(MARK) or "").startswith("comment ")]:
                take_out(el)
        if result.get("placed"):
            tell(PLACED)
        if CONTENTS_LEFT_OUT in result["warnings"]:
            tell(CONTENTS)
        root, more = page_book(src, body, result["info"], pictures, version, labels, "PDF file")
        return root, result["warnings"] + more


def lay_sheets(body, sheets, pictures):
    """Each paragraph of the body is the picture of a page: give it the size it has there, and a page of its own on paper like
    that of the PDF file. sheets: [(width, height of the page, box of the picture on it)], in points."""
    from lxml import etree

    import book_extras as extras
    from epub_to_fb2 import MARK
    from page_pictures import sized
    if not extras.wanted():
        return
    highest = {}  # size of a page -> the height of its highest picture
    for width, height, (_, bottom, _, top) in sheets:
        size = round(width), round(height)
        highest[size] = max(highest.get(size, 0), top - bottom)
    heads = extras.Heads(pictures.extras)
    for el, (width, height, (x0, bottom, x1, top)) in zip(body.findall("p"), sheets):
        small = min(1, (height - ROOM) / max(top - bottom, 1))  # a scan fills its whole page
        side = (x1 - x0) * (1 - small) / 2
        for img in el.iter("img"):
            sized(img, (x1 - x0) * small, (top - bottom) * small)
        x0, x1 = x0 + side, x1 - side
        free = max(height - highest[round(width), round(height)] - ROOM, 0)  # over and under the picture
        above = min(height - top, free)
        paper = extras.Paper.of(width, height, x0, width - x1, above, free - above)
        mark = heads.section({}, True, extras.Pages.of(None, None, turned=width > height, paper=paper))
        if mark:
            el.addprevious(etree.Element("hr", {MARK: f"part {mark}"}))


def lay_heads(body, parts, pictures):
    """Give the result the headers, footers and page numbers of the PDF file. parts: what pdf_heads.parts_of() found. True if
    the result shows them."""
    from lxml import etree

    import book_extras as extras
    from epub_to_fb2 import MARK
    marks = {el.get(PART): el for el in body.findall("hr") if el.get(PART)}
    shown = any(part["heads"] for part in parts) and extras.heads_wanted()
    heads = extras.Heads(pictures.extras)
    for number, part in enumerate(parts if shown or any("paper" in part for part in parts) else ()):
        place = marks.get(str(number))
        if number and place is None:
            continue
        found = {(kind, page): [(align, [as_piece(piece) for piece in pieces])
                                for align, pieces in lines] for kind, page, lines in part["heads"]}
        mark = heads.section(found, part["new_page"], extras.Pages.of(
            part["form"] or None, part["start"], turned=bool(part.get("paper")) and part["paper"][0] > part["paper"][1],
            columns=part.get("columns", 1), gap=part.get("gap", ""), paper=extras.Paper.of(*part["paper"]) if part.get("paper") else None))
        if mark and place is not None:
            place.addprevious(etree.Element("hr", {MARK: f"part {mark}"}))
    for name, el in marks.items():
        if name == NEW_PAGE and extras.wanted():
            continue
        take_out(el)
    for el in body.findall("hr"):
        if el.get(PART) == NEW_PAGE:
            el.attrib.pop(PART)
            el.set(MARK, "part " + extras.NEW_PAGE)
    return shown and not heads.full


def as_piece(piece):
    """A piece of a line of a header or footer as it was before it was written down."""
    import book_extras as extras
    if isinstance(piece, list):
        if piece[0] == "marked":
            return extras.marked(as_piece(piece[1]), [tuple(mark) if isinstance(mark, list) else mark for mark in piece[2]])
        return extras.Logo(*piece) if piece[0] == "picture" else tuple(piece)
    return piece


def written(parts):
    """The parts of pdf_heads.parts_of() with the marks of their pieces in lists of their own, for as_piece()."""
    def piece_of(piece):
        marks = getattr(piece, "marks", None)
        if not marks:
            return piece
        return ["marked", str(piece) if isinstance(piece, str) else list(piece), sorted(marks, key=str)]
    return [{**part, "heads": [(kind, page, [(align, [piece_of(piece) for piece in pieces]) for align, pieces in lines])
                               for kind, page, lines in part["heads"]]} for part in parts]


def take_out(el):
    """Take an empty element out of the page; the text after it stays."""
    before, parent = el.getprevious(), el.getparent()
    if before is not None:
        before.tail = (before.tail or "") + (el.tail or "")
    else:
        parent.text = (parent.text or "") + (el.tail or "")
    parent.remove(el)


def read_body(path, label):
    from lxml import etree

    from html_to_fb2 import DocumentError
    from zip_limits import check_elements
    if path.stat().st_size > MAX_BODY:
        raise DocumentError("The PDF file has too much text to convert.")
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)
    data = path.read_bytes()
    check_elements(data, label)
    return etree.fromstring(data, parser)


def command(folder):
    """How the second copy is started: the program itself, or Python with this file."""
    if getattr(sys, "frozen", False):
        return [sys.executable, MODE, str(folder)]
    return [sys.executable, str(Path(__file__).resolve()), MODE, str(folder)]


# ---------- in the second copy ----------
def asked(args):
    """True if this program was started as the second copy, with the arguments args."""
    return len(args) == 2 and args[0] == MODE


def work(folder):
    """The whole life of the second copy: read the file named in job.json and write what was found."""
    folder = Path(folder)
    job = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    password = os.environ.pop(PASSWORD, None)
    limited = limit_memory()
    blind = threading.Event()  # set when the memory in use cannot be measured
    # a second guard, and the only one where the system sets no limit
    threading.Thread(target=watch_memory, args=(folder, job["name"], blind), daemon=True).start()
    threading.Thread(target=end_with, args=(job["parent"],), daemon=True).start()
    try:
        result = read(job, folder, password)
    except MemoryError:
        result = {"error": f"{job['name']} needs too much memory to read, so it was refused for safety."}
    except RecursionError:
        result = {"error": f"{job['name']} is nested too deeply to convert."}
    except Exception as exc:  # a damaged file can upset the reader in many unforeseen ways
        from html_to_fb2 import DocumentError
        from zip_limits import TooManyElements
        known = isinstance(exc, (DocumentError, TooManyElements))
        result = {"error": str(exc) if known else f"{job['name']} is not a valid PDF file: {type(exc).__name__}: {exc}"}
    if not limited and (blind.is_set() or used_memory() is None) and "warnings" in result:
        result["warnings"].append("On this computer, the memory used for reading this PDF file could not be limited.")
    unfinished = folder / "result.part"
    unfinished.write_text(json.dumps(result), encoding="utf-8")
    unfinished.replace(folder / "result.json")


def read(job, folder, password=None):
    from lxml import etree

    from pdf_to_fb2 import Locked, PdfReader
    try:
        reader = PdfReader(job["name"], Path(job["path"]).read_bytes(), password, job.get("pages", ""), job.get("look", False))
    except Locked as exc:
        return {"error": str(exc), "locked": True}
    found = None
    try:
        found = reader.read()
    except (ArithmeticError, AttributeError, LookupError, MemoryError, RuntimeError, StopIteration, TypeError, ValueError):
        if reader.look is None:
            raise
    if found is None:  # a page that is drawn in an unusual way must not cost the whole text: read the file without its looks
        reader = None
        gc.collect()
        reader = PdfReader(job["name"], Path(job["path"]).read_bytes(), password, job.get("pages", ""))
        found = reader.read()
    body, info, pictures, warnings = found
    if job.get("look") and reader.look is None:
        warnings = [*warnings, LOOK_LEFT_OUT]
    (folder / "body.xml").write_bytes(etree.tostring(body, encoding="utf-8"))
    for n, (data, _) in enumerate(pictures.files.values()):
        (folder / f"picture{n}").write_bytes(data)
    return {"info": info, "sheets": reader.sheets, "heads": written(reader.parts), "heads_lost": reader.heads_lost,
            "placed": reader.look is not None and reader.sheets is None,
            "comments": reader.annots.comments, "skipped": reader.annots.skipped, "warnings": warnings + pictures.warnings(),
            "pictures": [(name, mtype) for name, (_, mtype) in pictures.files.items()]}


def limit_memory():
    """Let this process use at most MEMORY_LIMIT bytes, and end without a system message if it fails.
    True if the system took the limit."""
    try:
        if sys.platform == "win32":
            limit_memory_windows()
        else:
            import resource
            resource.setrlimit(resource.RLIMIT_CORE, (0, 0))
            resource.setrlimit(resource.RLIMIT_AS, (MEMORY_LIMIT, MEMORY_LIMIT))
            return sys.platform != "darwin"  # macOS takes the limit and does not keep it
        return True
    except (ImportError, OSError, ValueError, AttributeError):
        return False  # watch_memory() is then the guard


def used_memory():
    """The memory this process holds now, in bytes, or None if the system does not tell."""
    try:
        if sys.platform == "win32":
            import ctypes
            from ctypes import wintypes

            class Counters(ctypes.Structure):
                _fields_ = [("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD)] + \
                           [(name, ctypes.c_size_t) for name in (
                               "PeakWorkingSetSize", "WorkingSetSize", "QuotaPeakPagedPoolUsage", "QuotaPagedPoolUsage",
                               "QuotaPeakNonPagedPoolUsage", "QuotaNonPagedPoolUsage", "PagefileUsage", "PeakPagefileUsage")]

            kernel = ctypes.WinDLL("kernel32")
            kernel.GetCurrentProcess.restype = wintypes.HANDLE
            kernel.K32GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.DWORD]
            counters = Counters()
            counters.cb = ctypes.sizeof(counters)
            if not kernel.K32GetProcessMemoryInfo(kernel.GetCurrentProcess(), ctypes.byref(counters), counters.cb):
                return None
            return max(counters.PagefileUsage, counters.WorkingSetSize)
        if sys.platform.startswith("linux"):
            with open("/proc/self/statm", encoding="ascii") as handle:
                return int(handle.read().split()[1]) * os.sysconf("SC_PAGE_SIZE")
        import resource
        most = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss  # the most it ever held
        return most if sys.platform == "darwin" else most * 1024
    except (ImportError, OSError, ValueError, AttributeError, IndexError, MemoryError):
        return None


def watch_memory(folder, name, blind, pause=0.2):
    """End this process, with a message for the program, once it holds more than MEMORY_LIMIT bytes. The event blind is
    set when the memory cannot be measured; the watch goes on, since that can pass."""
    while True:
        used = used_memory()
        if used is None:
            blind.set()
        elif used > MEMORY_LIMIT:
            try:
                unfinished = Path(folder) / "result.memory"
                unfinished.write_text(json.dumps(
                    {"error": f"{name} needs too much memory to read, so it was refused for safety."}), encoding="utf-8")
                unfinished.replace(Path(folder) / "result.json")
            finally:
                os._exit(1)
        time.sleep(pause)


def limit_memory_windows():
    """The same in Windows, with a "job object" that holds only this process and allows no further ones."""
    import ctypes
    from ctypes import wintypes

    class Basic(ctypes.Structure):
        _fields_ = [("PerProcessUserTimeLimit", ctypes.c_int64), ("PerJobUserTimeLimit", ctypes.c_int64),
                    ("LimitFlags", wintypes.DWORD), ("MinimumWorkingSetSize", ctypes.c_size_t),
                    ("MaximumWorkingSetSize", ctypes.c_size_t), ("ActiveProcessLimit", wintypes.DWORD),
                    ("Affinity", ctypes.c_size_t), ("PriorityClass", wintypes.DWORD), ("SchedulingClass", wintypes.DWORD)]

    class Extended(ctypes.Structure):
        _fields_ = [("Basic", Basic), ("IoCounters", ctypes.c_uint64 * 6), ("ProcessMemoryLimit", ctypes.c_size_t),
                    ("JobMemoryLimit", ctypes.c_size_t), ("PeakProcessMemoryUsed", ctypes.c_size_t),
                    ("PeakJobMemoryUsed", ctypes.c_size_t)]

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.SetErrorMode(0x0001 | 0x0002)  # no "has stopped working" window
    kernel.CreateJobObjectW.restype = wintypes.HANDLE
    kernel.CreateJobObjectW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR]
    kernel.SetInformationJobObject.argtypes = [wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD]
    kernel.AssignProcessToJobObject.argtypes = [wintypes.HANDLE, wintypes.HANDLE]
    kernel.GetCurrentProcess.restype = wintypes.HANDLE
    limits = Extended()
    limits.Basic.LimitFlags = 0x0100 | 0x0008 | 0x0400  # process memory, number of processes, no failure window
    limits.Basic.ActiveProcessLimit = 1
    limits.ProcessMemoryLimit = min(MEMORY_LIMIT, ctypes.c_size_t(-1).value)
    job = kernel.CreateJobObjectW(None, None)
    if not job or not kernel.SetInformationJobObject(job, 9, ctypes.byref(limits), ctypes.sizeof(limits)) \
            or not kernel.AssignProcessToJobObject(job, kernel.GetCurrentProcess()):
        raise ctypes.WinError(ctypes.get_last_error())


def end_with(parent):
    """End this process when the program that started it is gone, so that it never stays behind alone."""
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes
        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel.OpenProcess.restype = wintypes.HANDLE
        kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
        handle = kernel.OpenProcess(0x00100000, False, parent)  # the right to wait for its end
        if not handle:
            if ctypes.get_last_error() != 87:  # 87: there is no such process, so the program is gone already
                return
        elif kernel.WaitForSingleObject(handle, 0xFFFFFFFF) != 0:
            return
    else:
        own = os.getppid() == parent  # then a change of the parent also tells that it is gone
        while True:
            if own and os.getppid() != parent:
                break
            try:
                os.kill(parent, 0)
            except ProcessLookupError:
                break
            except OSError:
                pass
            time.sleep(1)
    os._exit(1)


if __name__ == "__main__" and asked(sys.argv[1:]):
    work(sys.argv[2])
