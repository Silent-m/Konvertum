"""Watches over the conversions that the window runs: finds those that take far longer than usual, and ends
those that the user stops, even inside a long step that never looks at fb2_cancel.

Each file is converted in a thread of its own. When one has taken its usual time many times over (see patience),
the window asks whether to keep waiting. Nothing is ever stopped without the user. Of many files, the next ones
are converted meanwhile.
"""
import contextlib
import ctypes
import threading
import time
from pathlib import Path

import fb2_cancel
from fb2_cancel import Cancelled

# Measured: a book needs 1 to 3 seconds per megabyte of text, a PDF file about 5 per megabyte of the file. A slow
# computer and a difficult book may need several times that, so the question comes only after about twenty times that.
SHORTEST = 120  # seconds before the first question, however small the file is
PER_MEGABYTE = {"pdf": 100}
OTHERS_PER_MEGABYTE = 30
LONGEST = 30 * 60  # seconds after which the question comes even for the largest file
PICTURES = (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".tif", ".tiff", ".svg", ".wmf", ".emf", ".ttf", ".otf", ".mp3", ".mp4")
MOST_ASIDE = 2  # slow files that go on beside the others: each takes memory and a part of the computer's speed
GRACE = 3.0  # seconds a conversion has to stop by itself, and then to stop from outside
STEP = 5.0  # a longer pause between two looks at the clock is not counted: the computer slept


def patience(src, pictures=False):
    """Seconds after which the conversion of the file src has taken far longer than usual. pictures: whether its pictures
    count too, because very large ones are reduced."""
    try:
        size = Path(src).stat().st_size
        with open(src, "rb") as file:
            packed = file.read(4) == b"PK\x03\x04"
        if packed:
            import zip_limits
            with zip_limits.open_zip(src) as zf:  # text is packed to a tenth and less, pictures stay as they are
                size = sum(info.file_size for info in zf.infolist() if pictures or not info.filename.lower().endswith(PICTURES))
    except Exception:  # whatever a damaged file raises
        return SHORTEST  # the conversion says what is wrong with the file
    kind = Path(src).suffix.lower().lstrip(".")
    return min(SHORTEST + size / 1e6 * PER_MEGABYTE.get(kind, OTHERS_PER_MEGABYTE), LONGEST)


@contextlib.contextmanager
def rest(conversion):
    """with rest(conversion): ... is not counted as time of the conversion (if there is one)."""
    if conversion is not None:
        conversion.resting = True
    try:
        yield
    finally:
        if conversion is not None:
            conversion.resting = False


class Conversion:
    """The work job() for the file src, in a thread of its own."""

    def __init__(self, job, src=None, pictures=False):
        self.job, self.src = job, src
        self.limit = float("inf") if src is None else patience(src, pictures)
        self.time = 0.0  # how long it has taken
        self.seconds = 0.0  # the same, but only its share while others are converted beside it
        self.resting = False  # it waits for the user, who types a password
        self.stop = threading.Event()  # see fb2_cancel.OWN
        self.stopping = 0.0  # when it was asked to stop
        self.saving = False  # its finished result is taking the place of an earlier one: it is not stopped any more
        self.lock = threading.Lock()  # only one comes first: the request to stop, or saving
        self.pushed = False  # it was also stopped from outside
        self.left = False  # it could not be stopped, and goes on until the program ends
        self.outcome = None  # (what job returned, None) or (None, what it raised)
        self.thread = threading.Thread(target=self.work, daemon=True)
        self.thread.start()

    def work(self):
        fb2_cancel.OWN.stop, fb2_cancel.OWN.conversion = self.stop, self
        try:
            self.outcome = self.job(), None
        except BaseException as exc:  # handed to the thread that waits for the result
            self.outcome = None, exc

    @property
    def slow(self):
        return self.seconds >= self.limit and not self.stop.is_set() and not self.resting and not self.saving

    def wait_longer(self):
        """The user wants to wait: ask again when the same time has passed once more."""
        self.limit = max(self.limit, self.seconds) * 2

    def end(self):
        """Stop it. It stops at its next check (see fb2_cancel), which leaves nothing behind. Once it is saving, it
        completes that instead. After this call saving does not change any more."""
        if not self.stop.is_set():
            with self.lock:
                self.stopping = self.stopping or time.monotonic()
                self.stop.set()

    def start_saving(self):
        """Called by the conversion itself, by way of fb2_cancel.last_check."""
        with self.lock:
            if self.stop.is_set():
                raise Cancelled
            self.saving = True

    def ended(self):
        """True when nothing more is to be waited for. One that was asked to stop and does not reach a check, because
        it is inside a long step, is stopped at the next line of the program that it runs. If that does not
        help either, because it is inside a library, it is left alone: it can no longer save anything. One that is
        saving is waited for, however long that takes: stopped half way, it would leave a damaged file."""
        if not self.thread.is_alive():
            return True
        if self.saving:
            return False
        waited = time.monotonic() - self.stopping if self.stopping else 0
        if waited > GRACE and not self.pushed:
            self.pushed = True
            with contextlib.suppress(AttributeError, OSError):  # a Python that does not offer this: it is left alone
                ctypes.pythonapi.PyThreadState_SetAsyncExc(ctypes.c_ulong(self.thread.ident), ctypes.py_object(Cancelled))
        self.left = waited > 2 * GRACE
        return self.left

    def result(self):
        if self.outcome is None:  # left alone, or stopped at its very end
            raise Cancelled
        value, problem = self.outcome
        if problem is not None:
            raise problem
        return value


class Watch:
    """The conversions of one press of Convert. run and finish are called by the thread that goes through the files;
    the window looks at slow() and calls the methods of what it gets."""

    def __init__(self):
        self.running = []
        self.stopped = []  # files that the user stopped
        self.left = []  # files whose conversion could not be ended
        self.looked = time.monotonic()

    def slow(self):
        """The first conversion that the user is to be asked about, or None."""
        return next((c for c in list(self.running) if c.slow), None)

    def cancel(self):
        """Stop everything."""
        for conversion in list(self.running):
            conversion.end()

    def close(self):
        """Konvertum is being closed: stop everything, but let a result that is being saved be completed."""
        fb2_cancel.REQUEST.set()
        self.cancel()
        end = time.monotonic() + GRACE  # for the others, to remove their unfinished results
        for conversion in list(self.running):
            conversion.thread.join(None if conversion.saving else max(0, end - time.monotonic()))

    def look(self):
        """Count the time, and put away what has ended. Of several files each gets a part of the computer's speed."""
        now = time.monotonic()
        passed, self.looked = min(now - self.looked, STEP), now
        if fb2_cancel.REQUEST.is_set():
            self.cancel()
        for conversion in list(self.running):
            if conversion.ended():
                self.running.remove(conversion)
                if conversion.left:
                    self.left.append(conversion.src)
                if conversion.src is not None and conversion.stop.is_set() and isinstance(
                        (conversion.outcome or (None, Cancelled()))[1], Cancelled):
                    self.stopped.append(conversion.src)
            elif not conversion.resting:
                conversion.time += passed
                conversion.seconds += passed / len(self.running)

    def run(self, job, src=None, aside=False, pictures=False):
        """Do job() and return what it returns. src: the file it converts, if it may be asked about. aside: do not wait
        for the end of a slow one, but return None; finish waits for it. pictures: see patience."""
        self.look()
        conversion = Conversion(job, src, pictures)
        self.running.append(conversion)
        while conversion in self.running:
            conversion.thread.join(0.1)
            self.look()
            if aside and conversion.slow and len(self.running) <= MOST_ASIDE:
                return None
        if fb2_cancel.REQUEST.is_set() and conversion.outcome is None:
            raise Cancelled
        return conversion.result()

    def wait(self):
        """Wait for the conversions that were set aside. After Cancel that ends them, also those inside a long step."""
        while self.running:
            self.running[0].thread.join(0.1)
            self.look()

    def finish(self):
        """Wait for the conversions that were set aside, and raise Cancelled if Cancel was pressed meanwhile."""
        self.wait()
        if fb2_cancel.REQUEST.is_set():
            raise Cancelled
