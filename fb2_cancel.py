"""Cancel: the window asks a running conversion to stop, and the conversion stops at its next check.

The window sets REQUEST when Cancel is pressed. Readers and writers call check() at fixed points (each
page, chapter, paragraph or picture), which raises Cancelled there, where stopping is safe. Only if a
conversion does not reach a check within a few seconds, because it is inside one long step, is it stopped
from outside instead (see fb2_watch, which also stops a single file of many).
"""
import threading
import time

REQUEST = threading.Event()
OWN = threading.local()  # OWN.stop: the same request for only the conversion that runs in this thread
PAUSE_EVERY = 0.05  # seconds of work after which a conversion lets the window act
_paused = 0.0  # when it last did


class Cancelled(BaseException):
    """Raised in the thread of a conversion when the user presses Cancel in the window. It is not an
    Exception, so no "except Exception" on the way takes it for a failed book."""


def check():
    """Raise Cancelled if Cancel was pressed. A conversion beside the window also pauses for a moment now and
    then: otherwise it can keep the window waiting for a second or more, and a click on Cancel comes too late."""
    global _paused
    if time.monotonic() - _paused > PAUSE_EVERY and threading.current_thread() is not threading.main_thread():
        time.sleep(0.001)
        _paused = time.monotonic()
    own = getattr(OWN, "stop", None)
    if REQUEST.is_set() or own is not None and own.is_set():
        raise Cancelled


def last_check():
    """check() before a finished result takes the place of an earlier one. From here on nothing stops the conversion any
    more: whoever asks it to stop waits until the result is in place, or the earlier one is back."""
    check()
    conversion = getattr(OWN, "conversion", None)
    if conversion is not None:
        conversion.start_saving()
