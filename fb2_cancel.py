"""Cancel: the window asks a running conversion to stop, and the conversion stops at its next check.

The window sets REQUEST when Cancel is pressed. Readers and writers call check() at fixed points (each
page, chapter, paragraph or picture), which raises Cancelled there, where stopping is safe. Only if a
conversion does not reach a check within a short time, because it is inside one long step of a library
(such as unpacking a very large picture), does the window stop it from outside instead.
"""
import threading
import time

REQUEST = threading.Event()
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
    if REQUEST.is_set():
        raise Cancelled
