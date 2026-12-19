"""Cancel: the window asks a running conversion to stop, and the conversion stops at its next check.

The window sets REQUEST when Cancel is pressed. Readers and writers call check() at fixed points (each
page, chapter, paragraph or picture), which raises Cancelled there, where stopping is safe. Only if a
conversion does not reach a check within a short time, because it is inside one long step of a library
(such as unpacking a very large picture), does the window stop it from outside instead.
"""
import threading

REQUEST = threading.Event()


class Cancelled(BaseException):
    """Raised in the thread of a conversion when the user presses Cancel in the window. It is not an
    Exception, so no "except Exception" on the way takes it for a failed book."""


def check():
    """Raise Cancelled if Cancel was pressed."""
    if REQUEST.is_set():
        raise Cancelled
