"""Text that was deleted with Track Changes and is still stored in a Word, RTF or ODT file. It is left out of the
book, unless the user chooses in Settings to keep it; then it is shown struck out. Text that was moved is always read
only at its new place."""
import contextvars

KEPT = contextvars.ContextVar("deleted_text_kept", default=False)  # for the conversion that runs now


def kept():
    return KEPT.get()


class using:
    """with using(True): ... reads deleted text too."""

    def __init__(self, keep):
        self.keep = bool(keep)

    def __enter__(self):
        self.token = KEPT.set(self.keep)
        return self

    def __exit__(self, *exc):
        KEPT.reset(self.token)
