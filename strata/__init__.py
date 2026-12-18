"""Strata: version history that lives inside .pptx, .docx and .xlsx files."""
from .document import Document, Session, default_author, session
from .opc import LockedError, StrataError
from .watch import Watcher
from .workspace import Workspace

__version__ = "0.1.0"
__all__ = ["Document", "Session", "session", "Watcher", "StrataError", "LockedError", "default_author", "open",
           "merge", "Workspace"]


def open(path) -> Document:  # noqa: A001 - mirrors the builtin on purpose
    return Document(path)


def merge(path, other, keep=None, author=None) -> dict:
    """Bring another copy's changes into `path` and write it, unless there are
    conflicts and `keep` is None. See Document.merge for the result."""
    doc = Document(path)
    result = doc.merge(other, keep=keep, author=author)
    if result["result"] in ("merged", "fast-forward"):
        doc.save()
    return result
