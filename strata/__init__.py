"""Strata: version history that lives inside .pptx and .docx files."""
from .document import Document, Session, default_author, session
from .opc import LockedError, StrataError
from .watch import Watcher

__version__ = "0.1.0"
__all__ = ["Document", "Session", "session", "Watcher", "StrataError", "LockedError", "default_author", "open"]


def open(path) -> Document:  # noqa: A001 - mirrors the builtin on purpose
    return Document(path)
