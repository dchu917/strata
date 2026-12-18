"""Cooperative locks for agents sharing a local Strata workspace."""
from __future__ import annotations

import os
from contextlib import contextmanager
from pathlib import Path

from .opc import LockedError


@contextmanager
def lock(path: Path, *, wait=False):
    """Use a stable inode, since each save replaces the document itself."""
    with path.open("a+b") as stream:
        try:
            if os.name == "nt":
                import msvcrt
                stream.seek(0)
                msvcrt.locking(stream.fileno(), msvcrt.LK_LOCK if wait else msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                flags = fcntl.LOCK_EX if wait else fcntl.LOCK_EX | fcntl.LOCK_NB
                fcntl.flock(stream, flags)
        except OSError as e:
            raise LockedError(f"busy: {path.name}, retry when the edit finishes") from e
        yield  # Closing the descriptor also releases the lock on process exit.


def protected(path):
    file = Path(path).resolve()
    return ((Path(str(file) + ".strata") / "state.json").is_file() or
            (file.parent.name.endswith(".strata") and file.stem == "draft"
             and (file.parent / "state.json").is_file()))


def require_working_copy(path):
    if protected(path):
        raise LockedError(f"{path} is managed by Strata. Edit a named branch and use review to publish.")


@contextmanager
def editing(path, *, wait=True, coordinator=False):
    """Different branches can be edited concurrently. Sync takes each lock briefly."""
    file = Path(path).resolve()
    if not coordinator:
        require_working_copy(path)
    if file.parent.name.endswith(".strata") and (file.parent / "state.json").exists():
        root, name = file.parent, file.name
    elif Path(str(file) + ".strata").is_dir():
        root, name = Path(str(file) + ".strata"), "main"
    else:
        yield
        return
    with lock(root / f".{name}.lock", wait=wait):
        yield
