"""A per-machine safety copy of each document's history.

The history inside the file is the source of truth. Some apps drop it when they
save (LibreOffice Impress does), so every write also leaves a copy here, keyed
by the file's path, and Strata puts it back the next time it writes the file.
"""
from __future__ import annotations

import hashlib
import os
from typing import Optional


def root() -> str:
    return os.environ.get("STRATA_CACHE") or os.path.join(os.path.expanduser("~"), ".cache", "strata")


def key(path) -> str:
    return hashlib.sha1(os.path.realpath(path).encode()).hexdigest()[:20]


def _backup(path) -> str:
    return os.path.join(root(), "history", key(path) + ".pack")


def write_backup(path, pack: bytes) -> None:
    target = _backup(path)
    try:
        os.makedirs(os.path.dirname(target), exist_ok=True)
        tmp = f"{target}.tmp-{os.getpid()}"
        with open(tmp, "wb") as f:
            f.write(pack)
        os.replace(tmp, target)
    except OSError:
        pass  # the safety copy is best effort


def read_backup(path) -> Optional[bytes]:
    try:
        with open(_backup(path), "rb") as f:
            return f.read()
    except OSError:
        return None


def drop_backup(path) -> None:
    try:
        os.remove(_backup(path))
    except OSError:
        pass
