"""Watch files or folders and record a version every time a document is saved.

While a document is open in PowerPoint, Word or Excel the file cannot safely be
rewritten, so each save is copied aside and the copies are folded into the
file's history once the app closes it.
"""
from __future__ import annotations

import hashlib
import os
import shutil
import time
from datetime import datetime, timezone
from typing import Callable, Iterable, Optional

from . import cache, locks, opc
from .document import Document
from .opc import StrataError

EXTENSIONS = (".pptx", ".docx", ".xlsx")


def _iso(ts: float) -> str:
    return datetime.fromtimestamp(ts, timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


class Watcher:
    def __init__(self, paths: Iterable[str], recursive: bool = False,
                 log: Callable[[str], None] = print, pending_root: Optional[str] = None) -> None:
        self.paths = [os.path.abspath(p) for p in paths]
        self.recursive, self.log = recursive, log
        self.pending_root = pending_root or os.path.join(cache.root(), "pending")
        self._seen: dict[str, tuple] = {}
        self._settling: dict[str, tuple] = {}

    def files(self) -> list[str]:
        found = []
        for p in self.paths:
            if os.path.isfile(p):
                found.append(p)
                continue
            for folder, dirs, names in os.walk(p):
                if not self.recursive:
                    dirs.clear()
                dirs[:] = [d for d in dirs if not d.startswith(".") and not d.endswith(".strata")]
                found += [os.path.join(folder, n) for n in names
                          if n.lower().endswith(EXTENSIONS) and not n.startswith(("~$", "."))]
        return sorted(set(found))

    def _pending_dir(self, path: str) -> str:
        return os.path.join(self.pending_root, hashlib.sha1(path.encode()).hexdigest()[:16])

    def _pending(self, path: str) -> list[str]:
        folder = self._pending_dir(path)
        if not os.path.isdir(folder):
            return []
        return [os.path.join(folder, n) for n in sorted(os.listdir(folder))]

    def _stash(self, path: str) -> None:
        folder = self._pending_dir(path)
        os.makedirs(folder, exist_ok=True)
        shutil.copy2(path, os.path.join(folder, f"{time.time_ns()}.snap"))
        self.log(f"{os.path.basename(path)}: saved while open; version queued until the app closes it")

    def _flush(self, path: str) -> int:
        doc = Document(path)
        if doc.recovered:
            self.log(f"{os.path.basename(path)}: the last app to save it dropped the history; putting it back")
        recorded = []
        for snap in self._pending(path):
            try:
                parts, _ = opc.split(opc.read_package(snap))
            except StrataError:
                continue
            c = doc.capture(parts, time=_iso(os.path.getmtime(snap)), kind="autosave")
            if c:
                recorded.append(c)
        c = doc.capture()
        if c:
            recorded.append(c)
        if recorded or not doc.tracked:
            doc.save()
        shutil.rmtree(self._pending_dir(path), ignore_errors=True)
        for c in recorded:
            self.log(f"{os.path.basename(path)}: v{c['seq']} {c['message']} ({c['author']})")
        return len(recorded)

    def tick(self) -> int:
        """Look at every watched file once. Returns how many versions were recorded."""
        recorded = 0
        for path in self.files():
            if locks.protected(path):
                continue
            try:
                st = os.stat(path)
            except OSError:
                continue
            stamp = (st.st_mtime_ns, st.st_size)
            locked = opc.lock_file(path) is not None
            try:
                if self._seen.get(path) == stamp:
                    if not locked and self._pending(path):
                        with locks.editing(path, wait=False):
                            recorded += self._flush(path)
                    else:
                        continue
                elif self._settling.get(path) != stamp:
                    self._settling[path] = stamp  # wait one tick for the save to finish
                    continue
                elif locked:
                    self._stash(path)
                else:
                    with locks.editing(path, wait=False):
                        recorded += self._flush(path)
            except StrataError as e:
                self.log(f"{os.path.basename(path)}: skipped ({e})")
            st = os.stat(path)
            self._seen[path] = (st.st_mtime_ns, st.st_size)
        return recorded

    def run(self, interval: float = 2.0, stop: Optional[Callable[[], bool]] = None) -> None:
        self.log(f"watching {len(self.files())} document(s); Ctrl-C to stop")
        try:
            while not (stop and stop()):
                self.tick()
                time.sleep(interval)
        except KeyboardInterrupt:
            pass
