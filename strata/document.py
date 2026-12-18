"""The Document API: one Office file plus the history embedded in it."""
from __future__ import annotations

import getpass
import os
from datetime import datetime, timezone
from typing import Optional
from xml.etree import ElementTree as ET

from . import cache, locks, opc, semantic
from .opc import StrataError
from .store import History, tree_differs

_CP = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"
_DCTERMS = "{http://purl.org/dc/terms/}"
_DC = "{http://purl.org/dc/elements/1.1/}"


def default_author() -> str:
    return os.environ.get("STRATA_AUTHOR") or f"user:{getpass.getuser()}"


def _core(data: Optional[bytes]) -> dict:
    if not data:
        return {}
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        return {}
    get = lambda tag: (root.findtext(tag) or "").strip() or None
    return {"by": get(_CP + "lastModifiedBy") or get(_DC + "creator"), "modified": get(_DCTERMS + "modified")}


def public(commit: dict) -> dict:
    """A commit without its tree, for display and JSON output."""
    out = {k: v for k, v in commit.items() if k not in ("tree", "seq")}
    out["version"] = f"v{commit['seq']}"
    return out


class Document:
    def __init__(self, path) -> None:
        self.path = os.fspath(path)
        if not os.path.exists(self.path):
            raise StrataError(f"{self.path}: no such file")
        self.clean, pack = opc.split(opc.read_package(self.path))
        opc.main_part(self.clean.get)  # fail early on a non-Office zip
        self.tracked = pack is not None
        # An app dropped the history on save: fall back to this machine's safety copy.
        self.recovered = False
        if pack is None:
            pack = cache.read_backup(self.path)
            self.recovered = pack is not None
        self.history = History.from_pack(pack) if pack else History()
        self._pack_size = len(pack) if pack else 0
        self._unsaved = False

    # ---------------------------------------------------------------- reading

    @property
    def head(self) -> Optional[dict]:
        return self.history.commits.get(self.history.head or "")

    def _working(self, parts: Optional[dict] = None) -> semantic.Snap:
        parts = self.clean if parts is None else parts
        tree, _ = self.history.snapshot_tree(parts)
        return semantic.Snap(tree, parts.get, "working copy")

    def _snap(self, rev: Optional[str]) -> semantic.Snap:
        if rev is None or rev.upper() in ("WORK", "WORKING"):
            return self._working()
        c = self.history.resolve(rev)
        tree = c["tree"]
        return semantic.Snap(tree, lambda p: self.history.get(tree[p]) if p in tree else None, f"v{c['seq']}")

    def is_dirty(self) -> bool:
        """True when the file holds changes that no version records yet."""
        if not self.head:
            return True
        return tree_differs(self.head["tree"], self._working().tree)

    def status(self) -> dict:
        head = self.head
        return {
            "path": self.path,
            "kind": opc.kind_of(self.clean.get),
            "tracked": self.tracked,
            "history_missing_from_file": self.recovered,
            "versions": len(self.history.chain()),
            "head": public(head) if head else None,
            "unrecorded_changes": self.is_dirty(),
            "pending": self.diff()["summary"] if head and self.is_dirty() else None,
            "open_in_app": opc.lock_file(self.path) is not None,
            "file_bytes": os.path.getsize(self.path),
            "history_bytes": self._pack_size,
        }

    def log(self) -> list[dict]:
        out = []
        for c in self.history.chain():
            entry = public(c)
            side = self.history.side(c)
            if side:  # a merge: the versions it brought in from the other copy
                entry["merged_versions"] = [public(x) for x in side]
            out.append(entry)
        return out

    def diff(self, a: Optional[str] = None, b: Optional[str] = None) -> dict:
        """Diff two versions. Defaults: `a` is HEAD, `b` is the file as it is now."""
        if not self.head:
            raise StrataError("this file has no recorded versions yet")
        return semantic.diff(self._snap(a or "HEAD"), self._snap(b))

    def text(self, rev: Optional[str] = None) -> str:
        return semantic.text(self._snap(rev))

    # ---------------------------------------------------------------- writing

    def _external_author(self, parts: dict) -> str:
        now = _core(parts.get("docProps/core.xml"))
        head = self.head
        before = {}
        if head and "docProps/core.xml" in head["tree"]:
            before = _core(self.history.get(head["tree"]["docProps/core.xml"]))
        if now.get("by") and now.get("modified") != before.get("modified"):
            return f"user:{now['by']}"
        return "unknown"

    def _record(self, parts: dict, *, author: str, message: Optional[str], time: Optional[str] = None,
                auto: bool, kind: str) -> Optional[dict]:
        if not self.head:
            kind, message = "init", message or "Initial version"
        else:
            working = self._working(parts)
            if not tree_differs(self.head["tree"], working.tree):
                return None
            if message is None:
                message = semantic.diff(self._snap("HEAD"), working)["summary"]
        c = self.history.record(parts, author=author, message=message, time=time, auto=auto, kind=kind)
        self._unsaved = self._unsaved or c is not None
        return c

    def capture(self, parts: Optional[dict] = None, time: Optional[str] = None, kind: str = "external") -> Optional[dict]:
        """Record unrecorded changes as an automatic version. This is the implicit
        part: edits made in PowerPoint, Word or Excel get a version the next time any
        Strata-aware tool touches the file. Returns None when nothing changed."""
        parts = self.clean if parts is None else parts
        if time is None and os.path.exists(self.path):
            mtime = datetime.fromtimestamp(os.path.getmtime(self.path), timezone.utc)
            time = mtime.strftime("%Y-%m-%dT%H:%M:%SZ")
        return self._record(parts, author=self._external_author(parts), message=None, time=time, auto=True, kind=kind)

    def commit(self, message: Optional[str] = None, author: Optional[str] = None, kind: str = "commit") -> Optional[dict]:
        """Record the file as it is now. With nothing new to record, a message
        names the latest automatic version instead."""
        c = self._record(self.clean, author=author or default_author(), message=message, auto=message is None, kind=kind)
        if c is None and message and self.head and self.head.get("auto"):
            self.head.update(message=message, auto=False)
            self._unsaved = True
            return self.head
        return c

    def restore(self, rev: str, author: Optional[str] = None) -> Optional[dict]:
        """Bring back an old version as a new version. Nothing is ever discarded:
        unrecorded changes are captured first, and the restore can itself be undone."""
        target = self.history.resolve(rev)
        self.capture()
        self.clean = self.history.materialize(target)
        return self._record(self.clean, author=author or default_author(),
                            message=f"Restore v{target['seq']}", auto=False, kind="restore")

    def undo(self, author: Optional[str] = None) -> Optional[dict]:
        """Put the file back the way it was before the latest change, recorded or
        not, as a new version. Running it again redoes the change."""
        self.capture()
        chain = self.history.chain()
        if len(chain) < 2:
            raise StrataError("nothing to undo: this file has only one version")
        target = chain[1]
        self.clean = self.history.materialize(target)
        return self._record(self.clean, author=author or default_author(),
                            message=f"Undo: back to v{target['seq']}", auto=False, kind="restore")

    def merge(self, other, keep: Optional[str] = None, author: Optional[str] = None) -> dict:
        """Bring in the changes from another copy of this document.

        The two copies' shared history says where they went apart, so each side's
        changes since then are combined: slide by slide in a deck, paragraph by
        paragraph in a Word file, cell by cell in Excel. `other` is not changed.

        Returns a dict whose "result" is "merged", "fast-forward" (this copy had
        no changes of its own, so it simply takes theirs), "up-to-date", or
        "conflicts" (both changed the same thing; nothing was applied: call again
        with keep="mine", "theirs" or "both"). Call save() afterwards to write.
        """
        from . import merging

        theirs = other if isinstance(other, Document) else Document(other)
        name = os.path.basename(theirs.path)
        if not self.history.commits or not theirs.history.commits:
            missing = name if self.history.commits else os.path.basename(self.path)
            raise StrataError(f"{missing} has no Strata history, so there is no shared starting point. "
                              "Merging works on copies of the same tracked file.")
        if opc.kind_of(self.clean.get) != opc.kind_of(theirs.clean.get):
            raise StrataError("cannot merge different Office file types")
        for doc in (self, theirs):
            problems = doc.verify()
            if problems:
                raise StrataError(f"cannot merge damaged history in {doc.path}: {problems[0]}")
        self.capture()
        theirs.capture()  # their unsaved-to-history edits, credited to whoever last saved; their file is not written
        mine, other_h = self.history, theirs.history
        if other_h.head in mine.ancestors():
            return {"result": "up-to-date", "from": name, "conflicts": [], "notes": []}
        base_id = mine.common_base(other_h)
        if base_id is None:
            raise StrataError(f"{name} shares no versions with this file, so they can't be merged "
                              "(they started as different files, or old versions were pruned)")
        base = mine.commits[base_id]
        before = self._snap("HEAD")
        if mine.head in other_h.ancestors():
            added = mine.adopt(other_h)
            mine.head = other_h.head
            self.clean = dict(theirs.clean)
            self._unsaved = True
            return {"result": "fast-forward", "from": name, "base": f"v{base['seq']}", "versions_added": len(added),
                    "summary": semantic.diff(before, self._working())["summary"],
                    "commit": public(self.head), "conflicts": [], "notes": []}
        parts, conflicts, notes = merging.merge(mine.materialize(base), self.clean, theirs.clean, keep)
        out = {"from": name, "base": f"v{base['seq']}", "conflicts": conflicts, "notes": notes, "kept": keep}
        if conflicts and keep is None:
            out["result"] = "conflicts"
            return out
        added = mine.adopt(other_h)
        summary = semantic.diff(before, self._working(parts))["summary"]
        c = mine.record(parts, author=author or default_author(), message=f"Merge {name}: {summary}",
                        kind="merge", force=True)
        c["merged"] = other_h.head
        self.clean = parts
        self._unsaved = True
        out.update(result="merged", versions_added=len(added), summary=summary, commit=public(c))
        return out

    @property
    def unsaved(self) -> bool:
        return self._unsaved

    def prune(self, keep: int) -> int:
        n = self.history.prune(keep)
        self._unsaved = self._unsaved or n > 0
        return n

    def verify(self) -> list[str]:
        return self.history.verify()

    def save(self, force: bool = False) -> None:
        """Write the document and its history back to the file."""
        locks.require_working_copy(self.path)
        pack = self.history.to_pack()
        opc.write_package(self.path, opc.embed(self.clean, pack, len(self.history.chain())), force=force)
        cache.write_backup(self.path, pack)
        self.tracked, self.recovered, self._pack_size, self._unsaved = True, False, len(pack), False

    def export(self, rev: Optional[str], out, with_history: bool = False) -> None:
        """Write one version to another file, by default without any history."""
        locks.require_working_copy(out)
        parts = self.clean if rev is None else self.history.materialize(self.history.resolve(rev))
        if with_history:
            parts = opc.embed(parts, self.history.to_pack(), len(self.history.chain()))
        opc.write_package(out, parts)
        if not with_history and os.path.realpath(out) == os.path.realpath(self.path):
            cache.drop_backup(self.path)  # stripped in place: the history must not come back
            self.history, self.tracked, self.recovered = History(), False, False


class Session:
    """Wrap an edit made by any tool so it becomes one attributed version.

        with strata.session("deck.pptx", author="agent:claude") as s:
            prs = Presentation(s.path); ...; prs.save(s.path)

    On entry, edits nobody recorded yet are captured as their own version, so the
    agent's work is never mixed with the user's. On exit the result is committed,
    and the history is put back if the editing tool dropped it.
    """

    def __init__(self, path, author: Optional[str] = None, message: Optional[str] = None, force: bool = False):
        self.path = os.fspath(path)
        self.author, self.message, self.force = author or default_author(), message, force
        self.commit: Optional[dict] = None
        self.captured: Optional[dict] = None
        self._before: Optional[History] = None

    def __enter__(self) -> "Session":
        self._lock = locks.editing(self.path)
        self._lock.__enter__()
        try:
            return self._start()
        except BaseException:
            self._lock.__exit__(None, None, None)
            raise

    def _start(self):
        if not self.force and opc.lock_file(self.path):
            raise opc.LockedError(f"{os.path.basename(self.path)} is open in another app; close it first.")
        if os.path.exists(self.path):
            doc = Document(self.path)
            self.captured = doc.capture()
            if self.captured or not doc.tracked:
                doc.save(force=self.force)
            self._before = doc.history
        return self

    def __exit__(self, exc_type, exc, tb) -> bool:
        try:
            return self._finish(exc_type)
        finally:
            self._lock.__exit__(exc_type, exc, tb)

    def _finish(self, exc_type) -> bool:
        if not os.path.exists(self.path):
            return False
        doc = Document(self.path)
        reattached = False
        if self._before is not None and not (doc.tracked and doc.history.contains(self._before.head)):
            doc.history, reattached = self._before, True
        message = self.message
        if exc_type is not None:
            message = f"Interrupted edit: {message or exc_type.__name__}"
        self.commit = doc._record(doc.clean, author=self.author, message=message, auto=message is None, kind="session")
        if self.commit or reattached or not doc.tracked:
            doc.save(force=self.force)
        return False


def session(path, author: Optional[str] = None, message: Optional[str] = None, force: bool = False) -> Session:
    return Session(path, author, message, force)
