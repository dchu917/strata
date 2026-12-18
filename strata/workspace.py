"""Named local branches, automatic draft integration and reviewed publication."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import tempfile
import time
import uuid
from contextlib import ExitStack, contextmanager
from pathlib import Path

from . import cache, locks, opc
from .document import Document
from .opc import LockedError, StrataError
from .store import now_iso
from .watch import EXTENSIONS


def _name(name):
    if (not isinstance(name, str) or not re.fullmatch(r"[a-z0-9][a-z0-9_-]{0,62}", name)
            or name in ("draft", "main", "state")):
        raise StrataError("use a branch name like agent1 (lowercase letters, numbers, - or _; main and draft are reserved)")
    return name


def _stamp(path):
    st = path.stat()
    return st.st_dev, st.st_ino, st.st_size, st.st_mtime_ns, st.st_ctime_ns


def _digest(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _check(path, doc):
    if not doc.tracked or not doc.head or doc.verify():
        raise StrataError(f"{path}: need intact embedded history, check strata verify and status")
    if opc.kind_of(doc.clean.get) != path.suffix.lower()[1:]:
        raise StrataError(f"{path}: wrong Office file type")
    if doc.is_dirty():
        raise StrataError(f"{path}: unrecorded edits, inspect and commit them before syncing")


class Workspace:
    def __init__(self, file):
        self.main = Path(file).absolute()
        self.ext = self.main.suffix.lower()
        self.root = Path(str(self.main) + ".strata")
        self.state = self.root / "state.json"
        self.draft = self.root / ("draft" + self.ext)
        if self.ext not in EXTENSIONS or self.main.is_symlink() or self.root.is_symlink():
            raise StrataError("use a regular .pptx, .docx or .xlsx file and a local workspace")

    def path(self, name):
        return self.root / (_name(name) + self.ext)

    def _read(self):
        if not self.state.exists():
            raise StrataError("create a workspace first with strata branch FILE NAME")
        try:
            data = json.loads(self.state.read_text(encoding="utf-8"))
            if not isinstance(data["branches"], dict) or not isinstance(data["reviews"], list):
                raise ValueError
            for name in data["branches"]:
                _name(name)
            return data
        except (ValueError, KeyError, TypeError) as e:
            raise StrataError("invalid workspace state") from e

    def _write(self, data):
        fd, tmp = tempfile.mkstemp(dir=self.root)
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as stream:
                json.dump(data, stream, indent=2)
            os.replace(tmp, self.state)
        finally:
            Path(tmp).unlink(missing_ok=True)

    @contextmanager
    def _transaction(self, *, create=False):
        if create:
            self.root.mkdir(mode=0o700, exist_ok=True)
        if not self.root.is_dir():
            raise StrataError("create a workspace first with strata branch FILE NAME")
        with locks.lock(self.root / ".workspace.lock", wait=True):
            if create and not self.state.exists():
                data = {"branches": {}, "reviews": []}
            else:
                data = self._read()
            yield data

    def branch(self, names):
        """Create independent file-backed branches from the current integration draft."""
        with self._transaction(create=bool(names)) as data:
            if names:
                source = self.draft if data["branches"] else self.main
                new = [self.path(n) for n in names]
                if not data["branches"]:
                    new.insert(0, self.draft)
                if (len(set(new)) != len(new) or any(n in data["branches"] for n in names)
                        or any(os.path.lexists(p) or opc.lock_file(p) for p in new)):
                    raise StrataError("duplicate branch or destination already exists")
                with locks.editing(source, coordinator=True):
                    if source.is_symlink() or opc.lock_file(source):
                        raise LockedError(f"cannot branch from {source}")
                    stamp = _stamp(source)
                    _check(source, Document(source))
                    created = []
                    try:
                        for path in new:
                            with source.open("rb") as src, path.open("xb") as out:
                                created.append(path)
                                shutil.copyfileobj(src, out)
                        if stamp != _stamp(source):
                            raise StrataError("source changed during branch creation")
                        data["branches"].update(dict.fromkeys(names))
                        self._write(data)
                    except Exception:
                        for path in created:
                            path.unlink(missing_ok=True)
                        raise
            return {"main": str(self.main), "draft": str(self.draft),
                    "branches": {n: str(self.path(n)) for n in data["branches"]}}

    def _paths(self, data):
        return {"main": self.main, "draft": self.draft,
                **{name: self.path(name) for name in data["branches"]}}

    @contextmanager
    def _snapshot(self, data):
        paths = self._paths(data)
        with ExitStack() as stack:
            for path in paths.values():
                if path.is_symlink() or not path.is_file():
                    raise StrataError(f"missing or unsafe workspace file: {path}")
                stack.enter_context(locks.editing(path, wait=False, coordinator=True))
            stamps = {p: _stamp(p) for p in paths.values()}

            def unchanged():
                for path, stamp in stamps.items():
                    if opc.lock_file(path) or _stamp(path) != stamp:
                        raise LockedError(f"{path} is open or changed during the operation")

            unchanged()
            docs = {name: Document(path) for name, path in paths.items()}
            for name, doc in docs.items():
                _check(paths[name], doc)
            unchanged()
            yield docs, unchanged

    def submit(self, name):
        # Register just this HEAD even if another agent is still running an editor.
        with self._transaction() as data:
            if name not in data["branches"]:
                raise StrataError(f"unknown branch: {name}")
            path = self.path(name)
            with locks.editing(path, wait=False):
                if path.is_symlink() or opc.lock_file(path):
                    raise LockedError(f"cannot submit {path} while open or linked")
                doc = Document(path)
                _check(path, doc)
                data["branches"][name] = doc.history.head
                self._write(data)
        try:
            return self.sync()
        except LockedError as e:
            return {"result": "queued", "branch": name, "reason": str(e)}

    def sync(self, resolutions=None):
        with self._transaction() as data, self._snapshot(data) as (docs, unchanged):
            submitted = data["branches"]
            resolutions = resolutions or {}
            draft = docs["draft"]
            ready = [n for n, cid in submitted.items() if cid == docs[n].history.head]
            if set(resolutions).difference(ready + ["main"]):
                raise StrataError("resolve only submitted branches or main")
            if any(choice not in ("mine", "theirs", "both") for choice in resolutions.values()):
                raise StrataError("specify --resolve NAME=mine, NAME=theirs or NAME=both")
            # Stage the whole integration in memory. A conflict writes no Office files.
            for name in ["main"] + ready:
                result = draft.merge(docs[name], author="agent:sync", keep=resolutions.get(name))
                if result["result"] == "conflicts":
                    return {"result": "conflicts", "branch": name, "conflicts": result["conflicts"]}

            # Never discard private edits. Only fast-forward copies behind the draft.
            ancestors = set(draft.history.ancestors())
            update = [n for n in submitted if docs[n].history.head in ancestors
                      and docs[n].history.head != draft.history.head]
            if draft.unsaved:
                update.insert(0, "draft")
            new = {n: draft.history.head if n in ready else None for n in submitted}
            if update:
                self._distribute(draft, [self._paths(data)[n] for n in update], unchanged)
            if new != submitted:
                data["branches"] = new
                self._write(data)
            return {"result": "synced", "updated": update, "draft": str(self.draft),
                    "head": draft.history.head, "submitted": ready,
                    "working": [n for n in submitted if n not in ready]}

    def _distribute(self, doc, paths, unchanged):
        """Stage verified packages before atomic per-file replacements in caller order."""
        pack = doc.history.to_pack()
        parts = opc.embed(doc.clean, pack, len(doc.history.chain()))
        with tempfile.TemporaryDirectory(dir=self.root) as folder:
            staged = Path(folder) / ("checked" + self.ext)
            opc.write_package(staged, parts)
            _check(staged, Document(staged))
            pairs = []
            for path in paths:
                tmp = Path(folder) / (str(len(pairs)) + self.ext)
                shutil.copyfile(staged, tmp)
                shutil.copymode(path, tmp)
                pairs.append((tmp, path))
            unchanged()
            for tmp, path in pairs:
                os.replace(tmp, path)
                cache.write_backup(path, pack)

    def watch(self, interval, emit):
        if not 0 < interval < 86400:
            raise StrataError("use a positive polling interval shorter than a day")
        previous = last = None
        while True:
            try:
                paths = self._paths(self._read())
                stamp = [_stamp(p) for p in [self.state, *paths.values()]]
                if stamp != previous:
                    result = self.sync()
                    previous = stamp
                    if result != last:
                        emit(result)
                        last = result
            except (OSError, StrataError) as exc:
                previous = None
                result = {"result": "waiting", "reason": str(exc)}
                if last != result:
                    emit(result)
                    last = result
            time.sleep(interval)

    def review(self, action="status", *, author=None, reviewer=None, request=None, message=None):
        with self._transaction() as data, self._snapshot(data) as (docs, unchanged):
            base, draft = docs["main"], docs["draft"]
            branches, reviews = data["branches"], data["reviews"]
            current = reviews[-1] if reviews else None
            head = draft.history.head
            pending = [n for n, cid in branches.items() if cid != head or docs[n].history.head != head]
            integrated = base.history.head in draft.history.ancestors()
            # Pin the exact files as well as the commit IDs, including volatile Office metadata.
            pin = {"base": base.history.head, "draft": head, "main_sha256": _digest(self.main),
                   "draft_sha256": _digest(self.draft), "branches": sorted(branches)}
            same = current and current["pin"] == pin and not pending
            if action == "status":
                state = "draft"
                if base.history.head == head and not pending:
                    state = "approved" if base.head.get("approval") else "unchanged"
                elif current and current["status"] == "pending":
                    state = "pending" if same else "stale"
                elif same:
                    state = current["status"]
                return {"status": state, "working": pending, "draft": str(self.draft),
                        "base": base.history.head, "head": head, "reviews": reviews,
                        "diff": draft.diff(base.history.head, "HEAD") if integrated else None}

            if not author or not author.strip():
                raise StrataError("provide your identity with --author")
            author = author.strip()
            if pending or not integrated:
                raise StrataError(f"submit all branches and sync before review: {', '.join(pending) or 'main'}")
            if action == "request":
                if not reviewer or not reviewer.startswith("user:") or not reviewer[5:].strip():
                    raise StrataError("name a reviewer with --reviewer user:NAME")
                if reviewer.strip().casefold() == author.casefold():
                    raise StrataError("the reviewer must differ from the requester")
                if head == base.history.head or not draft.diff(base.history.head, "HEAD")["changed"]:
                    raise StrataError("no new changes to review")
                if (same and current["status"] == "pending") or (
                        current and current["status"] == "changes_requested" and current["pin"]["draft"] == head):
                    raise StrataError("this draft was already submitted; revise it before requesting again")
                if current and current["status"] == "pending":
                    current["status"] = "stale"
                current = {"id": uuid.uuid4().hex, "pin": pin, "status": "pending",
                           "requester": author, "reviewer": reviewer.strip(), "requested_at": now_iso(),
                           "message": message or ""}
                reviews.append(current)
            elif action in ("approve", "changes"):
                if not current or current["status"] != "pending" or not same:
                    raise StrataError("no current pending review; request a fresh review of the synced draft")
                if request != current["id"]:
                    raise StrataError("provide the current --request ID from strata review")
                if current["reviewer"] != author:
                    raise StrataError("only the assigned reviewer can decide this request")
                if action == "changes" and not (message or "").strip():
                    raise StrataError("describe requested changes with -m")
                current.update(status="approved" if action == "approve" else "changes_requested",
                               decided_at=now_iso(), decision_by=author, comment=message or "")
                if action == "approve":
                    # One merge on main, with the entire reviewed draft reachable as its side.
                    history = base.history
                    history.adopt(draft.history)
                    base.clean = draft.clean
                    commit = history.record(base.clean, author=author, kind="merge", force=True,
                                            message=f"Approved draft {head[:10]}", approval=current)
                    commit["merged"] = head
                    self._distribute(base, list(self._paths(data).values()), unchanged)
                    data["branches"] = dict.fromkeys(branches, history.head)
            else:
                raise StrataError("unknown review action")

            if action != "approve":
                unchanged()
            self._write(data)
            return {"status": current["status"], "request": current["id"], "reviewer": current["reviewer"],
                    "main": base.history.head, "draft": str(self.draft)}
