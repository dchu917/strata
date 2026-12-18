"""The history store: commits, trees and content-addressed objects in one pack.

The pack is itself a ZIP file:

    strata.json        {"format": 1 or 2, "head": "<commit id>"}
    commits.json       list of commits, oldest first, trees stored as deltas
    canon.json         {object id: canonical hash} for XML objects
    objects/<sha256>   the raw bytes of one part at one point in time
    deltas/<sha256>    a base digest and a copy/literal patch (format 2)
"""
from __future__ import annotations

import hashlib
import io
import json
import re
import zipfile
import zlib
from collections import OrderedDict
from datetime import datetime, timezone
from typing import Optional
from xml.etree import ElementTree as ET

from . import delta
from .opc import StrataError

FORMAT = 2

# Parts an app rewrites on every save even when the content did not change.
# They are stored in every version, but a change to them alone is not a new version.
VOLATILE = (
    "docProps/core.xml",
    "docProps/app.xml",
    "docProps/thumbnail",
    "ppt/viewProps.xml",
    "ppt/revisionInfo.xml",
    "ppt/changesInfos/",
)
_XML_EXT = (".xml", ".rels", ".vml")
_STORED_EXT = (".png", ".jpg", ".jpeg", ".gif", ".mp4", ".m4a", ".mp3", ".mov", ".wmv", ".zip", ".webp")


def is_volatile(path: str) -> bool:
    return path.startswith(VOLATILE)


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def canon_hash(path: str, data: bytes) -> str:
    """Hash that ignores XML serialization noise (attribute order, quoting, declarations)."""
    if path.lower().endswith(_XML_EXT):
        try:
            return sha256(ET.canonicalize(from_file=io.BytesIO(data)).encode("utf-8"))
        except Exception:
            pass
    return sha256(data)


def now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def tree_differs(a: dict[str, str], b: dict[str, str]) -> bool:
    strip = lambda t: {p: o for p, o in t.items() if not is_volatile(p)}
    return strip(a) != strip(b)


class History:
    def __init__(self) -> None:
        self.head: Optional[str] = None
        self.commits: dict[str, dict] = {}
        self.canon: dict[str, str] = {}
        self._new: dict[str, bytes] = {}
        self._zip: Optional[zipfile.ZipFile] = None
        self._decoded: OrderedDict[str, tuple[bytes, int]] = OrderedDict()
        self._decoded_size = 0
        self._format = 1
        self._names: set[str] = set()

    # ------------------------------------------------------------- load / save

    @classmethod
    def from_pack(cls, data: bytes) -> "History":
        h = cls()
        try:
            h._zip = zipfile.ZipFile(io.BytesIO(data))
            h._names = set(h._zip.namelist())
            meta = json.loads(h._zip.read("strata.json"))
            stored = json.loads(h._zip.read("commits.json"))
            h.canon = json.loads(h._zip.read("canon.json"))
        except (zipfile.BadZipFile, KeyError, ValueError) as e:
            raise StrataError(f"the embedded history is damaged ({e})") from e
        if meta.get("format", 0) > FORMAT:
            raise StrataError(f"history format {meta['format']} is newer than this version of strata")
        h._format = meta.get("format", 1)
        for c in stored:
            c = dict(c)
            changes = c.pop("delta", None)
            if changes is not None:
                if c.get("parent") not in h.commits:
                    raise StrataError("invalid history: missing parent for a tree delta")
                tree = dict(h.commits[c["parent"]]["tree"])
                for p in changes.get("del", []):
                    tree.pop(p, None)
                tree.update(changes.get("set", {}))
                c["tree"] = tree
            if c["id"] in h.commits:
                raise StrataError("invalid history: duplicate commit id")
            h.commits[c["id"]] = c
        h.head = meta.get("head")
        return h

    def to_pack(self) -> bytes:
        ordered = sorted(self.commits.values(), key=lambda c: c["seq"])
        used: dict[str, tuple[str, Optional[str]]] = {}
        stored = []
        for c in ordered:
            parent = self.commits.get(c.get("parent") or "")
            for p, o in c["tree"].items():
                used.setdefault(o, (p, parent["tree"].get(p) if parent else None))
            if parent is None:
                stored.append(c)
                continue
            pt = parent["tree"]
            out = {k: v for k, v in c.items() if k != "tree"}
            out["delta"] = {
                "set": {p: o for p, o in c["tree"].items() if pt.get(p) != o},
                "del": [p for p in pt if p not in c["tree"]],
            }
            stored.append(out)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
            z.writestr("commits.json", json.dumps(stored))
            z.writestr("canon.json", json.dumps({o: c for o, c in self.canon.items() if o in used}))
            depths: dict[str, int] = {}
            for oid, (path, base) in used.items():
                data = self.get(oid)
                if sha256(data) != oid:
                    raise StrataError(f"cannot repack damaged object {oid[:10]}")
                # Only reference earlier retained objects. In particular the
                # first surviving revision after pruning is self-contained.
                if base is not None and base in depths and depths[base] < delta.MAX_DEPTH:
                    patch = self._patch_for(oid, base, data)
                    if patch is not None:
                        z.writestr("deltas/" + oid, bytes.fromhex(base) + patch)
                        depths[oid] = depths[base] + 1
                        continue
                kind = zipfile.ZIP_STORED if path.lower().endswith(_STORED_EXT) else zipfile.ZIP_DEFLATED
                z.writestr("objects/" + oid, data, compress_type=kind)
                depths[oid] = 0
            version = 2 if any(depths.values()) else 1
            z.writestr("strata.json", json.dumps({"format": version, "head": self.head}))
        return buf.getvalue()

    # ----------------------------------------------------------------- objects

    def has(self, oid: str) -> bool:
        return oid in self._new or "objects/" + oid in self._names or "deltas/" + oid in self._names

    def _patch_for(self, oid: str, base: str, data: bytes) -> Optional[bytes]:
        # Reuse verified patches on subsequent saves, unless pruning or merging
        # changed their base. Previously rejected full objects stay full.
        if self._format == 2 and self._zip is not None and oid not in self._new:
            if "objects/" + oid in self._names:
                return None
            raw = self._zip.read("deltas/" + oid)
            if raw[:32].hex() == base:
                return raw[32:]
        return delta.make(self.get(base), data)

    def get(self, oid: str) -> bytes:
        return self._read(oid, 0)[0]

    def _read(self, oid: str, depth: int) -> tuple[bytes, int]:
        """Return the part and distance to its full base, even on cache hits."""
        if depth > delta.MAX_DEPTH:
            raise StrataError("history delta chain too deep or cyclic")
        if oid in self._new:
            return self._new[oid], 0
        if oid in self._decoded:
            if depth + self._decoded[oid][1] > delta.MAX_DEPTH:
                raise StrataError("history delta chain too deep")
            self._decoded.move_to_end(oid)
            return self._decoded[oid]
        if self._zip is not None:
            try:
                if "objects/" + oid in self._names:
                    return self._zip.read("objects/" + oid), 0
                entry = self._zip.getinfo("deltas/" + oid)
                if not 32 < entry.file_size <= delta.MAX_SIZE + 32:
                    raise StrataError("invalid history delta size")
                raw = self._zip.read(entry)
                base, distance = self._read(raw[:32].hex(), depth + 1)
                data = delta.apply(base, raw[32:])
                if sha256(data) != oid:
                    raise StrataError(f"history delta {oid[:10]} does not match its hash")
                self._decoded[oid] = data, distance + 1
                self._decoded_size += len(data)
                while self._decoded_size > 8 * 1024 * 1024:
                    self._decoded_size -= len(self._decoded.popitem(last=False)[1][0])
                return data, distance + 1
            except KeyError:
                pass
            except (zipfile.BadZipFile, zlib.error, EOFError) as e:
                raise StrataError(f"history object {oid[:10]} is damaged") from e
        raise StrataError(f"history is missing object {oid[:10]}")

    def _canon_of(self, oid: str, path: str) -> str:
        if oid not in self.canon:
            self.canon[oid] = canon_hash(path, self.get(oid))
        return self.canon[oid]

    def snapshot_tree(self, parts: dict[str, bytes]) -> tuple[dict[str, str], dict[str, bytes]]:
        """Map each part to an object id. A part whose XML merely got re-serialized
        keeps the id it had at HEAD, so it does not count as a change."""
        base = self.commits[self.head]["tree"] if self.head else {}
        tree: dict[str, str] = {}
        new: dict[str, bytes] = {}
        for path, data in parts.items():
            oid = sha256(data)
            prev = base.get(path)
            if prev and prev != oid:
                ch = canon_hash(path, data)
                if ch == self._canon_of(prev, path):
                    tree[path] = prev
                    continue
                self.canon[oid] = ch
            tree[path] = oid
            if oid != prev:
                new[oid] = data
        return tree, new

    # ----------------------------------------------------------------- commits

    def record(self, parts: dict[str, bytes], *, author: str, message: str, time: Optional[str] = None,
               auto: bool = False, kind: str = "commit", force: bool = False,
               approval: Optional[dict] = None) -> Optional[dict]:
        tree, new = self.snapshot_tree(parts)
        parent = self.commits.get(self.head or "")
        if parent and not force and not tree_differs(parent["tree"], tree):
            return None
        self._new.update(new)
        seq = parent["seq"] + 1 if parent else 1
        time = time or now_iso()
        identity = [self.head, sorted(tree.items()), author, time, seq]
        if approval:
            identity.append(approval["id"])
        cid = sha256(json.dumps(identity).encode())
        commit = {"id": cid, "seq": seq, "parent": self.head, "tree": tree, "author": author,
                  "message": message, "time": time, "auto": auto, "kind": kind}
        if approval:
            commit["approval"] = approval
        self.commits[cid] = commit
        self.head = cid
        return commit

    def chain(self, start: Optional[str] = None) -> list[dict]:
        """Commits from `start` (default HEAD) back to the oldest one kept."""
        out, cid = [], start or self.head
        while cid and cid in self.commits:
            if len(out) >= len(self.commits):
                raise StrataError("cycle in version history")
            out.append(self.commits[cid])
            cid = self.commits[cid].get("parent")
        return out

    def contains(self, cid: Optional[str]) -> bool:
        return cid is None or any(c["id"] == cid for c in self.chain())

    # ----------------------------------------------------------------- merging

    def ancestors(self, start: Optional[str] = None) -> list[str]:
        """Every commit reachable from `start` (default HEAD), nearest first,
        following both the parent and, for merges, the merged-in line."""
        seen: dict[str, None] = {}
        queue = [start or self.head]
        while queue:
            cid = queue.pop(0)
            if not cid or cid in seen or cid not in self.commits:
                continue
            seen[cid] = None
            c = self.commits[cid]
            queue += [c.get("parent"), c.get("merged")]
        return list(seen)

    def common_base(self, other: "History") -> Optional[str]:
        """The newest version both histories share: where two copies went apart."""
        mine = set(self.ancestors())
        for cid in other.ancestors():
            if cid in mine:
                return cid
        return None

    def adopt(self, other: "History") -> list[dict]:
        """Copy in the commits (and their objects) that `other` has and this one lacks."""
        added = []
        for cid in reversed(other.ancestors()):
            if cid in self.commits:
                continue
            c = dict(other.commits[cid])
            c["tree"] = dict(c["tree"])
            for oid in c["tree"].values():
                if not self.has(oid):
                    self._new[oid] = other.get(oid)
                if oid in other.canon:
                    self.canon.setdefault(oid, other.canon[oid])
            self.commits[cid] = c
            added.append(c)
        return added

    def side(self, commit: dict) -> list[dict]:
        """For a merge commit: the versions it brought in from the other copy, newest first."""
        if not commit.get("merged"):
            return []
        mainline = set(self.ancestors(commit.get("parent")))
        # An approved draft can contain several nested merges.
        return [self.commits[cid] for cid in self.ancestors(commit["merged"]) if cid not in mainline]

    def resolve(self, rev: str) -> dict:
        chain = self.chain()
        if not chain:
            raise StrataError("this file has no recorded versions yet")
        rev = rev.strip()
        m = re.fullmatch(r"(?:HEAD|@)(?:~(\d+))?", rev, re.I)
        if m:
            back = int(m.group(1) or 0)
            if back >= len(chain):
                raise StrataError(f"{rev}: only {len(chain)} versions exist")
            return chain[back]
        m = re.fullmatch(r"v?(\d{1,6})", rev, re.I)
        if m:
            for c in chain:
                if c["seq"] == int(m.group(1)):
                    return c
            raise StrataError(f"no version v{int(m.group(1))} (have v{chain[-1]['seq']} to v{chain[0]['seq']})")
        hits = [c for c in self.commits.values() if c["id"].startswith(rev.lower())] if len(rev) >= 4 else []
        if len(hits) == 1:
            return hits[0]
        if len(hits) > 1:
            raise StrataError(f"'{rev}' matches {len(hits)} versions; give more of the id")
        raise StrataError(f"unknown version '{rev}' (use v3, HEAD, HEAD~1 or a commit id prefix)")

    def materialize(self, commit: dict) -> dict[str, bytes]:
        return {path: self.get(oid) for path, oid in commit["tree"].items()}

    def prune(self, keep: int) -> int:
        """Forget all but the newest `keep` versions. Returns how many were dropped."""
        chain = self.chain()
        if keep < 1 or len(chain) <= keep:
            return 0
        oldest = chain[keep - 1]
        dropped = chain[keep:]
        oldest["pruned"] = oldest.get("pruned", 0) + len(dropped) + sum(c.get("pruned", 0) for c in dropped)
        oldest["parent"] = None
        self.commits = {c["id"]: c for c in chain[:keep]}
        for c in self.commits.values():
            if c.get("merged") not in self.commits:
                c.pop("merged", None)
        return len(dropped)

    def verify(self) -> list[str]:
        problems = []
        if self.commits and not self.head:
            problems.append("history has no HEAD")
        if self.head and self.head not in self.commits:
            problems.append(f"HEAD points at a missing commit {self.head[:10]}")
        if len(self.ancestors()) != len(self.commits):
            problems.append("history has unreachable commits")
        # A merged-in branch may have a higher sequence number than its
        # merging commit. Check both edge types without relying on order.
        pending = {cid: {c[k] for k in ("parent", "merged") if c.get(k)}
                   for cid, c in self.commits.items()}
        children: dict[str, list[str]] = {}
        for cid, parents in pending.items():
            for parent in parents:
                children.setdefault(parent, []).append(cid)
        ready = [cid for cid, parents in pending.items() if not parents]
        while ready:
            done = ready.pop()
            del pending[done]
            for child in children.get(done, []):
                pending[child].remove(done)
                if not pending[child]:
                    ready.append(child)
        if pending and not children.keys() - self.commits.keys():
            problems.append("cycle in version history")
        checked: set[str] = set()
        for c in self.commits.values():
            if c.get("parent") and c["parent"] not in self.commits:
                problems.append(f"v{c['seq']} has a missing parent")
            if c.get("merged") and c["merged"] not in self.commits:
                problems.append(f"v{c['seq']} has a missing merged commit")
            for path, oid in c["tree"].items():
                if oid in checked:
                    continue
                checked.add(oid)
                try:
                    if sha256(self.get(oid)) != oid:
                        problems.append(f"v{c['seq']} {path}: stored bytes do not match their hash")
                except StrataError as e:
                    problems.append(f"v{c['seq']} {path}: {e}")
        return problems
