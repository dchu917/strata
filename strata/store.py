"""The history store: commits, trees and content-addressed objects in one pack.

The pack is itself a ZIP file:

    strata.json        {"format": 1, "head": "<commit id>"}
    commits.json       list of commits, oldest first, trees stored as deltas
    canon.json         {object id: canonical hash} for XML objects
    objects/<sha256>   the raw bytes of one part at one point in time
"""
from __future__ import annotations

import hashlib
import io
import json
import re
import zipfile
from datetime import datetime, timezone
from typing import Optional
from xml.etree import ElementTree as ET

from .opc import StrataError

FORMAT = 1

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

    # ------------------------------------------------------------- load / save

    @classmethod
    def from_pack(cls, data: bytes) -> "History":
        h = cls()
        try:
            h._zip = zipfile.ZipFile(io.BytesIO(data))
            meta = json.loads(h._zip.read("strata.json"))
            stored = json.loads(h._zip.read("commits.json"))
            h.canon = json.loads(h._zip.read("canon.json"))
        except (zipfile.BadZipFile, KeyError, ValueError) as e:
            raise StrataError(f"the embedded history is damaged ({e})") from e
        if meta.get("format", 0) > FORMAT:
            raise StrataError(f"history format {meta['format']} is newer than this version of strata")
        for c in stored:
            c = dict(c)
            delta = c.pop("delta", None)
            if delta is not None:
                tree = dict(h.commits[c["parent"]]["tree"])
                for p in delta.get("del", []):
                    tree.pop(p, None)
                tree.update(delta.get("set", {}))
                c["tree"] = tree
            h.commits[c["id"]] = c
        h.head = meta.get("head")
        return h

    def to_pack(self) -> bytes:
        ordered = sorted(self.commits.values(), key=lambda c: c["seq"])
        used: dict[str, str] = {}
        stored = []
        for c in ordered:
            for p, o in c["tree"].items():
                used.setdefault(o, p)
            parent = self.commits.get(c.get("parent") or "")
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
            z.writestr("strata.json", json.dumps({"format": FORMAT, "head": self.head}))
            z.writestr("commits.json", json.dumps(stored))
            z.writestr("canon.json", json.dumps({o: c for o, c in self.canon.items() if o in used}))
            for oid, path in used.items():
                kind = zipfile.ZIP_STORED if path.lower().endswith(_STORED_EXT) else zipfile.ZIP_DEFLATED
                z.writestr("objects/" + oid, self.get(oid), compress_type=kind)
        return buf.getvalue()

    # ----------------------------------------------------------------- objects

    def get(self, oid: str) -> bytes:
        if oid in self._new:
            return self._new[oid]
        if self._zip is not None:
            try:
                return self._zip.read("objects/" + oid)
            except KeyError:
                pass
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
               auto: bool = False, kind: str = "commit", force: bool = False) -> Optional[dict]:
        tree, new = self.snapshot_tree(parts)
        parent = self.commits.get(self.head or "")
        if parent and not force and not tree_differs(parent["tree"], tree):
            return None
        self._new.update(new)
        seq = parent["seq"] + 1 if parent else 1
        time = time or now_iso()
        cid = sha256(json.dumps([self.head, sorted(tree.items()), author, time, seq]).encode())
        commit = {"id": cid, "seq": seq, "parent": self.head, "tree": tree, "author": author,
                  "message": message, "time": time, "auto": auto, "kind": kind}
        self.commits[cid] = commit
        self.head = cid
        return commit

    def chain(self, start: Optional[str] = None) -> list[dict]:
        """Commits from `start` (default HEAD) back to the oldest one kept."""
        out, cid = [], start or self.head
        while cid and cid in self.commits:
            out.append(self.commits[cid])
            cid = self.commits[cid].get("parent")
        return out

    def contains(self, cid: Optional[str]) -> bool:
        return cid is None or any(c["id"] == cid for c in self.chain())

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
        hits = [c for c in chain if c["id"].startswith(rev.lower())] if len(rev) >= 4 else []
        if len(hits) == 1:
            return hits[0]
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
        return len(dropped)

    def verify(self) -> list[str]:
        problems = []
        if self.head and self.head not in self.commits:
            problems.append(f"HEAD points at a missing commit {self.head[:10]}")
        checked: set[str] = set()
        for c in self.commits.values():
            if c.get("parent") and c["parent"] not in self.commits:
                problems.append(f"v{c['seq']} has a missing parent")
            for path, oid in c["tree"].items():
                if oid in checked:
                    continue
                checked.add(oid)
                try:
                    if sha256(self.get(oid)) != oid:
                        problems.append(f"v{c['seq']} {path}: stored bytes do not match their hash")
                except StrataError:
                    problems.append(f"v{c['seq']} {path}: object is missing")
        return problems
