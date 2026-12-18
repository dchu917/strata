"""Three-way merge of two copies of one document.

Both copies carry their history, so the version they last shared (the base) is
known. Each side's changes since the base are combined:

* PowerPoint, slide by slide. Edits to different slides merge cleanly, and so do
  edits to different shapes on the same slide. Slides added on either side are
  kept, each where its author put it; a slide deleted on one side and left alone
  on the other is deleted.
* Word, block by block (a paragraph or a whole table).
* Any other part (charts, media, styles): whichever side changed it.

When both sides changed the same thing differently, that is a conflict. The
caller decides what to do with conflicts: keep mine, keep theirs, or keep both
(both slides side by side, or both versions of the paragraphs, mine first).

Parts are edited as text, not re-serialized, so everything a tool does not
understand passes through untouched.
"""
from __future__ import annotations

import difflib
import html
import posixpath
import re
from typing import Optional
from xml.etree import ElementTree as ET

from . import opc
from .opc import CONTENT_TYPES, StrataError, relationships, rels_of
from .store import canon_hash, is_volatile

Parts = dict[str, bytes]
KEEP = ("mine", "theirs", "both")

# Parts that apps rewrite on save as a side effect. When both copies changed one,
# keep ours and say so, instead of stopping the merge.
_SOFT = ("word/settings.xml", "word/fontTable.xml", "word/webSettings.xml", "word/styles.xml",
         "word/stylesWithEffects.xml", "word/numbering.xml", "word/theme/", "ppt/presProps.xml",
         "ppt/tableStyles.xml", "ppt/theme/", "ppt/slideLayouts/", "ppt/slideMasters/",
         "ppt/notesMasters/", "ppt/handoutMasters/", "ppt/commentAuthors.xml", "docProps/")
# Relationship targets shared by the whole document; reused, never copied, when present.
_SHARED = ("/slideLayout", "/slideMaster", "/theme", "/notesMaster", "/handoutMaster", "/presProps",
           "/viewProps", "/tableStyles", "/styles", "/stylesWithEffects", "/numbering", "/settings",
           "/fontTable", "/webSettings", "/commentAuthors")
# Relationship targets that belong to exactly one owner, so a copy always gets its own.
_OWNED = ("/notesSlide", "/chart", "/diagramData", "/diagramLayout", "/diagramQuickStyle",
          "/diagramColors", "/diagramDrawing", "/comments", "/oleObject", "/package")


# ------------------------------------------------------------------ small tools

_RSID = re.compile(rb'\s+w:rsid\w*\s*=\s*"[^"]*"')


def _norm(x: Optional[bytes]) -> Optional[bytes]:
    """Compare XML fragments without whitespace between tags or Word's edit-session ids."""
    return None if x is None else re.sub(rb">\s+<", b"><", _RSID.sub(b"", x)).strip()


def _same(path: str, a: Optional[bytes], b: Optional[bytes]) -> bool:
    if a is None or b is None:
        return a is None and b is None
    return a == b or canon_hash(path, a) == canon_hash(path, b)


def _pick(b: Optional[bytes], o: Optional[bytes], t: Optional[bytes]) -> tuple[Optional[bytes], bool, bool]:
    """Three-way choice for one piece: (value, came from theirs, conflict)."""
    nb, no, nt = _norm(b), _norm(o), _norm(t)
    if nt == nb or nt == no:
        return o, False, False
    if no == nb:
        return t, True, False
    return o, False, True


_T = re.compile(rb"<(?:\w+:)?t(?:\s[^>]*)?>([^<]*)</(?:\w+:)?t>")
_PARA = re.compile(rb"<(a|w):p\b[^>]*?(?:/>|>.*?</\1:p>)", re.S)


def _texts(x: Optional[bytes]) -> list[str]:
    out = []
    for m in _PARA.finditer(x or b""):
        t = "".join(html.unescape(s.decode("utf-8", "replace")) for s in _T.findall(m.group(0))).strip()
        if t:
            out.append(t)
    return out


def _clip(text: str, n: int = 40) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    return text if len(text) <= n else text[: n - 1].rstrip() + "…"


# Element scanner: XML here is machine-written, so tags can be found without a full parser,
# and the bytes between them are kept exactly as they were.
_TAG = re.compile(rb"<!--.*?-->|<\?.*?\?>|<!\[CDATA\[.*?\]\]>|<(/?)([\w:.-]+)[^>]*?(/?)>", re.S)


def _local(name: bytes) -> bytes:
    return name.rsplit(b":", 1)[-1]


def _split(data: Optional[bytes], local: bytes) -> Optional[tuple[bytes, list[bytes], bytes]]:
    """(everything before the children, the child elements, everything after) of the
    first element named `local`."""
    if data is None:
        return None
    begin = inner = None
    depth = 0
    for m in _TAG.finditer(data):
        name = m.group(2)
        if name is None:
            continue
        closing, empty = m.group(1) == b"/", m.group(3) == b"/"
        if begin is None:
            if not closing and not empty and _local(name) == local:
                begin, inner, depth = m.start(), m.end(), 1
            continue
        if closing:
            depth -= 1
            if depth == 0:
                return data[:inner], _children(data, inner, m.start()), data[m.start():]
        elif not empty:
            depth += 1
    return None


def _children(data: bytes, lo: int, hi: int) -> list[bytes]:
    spans, depth, begin = [], 0, 0
    for m in _TAG.finditer(data, lo, hi):
        name = m.group(2)
        if name is None:
            continue
        closing, empty = m.group(1) == b"/", m.group(3) == b"/"
        if closing:
            depth -= 1
            if depth == 0:
                spans.append(data[begin:m.end()])
        elif empty:
            if depth == 0:
                spans.append(data[m.start():m.end()])
        else:
            if depth == 0:
                begin = m.start()
            depth += 1
    return spans


def _tag(fragment: bytes) -> bytes:
    m = _TAG.match(fragment)
    return _local(m.group(2)) if m and m.group(2) else b""


_XMLNS = re.compile(rb'\sxmlns:([\w.-]+)\s*=\s*"[^"]*"')


def _add_namespaces(doc: bytes, other: bytes) -> bytes:
    """Declare on `doc`'s root element any namespace prefix that `other` declares and it does not."""
    root = re.search(rb"<(?![?!])[^>]*>", doc)
    other_root = re.search(rb"<(?![?!])[^>]*>", other)
    if not root or not other_root:
        return doc
    have = set(_XMLNS.findall(root.group(0)))
    extra = b"".join(m.group(0) for m in _XMLNS.finditer(other_root.group(0)) if m.group(1) not in have)
    if not extra:
        return doc
    end = root.end() - (2 if root.group(0).endswith(b"/>") else 1)
    return doc[:end] + extra + doc[end:]


def _parses(data: bytes) -> bool:
    try:
        ET.fromstring(data)
        return True
    except ET.ParseError:
        return False


# ------------------------------------------------------- content types and rels

_OVERRIDE = re.compile(rb"<(?:\w+:)?Override\b[^>]*?/>")
_DEFAULT = re.compile(rb"<(?:\w+:)?Default\b[^>]*?/>")


def content_type(parts: Parts, path: str) -> Optional[str]:
    ct = parts.get(CONTENT_TYPES, b"")
    for m in _OVERRIDE.finditer(ct):
        if opc._attr(m.group(0), b"PartName") == "/" + path:
            return opc._attr(m.group(0), b"ContentType")
    ext = posixpath.splitext(path)[1][1:].lower()
    for m in _DEFAULT.finditer(ct):
        if (opc._attr(m.group(0), b"Extension") or "").lower() == ext:
            return opc._attr(m.group(0), b"ContentType")
    return None


def _set_content_type(parts: Parts, path: str, ctype: Optional[str]) -> None:
    if ctype and content_type(parts, path) != ctype:
        parts[CONTENT_TYPES] = opc._add_content_type(
            parts[CONTENT_TYPES], f'Override PartName="/{html.escape(path)}" ContentType="{ctype}"')


_REL_ID = re.compile(rb"\bId\s*=\s*[\"']rId(\d+)[\"']")


def _relative(target: str, owner: str) -> str:
    return posixpath.relpath(target, posixpath.dirname(owner) or ".")


def _add_rel(parts: Parts, owner: str, rel_type: str, target: str, external: bool = False) -> str:
    path = rels_of(owner)
    data = parts.get(path)
    if not data or not opc._CLOSE_RELS_RE.search(data):
        data = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                b"</Relationships>")
    rid = f"rId{max((int(x) for x in _REL_ID.findall(data)), default=0) + 1}"
    where = target if external else _relative(target, owner)
    mode = ' TargetMode="External"' if external else ""
    close = list(opc._CLOSE_RELS_RE.finditer(data))[-1]
    element = (f'<{close.group(1).decode()}Relationship Id="{rid}" Type="{rel_type}" '
               f'Target="{html.escape(where)}"{mode}/>')
    parts[path] = data[:close.start()] + element.encode() + data[close.start():]
    return rid


def _retarget(raw: bytes, target: str) -> bytes:
    value = html.escape(target).encode()
    return re.sub(rb"(\bTarget\s*=\s*)([\"'])[^\"']*\2", lambda m: m.group(1) + b'"' + value + b'"', raw, count=1)


def _reachable(parts: Parts) -> set[str]:
    seen: set[str] = set()
    stack = [""]
    while stack:
        for rel in relationships(parts.get, stack.pop()):
            if not rel.external and rel.target in parts and rel.target not in seen:
                seen.add(rel.target)
                stack.append(rel.target)
    return seen


def _fresh(parts: Parts, path: str) -> str:
    folder, name = posixpath.split(path)
    stem, ext = posixpath.splitext(name)
    stem = stem.rstrip("0123456789") or stem
    n = 1
    while posixpath.join(folder, f"{stem}{n}{ext}") in parts:
        n += 1
    return posixpath.join(folder, f"{stem}{n}{ext}")


class _Copier:
    """Copies parts from their copy into the result, following relationships, and
    renames a part when the result already holds a different part of that name."""

    def __init__(self, src: Parts, dst: Parts):
        self.src, self.dst = src, dst
        self.map: dict[str, str] = {}

    def part(self, path: str, dest: Optional[str] = None, new: bool = False) -> str:
        if path in self.map and dest is None and not new:
            return self.map[path]
        data = self.src[path]
        if dest is None:
            if (not new and path in self.dst and _same(path, self.dst[path], data)
                    and _same(rels_of(path), self.dst.get(rels_of(path)), self.src.get(rels_of(path)))):
                self.map[path] = path
                return path
            dest = path if path not in self.dst else _fresh(self.dst, path)
        self.map[path] = dest
        self.dst[dest] = data
        _set_content_type(self.dst, dest, content_type(self.src, path))
        rels = self.src.get(rels_of(path))
        if rels is None:
            self.dst.pop(rels_of(dest), None)
            return dest
        self.dst[rels_of(dest)] = rels  # reserve the name while children are copied
        for rel in relationships(self.src.get, path):
            if not rel.external:
                rels = rels.replace(rel.raw, _retarget(rel.raw, _relative(self.target(rel), dest)), 1)
        self.dst[rels_of(dest)] = rels
        return dest

    def target(self, rel: opc.Rel) -> str:
        t = rel.target
        if t in self.map:
            return self.map[t]
        if rel.type.endswith(_SHARED) and t in self.dst:
            return t
        if rel.type.endswith("/slide") or t not in self.src:
            return t
        return self.part(t, new=rel.type.endswith(_OWNED))


_R_ATTR = re.compile(rb'(\br:\w+\s*=\s*")([^"]*)(")')


def _import_refs(fragment: bytes, cp: _Copier, src_owner: str, dst_owner: str) -> bytes:
    """Rewrite relationship ids in a fragment taken from their copy so they point at
    the right parts in the result, copying parts over as needed."""
    src = {r.id: r for r in relationships(cp.src.get, src_owner)}

    def swap(m: re.Match) -> bytes:
        rel = src.get(m.group(2).decode())
        if rel is None:
            return m.group(0)
        target = rel.target if rel.external else cp.target(rel)
        for r in relationships(cp.dst.get, dst_owner):
            if r.type == rel.type and r.target == target and r.external == rel.external:
                return m.group(1) + r.id.encode() + m.group(3)
        return m.group(1) + _add_rel(cp.dst, dst_owner, rel.type, target, rel.external).encode() + m.group(3)

    return _R_ATTR.sub(swap, fragment)


# ------------------------------------------------------------------- the merge

class _Merge:
    def __init__(self, base: Parts, ours: Parts, theirs: Parts, keep: Optional[str]):
        self.B, self.O, self.T = base, ours, theirs
        self.R = dict(ours)
        self.cp = _Copier(theirs, self.R)
        self.keep = keep
        self.conflicts: list[dict] = []
        self.notes: list[str] = []

    def conflict(self, where: str, problem: str, mine: list[str], theirs: list[str]) -> str:
        self.conflicts.append({"where": where, "problem": problem, "mine": mine, "theirs": theirs})
        return self.keep or "mine"

    # ---------------------------------------------------------------- any part

    def take(self, path: str) -> None:
        self.R[path] = self.T[path]
        _set_content_type(self.R, path, content_type(self.T, path))
        if path.endswith(".rels"):
            for rel in relationships(self.T.get, opc.owner_of(path)):
                if not rel.external and rel.target not in self.R and rel.target in self.T:
                    self.cp.part(rel.target)

    def other_parts(self, handled) -> None:
        for path in sorted(self.B):
            if path == CONTENT_TYPES or handled(path) or is_volatile(path):
                continue
            b, o, t = self.B[path], self.O.get(path), self.T.get(path)
            if o is None or t is None or _same(path, t, b) or _same(path, t, o):
                continue
            if _same(path, o, b):
                self.take(path)
                continue
            owner = opc.owner_of(path) if path.endswith(".rels") else path
            if owner.startswith(_SOFT):
                self.notes.append(f"{owner} changed in both copies; kept yours")
                continue
            if self.conflict(path, "changed in both copies", [], []) == "theirs":
                self.take(path)

    def collect_garbage(self, before: set[str]) -> None:
        """Remove parts that only the replaced content used."""
        for path in sorted(before - _reachable(self.R)):
            self.R.pop(path, None)
            self.R.pop(rels_of(path), None)
            self.R[CONTENT_TYPES] = opc._drop_override(self.R[CONTENT_TYPES], path)

    # -------------------------------------------------------------- PowerPoint

    def pptx(self, main: str) -> None:
        bl, ol, tl = _slides(self.B), _slides(self.O), _slides(self.T)
        base = {s: p for s, _, p in bl}
        mine = {s: (r, p) for s, r, p in ol}
        theirs = {s: (r, p) for s, r, p in tl}
        rel_types = {r.id: r.type for r in relationships(self.T.get, main)}
        removed: set[str] = set()
        both: dict[str, str] = {}      # our slide id -> their slide to add right after it
        restored: set[str] = set()     # slides we deleted that come back from their copy
        position = {s: i for i, (s, _, _) in enumerate(ol, 1)}

        for sid, bp in base.items():
            o, t = mine.get(sid), theirs.get(sid)
            if o is None and t is None:
                continue
            texts = _texts(self.O[o[1]]) if o else _texts(self.T[t[1]])
            title = _clip(texts[0]) if texts else "untitled"
            where = f"slide {position.get(sid, '?')} “{title}”" if o else f"deleted slide “{title}”"
            sb = _sig(self.B, bp)
            if o is None:
                if _sig(self.T, t[1]) != sb:
                    if self.conflict(where, "you deleted it; they edited it", [], _texts(self.T[t[1]])) != "mine":
                        restored.add(sid)
                continue
            if t is None:
                if _sig(self.O, o[1]) == sb:
                    removed.add(sid)
                elif self.conflict(where, "they deleted it; you edited it", _texts(self.O[o[1]]), []) == "theirs":
                    removed.add(sid)
                continue
            so, st = _sig(self.O, o[1]), _sig(self.T, t[1])
            if st == sb or st == so:
                continue
            if so == sb:
                self.cp.map[t[1]] = o[1]
                self.cp.part(t[1], dest=o[1])
                continue
            if self.merge_slide(bp, o[1], t[1]):
                continue
            choice = self.conflict(where, "edited in both copies", _texts(self.O[o[1]]), _texts(self.T[t[1]]))
            if choice == "theirs":
                self.cp.map[t[1]] = o[1]
                self.cp.part(t[1], dest=o[1])
            elif choice == "both":
                both[sid] = t[1]

        # Order: ours, unless only they reordered the slides you both still have.
        order = [s for s, _, _ in ol if s not in removed]
        common = [s for s in base if s in mine and s in theirs and s not in removed]
        if [s for s, _, _ in ol if s in common] == common and [s for s, _, _ in tl if s in common] != common:
            moved = iter([s for s, _, _ in tl if s in common])
            order = [next(moved) if s in common else s for s in order]
        entries: list[tuple[str, str]] = [("o", s) for s in order]
        for sid, tp in both.items():
            entries.insert(entries.index(("o", sid)) + 1, ("x", sid))
        theirs_order = [s for s, _, _ in tl]
        for i, sid in enumerate(theirs_order):
            if sid in base and sid not in restored:
                continue
            at = 0
            for prev in reversed(theirs_order[:i]):
                key = ("t", prev) if (prev not in base or prev in restored) else ("o", prev)
                if key in entries:
                    at = entries.index(key) + 1
                    break
            # Slides you added at the same spot come first, then theirs.
            while at < len(entries) and entries[at][0] == "o" and entries[at][1] not in base:
                at += 1
            entries.insert(at, ("t", sid))

        pres_rels = rels_of(main)
        by_rid = {r.id: r for r in relationships(self.R.get, main)}
        for sid in removed:
            self.R[pres_rels] = self.R[pres_rels].replace(by_rid[mine[sid][0]].raw, b"", 1)
        next_id = max([int(s) for s in (*base, *mine, *theirs) if s.isdigit()] + [255]) + 1
        final: list[tuple[str, str]] = []
        for side, sid in entries:
            if side == "o":
                final.append((sid, mine[sid][0]))
                continue
            rid, tp = theirs[sid]
            rel_type = rel_types.get(rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide")
            copied = self.cp.part(tp, new=True)
            final.append((str(next_id), _add_rel(self.R, main, rel_type, copied)))
            next_id += 1
        self.R[main] = _update_sections(_write_slide_list(self.R[main], final), [s for s, _ in final])
        if _norm(_mask(self.T[main])) != _norm(_mask(self.B[main])) and _norm(_mask(self.O[main])) != _norm(_mask(self.T[main])):
            self.notes.append("their copy changed presentation-wide settings (such as slide size); kept yours")

    def merge_slide(self, bp: str, op: str, tp: str) -> bool:
        """Both sides edited one slide: merge shape by shape. False if they touched the same shape."""
        sb, so, st = (_split(x, b"spTree") for x in (self.B[bp], self.O[op], self.T[tp]))
        if not (sb and so and st):
            return False
        head, head_theirs, c1 = _pick(sb[0], so[0], st[0])
        tail, tail_theirs, c2 = _pick(sb[2], so[2], st[2])
        if c1 or c2:
            return False
        nb, no, nt = (_notes_of(p, x) for p, x in ((self.B, bp), (self.O, op), (self.T, tp)))
        notes, notes_theirs, c3 = _pick(nb[1], no[1], nt[1])
        if c3:
            return False
        shapes = _merge_keyed(_keyed(sb[1]), _keyed(so[1]), _keyed(st[1]))
        if shapes is None:
            return False

        self.cp.map.setdefault(tp, op)
        used = {int(x) for f, theirs in shapes if not theirs for x in _CNVPR_ID.findall(f)}
        body = []
        for fragment, theirs in shapes:
            if theirs:
                fragment = _renumber(_import_refs(fragment, self.cp, tp, op), used)
            body.append(fragment)
        if head_theirs:
            head = _import_refs(head, self.cp, tp, op)
        if tail_theirs:
            tail = _import_refs(tail, self.cp, tp, op)
        merged = _add_namespaces(head + b"".join(body) + tail, self.T[tp])
        if not _parses(merged):
            return False
        self.R[op] = merged
        if notes_theirs and nt[0]:
            if no[0]:
                self.cp.part(nt[0], dest=no[0])
            else:
                _add_rel(self.R, op, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
                         self.cp.part(nt[0], new=True))
        return True

    # -------------------------------------------------------------------- Word

    def docx(self, main: str) -> None:
        sb, so, st = (_split(x.get(main), b"body") for x in (self.B, self.O, self.T))
        if not (sb and so and st):  # no body element to merge by: treat it as one piece
            b, o, t = self.B.get(main), self.O[main], self.T[main]
            if _same(main, t, b) or _same(main, t, o):
                return
            if _same(main, o, b) or self.conflict("the document body", "changed in both copies",
                                                  _texts(o), _texts(t)) == "theirs":
                self.cp.part(main, dest=main)
            return
        head, head_theirs, c1 = _pick(sb[0], so[0], st[0])
        tail, tail_theirs, c2 = _pick(sb[2], so[2], st[2])
        if c1 or c2:
            self.notes.append("document settings outside the body changed in both copies; kept yours")
        self.cp.map.setdefault(main, main)
        used = {int(x) for f in so[1] for x in _DOCPR_ID.findall(f)}

        def theirs(fragment: bytes) -> bytes:
            return _renumber_docpr(_import_refs(fragment, self.cp, main, main), used)

        body: list[bytes] = []
        for op in _diff3([_norm(x) for x in sb[1]], [_norm(x) for x in so[1]], [_norm(x) for x in st[1]]):
            if op[0] == "o":
                body.append(so[1][op[1]])
            elif op[0] == "t":
                body.append(theirs(st[1][op[1]]))
            else:
                _, (o1, o2), (t1, t2), (b1, b2) = op
                mine_chunk, theirs_chunk = so[1][o1:o2], st[1][t1:t2]
                near = (_texts(b"".join(sb[1][b1:b2])) or _texts(b"".join(mine_chunk)) or [""])[0]
                choice = self.conflict(f"paragraphs near “{_clip(near)}”", "edited in both copies",
                                       _texts(b"".join(mine_chunk)), _texts(b"".join(theirs_chunk)))
                if choice in ("mine", "both"):
                    body += mine_chunk
                if choice in ("theirs", "both"):
                    body += [theirs(f) for f in theirs_chunk if choice == "theirs" or _tag(f) != b"sectPr"]
        if head_theirs:
            head = _import_refs(head, self.cp, main, main)
        if tail_theirs:
            tail = _import_refs(tail, self.cp, main, main)
        merged = _add_namespaces(head + b"".join(body) + tail, self.T[main])
        if not _parses(merged):
            raise StrataError("the merged document came out malformed; nothing was written")
        self.R[main] = merged


# --------------------------------------------------------- PowerPoint helpers

def _slide_block(data: bytes) -> Optional[re.Match]:
    m = re.search(rb"<(\w+:)?presentation\b", data)
    pre = re.escape(m.group(1) or b"") if m else b""
    return re.search(rb"<" + pre + rb"sldIdLst\b[^>]*?(?:/>|>.*?</" + pre + rb"sldIdLst\s*>)", data, re.S)


_SID = re.compile(rb'(?<![:\w])id\s*=\s*"(\d+)"')
_RID = re.compile(rb'\b\w+:id\s*=\s*"([^"]*)"')


def _slides(parts: Parts) -> list[tuple[str, str, str]]:
    """(slide id, relationship id, part path) for each slide, in order."""
    main = opc.main_part(parts.get)
    block = _slide_block(parts.get(main, b""))
    if not block:
        return []
    targets = {r.id: r.target for r in relationships(parts.get, main)}
    out = []
    for e in re.finditer(rb"<(?:\w+:)?sldId\b[^>]*?/?>", block.group(0)):
        sid, rid = _SID.search(e.group(0)), _RID.search(e.group(0))
        if sid and rid and rid.group(1).decode() in targets:
            out.append((sid.group(1).decode(), rid.group(1).decode(), targets[rid.group(1).decode()]))
    return out


def _sig(parts: Parts, path: str) -> list:
    """What a slide looks like: its XML plus what it points at."""
    out: list = [canon_hash(path, parts.get(path, b""))]
    for r in sorted(relationships(parts.get, path), key=lambda r: r.id):
        if r.external or r.type.endswith(("/slideLayout", "/slide")):
            value = r.target
        else:
            value = canon_hash(r.target, parts.get(r.target, b""))
        out.append((r.id, r.type.rsplit("/", 1)[-1], value))
    return out


def _notes_of(parts: Parts, slide: str) -> tuple[Optional[str], Optional[bytes]]:
    for r in relationships(parts.get, slide):
        if r.type.endswith("/notesSlide") and not r.external:
            return r.target, parts.get(r.target)
    return None, None


_CNVPR_ID = re.compile(rb'<(?:\w+:)?cNvPr\b[^>]*?(?<![:\w])id\s*=\s*"(\d+)"')


def _keyed(fragments: list[bytes]) -> dict[str, bytes]:
    """Shapes keyed by shape id (the group header elements by tag name)."""
    out: dict[str, bytes] = {}
    for f in fragments:
        m = _CNVPR_ID.search(f)
        key = m.group(1).decode() if m else "#" + _tag(f).decode()
        while key in out:
            key += "'"
        out[key] = f
    return out


def _merge_keyed(b: dict, o: dict, t: dict) -> Optional[list[tuple[bytes, bool]]]:
    """Shape-level three-way merge. None when both sides changed the same shape."""
    out: list[tuple[str, bytes, bool]] = []
    for k, of in o.items():
        bf, tf = b.get(k), t.get(k)
        if bf is None:
            out.append((k, of, False))
        elif tf is None:
            if _norm(of) != _norm(bf):
                return None  # they deleted a shape you edited
        else:
            value, theirs, conflict = _pick(bf, of, tf)
            if conflict:
                return None
            out.append((k, value, theirs))
    for k, bf in b.items():
        if k not in o and k in t and _norm(t[k]) != _norm(bf):
            return None  # you deleted a shape they edited
    keys = list(t)
    for i, k in enumerate(keys):
        if k in b or (k in o and _norm(o[k]) == _norm(t[k])):
            continue
        at = len(out)
        for prev in reversed(keys[:i]):
            hit = next((j for j, e in enumerate(out) if e[0] == prev), None)
            if hit is not None:
                at = hit + 1
                break
        out.insert(at, (k + "+theirs", t[k], True))
    return [(f, theirs) for _, f, theirs in out]


def _renumber(fragment: bytes, used: set[int]) -> bytes:
    """Give shapes from their copy new ids where ours already uses them."""
    def swap(m: re.Match) -> bytes:
        n = int(m.group(2))
        if n in used:
            n = max(used) + 1
        used.add(n)
        return m.group(1) + str(n).encode() + m.group(3)
    return re.sub(rb'(<(?:\w+:)?cNvPr\b[^>]*?(?<![:\w])id\s*=\s*")(\d+)(")', swap, fragment)


def _write_slide_list(data: bytes, slides: list[tuple[str, str]]) -> bytes:
    m = re.search(rb"<(\w+:)?presentation\b", data)
    pre = (m.group(1) or b"") if m else b""
    r = re.search(rb'xmlns:(\w+)\s*=\s*"http://schemas.openxmlformats.org/officeDocument/2006/relationships"', data)
    rpre = (r.group(1) if r else b"r") + b":"
    items = b"".join(b'<%ssldId id="%s" %sid="%s"/>' % (pre, s.encode(), rpre, rid.encode()) for s, rid in slides)
    block = b"<%ssldIdLst>%s</%ssldIdLst>" % (pre, items, pre) if slides else b""
    old = _slide_block(data)
    if old:
        return data[:old.start()] + block + data[old.end():]
    anchor = re.search(rb"<" + re.escape(pre) + rb"(?:sldSz|notesSz)\b", data)
    if anchor and block:
        return data[:anchor.start()] + block + data[anchor.start():]
    return data


_SECTION = re.compile(rb"(<(\w+:)?section\b[^>]*>)(.*?)(</\2section\s*>)", re.S)
_SECTION_LIST = re.compile(rb"<(\w+:)?sldIdLst\b[^>]*?(?:/>|>.*?</\1sldIdLst\s*>)", re.S)


def _update_sections(data: bytes, order: list[str]) -> bytes:
    """Keep PowerPoint sections in step with the slide list: drop deleted slides and
    put new ones in the section of the slide before them."""
    lst = re.search(rb"<(\w+:)?sectionLst\b.*?</\1sectionLst\s*>", data, re.S)
    if not lst:
        return data
    sections = list(_SECTION.finditer(data, lst.start(), lst.end()))
    if not sections:
        return data
    member = {}
    for i, m in enumerate(sections):
        for sid in re.findall(rb'<(?:\w+:)?sldId\b[^>]*?(?<![:\w])id\s*=\s*"(\d+)"', m.group(3)):
            member[sid.decode()] = i
    groups: list[list[str]] = [[] for _ in sections]
    current = 0
    for sid in order:
        current = member.get(sid, current)
        groups[current].append(sid)
    for i in range(len(sections) - 1, -1, -1):
        m = sections[i]
        pre = m.group(2) or b""
        items = b"".join(b'<%ssldId id="%s"/>' % (pre, s.encode()) for s in groups[i])
        new_list = b"<%ssldIdLst>%s</%ssldIdLst>" % (pre, items, pre)
        inner = m.group(3)
        inner = _SECTION_LIST.sub(lambda _: new_list, inner, count=1) if _SECTION_LIST.search(inner) else new_list + inner
        data = data[:m.start(3)] + inner + data[m.end(3):]
    return data


def _mask(data: bytes) -> bytes:
    """presentation.xml without the parts the slide merge rewrites itself."""
    block = _slide_block(data)
    if block:
        data = data[:block.start()] + data[block.end():]
    return re.sub(rb"<(\w+:)?sectionLst\b.*?</\1sectionLst\s*>", b"", data, flags=re.S)


# --------------------------------------------------------------- Word helpers

_DOCPR_ID = re.compile(rb'<(?:\w+:)?docPr\b[^>]*?(?<![:\w])id\s*=\s*"(\d+)"')


def _renumber_docpr(fragment: bytes, used: set[int]) -> bytes:
    def swap(m: re.Match) -> bytes:
        n = int(m.group(2))
        if n in used:
            n = max(used) + 1
        used.add(n)
        return m.group(1) + str(n).encode() + m.group(3)
    return re.sub(rb'(<(?:\w+:)?docPr\b[^>]*?(?<![:\w])id\s*=\s*")(\d+)(")', swap, fragment)


def _diff3(b: list, o: list, t: list) -> list:
    """Three-way merge of sequences. Yields ("o", i), ("t", j) and
    ("c", (o1, o2), (t1, t2), (b1, b2)) for conflicting stretches."""
    def match(x: list, y: list) -> list[Optional[int]]:
        m: list[Optional[int]] = [None] * len(x)
        for i, j, n in difflib.SequenceMatcher(None, x, y, autojunk=False).get_matching_blocks():
            for k in range(n):
                m[i + k] = j + k
        return m

    mo, mt = match(b, o), match(b, t)
    stable = [i for i in range(len(b)) if mo[i] is not None and mt[i] is not None] + [len(b)]
    out: list = []
    pb = po = pt = 0
    for i in stable:
        oi = mo[i] if i < len(b) else len(o)
        ti = mt[i] if i < len(b) else len(t)
        bc, oc, tc = b[pb:i], o[po:oi], t[pt:ti]
        if oc == tc or tc == bc:
            out += [("o", k) for k in range(po, oi)]
        elif oc == bc:
            out += [("t", k) for k in range(pt, ti)]
        elif (len(bc) == len(oc) == len(tc) and
              all(mo[pb + k] in (None, po + k) and mt[pb + k] in (None, pt + k)
                  and (mine == base or theirs == base or mine == theirs)
                  for k, (base, mine, theirs) in enumerate(zip(bc, oc, tc)))):
            # Adjacent edits have no unchanged paragraph between them to serve
            # as an anchor. Combine only aligned, unambiguous replacements.
            out += [("t", pt + k) if mine == base else ("o", po + k)
                    for k, (base, mine) in enumerate(zip(bc, oc))]
        else:
            out.append(("c", (po, oi), (pt, ti), (pb, i)))
        if i < len(b):
            out.append(("o", oi))
        pb, po, pt = i + 1, oi + 1, ti + 1
    return out


# ------------------------------------------------------------------ entry point

def merge(base: Parts, ours: Parts, theirs: Parts, keep: Optional[str] = None) -> tuple[Parts, list[dict], list[str]]:
    """Combine two copies that both descend from `base`.

    Returns (merged parts, conflicts, notes). Conflicts are settled by `keep`
    ("mine", "theirs" or "both"); with keep=None they are settled as "mine" and the
    caller is expected not to write the result."""
    if keep not in (None, *KEEP):
        raise StrataError(f"--keep must be one of {', '.join(KEEP)}")
    main = opc.main_part(ours.get)
    kind = opc.kind_of(ours.get)
    m = _Merge(base, ours, theirs, keep)
    if kind == "xlsx":
        from . import excel_merge
        return excel_merge.merge(m)
    before = _reachable(ours)
    if kind == "pptx":
        m.pptx(main)
        handled = lambda p: p in (main, rels_of(main)) or p.startswith(("ppt/slides/", "ppt/notesSlides/"))
    elif kind == "docx":
        m.docx(main)
        handled = lambda p: p in (main, rels_of(main))
    else:
        handled = lambda p: False
    m.other_parts(handled)
    m.collect_garbage(before)
    return m.R, m.conflicts, m.notes
