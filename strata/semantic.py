"""Diffs and text extraction for slides, paragraphs and workbook cells."""
from __future__ import annotations

import difflib
import re
from typing import Callable, Optional
from xml.etree import ElementTree as ET

from . import excel
from .opc import kind_of, main_part, relationships, rels_of
from .store import is_volatile

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


class Snap:
    """One state of a document: a tree of object ids plus a way to read the bytes."""

    def __init__(self, tree: dict[str, str], read: Callable[[str], Optional[bytes]], label: str):
        self.tree, self.read, self.label = tree, read, label


def _xml(snap: Snap, path: str) -> Optional[ET.Element]:
    data = snap.read(path)
    if not data:
        return None
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        return None


# ------------------------------------------------------------------ PowerPoint

def _dml_paragraphs(root: ET.Element) -> list[str]:
    out = []
    for p in root.iter(A + "p"):
        buf = []
        for el in p.iter():
            if el.tag == A + "t":
                buf.append(el.text or "")
            elif el.tag == A + "br":
                buf.append(" ")
        text = "".join(buf).strip()
        if text:
            out.append(text)
    return out


def _placeholder_type(sp: ET.Element) -> Optional[str]:
    ph = sp.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
    return None if ph is None else ph.get("type", "body")


def slides(snap: Snap) -> list[dict]:
    main = main_part(snap.read)
    root = _xml(snap, main)
    if root is None:
        return []
    targets = {r.id: r.target for r in relationships(snap.read, main)}
    out = []
    for index, el in enumerate(root.iter(P + "sldId"), 1):
        path = targets.get(el.get(R + "id", ""))
        if not path:
            continue
        slide = _xml(snap, path)
        paragraphs = _dml_paragraphs(slide) if slide is not None else []
        title = None
        if slide is not None:
            for sp in slide.iter(P + "sp"):
                if _placeholder_type(sp) in ("title", "ctrTitle"):
                    title = " ".join(_dml_paragraphs(sp)) or None
                    break
        notes: list[str] = []
        look = [snap.tree.get(path), snap.tree.get(rels_of(path))]
        for rel in relationships(snap.read, path):
            if rel.external:
                continue
            if rel.type.endswith("/notesSlide"):
                nroot = _xml(snap, rel.target)
                if nroot is not None:
                    for sp in nroot.iter(P + "sp"):
                        if _placeholder_type(sp) not in ("sldNum", "sldImg", "hdr", "ftr", "dt"):
                            notes.extend(_dml_paragraphs(sp))
            elif not rel.type.endswith("/slideLayout"):
                look.append(snap.tree.get(rel.target))
        out.append({"id": el.get("id"), "index": index, "path": path, "title": title or (paragraphs[0] if paragraphs else None),
                    "paragraphs": paragraphs, "notes": notes, "look": look})
    return out


def _line_ops(a: list[str], b: list[str]) -> list[dict]:
    ops = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        ops += [{"op": "-", "text": t} for t in a[i1:i2]]
        ops += [{"op": "+", "text": t} for t in b[j1:j2]]
    return ops


def _diff_pptx(a: Snap, b: Snap) -> dict:
    sa, sb = slides(a), slides(b)
    by_a = {s["id"]: s for s in sa}
    by_b = {s["id"]: s for s in sb}
    changes = []
    for s in sb:
        old = by_a.get(s["id"])
        if old is None:
            changes.append({"change": "added", "slide": s["index"], "title": s["title"],
                            "text": [{"op": "+", "text": t} for t in s["paragraphs"]]})
            continue
        text = _line_ops(old["paragraphs"], s["paragraphs"])
        notes = _line_ops(old["notes"], s["notes"])
        look = old["look"] != s["look"]
        if text or notes or look:
            entry = {"change": "modified", "slide": s["index"], "title": s["title"], "text": text}
            if notes:
                entry["notes"] = notes
            if look and not text:
                entry["look_only"] = True
            if old["index"] != s["index"]:
                entry["was_slide"] = old["index"]
            changes.append(entry)
    for s in sa:
        if s["id"] not in by_b:
            changes.append({"change": "removed", "was_slide": s["index"], "title": s["title"],
                            "text": [{"op": "-", "text": t} for t in s["paragraphs"]]})
    order_a = [s["id"] for s in sa if s["id"] in by_b]
    order_b = [s["id"] for s in sb if s["id"] in by_a]
    return {"slides": changes, "reordered": order_a != order_b}


def _slide_label(c: dict) -> str:
    n = c.get("slide", c.get("was_slide"))
    title = c.get("title")
    return f"slide {n} “{_clip(title, 32)}”" if title else f"slide {n}"


def _clip(text: Optional[str], n: int) -> str:
    text = re.sub(r"\s+", " ", text or "").strip()
    return text if len(text) <= n else text[: n - 1].rstrip() + "…"


def _numbers(items: list[dict], key: str) -> str:
    nums = [str(c[key]) for c in items]
    return ("slide " if len(nums) == 1 else "slides ") + ", ".join(nums)


def _summary_pptx(d: dict) -> list[str]:
    by = lambda kind: [c for c in d["slides"] if c["change"] == kind]
    edited = [c for c in by("modified") if not c.get("look_only")]
    restyled = [c for c in by("modified") if c.get("look_only")]
    bits = []
    for verb, items, key in (("add", by("added"), "slide"), ("edit", edited, "slide"),
                             ("restyle", restyled, "slide"), ("remove", by("removed"), "was_slide")):
        if len(items) == 1:
            bits.append(f"{verb} {_slide_label(items[0])}")
        elif items:
            bits.append(f"{verb} {_numbers(items, key)}")
    if d["reordered"]:
        bits.append("reorder slides")
    return bits


def _text_pptx(snap: Snap) -> str:
    out = []
    for s in slides(snap):
        out.append(f"# Slide {s['index']}" + (f": {s['title']}" if s["title"] else ""))
        body = s["paragraphs"][1:] if s["paragraphs"] and s["paragraphs"][0] == s["title"] else s["paragraphs"]
        out += body
        out += [f"[notes] {n}" for n in s["notes"]]
        out.append("")
    return "\n".join(out).rstrip() + "\n"


# ------------------------------------------------------------------------ Word

def _walk_paragraphs(el: ET.Element, out: list) -> None:
    for child in el:
        if child.tag == MC + "Fallback":
            continue
        if child.tag == W + "p":
            out.append(child)
        _walk_paragraphs(child, out)


def _paragraph_text(p: ET.Element) -> str:
    buf: list[str] = []

    def rec(el: ET.Element) -> None:
        for child in el:
            tag = child.tag
            if tag == W + "t":
                buf.append(child.text or "")
            elif tag == W + "tab":
                buf.append("\t")
            elif tag in (W + "br", W + "cr"):
                buf.append("\n")
            elif tag in (W + "txbxContent", MC + "Fallback", W + "del", W + "p"):
                continue
            else:
                rec(child)

    rec(p)
    text = "".join(buf).strip()
    style = p.find(f"{W}pPr/{W}pStyle")
    if text and style is not None:
        name = style.get(W + "val", "")
        m = re.fullmatch(r"[Hh]eading\s?(\d)", name)
        if m:
            return "#" * int(m.group(1)) + " " + text
        if name == "Title":
            return "# " + text
    return text


def paragraphs(snap: Snap) -> list[str]:
    root = _xml(snap, main_part(snap.read))
    if root is None:
        return []
    found: list[ET.Element] = []
    _walk_paragraphs(root, found)
    return [t for t in (_paragraph_text(p) for p in found) if t]


def _diff_docx(a: Snap, b: Snap) -> dict:
    pa, pb = paragraphs(a), paragraphs(b)
    hunks = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, pa, pb, autojunk=False).get_opcodes():
        if tag != "equal":
            hunks.append({"paragraph": j1 + 1, "removed": pa[i1:i2], "added": pb[j1:j2]})
    return {"paragraphs": hunks}


def _summary_docx(d: dict) -> list[str]:
    hunks = d["paragraphs"]
    if not hunks:
        return []
    edited = sum(min(len(h["removed"]), len(h["added"])) for h in hunks)
    added = sum(max(0, len(h["added"]) - len(h["removed"])) for h in hunks)
    removed = sum(max(0, len(h["removed"]) - len(h["added"])) for h in hunks)
    words = lambda key: sum(len(t.split()) for h in hunks for t in h[key])
    plural = lambda n: f"{n} paragraph" + ("" if n == 1 else "s")
    bits = [f"{verb} {plural(n)}" for verb, n in (("edit", edited), ("add", added), ("remove", removed)) if n]
    bits[-1] += f" (+{words('added')} −{words('removed')} words)"
    return bits


# ---------------------------------------------------------------------- shared

def diff(a: Snap, b: Snap) -> dict:
    kind = kind_of(b.read)
    result: dict = {"kind": kind, "from": a.label, "to": b.label}
    bits: list[str] = []
    if kind == "pptx":
        result.update(_diff_pptx(a, b))
        bits = _summary_pptx(result)
    elif kind == "docx":
        result.update(_diff_docx(a, b))
        bits = _summary_docx(result)
    elif kind == "xlsx":
        changes, bits = excel.diff(a, b)
        result.update(changes)
    paths = sorted(set(a.tree) | set(b.tree))
    parts = {
        "added": [p for p in paths if p not in a.tree and not is_volatile(p)],
        "removed": [p for p in paths if p not in b.tree and not is_volatile(p)],
        "modified": [p for p in paths if p in a.tree and p in b.tree and a.tree[p] != b.tree[p] and not is_volatile(p)],
    }
    result["parts"] = parts
    touched = sum(len(v) for v in parts.values())
    result["changed"] = touched > 0
    if not bits and touched and kind == "xlsx":
        bits = ["change workbook formatting, cached results or other parts"]
    if not bits and touched:
        bits = [f"change formatting or media ({touched} part{'' if touched == 1 else 's'})"]
    summary = "; ".join(bits)
    result["summary"] = _clip(summary[:1].upper() + summary[1:], 140) if summary else "No changes"
    return result


def text(snap: Snap) -> str:
    kind = kind_of(snap.read)
    if kind == "pptx":
        return _text_pptx(snap)
    if kind == "docx":
        return "\n".join(paragraphs(snap)) + "\n"
    if kind == "xlsx":
        return excel.text(snap)
    return "\n".join(sorted(snap.tree)) + "\n"


def render(d: dict) -> str:
    """Human-readable form of a diff result."""
    if not d["changed"]:
        return f"No changes between {d['from']} and {d['to']}."
    lines = [f"{d['from']} → {d['to']}: {d['summary']}", ""]
    for c in d.get("slides", []):
        n = c.get("slide", c.get("was_slide"))
        head = f"Slide {n}" + (f" “{_clip(c['title'], 60)}”" if c.get("title") else "")
        note = c["change"]
        if c.get("look_only"):
            note = "layout, formatting or media changed"
        if c["change"] == "modified" and c.get("was_slide"):
            note += f", was slide {c['was_slide']}"
        lines.append(f"{head}: {note}")
        lines += [f"  {t['op']} {t['text']}" for t in c.get("text", [])]
        lines += [f"  {t['op']} [notes] {t['text']}" for t in c.get("notes", [])]
    if d.get("reordered"):
        lines.append("Slides were reordered.")
    for h in d.get("paragraphs", []):
        lines.append(f"Paragraph {h['paragraph']}:")
        lines += [f"  - {t}" for t in h["removed"]]
        lines += [f"  + {t}" for t in h["added"]]
    lines += excel.render(d)
    if not any(d.get(k) for k in ("slides", "paragraphs", "sheets", "sheets_reordered")):
        for key in ("added", "removed", "modified"):
            lines += [f"  {key}: {p}" for p in d["parts"][key]]
    return "\n".join(lines).rstrip()
