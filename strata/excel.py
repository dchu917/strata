"""Read workbook relationships and compare cell contents without evaluating formulas."""
from __future__ import annotations

import re
from xml.etree import ElementTree as ET

from . import opc


def address(ref: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]{1,3})([1-9][0-9]{0,6})", ref)
    if not m:
        raise opc.StrataError(f"invalid worksheet address {ref!r}")
    col = 0
    for letter in m[1]:
        col = 26 * col + ord(letter) - 64
    return int(m[2]), col


def column(i: int) -> str:
    name = ""
    while i:
        i, rem = divmod(i - 1, 26)
        name = chr(65 + rem) + name
    return name


def _xml(read, path):
    try:
        return ET.fromstring(read(path) or b"")
    except ET.ParseError as e:
        raise opc.StrataError(f"missing or invalid workbook part {path}") from e


def string(el):
    # Ignore phonetic annotations, which also contain text nodes.
    return "".join(t.text or "" for node in el for t in (
        [node] if node.tag.endswith("}t") else node.findall("{*}t") if node.tag.endswith("}r") else []))


class Workbook:
    def __init__(self, read):
        self.read = read
        self.main = opc.main_part(read)
        rels = {r.id: r for r in opc.relationships(read, self.main) if not r.external}
        self.sst = next((r.target for r in rels.values() if r.type.endswith("/sharedStrings")), None)
        self.strings = [string(si) for si in _xml(read, self.sst).findall("{*}si")] if self.sst else []
        self.sheets = {}
        for el in _xml(read, self.main).findall("{*}sheets/{*}sheet"):
            rid = next((v for k, v in el.attrib.items() if k.endswith("}id")), None)
            if rid not in rels:
                raise opc.StrataError("missing worksheet relationship")
            self.sheets[el.get("name")] = (el.get("sheetId"), rels[rid].target, el.get("state", "visible"))

    def cells(self, name):
        path = self.sheets[name][1]
        result = {}
        rownum = 0
        for row in _xml(self.read, path).findall("{*}sheetData/{*}row"):
            rownum = int(row.get("r", rownum + 1))
            col = 0
            for cell in row.findall("{*}c"):
                ref = cell.get("r") or f"{column(col + 1)}{rownum}"
                _, col = address(ref)
                value = cell.findtext("{*}v")
                kind = cell.get("t", "n")
                formula = cell.find("{*}f")
                if formula is not None:
                    # Cached values depend on the last recalculation.
                    kind = "formula"
                    value = "=" + (formula.text or f"[{formula.get('t', 'formula')} {formula.get('si', '')}]")
                elif kind == "s":
                    if not value or not value.isdecimal() or int(value) >= len(self.strings):
                        raise opc.StrataError(f"bad shared string in {name}!{ref}")
                    kind, value = "string", self.strings[int(value)]
                elif kind == "inlineStr":
                    node = cell.find("{*}is")
                    kind, value = "string", string(node) if node is not None else ""
                elif kind == "b":
                    value = "TRUE" if value in ("1", "true") else "FALSE"
                elif kind == "str":
                    kind = "string"
                style = cell.get("s", "0")
                if value is not None or style != "0":
                    result[ref] = {"type": kind, "value": value, "style": style}
        return result


def display(cell):
    if cell is None:
        return "(empty)"
    value = cell["value"]
    if value is None:
        return "(blank)"
    if cell["type"] == "string":
        return repr(value)
    return str(value)


def text(snap):
    book = Workbook(snap.read)
    lines = []
    for name, (_, _, state) in book.sheets.items():
        lines.append(f"# {name}" + (f" [{state}]" if state != "visible" else ""))
        lines.extend(f"{ref}\t{display(cell)}" for ref, cell in book.cells(name).items())
    return "\n".join(lines) + "\n"


def diff(a, b):
    old, new = Workbook(a.read), Workbook(b.read)
    removed = {v[0]: n for n, v in old.sheets.items() if n not in new.sheets}
    changes, bits, matched = [], [], []
    for name, (sid, path, state) in new.sheets.items():
        prior = name if name in old.sheets else removed.pop(sid, None)
        if prior is None:
            changes.append({"sheet": name, "change": "added"})
            bits.append(f"add sheet {name}")
            continue
        matched.append(prior)
        _, oldpath, oldstate = old.sheets[prior]
        entry = {"sheet": name, "change": "modified", "cells": []}
        if prior != name:
            entry["was_sheet"] = prior
            bits.append(f"rename {prior} to {name}")
        if state != oldstate:
            entry.update(was_state=oldstate, state=state)
            bits.append(f"make {name} {state}")
        if a.tree.get(oldpath) != b.tree.get(path) or old.strings != new.strings:
            left, right = old.cells(prior), new.cells(name)
            for ref in sorted(left.keys() | right.keys(), key=address):
                before, after = left.get(ref), right.get(ref)
                if before != after:
                    entry["cells"].append({"address": ref, "before": before, "after": after})
            cells = entry["cells"]
            if cells:
                bits.append(f"edit {name}!{cells[0]['address']}" if len(cells) == 1
                            else f"edit {len(cells)} cells in {name}")
        if entry["cells"] or prior != name or oldstate != state:
            changes.append(entry)
    for name in removed.values():
        changes.append({"sheet": name, "change": "removed"})
        bits.append(f"remove sheet {name}")
    reordered = matched != [n for n in old.sheets if n not in removed.values()]
    if reordered:
        bits.append("reorder worksheets")
    return {"sheets": changes, "sheets_reordered": reordered}, bits


def render(d):
    lines = []
    for sheet in d.get("sheets", []):
        name = sheet["sheet"]
        if sheet["change"] != "modified":
            lines.append(f"Sheet {name}: {sheet['change']}")
        if "was_sheet" in sheet:
            lines.append(f"Sheet {sheet['was_sheet']} → {name}")
        if "state" in sheet:
            lines.append(f"{name}: {sheet['was_state']} → {sheet['state']}")
        for change in sheet.get("cells", []):
            left, right = change["before"], change["after"]
            line = f"{name}!{change['address']}: {display(left)} → {display(right)}"
            if left and right and left["style"] != right["style"]:
                line += f" (style {left['style']} → {right['style']})"
            lines.append(line)
    if d.get("sheets_reordered"):
        lines.append("Worksheets were reordered.")
    return lines
