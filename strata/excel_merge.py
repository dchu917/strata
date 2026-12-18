"""Conservative three-way merge of ordinary Excel cells at fixed addresses.

Keep unknown parts and namespace declarations. Never mix incompatible workbook
layouts, indexed styles, linked cell groups or table structures by guessing.
"""
from __future__ import annotations

from xml.dom import minidom
from xml.etree import ElementTree as ET

from . import excel, opc
from .store import is_volatile

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


class _Structural(Exception):
    pass


def _children(node, tag=None):
    return [n for n in node.childNodes if n.nodeType == n.ELEMENT_NODE and
            (tag is None or n.localName == tag)]


def _first(node, tag):
    return next(iter(_children(node, tag)), None)


def _root(data):
    return minidom.parseString(data).documentElement


def _bytes(root):
    return root.toxml(encoding="utf-8")


def _new(parent, tag):
    name = f"{parent.prefix}:{tag}" if parent.prefix else tag
    return parent.ownerDocument.createElementNS(_NS, name)


def _layout(parts, book):
    # Everything outside the cell grid must stay compatible. Shared string
    # indexes are local to each copy and are expanded before comparison.
    ignored = {book.sst, *(path for _, path, _ in book.sheets.values())}
    return {p: data for p, data in parts.items() if p not in ignored and not is_volatile(p)}


def _normalize(cell, strings):
    if cell.hasAttribute("cm") or cell.hasAttribute("vm"):
        raise _Structural("linked cell metadata")
    f = _first(cell, "f")
    v = _first(cell, "v")
    if f is not None:
        if f.getAttribute("t") not in ("", "normal"):
            raise _Structural("grouped, array or data table formulas")
        if v is not None:
            cell.removeChild(v)
        if cell.hasAttribute("t"):
            cell.removeAttribute("t")
    elif cell.getAttribute("t") == "s":
        index = v.firstChild.data if v is not None and v.firstChild else ""
        if not index.isdecimal() or int(index) >= len(strings):
            raise opc.StrataError("invalid shared string index during merge")
        si = strings[int(index)]
        inline = _new(cell, "is")
        # A string table can declare different prefixes from the sheet.
        for attr in si.ownerDocument.documentElement.attributes.values():
            if attr.name == "xmlns" or attr.name.startswith("xmlns:"):
                inline.setAttribute(attr.name, attr.value)
        for child in si.childNodes:
            inline.appendChild(cell.ownerDocument.importNode(child, True))
        cell.replaceChild(inline, v)
        cell.setAttribute("t", "inlineStr")


class _Grid:
    def __init__(self, data, strings):
        self.root = _root(data)
        self.grid = _first(self.root, "sheetData")
        if self.grid is None or self.root.namespaceURI != _NS:
            raise _Structural("unsupported worksheet structure")
        self.rows, self.cells = {}, {}
        merges = _first(self.root, "mergeCells")
        self.spans = []
        if merges is not None:
            for group in _children(merges, "mergeCell"):
                start, _, end = group.getAttribute("ref").partition(":")
                if end:
                    self.spans.append((excel.address(start), excel.address(end)))
        self.dim = _first(self.root, "dimension")
        if self.dim is not None:
            self.dim.setAttribute("ref", "A1")
        for row in _children(self.grid):
            if row.localName != "row" or not row.getAttribute("r").isdecimal():
                raise _Structural("implicit row addresses")
            num = int(row.getAttribute("r"))
            if num in self.rows:
                raise opc.StrataError("duplicate row in worksheet")
            if row.hasAttribute("spans"):
                row.removeAttribute("spans")
            self.rows[num] = row
            for cell in _children(row):
                ref = cell.getAttribute("r")
                if cell.localName != "c" or not ref or excel.address(ref)[0] != num or ref in self.cells:
                    raise _Structural("ambiguous cell addresses")
                _normalize(cell, strings)
                self.cells[ref] = cell
                row.removeChild(cell)
            self.grid.removeChild(row)
        self.layout = (_bytes(self.root), {r: _bytes(row) for r, row in self.rows.items()
                                           if row.attributes.length > 1})

    def rebuild(self, selected):
        doc = self.root.ownerDocument
        last_row = last_col = 1
        for ref in sorted(selected, key=excel.address):
            num, col = excel.address(ref)
            last_row, last_col = max(last_row, num), max(last_col, col)
            if num not in self.rows:
                row = _new(self.grid, "row")
                row.setAttribute("r", str(num))
                self.rows[num] = row
            self.rows[num].appendChild(doc.importNode(selected[ref], True))
        for n in sorted(self.rows):
            row = self.rows[n]
            if row.attributes.length > 1 or row.hasChildNodes():
                self.grid.appendChild(row)
        if self.dim is not None:
            self.dim.setAttribute("ref", f"A1:{excel.column(last_col)}{last_row}")
        data = _bytes(self.root)
        try:
            ET.fromstring(data)
        except ET.ParseError as e:
            raise _Structural("incompatible XML namespaces") from e
        return data


def _label(cell):
    if cell is None:
        return "(empty)"
    formula = _first(cell, "f")
    def text(node):
        return "".join(n.data if n.nodeType in (n.TEXT_NODE, n.CDATA_SECTION_NODE) else text(n)
                       for n in node.childNodes)
    value = text(formula or cell)
    return ("=" if formula else "") + value + (" [style " + cell.getAttribute("s") + "]"
                                              if cell.hasAttribute("s") else "")


def _merge_cells(m, name, grids):
    base, mine, theirs = grids
    if base.layout != mine.layout or base.layout != theirs.layout:
        raise _Structural(f"layout changes on {name}")
    selected = {}
    for ref in sorted(base.cells.keys() | mine.cells.keys() | theirs.cells.keys(), key=excel.address):
        cells = [g.cells.get(ref) for g in grids]
        b, o, t = [_bytes(c) if c is not None else None for c in cells]
        if b != o or b != t:
            row, col = excel.address(ref)
            for (r, c), (last_r, last_c) in base.spans:
                if r <= row <= last_r and c <= col <= last_c and (r, c) != (row, col):
                    raise _Structural(f"{name}!{ref} is hidden inside a merged range")
        pick = 1
        if t != b and t != o:
            if o == b:
                pick = 2
            else:
                choice = m.conflict(f"{name}!{ref}", "cell changed in both copies",
                                    [_label(cells[1])], [_label(cells[2])])
                if choice == "theirs":
                    pick = 2
        if cells[pick] is not None:
            selected[ref] = cells[pick]
    return mine.rebuild(selected)


def _review_sheet(m, book, workbook):
    from .merging import _add_rel, _set_content_type
    names = {n.casefold() for n in book.sheets}
    name = "Strata conflicts"
    n = 1
    while name.casefold() in names:
        n += 1
        name = f"Strata conflicts {n}"
    sid = 1 + max(int(s[0]) for s in book.sheets.values())
    while f"xl/worksheets/sheet{sid}.xml" in m.R:
        sid += 1
    path = f"xl/worksheets/sheet{sid}.xml"
    rid = _add_rel(m.R, book.main, _REL + "/worksheet", path)
    _set_content_type(m.R, path, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
    sheet = _new(workbook, "sheet")
    sheet.setAttribute("name", name)
    sheet.setAttribute("sheetId", str(sid))
    sheet.setAttribute("xmlns:r", _REL)
    sheet.setAttributeNS(_REL, "r:id", rid)
    _first(workbook, "sheets").appendChild(sheet)
    root = ET.Element("worksheet", xmlns=_NS)
    cols = ET.SubElement(root, "cols")
    ET.SubElement(cols, "col", min="1", max="3", width="38", customWidth="1")
    grid = ET.SubElement(root, "sheetData")
    rows = [("Cell", "Mine (active)", "Theirs (alternative)")]
    rows.extend((c["where"], c["mine"][0], c["theirs"][0]) for c in m.conflicts)
    for i, values in enumerate(rows, 1):
        row = ET.SubElement(grid, "row", r=str(i))
        for letter, value in zip("ABC", values):
            if len(value) > 32767:
                raise opc.StrataError("conflict text exceeds the Excel cell limit")
            cell = ET.SubElement(row, "c", r=f"{letter}{i}", t="inlineStr")
            ET.SubElement(ET.SubElement(cell, "is"), "t", {"xml:space": "preserve"}).text = value
    m.R[path] = ET.tostring(root, encoding="utf-8")
    m.notes.append(f"Kept your conflicting cells active. Both alternatives are text on {name}.")


def _combine(m):
    parts = (m.B, m.O, m.T)
    books = [excel.Workbook(p.get) for p in parts]
    book = books[1]
    baseline = _layout(m.B, books[0])
    if any(_layout(p, b) != baseline for p, b in zip(parts[1:], books[1:])):
        raise _Structural("workbook structure, style tables or related parts changed")
    workbook = _root(m.O[book.main])
    if workbook.namespaceURI != _NS:
        raise _Structural("unsupported workbook namespace")
    strings = [_children(_root(p[b.sst]), "si") if b.sst else [] for p, b in zip(parts, books)]
    for name, (_, path, _) in book.sheets.items():
        grids = [_Grid(p[path], s) for p, s in zip(parts, strings)]
        m.R[path] = _merge_cells(m, name, grids)
    # All string references have become inline text. Drop unused string data.
    if book.sst:
        m.R[book.sst] = f'<sst xmlns="{_NS}" count="0" uniqueCount="0"/>'.encode()
    if m.keep == "both" and m.conflicts:
        _review_sheet(m, book, workbook)
    relpath = opc.rels_of(book.main)
    for rel in opc.relationships(m.R.get, book.main):
        if rel.type.endswith("/calcChain") and not rel.external:
            m.R.pop(rel.target, None)
            m.R[relpath] = m.R[relpath].replace(rel.raw, b"")
            m.R[opc.CONTENT_TYPES] = opc._drop_override(m.R[opc.CONTENT_TYPES], rel.target)
    calc = _first(workbook, "calcPr")
    if calc is None:
        calc = _new(workbook, "calcPr")
        following = {"oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes",
                     "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"}
        workbook.insertBefore(calc, next((x for x in _children(workbook) if x.localName in following), None))
    calc.setAttribute("fullCalcOnLoad", "1")
    m.R[book.main] = _bytes(workbook)
    m.notes.append("Formula caches cleared. Recalculate the workbook in Excel.")


def merge(m):
    try:
        _combine(m)
    except _Structural as e:
        # A shared style or worksheet ID can mean different things in each file.
        # Choosing individual XML parts here could corrupt the workbook.
        m.conflicts.clear()
        m.notes.clear()
        if m.keep == "both":
            raise opc.StrataError(f"{e}: cannot combine layouts; choose mine or theirs for the entire workbook")
        choice = m.conflict("Entire workbook", str(e), ["my workbook"], ["their workbook"])
        m.R = dict(m.T if choice == "theirs" else m.O)
    return m.R, m.conflicts, m.notes
