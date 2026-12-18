"""Read and write Office packages (.pptx, .docx, .xlsx) and embed the Strata history part.

An Office file is a ZIP of parts. Strata stores its history in one custom XML
part. Editors may discard custom XML, so Strata also keeps a local backup.
`split` separates a package into the plain document and the history payload;
`embed` puts them back together.
"""
from __future__ import annotations

import base64
import hashlib
import html
import io
import json
import os
import posixpath
import re
import shutil
import zipfile
from typing import Callable, NamedTuple, Optional

NS = "urn:strata:history:1"
CONTENT_TYPES = "[Content_Types].xml"
REL_CUSTOM_XML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
REL_CUSTOM_XML_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps"
CT_CUSTOM_XML_PROPS = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml"
ITEM_ID = "{5D1C7A0E-57A7-4A7A-9E0B-57A7A0000001}"

Reader = Callable[[str], Optional[bytes]]

_REL_RE = re.compile(rb"<(?:\w+:)?Relationship\b[^>]*?(?:/>|>\s*</(?:\w+:)?Relationship\s*>)", re.S)
_PACK_RE = re.compile(rb"<(?:\w+:)?pack\b[^>]*>([^<]*)</", re.S)
_CLOSE_RELS_RE = re.compile(rb"</((?:\w+:)?)Relationships\s*>")
_CLOSE_TYPES_RE = re.compile(rb"</((?:\w+:)?)Types\s*>")


class StrataError(Exception):
    """A problem the user can act on (bad file, locked file, unknown version)."""


class LockedError(StrataError):
    pass


class Rel(NamedTuple):
    id: str
    type: str
    target: str
    external: bool
    raw: bytes


def _attr(element: bytes, name: bytes) -> Optional[str]:
    m = re.search(rb"\b" + name + rb"\s*=\s*(?:\"([^\"]*)\"|'([^']*)')", element)
    if not m:
        return None
    value = m.group(1) if m.group(1) is not None else m.group(2)
    return html.unescape(value.decode("utf-8"))


def rels_of(part: str) -> str:
    """Path of the relationships file that belongs to `part` ('' is the package root)."""
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def owner_of(rels_path: str) -> str:
    """Inverse of rels_of."""
    folder = posixpath.dirname(posixpath.dirname(rels_path))
    return posixpath.join(folder, posixpath.basename(rels_path)[: -len(".rels")])


def resolve(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target[1:])
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def relationships(read: Reader, part: str) -> list[Rel]:
    data = read(rels_of(part))
    if not data:
        return []
    out = []
    for m in _REL_RE.finditer(data):
        raw = m.group(0)
        target = _attr(raw, b"Target") or ""
        external = (_attr(raw, b"TargetMode") or "").lower() == "external"
        out.append(Rel(
            id=_attr(raw, b"Id") or "",
            type=_attr(raw, b"Type") or "",
            target=target if external else resolve(part, target),
            external=external,
            raw=raw,
        ))
    return out


def main_part(read: Reader) -> str:
    """The main document part, e.g. ppt/presentation.xml or word/document.xml."""
    for rel in relationships(read, ""):
        if rel.type.endswith("/officeDocument"):
            return rel.target
    raise StrataError("not an Office document: no main document part")


def kind_of(read: Reader) -> str:
    main = main_part(read)
    return {"ppt": "pptx", "word": "docx", "xl": "xlsx"}.get(main.split("/")[0], "opc")


# ---------------------------------------------------------------- package I/O

def read_package(path) -> dict[str, bytes]:
    try:
        with zipfile.ZipFile(path) as z:
            return {i.filename: z.read(i) for i in z.infolist() if not i.is_dir()}
    except zipfile.BadZipFile as e:
        raise StrataError(f"{path}: not a valid Office file ({e})") from e


def lock_file(path) -> Optional[str]:
    """Path of the lock file an Office app leaves while the document is open."""
    folder, name = os.path.split(os.path.abspath(path))
    for candidate in ("~$" + name, "~$" + name[1:], "~$" + name[2:], ".~lock." + name + "#"):
        full = os.path.join(folder, candidate)
        if os.path.exists(full):
            return full
    return None


def write_package(path, parts: dict[str, bytes], force: bool = False) -> None:
    path = os.fspath(path)
    if not force and lock_file(path):
        raise LockedError(
            f"{os.path.basename(path)} is open in another app; close it first. "
            "An open app would overwrite the new history on its next save."
        )
    tmp = f"{path}.strata-tmp-{os.getpid()}"
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            if CONTENT_TYPES in parts:
                z.writestr(CONTENT_TYPES, parts[CONTENT_TYPES])
            for name, data in parts.items():
                if name != CONTENT_TYPES:
                    z.writestr(name, data)
        if os.path.exists(path):
            shutil.copymode(path, tmp)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# ------------------------------------------------------------ the history part

def find_item(parts: dict[str, bytes]) -> Optional[str]:
    """Locate the Strata part by content, since Office renames custom XML parts."""
    marker = NS.encode()
    for name, data in parts.items():
        if not name.startswith("customXml/") or "/_rels/" in name:
            continue
        head = data[:4096]
        if marker in head and b"datastoreItem" not in head:
            return name
    return None


def _find_props(parts: dict[str, bytes], item: str) -> Optional[str]:
    for rel in relationships(parts.get, item):
        if rel.type.endswith("/customXmlProps"):
            return rel.target
    guess = item.replace("/item", "/itemProps")
    if guess != item and NS.encode() in parts.get(guess, b""):
        return guess
    return None


def _drop_override(content_types: bytes, part: str) -> bytes:
    pattern = rb"<(?:\w+:)?Override\b[^>]*?PartName\s*=\s*[\"']/" + re.escape(part.encode()) + rb"[\"'][^>]*?/>"
    return re.sub(pattern, b"", content_types)


def split(parts: dict[str, bytes]) -> tuple[dict[str, bytes], Optional[bytes]]:
    """Return (the document without any trace of Strata, the history pack or None)."""
    item = find_item(parts)
    if item is None:
        return dict(parts), None
    clean = dict(parts)
    props = _find_props(clean, item)
    m = _PACK_RE.search(clean.pop(item))
    if not m:
        raise StrataError("the embedded history part is damaged (no pack element)")
    try:
        pack = base64.b64decode(m.group(1))
    except Exception as e:
        raise StrataError(f"the embedded history part is damaged ({e})") from e
    clean.pop(rels_of(item), None)
    if CONTENT_TYPES in clean:
        clean[CONTENT_TYPES] = _drop_override(clean[CONTENT_TYPES], item)
    if props:
        clean.pop(props, None)
        if CONTENT_TYPES in clean:
            clean[CONTENT_TYPES] = _drop_override(clean[CONTENT_TYPES], props)
    for name in list(clean):
        if not name.endswith(".rels") or b"customXml" not in clean[name]:
            continue
        owner = owner_of(name)
        data = clean[name]
        for rel in relationships(clean.get, owner):
            if not rel.external and rel.target == item:
                data = data.replace(rel.raw, b"")
        clean[name] = data
    return clean, pack


def _add_relationship(rels: Optional[bytes], rel_type: str, target: str) -> bytes:
    if not rels or not _CLOSE_RELS_RE.search(rels):
        rels = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                b"</Relationships>")
    used = [int(x) for x in re.findall(rb"\bId\s*=\s*[\"']rId(\d+)[\"']", rels)]
    close = list(_CLOSE_RELS_RE.finditer(rels))[-1]
    prefix = close.group(1).decode()
    element = f'<{prefix}Relationship Id="rId{max(used, default=0) + 1}" Type="{rel_type}" Target="{target}"/>'
    return rels[: close.start()] + element.encode() + rels[close.start():]


def _add_content_type(content_types: bytes, element: str) -> bytes:
    close = list(_CLOSE_TYPES_RE.finditer(content_types))[-1]
    prefix = close.group(1).decode()
    return content_types[: close.start()] + f"<{prefix}{element}/>".encode() + content_types[close.start():]


def embed(clean: dict[str, bytes], pack: bytes, versions: int = 0) -> dict[str, bytes]:
    """Return a full package: the plain document plus the history part and its wiring."""
    parts = dict(clean)
    main = main_part(parts.get)
    n = 900
    while f"customXml/item{n}.xml" in parts or f"customXml/itemProps{n}.xml" in parts:
        n += 1
    item, props = f"customXml/item{n}.xml", f"customXml/itemProps{n}.xml"

    digest = hashlib.sha256(pack).hexdigest()
    with zipfile.ZipFile(io.BytesIO(pack)) as z:
        version = json.loads(z.read("strata.json"))["format"]
    parts[item] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<strata xmlns="{NS}" format="{version}" encoding="base64/zip" sha256="{digest}" versions="{versions}"><pack>'
    ).encode() + base64.b64encode(pack) + b"</pack></strata>"
    parts[props] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
        f'<ds:datastoreItem ds:itemID="{ITEM_ID}" '
        f'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
        f'<ds:schemaRefs><ds:schemaRef ds:uri="{NS}"/></ds:schemaRefs></ds:datastoreItem>'
    ).encode()
    parts[rels_of(item)] = _add_relationship(None, REL_CUSTOM_XML_PROPS, posixpath.basename(props))

    main_rels = rels_of(main)
    target = posixpath.relpath(item, posixpath.dirname(main) or ".")
    parts[main_rels] = _add_relationship(parts.get(main_rels), REL_CUSTOM_XML, target)

    ct = parts[CONTENT_TYPES]
    ct = _add_content_type(ct, f'Override PartName="/{props}" ContentType="{CT_CUSTOM_XML_PROPS}"')
    if not re.search(rb"<(?:\w+:)?Default\b[^>]*Extension\s*=\s*[\"']xml[\"']", ct, re.I):
        ct = _add_content_type(ct, f'Override PartName="/{item}" ContentType="application/xml"')
    parts[CONTENT_TYPES] = ct
    return parts
