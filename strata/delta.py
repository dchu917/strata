"""Lossless byte deltas for Office parts. Only the base can supply copy bytes."""
from __future__ import annotations

import struct
import zlib
from typing import Optional

from .opc import StrataError

MAX_SIZE = 8 * 1024 * 1024
MAX_DEPTH = 12
_BLOCK = 32
_WORD = struct.Struct(">I")
_COPY = 1 << 31


def make(base: bytes, target: bytes) -> Optional[bytes]:
    """Return copy/literal instructions only when smaller after ZIP compression."""
    if min(len(base), len(target)) < 128 or max(len(base), len(target)) > MAX_SIZE:
        return None
    # Index aligned anchors lazily. An unchanged run usually continues at the
    # previous offset, even when XML contains many identical formatting tags.
    anchors = None
    patch = bytearray()
    pos = literal = shift = 0
    while pos + _BLOCK <= len(target):
        key = target[pos:pos + _BLOCK]
        start = pos + shift
        if base[start:start + _BLOCK] != key:
            if anchors is None:
                anchors = {base[i:i + _BLOCK]: i for i in range(0, len(base) - _BLOCK + 1, _BLOCK)}
            start = anchors.get(key, -1)
            if start < 0:
                pos += 1
                continue
        # Recover the unaligned bytes just before the matching anchor.
        while pos > literal and start and base[start - 1] == target[pos - 1]:
            start -= 1
            pos -= 1
        if pos > literal:
            patch += _WORD.pack(pos - literal) + target[literal:pos]
        shift = start - pos
        end = pos + _BLOCK
        limit = min(len(target), len(base) - shift)
        while end + 1024 <= limit and target[end:end + 1024] == base[end + shift:end + shift + 1024]:
            end += 1024
        while end + _BLOCK <= limit and target[end:end + _BLOCK] == base[end + shift:end + shift + _BLOCK]:
            end += _BLOCK
        while end < limit and target[end] == base[end + shift]:
            end += 1
        patch += _WORD.pack(_COPY | (end - pos)) + _WORD.pack(start)
        pos = literal = end
    if literal < len(target):
        patch += _WORD.pack(len(target) - literal) + target[literal:]
    # Allow for the base digest and compression overhead.
    if len(patch) > MAX_SIZE or len(zlib.compress(patch, 9)) + 48 >= len(zlib.compress(target, 9)):
        return None
    return bytes(patch)


def apply(base: bytes, patch: bytes) -> bytes:
    result = bytearray()
    pos = 0
    while pos < len(patch):
        if pos + 4 > len(patch):
            raise StrataError("truncated delta instruction")
        word, = _WORD.unpack_from(patch, pos)
        pos += 4
        size = word & ~_COPY
        if not size or len(result) + size > MAX_SIZE:
            raise StrataError("invalid delta length")
        if word & _COPY:
            if pos + 4 > len(patch):
                raise StrataError("truncated delta offset")
            start, = _WORD.unpack_from(patch, pos)
            pos += 4
            if start + size > len(base):
                raise StrataError("delta copy outside base")
            result.extend(base[start:start + size])
        else:
            if pos + size > len(patch):
                raise StrataError("truncated delta literal")
            result.extend(patch[pos:pos + size])
            pos += size
    return bytes(result)
