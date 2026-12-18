import io
import json
import random
import struct
import zipfile

import pytest
from docx import Document
from pptx import Presentation

import strata
from strata import cli, delta, opc
from strata.store import History


def sample():
    return random.Random(23).randbytes(16000)


def history(n):
    h = History()
    base = sample()
    for i in range(n):
        h.record({"part": base[:300] + str(i).encode() + base[300:]}, author="test", message=str(i))
    return h


def test_insert_delete_replace_and_fallback():
    base = sample()
    for target in (b"extra" + base, base[1:], base[:900] + b"abc" + base[905:],
                   base[500:] + base[:500], base + b"end"):
        patch = delta.make(base, target)
        assert patch and len(patch) < 160
        assert delta.apply(base, patch) == target
    assert delta.make(base, b"short") is None
    assert delta.make(base, random.Random(24).randbytes(len(base))) is None


def test_old_pack_new_save_and_prune():
    h = history(1)
    legacy = h.to_pack()
    with zipfile.ZipFile(io.BytesIO(legacy)) as z:
        assert json.loads(z.read("strata.json"))["format"] == 1
    h = History.from_pack(legacy)
    for i in range(1, 31):
        h.record({"part": sample() + str(i).encode()}, author="test", message=str(i))
    packed = h.to_pack()
    assert len(packed) < 6 * len(legacy)
    loaded = History.from_pack(packed)
    assert loaded.commits == h.commits and not loaded.verify()
    for c in loaded.chain():
        assert loaded.materialize(c) == h.materialize(c)
    loaded.prune(7)
    trimmed = History.from_pack(loaded.to_pack())
    assert len(trimmed.chain()) == 7 and not trimmed.verify()
    for c in trimmed.chain():
        assert trimmed.materialize(c) == h.materialize(c)
    trimmed.prune(1)
    assert History.from_pack(trimmed.to_pack())._format == 1


def test_cache_does_not_bypass_depth_limit(monkeypatch):
    h = History.from_pack(history(3).to_pack())
    h.materialize(h.resolve("v2"))
    monkeypatch.setattr(delta, "MAX_DEPTH", 1)
    with pytest.raises(strata.StrataError, match="too deep"):
        h.materialize(h.resolve("v3"))


def test_word_sessions_store_paragraph_edits_as_deltas_by_default(tmp_path, monkeypatch):
    path = tmp_path / "report.docx"
    with strata.session(path, author="agent:codex"):
        doc = Document()
        doc.add_paragraph(sample().hex()[:6000])
        doc.add_paragraph("Initial wording")
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "Original table"
        doc.save(path)
    with strata.session(path, author="agent:codex"):
        doc = Document(path)
        doc.paragraphs[1].text = "Revised wording"
        doc.save(path)
    with strata.session(path, author="agent:codex"):
        doc = Document(path)
        doc.tables[0].cell(0, 0).text = "Revised table"
        doc.save(path)

    monkeypatch.setenv("STRATA_CACHE", str(tmp_path / "empty"))
    tracked = strata.open(path)
    assert tracked.tracked and not tracked.is_dirty() and not tracked.verify()
    _, pack = opc.split(opc.read_package(path))
    with zipfile.ZipFile(io.BytesIO(pack)) as z:
        for rev in ("v2", "v3"):
            oid = tracked.history.resolve(rev)["tree"]["word/document.xml"]
            assert "deltas/" + oid in z.namelist()
            assert "objects/" + oid not in z.namelist()
    for n in (1, 2, 3):
        out = tmp_path / f"v{n}.docx"
        tracked.export(f"v{n}", out)
        doc = Document(out)
        assert doc.paragraphs[1].text == ("Initial wording" if n == 1 else "Revised wording")
        assert doc.tables[0].cell(0, 0).text == ("Original table" if n < 3 else "Revised table")


@pytest.mark.parametrize("damage", ["loop", "missing", "truncated", "hash", "offset", "length"])
def test_bad_patch_is_rejected(damage):
    h = history(2)
    oid = h.resolve("v2")["tree"]["part"]
    buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(h.to_pack())) as src, zipfile.ZipFile(buf, "w") as dest:
        assert "deltas/" + oid in src.namelist()
        for name in src.namelist():
            data = src.read(name)
            if name == "deltas/" + oid:
                data = {
                    "loop": bytes.fromhex(oid) + data[32:],
                    "missing": bytes(32) + data[32:],
                    "truncated": data[:33],
                    "hash": data[:32] + struct.pack(">I", 1) + b"x",
                    "offset": data[:32] + struct.pack(">II", 0x80000001, 1000000),
                    "length": data[:32] + struct.pack(">I", delta.MAX_SIZE + 1),
                }[damage]
            dest.writestr(name, data)
    bad = History.from_pack(buf.getvalue())
    assert bad.verify()
    with pytest.raises(strata.StrataError):
        bad.to_pack()


@pytest.mark.parametrize("ext", ["pptx", "docx"])
def test_cli_compact_preserves_unsaved_and_history(tmp_path, ext):
    path = tmp_path / ("input." + ext)
    out = tmp_path / ("compact." + ext)
    text = sample().hex()[:5000]
    if ext == "docx":
        f = Document()
        obj = f.add_paragraph()
    else:
        f = Presentation()
        obj = f.slides.add_slide(f.slide_layouts[1]).shapes.title
    h = History()
    for word in ("first", "second", "pending"):
        obj.text = word + text
        f.save(path)
        parts = opc.read_package(path)
        if word != "pending":
            h.record(parts, author="user:test", message=word)
    # Construct an actual format-1 pack containing two full revisions.
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("strata.json", json.dumps({"format": 1, "head": h.head}))
        z.writestr("canon.json", "{}")
        z.writestr("commits.json", json.dumps(list(h.commits.values())))
        for oid, data in h._new.items():
            z.writestr("objects/" + oid, data)
    opc.write_package(path, opc.embed(parts, buf.getvalue(), 2))
    before = path.read_bytes()
    lock = tmp_path / ("~$" + path.name)
    lock.touch()
    assert cli.main(["compact", str(path)]) == 1
    assert cli.main(["compact", str(path), "-o", str(out)]) == 0
    assert path.read_bytes() == before
    assert cli.main(["compact", str(path), "-o", str(out)]) == 1
    lock.unlink()
    assert cli.main(["compact", str(path)]) == 0
    for file in (out, path):
        d = strata.open(file)
        assert d.clean == parts and d.is_dirty() and d.history.commits == h.commits
        assert d.history._format == 2 and not d.verify()
        assert b'format="2"' in opc.read_package(file)["customXml/item900.xml"]
        d.restore("v1")
        d.save()
        again = strata.open(file)
        assert again.clean == h.materialize(h.resolve("v1"))
        assert len(again.log()) == 4 and not again.verify()
