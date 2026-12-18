"""Merge graph and recovery checks independent of the Office file type."""
import pytest

import strata
from strata.store import History
from test_excel import copies, change, save


def test_corrupted_merge_edge_refuses_write(tmp_path):
    a, b = copies(tmp_path)
    change(a, "<v>10", "<v>16")
    change(b, "<v>4", "<v>8")
    save(a)
    save(b)
    broken = strata.open(b)
    broken.head["merged"] = "f" * 64
    assert any("missing merged" in msg for msg in broken.verify())
    original = a.read_bytes(), b.read_bytes()
    with pytest.raises(strata.StrataError, match="damaged history"):
        strata.open(a).merge(broken)
    assert (a.read_bytes(), b.read_bytes()) == original


def test_dag_cycle_and_orphan_detected():
    h = History()
    first, second = [h.record({"p": data}, author="agent:test", message="test") for data in (b"a", b"b")]
    first["merged"] = second["id"]
    assert "cycle in version history" in h.verify()
    first.pop("merged")
    h.head = first["id"]
    assert "history has unreachable commits" in h.verify()


def test_long_side_branch_compact_undo_merge_back_and_prune(tmp_path):
    a, b = copies(tmp_path)
    change(a, "<v>10", "<v>30")
    save(a)
    ids = []
    for val in range(4, 11):
        change(b, f'r="C1"><v>{val}</v>', f'r="C1"><v>{val+1}</v>')
        ids.append(save(b, "user:other"))
    assert strata.merge(a, b)["result"] == "merged"
    d = strata.open(a)
    assert d.head["seq"] < d.history.resolve(ids[-1])["seq"]
    assert not d.verify()
    for index, cid in enumerate(ids):
        assert f"C1\t{index+5}\n" in d.text(cid)
    assert strata.merge(b, a)["result"] == "fast-forward"
    assert strata.open(b).history.commits == d.history.commits
    d.undo()
    d.save()
    assert "C1\t4\n" in strata.open(a).text()
    d.undo()
    d.save()
    assert "C1\t11\n" in strata.open(a).text()
    d.prune(3)
    d.save()
    trimmed = strata.open(a)
    assert not trimmed.verify() and len(trimmed.history.commits) == 3
    assert not set(ids).intersection(trimmed.history.ancestors())
