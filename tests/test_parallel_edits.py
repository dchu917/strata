"""Check the public demo from the perspective of a reviewer with only the deck."""
import os
from pathlib import Path
import shutil
import subprocess
import sys

from pptx import Presentation

import strata


def test_parallel_edits_demo(tmp_path, monkeypatch):
    script = Path(__file__).resolve().parents[1] / "examples" / "parallel_edits.py"
    subprocess.run([sys.executable, str(script)], cwd=tmp_path, check=True,
                   env={**os.environ, "PYTHONPATH": str(script.parents[1])})
    (folder,) = tmp_path.glob("strata-demo-*")
    path = tmp_path / "review.pptx"
    shutil.copyfile(folder / "launch.pptx", path)
    monkeypatch.setenv("STRATA_CACHE", str(tmp_path / "reviewer-cache"))

    doc = strata.open(path)
    assert doc.tracked and not doc.is_dirty() and doc.verify() == []
    edits = ["Introducing offline mode", "Disconnect, edit a note, then reconnect",
             "Preview in June, launch in July"]
    assert [slide.placeholders[1].text for slide in Presentation(path).slides] == edits
    log = doc.log()
    assert [c["version"] for c in log] == ["v4", "v3", "v2", "v1"]
    assert [c["author"] for c in log] == [
        "agent:coordinator", "agent:coordinator", "agent:codex", "user:alex"]

    contributions = [log[2], log[1]["merged_versions"][0], log[0]["merged_versions"][0]]
    for idx, entry in enumerate(contributions):
        agent = ("codex", "claude", "gemini")[idx]
        copy = strata.open(folder / f"{agent}.pptx")
        assert len(copy.log()) == 2
        assert entry["author"] == f"agent:{agent}"
        assert entry["id"] == copy.head["id"]
        assert doc.text(entry["id"]) == copy.text()
        assert [text in copy.text() for text in edits] == [i == idx for i in range(3)]

    doc.undo(author="user:alex")
    assert doc.text() == doc.text("v3") and edits[-1] not in doc.text()
    doc.restore("v1", author="user:alex")
    doc.save()
    restored = strata.open(path)
    assert restored.text() == restored.text("v1")
    assert all(text in restored.text("v4") for text in edits)
    assert restored.verify() == []
