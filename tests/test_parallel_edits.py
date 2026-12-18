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
    assert [c["version"] for c in log] == ["v2", "v1"]
    assert log[0]["approval"]["reviewer"] == "user:alex"
    assert log[0]["approval"]["status"] == "approved"
    contributions = {c["author"]: c for c in log[0]["merged_versions"]}
    for idx, name in enumerate(("agent1", "agent2", "agent3")):
        entry = contributions["agent:" + name]
        snapshot = doc.text(entry["id"])
        assert [text in snapshot for text in edits] == [i == idx for i in range(3)]
        assert strata.open(folder / "launch.pptx.strata" / f"{name}.pptx").text() == doc.text()

    doc.undo(author="user:alex")
    assert doc.text() == doc.text("v1")
    doc.save()
    restored = strata.open(path)
    assert all(text in restored.text("v2") for text in edits)
    assert restored.verify() == []
