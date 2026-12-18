import io
import json
import os
import sys
import zipfile

import pytest
from docx import Document as Docx
from pptx import Presentation
from pptx.util import Inches

import strata
from strata import cli, opc
from strata.watch import Watcher


def make_deck(path, titles=("Intro", "Market size", "Team")):
    prs = Presentation()
    for t in titles:
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = t
        s.placeholders[1].text = f"Body of {t}"
    prs.save(path)
    return str(path)


def make_doc(path, paragraphs=("First paragraph.", "Second paragraph.", "Third paragraph.")):
    d = Docx()
    d.add_heading("Report", level=1)
    for p in paragraphs:
        d.add_paragraph(p)
    d.save(path)
    return str(path)


def edit_slide(path, index, body):
    prs = Presentation(path)
    prs.slides[index].placeholders[1].text = body
    prs.save(path)


@pytest.fixture
def deck(tmp_path):
    return make_deck(tmp_path / "deck.pptx")


@pytest.fixture
def doc(tmp_path):
    return make_doc(tmp_path / "report.docx")


def run(*argv):
    return cli.main(list(argv))


def test_first_commit_creates_history_and_file_still_opens(deck):
    d = strata.open(deck)
    assert not d.tracked and d.is_dirty()
    c = d.commit(author="agent:test")
    d.save()
    assert c["seq"] == 1 and c["kind"] == "init"
    again = strata.open(deck)
    assert again.tracked and not again.is_dirty()
    assert len(Presentation(deck).slides) == 3  # python-pptx still reads it
    assert again.verify() == []


def test_split_restores_the_original_bytes(deck):
    original = opc.read_package(deck)
    d = strata.open(deck)
    d.commit()
    d.save()
    clean, pack = opc.split(opc.read_package(deck))
    assert pack is not None
    assert clean == original


def test_history_survives_an_edit_by_python_pptx(deck):
    d = strata.open(deck)
    d.commit(author="agent:a")
    d.save()
    edit_slide(deck, 1, "TAM is $6.2B")
    d = strata.open(deck)
    assert d.tracked and d.is_dirty()
    assert d.diff()["summary"] == "Edit slide 2 “Market size”"
    c = d.commit(author="agent:a")
    d.save()
    assert c["seq"] == 2 and c["auto"] and c["message"] == "Edit slide 2 “Market size”"


def test_resave_without_changes_is_not_a_new_version(deck):
    d = strata.open(deck)
    d.commit()
    d.save()
    Presentation(deck).save(deck)  # rewrites every part, changes nothing
    d = strata.open(deck)
    assert not d.is_dirty()
    assert d.commit() is None


def test_pptx_diff_reports_added_removed_and_reordered_slides(deck):
    d = strata.open(deck)
    d.commit()
    d.save()
    prs = Presentation(deck)
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Pricing"
    ids = prs.slides._sldIdLst
    first = ids[0]
    ids.remove(first)
    ids.append(first)  # move slide 1 to the end
    prs.save(deck)
    diff = strata.open(deck).diff()
    changes = {(c["change"], c.get("title")) for c in diff["slides"]}
    assert ("added", "Pricing") in changes
    assert diff["reordered"]


def test_restore_is_a_new_version_and_can_be_undone(deck):
    d = strata.open(deck)
    d.commit()
    d.save()
    edit_slide(deck, 0, "changed")
    d = strata.open(deck)
    d.commit(message="change intro")
    d.save()
    d = strata.open(deck)
    c = d.restore("v1")
    d.save()
    assert c["seq"] == 3 and c["kind"] == "restore"
    assert Presentation(deck).slides[0].placeholders[1].text == "Body of Intro"
    d = strata.open(deck)
    d.restore("v2")
    d.save()
    assert Presentation(deck).slides[0].placeholders[1].text == "changed"
    assert [c["version"] for c in strata.open(deck).log()] == ["v4", "v3", "v2", "v1"]


def test_restore_captures_unrecorded_edits_first(deck):
    d = strata.open(deck)
    d.commit()
    d.save()
    edit_slide(deck, 2, "unsaved work")
    d = strata.open(deck)
    d.restore("v1")
    d.save()
    log = strata.open(deck).log()
    assert [c["kind"] for c in log] == ["restore", "external", "init"]
    assert "unsaved work" in strata.open(deck).text("v2")


def test_session_separates_user_edits_from_agent_edits(deck):
    with strata.session(deck, author="agent:claude", message="set up"):
        pass
    edit_slide(deck, 0, "edited by a person in PowerPoint")
    with strata.session(deck, author="agent:claude") as s:
        edit_slide(s.path, 1, "edited by the agent")
    log = strata.open(deck).log()
    assert [(c["kind"], c["author"]) for c in log] == [
        ("session", "agent:claude"), ("external", "unknown"), ("init", "user:Steve Canny")]
    # ^ the file existed before the agent touched it, so v1 is credited to the name in the
    #   file's own metadata (python-pptx's template author here), not to the agent.
    assert log[0]["message"] == "Edit slide 2 “Market size”"
    assert log[1]["message"] == "Edit slide 1 “Intro”"


def test_session_puts_history_back_when_a_tool_drops_it(deck):
    with strata.session(deck, author="agent:x"):
        pass
    with strata.session(deck, author="agent:x") as s:
        make_deck(s.path, titles=("Rewritten",))  # a tool that rebuilds the file from scratch
    d = strata.open(deck)
    assert d.tracked and len(d.log()) == 2 and d.verify() == []
    assert "Body of Market size" in d.text("v1")


def test_session_creates_history_for_a_new_file(tmp_path):
    path = str(tmp_path / "new.pptx")
    with strata.session(path, author="agent:x", message="Draft deck") as s:
        make_deck(s.path)
    log = strata.open(path).log()
    assert len(log) == 1 and log[0]["author"] == "agent:x" and log[0]["message"] == "Draft deck"


def test_docx_commit_diff_show_and_restore(doc):
    d = strata.open(doc)
    d.commit(author="agent:a")
    d.save()
    w = Docx(doc)
    w.paragraphs[2].text = "Second paragraph, rewritten."
    w.add_paragraph("A new closing paragraph.")
    w.save(doc)
    d = strata.open(doc)
    diff = d.diff()
    assert diff["kind"] == "docx"
    assert diff["summary"].startswith("Edit 1 paragraph; add 1 paragraph")
    assert diff["paragraphs"][0]["removed"] == ["Second paragraph."]
    d.commit()
    d.save()
    assert "# Report" in d.text("v1") and "rewritten" not in d.text("v1")
    assert "rewritten" in d.text("v2")
    d = strata.open(doc)
    d.restore("v1")
    d.save()
    assert [p.text for p in Docx(doc).paragraphs][2] == "Second paragraph."


def test_export_and_strip_leave_no_history(deck, tmp_path):
    d = strata.open(deck)
    d.commit()
    d.save()
    edit_slide(deck, 0, "secret draft wording")
    d = strata.open(deck)
    d.commit()
    d.save()
    out = str(tmp_path / "v1.pptx")
    strata.open(deck).export("v1", out)
    assert not strata.open(out).tracked
    assert Presentation(out).slides[0].placeholders[1].text == "Body of Intro"
    clean = str(tmp_path / "clean.pptx")
    strata.open(deck).export(None, clean)
    raw = b"".join(opc.read_package(clean).values())
    assert b"urn:strata" not in raw and not strata.open(clean).tracked
    assert Presentation(clean).slides[0].placeholders[1].text == "secret draft wording"


def test_prune_keeps_version_numbers(deck):
    for i in range(5):
        edit_slide(deck, 0, f"round {i}")
        d = strata.open(deck)
        d.commit()
        d.save()
    d = strata.open(deck)
    assert d.prune(2) == 3
    d.save()
    d = strata.open(deck)
    assert [c["version"] for c in d.log()] == ["v5", "v4"]
    assert d.verify() == []
    with pytest.raises(strata.StrataError):
        d.text("v1")


def test_locked_file_is_not_written(deck):
    d = strata.open(deck)
    d.commit()
    folder, name = os.path.split(deck)
    lock = os.path.join(folder, "~$" + name)
    open(lock, "w").close()
    with pytest.raises(strata.LockedError):
        d.save()
    os.remove(lock)
    d.save()


def test_survives_office_renaming_the_part(deck):
    d = strata.open(deck)
    d.commit()
    d.save()
    parts = opc.read_package(deck)
    renamed = {}
    for name, data in parts.items():
        new = name.replace("item900", "item1").replace("itemProps900", "itemProps1")
        renamed[new] = data.replace(b"item900", b"item1").replace(b"itemProps900", b"itemProps1")
    opc.write_package(deck, renamed)
    d = strata.open(deck)
    assert d.tracked and not d.is_dirty() and len(d.log()) == 1
    clean, _ = opc.split(opc.read_package(deck))
    assert not any(n.startswith("customXml/") for n in clean)
    assert b"customXml" not in clean["ppt/_rels/presentation.xml.rels"]


def test_images_are_stored_once(deck, tmp_path):
    import struct, zlib
    def png(w=64, h=64):
        raw = b"".join(b"\x00" + os.urandom(w * 3) for _ in range(h))
        chunk = lambda t, d: struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))
        return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    img = tmp_path / "pic.png"
    img.write_bytes(png())
    prs = Presentation(deck)
    prs.slides[0].shapes.add_picture(str(img), Inches(1), Inches(1))
    prs.save(deck)
    d = strata.open(deck)
    d.commit()
    d.save()
    one = d.status()["history_bytes"]
    for i in range(4):
        edit_slide(deck, 1, f"text {i}")
        d = strata.open(deck)
        d.commit()
        d.save()
    assert d.status()["history_bytes"] < one + 20_000  # five versions, one copy of the image


def test_watcher_records_saves_and_queues_them_while_locked(deck, tmp_path):
    lines = []
    w = Watcher([str(tmp_path)], log=lines.append, pending_root=str(tmp_path / "pending"))
    w.tick(); w.tick()
    assert strata.open(deck).log()[0]["kind"] == "init"
    lock = os.path.join(os.path.dirname(deck), "~$deck.pptx")
    open(lock, "w").close()
    edit_slide(deck, 0, "first save while open")
    w.tick(); w.tick()
    edit_slide(deck, 0, "second save while open")
    w.tick(); w.tick()
    assert len(strata.open(deck).log()) == 1  # nothing written while the app has it open
    os.remove(lock)
    w.tick()
    log = strata.open(deck).log()
    assert [c["kind"] for c in log] == ["autosave", "autosave", "init"]
    assert "first save while open" in strata.open(deck).text("v2")
    assert "second save while open" in strata.open(deck).text("v3")
    assert w.tick() == 0  # its own write is not seen as a change


def test_cli_end_to_end(deck, tmp_path, capsys):
    assert run("commit", deck, "--author", "agent:cli", "-m", "Start", "--json") == 0
    assert json.loads(capsys.readouterr().out)["commit"]["version"] == "v1"
    script = tmp_path / "edit.py"
    script.write_text(
        "import sys\nfrom pptx import Presentation\n"
        "p = Presentation(sys.argv[1]); p.slides[2].placeholders[1].text = 'Hired a CFO'; p.save(sys.argv[1])\n")
    assert run("run", deck, "--author", "agent:cli", "--json", "--", sys.executable, str(script), deck) == 0
    out = json.loads(capsys.readouterr().out)
    assert out["commit"]["message"] == "Edit slide 3 “Team”"
    assert run("diff", deck, "v1", "v2") == 0
    text = capsys.readouterr().out
    assert "- Body of Team" in text and "+ Hired a CFO" in text
    assert run("log", deck, "--json") == 0
    assert len(json.loads(capsys.readouterr().out)) == 2
    assert run("status", deck, "--json") == 0
    assert json.loads(capsys.readouterr().out)["unrecorded_changes"] is False
    assert run("restore", deck, "v1", "--json") == 0
    capsys.readouterr()
    assert run("show", deck) == 0
    assert "Body of Team" in capsys.readouterr().out
    assert run("verify", deck) == 0
    assert run("show", deck, "v99") == 1


def drop_history(path):
    """What LibreOffice Impress does on save: write the document without the history part."""
    clean, _ = opc.split(opc.read_package(path))
    opc.write_package(path, clean)


def test_history_dropped_by_an_app_is_put_back(deck):
    for body in ("one", "two"):
        edit_slide(deck, 0, body)
        d = strata.open(deck)
        d.commit(author="agent:a")
        d.save()
    drop_history(deck)
    edit_slide(deck, 1, "typed in an app that drops history")
    d = strata.open(deck)
    assert not d.tracked and d.recovered
    assert d.status()["history_missing_from_file"] and len(d.log()) == 2
    assert d.diff()["summary"] == "Edit slide 2 “Market size”"
    with strata.session(deck, author="agent:a"):
        pass
    d = strata.open(deck)
    assert d.tracked and not d.recovered
    assert [c["kind"] for c in d.log()] == ["external", "commit", "init"]


def test_strip_in_place_is_permanent(deck):
    d = strata.open(deck)
    d.commit()
    d.save()
    assert run("strip", deck, "--in-place") == 0
    d = strata.open(deck)
    assert not d.tracked and not d.recovered and d.log() == []
