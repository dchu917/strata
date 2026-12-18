"""Submission boundaries, cross-process coordination and exact-draft approval."""
import json
import shutil
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor

import pytest
from docx import Document as Word

import strata
from strata import cli
from test_excel import change, fixture
from test_strata import make_doc


@pytest.fixture
def ws(tmp_path):
    file = tmp_path / "launch notes.docx"
    with strata.session(file, author="user:owner"):
        make_doc(file)
    space = strata.Workspace(file)
    space.branch(["agent1", "agent2"])
    return space


def edit(ws, name, text, index=1):
    with strata.session(ws.path(name), author="agent:" + name) as session:
        doc = Word(session.path)
        doc.paragraphs[index].text = text
        doc.save(session.path)


def request(ws):
    return ws.review("request", reviewer="user:alex", author="agent:lead")["request"]


def approve(ws, token):
    return ws.review("approve", author="user:alex", request=token, message="Looks good")


def ready(ws):
    edit(ws, "agent1", "Overview")
    ws.submit("agent1")
    ws.submit("agent2")
    return request(ws)


def test_only_submitted_work_is_distributed(ws):
    original = ws.main.read_bytes()
    edit(ws, "agent1", "First draft")
    assert ws.sync()["updated"] == []
    assert "First draft" not in strata.open(ws.draft).text()
    ws.submit("agent1")
    assert "First draft" in strata.open(ws.path("agent2")).text()
    with pytest.raises(strata.StrataError, match="agent2"):
        request(ws)
    edit(ws, "agent1", "Private revision")
    edit(ws, "agent2", "Timeline", 2)
    private = ws.path("agent1").read_bytes()
    result = ws.submit("agent2")
    assert result["working"] == ["agent1"]
    assert ws.path("agent1").read_bytes() == private
    assert "Private revision" not in strata.open(ws.draft).text()
    assert "Timeline" in strata.open(ws.draft).text()
    ws.submit("agent1")
    assert ws.sync()["updated"] == []
    assert ws.main.read_bytes() == original
    token = request(ws)
    assert ws.review()["diff"]["changed"]
    assert ws.main.read_bytes() == original
    approve(ws, token)
    assert ws.sync()["updated"] == []
    final = strata.open(ws.main)
    assert "Private revision" in final.text() and "Timeline" in final.text()
    assert final.head["approval"]["id"] == token
    assert final.head["approval"]["pin"]["draft"] == final.head["merged"]
    assert ws.review()["status"] == "approved"
    assert len(final.log()) == 2
    assert all(ws.main.read_bytes() == p.read_bytes() for p in ws.root.glob("*.docx"))
    with pytest.raises(strata.StrataError):
        approve(ws, token)
    # The next round gets a fresh request and one more main version.
    edit(ws, "agent1", "Second release")
    ws.submit("agent1")
    approve(ws, request(ws))
    assert len(strata.open(ws.main).log()) == 3
    assert len(ws.review()["reviews"]) == 2


def test_review_permissions_and_changes(ws):
    before = ws.main.read_bytes()
    token = ready(ws)
    with pytest.raises(strata.StrataError, match="assigned"):
        ws.review("approve", author="agent:lead", request=token)
    with pytest.raises(strata.StrataError, match="request ID"):
        approve(ws, "wrong")
    with pytest.raises(strata.StrataError, match="differ"):
        ws.review("request", author="user:alex", reviewer="user:alex")
    with pytest.raises(strata.StrataError, match="describe"):
        ws.review("changes", author="user:alex", request=token)
    ws.review("changes", author="user:alex", request=token, message="Clarify the date")
    assert ws.review()["status"] == "changes_requested"
    with pytest.raises(strata.StrataError):
        approve(ws, token)
    # Adding a branch doesn't address a reviewer's request to revise the draft.
    ws.branch(["agent3"])
    ws.submit("agent3")
    with pytest.raises(strata.StrataError):
        request(ws)
    edit(ws, "agent2", "July", 2)
    ws.submit("agent2")
    new = request(ws)
    with pytest.raises(strata.StrataError):
        approve(ws, token)
    assert ws.main.read_bytes() == before
    approve(ws, new)
    assert ws.review()["reviews"][0]["comment"] == "Clarify the date"
    assert "July" in strata.open(ws.main).text()


def test_stale_review_after_branch_edit(ws):
    original = ws.main.read_bytes()
    token = ready(ws)
    edit(ws, "agent1", "Late addition")
    assert ws.review()["status"] == "stale"
    with pytest.raises(strata.StrataError):
        approve(ws, token)
    ws.submit("agent1")
    with pytest.raises(strata.StrataError, match="fresh review"):
        approve(ws, token)
    assert ws.main.read_bytes() == original
    approve(ws, request(ws))
    assert ws.review()["reviews"][0]["status"] == "stale"


@pytest.mark.parametrize("target", ["draft", "main"])
def test_exact_review_bytes_pinned_even_for_zip_only_changes(ws, target):
    token = ready(ws)
    path = getattr(ws, target)
    with path.open("ab") as stream:
        stream.write(b"changed packaging")
    original = ws.main.read_bytes()
    assert ws.review()["status"] == "stale"
    with pytest.raises(strata.StrataError, match="fresh review"):
        approve(ws, token)
    assert ws.main.read_bytes() == original


def test_conflict_stops_then_resolves_explicitly(ws, capsys):
    before = ws.main.read_bytes()
    edit(ws, "agent1", "One")
    edit(ws, "agent2", "Two")
    ws.submit("agent1")
    files = {p: p.read_bytes() for p in ws.root.glob("*.docx")}
    assert cli.main(["submit", str(ws.main), "agent2", "--json"]) == 3
    result = json.loads(capsys.readouterr().out)
    assert result["branch"] == "agent2" and result["conflicts"]
    assert all(p.read_bytes() == data for p, data in files.items())
    with pytest.raises(strata.StrataError):
        request(ws)
    assert ws.sync({"agent2": "theirs"})["result"] == "synced"
    assert "Two" in strata.open(ws.draft).text()
    assert ws.main.read_bytes() == before
    approve(ws, request(ws))
    assert "Two" in strata.open(ws.main).text()


def test_office_lock_and_unrecorded_edits(ws):
    token = ready(ws)
    branch = ws.path("agent1")
    lock = branch.with_name("~$" + branch.name)
    lock.touch()
    with pytest.raises(strata.LockedError):
        approve(ws, token)
    lock.unlink()
    doc = Word(branch)
    doc.add_paragraph("Unrecorded")
    doc.save(branch)
    before = branch.read_bytes()
    with pytest.raises(strata.StrataError, match="unrecorded"):
        ws.sync()
    with pytest.raises(strata.StrataError):
        approve(ws, token)
    assert branch.read_bytes() == before


def test_sync_rejects_unrelated_or_broken_copy(ws, tmp_path):
    original = ws.draft.read_bytes()
    foreign = tmp_path / "other.docx"
    with strata.session(foreign, author="user:other"):
        make_doc(foreign, ["Something unrelated"])
    shutil.copyfile(foreign, ws.path("agent2"))
    with pytest.raises(strata.StrataError, match="shares no versions"):
        ws.submit("agent2")
    ws.path("agent2").write_bytes(b"not a zip")
    with pytest.raises(strata.StrataError, match="valid Office"):
        ws.sync()
    assert ws.draft.read_bytes() == original


def test_workspace_guards(ws):
    for name in ("../escape", "main", "draft", "agent1", "A B", ".hidden"):
        with pytest.raises(strata.StrataError):
            ws.branch([name])
    for path in (ws.main, ws.draft):
        with pytest.raises(strata.LockedError):
            with strata.session(path):
                pytest.fail("managed file should not be edited directly")
    assert cli.main(["strip", str(ws.main), "--in-place"]) == 1
    assert strata.open(ws.main).tracked
    assert cli.main(["strip", str(ws.main), "-o", str(ws.root / "share.docx")]) == 0
    assert not strata.open(ws.root / "share.docx").tracked


def test_watch_retries_busy_editor_without_leaking_work(ws):
    edit(ws, "agent1", "Ready")
    calls = []

    def emit(event):
        calls.append(event)
        assert event["result"] == "synced", event
        raise KeyboardInterrupt

    # The submit marker is durable while another agent's file is being rewritten.
    with strata.session(ws.path("agent2"), author="agent:agent2"):
        assert ws.submit("agent1")["result"] == "queued"
        assert "Ready" not in strata.open(ws.draft).text()
    with pytest.raises(KeyboardInterrupt):
        ws.watch(.01, emit)
    assert calls[0]["updated"] == ["draft", "agent2"]
    assert "Ready" in strata.open(ws.path("agent2")).text()


def test_parallel_processes_submit_and_approve_once(ws):
    def cmd(*args):
        return subprocess.run([sys.executable, "-m", "strata.cli", *args, "--json"],
                              capture_output=True, text=True, timeout=20)

    edit(ws, "agent1", "Overview")
    edit(ws, "agent2", "Timeline", 2)
    with ThreadPoolExecutor(max_workers=2) as pool:
        results = list(pool.map(lambda n: cmd("submit", str(ws.main), n), ["agent1", "agent2"]))
        assert all(r.returncode == 0 for r in results), [(r.stdout, r.stderr) for r in results]
        token = request(ws)
        decisions = list(pool.map(lambda _: cmd("review", str(ws.main), "approve", "--request",
                                                token, "--author", "user:alex"), range(2)))
        assert sorted(r.returncode for r in decisions) == [0, 1]
    doc = strata.open(ws.main)
    assert len(doc.log()) == 2 and not doc.verify()
    assert "Overview" in doc.text() and "Timeline" in doc.text()


def test_workbook_release_keeps_both_edits_and_requests_recalculation(tmp_path):
    book = tmp_path / "workbook.xlsx"
    with strata.session(book):
        fixture(book)
    ws = strata.Workspace(book)
    ws.branch(["agent1", "agent2"])
    with strata.session(ws.path("agent1"), author="agent:agent1"):
        change(ws.path("agent1"), "<v>10", "<v>12")
    with strata.session(ws.path("agent2"), author="agent:agent2"):
        change(ws.path("agent2"), "<v>4", "<v>9")
    ws.submit("agent1")
    ws.submit("agent2")
    approve(ws, request(ws))
    doc = strata.open(book)
    assert not doc.verify() and "B1\t12" in doc.text() and "C1\t9" in doc.text()
    assert b"<v>40</v>" not in doc.clean["xl/worksheets/sheet2.xml"]


def test_multiple_conflicting_submissions_resolve_in_one_pass(ws):
    ws.branch(["agent3"])
    for name in ("agent1", "agent2", "agent3"):
        edit(ws, name, name)
    ws.submit("agent1")
    initial = ws.draft.read_bytes()
    assert ws.submit("agent2")["branch"] == "agent2"
    assert ws.submit("agent3")["branch"] == "agent2"
    assert ws.sync({"agent2": "theirs"})["branch"] == "agent3"
    assert ws.draft.read_bytes() == initial
    assert cli.main(["sync", str(ws.main), "--resolve", "agent2=theirs", "--resolve", "agent3=mine"]) == 0
    assert "agent2" in strata.open(ws.draft).text()
    assert "agent2" not in strata.open(ws.main).text()


def test_review_rechecks_files_before_publication(ws, monkeypatch):
    token = ready(ws)
    original = ws.main.read_bytes()
    write = strata.opc.write_package

    def racing_writer(*args, **kwargs):
        write(*args, **kwargs)
        with ws.path("agent1").open("ab") as stream:
            stream.write(b"external change")

    monkeypatch.setattr(strata.opc, "write_package", racing_writer)
    with pytest.raises(strata.LockedError):
        approve(ws, token)
    assert ws.main.read_bytes() == original


def test_approval_is_portable_but_removed_from_clean_export(ws, tmp_path):
    token = ready(ws)
    approve(ws, token)
    out = tmp_path / "clean.docx"
    strata.open(ws.main).export(None, out)
    assert not strata.open(out).tracked
    assert all(token.encode() not in part for part in strata.opc.read_package(out).values())
    compact = tmp_path / "compact.docx"
    assert cli.main(["compact", str(ws.main), "-o", str(compact)]) == 0
    assert strata.open(compact).head["approval"]["id"] == token
