"""Agent setup and machine-readable editor output."""
import json
import subprocess
import sys
from pathlib import Path

import pytest

from strata import cli


SKILL = (Path(__file__).parents[1] / "skill" / "strata" / "SKILL.md").read_bytes()


@pytest.fixture
def workspace(tmp_path, monkeypatch):
    home = tmp_path / "test home"
    home.mkdir()
    monkeypatch.setenv("HOME", str(home))
    monkeypatch.setenv("USERPROFILE", str(home))
    monkeypatch.delenv("CODEX_HOME", raising=False)
    project = tmp_path / "test project"
    project.mkdir()
    monkeypatch.chdir(project)
    return home, project


def test_skill_read_only(workspace, capsys):
    assert cli.main(["skill"]) == 0
    assert capsys.readouterr().out == SKILL.decode()
    assert cli.main(["skill", "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["skill"] == SKILL.decode()
    assert cli.main(["skill", "--project", "--json"]) == 1
    assert "error" in json.loads(capsys.readouterr().out)
    assert all(not list(root.iterdir()) for root in workspace)


@pytest.mark.parametrize("agent,folder", [("codex", ".agents"), ("claude", ".claude")])
@pytest.mark.parametrize("project", [True, False])
def test_install_without_overwriting(workspace, capsys, agent, folder, project):
    home, cwd = workspace
    dest = (cwd if project else home) / folder / "skills" / "strata" / "SKILL.md"
    args = ["skill", "--install", agent, "--json"]
    if project:
        args.append("--project")
    for first in (True, False):
        assert cli.main(args) == 0
        result = json.loads(capsys.readouterr().out)
        assert Path(result["path"]) == dest
        assert result["installed"] is first
        assert dest.read_bytes() == SKILL
    assert not list((home if project else cwd).iterdir())
    dest.write_text("My custom skill")
    assert cli.main(args) == 1
    assert "error" in json.loads(capsys.readouterr().out)
    assert dest.read_text() == "My custom skill"


def test_existing_codex_link_is_reused(workspace, capsys, monkeypatch):
    home, project = workspace
    monkeypatch.setenv("CODEX_HOME", str(home / "custom"))
    skills = home / "custom" / "skills"
    skills.mkdir(parents=True)
    (project / "SKILL.md").write_bytes(SKILL)
    (skills / "strata").symlink_to(project, target_is_directory=True)
    assert cli.main(["skill", "--install", "codex", "--json"]) == 0
    assert not json.loads(capsys.readouterr().out)["installed"]
    assert (skills / "strata").is_symlink()
    assert not (home / ".agents").exists()


@pytest.mark.parametrize("returncode", [0, 7])
def test_run_json_with_noisy_editor(tmp_path, returncode):
    file = str(tmp_path / "first draft.docx")
    editor = (
        "import sys; from docx import Document; "
        "doc = Document(); doc.add_paragraph('Launch'); doc.save(sys.argv[1]); "
        "print('Saved'); print('Details', file=sys.stderr); sys.exit(int(sys.argv[2]))"
    )
    proc = subprocess.run(
        [sys.executable, "-m", "strata.cli", "run", file, "--json", "--author", "agent:test",
         "--", sys.executable, "-c", editor, file, str(returncode)],
        capture_output=True, text=True,
    )
    assert proc.returncode == returncode
    data = json.loads(proc.stdout)
    assert data["exit_code"] == returncode
    assert data["commit"]["author"] == "agent:test"
    assert "Saved" in proc.stderr and "Details" in proc.stderr
