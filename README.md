# Strata

Version history that lives inside a `.pptx` or `.docx` file. The file stays a normal
PowerPoint or Word document; the history travels with it as one extra part. Think of it
as single-file git, with two differences: versions are recorded automatically, and diffs
are by slide and paragraph instead of by line.

```
$ strata log deck.pptx
v3   291940a8  2026-12-15 11:54  unknown            Edit slide 3 “Team” (auto)
v2   8afd4872  2026-12-15 11:54  agent:claude       Edit slide 2 “Market size” (auto)
v1   131b6cfa  2026-12-15 11:54  user:david         First draft

$ strata diff deck.pptx v1 v3
v1 → v3: Edit slides 2, 3

Slide 2 “Market size”: modified
  - Body of Market size
  + TAM is $6.2B, up from $4B
Slide 3 “Team”: modified
  - Body of Team
  + Hired a CFO
```

## Install

```bash
uv tool install git+https://github.com/dchu917/strata
```

or, from a clone, `uv tool install --editable .` so changes to the code take effect at once.
No dependencies beyond Python 3.9+.

To let Claude Code (or another agent that reads skills) use it, link the skill:

```bash
ln -s "$PWD/skill/strata" ~/.claude/skills/strata
```

For development: `uv venv && uv pip install -e ".[dev]" && .venv/bin/pytest`.

## Repository layout

| Path | What it is |
|---|---|
| `strata/opc.py` | Reads and writes the Office package; adds and removes the history part |
| `strata/store.py` | The history: content-addressed objects, commits, prune, verify |
| `strata/semantic.py` | Slide- and paragraph-level diffs and auto-written messages |
| `strata/document.py` | `Document` and `Session`, the main API |
| `strata/watch.py` | The save watcher |
| `strata/cache.py` | The per-machine safety copy of each history |
| `strata/cli.py` | The `strata` command |
| `scripts/office-save-test.sh` | Checks that PowerPoint or Word keeps the history on save |
| `skill/strata/SKILL.md` | Instructions for agents |
| `SPEC.md` | The file format |

## How versions get recorded without anyone committing

| Who edits | What records the version |
|---|---|
| An agent or script | `strata run FILE --author agent:name -- <command>`, or `with strata.session(path, author=...)` in Python. The edit becomes one version with a message written from the diff. |
| A person in PowerPoint or Word | `strata watch <folder>` records a version on every save. Saves made while the app has the file open are queued and folded in when it closes. |
| A person, with no watcher running | The next Strata command that writes the file first records their edits as their own version, credited to the name in the file's "last modified by" field. An agent's work is never mixed into the same version as a person's. |

`restore` never discards anything: it captures unrecorded edits first, then adds the old
state as a new version, so a restore can itself be undone.

## Commands

| Command | What it does |
|---|---|
| `strata status FILE` | Tracked or not, latest version, unrecorded changes |
| `strata log FILE` | Versions, newest first |
| `strata diff FILE [A] [B]` | What changed. Default: latest version vs the file now |
| `strata show FILE [REV]` | The text of a version |
| `strata commit FILE [-m MSG]` | Record the file as it is now |
| `strata capture FILE` | Record unrecorded edits as an automatic version |
| `strata run FILE -- CMD…` | Run an editing command and record its result |
| `strata restore FILE REV` | Bring a version back as a new version |
| `strata export FILE REV -o OUT` | Write one version to a new file, with no history inside |
| `strata strip FILE -o OUT` | A copy with no history, for sending out |
| `strata prune FILE --keep N` | Forget all but the newest N versions |
| `strata verify FILE` | Check every stored version against its hash |
| `strata watch PATH…` | Record a version on every save |

Versions are named `v3`, `HEAD`, `HEAD~1`, or by commit id prefix. Every command takes
`--json`. Set `STRATA_AUTHOR` or pass `--author` to say who is editing.

## From Python

```python
import strata
from pptx import Presentation

with strata.session("deck.pptx", author="agent:claude") as s:
    prs = Presentation(s.path)
    prs.slides[1].shapes.title.text = "Market size: $6.2B"
    prs.save(s.path)

doc = strata.open("deck.pptx")
doc.log()                  # list of versions
doc.diff("v1", "v2")       # structured diff
doc.text("v1")             # text of an old version
```

## What has been tested

| Check | Result |
|---|---|
| 20 automated tests (pptx and docx; commit, diff, restore, sessions, watcher, prune, strip) | Pass |
| Copies of 5 real decks from this Mac, up to 9.4 MB and 743 parts | Removing the history gives back the original bytes; history verifies |
| python-pptx and python-docx edit a tracked file | History kept |
| PowerPoint and Word (Mac) open a tracked file | Open cleanly, no repair prompt |
| PowerPoint and Word **save** a tracked file | **Not tested yet.** Custom XML parts are the documented way to carry extra data through Office saves, but it needs one check on an activated copy of Office (see below). |
| LibreOffice Writer saves a tracked .docx | History kept |
| LibreOffice Impress saves a tracked .pptx | History dropped by the app, then put back from the safety copy (below) |

## Things to know

- **Old versions ship with the file.** Anyone you send a tracked file to can recover deleted
  slides and earlier wording. Send `strata strip` or `strata export` output instead.
- **The first version roughly doubles the file size**, because the history holds its own copy
  of every part. After that, a version costs only the parts that changed; an unchanged image
  is stored once across all versions.
- **Apps that drop the history.** Each write also leaves a copy of the history in
  `~/.cache/strata/history`, keyed by file path. If an app saves the file without the history,
  Strata puts it back on its next write. This works on the machine that made the copy, and
  only while the file keeps its path. `strip --in-place` deletes the safety copy too.
- **A file open in PowerPoint or Word is read-only to Strata.** The app would overwrite the
  new history on its next save, so writes are refused until it closes. `strata watch` queues
  versions in the meantime.
- **Google Slides, Google Docs and Keynote** rebuild the file on export, so expect them to
  drop the history like Impress does.

## Checking PowerPoint and Word saves

```bash
scripts/office-save-test.sh start deck.pptx report.docx
# open each file in PowerPoint or Word, change some text, save, quit the app
scripts/office-save-test.sh check deck.pptx report.docx
```

`check` prints PASS when the history is still in the file and the app's edit shows up as a
change, and FAIL when the app dropped the history.

The format is specified in [SPEC.md](SPEC.md). An agent skill is in
[skill/strata/SKILL.md](skill/strata/SKILL.md).
