<picture>
  <source media="(max-width: 640px)" srcset="docs/assets/strata-mobile.png">
  <source media="(prefers-reduced-motion: reduce)" srcset="docs/assets/strata-social.png">
  <img src="docs/assets/strata.svg" width="100%" alt="Strata — Git-like version control for everyday Office documents. Three revisions of a slide stack inside one file.">
</picture>

**One file carries its own history.** Send `deck.pptx` to a teammate and they can open it in
PowerPoint as usual. With Strata, they can also compare slides, restore an earlier draft, or
merge edits from two copies. The same commands work on Word paragraphs and Excel cells.

[Quick start](#quick-start) · [Multi-agent editing](#multi-agent-editing) · [Set up your agent](#for-agents) · [Merging](#working-with-other-people) · [Commands](#commands) · [File format](SPEC.md)

## Quick start

Install with [uv](https://docs.astral.sh/uv/). Strata runs locally on Python 3.9+ with just the standard library.

```bash
uv tool install git+https://github.com/dchu917/strata
```

Start with a closed copy of a deck. Record the first draft, change the launch date in PowerPoint,
then save and close the file before recording the second version.

```bash
strata commit deck.pptx -m "First draft"

# Edit, save and close deck.pptx.
strata commit deck.pptx -m "Move launch to July"
strata diff deck.pptx v1 v2
```

```diff
v1 → v2: Edit slide 1 “Launch”

Slide 1 “Launch”: modified
- Ship in June
+ Ship in July
```

Run `strata log deck.pptx` to see the history. Run `strata restore deck.pptx v1` to bring June
back as **v3**. The July draft stays available as **v2**.

> [!IMPORTANT]
> A tracked file includes deleted slides, earlier wording and old workbook values.
> For a copy without Strata history, run `strata strip deck.pptx -o share.pptx`.
> Some editors remove embedded history on save. [Check your editor](#checking-office-saves) before relying on it.

## Multi-agent editing

**Three agents can work in parallel and return one PowerPoint deck for review.**
Give each agent a copy of the same tracked `launch.pptx`. Codex writes the overview,
Claude updates the demo, and Gemini revises the timeline. Each agent records its
edit with [`strata run`](#wrap-an-edit) and its own `--author` label.

![Three copies of v1. The overview becomes v2, the demo merges into v3, and the timeline merges into v4.](docs/assets/parallel-edits.svg)

One person or coordinating agent collects the copies and runs the merges in order.
Each merge updates only `launch.pptx`. Stop on a conflict and [review the choices](#working-with-other-people)
before continuing. Everyone needs the merged file to see the combined changes.

```bash
strata merge launch.pptx codex.pptx --author agent:coordinator &&
strata merge launch.pptx claude.pptx --author agent:coordinator &&
strata merge launch.pptx gemini.pptx --author agent:coordinator

strata verify launch.pptx
strata log launch.pptx
strata diff launch.pptx v1 HEAD
```

The log preserves each contributor's original commit. Use its ID to inspect an
individual draft with `strata show launch.pptx ID`. To revisit the starting point,
`strata restore launch.pptx v1` adds a new version and keeps the merged deck in history.

**Try it locally.** From a clone, run this [self-contained demo](examples/parallel_edits.py).
It simulates the three agents with local scripts, runs real merges and leaves the
four files in a fresh `strata-demo-*` folder. No model accounts or API keys needed.

```bash
uv run --isolated --no-project --with . --with python-pptx examples/parallel_edits.py
```

## Working with other people

Share a tracked file with a teammate. Once they send back their edited copy, merge it into yours.

```bash
strata merge deck.pptx deck-from-bob.pptx
```

Strata finds the last shared version and compares both copies with it.

| Changes since the shared version | Result |
|---|---|
| edited different slides, or different shapes on one slide | Both edits kept |
| edited different paragraphs of a Word file | Both edits kept |
| edited different cells on [compatible Excel sheets](#excel-workbooks) | Both edits kept |
| added slides | All kept, each where its author put it (yours first at the same spot) |
| one deleted a slide, the other didn't touch it | Deleted |
| changed the same shape, paragraph or cell differently | A **conflict**: nothing is written until you choose |

On a conflict, Strata shows what each side wrote and stops. Run the merge again with
`--keep mine`, `--keep theirs`, or `--keep both`. Keeping both puts the two slides or
paragraphs next to each other, yours first. For Excel cell conflicts, Strata keeps your
cell active and puts both alternatives on a review sheet.

Bob's file stays untouched. Send him the merged file and he can catch up by running
`strata merge deck-from-bob.pptx deck.pptx`. His versions appear under the merge
in `strata log` and can be restored by ID.

Both copies need a shared history. Use tracked files for collaboration and save
`strata strip` for copies that can leave the team without that history.

## Automatic version history

| Who edits | What records the version |
|---|---|
| An agent or script | `strata run FILE --author agent:name -- <command>`, or `with strata.session(path, author=...)` in Python. The edit becomes one version with a message written from the diff. |
| A person in PowerPoint, Word or Excel | `strata watch <folder>` records a version on every save. Saves made while the app has the file open are queued and folded in when it closes. |
| A person, with no watcher running | The next Strata command that writes the file first records their edits as their own version, credited to the name in the file's "last modified by" field. An agent's work is never mixed into the same version as a person's. |

`restore` never discards anything: it captures unrecorded edits first, then adds the old
state as a new version, so a restore can itself be undone.

## For agents

Working with several agents? [Split a deck into parallel assignments and merge the results](#multi-agent-editing).

**Paste this into your agent** to set up version history for local Office files.

```text
Set up Strata for my local Word, PowerPoint and Excel files.
If needed, run `uv tool install git+https://github.com/dchu917/strata`.
If you're Codex, run `strata skill --install codex`.
If you're Claude Code, run `strata skill --install claude`.
Read and follow the output of `strata skill`. Verify setup without
changing my documents.
```

### Install from the terminal

Run the install once, then choose the command for your agent. No clone required.

```bash
uv tool install git+https://github.com/dchu917/strata
```

| Agent | Command |
|---|---|
| [Codex](https://developers.openai.com/codex/skills/) | `strata skill --install codex` |
| [Claude Code](https://code.claude.com/docs/en/skills) | `strata skill --install claude` |
| Other agents | `strata skill` prints the [same instructions](skill/strata/SKILL.md) offline |

Start a new session after installation. For a single project, run
`strata skill --install codex --project` or `strata skill --install claude --project`
from its root. The installer prints the destination,
leaves existing instructions intact and can be run again to check the install.
If your shell can't find `strata`, run `uv tool update-shell` and reopen it.

For agents that read project instructions, add this line to the instructions file.

```text
Before creating or editing local .docx, .pptx or .xlsx files, run `strata skill` and follow its instructions.
```

### Wrap an edit

Keep your usual authoring tool. Replace `python edit.py` below with the command
that writes the file. Use your own agent name, such as `agent:claude` for Claude Code.

```bash
strata status deck.pptx --json
# Stop if open_in_app is true.
strata run deck.pptx --author agent:codex -m "Move launch to July" --json -- python edit.py deck.pptx
strata verify deck.pptx --json
strata status deck.pptx --json
```

`run` records pending user edits separately, then records the agent's changes.
With `--json`, the editor's output goes to stderr so stdout contains one JSON
result. Check the exit code, then look for `ok: true` from verify and
`tracked: true` with `unrecorded_changes: false` from status.

For a new file, use a fresh path and run `strata commit deck.pptx --author agent:codex -m "Initial draft"`
after export. Use `strata strip deck.pptx -o share.pptx` for an external copy without history.

## Commands

| Command | What it does |
|---|---|
| `strata skill [--install codex\|claude] [--project]` | Read the agent instructions or install the skill |
| `strata status FILE` | Tracked or not, latest version, unrecorded changes |
| `strata log FILE` | Versions, newest first |
| `strata diff FILE [A] [B]` | What changed. Default: latest version vs the file now |
| `strata show FILE [REV]` | The text of a version |
| `strata commit FILE [-m MSG]` | Record the file as it is now |
| `strata capture FILE` | Record unrecorded edits as an automatic version |
| `strata run FILE -- CMD…` | Run an editing command and record its result |
| `strata restore FILE REV` | Bring a version back as a new version |
| `strata undo FILE` | Undo the latest change, recorded or not; run again to redo |
| `strata merge FILE OTHER [--keep mine\|theirs\|both]` | Bring another copy's changes into FILE |
| `strata export FILE REV -o OUT` | Write one version to a new file, with no history inside |
| `strata strip FILE -o OUT` | A copy with no history, for sending out |
| `strata prune FILE --keep N` | Forget all but the newest N versions |
| `strata compact FILE [-o OUT]` | Repack an existing history with byte deltas and keep every version |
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

## Excel workbooks

```bash
strata commit report.xlsx -m "Initial workbook"
strata run report.xlsx --author agent:codex -- python update.py report.xlsx
strata diff report.xlsx v1 v2
strata show report.xlsx v1
strata merge report.xlsx reviewed.xlsx
```

Comparisons show sheet names, addresses, stored values, style indexes and formula
text. Excel displays numbers using cell formats. Strata reports the stored values
and does not evaluate formulas. A cached result changing on its own is a package
change. Full workbook snapshots include charts, styles, hidden sheets and other
parts even if the text view omits them.

Excel merges match cells by address on compatible sheets. Independent changes
combine. A conflicting cell stops the merge until you select `--keep mine`,
`--keep theirs` or `--keep both`. The last choice keeps your cell active and
records both alternatives as text on a new review sheet. After a cell merge
Strata clears stale formula caches and requests recalculation on open. Recalculate
in Excel before relying on the results, especially in manual calculation mode.

If layout, style tables, grouped formulas or related parts prevent a safe cell
merge, Strata reports a whole-workbook conflict. In that case mine or theirs
selects the entire workbook. Both originals remain in history. Align structural
changes first if you need to combine individual cells. Row insertions and sorts
can change the meaning of an address, so review the diff before merging.

Use `.xlsx` for workbooks. Binary Excel, macro-enabled files, CSV and native
cloud sheets are outside this workflow. Some editors discard custom XML. Use
`strata run` around exporters and keep a backup until you test your Office version.

## Compact history

Word documents, PowerPoint decks and Excel workbooks use compact history by default. Strata
stores unchanged parts once. During normal writes, it copies unchanged
byte ranges from earlier parts and stores the new bytes. It saves a full part
when a patch would save too little space or make the chain too long.

To compact an older tracked file and keep the original, create a separate copy.

```bash
strata compact deck.pptx -o compact.pptx
strata verify compact.pptx
strata compact report.docx -o compact.docx
strata verify compact.docx
strata compact report.xlsx -o compact.xlsx
strata verify compact.xlsx
```

Without `-o`, compact updates a closed file in place. It verifies the repacked
history before writing. All version numbers and commit IDs stay the same.
Files with byte deltas use format 2. This reader opens both formats. Older
format-1 readers cannot read a format-2 history. The visible Office document
remains independent of those deltas.

## Running checks

From a clone, use `uv tool install --editable .` for a CLI that picks up local code changes.
To install the development dependencies and run the suite, use the following commands.

```bash
uv venv
uv pip install -e ".[dev]"
.venv/bin/python -m pytest -ra
```

The suite uses synthetic files and isolated caches. It compares randomized
Excel merges with a three-way reference calculation, checks each of 74
revisions against its original worksheet bytes and tests conflict handling,
compaction, pruning, undo, rollback and damaged histories. Set
`STRATA_REQUIRE_CALC=1` to require the independent LibreOffice Calc
recalculation test. GitHub Actions requires it on Python 3.14.

## What has been tested

| Check | Result |
|---|---|
| Automated tests for PPTX, DOCX and XLSX, including compaction, restore, pruning and damaged patches | Pass |
| Copies of 5 real decks from this Mac, up to 9.4 MB and 743 parts | Removing the history gives back the original bytes; history verifies |
| python-pptx and python-docx edit a tracked file | History kept |
| Merge tests: different slides, same slide different shapes, conflicts with each `--keep`, slides added both sides, deletes, pictures, Word paragraphs, fast-forward and merging back | Pass |
| Merge two edited copies of a real 20-slide deck from this Mac | All four edits and the added slide kept; history verifies; LibreOffice renders all 21 slides; PowerPoint opens it with no repair prompt |
| PowerPoint and Word (Mac) open a tracked file | Open cleanly, no repair prompt |
| Native Excel save | Not yet verified. |
| LibreOffice Writer saves a tracked .docx | History kept |
| LibreOffice Impress saves a tracked .pptx | History dropped by the app, then put back from the safety copy (below) |

## Things to know

- **Old versions ship with the file.** Anyone you send a tracked file to can recover deleted
  slides, earlier wording and previous workbook values. Send `strata strip` or `strata export` output instead.
- **The first version roughly doubles the file size**, because the history holds its own copy
  of every part. After that, a version costs only the parts that changed; an unchanged image
  is stored once across all versions.
- **Apps that drop the history.** Each write also leaves a copy of the history in
  `~/.cache/strata/history`, keyed by file path. If an app saves the file without the history,
  Strata puts it back on its next write. This works on the machine that made the copy, and
  only while the file keeps its path. `strip --in-place` deletes the safety copy too.
- **A file open in PowerPoint, Word or Excel is read-only to Strata.** The app would overwrite the
  new history on its next save, so writes are refused until it closes. `strata watch` queues
  versions in the meantime.
- **Google Slides, Google Docs and Keynote** rebuild the file on export, so expect them to
  drop the history like Impress does.

## Checking Office saves

```bash
scripts/office-save-test.sh start deck.pptx report.docx model.xlsx
# open each file in PowerPoint, Word or Excel, change some text, save, quit the app
scripts/office-save-test.sh check deck.pptx report.docx model.xlsx
```

`check` prints PASS when the history is still in the file and the app's edit shows up as a
change, and FAIL when the app dropped the history.

## Repository layout

| Path | What it is |
|---|---|
| `strata/opc.py` | Reads and writes the Office package; adds and removes the history part |
| `strata/store.py` | The history: content-addressed objects, commits, prune, verify |
| `strata/delta.py` | Byte differences between revisions of a part |
| `strata/semantic.py` | Slide, paragraph and cell comparisons and automatic messages |
| `strata/excel.py`, `strata/excel_merge.py` | Excel cell comparisons and three-way merges |
| `strata/merging.py` | Three-way merge of two copies: by slide and shape, or by paragraph |
| `strata/document.py` | `Document` and `Session`, the main API |
| `strata/watch.py` | The save watcher |
| `strata/cache.py` | The per-machine safety copy of each history |
| `strata/cli.py` | The `strata` command |
| `scripts/office-save-test.sh` | Checks that PowerPoint, Word or Excel keeps the history on save |
| `skill/strata/SKILL.md` | Instructions for agents |
| `SPEC.md` | The file format |
