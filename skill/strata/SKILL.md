---
name: strata
description: Use whenever you create, edit, review, undo or merge a .pptx, .docx or .xlsx file. Strata keeps version history inside the file itself, so your edits are recorded as attributed versions, the user's own edits stay separate from yours, anything can be undone, and two people's copies can be merged. Also use to answer "what changed in this deck/doc", "bring back the old version" or "combine my copy with theirs".
---

# Strata: version history inside .pptx, .docx and .xlsx

Use the `strata` command. Add `--json` to any command for machine-readable output.
Versions are named `v3`, `HEAD`, `HEAD~1`, or by commit id.

## The four things you will do

**1. Check before editing**

```bash
strata status FILE --json
```

- `open_in_app: true`: the user has the file open. Do not edit it; ask them to close it.
- `unrecorded_changes: true`: the user edited it since the last version. Nothing to do:
  step 2 records their edits as their own version before yours.

**2. Edit, wrapped, so the edit becomes one version credited to you**

```bash
strata run FILE --author agent:claude -m "Tighten the market slide" -- python edit.py FILE
```

Or in Python: `with strata.session(path, author="agent:claude", message="..."): ...` and edit
`path` with python-pptx, python-docx or anything else inside the block. If you already edited
without wrapping: `strata commit FILE --author agent:claude -m "..."`.

**3. Look and undo**

| Need | Command |
|---|---|
| Versions, newest first | `strata log FILE --json` |
| What changed since the last version / between two | `strata diff FILE --json` / `strata diff FILE v2 v5 --json` |
| An old version's text, without restoring | `strata show FILE v2` |
| Undo the latest change (again to redo) | `strata undo FILE --author agent:claude` |
| Bring back a specific version | `strata restore FILE v2 --author agent:claude` |

Undo and restore add a new version; nothing is ever deleted.

**4. Merge someone else's copy**

```bash
strata merge FILE OTHER --json
```

`result` is `merged`, `fast-forward` (FILE just catches up), `up-to-date`, or `conflicts`
(exit code 3, nothing written). On conflicts, show the user each conflict's `where`, `mine`
and `theirs`, and ask which to keep. Then run again with `--keep mine`, `--keep theirs` or
`--keep both`. Do not choose for them unless they told you to. OTHER is never changed.

## Excel

Use Strata around the normal workbook authoring tool, including exporters that
rewrite the file. Compare values and formulas with `strata diff model.xlsx --json`.
Review the cell addresses after sorting or moving rows. A cell merge clears
cached formula results. Recalculate before using those values. For conflicting
cells, `--keep both` keeps the destination active and writes both alternatives
as text on a review sheet. If the conflict covers the entire workbook, explain
that mine or theirs selects one complete workbook and ask which to keep.

## Rules

- Sending a file out: old versions (deleted slides, text and cells) travel inside it. Make
  a clean copy and send that: `strata strip FILE -o FILE-to-send.pptx`. But to merge later,
  the other person needs the tracked file itself.
- Do not run `strip --in-place` or `prune` unless the user asks: both delete history for good.
- Word, PowerPoint and Excel writes automatically use byte deltas when they save space.
  To compact an existing history, keep the source extension and choose a fresh output path.
  Use `strata compact report.docx -o compact.docx` for Word,
  `strata compact deck.pptx -o compact.pptx` for PowerPoint or
  `strata compact report.xlsx -o compact.xlsx` for Excel. Run `strata verify` on the
  output. All versions remain recoverable with a format 2 reader.
