---
name: strata
description: Use whenever you edit, review or roll back a .pptx or .docx file. Strata keeps version history inside the file itself, so your edits are recorded as attributed versions, the user's own edits stay separate from yours, and anything can be undone. Also use to answer "what changed in this deck/doc" or "bring back the old version".
---

# Strata: version history inside .pptx and .docx

The `strata` CLI reads and writes history stored in the document itself. Every command
takes `--json`. Versions are named `v3`, `HEAD`, `HEAD~1`.

## Before you edit a document

```bash
strata status FILE --json
```

If `unrecorded_changes` is true, the user edited the file since the last version. You do
not need to do anything about it: `strata run` records their edits as their own version
before yours. Read `strata diff FILE` if you want to know what they changed.

If `open_in_app` is true, the user has the file open. Do not edit it; ask them to close it.

## Editing

Wrap whatever makes the edit, so it becomes one version credited to you:

```bash
strata run FILE --author agent:claude -m "Tighten the market slide" -- python edit_deck.py FILE
```

Leave out `-m` and the message is written from the diff. In Python:

```python
import strata
with strata.session(path, author="agent:claude", message="Tighten the market slide") as s:
    ...  # edit s.path with python-pptx, python-docx, or anything else
```

If you already edited the file without wrapping, run `strata commit FILE --author agent:claude -m "..."`.

## Looking at history

| Need | Command |
|---|---|
| List versions | `strata log FILE --json` |
| What changed between two versions | `strata diff FILE v2 v5 --json` |
| What changed since the last version | `strata diff FILE --json` |
| Read an old version's text without restoring it | `strata show FILE v2` |
| Get an old version as a separate file | `strata export FILE v2 -o old.pptx` |

## Undoing

```bash
strata restore FILE v2 --author agent:claude
```

This adds a new version with v2's content. Nothing is deleted, so a restore can be undone
by restoring the version before it.

## Sending a file to someone else

Old versions travel inside the file, including deleted slides and earlier wording. Before a
file leaves the user's hands, make a clean copy and send that:

```bash
strata strip FILE -o FILE-to-send.pptx
```

Do not run `strip --in-place` or `prune` unless the user asks: both delete history for good.
