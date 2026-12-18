---
name: strata
description: Track local .docx, .pptx and .xlsx deliverables when creating or editing them. Use alongside the usual Office authoring tools. Also use to compare versions, restore a draft, merge copies or remove embedded Strata history before sharing.
---

# Strata

Keep the user's working history inside their Office file. Honor requests to skip
tracking. Leave read-only inputs and temporary renders alone. If the CLI is
missing, install it with `uv tool install git+https://github.com/dchu917/strata`
when authorized, or report the missing tool.

Use your own identity in place of `agent:codex` (e.g. `agent:claude` for Claude Code).
The commands below use a shell variable `file` containing the working path.

## Create or edit

- **New file:** choose a fresh path. Strata caches history by path, so reusing an
  unrelated file's name can reattach old data. After the final export, run
  `strata commit "$file" --author agent:codex -m "Initial draft" --json`.
- **Existing file:** first run `strata status "$file" --json`. If `open_in_app`
  is true, wait for the user to close it. If `history_missing_from_file` is true,
  check that the cached history belongs to this document before writing.
  To deliver a separate revision, start with a copy at a fresh path and edit that copy.

Wrap the actual editing or replacement command. Substitute your own editor below.
It must write back to the same path. Strata records earlier user changes separately
and preserves history even when the editor rebuilds the file.

```bash
strata run "$file" --author agent:codex -m "Update launch date" --json -- python edit.py "$file"
```

With the Python package installed in the editor's environment, you can instead
write to `s.path` inside `with strata.session(file, author="agent:codex") as s:`.
A failed edit can still change the file. Inspect status and log before retrying.

After the last write, run both checks.

```bash
strata verify "$file" --json
strata status "$file" --json
```

Require `ok: true`, `tracked: true`, `history_missing_from_file: false` and
`unrecorded_changes: false`. If tracking fails, preserve the work and tell the user.

## Branches and review

When several agents share a local folder, the coordinator runs
`strata branch "$main" agent1 agent2 agent3 --json` on a tracked file and gives
each agent its branch path. List existing paths with `strata branch "$main" --json`.
Keep `strata sync "$main" --watch --json` running for automatic retries if needed.

Edit only your named branch using the normal workflow above. After your checks
pass and your task is complete, run `strata submit "$main" agent1 --json` with
your branch name. Private edits stay local until submitted. Check for queued
submissions or conflicts. Get the user's resolution before using
`strata sync "$main" --resolve agent1=theirs` (mine means draft, theirs means branch).

Inspect `strata review "$main" --json` and the draft. When all branches are done,
request review with `strata review "$main" request --author agent:lead --reviewer user:NAME --json`.
Give the assigned human the request ID and diff. Approval publishes to main.
Never impersonate a reviewer or treat submitting work as permission to approve it.
Address requested changes on your branch and resubmit for fresh review.

## Inspect, restore or merge

- Read history with `strata log "$file" --json`. Use `strata diff "$file" v1 v2 --json`
  for two revisions, omit both revisions for pending edits, or use
  `strata show "$file" v1 --json` to inspect old text. Revisions include `HEAD`,
  `HEAD~1` and commit IDs.
- Check the latest author and pending edits before using `strata undo "$file" --author agent:codex`.
  Undo targets the latest change, whoever made it. To restore a specific version,
  use `strata restore "$file" v1 --author agent:codex`. Both record a new version.
- For copies with shared history, run
  `strata merge "$file" "$other" --author agent:codex --json`. Exit 3 leaves both
  unchanged. Show the user each conflict's `where`, `mine` and `theirs` and get their
  choice before retrying with `--keep mine`, `--keep theirs` or `--keep both`.
  The choice applies to all conflicts. A whole-workbook conflict allows only mine or theirs.
- Excel merges match addresses. Review row moves and sorts. Keeping both puts
  alternatives on a review sheet and retains your active value. Cell merges clear
  cached formula results. Recalculate and verify results before relying on them.

## Share or compact

Deleted slides, old text, values and formulas travel with tracked files. For
external sharing, keep the working file private unless sharing history was requested.
Use `strata strip "$file" -o "$copy"` with a fresh path and the original extension.
Check `strata status "$copy" --json` for `tracked: false` and zero versions. Never
commit the stripped copy. Collaborators need a tracked copy to merge.

Byte compression is automatic. To repack older history, use
`strata compact "$file" -o "$copy"` and verify the new copy. Only use
`strip --in-place` or `prune` when the user explicitly requests discarding history.
