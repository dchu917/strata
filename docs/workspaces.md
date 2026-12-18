# Shared Office workspaces

[Start a workspace](../README.md#multi-agent-editing) on a local filesystem shared by
the participating processes. Use the same version of Strata in each process. The
watcher polls every two seconds by default. `--interval 1` selects one second.
Ctrl-C stops polling. Submissions and decisions persist across restarts.

## Files and history

For `launch.pptx`, main is the original file and `launch.pptx.strata/` contains
`draft.pptx`, a file per branch, `state.json` and local coordination locks.
Keep these files together and private. Each working copy has its own embedded
history, so budget space for a whole tracked file per branch. Branch names use
lowercase letters, digits, hyphens and underscores. Creating a new branch copies
the latest draft. Existing branches can be reused for another round of edits.

While the workspace is present, Strata guards main and the draft against ordinary
editing commands. To return to standalone editing, stop all writers and move the
entire workspace folder to a safe archive. The last approved Office file still
contains its history. Keep the workspace if you need pending work or review notes.

## Sync behavior

- Every branch starts unsubmitted. Submitting marks the recorded commit at the
  branch tip ready, including an unchanged branch that has finished its task.
  Further edits require another submission. Only submitted commits enter the draft.
- Sync integrates submissions in branch creation order within each pass. To
  catch up, a branch whose entire history is already in the draft advances to
  the draft. An agent with independent work can explicitly merge the draft
  into its own branch and resolve conflicts there before submitting.
- A running `strata run` or Python session holds its branch lock. An overlapping
  submission may report `queued`. The watcher retries after the editor finishes.
  Close Office windows and record any uncommitted branch edits before retrying.
  If an exporter removes history, inspect `strata status` and confirm you have
  the correct backup before recovery.
- Conflicts stop the integration before Office files are replaced. Review
  `strata sync launch.pptx --json` for the branch and alternatives (exit 3).
  After choosing, run e.g. `strata sync launch.pptx --resolve agent2=theirs`.
  The choice applies to all conflicts with that branch. `mine` keeps the
  draft's side, `theirs` takes the branch's side, and `both` follows the
  [format's merge rules](../README.md#working-with-other-people). Repeat
  `--resolve` for additional branches. A watcher never chooses a resolution.
- Writes use a verified staged package and atomic replacement of each file.
  The folder as a whole is not transactional. After interruption, inspect the
  main log and branch files before retrying sync. A missing or damaged copy
  needs recovery from a trusted backup. Keep the workspace on a filesystem
  with reliable local file locking. Independently mirrored cloud folders
  cannot coordinate concurrent writers this way.

## Review boundary

Use `strata review launch.pptx --json` to see outstanding branches, previous
decisions and a diff against main. Review the rendered draft too. In Excel,
check recalculated formulas before approval. If recalculation needs a save,
make the change on a branch and resubmit.

A request records the requester, assigned reviewer, branch list, commit IDs and
SHA-256 digests of main and draft. The reviewer must be a different label from
the requester. Decisions require the current request ID. A request for changes
requires a comment and a revised draft before a new review. Approval creates
one merge commit on main with the reviewed draft as the merged parent. Agent
commits retain their own IDs. Use those IDs with `strata show` since branch
version numbers may overlap.

This is a trusted local workflow. Identities are labels, decisions are unsigned,
and pending branch files are visible to anyone who can read the folder. Use
filesystem permissions to control access. A clean external copy made with
`strata strip launch.pptx -o share.pptx` omits the history and approval record.
