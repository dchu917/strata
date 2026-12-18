"""Command line for Strata. Every command takes --json for agents."""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

from . import cache, locks, opc, semantic
from .document import Document, Session, public
from .opc import StrataError
from .store import History
from .watch import Watcher
from .workspace import Workspace


def _when(iso: str) -> str:
    try:
        t = datetime.strptime(iso, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)
        return t.astimezone().strftime("%Y-%m-%d %H:%M")
    except ValueError:
        return iso


def _size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return ""


def _line(c: dict) -> str:
    auto = " (auto)" if c.get("auto") else ""
    return f"{c['version']:<5}{c['id'][:8]}  {_when(c['time'])}  {c['author']:<18} {c['message']}{auto}"


def _emit(args, data, text: str) -> None:
    print(json.dumps(data, indent=2, ensure_ascii=False) if args.json else text)


def cmd_status(args) -> int:
    s = Document(args.file).status()
    if s["history_missing_from_file"]:
        text = (f"{args.file}: the last app to save this file dropped its history. "
                f"{s['versions']} version(s) are safe in this Mac's copy and go back in on the next commit.")
        if s["unrecorded_changes"]:
            text += f"\nunrecorded changes: {s['pending']}"
    elif not s["tracked"]:
        text = f"{args.file}: no history yet. Any commit, session or watch will start one."
    else:
        h = s["head"]
        text = (f"{args.file}: {s['versions']} version(s), latest {h['version']} by {h['author']} "
                f"on {_when(h['time'])}: {h['message']}\n"
                f"history {_size(s['history_bytes'])} of {_size(s['file_bytes'])}")
        if s["unrecorded_changes"]:
            text += f"\nunrecorded changes: {s['pending']}"
        if s["open_in_app"]:
            text += "\nopen in another app: read-only until it is closed"
    _emit(args, s, text)
    return 0


def cmd_log(args) -> int:
    log = Document(args.file).log()
    lines = []
    for c in log:
        lines.append(_line(c))
        lines += ["     ↳ their " + _line(m) for m in c.get("merged_versions", [])]
    _emit(args, log, "\n".join(lines) or "no versions recorded yet")
    return 0


def cmd_commit(args) -> int:
    doc = Document(args.file)
    c = doc.commit(args.message, args.author)
    if c is None:
        _emit(args, {"committed": False, "head": public(doc.head)}, "nothing new to record")
        return 0
    doc.save(force=args.force)
    _emit(args, {"committed": True, "commit": public(c)}, _line(public(c)))
    return 0


def cmd_capture(args) -> int:
    doc = Document(args.file)
    c = doc.capture()
    if c or not doc.tracked:
        doc.save(force=args.force)
    _emit(args, {"captured": bool(c), "commit": public(c) if c else None},
          _line(public(c)) if c else "nothing new to record")
    return 0


def cmd_diff(args) -> int:
    doc = Document(args.file)
    d = doc.diff(args.a, args.b)
    _emit(args, d, semantic.render(d))
    return 0


def cmd_show(args) -> int:
    doc = Document(args.file)
    text = doc.text(args.rev)
    _emit(args, {"version": args.rev or "working copy", "text": text}, text.rstrip("\n"))
    return 0


def cmd_export(args) -> int:
    Document(args.file).export(args.rev, args.output, with_history=args.with_history)
    _emit(args, {"written": args.output, "version": args.rev, "history": args.with_history},
          f"wrote {args.rev} to {args.output}" + ("" if args.with_history else " (no history inside)"))
    return 0


def cmd_restore(args) -> int:
    doc = Document(args.file)
    c = doc.restore(args.rev, args.author)
    if c is None:
        _emit(args, {"restored": False}, f"the file already matches {args.rev}")
        return 0
    doc.save(force=args.force)
    _emit(args, {"restored": True, "commit": public(c)}, _line(public(c)))
    return 0


def cmd_undo(args) -> int:
    doc = Document(args.file)
    c = doc.undo(args.author)
    if c is None:
        _emit(args, {"undone": False}, "nothing to undo")
        return 0
    doc.save(force=args.force)
    _emit(args, {"undone": True, "commit": public(c)}, _line(public(c)) + "\n(run undo again to redo)")
    return 0


def _conflict_lines(conflicts: list) -> list[str]:
    lines = []
    for i, c in enumerate(conflicts, 1):
        lines.append(f"  {i}. {c['where']}: {c['problem']}")
        for side in ("mine", "theirs"):
            if c[side]:
                text = " / ".join(c[side])
                lines.append(f"       {side + ':':<8}{text[:110] + ('…' if len(text) > 110 else '')}")
    return lines


def cmd_merge(args) -> int:
    doc = Document(args.file)
    r = doc.merge(args.other, keep=args.keep, author=args.author)
    me, them = os.path.basename(args.file), r["from"]
    if r["result"] == "conflicts":
        n = len(r["conflicts"])
        whole = any(c["where"] == "Entire workbook" for c in r["conflicts"])
        both = ("  --keep both     keep your conflicting cells active and list both versions on a review sheet"
                if opc.kind_of(doc.clean.get) == "xlsx" else
                "  --keep both     keep both (slides side by side; paragraphs one after the other)")
        text = "\n".join([f"Not merged: {n} conflict{'s' if n > 1 else ''}. Both copies changed the same thing.",
                          *_conflict_lines(r["conflicts"]), "",
                          "Choose which entire workbook to keep:" if whole else
                          "Choose what to keep, then run the merge again with one of:",
                          f"  --keep mine     keep your version of {'each' if n > 1 else 'it'}",
                          f"  --keep theirs   keep the version in {them}",
                          *([] if whole else [both]),
                          f"Nothing was written. {me} and {them} are unchanged."])
        _emit(args, r, text)
        return 3
    if r["result"] == "up-to-date":
        _emit(args, r, f"{me} already has everything in {them}")
        return 0
    doc.save(force=args.force)
    if r["result"] == "fast-forward":
        text = f"{me} had no changes of its own, so it now matches {them}: {r['summary']}"
    else:
        text = (f"Merged {them} into {me} as {r['commit']['version']}: {r['summary']}"
                f" ({r['versions_added']} of their version{'s' if r['versions_added'] != 1 else ''} added to the history)")
        if r["conflicts"]:
            text += f"\nSettled {len(r['conflicts'])} conflict(s) by keeping {r['kept']}:\n" + "\n".join(_conflict_lines(r["conflicts"]))
    for note in r["notes"]:
        text += f"\nnote: {note}"
    text += f"\n{them} was not changed. To give them the merged result, send {me}."
    _emit(args, r, text)
    return 0


def cmd_strip(args) -> int:
    if not args.output and not args.in_place:
        raise StrataError("give -o OUTPUT for a clean copy, or --in-place to delete this file's history for good")
    doc = Document(args.file)
    out = args.output or args.file
    doc.export(None, out)
    _emit(args, {"written": out, "versions_removed": len(doc.history.chain()) if out == args.file else 0},
          f"wrote {out} with no history inside")
    return 0


def cmd_compact(args) -> int:
    def stamp(path):
        st = os.stat(path)
        return st.st_ino, st.st_size, st.st_mtime_ns

    original = stamp(args.file) if os.path.isfile(args.file) else None
    doc = Document(args.file)
    if not doc.tracked:
        raise StrataError("no embedded history to compact")
    out = args.output or args.file
    if args.output and os.path.lexists(out):
        raise StrataError("choose a new output path for the compact copy")
    if opc.lock_file(out):
        raise StrataError(f"{out} is open in another app; close it first")
    before = os.path.getsize(args.file)
    pack = doc.history.to_pack()
    check = History.from_pack(pack)
    if check.head != doc.history.head or check.commits != doc.history.commits or check.verify():
        raise StrataError("compaction verification failed; nothing written")
    count = len(check.chain())
    parts = opc.embed(doc.clean, pack, count)
    if (args.output and os.path.lexists(out)) or (not args.output and stamp(out) != original):
        raise StrataError("destination changed while compacting; nothing written")
    opc.write_package(out, parts)
    cache.write_backup(out, pack)
    after = os.path.getsize(out)
    _emit(args, {"written": out, "versions": count, "before_bytes": before, "after_bytes": after},
          f"{out}: {_size(before)} → {_size(after)}, kept {count} versions")
    return 0


def cmd_prune(args) -> int:
    doc = Document(args.file)
    n = doc.prune(args.keep)
    if n:
        doc.save(force=args.force)
    _emit(args, {"dropped": n, "versions": len(doc.history.chain())}, f"dropped {n} old version(s)")
    return 0


def cmd_verify(args) -> int:
    doc = Document(args.file)
    problems = doc.verify()
    _emit(args, {"ok": not problems, "problems": problems},
          "history is intact" if not problems else "\n".join(problems))
    return 1 if problems else 0


def cmd_run(args) -> int:
    command = args.command
    if not command:
        raise StrataError("give the command to run after --")
    with Session(args.file, args.author, args.message, force=args.force) as s:
        # Keep stdout parseable even when an editor prints progress.
        code = subprocess.call(command, stdout=2 if args.json else None)
    data = {"exit_code": code,
            "captured_before": public(s.captured) if s.captured else None,
            "commit": public(s.commit) if s.commit else None}
    lines = []
    if s.captured:
        lines.append("before: " + _line(public(s.captured)))
    lines.append(_line(public(s.commit)) if s.commit else "the command changed nothing")
    _emit(args, data, "\n".join(lines))
    return code


def cmd_skill(args) -> int:
    """Read the bundled skill offline or install just its instructions."""
    if args.project and not args.install:
        raise StrataError("--project requires --install codex or --install claude")
    source = Path(__file__).with_name("_skill") / "SKILL.md"
    if not source.is_file():  # Source checkout or editable installation.
        source = Path(__file__).resolve().parents[1] / "skill" / "strata" / "SKILL.md"
    content = source.read_bytes()
    if not args.install:
        markdown = content.decode("utf-8")
        _emit(args, {"skill": markdown}, markdown.rstrip())
        return 0

    root = Path.cwd() if args.project else Path.home()
    folder = ".agents" if args.install == "codex" else ".claude"
    directory = root / folder / "skills" / "strata"
    if not args.project and args.install == "codex" and not os.path.lexists(directory):
        # Avoid a second copy if a previous setup already linked the skill.
        legacy = Path(os.environ.get("CODEX_HOME") or root / ".codex") / "skills" / "strata"
        if os.path.lexists(legacy):
            directory = legacy
    target = directory / "SKILL.md"
    try:
        directory.mkdir(parents=True, exist_ok=False)
    except FileExistsError:
        if not target.is_file() or target.read_bytes() != content:
            raise StrataError(f"{directory} already exists. Review it before installing. Nothing overwritten.")
        installed = False
    else:
        with target.open("xb") as stream:
            stream.write(content)
        installed = True
    label = "Installed" if installed else "Already installed"
    _emit(args, {"agent": args.install, "path": str(target), "installed": installed},
          f"{label}: {target}\nStart a new agent session to use Strata.")
    return 0


def cmd_watch(args) -> int:
    Watcher(args.paths, recursive=args.recursive).run(interval=args.interval)
    return 0


def cmd_branch(args):
    data = Workspace(args.file).branch(args.names)
    _emit(args, data, "\n".join([f"draft: {data['draft']}", *[f"{n}: {p}" for n, p in data["branches"].items()]]))
    return 0


def cmd_sync(args):
    workspace = Workspace(args.file)

    def emit(result):
        if args.json:
            print(json.dumps(result), flush=True)
        elif result["result"] == "conflicts":
            print(f"Conflict with {result['branch']}. No files merged.", flush=True)
            print("\n".join(_conflict_lines(result["conflicts"])), flush=True)
        elif result["result"] == "synced":
            print(f"Draft: {result['draft']} ({result['head'][:10]})\n"
                  f"Submitted: {', '.join(result['submitted']) or 'none'}\n"
                  f"Working: {', '.join(result['working']) or 'none'}", flush=True)
        else:
            print(f"{result['result']}: {result['reason']}", flush=True)

    if args.cmd == "submit":
        result = workspace.submit(args.name)
    elif args.watch:
        if args.resolve:
            raise StrataError("resolve a specific conflict in a single sync, without --watch")
        workspace.branch([])  # Fail fast on missing configuration.
        try:
            workspace.watch(args.interval, emit)
        except KeyboardInterrupt:
            pass
        return 0
    else:
        resolutions = {}
        for entry in args.resolve:
            name, sep, choice = entry.partition("=")
            if not sep or name in resolutions:
                raise StrataError("use --resolve NAME=mine|theirs|both once per conflicting branch")
            resolutions[name] = choice
        result = workspace.sync(resolutions)
    emit(result)
    return 3 if result["result"] == "conflicts" else 0


def cmd_review(args):
    data = Workspace(args.file).review(args.action, author=args.author, reviewer=args.reviewer,
                                       request=args.request, message=args.message)
    lines = [f"Review: {data['status']}", f"Draft: {data['draft']}"]
    if args.action == "status":
        if data["working"]:
            lines.append("Awaiting submission or sync: " + ", ".join(data["working"]))
        for event in data["reviews"]:
            lines.append(f"{event['id']}  {event['requester']} → {event['reviewer']}  {event['status']}  "
                         f"{event['message']} {event.get('comment', '')}")
        lines.append(semantic.render(data["diff"]) if data["diff"] else "Sync the latest main before reviewing.")
    else:
        lines.append(f"Request: {data['request']}  Reviewer: {data['reviewer']}")
    _emit(args, data, "\n".join(lines))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="strata", description="Version history inside .pptx, .docx and .xlsx files.")
    sub = p.add_subparsers(dest="cmd", required=True)

    def add(name, fn, help, file=True, write=False, aliases=()):
        sp = sub.add_parser(name, help=help, description=help, aliases=list(aliases))
        sp.set_defaults(fn=fn)
        sp.add_argument("--json", action="store_true", help="print JSON")
        if file:
            sp.add_argument("file")
        if write:
            sp.add_argument("--author", help="who made the change, e.g. agent:claude (default: $STRATA_AUTHOR or the OS user)")
            sp.add_argument("--force", action="store_true", help="write even if the file looks open in another app")
        return sp

    sp = add("branch", cmd_branch, "Create named working branches or list paths.")
    sp.add_argument("names", nargs="*")
    sp = add("submit", cmd_sync, "Mark one branch done and sync the draft.")
    sp.add_argument("name")
    sp = add("sync", cmd_sync, "Integrate submitted work and refresh clean branches. Never publish main.")
    sp.add_argument("--watch", action="store_true", help="keep syncing until interrupted")
    sp.add_argument("--interval", type=float, default=2.0)
    sp.add_argument("--resolve", metavar="NAME=CHOICE", action="append", default=[],
                    help="choose mine, theirs or both for this branch (repeatable)")
    sp = add("review", cmd_review, "Inspect the draft, request review, ask for changes or approve and publish.")
    sp.add_argument("action", nargs="?", choices=["status", "request", "changes", "approve"], default="status")
    sp.add_argument("--author", help="identity of the requester or reviewer")
    sp.add_argument("--reviewer", help="assigned user:NAME for a new request")
    sp.add_argument("--request", help="exact request ID to approve or return")
    sp.add_argument("-m", "--message", help="review note")
    sp = add("skill", cmd_skill, "Print the agent instructions or install them for a local agent.", file=False)
    sp.add_argument("--install", choices=["codex", "claude"], help="install the skill for this user")
    sp.add_argument("--project", action="store_true", help="install in the current directory instead")
    add("status", cmd_status, "Is the file tracked, and does it hold unrecorded changes?")
    add("log", cmd_log, "List versions, newest first.", aliases=["history"])
    sp = add("commit", cmd_commit, "Record the file as it is now.", write=True, aliases=["save"])
    sp.add_argument("-m", "--message", help="what changed (default: a summary written from the diff)")
    add("capture", cmd_capture, "Record unrecorded edits as an automatic version, credited to whoever last saved.", write=True)
    sp = add("diff", cmd_diff, "What changed, by slide, paragraph or cell. Default: latest version vs the file now.")
    sp.add_argument("a", nargs="?", help="older version (default HEAD)")
    sp.add_argument("b", nargs="?", help="newer version (default: the file now)")
    sp = add("show", cmd_show, "Print the text of a version.")
    sp.add_argument("rev", nargs="?", help="version (default: the file now)")
    sp = add("export", cmd_export, "Write one version to a new file.")
    sp.add_argument("rev")
    sp.add_argument("-o", "--output", required=True)
    sp.add_argument("--with-history", action="store_true", help="keep the full history in the exported file")
    sp = add("restore", cmd_restore, "Bring an old version back as a new version. Nothing is lost.", write=True)
    sp.add_argument("rev")
    add("undo", cmd_undo, "Undo the latest change, recorded or not. Run again to redo.", write=True)
    sp = add("merge", cmd_merge, "Bring another copy's changes into this file.", write=True)
    sp.add_argument("other", help="the other copy, e.g. the file a colleague sent back")
    sp.add_argument("--keep", choices=["mine", "theirs", "both"],
                    help="how to settle conflicts (default: stop and list them, writing nothing)")
    sp = add("strip", cmd_strip, "Write a copy with no history inside, for sending out.")
    sp.add_argument("-o", "--output")
    sp.add_argument("--in-place", action="store_true")
    sp = add("compact", cmd_compact, "Repack history as byte deltas, keeping every version.")
    sp.add_argument("-o", "--output", help="write a new file instead of updating in place")
    sp = add("prune", cmd_prune, "Forget all but the newest N versions.", write=True)
    sp.add_argument("--keep", type=int, required=True)
    add("verify", cmd_verify, "Check that every stored version is intact.")
    sp = add("run", cmd_run, "Run a command that edits the file and record its result as one version.", write=True)
    sp.add_argument("-m", "--message")
    sp.epilog = "Put the command after a double dash: strata run deck.pptx --author agent:x -- python edit.py"
    sp = add("watch", cmd_watch, "Record a version every time a document in these files or folders is saved.", file=False)
    sp.add_argument("paths", nargs="+")
    sp.add_argument("--recursive", action="store_true")
    sp.add_argument("--interval", type=float, default=2.0)
    return p


QUICK = """strata: version history inside .pptx, .docx and .xlsx files

  strata status FILE            what's recorded, and any unrecorded edits
  strata log FILE               every version, newest first
  strata diff FILE [v2] [v5]    what changed, by slide, paragraph or cell
  strata undo FILE              undo the latest change (run again to redo)
  strata restore FILE v3        bring back an old version, as a new version
  strata commit FILE -m "..."   record the file now, with a message
  strata merge FILE OTHER       bring in the changes from another copy
  strata branch FILE NAME...    create named working copies
  strata submit FILE NAME       mark a branch done and sync the draft
  strata sync FILE --watch      keep submitted work in sync
  strata review FILE            inspect the review and diff before publication

Agents: run strata skill for instructions or strata skill --install codex|claude.
Add --json before -- for machine-readable output:
  strata run FILE --author agent:NAME -- <command that edits FILE>

All commands: strata --help"""


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv:
        print(QUICK)
        return 0
    command = []
    if "--" in argv:  # everything after -- is the command for `strata run`
        cut = argv.index("--")
        argv, command = argv[:cut], argv[cut + 1:]
    args = build_parser().parse_args(argv)
    args.command = command
    try:
        if args.fn in (cmd_commit, cmd_capture, cmd_restore, cmd_undo, cmd_merge, cmd_prune, cmd_compact,
                       cmd_strip, cmd_export):
            with locks.editing(getattr(args, "output", None) or args.file):
                return args.fn(args)
        return args.fn(args)
    except (StrataError, OSError) as e:
        if getattr(args, "json", False):
            print(json.dumps({"error": str(e)}))
        else:
            print(f"strata: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
