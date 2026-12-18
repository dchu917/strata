"""Command line for Strata. Every command takes --json for agents."""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from datetime import datetime, timezone

from . import semantic
from .document import Document, Session, public
from .opc import StrataError
from .watch import Watcher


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
    _emit(args, log, "\n".join(_line(c) for c in log) or "no versions recorded yet")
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


def cmd_strip(args) -> int:
    if not args.output and not args.in_place:
        raise StrataError("give -o OUTPUT for a clean copy, or --in-place to delete this file's history for good")
    doc = Document(args.file)
    out = args.output or args.file
    doc.export(None, out)
    _emit(args, {"written": out, "versions_removed": len(doc.history.chain()) if out == args.file else 0},
          f"wrote {out} with no history inside")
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
        code = subprocess.call(command)
    data = {"exit_code": code,
            "captured_before": public(s.captured) if s.captured else None,
            "commit": public(s.commit) if s.commit else None}
    lines = []
    if s.captured:
        lines.append("before: " + _line(public(s.captured)))
    lines.append(_line(public(s.commit)) if s.commit else "the command changed nothing")
    _emit(args, data, "\n".join(lines))
    return code


def cmd_watch(args) -> int:
    Watcher(args.paths, recursive=args.recursive).run(interval=args.interval)
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="strata", description="Version history that lives inside .pptx and .docx files.")
    sub = p.add_subparsers(dest="cmd", required=True)

    def add(name, fn, help, file=True, write=False):
        sp = sub.add_parser(name, help=help, description=help)
        sp.set_defaults(fn=fn)
        sp.add_argument("--json", action="store_true", help="print JSON")
        if file:
            sp.add_argument("file")
        if write:
            sp.add_argument("--author", help="who made the change, e.g. agent:claude (default: $STRATA_AUTHOR or the OS user)")
            sp.add_argument("--force", action="store_true", help="write even if the file looks open in another app")
        return sp

    add("status", cmd_status, "Is the file tracked, and does it hold unrecorded changes?")
    add("log", cmd_log, "List versions, newest first.")
    sp = add("commit", cmd_commit, "Record the file as it is now.", write=True)
    sp.add_argument("-m", "--message", help="what changed (default: a summary written from the diff)")
    add("capture", cmd_capture, "Record unrecorded edits as an automatic version, credited to whoever last saved.", write=True)
    sp = add("diff", cmd_diff, "What changed, by slide or paragraph. Default: latest version vs the file now.")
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
    sp = add("strip", cmd_strip, "Write a copy with no history inside, for sending out.")
    sp.add_argument("-o", "--output")
    sp.add_argument("--in-place", action="store_true")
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


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    command = []
    if "--" in argv:  # everything after -- is the command for `strata run`
        cut = argv.index("--")
        argv, command = argv[:cut], argv[cut + 1:]
    args = build_parser().parse_args(argv)
    args.command = command
    try:
        return args.fn(args)
    except StrataError as e:
        if getattr(args, "json", False):
            print(json.dumps({"error": str(e)}))
        else:
            print(f"strata: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
