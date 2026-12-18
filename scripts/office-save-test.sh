#!/usr/bin/env bash
# Check that PowerPoint, Word or Excel keeps Strata's history when it saves a file.
#
#   scripts/office-save-test.sh start deck.pptx report.docx model.xlsx
#       Records a version of each file (do this before opening them).
#   Then open each file in PowerPoint, Word or Excel, change some text, save, and close the app.
#   scripts/office-save-test.sh check deck.pptx report.docx model.xlsx
#       Reports, per file, whether the history survived the save.
set -euo pipefail

usage() { echo "usage: $0 start|check FILE..." >&2; exit 2; }
[ $# -ge 2 ] || usage
mode=$1; shift

case $mode in
  start)
    for f in "$@"; do
      strata commit "$f" -m "Before Office save" --author user:office-test
    done
    echo
    echo "Now open each file in PowerPoint, Word or Excel, change some text, save, quit the app,"
    echo "then run: $0 check $*"
    ;;
  check)
    fails=0
    for f in "$@"; do
      echo "== $f"
      status=$(strata status "$f" --json)
      if echo "$status" | grep -q '"open_in_app": true'; then
        echo "   STILL OPEN: quit the app first, then check again"; fails=$((fails+1)); continue
      fi
      if echo "$status" | grep -q '"tracked": false'; then
        echo "   FAIL: the app dropped the history when it saved."
        if echo "$status" | grep -q '"history_missing_from_file": true'; then
          echo "         Strata has a safety copy on this Mac and will put it back on its next write."
        fi
        fails=$((fails+1)); continue
      fi
      if ! echo "$status" | grep -q '"unrecorded_changes": true'; then
        echo "   NOT SAVED: history is there, but the file has no new edits. Did the save happen?"
        fails=$((fails+1)); continue
      fi
      strata verify "$f" >/dev/null
      echo "   PASS: history survived the save, and the app's edit shows as a change:"
      strata diff "$f" | sed 's/^/     /'
      strata capture "$f" >/dev/null
      strata log "$f" | sed 's/^/     /'
    done
    exit $fails
    ;;
  *) usage ;;
esac
