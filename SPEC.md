# Strata history formats 1 and 2

A Strata document is an ordinary Office Open XML package (`.pptx`, `.docx`, `.xlsx`) with one
additional custom XML part that holds the document's version history. Any app that reads
Office files reads a Strata document. Any tool that implements this spec can read and
extend the history.

## 1. Where the history lives

Four things are added to the package:

| Piece | Content |
|---|---|
| History part | `customXml/item<N>.xml`, root element `strata` in namespace `urn:strata:history:1` |
| Properties part | `customXml/itemProps<N>.xml`, a `ds:datastoreItem` whose `ds:schemaRef` is `urn:strata:history:1` |
| Part relationships | `customXml/_rels/item<N>.xml.rels`, linking the history part to its properties part |
| Registration | A `customXml` relationship from the main document part (`ppt/presentation.xml`, `word/document.xml`, `xl/workbook.xml`) to the history part, and an `Override` for the properties part in `[Content_Types].xml` |

Writers start at N = 900 to stay clear of parts other tools add. Office renumbers custom
XML parts when it saves, so **readers must find the history part by its namespace, not by
its name.**

The history part:

```xml
<strata xmlns="urn:strata:history:1" format="1" encoding="base64/zip"
        sha256="<hash of the pack>" versions="<count>">
  <pack>BASE64</pack>
</strata>
```

`pack` is the base64 encoding of the pack described next. Readers ignore whitespace in it.

## 2. The pack

The pack is a ZIP file. The XML wrapper and `strata.json` have the same format
number. Both formats use the same XML namespace so older readers can find the
history and reject an unsupported pack version.

| Entry | Content |
|---|---|
| `strata.json` | `{"format": 1, "head": "<commit id>"}` |
| `commits.json` | JSON array of commits, oldest first |
| `canon.json` | `{object id: canonical hash}`, a cache for XML objects |
| `objects/<id>` | The bytes of one package part at one point in time; `<id>` is their SHA-256 in hex |
| `deltas/<id>` | Format 2 only. A patch whose reconstructed part has SHA-256 `<id>` |

A commit:

```json
{
  "id": "<64 hex chars>", "seq": 3, "parent": "<commit id or null>",
  "author": "agent:claude", "time": "2026-12-15T19:54:11Z",
  "message": "Edit slide 2 “Market size”", "auto": true, "kind": "session",
  "tree": {"ppt/slides/slide1.xml": "<object id>", "...": "..."}
}
```

- `seq` is the version number shown to people (`v3`). It never changes, including after a prune.
- `author` is free text; the convention is `user:<name>` or `agent:<name>`.
- `auto` is true when the message was generated from the diff.
- `kind` is one of `init`, `commit`, `session`, `external`, `autosave`, `restore`, `merge`.
- A `merge` commit also has `merged`: the id of the other copy's newest commit (section 8).
- A reviewed merge may include an `approval` object. It records the request ID,
  requester, reviewer, decision, timestamps and comments. Its `pin` names the
  base and draft commits, their pre-publication file SHA-256 digests and the
  participating branches. These are unsigned labels and records. Readers can
  ignore this field. Working copies and pending decisions live in a separate
  [local workspace](docs/workspaces.md).
- A commit whose parent is present stores `delta` instead of `tree`:
  `{"set": {path: object id}, "del": [path]}`, applied to the parent's tree.
- The oldest commit kept after a prune has `parent: null`, a full `tree`, and `pruned: <count dropped>`.
- `id` is an opaque identifier. Integrity comes from object ids, which are content hashes.

`parent` links form the main line, and `head` names its newest commit. Versions named
`vN` are looked up on the main line only. A merge commit's `merged` link leads to the commits
brought in from another copy; those keep their own `id` and `seq`, so they are named by id.
A reader that ignores `merged` still sees a valid linear history.

## 3. What a tree contains

A tree is the document **without** Strata: every part of the package except the four pieces
in section 1, with the registration relationship and content-type override removed from
their files. Materializing a tree therefore yields a plain Office file with no history,
and adding the history to a plain file then removing it gives back the same bytes.

## 4. When two states count as the same version

A writer records a new commit only if the tree differs from HEAD's in a part that is not
volatile. Volatile parts are rewritten by apps on every save: `docProps/core.xml`,
`docProps/app.xml`, `docProps/thumbnail*`, `ppt/viewProps.xml`, `ppt/revisionInfo.xml`,
`ppt/changesInfos/*`. They are stored in every commit but do not by themselves make one.

An XML part whose bytes changed but whose canonical form (W3C C14N 2.0) did not is the same
content: the writer reuses the object id from HEAD. This keeps a re-save by a different
tool from looking like an edit to every slide.

## 5. Rules for writers

1. Before recording its own change, a writer records any unrecorded state as a separate
   `external` commit. Its author is the document's `cp:lastModifiedBy` if `dcterms:modified`
   changed since HEAD, otherwise `unknown`.
2. Restoring an old version adds a new commit with that version's tree. Writers never
   rewrite or drop commits except through an explicit prune.
3. A writer does not write to a file that another app has open (lock files `~$name` or
   `.~lock.name#` beside it). The app would overwrite the history on its next save.
4. Writes replace the file atomically.
5. A pack contains only objects reachable from its commits.

## 6. Limits of format 1

- The history is one part held in memory by the app that opens the file. Very large
  histories (hundreds of MB) will slow opening; prune before that.
- Two copies can be merged (section 8), but one file holds one line of work: there are no
  named branches inside a file.
- Format 1 stores each distinct part whole.

## 7. Format 2 byte deltas

Use format 2 if the pack contains byte deltas. Commit IDs, trees, paths and
object IDs retain their original meaning. Each object has exactly one representation,
either a full object or a delta. The first 32 bytes of a delta are the raw SHA-256
digest of its base object. Instructions follow until the end of the ZIP entry.
All integers are unsigned 32-bit big-endian values.

- Read one word. Its lower 31 bits give a nonzero byte count.
- With the high bit clear, append that many literal bytes from the instruction stream.
- With the high bit set, read one more word as a zero-based byte offset and
  append that many bytes from the base at that offset.

A delta may reference an earlier retained part, including another delta, up to
12 edges from a full object. The instruction stream and reconstructed part each
have an 8 MiB limit. Reject missing bases, cycles, truncated instructions, invalid
ranges and mismatched result hashes. The limit does not apply to full objects.
Repacking after pruning must materialize a new full base wherever the old base
would be lost. Version metadata and the visible Office parts are unchanged.

## 8. Merging two copies

Copies of one tracked file share their early commits byte for byte, so a writer can tell
where two copies went apart. To merge copy B into copy A:

1. Record unrecorded state in both, as in section 5 rule 1. B's file is never written.
2. If B's head is reachable from A's head (through `parent` and `merged`), A already has
   everything. If A's head is reachable from B's head, A takes B's state and commits as-is
   (a fast-forward), and A's head becomes B's head.
3. Otherwise the base is the nearest commit reachable from both heads. The writer combines
   each side's changes since the base and records one `merge` commit on A's main line, with
   `merged` set to B's head, and copies into A every commit (with its objects) reachable from
   B's head that A lacks.

How changes combine is up to the writer. This implementation merges PowerPoint by slide
(and by shape within a slide, keyed on shape id) and Word by body block (paragraph or
table). A change made on only one side is taken; the same change on both sides is taken
once; different changes to the same slide shape or paragraph are a conflict, which the
user settles by keeping their version, the other version, or both.

Excel uses the same history format and byte deltas. A cell merge resolves each
copy's shared strings and compares cells at the same sheet and address, including
style references and formula expressions. The result uses inline strings and
requests a full recalculation. For conflicting cells, keeping both puts both
alternatives on a review worksheet as text and leaves the destination cell active.
Incompatible workbook structures require a whole-workbook choice.
