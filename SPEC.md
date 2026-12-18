# Strata history format, version 1

A Strata document is an ordinary Office Open XML package (`.pptx`, `.docx`) with one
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
| Registration | A `customXml` relationship from the main document part (`ppt/presentation.xml`, `word/document.xml`) to the history part, and an `Override` for the properties part in `[Content_Types].xml` |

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

The pack is a ZIP file with four kinds of entry:

| Entry | Content |
|---|---|
| `strata.json` | `{"format": 1, "head": "<commit id>"}` |
| `commits.json` | JSON array of commits, oldest first |
| `canon.json` | `{object id: canonical hash}`, a cache for XML objects |
| `objects/<id>` | The bytes of one package part at one point in time; `<id>` is their SHA-256 in hex |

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
- `kind` is one of `init`, `commit`, `session`, `external`, `autosave`, `restore`.
- A commit whose parent is present stores `delta` instead of `tree`:
  `{"set": {path: object id}, "del": [path]}`, applied to the parent's tree.
- The oldest commit kept after a prune has `parent: null`, a full `tree`, and `pruned: <count dropped>`.
- `id` is an opaque identifier. Integrity comes from object ids, which are content hashes.

History is linear in format 1: each commit has at most one parent and `head` names the newest.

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
- No branches or merges.
- Each object is stored whole. Delta compression between versions of the same slide is
  left for a later format version.
