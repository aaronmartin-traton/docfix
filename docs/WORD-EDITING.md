# Editing an existing Word file

`neodoc word` lets a program or an AI agent change words in a `.docx` that another
system depends on. The Word file stays the source. It is never converted.

**Do not use `neodoc import` followed by `neodoc docx` for this.** That path builds
a new document. It drops custom properties, content controls, bookmarks, styles and
most other metadata by design.

## Quick start

Needs Node 20.12 or newer. No Word, no `npm install`, no network.

```bash
node bin/neodoc.js word inspect spec.docx            # what is in the file
node bin/neodoc.js word read spec.docx --find "shall"  # paragraphs and their ids
node bin/neodoc.js word edit spec.docx edits.json -o spec.edited.docx
node bin/neodoc.js word verify spec.docx spec.edited.docx
```

`edits.json` (or `-` to read it from stdin):

```json
{
  "revision": "copy this from the read output",
  "author": "Spec agent",
  "edits": [
    { "op": "replace_text", "id": "1A2B3C4D", "find": "85 degC", "replace": "70 degC" }
  ]
}
```

Every command prints JSON. Exit codes: `0` done, `1` refused or different, `2` wrong
usage or an unreadable file. The output contains document text, so treat it like the
document itself.

## What is guaranteed

| Guarantee | How |
|---|---|
| Every other part of the file is byte-identical | The zip entry is copied as stored, including its compressed bytes |
| Untouched XML in the main part is byte-identical | Edits replace character ranges; nothing is re-serialized |
| The edit can be undone in Word | Edits are tracked changes unless you ask for `"mode": "direct"` |
| Nothing unproven is written | Before returning, the editor checks that rejecting its changes gives back the original |
| All or nothing | One refused edit stops the batch, and every problem is listed |
| The source file is never overwritten | `-o` is required and must be a new file |

These guarantees cover the file Neodoc writes. What Word or a PLM system does when it
next saves that file is outside them; see the checks in [NEXT.md](../NEXT.md).

## Edits

| `op` | Required | Optional |
|---|---|---|
| `replace_text` | `id`, `find`, `replace` | `occurrence` (1-based, needed when `find` is not unique) |
| `set_text` | `id`, `expect` (the current text), `text` | |
| `insert_paragraph` | `id`, `text` | `position`: `after` (default) or `before`; `like`: id whose formatting to copy |
| `delete_paragraph` | `id`, `expect` | |

Any edit may add `"allowContentControl": true`.

Request fields: `revision`, `author` and `edits` are required. `mode` is `tracked`
(default) or `direct`. `date` fixes the revision time. `protect` is a list of regular
expressions for text that no edit may add, change or remove.

A calling program should pass its own `--protect REGEX` on the command line. The
agent's JSON cannot switch that off:

```bash
node bin/neodoc.js word edit spec.docx - -o out.docx --protect "REQ-\d+"
```

## Paragraph ids

An `id` is Word's own `w14:paraId` when the file has one, for example `1A2B3C4D`.
Otherwise it is a position such as `#17`. Ids are only valid for the `revision` they
were read with: read again after each edit. Do not store them as permanent
requirement identifiers, because Word may renumber them.

## What is refused

| Code | Meaning |
|---|---|
| `locked` | The text is a field result, is in a content control, or is already a tracked change |
| `anchor` | The edit would cross or remove a bookmark, comment, field or hyperlink edge |
| `protected_text` | The edit touches text matched by `protect` |
| `stale` | The file or the paragraph is not what the agent read |
| `ambiguous`, `no_match`, `not_found` | The target is unclear or missing |
| `no_place` | A paragraph cannot be added or deleted there |
| `signed`, `protected` | The file is signed, or Word protection forbids the edit |
| `overlap`, `no_change`, `bad_text`, `bad_edit`, `bad_request` | The request needs fixing |

Content controls that are locked, or bound to a data store, are refused even with
`allowContentControl`. Word refills a bound control from its data store, so the edit
would be lost.

Password-protected and rights-managed files cannot be opened at all.

## Checking another tool

`neodoc word verify BEFORE AFTER` works on any two files. Use it to see what an
existing tool, or a check-in and check-out, does to a document. It lists changed,
added and removed parts, and the bookmarks, content controls, fields, comments and
paragraph ids that went missing.

## Limits

- Only the main document body is edited. Headers, footers, notes and comments are
  preserved but not listed.
- Text boxes are preserved but not listed; `read` warns when there are any.
- `read` reports list level, not the printed number such as `3.2.1`.
- Inserting or deleting a numbered paragraph can shift later numbers. The result
  carries a warning. Field results are not recalculated; press F9 in Word.
- `w14:textId` is left as it was, although Word would normally change it.
- LibreOffice may drop one empty paragraph on "Reject All" when a paragraph ends in
  replaced text and a new paragraph follows directly. Its "Accept All" is correct.

## Using it from another program

- **Any language:** run the CLI, send the request on stdin, read JSON from stdout.
- **JavaScript:** import `openWord`, `outline` and `inspect` from
  `src/word-model.js`, `editWord` from `src/word-edit.js`, and `compareWord` from
  `src/word-verify.js`. They take and return `Uint8Array` and do no file access.

Expose three tools to the agent: read, edit, verify. Keep file paths, `author`,
`mode` and `protect` in the host program, not in the agent's hands.
