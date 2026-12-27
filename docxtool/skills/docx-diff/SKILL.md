---
name: docx-diff
description: Compare DOCX versions, review AE requirement changes, inspect merge-request document edits, and confirm edits stayed within intended content.
compatibility: Windows; docxtool on PATH (install via tools\Install-BAUtils.ps1 -Tool docx-tools); Microsoft Word only for --render/--word-check and the word snapshot/apply/fields commands.
---

# DOCX Diff

## When to use

Use `docxtool` to compare versions of a DOCX file, review AE requirement changes, or check that an edit changed only the intended content. Use `inspect` to review one document's identity, outline, requirements, comments, or stories without comparing it to another file.

## Commands

Install the tool from the BA-utils root if `docxtool` is not on `PATH`:

```powershell
.\tools\Install-BAUtils.ps1 -Tool docx-tools
```

Run comparisons from the Git checkout you want to use. The tool looks for `<rev>:<path>` sources there:

```powershell
docxtool diff old.docx new.docx --profile ae --detail
docxtool diff origin/main:req\AE576.docx req\AE576.docx --profile ae --detail
docxtool diff old.docx new.docx --format json
docxtool diff old.docx new.docx --render
docxtool inspect new.docx
docxtool inspect new.docx --format json
```

`diff A B` takes local files or `<rev>:<path>` Git sources. The profiles are `generic` and `ae`. The tool detects AE identity automatically, but use `--profile ae` when reviewing AE requirements. Use `--view original` to compare the original text instead of the accepted text. JSON includes the full diff. Markdown reports are limited to 200 lines by default; use `--detail` to remove the limit or `--max-lines N` to change it.

`--render` compares both the rendered pages and the document content. It requires Windows PowerShell and Microsoft Word and takes about 30 seconds per 100 pages. The tool saves render files in a temporary directory unless you pass `--out DIR`.

## Planning, patching, and verification

Turn the selected diff hunks into a list of operations, then apply and check them. By default, a patch tracks changes; use `--direct` to make untracked edits. The patch writes a file only after all verification checks pass. `--dry-run` prints the report without writing a file. The tool reports any skipped hunks. A redline applies and checks the hunks the tool can turn into operations. Compare it with the target to review what was skipped.

```powershell
docxtool plan old.docx new.docx --hunks h3,h7 -o changes.jsonl
docxtool patch old.docx changes.jsonl -o patched.docx --source new.docx --author "Martin, Aaron (TGRAMBD)"
docxtool patch old.docx changes.jsonl --dry-run
docxtool verify old.docx patched.docx --ops changes.jsonl
docxtool diff old.docx new.docx --format redline -o redline.docx --word-check
```

Use `--source` to supply the document that copy operations take blocks from. Use `--author` to override the configured identity. Patch and redline show the author they used and where the name came from, for example `author: Martin, Aaron (TGRAMBD) (office)`. `--word-check` opens the file through Word's no-repair dialog and exports a PDF without rendering page images. It requires Windows, PowerShell, and Microsoft Word.

Verification reports list warnings separately from failures. If an AE requirement edit leaves its `Last Modified` TW token missing or unchanged, review the warning, but do not treat it as a patch failure.

## Reading the report

- Hunk IDs (`h1`, `h2`, ...) identify changes within a report. Each hunk shows the kind of change and the operation (`added`, `removed`, `changed`, or `moved`). In text, `[-deleted-]` marks a deletion and `{+inserted+}` marks an insertion.
- A locator names the story (part of the document) and the location within it, such as `body:p12`, `body:t9:r4:c2`, or `hdr1:p3`. An `old→new` locator shows both locations when they differ. A range such as `body:p20..p25` groups consecutive paragraphs. The default preview shows up to three lines; `--detail` shows the whole range.
- Each requirement hunk uses its AER ID. Its `body hunks` list links to paragraph changes within the requirement. `TW: TwNNNN (not bumped)` means the text changed but the token stayed the same or was missing. `TwNNNN→TwNNNN` shows that the token changed.
- A `TOC` paragraph hunk groups consecutive table-of-contents field results into one comparison. It compares entry titles and ignores page numbers after the final tab. Changes to page numbers alone do not mark entries as changed.
- The `revision` hunk under Tracked changes groups paragraphs and rows whose visible text stayed the same but whose revision state changed. Its note counts raw OOXML revision marks and affected rows and paragraphs. It does not show a text diff for each revision.
- Guard findings flag problems with identity, stale fields, metadata, labels, or custom XML. Stop on errors and review warnings. With `--strict-identity`, an identity guard error makes the command exit with code 4.
- `inspect DOC` shows one document's summary, stories and tables, requirements, comments, fields, identity, and metadata.

## Exit codes

| Code | Meaning |
|---:|---|
| 0 | Command completed successfully |
| 1 | Source, parsing, rendering, or other operational failure |
| 2 | Invalid command or usage |
| 3 | Source not found |
| 4 | Patch verification failed (`VERIFY_FAILED`) or strict identity guard failed |

## Pitfalls

- A DOCX stored in Git may be an LFS pointer instead of the document package. The tool tries cached and filtered LFS content. If it still finds a pointer, run the `git lfs pull --include` command shown in the error and try again. Do not read the pointer text as a document diff.
- The revision summary counts raw OOXML elements (`w:ins`, `w:del`, move marks, and property-change elements), not the grouped revisions Word counts in `Revisions.Count`.
- Rendering needs an installed copy of Microsoft Word and Windows PowerShell. Allow about 30 seconds per 100 pages; use rendering only when page layout matters.
