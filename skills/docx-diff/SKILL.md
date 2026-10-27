---
name: docx-diff
description: Compare DOCX versions, review AE requirement changes, inspect merge-request document edits, and confirm edits stayed within intended content.
compatibility: Windows; docxtool on PATH (install via tools\Install-BAUtils.ps1 -Tool docx-tools); Microsoft Word only for --render/--word-check and the word snapshot/apply/fields commands.
---

# DOCX Diff

## When to use

Use `docxtool` to compare DOCX versions, review AE requirement changes, inspect DOCX changes in a merge request, or verify an edit touched only its intended content. Use `inspect` when one document's identity, outline, requirements, comments, or stories need review without a comparison.

## Commands

Install the tool from the BA-utils root if `docxtool` is not on `PATH`:

```powershell
.\tools\Install-BAUtils.ps1 -Tool docx-tools
```

Run comparisons from the target Git checkout so `<rev>:<path>` sources resolve there:

```powershell
docxtool diff old.docx new.docx --profile ae --detail
docxtool diff origin/main:req\AE576.docx req\AE576.docx --profile ae --detail
docxtool diff --mr !123 --path req\ --profile ae --detail
docxtool diff old.docx new.docx --format json
docxtool diff old.docx new.docx --render
docxtool inspect new.docx
docxtool inspect new.docx --format json
```

`diff A B` accepts local files or `<rev>:<path>` Git sources. Use `--mr <ref>` for a GitLab merge request and optional `--path` to filter its DOCX files. Profiles are `generic` and `ae`; AE identity is auto-detected, but specify `--profile ae` for an AE review. `--view original` compares original text rather than accepted text. JSON contains the full diff; Markdown defaults to a 200-line budget. `--detail` disables Markdown truncation; `--max-lines N` changes the budget.

`--render` compares rendered pages in addition to document content. It requires Windows PowerShell and Microsoft Word, and takes about 30 seconds per 100 pages. Render artifacts go to a temporary directory unless `--out DIR` is supplied.

## Planning, patching, and verification

Compile selected diff hunks into explicit operations, then apply and verify them. Patch operations are tracked by default; use `--direct` for direct edits. Patching writes only after every verification check passes. `--dry-run` prints the report without writing an output. Skipped hunks are printed; redline applies and verifies compilable hunks while retaining skipped changes for review in a redline-to-target diff.

```powershell
docxtool plan old.docx new.docx --hunks h3,h7 -o changes.jsonl
docxtool patch old.docx changes.jsonl -o patched.docx --source new.docx --author "Martin, Aaron (TGRAMBD)"
docxtool patch old.docx changes.jsonl --dry-run
docxtool verify old.docx patched.docx --ops changes.jsonl
docxtool diff old.docx new.docx --format redline -o redline.docx --word-check
```

`--source` supplies copy-operation source blocks. `--author` overrides the configured identity. Patch and redline print the selected author and its source, for example `author: Martin, Aaron (TGRAMBD) (office)`. `--word-check` uses Word's no-repair open dialog and exports a PDF without rendering page images; it requires Windows, PowerShell, and Microsoft Word.

Verification reports keep warnings separate from failures. An AE requirement edit with a missing or unchanged `Last Modified` TW token is a warning; review it without treating the patch as failed.

## Reading the report

- Hunk IDs (`h1`, `h2`, ...) are report-local references. Each hunk names a change kind and operation (`added`, `removed`, `changed`, or `moved`); inline text marks use `[-deleted-]` and `{+inserted+}`.
- Locators identify the story and content location: for example `body:p12`, `body:t9:r4:c2`, or `hdr1:p3`. An `old→new` locator shows the old and new locations when they differ. A paragraph range such as `body:p20..p25` is a collapsed multi-paragraph run; the default preview shows up to three lines, while `--detail` shows all of it.
- Requirement hunks are keyed by their AER ID. Their `body hunks` list links to paragraph hunks inside the requirement. `TW: TwNNNN (not bumped)` means the text changed while the token was unchanged or missing; a `TwNNNN→TwNNNN` transition indicates the token changed.
- A `TOC` paragraph hunk folds a contiguous table-of-contents field result into one comparison. It compares entry titles and excludes page numbers after the final tab, so page-number-only churn is not reported as changed entries.
- The `revision` hunk in Tracked changes aggregates paragraphs and rows whose visible text is unchanged but revision state differs. Its note reports raw OOXML revision-mark counts and affected rows/paragraphs, not a per-revision text diff.
- Guard findings flag identity, stale field, metadata, label, or custom-XML issues. Treat errors as blockers and review warnings; `--strict-identity` makes an identity-guard error exit with code 4.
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

- A Git DOCX may be an LFS pointer, not a package. The Git source tries cached and filtered LFS content; if it still sees a pointer, run the `git lfs pull --include` command in the error and retry. Do not interpret pointer text as a document diff.
- Revision summary counts are raw OOXML elements (`w:ins`, `w:del`, move marks, and property-change elements), not Word's grouped `Revisions.Count`.
- Rendering requires an installed Microsoft Word and Windows PowerShell. Allow about 30 seconds per 100 pages; use it only when visual page layout matters.
