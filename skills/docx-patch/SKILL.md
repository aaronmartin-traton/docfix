---
name: docx-patch
description: Plan, apply, and verify scoped headless edits to Word documents, or generate tracked redlines.
compatibility: Windows; docxtool on PATH (install via tools\Install-BAUtils.ps1 -Tool docx-tools); Microsoft Word only for --render/--word-check.
---

# DOCX Patch

## Workflow

Plan the edits, review the generated JSONL file before applying them, then check the exact output:

```powershell
docxtool plan old.docx new.docx --hunks h3,h7 -o ops.jsonl
# Review ops.jsonl before applying.
docxtool patch old.docx ops.jsonl -o patched.docx --source new.docx --author "Martin, Aaron (TGRAMBD)"
docxtool verify old.docx patched.docx --ops ops.jsonl
docxtool diff old.docx new.docx --format redline -o redline.docx --word-check
```

A patch tracks changes by default. Use `--direct` to make untracked edits, or `--dry-run` to verify the result without writing a file. Patch and redline write files only after verification passes. Reports list warnings separately from failures. For an AE requirement, a missing or unchanged `Last Modified` TW token is a warning, not a verification failure. `plan` reports skipped hunks. A redline applies and checks the hunks the tool can turn into operations. Compare the redline with the target to review the kinds of hunks it skipped.

Use `--source` to supply the document that `copyBlocks` and `copyRow` copy from. Use `--author` to override the configured author. `--word-check` requires Word. It opens the output without repairing it, then exports a PDF. An `insertRow.cells` array contains one value for each physical cell (`w:tc`) in the template row. A `gridSpan` does not add values.

## Live Word documents

Use the `word` commands for a local document that may be open in Word. They use Windows PowerShell 5.1 to control Word, touch only the named file, and never change Word's user name, options, or registry. A command stops only the WINWORD process it started, using the process ID and start time to identify it. It leaves all other Word processes alone.

```powershell
docxtool word status live.docx
docxtool word snapshot live.docx -o live-buffer.docx --strict
docxtool word publish live.docx patched.docx --ops ops.jsonl
docxtool word apply live.docx ops.jsonl
docxtool word fields live.docx
```

Choose the steps that match the document's state:

- **Closed, or Word not running:** patch a temporary copy headlessly, check it, then `word publish live.docx patched.docx [--ops ops.jsonl]`. With no WINWORD process or the file not open, publish swaps the bytes atomically in about 2 s and never starts Word.
- **Open and clean:** the same publish closes the document, replaces the file, and reopens it (about 10 s). If you built the patched file with `docxtool patch`, use `--ops` so publish checks that the file is the result of applying those operations to the live document.
- **Open and dirty:** by default, `publish` stops with exit 1 (`WORD_DOC_DIRTY`). `--if-open close` saves the document first. Publish continues only if the saved file matches, byte for byte, the file used to verify the patch. If they differ, publish refuses to continue so it does not discard edits made after the patch was planned. To change a document with unsaved work, run `word snapshot live.docx -o live-buffer.docx`, plan and patch from that snapshot, then publish. The snapshot includes unsaved text that is not yet in the file on disk.
- **Small explicit edit on a document that must stay open:** open the document in Word and save it. Then run `word apply live.docx ops.jsonl` to edit the open document with Track Changes on by default. Use `--direct` for untracked edits. The command refuses a document that is closed or has unsaved changes. It never saves the edits: review them, then run `word save live.docx` to keep them or undo them in Word. Exit code 4 means there were changes outside the planned operations in the unsaved document. Report them and do not rerun the operations without reviewing. `WORD_PARTIAL_APPLY` means the batch stopped midway. The listed completed operations remain applied and unsaved. Word cannot roll them back as a batch. Review the changes with `word snapshot`, then undo them in Word or close without saving. Do not report the batch as atomic.

After applying edits, the tool distinguishes routine changes Word makes when writing a document from changes outside the planned operations. It reports changes to metadata, package parts, sections, existing revision markup, custom XML, `[Content_Types].xml`, relationship parts, `docProps`, `docMetadata`, `word/media`, and settings parts as `word-save` warnings. That includes punctuation-only changes such as `0x00 - ` to `0x00- `. Content changes outside the applied operations still count as violations (exit 4).

`word snapshot` converts Word's Flat OPC buffer into a DOCX file. It reports any relationship parts that the XML references but the package does not contain. With `--strict`, missing parts cause it to fail. `word fields` turns off Track Changes while refreshing DOCPROPERTY fields in the body, headers, and footers, then restores the previous setting. `--dry-run` only measures. `word status` shows `open`, `saved`, `readOnly`, `trackRevisions`, and Word's `userName`. Tracked changes use Word's current user as the author. `--author NAME` on `word apply` checks that name without changing it.

Typical times for a 69-part document: `status` about 7 s, `snapshot` about 9 s (8.7 s with unsaved changes), publish about 2 s on the fast path or 9–10 s through Word, `apply` about 15 s for four operations, and `fields` about 11–13 s.
