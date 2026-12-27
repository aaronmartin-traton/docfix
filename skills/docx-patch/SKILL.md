---
name: docx-patch
description: Plan, apply, and verify scoped headless edits to Word documents, or generate tracked redlines.
compatibility: Windows; docxtool on PATH (install via tools\Install-BAUtils.ps1 -Tool docx-tools); Microsoft Word only for --render/--word-check.
---

# DOCX Patch

## Workflow

Plan the change, review the generated JSONL before applying it, then verify the exact output:

```powershell
docxtool plan old.docx new.docx --hunks h3,h7 -o ops.jsonl
# Review ops.jsonl before applying.
docxtool patch old.docx ops.jsonl -o patched.docx --source new.docx --author "Martin, Aaron (TGRAMBD)"
docxtool verify old.docx patched.docx --ops ops.jsonl
docxtool diff old.docx new.docx --format redline -o redline.docx --word-check
```

Patch is tracked by default; `--direct` makes untracked edits. `--dry-run` verifies without writing. Patch and redline write output only after verification passes. Reports separate warnings from failures; an AE requirement whose `Last Modified` TW token is missing or unchanged is a warning, not a verification failure. Skipped plan hunks are reported. Redline applies the compilable hunks and verifies them; compare it with the target to review skipped hunk families.

`--source` provides source-side content for `copyBlocks` and `copyRow`. `--author` overrides the configured author. `--word-check` requires Word and opens the output without repair, then exports a PDF. An `insertRow.cells` array has one value per physical template-row `w:tc`; `gridSpan` does not increase the value count.

## Live Word documents

Use the `word` commands when the target is a local document that may be open in Word. They drive Word through Windows PowerShell 5.1, only touch the named file, and never change Word's user name, options, or registry. A command stops only the WINWORD process it started itself (matched by process ID and start time); every other Word process is untouched.

```powershell
docxtool word status live.docx
docxtool word snapshot live.docx -o live-buffer.docx --strict
docxtool word publish live.docx patched.docx --ops ops.jsonl
docxtool word apply live.docx ops.jsonl
docxtool word fields live.docx
```

Choose the route by document state:

- **Closed, or Word not running:** patch a temporary copy headlessly, check it, then `word publish live.docx patched.docx [--ops ops.jsonl]`. For a closed file, the guarded handoff replaces the file without starting Word.
- **Open and clean:** the same publish closes the document, replaces the file, and reopens it (about 10 s). Verify with `--ops` whenever the patched file came from `docxtool patch`, so publishing cannot ship a file that is not that patch of the live document.
  With `--ops`, pass the original `--source` for copy operations and repeat `--direct` if used to build the patch. Publish the generated patch without editing or resaving it in Word.
- **Open and dirty:** `publish` refuses with exit 1 (`WORD_DOC_DIRTY`) by default. `--if-open close` saves the buffer first, then proceeds only when the saved file is byte-identical to the file the patch was verified against; any other save would discard edits made after the patch was planned, so it still refuses. To change a document with unsaved work, run `word snapshot live.docx -o live-buffer.docx`, plan and patch from that snapshot, then publish; the snapshot contains the unsaved text that the on-disk file lacks.
- **Small explicit edit on a document that must stay open:** open the document in Word and save it, then `word apply live.docx ops.jsonl` runs the ops inside the live buffer with Track Changes on (default; `--direct` for untracked). It never saves: review the result, then run `word save live.docx` to persist or undo in Word. It refuses a document that is not open or is dirty. Exit 4 means content escaped the op scope in the unsaved buffer: report that, do not re-run the ops blindly. A `WORD_PARTIAL_APPLY` error means the batch stopped midway; the listed completed operations remain applied and unsaved (Word cannot roll back), so `word snapshot` to review, then undo in Word or close without saving, and never claim the batch was atomic.

Post-apply verification separates Word's own serialization artifacts from real escapes. Metadata, package parts, sections, existing revision markup, custom XML re-serialization, `[Content_Types].xml`, relationship parts, `docProps`, `docMetadata`, `word/media`, and settings parts are `word-save` warnings, as are punctuation-only normalizations such as `0x00 - ` to `0x00- `. Content changes outside the applied ops stay violations (exit 4).

`word snapshot` converts Word's Flat OPC buffer into a DOCX and reports relationship parts that its XML references but the package lacks (`--strict` makes that a failure). `word fields` refreshes body and header/footer DOCPROPERTY fields with Track Changes temporarily off and restores the previous setting; `--dry-run` only measures. `word status` reports `open`, `saved`, `readOnly`, `trackRevisions`, and Word's `userName`. The author of tracked changes is Word's current user; `--author NAME` on `word apply` is a check, not a setting.

Typical timings on a 69-part document: `status` about 7 s, `snapshot` about 9 s (8.7 s with an unsaved buffer), publish about 2 s on the fast path or 9–10 s through Word, a four-op `apply` about 15 s, `fields` about 11–13 s.
