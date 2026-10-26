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

## Publishing through Word

- **Document closed:** patch a temporary copy, then replace the closed file with the exact patched bytes and reopen it.
- **Open and clean:** save and close Word, replace the file, then reopen it. Do not use whole-document `InsertXML`.
- **Open and dirty:** never overwrite the open file; that discards unsaved work. Snapshot `Document.WordOpenXML` first if reconciliation is needed. For a small explicit edit, use a narrowly scoped COM executor with Track Changes on and the registry author; otherwise require save/close before replacing the file.
