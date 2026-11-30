# docxtool Quickstart Guide

`docxtool` is a standalone utility for inspecting, diffing, patching, and applying tracked changes to Word `.docx` documents. It works headless (via direct OpenXML manipulation) and can also interact with live Microsoft Word instances via COM.

The compiled binary is at `dist/docxtool.exe`. Alternatively, you can run commands with `bun src/main.ts` from `utilities/docx-tools/`.

---

## 1. Core Workflow Overview

```
                  ┌──────────────┐
                  │   inspect    │ ─── Examine structure, metadata, requirements
                  └──────────────┘
                         │
                         ▼
┌───────────┐     ┌──────────────┐     ┌──────────────┐
│  old.docx │ ──► │     diff     │ ◄── │  new.docx    │ ─── Human/agent diff report
└───────────┘     └──────────────┘     └──────────────┘
                         │
                         ▼
                  ┌──────────────┐
                  │     plan     │ ─── Generate changes.jsonl (compilable operations)
                  └──────────────┘
                         │
         ┌───────────────┴───────────────┐
         ▼                               ▼
┌──────────────────┐           ┌──────────────────┐
│   patch/verify   │           │    word apply    │
│    (Headless)    │           │   (Live Word)    │
└──────────────────┘           └──────────────────┘
```

---

## 2. Common Commands & Examples

### Inspect a Document
View outline, sections, paragraph count, tables, custom properties, and requirements:
```powershell
docxtool inspect document.docx
docxtool inspect document.docx --format json
```

### Diff Two Documents
Compare text, tables, requirements, and comments:
```powershell
# Compare two files (Markdown output by default)
docxtool diff old.docx new.docx

# Compare working tree file against git revision
docxtool diff HEAD~1:doc.docx doc.docx

# Output structured JSON
docxtool diff old.docx new.docx --format json

# Generate a visual tracked redline DOCX
docxtool diff old.docx new.docx --format redline -o redline.docx
```

### Plan and Apply Edits Headless

1. **Plan operations** from differences:
   ```powershell
   docxtool plan old.docx new.docx --hunks all -o changes.jsonl
   ```
2. **Preview/verify operations** without writing:
   ```powershell
   docxtool patch old.docx changes.jsonl --dry-run
   ```
3. **Apply patch** with Track Changes enabled (default):
   ```powershell
   docxtool patch old.docx changes.jsonl -o patched.docx --author "Your Name"
   ```
   *Pass `--direct` to write changes directly without revision tracking.*

4. **Verify an existing patched file** against the planned operations:
   ```powershell
   docxtool verify old.docx patched.docx --ops changes.jsonl
   ```

---

## 3. Working with Microsoft Word (Live COM)

Live Word commands automate operations on documents opened in Microsoft Word without silent saves or corruption.

### Check Status
Check if a document is open in Word, has unsaved changes, or is in Track Changes mode:
```powershell
docxtool word status document.docx
```

### Apply Edits to Open Word Document
Applies operations directly to Word's active buffer (does not save implicitly):
```powershell
docxtool word apply document.docx changes.jsonl
```
- Edits are applied with Track Changes on by default.
- Original target locators remain stable even if earlier edits insert or delete paragraphs/rows.
- If verification succeeds, review the document in Word and save when satisfied.

### Save or Snapshot
```powershell
# Save only if the buffer is dirty:
docxtool word save document.docx

# Export the live buffer to a separate file without saving the original:
docxtool word snapshot document.docx -o live-buffer.docx
```

### Safe Publish
Replaces the target file on disk safely, handling Word lock handoffs and reopening cleanly:
```powershell
docxtool word publish document.docx patched.docx --ops changes.jsonl
```

---

## 4. Troubleshooting & Notes

- **Exit code 4 (`VERIFY_FAILED`)**: A patch introduced changes outside the planned scope or violated package integrity. The tool prevents writing invalid files.
- **Word locks / `WORD_DOC_DIRTY`**: If Word has unsaved changes when running `word apply` or `publish`, save or discard changes first so the baseline matches.
- **PowerShell requirement**: Word integration commands require Windows PowerShell 5.1 (`powershell.exe`).
