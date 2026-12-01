# docxtool Quickstart Guide

`docxtool` is a standalone tool that inspects, compares, and patches Word `.docx` files and applies tracked changes. It can work directly with OpenXML without opening Word, or work with a running copy of Microsoft Word through COM.

The executable is at `dist/docxtool.exe`. You can also run commands with `bun src/main.ts` from `utilities/docx-tools/`.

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

1. **Plan the edits** based on the differences between the files:
   ```powershell
   docxtool plan old.docx new.docx --hunks all -o changes.jsonl
   ```
2. **Preview and verify the edits** without writing a file:
   ```powershell
   docxtool patch old.docx changes.jsonl --dry-run
   ```
3. **Apply the patch** with Track Changes on (the default):
   ```powershell
   docxtool patch old.docx changes.jsonl -o patched.docx --author "Your Name"
   ```
   *Pass `--direct` to make the edits without tracking changes.*

4. **Verify an existing patched file** against the planned operations:
   ```powershell
   docxtool verify old.docx patched.docx --ops changes.jsonl
   ```

---

## 3. Working with Microsoft Word (Live COM)

Use these commands to work with documents open in Microsoft Word without silent saves or file corruption.

### Check Status
Check if a document is open in Word, has unsaved changes, or is in Track Changes mode:
```powershell
docxtool word status document.docx
```

### Apply Edits to Open Word Document
Edit the document open in Word without saving it automatically:
```powershell
docxtool word apply document.docx changes.jsonl
```
- Track Changes is on by default.
- Edits use the original locations, so earlier inserts or deletes do not change which paragraphs or rows later edits target.
- If verification passes, review the result in Word and save it when you are happy with it.

### Save or Snapshot
```powershell
# Save only if the buffer is dirty:
docxtool word save document.docx

# Export the live buffer to a separate file without saving the original:
docxtool word snapshot document.docx -o live-buffer.docx
```

### Safe Publish
Replace the file on disk. If Word has the document open, the tool handles the file lock and reopens the document afterward:
```powershell
docxtool word publish document.docx patched.docx --ops changes.jsonl
```

---

## 4. Troubleshooting & Notes

- **Exit code 4 (`VERIFY_FAILED`)**: The patch changed something outside the plan or left the package invalid. The tool does not write the invalid file.
- **Word locks / `WORD_DOC_DIRTY`**: If Word has unsaved changes when you run `word apply` or `publish`, save or discard them first so the document matches the version used to plan the edits.
- **PowerShell requirement**: Commands that work with Word need Windows PowerShell 5.1 (`powershell.exe`).
