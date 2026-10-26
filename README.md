# docxtool

`docxtool` inspects and compares Word `.docx` packages. It produces agent-oriented Markdown or stable JSON reports, including document identity, comments, fields, requirements, table rows, metadata, package changes, and optional rendered-page comparisons.

## Install and build

From this directory, install the development toolchain, run checks, and build the standalone Windows executable:

```powershell
bun install
bun run check
bun run build
```

The executable is written to `dist/docxtool.exe`. Bun can also run the CLI directly with `bun src/main.ts`.

## Commands

Compare files, Git revisions, or request a JSON report:

```powershell
bun src/main.ts diff old.docx new.docx
bun src/main.ts diff origin/main:req/AE576_Brake_Function_Switch_Handler_3120519.docx req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts diff old.docx new.docx --format json
```

A source may be a filesystem path or `<rev>:<path>` resolved from the current Git repository. Profile selection defaults to `ae` when AE identity or AER requirement identifiers are present, otherwise `generic`; the selected profile is printed in the report. Use `--profile generic|ae` to override it. The default view is `accepted`; `--view original` compares original text.

Plan and apply headless edits, verify an existing output, or generate a tracked redline:

```powershell
bun src/main.ts plan old.docx new.docx --hunks all -o changes.jsonl
bun src/main.ts patch old.docx changes.jsonl -o patched.docx --source new.docx --author "Martin, Aaron (TGRAMBD)"
bun src/main.ts patch old.docx changes.jsonl --dry-run
bun src/main.ts verify old.docx patched.docx --ops changes.jsonl
bun src/main.ts diff old.docx new.docx --format redline -o redline.docx --word-check
```

Patch operations are tracked by default; `--direct` writes untracked changes. Patch and redline run verification before publishing and return exit code 4 with `VERIFY_FAILED` without writing an output that fails. `--dry-run` prints the verification report without writing a file. `plan` reports unsupported/skipped hunks on stderr rather than silently compiling them. `--source` supplies the source document for copy operations. `--author` overrides the configured identity; patch and redline print the selected author and source, such as `author: Martin, Aaron (TGRAMBD) (office)`. `--word-check` opens the verified output through Word's no-repair dialog and exports a PDF without rasterizing pages.

The verification JSON separates `warnings` from `violations`; an AE requirement edit whose `Last Modified` TW token is missing or unchanged is a warning and does not change `status`.

`insertRow.cells` contains one value per physical template-row `w:tc`, not one per grid column; `gridSpan` remains within its physical cell.

Redline generation applies and verifies all compilable hunks and reports skipped hunk IDs and reasons on stderr. Compare the redline with the target to review skipped hunks such as TOC field results.

Inspect one document's outline and metadata:

```powershell
bun src/main.ts inspect req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts inspect document.docx --format json
```

Compare changed documents in a GitLab merge request (with GitLab access configured as required by the source loader):

```powershell
bun src/main.ts diff --mr !123
bun src/main.ts diff --mr group/project!123 --path req/ --format json
```

Modified and renamed documents are diffed; added and deleted documents are summarized. `--render` renders both versions and includes page comparisons. `--dpi 72` sets rendering resolution, and `--out DIR` chooses where rendered files and page-diff images are written. Without `--out`, render artifacts go under the system temporary directory. Rendering requires Microsoft Word to be installed (it need not be on `PATH`) and Windows PowerShell.

Markdown reports use a 200-line budget by default. Set `--max-lines N` to change it or use `--detail` to disable truncation. JSON reports contain the full diff result and are not line-budgeted. `--strict-identity` preserves the report but exits with code 4 when an identity guard error is found.

Show options and version:

```powershell
bun src/main.ts --help
bun src/main.ts --version
```

## Exit codes

| Code | Meaning |
|---:|---|
| 0 | Command completed successfully |
| 1 | Source, parsing, rendering, or other operational failure |
| 2 | Invalid command or usage |
| 3 | Source not found |
| 4 | Patch verification failed (`VERIFY_FAILED`) or `diff --strict-identity` found an identity guard error |

Errors are written to stderr as `error[CODE]: message`. When `--format json` is selected, an error object is also written to stdout.

## Limitations

This release supports headless patching and tracked redline generation. Non-compilable hunk families are reported as skipped and remain visible when the redline is compared with the target. The live Microsoft Word bridge is planned for M3. Page rendering and `--word-check` require Windows, PowerShell, and Microsoft Word.
