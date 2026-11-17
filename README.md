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

### Library normalizer

The library-level `normalizeRequirementTables` API preserves explicit numeric `w:type="dxa"` widths by default. It normalizes auto or missing widths to 9360 dxa; pass `{ preserveWidths: false }` to force 9360 dxa on explicit widths. Paragraph `spacingAfter` is unchanged by default and can be enabled with `{ applySpacing: true }`; it does not create separation between adjacent tables.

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

GitLab API requests require HTTPS without embedded credentials, and the API host must match the configured project host. Loopback overrides are allowed for local testing; HTTP is allowed only on loopback. Redirects are rejected so a GitLab token is not forwarded to another endpoint.

Work with a document that is open in Microsoft Word, or with the saved file's identity, fields, and snapshot:

```powershell
bun src/main.ts word status req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts word save req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts word snapshot req/AE576_Brake_Function_Switch_Handler_3120519.docx -o live-buffer.docx --strict
bun src/main.ts word publish req/AE576_Brake_Function_Switch_Handler_3120519.docx patched.docx --ops changes.jsonl
bun src/main.ts word apply req/AE576_Brake_Function_Switch_Handler_3120519.docx changes.jsonl --word-check
bun src/main.ts word fields req/AE576_Brake_Function_Switch_Handler_3120519.docx --dry-run
```

`word` commands drive Word through Windows PowerShell 5.1 and only ever touch the document named on the command line. `status` reports whether Word already has the file open, whether its buffer is dirty, its `ReadOnly`/`TrackRevisions` state, and Word's current user name. `save` saves the document buffer only when it is dirty; Word opens and closes the file if it was not already open. `snapshot` writes the live buffer (`Document.WordOpenXML`) to a DOCX without saving; `--strict` fails when the converted package is missing relationship parts that its XML references. `publish` verifies the patched file before replacing anything: with `--ops` it must be exactly that patch of the live document; without, it must parse and introduce no new identity, metadata, label, or custom-XML guard finding.

Publish takes the shortest safe route. When no WINWORD process exists, or the file is not open in Word, the patched bytes are swapped in with one atomic replace (about 2 s) and Word is never started. When the file is open, Word closes it, the bytes are replaced, and it reopens (about 10 s). A dirty buffer is never overwritten silently: `--if-open fail` (default) refuses with `WORD_DOC_DIRTY` (exit 1), and `--if-open close` saves the buffer first, then proceeds only when the saved file is byte-identical to the file the patch was verified against. Any other save means edits made after the patch was planned would be discarded, so the command refuses instead. For a document that is open with unsaved work, run `word snapshot`, plan and patch from that snapshot, then publish.

Publish stages the verified patched bytes and checks the original file for
changes before replacement. Those are separate operations, so a concurrent
writer can still change the target between the final check and the replace.
Avoid publishing a document another process may modify; this known race blocks
release readiness ([issue 6](https://gitlab.collaborationlayer-traton.com/U220890/BA-utils/-/work_items/6)).

`apply` runs the ops in Word itself with Track Changes (default) or `--direct`, saves with `Document.Save()`, and then verifies the saved result against the ops; `--keep-open` leaves the document open and `--word-check` opens the saved file again without repair. `fields` refreshes body and header/footer fields with Track Changes temporarily off and restores it. Word's user name is never changed: `--author` on `word apply` requires Word to already use that name.

Word rewrites metadata, package parts, sections, custom XML, existing revision markup, `[Content_Types].xml`, relationship parts, `docProps`, `docMetadata`, and `word/media` on every save, and normalizes punctuation (`0x00 - ` to `0x00- `); those differences are reported as `word-save` warnings. Content changes outside the applied ops, guard findings, and unparseable output stay violations (exit 4, with the file already saved). Every WINWORD process a command starts is stopped, including a second automation process; processes that existed beforehand are never touched, and Word's `UserName`, options, and registry are never changed. `word` commands need Microsoft Word and Windows PowerShell.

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
| 4 | Patch verification failed (`VERIFY_FAILED`), an identity guard error with `--strict-identity`, or a failed `word publish`/`word apply` verification |

## Limitations

Supported operations include headless patching, tracked redline generation, and a local Microsoft Word bridge (`word status|save|snapshot|publish|apply|fields`). Non-compilable hunk families are reported as skipped and remain visible when the redline is compared with the target. Page rendering, `--word-check`, and the `word` commands require Windows, Windows PowerShell 5.1, and Microsoft Word. Word publish has a known concurrent-write race after its final original-file check; avoid use where another writer may modify the target until that issue is fixed. SharePoint checkout/check-in and upload-new-version are not implemented.
DOCX ZIP packages with duplicate part names, an individual uncompressed part over 128 MiB, or aggregate uncompressed content over 512 MiB are rejected.
