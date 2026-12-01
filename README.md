# docxtool

`docxtool` inspects and compares Word `.docx` packages. It produces Markdown reports for agents or stable JSON reports. Reports can include document identity, comments, fields, requirements, table rows, metadata, and package changes. You can also compare rendered pages.

## Install and build

From this directory, install the development tools, run the checks, and build the standalone Windows executable:

```powershell
bun install
bun run check
bun run build
```

The build creates `dist/docxtool.exe`. You can also run the command-line tool directly with `bun src/main.ts`.

See the [User Guide](docs/USER_GUIDE.md) for the basic workflow and a quick command reference.



## Commands

Compare two files or Git revisions, or get the comparison as JSON:

```powershell
bun src/main.ts diff old.docx new.docx
bun src/main.ts diff origin/main:req/AE576_Brake_Function_Switch_Handler_3120519.docx req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts diff old.docx new.docx --format json
```

Use a file path or `<rev>:<path>` from the current Git repository. The tool picks the `ae` profile if it finds an AE identity or AER requirement identifiers; otherwise it picks `generic`. The report shows which profile it used. Use `--profile generic|ae` to choose one yourself. The default view is `accepted`; use `--view original` to compare the original text.

### Library normalizer

The `normalizeRequirementTables` library API keeps explicit numeric `w:type="dxa"` widths by default. It sets auto or missing widths to 9360 dxa. Pass `{ preserveWidths: false }` to set explicit widths to 9360 dxa too. By default, the API leaves paragraph `spacingAfter` unchanged. Pass `{ applySpacing: true }` to apply that spacing. This does not add space between adjacent tables.

Plan and apply edits without opening Word, check an existing output file, or create a redline with tracked changes:

```powershell
bun src/main.ts plan old.docx new.docx --hunks all -o changes.jsonl
bun src/main.ts patch old.docx changes.jsonl -o patched.docx --source new.docx --author "Martin, Aaron (TGRAMBD)"
bun src/main.ts patch old.docx changes.jsonl --dry-run
bun src/main.ts verify old.docx patched.docx --ops changes.jsonl
bun src/main.ts diff old.docx new.docx --format redline -o redline.docx --word-check
```

By default, `patch` tracks changes. Use `--direct` to make untracked changes. Both `patch` and redline verify the result before writing it. If verification fails, they exit with code 4 (`VERIFY_FAILED`) without writing the output. Use `--dry-run` to print the verification report without writing a file.

`plan` reports unsupported or skipped hunks on stderr. Use `--source` to supply the document to copy from and `--author` to override the configured identity. Patch and redline print which author they used and where the name came from, for example `author: Martin, Aaron (TGRAMBD) (office)`. `--word-check` opens the verified output through Word's no-repair dialog and exports a PDF without turning the pages into images.

The verification JSON lists `warnings` separately from `violations`. If an AE requirement edit leaves its `Last Modified` TW token missing or unchanged, it appears as a warning and does not change `status`.

`insertRow.cells` takes one value for each physical cell (`w:tc`) in the template row, not one value for each grid column. A `gridSpan` stays within its physical cell.

A redline applies and verifies all hunks the tool can turn into operations. It prints the IDs of skipped hunks and why it skipped them on stderr. Compare the redline with the target to review any skipped hunks, such as TOC field results.

Inspect one document's outline and metadata:

```powershell
bun src/main.ts inspect req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts inspect document.docx --format json
```

Use `--render` to render both versions and compare their pages. `--dpi 72` sets the rendering resolution, and `--out DIR` sets where to save the rendered files and page-diff images. Without `--out`, the tool uses the system temporary directory. Rendering requires Windows PowerShell and an installed copy of Microsoft Word. Word does not have to be on `PATH`.

`docxtool` makes no network requests. It compares local files and `<rev>:<path>` revisions from the local Git repository. GitLab merge-request comparison (`diff --mr`) is not available here; it remains on the `feature/docx-mr-diff` branch.

Use these commands to work with a document open in Word or to check the saved file's identity, fields, and snapshot:

```powershell
bun src/main.ts word status req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts word save req/AE576_Brake_Function_Switch_Handler_3120519.docx
bun src/main.ts word snapshot req/AE576_Brake_Function_Switch_Handler_3120519.docx -o live-buffer.docx --strict
bun src/main.ts word publish req/AE576_Brake_Function_Switch_Handler_3120519.docx patched.docx --ops changes.jsonl
bun src/main.ts word apply req/AE576_Brake_Function_Switch_Handler_3120519.docx changes.jsonl
bun src/main.ts word fields req/AE576_Brake_Function_Switch_Handler_3120519.docx --dry-run
```

The `word` commands use Windows PowerShell 5.1 to control Word. They only touch the document named on the command line:

- `status` shows whether Word has the file open, whether it has unsaved changes, the `ReadOnly` and `TrackRevisions` settings, and Word's current user name.
- `save` saves only if there are unsaved changes. If the file was not already open, Word opens and closes it.
- `snapshot` exports the open document (`Document.WordOpenXML`) to a DOCX without saving the original. `--strict` fails if the exported package lacks a relationship part that its XML references.
- `publish` checks the patched file before replacing anything. With `--ops`, the file must match the result of applying those operations to the live document. Without `--ops`, the file must parse and introduce no new guard findings about identity, metadata, labels, or custom XML.

With `word publish --ops`, pass the same `--source` for copy operations and pass `--direct` again if you used it to build the patch. Publish checks the package contents against the result of running the patch again. Use the same version of `docxtool` to build the patch, and do not edit or resave the patched file in Word before publishing.

All publish paths use Windows PowerShell 5.1 to hand off the file. If the
document is closed, publishing does not start Word. If it is open, Word closes
the document and opens the published file. If the document already has
unsaved changes, publish stops with `WORD_DOC_DIRTY` (exit 1) unless
`--if-open close` allows it to save. Word closes with saving enabled, so any
edits made after the first check are saved, never discarded, even with
`--if-open fail`. After closing, publish stops if the saved bytes differ from
the verified input. Save your changes and rebuild the patch from the saved
document before trying again.

Publish puts a copy of the verified file next to the target and keeps the
target's access rules. It locks the original against changes or deletion, uses
that lock handle to check the expected hash, then moves the locked original to
a unique recovery name. It moves the verified file to the target name only if
that name is still free. Neither move overwrites an existing file. If another
process creates a file at that name, publish leaves it alone. If publication
fails, publish restores the original when it can. Otherwise, it reports the
original's recovery path with `WORD_DOC_DIRTY` and leaves the competing file
in place. On each retry, publish takes a new lock and checks the hash again.

The handoff uses two moves, **not a single atomic swap**. The target name is
briefly absent between the moves. An interruption can leave a
`.docxtool-original-*.docx` file beside the target. Keep that recovery copy
and check it before restoring anything. Publishing requires a regular local
file. It rejects read-only files and reparse points (including symbolic links
and cloud placeholders).

`apply` edits a document that is already open and has no unsaved changes. It uses Track Changes by default; pass `--direct` for untracked edits. It never opens, saves, or closes the document. It checks a snapshot of the edited document against the planned operations. To keep the edits, explicitly run `word save`.

If an operation fails midway, Word does not undo the earlier edits. They remain unsaved in the open document. The `WORD_PARTIAL_APPLY` error lists the indices of completed and failed operations and whether Word marks the file as saved. Review the changes with `word snapshot`, then undo them in Word (Ctrl+Z) or close the document without saving.

`fields` refreshes fields in the body, headers, and footers. It temporarily turns off Track Changes and restores the previous setting. The tool never changes Word's user name. If you pass `--author` to `word apply`, Word must already use that name.

Each locator used by live apply points to the original saved document. Earlier inserts do not change later targets. The tool refuses the batch before editing if a later operation targets something an earlier operation removes.

When Word writes a document, it rewrites metadata, package parts, sections, custom XML, existing revision markup, `[Content_Types].xml`, relationship parts, `docProps`, `docMetadata`, and `word/media`. It also normalizes punctuation (for example, `0x00 - ` to `0x00- `). The tool reports those differences as `word-save` warnings. Content changes outside the planned operations, guard findings, and output the tool cannot parse are still violations. The tool exits with code 4 and leaves the edits unsaved in the open document.

A command stops only the WINWORD process it started and recorded, matching both the process ID and start time. It leaves other Word processes alone, including any that start while the command runs. It never changes Word's `UserName`, options, or registry. The `word` commands need Microsoft Word and Windows PowerShell.

Markdown reports are limited to 200 lines by default. Use `--max-lines N` to change the limit or `--detail` to remove it. JSON reports include the entire diff. With `--strict-identity`, an identity guard error makes the command exit with code 4, but the report is still available.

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

The tool can patch files without opening Word, create tracked redlines, and work with local Microsoft Word documents (`word status|save|snapshot|publish|apply|fields`). It reports changes it cannot turn into operations as skipped. They remain visible if you compare the redline with the target.

Page rendering, `--word-check`, and the `word` commands require Windows, Windows PowerShell 5.1, and Microsoft Word. Publish moves files in two steps, with a brief gap in which the target name is absent. It keeps a recovery copy but cannot guarantee an atomic replacement if interrupted. It does not publish to network or cloud locations or support SharePoint checkout, check-in, or uploading a new version.

The tool rejects DOCX ZIP packages with duplicate part names, any uncompressed part over 128 MiB, or more than 512 MiB of uncompressed content in total.
