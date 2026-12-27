# Neodoc

[![license: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

A document format to replace `.docx`: **one plaintext HTML file** that you edit
WYSIWYG with markdown-native input, read in any browser with zero JavaScript, and
edit from the command line by CSS selector.

**Plus** `docxtool/`: a lossless in-place Word editor for agents — read, edit and
verify existing `.docx` files without converting them. See
[docxtool/README.md](docxtool/README.md).

**Status:** Experimental document format and editor; review the format contract
before relying on it for important documents. The Word-editing engine
(`src/word-*.js`, `docs/WORD-EDITING.md`) targets requirements documents used with
PLM systems; see [NEXT.md](NEXT.md).

This fork is maintained at <https://github.com/aaronmartin-traton/neodoc>;
upstream research lives at <https://github.com/asmartin-ai/neodoc>.


```html
<!doctype html>
<html data-neodoc="1" lang="en">
  <head>
    <meta charset="utf-8">
    <title>Quarterly report</title>
    <meta content="Ken" name="author">
    <meta content="2026-10-16" name="date">
    <meta content="neodoc 1.0.0" name="generator">
<style>…canonical stylesheet…</style>
  </head>
  <body>
    <h1 id="h-intro">Introduction</h1>
    <p>Revenue grew <strong>12%</strong>, but the <mark data-c="c1">churn figure</mark> is disputed.</p>
    <aside data-state="open" data-thread="c1">
      <p data-at="2026-10-16T09:12:00Z" data-author="ada">Source for this number?</p>
    </aside>
    <table>
      <tr>
        <th>Region</th>
        <td data-align="right">Q3</td>
      </tr>
    </table>
  </body>
</html>
```

## Quickstart

Clone the repository and use Node.js 20 or newer; the CLI has no runtime
dependencies and does not need a build step.

```bash
git clone https://github.com/asmartin-ai/neodoc.git
cd neodoc
node bin/neodoc.js new report.nd.html --title "Quarterly report"
```

Open `editor/neodoc-editor.html` in a browser, then open `report.nd.html` in
the editor. Saving uses the browser's file access support or downloads a copy.
For in-place saving in browsers without file access support, run
`node bin/neodoc.js serve report.nd.html --open` instead.

```bash
node bin/neodoc.js get report.nd.html 'h1' --json
node bin/neodoc.js set report.nd.html 'h1' --md '# Introduction'
node bin/neodoc.js lint report.nd.html
node bin/neodoc.js md report.nd.html
node bin/neodoc.js docx report.nd.html
```

## Why it looks like this

The failure evidence is in [docs/PRIOR-ART.md](docs/PRIOR-ART.md); the format
contract is [docs/SPEC.md](docs/SPEC.md). The short version:

| Problem with `.docx` | Neodoc's answer |
|---|---|
| A zip of XML: git sees one binary blob per save, blame/merge are gone | One UTF-8 text file, one element per line, so diffs are semantic and word-level |
| Word stamps revision IDs and build timestamps, so identical content differs | Byte-deterministic serialization; `neodoc fmt --check` in CI; no timestamps |
| Comments and tracked changes are unreadable and often unreadable *by tools* | Plain `<mark data-c>`, `<aside data-thread>`, `<ins>`, `<del>` — selectable, greppable, convertible to real Word comments |
| Needs Office (or a 900-page spec) to open | Any browser, offline, no JavaScript, stylesheet inlined |
| Hostile to scripts and agents | `neodoc get/set/insert/rm` address blocks by CSS selector and speak JSON |
| WYSIWYG editors write browser HTML to disk, which is not a format | The editor edits the canonical DOM and saves through the same `format()` the CLI uses |

## Layout of the format (the invariants that matter)

- Name it `*.nd.html` (`report.nd.html`); `*.ndoc.html` and `*.ndoc` also work. The
  last extension stays `.html` so browsers and static hosts serve it as HTML with no
  MIME configuration — the identity is the `data-neodoc` marker, not the media type.
- One **element per line**, 2-space indent, no blank lines, no hard wrapping.
- A **closed vocabulary** and a closed attribute set (SPEC §3): no `class`, no
  `style=`, no `div`, no `span` — and `<script>` in a document is a lint error.
- Attribute order, escaping and whitespace are all normalized, so
  `fmt(fmt(x)) == fmt(x)` and any write leaves the file canonical.
- Comments and suggestions are **standard HTML elements**, not custom syntax.
- The document renders as-is: no renderer, no network, no JS.
- Documents are treated as untrusted input. `fmt` keeps whatever the file holds —
  unknown elements, unknown attributes and `script` content are never deleted, they
  are reported by `lint` — but the **editor refuses to load** a document that would act
  in its own page: a body `script`/`style`/`link`/`base`/`meta`/`iframe`/`object`/`embed`,
  a head `script`/`link`/`base` or `meta[http-equiv]` (a refresh meta navigates the page
  away), a head element that is not metadata (it would render above the document), and a
  file that is not valid UTF-8 (saving it would replace the bytes it could not decode).
  Refusing is deliberate: the editor writes what its live page holds, so a head child it
  will not adopt is a head child the next save would delete. Edit such a file as text, or
  remove the element, and it opens normally.

## The three surfaces

| Surface | How |
|---|---|
| **Read** | Open the `.nd.html` file in any browser, or host it anywhere statically. Print it: the stylesheet has `@page`, `break-inside`, `orphans`/`widows` rules. |
| **Edit (human)** | Open `editor/neodoc-editor.html` from anywhere — no server, no network, works offline from `file://`. Inline WYSIWYG editing (`# `, `**bold**`, `- item`, tables, paste and drops sanitized through the format), comment sidebar, suggest mode; `Cmd+S` writes canonical bytes through the browser's file handle, or downloads the file. Hosted or `neodoc serve FILE --open` (optional) adds in-place saving everywhere; that server answers only to loopback `Host` names, refuses writes that did not come from its own page or that would revert a change made outside the editor (`409`, and your edits come back as a download rather than being marked saved), and ever edits the one file it was started with. |
| **Edit (agent/script)** | `neodoc get/set/insert/rm/comment/track` with CSS selectors and `--json`. Same selectors in every command; `get --json` hands back a round-trippable path. |

## Converting

```bash
neodoc import notes.md -o notes.nd.html    # markdown → neodoc
neodoc import spec.docx -o spec.nd.html    # Word → neodoc
neodoc import page.html --base https://example.com/article --inline-images -o page.nd.html
neodoc md report.nd.html -o report.md      # comments → HTML (default), critic markup, or dropped
neodoc docx report.nd.html                 # real Word comments + tracked changes + embedded media
neodoc pdf report.nd.html                  # A4, base-14 fonts, images, link annotations
neodoc html report.nd.html                 # one self-contained .standalone.html file
```

**Editing a Word file that must stay a Word file?** Converting drops metadata such as
custom properties, content controls and bookmarks. Use `neodoc word` instead: it
changes only the words you name, as tracked changes, and leaves every other part of
the file byte-identical. See [docs/WORD-EDITING.md](docs/WORD-EDITING.md).

Round trips are tested and visually checked: `docx → neodoc → docx` and
`html → neodoc → html` keep text, headings, lists, tables (spans included),
code, links, images, comments and tracked changes, and the same document always
produces byte-identical `.docx` and `.pdf`. Word and LibreOffice open the
exports directly (`soffice --convert-to pdf` is part of the conformance check).
PDF is **export-only**: a PDF has no semantic structure to import, so the
editable source stays the `.nd.html`.

## Layout

```
bin/neodoc.js     CLI entry
src/parse.js      HTML subset parser (tolerant, records errors)
src/format.js     normalize + canonical serialize; the format contract
src/lint.js       rules + "not canonical" detection
src/select.js     CSS-subset selector engine over the tree
src/comments.js   comments, replies, tracked changes
src/markdown.js   HTML ↔ markdown
src/docx.js       OOXML writer (web-standard APIs only)
src/docx-import.js  OOXML reader: zip + XML scanner, zero dependencies
src/word-edit.js  in-place edits to an existing .docx (docs/WORD-EDITING.md)
src/word-model.js  read model: paragraphs, ids, locked text, metadata inventory
src/word-verify.js  proves an edit, or shows what another tool lost
src/opc.js        lossless package IO: untouched parts copied as stored
src/xml-span.js   XML elements as source ranges
src/html-import.js  web page → document (main content, vocabulary mapping)
src/pdf.js        PDF writer: layout, pagination, tables, images
src/pdf-fonts.js  base-14 fonts, WinAnsi encoding, advance widths
src/pdf-image.js  PNG/JPEG decoding for the PDF writer
src/afm-data.js   generated WinAnsi width tables
src/diff.js       block-level document diff
src/tree.js       node model, vocabulary, addressing helpers
src/theme.js      the canonical stylesheet
src/cli.js        command dispatch
src/serve.js      optional local server (in-place save, live reload)
editor/editor.js  the browser editor, as modules
editor/neodoc-editor.html  generated: the same editor, one self-contained page
tools/bundle.js   builds that page (node tools/bundle.js)
docs/SPEC.md      normative format spec
docs/CLI.md       command reference
docs/WORD-EDITING.md  contract for editing .docx files in place
docs/research/    background research, with sources
docs/PRIOR-ART.md what was tried before and how it failed
docs/PORTING.md   how to write a Neodoc implementation in another language
```

## No server

Nothing in Neodoc requires a server:

- **Reading**: the document is valid HTML; open it, host it statically, or email it.
- **Editing**: `editor/neodoc-editor.html` is one self-contained page (the modules are
  bundled into an inline module script by `tools/bundle.js`), so it works from a
  `file://` URL with no network. It reads your document through the browser's file
  picker or a drag-and-drop, and writes it back through the File System Access API
  where the browser has it, otherwise as a download.
- **Agents and scripts**: `neodoc get/set/add/…` are a local process, not a service.

`neodoc serve FILE` is optional convenience — in-place saving in browsers without the
File System Access API, live reload while editing, and an HTTP `/doc` + `/save` pair
the editor auto-detects. It binds to `127.0.0.1` only.

## Platform support

The format is UTF-8, LF-only, plain HTML. The toolchain is dependency-free
JavaScript that runs on any modern Node (≥ 20), Bun, and every browser engine.

| | Covered |
|---|---|
| **OS** | Linux, macOS, Windows — CLI, conformance corpus and docx/markdown conversion run on all three in CI (Node 20/22/24 × 3 OSes = 9 jobs) |
| **Engines** | Blink (Chromium), Gecko (Firefox), WebKit — the editor's end-to-end suite runs on all three, on Linux and macOS, plus Android/iOS viewport profiles, plus the branded **Chrome** and **Edge** builds where the CI image ships them |
| **Browser brands** | Chrome, Edge, Brave, Opera, Vivaldi, Arc share Blink; LibreWolf, Waterfox, Tor Browser share Gecko; Safari, every iOS browser, GNOME Web share WebKit. Engine behaviour transfers; **API availability does not** |
| **Hardened / older builds** | The `fallbacks` spec deletes the optional APIs (`showOpenFilePicker`, `showSaveFilePicker`, `navigator.clipboard`, `CompressionStream`) before page load and asserts the degraded path works in every engine |
| **Not covered** | Real devices, OS input quirks, and vendor hardening beyond feature detection — those need a device farm (BrowserStack or similar), which this project does not require to build or test |

What actually differs between brands is *which optional APIs exist*: the File
System Access API is Chromium-only, so on Firefox and Safari the editor saves by
downloading the file (and `neodoc serve` gives in-place saving there instead).
`CompressionStream('deflate-raw')` is missing on older runtimes, so docx export
falls back to stored (uncompressed) zip entries. Both branches are tested.

## Runtime and packaging

`neodoc` is plain ESM with zero runtime dependencies, so it runs as-is on Node
(≥ 20), Bun, and any bundle of the same modules. Nothing needs installing,
transpiling or bundling:

```bash
node bin/neodoc.js fmt --check report.nd.html
bun  bin/neodoc.js fmt --check report.nd.html
```

Bun can also compile the CLI to one standalone binary per platform — no Node
required on the target machine, and cross-compilation works from any OS:

```bash
bun build --compile --target=bun-linux-x64     bin/neodoc.js --outfile neodoc-linux-x64
bun build --compile --target=bun-darwin-arm64  bin/neodoc.js --outfile neodoc-macos-arm64
bun build --compile --target=bun-windows-x64   bin/neodoc.js --outfile neodoc.exe
```

The browser editor is the same story in reverse: `tools/bundle.js` inlines
`editor/` + its `src/*.js` import closure into one self-contained page
(`editor/neodoc-editor.html`) that runs from `file://` with no server. Porting the
format itself to another language is a documented protocol, not guesswork —
[docs/PORTING.md](docs/PORTING.md) plus the `fixtures/` corpus.

## Testing

```bash
npm test                              # 108 Node tests: core, CLI, conformance, perf, Windows paths
npm run lint                          # oxlint with the vendored anti-slop rules
node tools/bundle.js --check          # the generated editor page is in sync
npx playwright install chromium firefox webkit
npm run test:e2e                      # editor end to end: chromium, firefox, webkit,
                                      #   mobile-chrome, mobile-safari, chrome, edge
npm run test:e2e -- --project=webkit  # one engine
```

CI ([.github/workflows/ci.yml](.github/workflows/ci.yml)) runs the Node matrix on
Linux/macOS/Windows, the boundary + bundle-sync checks, and the browser suite per
engine per OS. The `editor/neodoc-editor.html` page under test is generated by
`tools/bundle.js` from `editor/` + `src/`, so no test can pass against a stale build.

## Non-goals

- Not a web page builder (no scripts, no arbitrary CSS, no widgets).
- Not a collaboration server (git handles review; the format handles addressing).
- Not a markdown dialect (markdown is an import/export projection).
- Not a PDF reader (PDF is a print target; the source stays the document).
=======

---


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
