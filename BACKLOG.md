# Backlog

## The 2026-10-22 office-compatibility round (Google Docs + LibreOffice)

Two scouts gathered documented interop facts (Google Workspace docs, tdf#, docx4j,
pandoc and docx4j issues, LibreOffice's HTML import source) and five real
Google-Docs-exported DOCX files were imported end to end.

Fixed on the reading side — all producer noise that a real suite throws at an
importer:

- `w:highlight w:val="white"` (stamped on ordinary runs by Google Docs since a
  2023 export change) imported as a visible highlight and re-exported yellow;
  white/none are now "no highlight".
- Explicit negations (`<w:strike w:val="0"/>`, `w:u w:val="none"`) read as the
  property being ON: every GDocs list item came back struck through. ST_OnOff
  off-switches are honored for strike/dstrike/u/b/i.
- A Google Docs "insert horizontal line" (a VML `w:pict` rect with `o:hr`) was
  reported as a missing image; it is an `hr`.
- Whole-heading uniform bold (GDocs restyles headings) no longer wraps the
  heading in `<strong>`, and edge `<w:br>` run noise at paragraph boundaries is
  dropped.
- Decimal measurements (`w:w="9026.0"`), `w14:paraId` without `mc:Ignorable`,
  and complex fields written inside a single run — all tolerated, now pinned by
  tests.

Fixed on the writing side:

- `w:tblW` was `auto`; Google Docs needs explicit DXA geometry, so the table and
  grid now carry dxa widths that sum exactly (LibreOffice renders the same bytes
  correctly).
- THEME_CSS colors/borders now carry concrete-value fallbacks before each
  `var()` declaration: LibreOffice's CSS1 HTML reader dropped every declaration
  it could not resolve, which removed table borders, cell and code backgrounds.
- `p[data-align]` had no stylesheet rule at all (alignment was only ever styled
  on cells); `neodoc html` also duplicates `data-align` as an inline
  `text-align` and gives `<table>` `border="1" cellspacing="0"` because Writer's
  HTML import honors attribute geometry and inline alignment only.
- `neodoc html` mutated the document body before `normalizeDocument` rebuilt it,
  so local-image embedding silently never reached the output; the mutations now
  target the rebuilt nodes.

Canonical output changed: THEME_CSS fallback declarations are part of the
canonical `<style>`, so every stored document diffs on its next write.

## The 2026-10-21 performance round (published calibration + hill climb)

Published office-suite numbers used as calibration: Word opens a 500-page DOCX in
7-12 s; LibreOffice converts ordinary real-world DOCX at ~3.55 s/document
single-threaded, 2.6 MB/221 pages in ~0.76 s warm, and a cold CLI conversion in
~285 ms. This project's 300 KB / 4 MB source (1,588-page PDF) converts in ~1.1 s
cold (import 666 ms, PDF 417 ms); the same file takes LibreOffice 40.6 s to PDF.
The 16-document DOCX corpus converts in 0.93 s end-to-end cold (vs 1.55 s for one
LibreOffice batch), 56-78 ms per file using separate processes.

Four hotspots were measured with `--cpu-prof` and fixed; each change is kept only
where the benchmark moved:

- `queryAll('p')` built a parent index for the whole tree before matching. A
  one-tag selector now walks with its own parent index: 52 ms -> 4 ms on 11 000
  paragraphs, and `get p` end-to-end 1 079 ms -> 383 ms.
- Path building filtered a parent's children once per path *level and hit*:
  11 000 sibling sections made `get p` quadratic. `treeIndex` now records each
  element's same-tag position while it already walks: path building 555 ms ->
  7 ms.
- `bodyHits` asked `parentOf` (a full tree walk) for every hit. One parent map
  per command: O(hits x tree) -> O(tree + hits).
- `fromDocx` scanned the whole XML tree twice for fields in documents with none,
  decoded `word/document.xml` twice, and `kid`/`textOf` allocated an array per
  call. Fieldless documents now pay a string test, the XML is decoded once:
  import 506 ms -> 435 ms on the 4 MB source.
- The CLI decoded UTF-8 twice per read and serialized every read-only command's
  tree that only `fmt`/`save` used; `isUtf8` and a `serialize: false` open remove
  both. PDF assembly also stops allocating a byte array per object header.

## The 2026-10-21 conformance round (official suites)

Compared our tests with CommonMark/cmark-gfm spec suites, html5lib-tokenizer and
WPT tree-construction, the Open XML SDK asset corpus, POI/LibreOffice OOXML
fixtures, qpdf/veraPDF/PDF.js corpora. Added `test/docx-import.test.js` with a
store-only OPC builder: paragraph-level revisions, content controls,
`mc:AlternateContent` read once from its fallback, tabs, no-break/soft hyphens,
Wingdings bullets, footnotes/Notes and cached field results. Added PDF tests for
long-token splitting, `data-align` and Info metadata.

Deliberate non-goals, now explicit: the Markdown reader is a documented GFM
subset (no full CommonMark delimiter-stack conformance), the HTML parser is a
tolerant vocabulary parser (no adoption-agency/foster-parenting tree
construction), the PDF is untagged PDF 1.4 (no PDF/A or PDF/UA claim), and OOXML
is checked with `xmllint` + LibreOffice rather than the .NET Open XML SDK.

## The 2026-10-21 conversion round (four adversarial agents)

**Shipped.** `neodoc pdf` (zero-dependency PDF 1.4 writer: A4, base-14 fonts,
WinAnsi, tables with spans, PNG/JPEG including alpha as `/SMask`, link
annotations, page numbers, deterministic bytes); `neodoc html` (one standalone
file: theme inlined, local images embedded); `neodoc import` for `.docx` and web
pages (`.md` already existed). Round trips are tested and visually checked
against MDN, Wikipedia and a LibreOffice-minted docx; all fixture exports pass
`qpdf --check`, `xmllint`, the Nu HTML validator and `soffice --convert-to pdf`.

**Fixed from the audits**

- Eight content-destroying parser bugs, exporter text loss and the quadratic
  `pathOf` (the earlier round) plus, from this round: docx `[object Object]`
  paragraph styles in table cells, `gridSpan` cells duplicated as `vMerge`
  cells (LibreOffice drew phantom columns), `<hr>` never imported (`pBdr` lives
  under `pPr`), reply authors flattened into the first comment author, XML 1.0
  control characters producing an unopenable docx, docx export warnings being
  discarded, `w:date` receiving a bare date, `styles.xml` element order,
  out-of-page link rectangles and text overflowing the column, the corrupt
  fixture PNG, and 1-bit/palette coverage.
- Security (reproduced, then fixed): symlink escape in local image inlining
  (now realpath + regular file + image extension + size cap), SSRF through
  redirects and IPv6-mapped addresses (manual redirects, every hop re-checked),
  zip decompression bombs (bounded inflate, per-entry and total caps), quadratic
  XML closes (name index + depth cap), PNG bombs (dimension/pixel caps before
  allocation), table-span allocation bombs (grid budget with a text fallback),
  URL scheme confusion with embedded tabs (`javascript:`), NaN PDF operands from
  zero-dimension JPEGs, and terminal escapes in warnings.

**Second audit pass (code review + UX).** Fixed: void elements (`input`, `source`,
`link`) swallowing the text after them; syntax-highlighting markup inside `<pre>`
printed as code; table `<caption>` text lost; `<tfoot>` producing a document that
fails lint; fragment links to dropped ids (href dropped, text kept); comments
without an in-paragraph range (kept as document notes); custom styles based on
`Heading N`; nested tables in a docx cell and in a PDF cell; `w:br` inside code;
fractional-second OOXML dates (normalized); PDF rows taller than a page, orphaned
headings, wide tables past the MediaBox, resolved threads printed, over-long
tokens; `neodoc html` overwriting an input named `*.html` (now
`.standalone.html`, and an explicit same-path `-o` is refused). The public
documents (MDN, Wikipedia, calibre's demo.docx, LibreOffice-minted docx) are the
visual fixtures for all of it. Imported table grids are also repaired (padded
rows, dropped covered rows, closed dangling columns), so the Nu validator
accepts every standalone export with zero errors — including Word's calendar
table, whose rows disagree in width.

**Deliberately not carried across formats** (reported, never silently dropped):
PDF is export-only; docx loses `pre data-lang` (no slot in Word), `th scope`,
section grouping and element ids; Word comment threads are flat and resolved
state is not representable; `data:` non-image URLs, `file:` and `blob:` are
refused by the HTML importer.

**DOCX corpus survey (2026-10-21).** `test/fixtures/docx/` now holds 16 real
documents from Apache POI's and python-docx's test corpora (provenance and
licences in its README). Converting them found and fixed: a table cell's
paragraphs were joined with spaces, so a column of values printed as one
wrapped run; cell alignment (`jc`) was dropped when a single paragraph was
inlined; and page headers/footers, embedded objects and field instructions were
discarded without a word. All three are now reported. Remaining presentation
losses (table/column widths, row heights, vertical cell alignment, fonts) are
in SPEC §8. Every document imports in 31–42 ms and exports to PDF in 22–42 ms;
`qpdf --check` passes on all 16 PDFs, and the table-heavy handout round-trips
through docx back into LibreOffice with its grid intact.

**php2shell (CVE-2026-109618 / CVE-2026-109619, 2026-10-21): not applicable.**
Both are memory-safety bugs in the PHP interpreter (PHP-FPM, mod_php, php-cgi,
FrankenPHP, LiteSpeed); they are fixed by updating PHP itself. This project
contains no PHP: the repository has no `.php`/`composer.json` (checked), the
runtime is Node with zero dependencies (`npm audit` reports none; the lint
plugin and Playwright are dev-only), and the host here has neither a PHP
package nor a PHP binary nor a PHP listener. An analogous "document reaches an
interpreter" path does not exist either: nothing in `src/` calls `eval`,
`new Function` or a shell — `spawn` appears once, in `serve.js`, invoking
`xdg-open` with fixed arguments. The nearest untrusted-input surfaces are
tested behaviourally: a served document cannot run a script (e2e `untrusted`),
a cross-origin page cannot write the served file, a loopback-only `Host` is
enforced, and a symlink inside the document directory cannot read outside it
(the last three are new unit tests in `test/serve.test.js`).

**Deferred**: editor find/replace, drag-and-drop block reordering, an
insert-table control; `fixWhitespace` in-place reuse.

## The 2026-10-18 round (four-way review + a Hacker News read)

Four reviewers (editor, core pipeline, exporters, CLI/server) went over the whole
repo with running code, and the HN threads for the closest neighbours (HTML-Notepad,
Nash, Bento, "best way to version control documents") set the priorities: durability
above all, then version control, then polish. Everything actionable landed:

- **Eight ways malformed input destroyed content** (parse.js/entities.js): `<2` in
  prose parsed as a tag (the file grew on every `fmt` pass), `<!-->`/`--!>` swallowed
  the rest of the document, an unterminated quoted attribute ate it silently, a
  comment inside inline flow deleted the spaces around it, `&not=2` in a URL decoded
  to `¬=2`, `&#151;` became an invisible C1 control instead of an em dash,
  `script`/`style` entities were decoded against SPEC §4.6, and a duplicate
  attribute kept its last value. All pinned in test/format.test.js.
- **The exporters lost text silently**: `md --comments=critic|drop` dropped every
  aside that was not a thread, a table with rows outside its `<tbody>` dropped the
  rows, docx `figure()` dropped children beyond img/figcaption, and image `alt` never
  reached the package (now `wp:docPr descr`). A resolved thread and an unanchored
  thread now *warn* instead of exporting as something they are not.
- **The agent interface was quadratic**: `pathOf` re-walked the whole tree per path
  level and per match, so `get '*'` on a 241 KB document took **7.5 s**; with one
  index per query it is **0.38 s**. `note ls` and `get --json` share the same index.
- **The CLI contract had drifted**: mutating commands exited 2 on no-match (SPEC §7
  says 1), "bytes" were UTF-16 code units, a failed atomic write left its temp file
  behind, `--quiet` was accepted and ignored, and a markdown fragment grafted by
  `set`/`add` reused the document's existing comment ids.
- **`neodoc diff A B`** — the HN version-control ask ("git diff is not a pleasant
  thing for documents"): both sides canonicalized, patience-aligned block by block,
  git-like hunks whose header counts blocks, `--markdown`/`--json`, exit 1 on
  difference, plus a `.gitattributes` textconv recipe in docs/CLI.md.
- **Editor**: redo (Ctrl+Shift+Z/Ctrl+Y), an IME composition guard, the File System
  Access picker now refuses non-UTF-8 like the input path, the inline-element list
  derives from the vocabulary, no-op keyboard handlers no longer snapshot per
  keystroke, word count (debounced), toolbar tooltips, dark-mode + print chrome,
  focus-visible, `aria-live` status; wide tables scroll instead of overflowing.

Deferred on purpose:

- **Editor find/replace, drag-and-drop block reordering, an insert-table control** —
  each is a feature with its own e2e cost, not a gap in what exists. Find/replace is
  the first of these to build.
- **`fixWhitespace` in-place array reuse** — byte-identical when tried, but no
  wall-clock win measured; revisit if SPEC §9 budgets tighten.
- **Section/nested-list/pre-label styling extras** — subjective theme churn; the
  defaults browsers already provide are fine.

Nothing from the adversarial review (2026-10-16) is open either. Every finding it
produced was either fixed in `git log` (CLI/lint contract, markdown round trips, the
editor's refusal policy and undo stack, docx fidelity, head placement, the nesting
cap, the URL policy, path addressing, save safety, typing cost) or is listed below
as a deliberate choice.

The last round found three more, all fixed in the commits that follow it:

- **The mtime handshake refused the second save of every served session.** `POST /save`
  gave the writer no revision back, so save #2 compared the file against the mtime from
  *load* time, was refused 409, and turned into a download without touching the file —
  worse than the concurrent-write problem it was added for. A save now reports the
  revision it wrote, the page adopts it, and a download no longer marks the document
  saved. `e2e/served.spec.js` saves twice.
- **A `<title>` inside a `<head>` nested in the head never named the document**, so a
  browser showed an empty name. It is lifted out of the nested head now (the nested head
  itself stays, with a `structure` finding).
- **The iterator-helper guard scanned fewer directories than its comment claimed**, so a
  Node-22-only helper in `test/`, `e2e/`, `bin/` or `tools/` would have been invisible.
  It scans them now (verified by planting one).

A round after that is not a review but a fuzz: the three properties `format()` is
defined by — idempotence, canonical output lints clean, no character lost — were checked
on 12 000 generated documents, half of them junk (stray end tags, empty inline elements,
nested heads, character references, unknown elements, deep nesting) and half well-formed
vocabulary-only bodies. It found three bugs, all fixed:

- **A run of whitespace split by markup that produces no node was emitted as two
  spaces.** An empty inline element removed by normalization, or a stray end tag,
  left two text nodes with nothing between them; each half collapsed on its own, so
  `fmt` wrote two spaces, and the next pass collapsed them into one. Adjacent text
  nodes are one run now (SPEC §4.4).
- **A loose `<body>` (a document with no `<html>`) kept the presentational and event
  attributes `fmt` drops everywhere else**, because it was built from the loose element
  rather than from the walk `normalizeElement` does. The first `fmt` kept
  `style`/`class`/`on*`, the second dropped them. It goes through `cleanAttrs` now
  (SPEC §4.6).
- **`lint` called a `<title>` inside an out-of-place `<body>` fixable** — the walk
  remembered the last body it saw, `fmt` canonicalizes the document's own one, so the
  advice "run `neodoc fmt -w`" was about a finding `fmt` never touched and the exit
  code stayed 1. Only a direct child of the body `fmt` canonicalizes (or of the
  scaffolding it walks past) is advertised as relocatable now.

The check lives in `test/properties.test.js`: fixed-seed generators, properties-only
assertions, so it needs no editing when canonical output changes.

## Accepted / by design

- **A `<template><script>` is refused, not ignored.** A template is inert only while its
  children are in `.content`, which is where the HTML *parser* puts them; the editor builds
  nodes with `createElement` + `append`, and a script appended to a created template is a
  connected node that runs (measured, four shapes). `e2e/untrusted.spec.js` pins it.
- **A head `<link>`/`<noscript>`/unknown element makes the editor refuse the document.**
  A head child the editor does not adopt is a head child the next save deletes, because
  `canonicalText()` serializes the live page, so refusing is the only honest alternative to
  losing it.
- **CriticMarkup cannot carry change authors or timestamps.** `{--x--}` has no slot for
  them, which is why `--comments html` is the default and documented as lossless.
- **A lone image followed by an all-emphasis paragraph reads back as a figure.** That is
  the documented figure form; markdown cannot tell the two shapes apart.
- **`get`'s plain-text output is multi-line for a container.** `--json` is the machine
  interface; the plain form is for people.
- **A multi-line comment is not re-indented.** Its text is its content; moving it would
  change it. `fmt` leaves it at column 0 and `lint` says nothing.
- **A document's head `<style>` cannot restyle the editor chrome** (measured): the
  editor's stylesheet is the canonical one, and a document's head `<style>` is replaced by
  it before anything is adopted.
- **`meta[http-equiv]` is reported as an unknown attribute, with no rule of its own.**
  That finding already fails `lint` (severity `error`), `fmt` keeps the bytes, and the
  editor refuses a document carrying one, so a second, louder rule would only duplicate it.
- **A half-written comment reply is not part of the document's undo history.** Ctrl+Z with
  the caret in the chrome is left to the browser, which is the right undo for a text box.
- **The editor's `#open-input` refuses a document that is not UTF-8** rather than opening
  it with replacement characters; the CLI and `serve` do the same, with the same wording.
- **A save is refused (409) when the file changed under the page** — including when
  another tool rewrote it to identical bytes. That is the protection working: the reason is
  shown, the edits are kept as a download, and the document stays marked unsaved. On a
  filesystem with coarse timestamps a write inside the same tick can still be missed.
- **The comment sidebar refreshes on open and on commands, not on every keystroke** (SPEC
  §9). A structural edit made by typing can therefore leave a thread's *path* in the
  status bar stale; its Resolve/Reply actions use the thread id and keep working.

## Refuted

- **Path traversal on `serve`** (`/%2e%2e/…`, `?path=..%2F`), **zip entry-name injection in
  docx**, **billion-laughs**, **shell injection**, **`serve` binding beyond loopback**: all
  attacked, all held.
- **`<template><script>` is harmless**: measured otherwise (above).
- **A head `<link>`/`noscript`/unknown element is a false-positive refusal**: same
  reasoning as under "Accepted".

## How to run the checks this backlog was written against

```bash
npm test                       # 162 tests
npx oxlint                     # errors only; one style rule is a deliberate warning
node tools/bundle.js --check   # the committed editor page must match its modules
npx playwright test            # 27 e2e cases × 7 browser projects
```
