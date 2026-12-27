# Next: agent editing of Word requirements documents

Goal: let agents edit `.docx` requirements used with Dassault 3DEXPERIENCE without
losing metadata, structure or traceability. The engine exists
([contract](docs/WORD-EDITING.md)). What is left needs Word and the real system.

**Never commit a real document, its text, or JSON output from it.** Keep them outside
this repository. `.gitignore` blocks Word files and `private/` as a backstop only.

## 1. Set up (5 minutes)

```bash
git clone -b docx-agent-editing https://github.com/asmartin-ai/neodoc.git
cd neodoc
node --version      # 20.12 or newer
node --test test/word-edit.test.js
```

- [ ] All tests pass on that machine.

## 2. Find out what the real documents depend on

Use a copy of one representative document, stored outside the repository.

- [ ] Run `node bin/neodoc.js word inspect copy.docx`. Note bookmarks, content
      controls, custom properties, custom XML, field types and style names.
- [ ] Ask which product reads the file, because each depends on something different:

| Product | Depends on | Consequence |
|---|---|---|
| Requirement Capture for Word (TRM) | Capture markers, shown as bookmarks | Bookmarks must survive |
| Reqtify | Style names, text patterns and requirement ids | Styles and id text must not change |
| Collaboration for Microsoft | Mapped file properties, and its own check-out | Properties must survive; check out through the app |

Sources and open questions: [research](docs/research/word-requirements-tools.md).

## 3. Measure what the existing project does today

- [ ] Make one small edit with the existing tool.
- [ ] Run `node bin/neodoc.js word verify before.docx after.docx`.
- [ ] Keep the `lost`, `removedParts` and `otherPartsChanged` lists. They decide
      whether to replace its writer or only add `verify` as a check.

## 4. Prove the round trip on a test object

Use a scratch document in a test workspace, not a released one. Stop at the first
failure and keep both files.

- [ ] Edit one requirement in `tracked` mode. Open it in Word: no repair prompt.
- [ ] In Word, Reject All gives the original text. Accept All gives the new text.
- [ ] Replace the last words of a paragraph and insert a paragraph after it in the
      same batch, then Reject All. LibreOffice drops an empty paragraph here; check
      that Word does not.
- [ ] Accept the changes, save in Word, then `word verify` against the original.
      Record what Word itself rewrites, including paragraph ids.
- [ ] Check the file in through the normal route. Then check it out and compare.
- [ ] Re-run capture or analysis. The same requirements must match: none new,
      duplicated or deleted, and links intact.
- [ ] Repeat with an unedited file as the control.

Until this passes, treat 3DEXPERIENCE compatibility as unproven. The public Dassault
documentation does not say how capture markers are stored or matched.

## 4a. Shipped in this fork (2026-12-27)

Done on the `docxtool` branch of `aaronmartin-traton/neodoc`, without real
documents and without Word:

- **DocLang projection** (`src/doclang.js`): `openWord` → a DocLang XML instance.
  Paragraphs become `<text>`/`<heading>`; element heads carry a `<thread>` whose
  id is the editor's own paragraph id (hex paraId as-is, positional `#n` ids
  offset by `0x80000000` so the two shapes cannot collide). Styles, list, cell
  position, bookmarks, controls and locks go into `<label>`/`<custom>` — no
  payload text is fabricated. Evals: `test/doclang.test.js` (E1 projection
  fidelity, E2 thread stability across an edit, E5 thread-addressed batch).
- **`.dclx` archive** (`src/doclang-pack.js`): projection + the original .docx
  embedded byte-identically as the spec's `source` relationship, with a source
  descriptor. Evals: `test/doclang-pack.test.js`.
- **Agent tool server** (`plugin/server.js`): line-JSON stdio server exposing
  read / project / edit / verify. Host passes author, mode and `--protect` after
  the request, so the agent cannot weaken them. Evals: `test/plugin.test.js`.
- **docxtools adapter** (`docxtool/src/doclang/`): the same surface consumed
  from the Bun side across the process seam, with the E1–E6 eval suite
  (`docxtool/test/doclang/adapter.test.ts`). The corpus requirement generator
  stays the single fixture source (`docxtool/test/doclang/fixture.ts`).

What the evals do NOT cover: real Word, 3DEXPERIENCE round trips, a fine-tuned
model consuming the projection. Step 4 below is still the gate.

## 5. Connect the existing project

- [x] Call the CLI from it (or import the modules if it is JavaScript).
- [x] Give agents read, edit and verify only. Set `author`, `mode`, output path and
      `--protect` for the requirement id pattern in the host program.
  (`plugin/server.js` and `docxtool/src/doclang/` both enforce this split.)
- [ ] Keep `tracked` mode, with a person accepting changes in Word before check-in.
- [ ] Keep the original file and the verify report for each edit.
- [ ] Confirm the AI service in use is approved for these documents. `neodoc word`
      makes no network calls, but the agent sees whatever `read` returns.

## 6. Build only if step 2 or 4 shows the need

- [ ] Headers, footers, notes and comments: add when a real edit needs them.
- [ ] Printed section numbers in `read`: add if agents are asked for "section 3.2.1".
- [ ] Data-bound content controls: update the data store and the text together.
- [ ] Edits to table rows.
- [ ] An MCP server: only if the existing project cannot call a command.

## Paused: open a Neodoc document in other applications

Agreed design, not started. Resume only if the Word work leaves room for it.

- No plugins inside the host applications. A local helper is optional.
- Obsidian gets an editable Markdown copy in the vault.
- VSCode uses its built-in browser with `neodoc serve`. Editing and saving this way
  was tried and works. Other editors fall back to the normal browser.
- A chooser picks the target application. Copies go in `NAME.neodoc-work/` beside the
  source and are never deleted automatically.
- Changes made elsewhere come back through review, block by block. A changed source
  stops the import.
- Cloud targets (Microsoft 365, Google Docs) are optional and need sign-in.

## Housekeeping

- [ ] Review `docx-agent-editing` and merge it into `main`.
- [ ] Tests leave `neodoc-*` folders in the system temp directory. Remove them after
      each run.
- [ ] Choose a package name before publishing to npm: `neodoc` belongs to another
      project.
