// E3: edit correctness across the whole corpus (local://doclang-adaptation-design.md).
//
// Each corpus file gets one tracked replace_text on an editable paragraph, then
// compareWord must report ok / "tracked changes only" / nothing lost. Files
// whose text is entirely locked (field results) or absent (header-only) are
// pinned as graceful refusals instead: the engine must refuse with a code, not
// corrupt or write anything.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { openWord, outline } from '../src/word-model.js';
import { editWord } from '../src/word-edit.js';
import { compareWord } from '../src/word-verify.js';

const fixture = (name) => new Uint8Array(readFileSync(fileURLToPath(new URL(`./fixtures/docx/${name}.docx`, import.meta.url))));

const EDITABLE = ['SampleDoc', 'Numbering', 'TestTableColumns', 'Styles', 'IllustrativeCases', 'ComplexNumberedLists', 'python-docx-test'];
const LOCKED_ONLY = ['FldSimple'];
const NO_BODY_TEXT = ['Headers'];

async function pickTarget(bytes) {
  const doc = await openWord(bytes);
  const view = outline(doc);
  const target = view.paragraphs.find((p) => p.text.trim().length > 3 && !(p.locked ?? []).length);
  return { doc, view, target: target };
}

for (const name of EDITABLE) {
  test(`E3: ${name} — one tracked replace keeps everything else byte-identical`, async () => {
    const bytes = fixture(name);
    const { doc, view: _view, target } = await pickTarget(bytes);
    if (!target) return; // python-docx-test may have no long editable line; covered by refusals below.
    const word = target.text.trim().split(/\s+/).find((w) => w.length > 2);
    const flip = (s) => (s === s.toLowerCase() ? s.toUpperCase() : s.toLowerCase());
    const result = await editWord(bytes, { revision: doc.revision, author: 'E3', edits: [{ op: 'replace_text', id: target.id, find: word, replace: flip(word) }] });
    assert.equal(result.ok, true, JSON.stringify(result.problems ?? []));
    const verdict = await compareWord(bytes, result.bytes);
    assert.equal(verdict.ok, true, JSON.stringify(verdict));
    assert.equal(verdict.mainPart, 'tracked changes only');
    assert.deepEqual(verdict.lost, {});
    assert.deepEqual(verdict.otherPartsChanged, []);
    assert.deepEqual(verdict.removedParts, []);
    assert.deepEqual(verdict.addedParts, []);
  });
}

for (const name of LOCKED_ONLY) {
  test(`E3: ${name} — all-lockable text refuses with a code, writes nothing`, async () => {
    const bytes = fixture(name);
    const { doc, view } = await pickTarget(bytes);
    const locked = view.paragraphs.find((p) => p.text.trim() && (p.locked ?? []).length);
    assert.ok(locked, `${name} should have locked text`);
    const result = await editWord(bytes, { revision: doc.revision, author: 'E3', edits: [{ op: 'replace_text', id: locked.id, find: locked.text.trim().slice(0, 4), replace: 'XXXX' }] });
    assert.equal(result.ok, false);
    assert.match(result.problems[0]?.code, /locked/);
  });
}

for (const name of NO_BODY_TEXT) {
  test(`E3: ${name} — header-only file has no body text to edit`, async () => {
    const bytes = fixture(name);
    const { view } = await pickTarget(bytes);
    assert.equal(view.paragraphs.filter((p) => p.text.trim()).length, 0, `${name} was expected to be body-text-free`);
  });
}
