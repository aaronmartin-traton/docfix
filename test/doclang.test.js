// E1/E2/E5: the projection and its addressing (local://doclang-adaptation-design.md).
//
// E1 pins projection fidelity against `word read`'s own paragraph view; E2 pins
// thread stability across an edit (the docx4j CR-077 renumbering threat); E5
// drives a full thread-addressed edit round trip through the engine.

import test from 'node:test';
import assert from 'node:assert/strict';
import { openWord, outline } from '../src/word-model.js';
import { toDoclang, editsFromThreads } from '../src/doclang.js';
import { editWord } from '../src/word-edit.js';
import { compareWord } from '../src/word-verify.js';
import { requirementsDocx } from './fixtures/requirements-docx.js';

import { readFileSync } from 'node:fs';

function esc(s) { return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

async function project(bytes) {
  return toDoclang(bytes);
}


test('E1: every paragraph of every corpus file projects with its own thread', async () => {
  for (const name of ['SampleDoc', 'Numbering', 'TestTableColumns', 'FieldCodes', 'Styles']) {
    const bytes = new Uint8Array(readFileSync(`test/fixtures/docx/${name}.docx`));
    const { xml } = await project(bytes);
    const doc = await openWord(bytes);
    const view = outline(doc);
    const threads = [...xml.matchAll(/thread_id="(\d+)"/g)].map((m) => m[1]);
    assert.equal(threads.length, view.paragraphs.length, `${name}: one thread per paragraph`);
    assert.deepEqual(threads, view.paragraphs.map((p) => String(threadIdOf(p))), `${name}: threads follow the editor ids`);
  }
});

function threadIdOf(p) {
  return idFromThreadInverse(p.id);
}

function idFromThreadInverse(id) {
  const m = /^#(\d+)$/.exec(id);
  if (m) return 0x80000000 + Number(m[1]);
  return parseInt(id, 16);
}

test('E1: requirement document projects bookmarks, locks and styles', async () => {
  const { xml } = await project(requirementsDocx());
  assert.match(xml, /<label value="Requirement"\/>/);
  assert.match(xml, /bookmark name="REQ_001"/);
  assert.match(xml, /<locked why="field"\/>/);
  assert.match(xml, /<label value="cell 1\.1\.1"\/>/);
});

test('E1: text survives the projection byte-for-byte', async () => {
  const { xml } = await project(requirementsDocx());
  const doc = await openWord(requirementsDocx());
  const view = outline(doc);
  for (const p of view.paragraphs) {
    const thread = threadIdOf(p);
    const m = new RegExp(`<thread thread_id="${thread}"/>[\\s\\S]*?<\\/(?:text|heading)>`).exec(xml);
    assert.ok(m, `paragraph ${p.id} not projected`);
    const shown = m[0].split('\n').filter((l) => !/<\/?(?:text|heading\b|thread|label|custom)/.test(l) && l.trim()).map((l) => l.trim());
    assert.deepEqual(shown.join(' '), esc(p.text.trim()), `paragraph ${p.id} text`);
  }
});

test('E2: threads of untouched paragraphs survive one edit', async () => {
  const bytes = requirementsDocx();
  const before = (await project(bytes)).xml;
  const doc = await openWord(bytes);
  const view = outline(doc);
  const target = view.paragraphs.find((p) => p.text.includes('exceed'));
  const request = editsFromThreads({
    revision: (await project(bytes)).revision,
    author: 'Eval',
    edits: [{ op: 'replace_text', thread: target.id, find: '85', replace: '70' }],
  });
  const result = await editWord(bytes, request);
  assert.equal(result.ok, true, JSON.stringify(result.problems ?? []));
  const after = (await project(result.bytes)).xml;
  const beforeThreads = [...before.matchAll(/thread_id="(\d+)"/g)].map((m) => m[1]);
  const afterThreads = [...after.matchAll(/thread_id="(\d+)"/g)].map((m) => m[1]);
  assert.deepEqual(afterThreads, beforeThreads, 'thread ids are stable across an edit');
  assert.match(after, /shall not exceed 70 degC/);
  assert.doesNotMatch(after, /exceed 85/);
});

test('E5: thread-addressed batch applies and verifies clean', async () => {
  const bytes = requirementsDocx();
  const { revision } = await project(bytes);
  const doc = await openWord(bytes);
  const view = outline(doc);
  const obsolete = view.paragraphs.find((p) => p.text === 'Obsolete sentence.');
  const request = editsFromThreads({
    revision,
    author: 'Eval',
    edits: [
      { op: 'set_text', thread: obsolete.id, expect: 'Obsolete sentence.', text: 'Revised sentence.' },
    ],
  });
  const result = await editWord(bytes, request);
  assert.equal(result.ok, true, JSON.stringify(result.problems ?? []));
  const verdict = await compareWord(bytes, result.bytes);
  assert.equal(verdict.ok, true);
  assert.equal(verdict.mainPart, 'tracked changes only');
  assert.deepEqual(verdict.lost, {});
  const after = (await project(result.bytes)).xml;
  assert.match(after, /Revised sentence\./);
});
