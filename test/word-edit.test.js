// In-place .docx editing: an edit may change the words it names and nothing else.
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { editWord } from '../src/word-edit.js';
import { inspect, openWord, outline } from '../src/word-model.js';
import { compareWord } from '../src/word-verify.js';
import { openPackage } from '../src/opc.js';
import { requirementsDocx } from './fixtures/requirements-docx.js';

const CORPUS = fileURLToPath(new URL('./fixtures/docx/', import.meta.url));
const CLI = fileURLToPath(new URL('../bin/neodoc.js', import.meta.url));
const DATE = '2026-01-02T03:04:05Z';

const edit = async (bytes, edits, extra = {}) => {
  const { revision } = await openWord(bytes);
  return editWord(bytes, { revision, author: 'Agent', date: DATE, edits, ...extra });
};
const mainOf = async (bytes) => (await openWord(bytes)).src;
const idOf = (doc, text) => doc.paragraphs.find((p) => p.text.includes(text)).id;
const code = (result) => { assert.equal(result.ok, false); return result.problems.map((p) => p.code).join(); };

test('replacing no parts returns the same bytes for every corpus file', async () => {
  for (const name of readdirSync(CORPUS).filter((f) => f.endsWith('.docx'))) {
    const bytes = new Uint8Array(readFileSync(join(CORPUS, name)));
    assert.deepEqual(Buffer.from(await openPackage(bytes).replace(new Map())), Buffer.from(bytes), name);
  }
});

test('an edit in any corpus file leaves every other part byte-identical and can be rejected', async () => {
  let edited = 0;
  for (const name of readdirSync(CORPUS).filter((f) => f.endsWith('.docx'))) {
    const bytes = new Uint8Array(readFileSync(join(CORPUS, name)));
    let doc;
    try { doc = await openWord(bytes); } catch (e) { assert.match(e.message, /document type/, name); continue; }
    let here = 0;
    for (const p of doc.paragraphs) {
      const piece = p.items.find((i) => i.kind === 'text' && !i.lock && /\p{L}/u.test(p.text.slice(i.from, i.to)));
      if (!piece) continue;
      for (const mode of ['tracked', 'direct']) {
        const text = `${p.text.slice(0, piece.from)}Changed & <kept>${p.text.slice(piece.to)}`;
        const result = await edit(bytes, [{ op: 'set_text', id: p.id, expect: p.text, text }], { mode });
        assert.ok(result.ok, `${name} ${p.id}: ${JSON.stringify(result.problems)}`);
        const report = await compareWord(bytes, result.bytes);
        assert.equal(report.ok, true, `${name} ${p.id} ${mode}: ${JSON.stringify(report)}`);
        assert.deepEqual(report.lost, {});
        assert.equal((await openWord(result.bytes)).paragraphs[p.index - 1].text, text);
      }
      edited++;
      if (++here === 10) break;
    }
  }
  assert.ok(edited > 50, `only ${edited} paragraphs were editable`);
});

test('the agent view shows requirement structure and says what is locked', async () => {
  const doc = await openWord(requirementsDocx());
  const view = outline(doc);
  const heading = view.paragraphs.find((p) => p.text === 'Thermal limits');
  assert.equal(heading.heading, 1);
  assert.deepEqual(heading.list, { numId: '1', level: 0 });
  const req = view.paragraphs.find((p) => p.text.startsWith('The unit shall'));
  assert.equal(req.id, '00000002');
  assert.deepEqual(req.bookmarks, ['REQ_001']);
  const reference = view.paragraphs.find((p) => p.text.startsWith('See '));
  assert.deepEqual(reference.locked, [{ text: '1.1', why: 'field result' }]);
  const report = await inspect(doc);
  assert.equal(report.customProperties.PLM_ID, 'DOC-0001');
  assert.deepEqual(report.contentControls, [{ tag: 'req-id', title: 'Requirement ID', bound: true }, { tag: 'note' }]);
  assert.deepEqual(report.fields, { REF: 1 });
});

test('a tracked replacement marks only the changed words and keeps formatting', async () => {
  const bytes = requirementsDocx();
  const result = await edit(bytes, [{ op: 'replace_text', id: '00000002', find: 'exceed 85 degC', replace: 'exceed 70.5 degC' }]);
  assert.ok(result.ok, JSON.stringify(result.problems));
  const xml = await mainOf(result.bytes);
  assert.match(xml, /<w:del w:id="\d+" w:author="Agent" w:date="2026-01-02T03:04:05Z"><w:r><w:rPr><w:b\/><\/w:rPr><w:delText>85<\/w:delText><\/w:r><\/w:del><w:ins [^>]+><w:r><w:rPr><w:b\/><\/w:rPr><w:t>70\.5<\/w:t><\/w:r><\/w:ins>/);
  assert.deepEqual(result.changes, [{ id: '00000002', before: 'The unit shall not exceed 85 degC.', after: 'The unit shall not exceed 70.5 degC.' }]);
});

test('direct mode writes the same final text without revision marks', async () => {
  const bytes = requirementsDocx();
  const result = await edit(bytes, [
    { op: 'replace_text', id: '00000002', find: 'shall not exceed 85', replace: 'must stay below 70' },
    { op: 'insert_paragraph', id: '00000002', text: 'A & B < C' },
    { op: 'delete_paragraph', id: '00000006', expect: 'Obsolete sentence.' },
  ], { mode: 'direct' });
  assert.ok(result.ok, JSON.stringify(result.problems));
  const doc = await openWord(result.bytes);
  assert.ok(!/<w:(?:ins|del)\b/.test(doc.src));
  const texts = doc.paragraphs.map((p) => p.text);
  assert.ok(texts.includes('The unit must stay below 70 degC.'));
  assert.equal(texts[texts.indexOf('The unit must stay below 70 degC.') + 1], 'A & B < C');
  assert.ok(!texts.includes('Obsolete sentence.'));
});

test('several edits to one paragraph land together, and empty cells can be filled', async () => {
  const bytes = requirementsDocx();
  const doc = await openWord(bytes);
  const empty = doc.paragraphs.find((p) => p.cell && !p.text);
  const result = await edit(bytes, [
    { op: 'replace_text', id: '00000002', find: 'unit', replace: 'module' },
    { op: 'replace_text', id: '00000002', find: 'degC', replace: 'K' },
    { op: 'set_text', id: empty.id, expect: '', text: 'Test' },
  ]);
  assert.ok(result.ok, JSON.stringify(result.problems));
  const texts = (await openWord(result.bytes)).paragraphs.map((p) => p.text);
  assert.ok(texts.includes('The module shall not exceed 85 K.'));
  assert.ok(texts.includes('Test'));
});

test('anything another system may key on is refused, with a reason', async () => {
  const bytes = requirementsDocx();
  const doc = await openWord(bytes);
  const see = idOf(doc, 'See ');
  const control = idOf(doc, 'REQ-001');
  const note = idOf(doc, 'Free note');
  const cases = [
    [{ op: 'replace_text', id: see, find: '1.1', replace: '1.2' }, 'locked'],
    [{ op: 'replace_text', id: control, find: 'REQ-001', replace: 'REQ-002' }, 'locked'],
    [{ op: 'replace_text', id: control, find: 'REQ-001', replace: 'REQ-002', allowContentControl: true }, 'locked'],
    [{ op: 'replace_text', id: note, find: 'Free', replace: 'Open' }, 'locked'],
    [{ op: 'replace_text', id: '00000003', find: 'inside outside', replace: 'x' }, 'anchor'],
    [{ op: 'delete_paragraph', id: '00000002', expect: 'The unit shall not exceed 85 degC.' }, 'anchor'],
    [{ op: 'set_text', id: '00000002', expect: 'old', text: 'new' }, 'stale'],
    [{ op: 'replace_text', id: '00000002', find: 'e', replace: 'i' }, 'ambiguous'],
    [{ op: 'replace_text', id: '00000002', find: 'absent', replace: 'i' }, 'no_match'],
    [{ op: 'replace_text', id: 'FFFFFFFF', find: 'a', replace: 'i' }, 'not_found'],
    [{ op: 'replace_text', id: '00000002', find: 'unit', replace: 'a\nb' }, 'bad_text'],
    [{ op: 'replace_text', id: '00000002', find: 'unit', replace: 'x', ocurrence: 1 }, 'bad_edit'],
  ];
  for (const [request, expected] of cases) assert.equal(code(await edit(bytes, [request])), expected, JSON.stringify(request));
  const allowed = await edit(bytes, [{ op: 'replace_text', id: note, find: 'Free', replace: 'Open', allowContentControl: true }]);
  assert.ok(allowed.ok, JSON.stringify(allowed.problems));
});

test('a paragraph holding only a line break can be deleted and restored', async () => {
  const bytes = new Uint8Array(readFileSync(join(CORPUS, 'FancyFoot.docx')));
  const doc = await openWord(bytes);
  const p = doc.paragraphs.find((x) => x.text === '\n');
  const result = await edit(bytes, [{ op: 'delete_paragraph', id: p.id, expect: '\n' }]);
  assert.ok(result.ok, JSON.stringify(result.problems));
  assert.equal((await compareWord(bytes, result.bytes)).mainPart, 'tracked changes only');
});

test('protected text cannot be changed, removed or added', async () => {
  const bytes = requirementsDocx();
  const protect = ['\\d+ degC'];
  for (const request of [
    { op: 'replace_text', id: '00000002', find: '85', replace: '70' },
    { op: 'insert_paragraph', id: '00000006', text: 'Also 12 degC' },
  ]) assert.equal(code(await edit(bytes, [request], { protect })), 'protected_text');
  assert.ok((await edit(bytes, [{ op: 'replace_text', id: '00000002', find: 'unit', replace: 'module' }], { protect })).ok);
  assert.equal(code(await edit(bytes, [{ op: 'delete_paragraph', id: '00000006', expect: 'Obsolete sentence.' }], { protect: ['('] })), 'bad_request');
});

test('new paragraphs get unused ids, so Word has no reason to renumber the others', async () => {
  const bytes = requirementsDocx();
  const result = await edit(bytes, [
    { op: 'insert_paragraph', id: '00000006', text: 'One' },
    { op: 'insert_paragraph', id: '00000006', text: 'Two', like: '00000002' },
  ]);
  const doc = await openWord(result.bytes);
  const added = doc.paragraphs.filter((p) => /^(?:One|Two)$/.test(p.text));
  assert.deepEqual(added.map((p) => [p.text, p.style]), [['One', 'Normal'], ['Two', 'Requirement']]);
  assert.deepEqual(added.map((p) => p.id), result.changes.map((c) => c.id));
  assert.equal(new Set(doc.paragraphs.map((p) => p.id)).size, doc.paragraphs.length);
  for (const p of added) assert.match(p.id, /^[1-7][0-9A-F]{7}$/);
});

test('one bad edit stops the whole batch and every problem is reported', async () => {
  const result = await edit(requirementsDocx(), [
    { op: 'replace_text', id: '00000002', find: 'unit', replace: 'module' },
    { op: 'replace_text', id: '00000002', find: 'absent', replace: 'x' },
    { op: 'explode', id: '00000002' },
  ]);
  assert.equal(result.bytes, undefined);
  assert.deepEqual(result.problems.map((p) => [p.edit, p.code]), [[1, 'no_match'], [2, 'bad_edit']]);
});

test('stale, protected, signed and encrypted files are not edited', async () => {
  const edits = [{ op: 'replace_text', id: '00000002', find: 'unit', replace: 'module' }];
  const bytes = requirementsDocx();
  assert.equal(code(await editWord(bytes, { revision: 'old', author: 'A', edits })), 'stale');
  assert.equal(code(await edit(requirementsDocx({ protect: 'readOnly' }), edits)), 'protected');
  assert.ok((await edit(requirementsDocx({ protect: 'trackedChanges' }), edits)).ok);
  assert.equal(code(await edit(requirementsDocx({ protect: 'trackedChanges' }), edits, { mode: 'direct' })), 'protected');
  assert.equal(code(await edit(requirementsDocx({ signed: true }), edits)), 'signed');
  await assert.rejects(openWord(Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0])), /password-protected/);
});

test('verify names what another tool lost', async () => {
  const before = requirementsDocx();
  const after = requirementsDocx({ lossy: true });
  const report = await compareWord(before, after);
  assert.equal(report.ok, false);
  assert.equal(report.mainPart, 'structure changed');
  assert.deepEqual(report.removedParts, ['customXml/item1.xml']);
  assert.deepEqual(report.lost.bookmarks, ['REQ_001']);
});

test('the CLI reads, edits to a new file, and never overwrites', () => {
  const dir = mkdtempSync(join(tmpdir(), 'neodoc-word-'));
  try {
    const source = join(dir, 'spec.docx');
    const target = join(dir, 'spec.edited.docx');
    writeFileSync(source, requirementsDocx());
    const run = (args, input) => {
      const r = spawnSync(process.execPath, [CLI, 'word', ...args], { input, encoding: 'utf8' });
      return { status: r.status, stderr: r.stderr, json: r.stdout ? JSON.parse(r.stdout) : null };
    };
    const { json: view } = run(['read', source, '--find', 'degC']);
    assert.equal(view.paragraphs.length, 1);
    const request = JSON.stringify({ revision: view.revision, author: 'Agent', edits: [{ op: 'replace_text', id: view.paragraphs[0].id, find: '85', replace: '70' }] });
    const original = readFileSync(source);
    assert.equal(run(['edit', source, '-', '-o', source], request).status, 2);
    assert.equal(run(['edit', source, '-', '-o', target, '--protect', '\\d+ degC'], request).json.problems[0].code, 'protected_text');
    assert.equal(run(['edit', source, '-', '-o', target], `\ufeff${request}`).status, 0);
    assert.equal(run(['edit', source, '-', '-o', target], request).status, 2);
    assert.deepEqual(readFileSync(source), original);
    const { status, json } = run(['verify', source, target]);
    assert.equal(status, 0);
    assert.equal(json.mainPart, 'tracked changes only');
    assert.equal(run(['edit', source, '-', '-o', join(dir, 'x.docx')], request.replace('85', 'zz')).status, 1);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
