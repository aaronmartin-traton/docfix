// E4/E6 through the tool server: protect invariants and refusal surfacing
// (local://doclang-adaptation-design.md). The server is spawned fresh per case
// because each call is one line in, one line out.

import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { requirementsDocx } from './fixtures/requirements-docx.js';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const FIXTURE = join(ROOT, 'test', 'fixtures', 'docx', 'SampleDoc.docx');
const REVISION = 'ea2c517bd7be4628887eb97f630334b93b894f4522d2c0adae263e602d76df92';

function callServer(calls) {
  return new Promise((resolvePromise, rejectPromise) => {
    const p = spawn(process.execPath, [join(ROOT, 'plugin', 'server.js')], { cwd: ROOT, stdio: ['pipe', 'pipe', 'pipe'] });
    let out = '';
    let err = '';
    p.stdout.on('data', (d) => { out += d; });
    p.stderr.on('data', (d) => { err += d; });
    p.on('error', rejectPromise);
    p.on('exit', () => {
      const lines = out.split('\n').filter(Boolean);
      if (lines.length !== calls.length) rejectPromise(new Error(`server returned ${lines.length} lines for ${calls.length} calls; stderr: ${err}`));
      else resolvePromise(lines.map((l) => JSON.parse(l)));
    });
    for (const call of calls) p.stdin.write(`${JSON.stringify(call)}\n`);
    p.stdin.end();
  });
}

test('E4: host protect patterns refuse touching edits and write nothing', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'neodoc-plugin-'));
  try {
    const out = join(dir, 'out.docx');
    const [response] = await callServer([
      { tool: 'edit', file: FIXTURE, request: { revision: REVISION, author: 'Host', edits: [{ op: 'replace_text', id: '#2', find: 'page', replace: 'pane' }] }, out, protect: ['page'] },
    ]);
    assert.equal(response.ok, false);
    assert.match(response.error.message, /protected_text/);
    assert.equal(existsSync(out), false, 'a refused batch must not write the output');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('E4: agent-supplied protect cannot weaken host protect', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'neodoc-plugin-'));
  try {
    const out = join(dir, 'out.docx');
    const [response] = await callServer([
      { tool: 'edit', file: FIXTURE, request: { revision: REVISION, author: 'Agent', edits: [{ op: 'replace_text', id: '#2', find: 'page', replace: 'pane' }], protect: [] }, out, protect: ['page'] },
    ]);
    assert.equal(response.ok, false);
    assert.match(response.error.message, /protected_text/);
    assert.equal(existsSync(out), false);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('E6: allowed edit writes a new file and verify passes it', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'neodoc-plugin-'));
  try {
    const out = join(dir, 'out.docx');
    const [editResponse, verifyResponse] = await callServer([
      { tool: 'edit', file: FIXTURE, request: { revision: REVISION, author: 'Host', edits: [{ op: 'replace_text', id: '#2', find: 'page 1', replace: 'page 2' }] }, out },
      { tool: 'verify', file: FIXTURE, request: { after: out } },
    ]);
    assert.equal(editResponse.ok, true, JSON.stringify(editResponse));
    assert.equal(existsSync(out), true);
    assert.equal(verifyResponse.ok, true, JSON.stringify(verifyResponse));
    assert.equal(verifyResponse.result.mainPart, 'tracked changes only');
    assert.deepEqual(verifyResponse.result.lost, {});
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('E6: requirement-document protect and refusal codes surface verbatim', async () => {
  const bytes = requirementsDocx();
  const scratch = mkdtempSync(join(tmpdir(), 'neodoc-plugin-'));
  const fixture = join(scratch, 'req.docx');
  const out = join(scratch, 'out.docx');
  const { openWord } = await import('../src/word-model.js');
  const doc = await openWord(bytes);
  const { revision } = doc;
  try {
    writeFileSync(fixture, bytes);
    const [response] = await callServer([
      { tool: 'edit', file: fixture, request: { revision, author: 'Host', edits: [{ op: 'set_text', id: '00000002', expect: 'wrong', text: 'x' }] }, out },
    ]);
    assert.equal(response.ok, false);
    assert.match(response.error.message, /stale/);
    assert.equal(existsSync(out), false);
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
});

test('E6: edit refuses an existing output', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'neodoc-plugin-'));
  try {
    const out = join(dir, 'out.docx');
    const fs = await import('node:fs');
    fs.writeFileSync(out, 'x');
    const [response] = await callServer([
      { tool: 'edit', file: FIXTURE, request: { revision: REVISION, author: 'Host', edits: [{ op: 'replace_text', id: '#2', find: 'page 1', replace: 'page 2' }] }, out },
    ]);
    assert.equal(response.ok, false);
    assert.match(response.error.message, /already exists/);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('server help describes the tool surface', async () => {
  const [response] = await callServer([{ tool: 'help' }]);
  assert.equal(response.ok, true);
  assert.equal(response.result.tools.read.args.length, 1);
  assert.match(response.result.tools.edit.description, /lossless/);
});
