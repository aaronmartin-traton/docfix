import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { requirementsDocxBytes } from './fixture.ts';
import { projectDoclang, wordEdit, wordRead, wordVerify } from '../../src/doclang/index.ts';

const ROOT = resolve(import.meta.dir, '../../..');
const SAMPLE = join(ROOT, 'test', 'fixtures', 'docx', 'SampleDoc.docx');
let directory = '';

beforeAll(async () => {
  directory = await mkdtemp(join(tmpdir(), 'docxtool-doclang-'));
});

afterAll(async () => {
  await rm(directory, { recursive: true, force: true });
});

function out(name: string): string {
  return join(directory, name);
}

describe('doclang adapter (E1–E6 through the process seam)', () => {
  test('E1: word read returns the paragraph view with editor ids', async () => {
    const view = await wordRead(SAMPLE);
    expect(view.paragraphs.length).toBe(7);
    expect(view.paragraphs[0]?.id).toBe('#1');
    expect(view.revision).toMatch(/^[0-9a-f]{64}$/);
  });

  test('E1: projection carries every paragraph as its own thread', async () => {
    const { xml, revision } = await projectDoclang(SAMPLE);
    expect(xml).toContain('<doclang version="0.7">');
    expect((xml.match(/thread_id=/g) ?? []).length).toBe(7);
    expect(revision).toMatch(/^[0-9a-f]{64}$/);
  });

  test('E1: requirement document projects bookmarks, styles and locks', async () => {
    const file = out('req.docx');
    await writeFile(file, await requirementsDocxBytes());
    const { xml } = await projectDoclang(file);
    expect(xml).toContain('<label value="Requirement"/>');
    expect(xml).toContain('bookmark name="REQ_001"');
    expect(xml).toContain('<locked why="field"/>');
  });

  test('E2: threads survive one edit', async () => {
    const { xml: before, revision } = await projectDoclang(SAMPLE);
    const result = await wordEdit(SAMPLE, { revision, author: 'E2', edits: [{ op: 'replace_text', id: '#2', find: 'page 1', replace: 'page 2' }] }, out('e2.docx'));
    expect(result.ok).toBe(true);
    const { xml: after } = await projectDoclang(out('e2.docx'));
    const beforeThreads = (before.match(/thread_id="\d+"/g) ?? []).join(',');
    const afterThreads = (after.match(/thread_id="\d+"/g) ?? []).join(',');
    expect(afterThreads).toBe(beforeThreads);
    expect(after).toContain('page 2');
  });

  test('E3: tracked edit verifies clean against the source', async () => {
    const { revision } = await projectDoclang(SAMPLE);
    const result = await wordEdit(SAMPLE, { revision, author: 'E3', edits: [{ op: 'set_text', id: '#1', expect: 'I am a test document', text: 'I am a test document v2' }] }, out('e3.docx'));
    expect(result.ok).toBe(true);
    const verdict = await wordVerify(SAMPLE, out('e3.docx'));
    expect(verdict.ok).toBe(true);
    expect(verdict.mainPart).toBe('tracked changes only');
    expect(Object.keys(verdict.lost).length).toBe(0);
    expect(verdict.otherPartsChanged).toEqual([]);
    expect(verdict.removedParts).toEqual([]);
    expect(verdict.addedParts).toEqual([]);
  });

  test('E4: host protect refuses touching edits and writes nothing', async () => {
    const { revision } = await projectDoclang(SAMPLE);
    const target = out('protected.docx');
    const result = await wordEdit(SAMPLE, { revision, author: 'E4', edits: [{ op: 'replace_text', id: '#2', find: 'page', replace: 'pane' }] }, target, ['page']);
    expect(result.ok).toBe(false);
    expect(JSON.stringify(result)).toContain('protected_text');
    expect(existsSync(target)).toBe(false);
  });

  test('E4: agent-supplied protect cannot weaken host protect', async () => {
    const { revision } = await projectDoclang(SAMPLE);
    const target = out('weakened.docx');
    const result = await wordEdit(SAMPLE, { revision, author: 'E4', edits: [{ op: 'replace_text', id: '#2', find: 'page', replace: 'pane' }], protect: [] }, target, ['page']);
    expect(result.ok).toBe(false);
    expect(JSON.stringify(result)).toContain('protected_text');
    expect(existsSync(target)).toBe(false);
  });

  test('E6: stale revision is refused with the engine code', async () => {
    const result = await wordEdit(SAMPLE, { revision: 'deadbeef'.repeat(8), author: 'E6', edits: [{ op: 'replace_text', id: '#2', find: 'page', replace: 'pane' }] }, out('stale.docx'));
    expect(result.ok).toBe(false);
    expect(JSON.stringify(result)).toContain('stale');
  });

  test('E6: AE protect patterns allow compliant edits and keep them clean', async () => {
    const file = out('req-protect.docx');
    await writeFile(file, await requirementsDocxBytes());
    const { revision } = await projectDoclang(file);
    const target = out('req-edited.docx');
    const result = await wordEdit(file, { revision, author: 'E6', edits: [{ op: 'replace_text', id: '00000002', find: '85', replace: '70' }] }, target, ['Last Modified in TW\\d{4}', 'AER\\d+_\\d+']);
    expect(result.ok).toBe(true);
    expect(JSON.stringify(result)).not.toContain('protected_text');
    expect(existsSync(target)).toBe(true);
    const verdict = await wordVerify(file, target);
    expect(verdict.ok).toBe(true);
    expect(verdict.mainPart).toBe('tracked changes only');
  });

  test('E6: protect keeps AER ids when the edit would rename one', async () => {
    const file = out('req-protect2.docx');
    await writeFile(file, await requirementsDocxBytes());
    const { revision } = await projectDoclang(file);
    const target = out('req-renamed.docx');
    // The requirement id lives in a bound content control, so the engine
    // refuses with `locked` before protect is even consulted — pin that code.
    const result = await wordEdit(file, { revision, author: 'E6', edits: [{ op: 'replace_text', id: '00000005', find: 'REQ-001', replace: 'REQ-002' }] }, target, ['REQ-\\d+']);
    expect(result.ok).toBe(false);
    expect(JSON.stringify(result)).toContain('locked');
    expect(existsSync(target)).toBe(false);
  });
});
