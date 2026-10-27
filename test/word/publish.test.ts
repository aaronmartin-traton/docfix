import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocxError } from '../../src/errors.ts';
import type { WordStatus } from '../../src/word/types.ts';
import { planPublish, publishDocument } from '../../src/word/publish.ts';

function status(overrides: Partial<WordStatus>): WordStatus {
  return {
    ok: true,
    open: false,
    saved: true,
    readOnly: false,
    trackRevisions: false,
    userName: 'Tester',
    ownedWord: false,
    wordPid: 0,
    timingsMs: 1,
    ...overrides,
  };
}

describe('publish planning', () => {
  test('replaces a closed file and saves/close/replaces an open clean one', () => {
    expect(planPublish(status({ open: false }))).toBe('replace');
    expect(planPublish(status({ open: true, saved: true }))).toBe('save-close-replace-reopen');
  });

  test('refuses a dirty open document unless --if-open close is selected', () => {
    expect(planPublish(status({ open: true, saved: false }))).toEqual({ error: 'WORD_DOC_DIRTY' });
    expect(planPublish(status({ open: true, saved: false }), 'close')).toBe('save-close-replace-reopen');
  });
});

describe('atomic publish', () => {
  let directory = '';

  beforeAll(async () => {
    directory = await mkdtemp(join(tmpdir(), 'docxtool-publish-test-'));
  });

  afterAll(async () => {
    await rm(directory, { recursive: true, force: true });
  });

  test('replaces the target bytes and leaves no temporary file behind', async () => {
    const target = join(directory, 'live.docx');
    const patched = join(directory, 'patched.docx');

    await writeFile(target, 'old bytes');
    await writeFile(patched, 'new bytes');
    const outcome = await publishDocument(target, patched, 'replace');

    expect(outcome).toEqual({ action: 'replaced', reopened: false, savedWasDirty: false });
    expect(await readFile(target, 'utf8')).toBe('new bytes');
    expect((await readdir(directory)).sort()).toEqual(['live.docx', 'patched.docx']);
  });

  test('refuses a dirty plan and reports a missing patched file', async () => {
    const target = join(directory, 'dirty.docx');

    await writeFile(target, 'old bytes');

    await expect(publishDocument(target, target, { error: 'WORD_DOC_DIRTY' })).rejects.toThrow(DocxError);
    await expect(publishDocument(target, join(directory, 'missing.docx'), 'replace')).rejects.toThrow('Patched file not found');
    expect(await readFile(target, 'utf8')).toBe('old bytes');
  });
});
