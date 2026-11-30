import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { runWordCommand, WordPartialApplyError } from '../../src/word/bridge.ts';
import type { WordProcessOutcome } from '../../src/word/bridge.ts';
import type { WordStatus } from '../../src/word/types.ts';

const STATUS_JSON = JSON.stringify({
  ok: true,
  open: false,
  saved: true,
  readOnly: false,
  trackRevisions: true,
  userName: 'Martin, Aaron (TGRAMBD)',
  ownedWord: true,
  wordPid: 4242,
  timingsMs: 1234,
});

function runnerReturning(stdout: string, exitCode = 0, timedOut = false) {
  const calls: (readonly string[])[] = [];

  const runner = async (command: readonly string[]): Promise<WordProcessOutcome> => {
    calls.push(command);

    return { exitCode, stdout, stderr: '', timedOut };
  };

  return { runner, calls };
}

async function statusError(outcome: WordProcessOutcome): Promise<DocxError> {
  try {
    await runWordCommand('status', { path: 'C:/tmp/a.docx' }, { runner: async () => outcome });
  } catch (error) {
    if (error instanceof DocxError) return error;
    throw error;
  }

  throw new Error('expected the bridge to fail');
}

describe('Word bridge result handling', () => {
  test('parses one validated JSON line and writes the params file', async () => {
    let params = '';

    const result = await runWordCommand('status', { path: 'C:/tmp/a.docx' }, {
      runner: async (command) => {
        const index = command.indexOf('-ParamsFile');
        params = await Bun.file(command[index + 1] ?? '').text();

        return { exitCode: 0, stdout: STATUS_JSON, stderr: '', timedOut: false };
      },
    });

    expect(params).toBe('{"path":"C:/tmp/a.docx"}');
    // SAFETY: The fake runner returns the literal STATUS_JSON payload, and runWordCommand validates it as WordStatus.
    expect(result as WordStatus).toEqual(JSON.parse(STATUS_JSON));
  });

  test('rejects malformed JSON and multi-line output', async () => {
    const context = { runner: runnerReturning('not json').runner };

    await expect(runWordCommand('status', { path: 'a.docx' }, context)).rejects.toThrow('malformed JSON');

    const multi = runnerReturning(`${STATUS_JSON}\n${STATUS_JSON}\n`);

    await expect(runWordCommand('status', { path: 'a.docx' }, multi)).rejects.toThrow('2 JSON lines');
  });

  test('maps nonzero exits without ok:false and missing fields to WORD_FAILED', async () => {
    const nonzero = await statusError({ exitCode: 1, stdout: STATUS_JSON, stderr: 'boom', timedOut: false });

    expect(nonzero.code).toBe('WORD_FAILED');
    expect(nonzero.message).toContain('exited with code 1');

    const missing = await statusError({ exitCode: 0, stdout: JSON.stringify({ ok: true }), stderr: '', timedOut: false });

    expect(missing.code).toBe('WORD_FAILED');
    expect(missing.message).toContain('invalid open');
  });

  test('maps error payload codes and COM hresults', async () => {
    const dirty = await statusError({
      exitCode: 1,
      stdout: JSON.stringify({ ok: false, error: { message: 'dirty buffer', code: 'WORD_DOC_DIRTY' } }),
      stderr: '',
      timedOut: false,
    });

    expect(dirty.code).toBe('WORD_DOC_DIRTY');

    const unavailable = await statusError({
      exitCode: 1,
      stdout: JSON.stringify({ ok: false, error: { message: 'no Word', code: 'WORD_UNAVAILABLE' } }),
      stderr: '',
      timedOut: false,
    });

    expect(unavailable.code).toBe('WORD_UNAVAILABLE');

    const comFailure = await statusError({
      exitCode: 1,
      stdout: JSON.stringify({ ok: false, error: { message: 'Rows.Add failed', code: 'WORD_OP_FAILED', hresult: '0x800A1767' } }),
      stderr: '',
      timedOut: false,
    });

    expect(comFailure.code).toBe('WORD_FAILED');
    expect(comFailure.message).toContain('0x800A1767');
  });

  test('reports a timeout as WORD_FAILED and a spawn failure as WORD_UNAVAILABLE', async () => {
    const timedOut = await statusError({ exitCode: -1, stdout: '', stderr: '', timedOut: true });

    expect(timedOut.code).toBe('WORD_FAILED');
    expect(timedOut.message).toContain('timed out');

    await expect(runWordCommand('status', { path: 'a.docx' }, {
      runner: async () => {
        throw new Error('powershell.exe not found');
      },
    })).rejects.toThrow('Could not run Windows PowerShell');
  });

  test('validates command-specific payloads', async () => {
    await expect(runWordCommand('publish', { path: 'a', patchedPath: 'b', ifOpen: 'fail' }, {
      runner: async () => ({ exitCode: 0, stdout: JSON.stringify({ ok: true, action: 'patched', reopened: false, savedWasDirty: false }), stderr: '', timedOut: false }),
    })).rejects.toThrow('invalid action');

    await expect(runWordCommand('apply', { path: 'a', operations: [], tracked: true }, {
      runner: async () => ({ exitCode: 0, stdout: JSON.stringify({ ok: true, applied: [{ index: -1, op: 'setCell' }], revisionsAdded: 1 }), stderr: '', timedOut: false }),
    })).rejects.toThrow('invalid applied entry');

    const fields = await runWordCommand('fields', { path: 'a', save: true }, {
      runner: async () => ({
        exitCode: 0,
        stdout: JSON.stringify({ ok: true, bodyFields: 45, storyFields: 93, trackRevisionsRestored: true, saved: true, timingsMs: 5 }),
        stderr: '',
        timedOut: false,
      }),
    });

    expect(fields).toEqual({ ok: true, bodyFields: 45, storyFields: 93, trackRevisionsRestored: true, saved: true, timingsMs: 5 });
  });

  test('validates the save command payload', async () => {
    const saved = await runWordCommand('save', { path: 'a' }, {
      runner: async () => ({
        exitCode: 0,
        stdout: JSON.stringify({ ok: true, wasDirty: true, saved: true, timingsMs: 7 }),
        stderr: '',
        timedOut: false,
      }),
    });

    expect(saved).toEqual({ ok: true, wasDirty: true, saved: true, timingsMs: 7 });

    await expect(runWordCommand('save', { path: 'a' }, {
      runner: async () => ({
        exitCode: 0,
        stdout: JSON.stringify({ ok: true, saved: true }),
        stderr: '',
        timedOut: false,
      }),
    })).rejects.toThrow('invalid wasDirty');
  });

  test('apply reports its saved state and rejects a payload without it', async () => {
    const bridge = (payload: Record<string, boolean | number | readonly { index: number; op: string }[]>) => ({
      runner: async (): Promise<WordProcessOutcome> => ({ exitCode: 0, stdout: JSON.stringify(payload), stderr: '', timedOut: false }),
    });

    const applied = await runWordCommand('apply', { path: 'a', operations: [], tracked: true },
      bridge({ ok: true, applied: [{ index: 0, op: 'setCell' }], revisionsAdded: 2, saved: false }));

    expect(applied).toEqual({ ok: true, applied: [{ index: 0, op: 'setCell' }], revisionsAdded: 2, saved: false, timingsMs: 0 });

    await expect(runWordCommand('apply', { path: 'a', operations: [], tracked: true },
      bridge({ ok: true, applied: [], revisionsAdded: 0 }))).rejects.toThrow('invalid saved');
  });

  test('a mid-batch apply failure reports completed and failed operations and the unsaved state', async () => {
    const payload = {
      ok: false,
      error: {
        message: 'Operation 2 (setCell) failed: boom',
        partial: {
          completed: [{ index: 0, op: 'replaceText' }, { index: 1, op: 'insertRow', detail: 'row 4' }],
          failed: { index: 2, op: 'setCell', message: 'boom' },
          documentSaved: false,
        },
      },
    };

    const failure = await runWordCommand('apply', { path: 'a', operations: [], tracked: true }, {
      runner: async () => ({ exitCode: 1, stdout: JSON.stringify(payload), stderr: '', timedOut: false }),
    }).then(() => undefined, (error: DocxError) => error);

    expect(failure).toBeInstanceOf(WordPartialApplyError);

    if (!(failure instanceof WordPartialApplyError)) throw new Error('expected a partial apply error');

    expect(failure.code).toBe('WORD_PARTIAL_APPLY');
    expect(failure.partial.completed.map((entry) => entry.index)).toEqual([0, 1]);
    expect(failure.partial.failed).toEqual({ index: 2, op: 'setCell', message: 'boom' });
    expect(failure.partial.documentSaved).toBe(false);
    expect(failure.message).toContain('Completed operations 0, 1 are still applied');
    expect(failure.message).toContain('Word has no rollback');
    expect(failure.message).toContain('nothing was written to disk');
  });
});
