import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocxError } from '../errors.ts';
import { buildPowerShellCommand } from '../render/command.ts';
import { stopRecordedWordProcess } from '../render/index.ts';
import bridgeScript from './ps/WordBridge.ps1' with { type: 'text' };
import publishSource from './ps/PublishFiles.cs' with { type: 'text' };
import type {
  ComOperation,
  WordAppliedOperation,
  WordApply,
  WordFailedOperation,
  WordFields,
  WordPartialApply,
  WordPublish,
  WordSave,
  WordSnapshot,
  WordStatus,
} from './types.ts';

export type WordCommand = 'status' | 'snapshot' | 'publish' | 'apply' | 'fields' | 'save';

export interface StatusParams {
  readonly path: string;
}

export interface SnapshotParams {
  readonly path: string;
  readonly outPath: string;
}

export interface PublishParams {
  readonly path: string;
  readonly patchedPath: string;
  readonly ifOpen: 'fail' | 'close';
  readonly expectedHash?: string | undefined;
}

export interface ApplyParams {
  readonly path: string;
  readonly operations: readonly ComOperation[];
  readonly tracked: boolean;
}

export interface FieldsParams {
  readonly path: string;
  readonly save: boolean;
}

export interface SaveParams {
  readonly path: string;
}

export type WordParams = StatusParams | SnapshotParams | PublishParams | ApplyParams | FieldsParams | SaveParams;

export type WordCommandResult = WordStatus | WordSnapshot | WordPublish | WordApply | WordFields | WordSave;

export interface WordProcessOutcome {
  readonly exitCode: number;
  readonly stdout: string;
  readonly stderr: string;
  readonly timedOut: boolean;
}

/** Seam for tests: runs one prepared PowerShell invocation. */
export type WordProcessRunner = (command: readonly string[], timeoutMs: number) => Promise<WordProcessOutcome>;

export interface WordBridgeOptions {
  readonly runner?: WordProcessRunner;
  readonly timeoutMs?: number;
}

const DEFAULT_TIMEOUTS: Readonly<Record<WordCommand, number>> = {
  status: 120_000,
  snapshot: 180_000,
  publish: 180_000,
  apply: 120_000,
  fields: 120_000,
  save: 120_000,
};

interface WordFailedWire {
  readonly index?: number;
  readonly op?: string;
  readonly message?: string;
}

interface WordPartialWire {
  readonly completed?: readonly WordAppliedWire[];
  readonly failed?: WordFailedWire | null;
  readonly documentSaved?: boolean | null;
}

interface WordErrorPayload {
  readonly message?: string;
  readonly code?: string;
  readonly hresult?: string;
  readonly partial?: WordPartialWire | null;
}

interface WordAppliedWire {
  readonly index?: number;
  readonly op?: string;
  readonly detail?: string;
}

interface WordWire {
  readonly ok?: boolean;
  readonly error?: WordErrorPayload;
  readonly timingsMs?: number;
  readonly open?: boolean;
  readonly saved?: boolean;
  readonly readOnly?: boolean;
  readonly trackRevisions?: boolean;
  readonly userName?: string;
  readonly ownedWord?: boolean;
  readonly wordPid?: number;
  readonly outPath?: string;
  readonly parts?: number;
  readonly xmlParts?: number;
  readonly binaryParts?: number;
  readonly synthesizedContentTypes?: boolean;
  readonly missingRelationshipParts?: readonly string[];
  readonly xmlBytes?: number;
  readonly action?: string;
  readonly reopened?: boolean;
  readonly savedWasDirty?: boolean;
  readonly applied?: readonly WordAppliedWire[];
  readonly revisionsAdded?: number;
  readonly bodyFields?: number;
  readonly storyFields?: number;
  readonly trackRevisionsRestored?: boolean;
  readonly wasDirty?: boolean;
}

function requiredBoolean(value: boolean | undefined, command: WordCommand, field: string): boolean {

  if (value === undefined || Object.prototype.toString.call(value) !== '[object Boolean]') {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned an invalid ${field}.`);
  }

  return value;
}

function requiredInteger(value: number | undefined, command: WordCommand, field: string): number {
  if (value === undefined || !Number.isInteger(value)) {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned an invalid ${field}.`);
  }

  return value;
}

function requiredString(value: string | undefined, command: WordCommand, field: string): string {
  if (value === undefined || Object.prototype.toString.call(value) !== '[object String]') {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned an invalid ${field}.`);
  }

  return value;
}

function requiredStringList(value: readonly string[] | undefined, command: WordCommand, field: string): readonly string[] {
  if (!Array.isArray(value)) {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned an invalid ${field}.`);
  }

  const result: string[] = [];

  for (const entry of value) result.push(requiredString(entry, command, field));

  return result;
}

function publishedAction(value: string | undefined, command: WordCommand): WordPublish['action'] {
  if (value === 'replaced' || value === 'saved-closed-replaced-reopened') return value;

  throw new DocxError('WORD_FAILED', `Word bridge ${command} returned an invalid action.`);
}

function appliedOperations(value: readonly WordAppliedWire[] | undefined, command: WordCommand): readonly WordAppliedOperation[] {
  if (!Array.isArray(value)) {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned an invalid applied list.`);
  }

  const result: WordAppliedOperation[] = [];

  for (const entry of value) {
    if (Object.prototype.toString.call(entry) !== '[object Object]' || entry.index === undefined
      || !Number.isInteger(entry.index) || entry.index < 0) {
      throw new DocxError('WORD_FAILED', `Word bridge ${command} returned an invalid applied entry.`);
    }

    const op = requiredString(entry.op, command, 'applied op');

    if (entry.detail === undefined) {
      result.push({ index: entry.index, op });
      continue;
    }

    result.push({ index: entry.index, op, detail: requiredString(entry.detail, command, 'applied detail') });
  }

  return result;
}

/** A batch stopped mid-way: earlier operations stay in Word's live buffer; there is no rollback. */
export class WordPartialApplyError extends DocxError {
  constructor(message: string, readonly partial: WordPartialApply) {
    super('WORD_PARTIAL_APPLY', message);
    this.name = 'WordPartialApplyError';
  }
}

function partialApply(wire: WordWire): WordPartialApply | undefined {
  const raw = wire.error?.partial;

  if (raw === undefined || raw === null || Object.prototype.toString.call(raw) !== '[object Object]') return undefined;

  let completed: readonly WordAppliedOperation[];
  let failed: WordFailedOperation | undefined;

  try {
    completed = appliedOperations(raw.completed, 'apply');

    if (raw.failed !== undefined && raw.failed !== null) {
      failed = {
        index: requiredInteger(raw.failed.index, 'apply', 'failed index'),
        op: requiredString(raw.failed.op, 'apply', 'failed op'),
        message: requiredString(raw.failed.message, 'apply', 'failed message'),
      };
    }
  } catch {
    return undefined;
  }

  const saved = raw.documentSaved;

  return { completed, failed, documentSaved: saved === true || saved === false ? saved : undefined };
}

function describePartialApply(message: string, partial: WordPartialApply): string {
  const done = partial.completed.length === 0
    ? 'No earlier operation completed.'
    : `Completed operations ${partial.completed.map((entry) => entry.index).join(', ')} are still applied in the open document; Word has no rollback.`;

  const failed = partial.failed === undefined
    ? ''
    : ` Failed operation ${partial.failed.index} (${partial.failed.op}) may have left partial edits.`;

  let state = " Word's saved state could not be read.";

  if (partial.documentSaved === false) state = ' The document has unsaved changes and nothing was written to disk.';
  else if (partial.documentSaved === true) state = ' Word reports no unsaved changes.';

  return `${message} ${done}${failed}${state} Run word snapshot to review the live buffer, then fix it with Word Undo or close without saving.`;
}

function wordFailure(wire: WordWire, command: WordCommand, stderr: string): DocxError {
  const error = wire.error;
  let message = `Word bridge ${command} failed.`;
  let code: string | undefined;
  let hresult: string | undefined;

  if (error !== undefined) {
    const rawMessage = error.message;

    if (rawMessage !== undefined && Object.prototype.toString.call(rawMessage) === '[object String]' && rawMessage.length > 0) {
      message = rawMessage;
    }

    const rawCode = error.code;

    if (rawCode !== undefined && Object.prototype.toString.call(rawCode) === '[object String]') code = rawCode;
    const rawHresult = error.hresult;

    if (rawHresult !== undefined && Object.prototype.toString.call(rawHresult) === '[object String]') hresult = rawHresult;
  }

  const location = hresult === undefined ? '' : ` (${hresult})`;

  const partial = command === 'apply' ? partialApply(wire) : undefined;

  if (partial !== undefined) return new WordPartialApplyError(describePartialApply(`${message}${location}`, partial), partial);

  if (code === 'WORD_DOC_DIRTY') return new DocxError('WORD_DOC_DIRTY', `${message}${location}`);

  if (code === 'WORD_UNAVAILABLE') return new DocxError('WORD_UNAVAILABLE', `${message}${location}`);

  const diagnostics = stderr.trim().length === 0 ? '' : ` PowerShell output: ${stderr.trim()}`;

  return new DocxError('WORD_FAILED', `${message}${location}${diagnostics}`);
}

function parseWordOutput(command: WordCommand, outcome: WordProcessOutcome): WordCommandResult {
  const lines = outcome.stdout.split(/\r?\n/).filter((line) => line.trim().length > 0);
  const diagnostics = outcome.stderr.trim().length === 0 ? '' : ` PowerShell output: ${outcome.stderr.trim()}`;

  if (lines.length !== 1) {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned ${lines.length} JSON lines instead of one (exit code ${outcome.exitCode}).${diagnostics}`);
  }

  let wire: WordWire;

  try {
    wire = JSON.parse(lines[0] ?? '');
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);

    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned malformed JSON: ${message}${diagnostics}`);
  }

  if (Object.prototype.toString.call(wire) !== '[object Object]') {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} did not return a JSON object.${diagnostics}`);
  }

  if (wire.ok !== true) {
    if (wire.ok === false) throw wordFailure(wire, command, outcome.stderr);

    throw new DocxError('WORD_FAILED', `Word bridge ${command} returned no ok flag (exit code ${outcome.exitCode}).${diagnostics}`);
  }

  if (outcome.exitCode !== 0) {
    throw new DocxError('WORD_FAILED', `Word bridge ${command} exited with code ${outcome.exitCode} after reporting success.${diagnostics}`);
  }

  const timingsMs = wire.timingsMs === undefined ? 0 : requiredInteger(wire.timingsMs, command, 'timingsMs');

  if (command === 'status') {
    return {
      ok: true,
      open: requiredBoolean(wire.open, command, 'open'),
      saved: requiredBoolean(wire.saved, command, 'saved'),
      readOnly: requiredBoolean(wire.readOnly, command, 'readOnly'),
      trackRevisions: requiredBoolean(wire.trackRevisions, command, 'trackRevisions'),
      userName: requiredString(wire.userName, command, 'userName'),
      ownedWord: requiredBoolean(wire.ownedWord, command, 'ownedWord'),
      wordPid: requiredInteger(wire.wordPid, command, 'wordPid'),
      timingsMs,
    };
  }

  if (command === 'snapshot') {
    return {
      ok: true,
      outPath: requiredString(wire.outPath, command, 'outPath'),
      parts: requiredInteger(wire.parts, command, 'parts'),
      xmlParts: requiredInteger(wire.xmlParts, command, 'xmlParts'),
      binaryParts: requiredInteger(wire.binaryParts, command, 'binaryParts'),
      synthesizedContentTypes: requiredBoolean(wire.synthesizedContentTypes, command, 'synthesizedContentTypes'),
      missingRelationshipParts: requiredStringList(wire.missingRelationshipParts, command, 'missingRelationshipParts'),
      xmlBytes: requiredInteger(wire.xmlBytes, command, 'xmlBytes'),
      timingsMs,
    };
  }

  if (command === 'publish') {
    return {
      ok: true,
      action: publishedAction(wire.action, command),
      reopened: requiredBoolean(wire.reopened, command, 'reopened'),
      savedWasDirty: requiredBoolean(wire.savedWasDirty, command, 'savedWasDirty'),
      timingsMs,
    };
  }

  if (command === 'apply') {
    return {
      ok: true,
      applied: appliedOperations(wire.applied, command),
      revisionsAdded: requiredInteger(wire.revisionsAdded, command, 'revisionsAdded'),
      saved: requiredBoolean(wire.saved, command, 'saved'),
      timingsMs,
    };
  }

  if (command === 'save') {
    return {
      ok: true,
      wasDirty: requiredBoolean(wire.wasDirty, command, 'wasDirty'),
      saved: requiredBoolean(wire.saved, command, 'saved'),
      timingsMs,
    };
  }

  return {
    ok: true,
    bodyFields: requiredInteger(wire.bodyFields, command, 'bodyFields'),
    storyFields: requiredInteger(wire.storyFields, command, 'storyFields'),
    trackRevisionsRestored: requiredBoolean(wire.trackRevisionsRestored, command, 'trackRevisionsRestored'),
    saved: requiredBoolean(wire.saved, command, 'saved'),
    timingsMs,
  };
}

async function runPowerShellProcess(command: readonly string[], timeoutMs: number): Promise<WordProcessOutcome> {
  const child = Bun.spawn([...command], {
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const stdoutPromise = new Response(child.stdout).text();
  const stderrPromise = new Response(child.stderr).text();
  const timeout = Promise.withResolvers<{ readonly timedOut: true; readonly exitCode: number }>();
  const timer = setTimeout(() => timeout.resolve({ timedOut: true, exitCode: -1 }), timeoutMs);

  const result = await Promise.race([
    child.exited.then((exitCode) => ({ timedOut: false, exitCode })),
    timeout.promise,
  ]);

  clearTimeout(timer);

  if (result.timedOut) {
    child.kill();
    await child.exited;
  }

  const [stdout, stderr] = await Promise.all([stdoutPromise, stderrPromise]);

  return { exitCode: result.exitCode, stdout, stderr, timedOut: result.timedOut };
}

export async function runWordCommand(command: 'status', params: StatusParams, options?: WordBridgeOptions): Promise<WordStatus>;
export async function runWordCommand(command: 'snapshot', params: SnapshotParams, options?: WordBridgeOptions): Promise<WordSnapshot>;
export async function runWordCommand(command: 'publish', params: PublishParams, options?: WordBridgeOptions): Promise<WordPublish>;
export async function runWordCommand(command: 'apply', params: ApplyParams, options?: WordBridgeOptions): Promise<WordApply>;
export async function runWordCommand(command: 'fields', params: FieldsParams, options?: WordBridgeOptions): Promise<WordFields>;
export async function runWordCommand(command: 'save', params: SaveParams, options?: WordBridgeOptions): Promise<WordSave>;
/**
 * Runs one bridge command: the script and the params JSON are written to a temp directory, the
 * script must answer with exactly one JSON line, and the result is validated per command.
 */
export async function runWordCommand(
  command: WordCommand,
  params: WordParams,
  options?: WordBridgeOptions,
): Promise<WordCommandResult> {
  const timeoutMs = options?.timeoutMs ?? DEFAULT_TIMEOUTS[command];
  const runner = options?.runner ?? runPowerShellProcess;
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-word-'));
  const scriptPath = join(directory, 'WordBridge.ps1');
  const paramsPath = join(directory, 'params.json');
  const pidFile = join(directory, 'word.pid');

  try {
    await writeFile(scriptPath, bridgeScript, 'utf8');
    await writeFile(join(directory, 'PublishFiles.cs'), publishSource, 'utf8');
    await writeFile(paramsPath, JSON.stringify(params), 'utf8');

    let outcome: WordProcessOutcome;
    const args = ['-Command', command, '-ParamsFile', paramsPath, '-PidFile', pidFile];

    try {
      outcome = await runner(buildPowerShellCommand(scriptPath, args), timeoutMs);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);

      throw new DocxError('WORD_UNAVAILABLE', `Could not run Windows PowerShell for the Word bridge: ${message}`);
    }

    if (outcome.timedOut) {
      // The runner killed PowerShell; stop the Word instance this run created, if any.
      await stopRecordedWordProcess(pidFile);

      throw new DocxError('WORD_FAILED', `Word bridge ${command} timed out after ${timeoutMs} ms.`);
    }

    return parseWordOutput(command, outcome);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}
