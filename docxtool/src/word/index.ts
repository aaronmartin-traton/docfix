import { mkdtemp, mkdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { DocxError } from '../errors.ts';
import { loadModel } from '../model/index.ts';
import type { DocModel } from '../model/types.ts';
import { DocxPackage } from '../pkg/package.ts';
import type { Op } from '../plan/types.ts';
import type { Profile } from '../profiles/types.ts';
import { runWordCommand } from './bridge.ts';
import type { ApplyParams, WordBridgeOptions } from './bridge.ts';
import { planComApply, verifyWordApply } from './apply.ts';
import type { ComApplyPlan } from './apply.ts';
import { publishDocument, verifyPublish } from './publish.ts';
import type { PublishOutcome, PublishPlan } from './publish.ts';
import type { PartBlob } from './flat-opc.ts';
import { auditRelationshipParts } from './flat-opc.ts';
import type { WordApply, WordFields, WordSave, WordSnapshot, WordStatus } from './types.ts';
import type { PatchContext } from '../patch/index.ts';
import type { VerifyReport } from '../verify/index.ts';

export { runWordCommand, WordPartialApplyError } from './bridge.ts';

export type {
  ApplyParams,
  FieldsParams,
  PublishParams,
  SnapshotParams,
  StatusParams,
  WordBridgeOptions,
  WordCommand,
  WordCommandResult,
  WordParams,
  WordProcessOutcome,
  WordProcessRunner,
} from './bridge.ts';

export { planComApply, verifyWordApply } from './apply.ts';

export type { ComApplyPlan } from './apply.ts';

export { parseFlatOpc, synthesizeContentTypes, auditRelationshipParts } from './flat-opc.ts';

export type { FlatOpcPackage, PartBlob } from './flat-opc.ts';

export { commentComIndex, resolveComHints } from './locators.ts';

export type { ComHintResolution } from './locators.ts';

export { planPublish, publishDocument, replaceFileAtomically, verifyPublish } from './publish.ts';

export type { PublishOutcome, PublishPlan } from './publish.ts';

export type { ComHints, ComOperation, WordApply, WordFailedOperation, WordFields, WordPartialApply, WordPublish, WordSave, WordSnapshot, WordStatus } from './types.ts';

export interface WordPublishRequest {
  readonly docPath: string;
  readonly patchedPath: string;
  readonly inputBytes: Uint8Array;
  readonly patchedBytes: Uint8Array;
  readonly ops: readonly Op[] | undefined;
  readonly source?: DocModel | undefined;
  readonly profile: Profile;
  readonly ifOpen: 'fail' | 'close';
  readonly context: PatchContext;
  readonly bridge?: WordBridgeOptions;
}

export type WordPublishOutcome =
  | { readonly verified: false; readonly report: VerifyReport }
  | {
    readonly verified: true;
    readonly report: VerifyReport;
    readonly plan: PublishPlan;
    readonly published: PublishOutcome;
  };

export interface WordApplyRequest {
  readonly path: string;
  readonly model: DocModel;
  readonly ops: readonly Op[];
  readonly tracked: boolean;
  readonly profile: Profile;
  readonly author: string | undefined;
  readonly bridge?: WordBridgeOptions;
}

export interface WordApplyOutcome {
  readonly applied: WordApply;
  readonly plan: ComApplyPlan;
  readonly report: VerifyReport;
}

/** Resolves a path that must exist as a local file; Word commands never read Git revisions. */
export async function requireWordFile(path: string): Promise<string> {
  const absolute = resolve(path);
  let info;

  try {
    info = await stat(absolute);
  } catch {
    throw new DocxError('SOURCE_NOT_FOUND', `File not found: ${absolute}.`);
  }

  if (!info.isFile()) throw new DocxError('SOURCE_NOT_FOUND', `Not a file: ${absolute}.`);

  return absolute;
}

export async function wordStatus(path: string, options?: WordBridgeOptions): Promise<WordStatus> {
  const absolute = await requireWordFile(path);

  return runWordCommand('status', { path: absolute }, options);
}

export async function wordSave(path: string, options?: WordBridgeOptions): Promise<WordSave> {
  const absolute = await requireWordFile(path);

  return runWordCommand('save', { path: absolute }, options);
}

/**
 * Snapshots the live buffer (not the saved file) to `outPath`. The bridge converts Word's Flat
 * OPC; the written package is audited again here so a missing relationship part cannot hide.
 */
export async function wordSnapshot(path: string, outPath: string, options?: WordBridgeOptions): Promise<WordSnapshot> {
  const absolute = await requireWordFile(path);
  const target = resolve(outPath);

  await mkdir(dirname(target), { recursive: true });
  const result = await runWordCommand('snapshot', { path: absolute, outPath: target }, options);
  const written = DocxPackage.open(await readFile(result.outPath));

  const parts: PartBlob[] = written.partNames.map((name) => ({
    name,
    contentType: written.contentType(name),
    bytes: written.bytes(name),
  }));

  const missing = new Set<string>();

  for (const part of [...result.missingRelationshipParts, ...auditRelationshipParts(parts)]) {
    missing.add(part.startsWith('/') ? part.slice(1) : part);
  }

  return { ...result, missingRelationshipParts: Array.from(missing).sort() };
}

export async function wordPublish(request: WordPublishRequest): Promise<WordPublishOutcome> {
  const docPath = await requireWordFile(request.docPath);
  await requireWordFile(request.patchedPath);

  const report = verifyPublish(
    loadModel(DocxPackage.open(request.inputBytes)),
    loadModel(DocxPackage.open(request.patchedBytes)),
    request.ops, request.profile, request.context, request.source,
  );

  if (report.status !== 'PASS') return { verified: false, report };

  const expectedHash = new Bun.CryptoHasher('sha256').update(request.inputBytes).digest('hex');

  const directory = await mkdtemp(join(tmpdir(), 'docxtool-publish-'));
  const patchedPath = join(directory, 'verified.docx');

  try {
    await writeFile(patchedPath, request.patchedBytes);

    const published = await publishDocument(docPath, patchedPath, 'replace', request.ifOpen, request.bridge, expectedHash);
    const plan = published.action === 'replaced' ? 'replace' : 'save-close-replace-reopen';

    return { verified: true, report, plan, published };
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}

/**
 * Applies ops to the live buffer of a document that is already open and saved in Word. Nothing is
 * saved: verification reads a snapshot of the buffer, and persisting is the explicit `word save`.
 * A mid-batch failure raises `WordPartialApplyError`; Word cannot roll back earlier operations.
 */
export async function wordApply(request: WordApplyRequest): Promise<WordApplyOutcome> {
  const path = await requireWordFile(request.path);
  const status = await wordStatus(path, request.bridge);

  if (!status.open) {
    throw new DocxError('WORD_FAILED', 'The document is not open in Word. Open it in Word first: word apply edits the live document and never saves implicitly.');
  }

  if (!status.saved) {
    throw new DocxError(
      'WORD_DOC_DIRTY',
      'The open document has unsaved changes. Run word save (or discard them) first so the verified baseline matches the file.',
    );
  }

  if (request.author !== undefined && status.userName !== request.author) {
    const current = status.userName.length === 0 ? '(unknown)' : status.userName;

    throw new DocxError(
      'WORD_FAILED',
      `Word is running as ${current}; docxtool never changes Word's user name or options. Set Word's user name to ${request.author} and retry.`,
    );
  }

  const plan = planComApply(request.model, request.ops, request.tracked);
  const params: ApplyParams = { path, operations: plan.operations, tracked: request.tracked };
  const applied = await runWordCommand('apply', params, request.bridge);
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-apply-'));

  try {
    const snapshotPath = join(directory, 'live-buffer.docx');

    await wordSnapshot(path, snapshotPath, request.bridge);

    const output = loadModel(DocxPackage.open(await readFile(snapshotPath)));
    const report = verifyWordApply(request.model, output, plan.applied, request.tracked, request.profile);

    return { applied, plan, report };
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}

/** Refreshes body and header/footer fields with Track Changes temporarily off. */
export async function wordFields(path: string, save: boolean, options?: WordBridgeOptions): Promise<WordFields> {
  const absolute = await requireWordFile(path);

  return runWordCommand('fields', { path: absolute, save }, options);
}

