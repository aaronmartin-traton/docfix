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
import { isWordProcessRunning, planPublish, publishDocument, replaceFileAtomically, verifyPublish } from './publish.ts';
import type { PublishOutcome, PublishPlan } from './publish.ts';
import type { PartBlob } from './flat-opc.ts';
import { auditRelationshipParts } from './flat-opc.ts';
import type { WordApply, WordFields, WordSave, WordSnapshot, WordStatus } from './types.ts';
import type { PatchContext } from '../patch/index.ts';
import type { VerifyReport } from '../verify/index.ts';

export { runWordCommand } from './bridge.ts';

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

export type { ComHints, ComOperation, WordApply, WordFields, WordPublish, WordSave, WordSnapshot, WordStatus } from './types.ts';

export interface WordPublishRequest {
  readonly docPath: string;
  readonly patchedPath: string;
  readonly inputBytes: Uint8Array;
  readonly patchedBytes: Uint8Array;
  readonly ops: readonly Op[] | undefined;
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
  readonly keepOpen: boolean;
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

/**
 * Saves the buffer of a document that is open in Word, refusing when the saved bytes would not
 * match the file the patch was planned against: replacing it would discard edits made after the
 * plan (typically ones the user typed since the snapshot).
 */
async function saveOpenDocument(path: string, ifOpen: 'fail' | 'close', bridge?: WordBridgeOptions): Promise<void> {
  if (ifOpen === 'fail') {
    throw new DocxError(
      'WORD_DOC_DIRTY',
      'The document has unsaved changes; refusing to replace it. Save it in Word, or pass --if-open close to save and retry.',
    );
  }

  const before = await readFile(path);
  const saved = await runWordCommand('save', { path }, bridge);

  if (!saved.wasDirty) return;

  const after = await readFile(path);

  if (Buffer.compare(before, after) !== 0) {
    throw new DocxError(
      'WORD_DOC_DIRTY',
      'The open document has changes the patched file does not contain; the save would be discarded by the replacement. Run `docxtool word snapshot`, plan and patch from that snapshot, then publish.',
    );
  }
}

export async function wordPublish(request: WordPublishRequest): Promise<WordPublishOutcome> {
  const docPath = await requireWordFile(request.docPath);
  await requireWordFile(request.patchedPath);

  const report = verifyPublish(
    loadModel(DocxPackage.open(request.inputBytes)),
    loadModel(DocxPackage.open(request.patchedBytes)),
    request.ops, request.profile, request.context,
  );

  if (report.status !== 'PASS') return { verified: false, report };

  const expectedHash = new Bun.CryptoHasher('sha256').update(request.inputBytes).digest('hex');

  const assertUnchanged = async (): Promise<void> => {
    if (Buffer.compare(await readFile(docPath), request.inputBytes) !== 0) {
      throw new DocxError('WORD_DOC_DIRTY', 'The document changed after verification; refusing to replace it.');
    }
  };

  const directory = await mkdtemp(join(tmpdir(), 'docxtool-publish-'));
  const patchedPath = join(directory, 'verified.docx');

  try {
    await writeFile(patchedPath, request.patchedBytes);

    const replaced: WordPublishOutcome = {
      verified: true,
      report,
      plan: 'replace',
      published: { action: 'replaced', reopened: false, savedWasDirty: false },
    };

    if (!(await isWordProcessRunning())) {
      await assertUnchanged();
      await replaceFileAtomically(docPath, patchedPath);

      return replaced;
    }

    const status = await wordStatus(docPath, request.bridge);

    if (!status.open) {
      await assertUnchanged();
      await replaceFileAtomically(docPath, patchedPath);

      return replaced;
    }

    if (!status.saved) await saveOpenDocument(docPath, request.ifOpen, request.bridge);
    await assertUnchanged();
    const plan = planPublish({ ...status, saved: true }, request.ifOpen);
    const published = await publishDocument(docPath, patchedPath, plan, request.ifOpen, request.bridge, expectedHash);

    return { verified: true, report, plan, published };
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}

export async function wordApply(request: WordApplyRequest): Promise<WordApplyOutcome> {
  const path = await requireWordFile(request.path);

  if (request.author !== undefined) {
    const status = await wordStatus(path, request.bridge);

    if (status.userName !== request.author) {
      const current = status.userName.length === 0 ? '(unknown)' : status.userName;

      throw new DocxError(
        'WORD_FAILED',
        `Word is running as ${current}; docxtool never changes Word's user name or options. Set Word's user name to ${request.author} and retry.`,
      );
    }
  }

  const plan = planComApply(request.model, request.ops, request.tracked);

  const params: ApplyParams = request.keepOpen
    ? { path, operations: plan.operations, tracked: request.tracked, save: true, keepOpen: true }
    : { path, operations: plan.operations, tracked: request.tracked, save: true };

  const applied = await runWordCommand('apply', params, request.bridge);
  const output = loadModel(DocxPackage.open(await readFile(path)));
  const report = verifyWordApply(request.model, output, plan.applied, request.tracked, request.profile);

  return { applied, plan, report };
}

/** Refreshes body and header/footer fields with Track Changes temporarily off. */
export async function wordFields(path: string, save: boolean, options?: WordBridgeOptions): Promise<WordFields> {
  const absolute = await requireWordFile(path);

  return runWordCommand('fields', { path: absolute, save }, options);
}

