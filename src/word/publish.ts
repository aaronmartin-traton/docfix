import { spawn } from 'bun';
import { randomUUID } from 'node:crypto';
import { readFile, rename, rm, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { DocxError } from '../errors.ts';
import type { GuardFinding } from '../diff/types.ts';
import type { DocModel } from '../model/types.ts';
import { applyOps } from '../patch/index.ts';
import type { PatchContext } from '../patch/index.ts';
import type { Op } from '../plan/types.ts';
import type { Profile } from '../profiles/types.ts';
import { newGuardFindings, verifyPatch } from '../verify/index.ts';
import type { VerifyReport, VerifyViolation, VerifyWarning } from '../verify/index.ts';
import { runWordCommand } from './bridge.ts';
import type { WordBridgeOptions } from './bridge.ts';
import type { WordPublish, WordStatus } from './types.ts';

/**
 * Whether any WINWORD process is running. A document cannot be open in Word without one, so
 * `word publish` uses this to skip an 8–10 s Word start for the common closed-file case.
 */
export async function isWordProcessRunning(): Promise<boolean> {
  const child = spawn(['tasklist', '/FI', 'IMAGENAME eq WINWORD.EXE', '/FO', 'CSV', '/NH'], {
    stdout: 'pipe',
    stderr: 'ignore',
  });

  const output = await new Response(child.stdout).text();

  const exitCode = await child.exited;

  if (exitCode !== 0) throw new DocxError('WORD_FAILED', 'Could not determine whether Word is running.');

  return output.includes('"WINWORD.EXE"');
}

export type PublishPlan = 'replace' | 'save-close-replace-reopen' | { readonly error: 'WORD_DOC_DIRTY' };

export interface PublishOutcome {
  readonly action: WordPublish['action'];
  readonly reopened: boolean;
  readonly savedWasDirty: boolean;
}

/**
 * Chooses how to put `patched` in place of the document Word has. A dirty buffer is refused
 * unless the caller explicitly allows saving it (`--if-open close`).
 */
export function planPublish(status: WordStatus, ifOpen: 'fail' | 'close' = 'fail'): PublishPlan {
  if (!status.open) return 'replace';

  if (!status.saved && ifOpen === 'fail') return { error: 'WORD_DOC_DIRTY' };

  return 'save-close-replace-reopen';
}

/** Writes the patched bytes to a temp file beside the target and renames it over the target. */
export async function replaceFileAtomically(docPath: string, patchedPath: string): Promise<void> {
  const target = resolve(docPath);
  const temporary = join(dirname(target), `.docxtool-replace-${randomUUID()}.tmp`);
  let bytes: Uint8Array;

  try {
    bytes = await readFile(resolve(patchedPath));
  } catch {
    throw new DocxError('SOURCE_NOT_FOUND', `Patched file not found: ${resolve(patchedPath)}.`);
  }

  try {
    await writeFile(temporary, bytes);
    await rename(temporary, target);
  } catch (error) {
    await rm(temporary, { force: true });
    const message = error instanceof Error ? error.message : String(error);

    throw new DocxError('WORD_FAILED', `Could not replace ${target}: ${message}`);
  }
}

/**
 * Replaces a closed file directly. An open document is handled by the Word bridge, which closes
 * it, replaces the bytes, and reopens it; a dirty buffer fails unless `ifOpen` is 'close'.
 */
export async function publishDocument(
  docPath: string,
  patchedPath: string,
  plan: PublishPlan,
  ifOpen: 'fail' | 'close' = 'fail',
  bridge?: WordBridgeOptions,
  expectedHash?: string,
): Promise<PublishOutcome> {
  if (plan === 'save-close-replace-reopen') {
    const result = await runWordCommand('publish', {
      path: resolve(docPath),
      patchedPath: resolve(patchedPath),
      ifOpen,
      expectedHash,
    }, bridge);

    return { action: result.action, reopened: result.reopened, savedWasDirty: result.savedWasDirty };
  }

  if (plan === 'replace') {
    await replaceFileAtomically(docPath, patchedPath);

    return { action: 'replaced', reopened: false, savedWasDirty: false };
  }

  throw new DocxError(plan.error, 'The document has unsaved changes; refusing to replace it.');
}

function guardViolation(finding: GuardFinding): VerifyViolation {
  return { check: 'guard', message: `${finding.code}: ${finding.message}` };
}

/**
 * Publish gate: with ops the patched file must be exactly the planned patch of the live file;
 * without ops it must parse and introduce no new identity, metadata, label, or custom-XML
 * guard findings. Field staleness is reported as a warning, as in `verify`.
 */
export function verifyPublish(
  input: DocModel,
  patched: DocModel,
  ops: readonly Op[] | undefined,
  profile: Profile,
  context: PatchContext,
): VerifyReport {
  if (ops !== undefined) {
    const expected = applyOps(input, ops, context, patched);

    return verifyPatch(input, patched, expected.applied, true, profile, expected.changedParts);
  }

  const violations: VerifyViolation[] = [];
  const warnings: VerifyWarning[] = [];

  for (const finding of newGuardFindings(input, patched, profile)) {
    if (finding.code === 'FIELD_STALE') {
      warnings.push({ check: 'guard', message: `${finding.code}: ${finding.message}` });
      continue;
    }

    violations.push(guardViolation(finding));
  }

  return { status: violations.length === 0 ? 'PASS' : 'FAIL', violations, warnings };
}
