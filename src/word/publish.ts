import { access } from 'node:fs/promises';
import { resolve } from 'node:path';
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

/** Publishes through the same guarded Windows file handoff whether Word is open or closed. */
export async function publishDocument(
  docPath: string,
  patchedPath: string,
  plan: PublishPlan,
  ifOpen: 'fail' | 'close' = 'fail',
  bridge?: WordBridgeOptions,
  expectedHash?: string,
): Promise<PublishOutcome> {
  if (plan !== 'replace' && plan !== 'save-close-replace-reopen') {
    throw new DocxError(plan.error, 'The document has unsaved changes; refusing to replace it.');
  }

  try {
    await access(resolve(patchedPath));
  } catch {
    throw new DocxError('SOURCE_NOT_FOUND', `Patched file not found: ${resolve(patchedPath)}.`);
  }

  const result = await runWordCommand('publish', {
    path: resolve(docPath),
    patchedPath: resolve(patchedPath),
    ifOpen,
    expectedHash,
  }, bridge);

  return { action: result.action, reopened: result.reopened, savedWasDirty: result.savedWasDirty };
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

/** Compatibility wrapper for callers that used the former closed-file replacement helper. */
export async function replaceFileAtomically(docPath: string, patchedPath: string, expectedHash?: string): Promise<void> {
  await publishDocument(docPath, patchedPath, 'replace', 'fail', undefined, expectedHash);
}
