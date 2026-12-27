import { DocxError } from '../errors.ts';
import type { DocModel } from '../model/types.ts';
import type { Op } from '../plan/types.ts';
import { applyBlockOps } from './ops/blocks.ts';
import { applyCommentOp } from './ops/comments.ts';
import { applyCopyOps } from './ops/copy.ts';
import { applyRevisionOp } from './ops/revisions.ts';
import { applyTableOp } from './ops/tables.ts';
import { applyTextOps } from './ops/text.ts';
import { PatchSession } from './session.ts';
import type { PatchContext } from './text.ts';
import type { AppliedOp } from './types.ts';

export interface PatchResult {
  readonly bytes: Uint8Array;
  readonly applied: readonly AppliedOp[];
  readonly changedParts: readonly string[];
}

export type { AppliedOp } from './types.ts';

export type { PatchContext } from './text.ts';

export { PatchSession } from './session.ts';

function assertNever(_op: never): never {
  throw new DocxError('USAGE', 'Patch operation dispatch is incomplete');
}

function assertSupported(op: Op): void {
  switch (op.op) {
    case 'replaceText':
    case 'insertText':
    case 'deleteText':
    case 'insertParagraphs':
    case 'deleteBlocks':
    case 'copyBlocks':
    case 'insertRow':
    case 'copyRow':
    case 'deleteRow':
    case 'setCell':
    case 'addComment':
    case 'replyComment':
    case 'resolveComment':
    case 'reopenComment':
    case 'deleteComment':
    case 'acceptRevision':
    case 'rejectRevision':
      return;
    default:
      return assertNever(op);
  }
}

export function applyOps(target: DocModel, ops: readonly Op[], context: PatchContext, source: DocModel | undefined): PatchResult {
  for (const op of ops) assertSupported(op);

  const session = new PatchSession(target, ops);
  const appliedByIndex = new Map<number, AppliedOp>();

  for (const applied of applyTextOps(target, ops, context, session)) appliedByIndex.set(applied.index, applied);

  for (const applied of applyBlockOps(target, ops, context, session)) appliedByIndex.set(applied.index, applied);

  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];

    if (op === undefined || (op.op !== 'insertRow' && op.op !== 'deleteRow' && op.op !== 'setCell')) continue;
    appliedByIndex.set(index, applyTableOp(session, op, index, context, source, ops));
  }

  for (const applied of applyCopyOps(target, ops, context, session, source)) appliedByIndex.set(applied.index, applied);

  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];

    if (op === undefined) continue;

    if (op.op === 'addComment' || op.op === 'replyComment' || op.op === 'resolveComment'
      || op.op === 'reopenComment' || op.op === 'deleteComment') {
      appliedByIndex.set(index, applyCommentOp(session, op, index, source, context, ops));
    } else if (op.op === 'acceptRevision' || op.op === 'rejectRevision') {
      appliedByIndex.set(index, applyRevisionOp(session, op, index, source));
    }
  }

  const applied: AppliedOp[] = [];

  for (let index = 0; index < ops.length; index += 1) {
    const result = appliedByIndex.get(index);

    if (result !== undefined) applied.push(result);
  }

  const committed = session.commit();

  return { bytes: committed.bytes, applied, changedParts: committed.changedParts };
}
