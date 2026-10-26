import { DocxError } from '../../errors.ts';
import { resolveLocator, type Resolved } from '../../model/resolve.ts';
import type { Block, DocModel } from '../../model/types.ts';
import type { Op } from '../../plan/types.ts';
import type { XmlElement } from '../../xml/index.ts';
import type { PatchContext } from '../text.ts';
import { PatchSession } from '../session.ts';
import type { AppliedOp } from '../types.ts';
import { createImportState, type ImportState } from '../import/state.ts';
import { transformedBlock } from '../import/pipeline.ts';
import { operationAnchor, operationName } from '../import/xml.ts';

interface CopyTargetAnchor {
  readonly part: string;
  readonly element: XmlElement;
}

function sourceBlocks(resolved: Resolved, op: Op): readonly Block[] {
  if (resolved.kind === 'paragraph') return [resolved.paragraph];

  if (resolved.kind === 'table') return [resolved.table];

  if (resolved.kind === 'range') return resolved.blocks;

  throw new DocxError('USAGE', `${operationName(op)} source must identify a paragraph, table, or block range`);
}

function targetAnchor(target: DocModel, loc: string, op: Op): CopyTargetAnchor {
  const resolved = resolveLocator(target, loc);
  const block = resolved.kind === 'paragraph' ? resolved.paragraph : resolved.kind === 'table' ? resolved.table : undefined;

  if (block === undefined || block.el.parent === undefined) {
    throw new DocxError('USAGE', `${operationName(op)} anchor must identify a paragraph or table`);
  }

  return { part: block.part, element: block.el };
}

function copyBlocks(
  target: DocModel,
  source: DocModel | undefined,
  op: Extract<Op, { readonly op: 'copyBlocks' }>,
  index: number,
  context: PatchContext,
  session: PatchSession,
  state: ImportState,
): AppliedOp {
  if (source === undefined) throw new DocxError('SOURCE_NOT_FOUND', `${operationName(op)} requires a source document.`);
  const sourceResolved = resolveLocator(source, op.from);
  const blocks = sourceBlocks(sourceResolved, op);

  if (blocks.length === 0) return { index, op, touched: [] };
  const anchor = operationAnchor(op);
  const destination = targetAnchor(target, anchor.loc, op);
  const sourcePart = blocks[0]?.part;

  if (sourcePart === undefined || blocks.some((block) => block.part !== sourcePart)) {
    throw new DocxError('USAGE', `${operationName(op)} source blocks must belong to one document part`);
  }

  session.requireWordNamespace(destination.part);

  const imported = blocks.map((block) => transformedBlock(
    block.el,
    source,
    sourcePart,
    destination.part,
    session,
    { ...context, tracked: op.tracked ?? context.tracked },
    op.tracked ?? context.tracked,
    state,
    index,
    operationName(op),
  )).join('');

  const position = anchor.before ? destination.element.start : destination.element.end;
  session.addSplices(destination.part, [{ start: position, end: position, insert: imported }], index, operationName(op));

  return { index, op, touched: [anchor.loc] };
}

function copyRow(
  target: DocModel,
  source: DocModel | undefined,
  op: Extract<Op, { readonly op: 'copyRow' }>,
  index: number,
  context: PatchContext,
  session: PatchSession,
  state: ImportState,
): AppliedOp {
  if (source === undefined) throw new DocxError('SOURCE_NOT_FOUND', `${operationName(op)} requires a source document.`);
  const sourceResolved = resolveLocator(source, op.from);

  if (sourceResolved.kind !== 'row') {
    throw new DocxError('USAGE', `${operationName(op)} source must identify a table row`);
  }

  const targetResolved = resolveLocator(target, op.table);

  if (targetResolved.kind !== 'table' || targetResolved.table.el.parent === undefined) {
    throw new DocxError('USAGE', `${operationName(op)} table must identify a table`);
  }

  const anchor = operationAnchor(op);
  const rowResolved = resolveLocator(target, anchor.loc);

  if (rowResolved.kind !== 'row' || rowResolved.table !== targetResolved.table) {
    throw new DocxError('USAGE', `${operationName(op)} row anchor must belong to the target table`);
  }

  const destinationPart = targetResolved.table.part;
  session.requireWordNamespace(destinationPart);

  const fragment = transformedBlock(
    sourceResolved.row.el,
    source,
    sourceResolved.table.part,
    destinationPart,
    session,
    { ...context, tracked: op.tracked ?? context.tracked },
    op.tracked ?? context.tracked,
    state,
    index,
    operationName(op),
  );

  const position = anchor.before ? rowResolved.row.el.start : rowResolved.row.el.end;
  session.addSplices(destinationPart, [{ start: position, end: position, insert: fragment }], index, operationName(op));

  return { index, op, touched: [op.table, anchor.loc] };
}

export function applyCopyOps(
  target: DocModel,
  ops: readonly Op[],
  context: PatchContext,
  session: PatchSession,
  source: DocModel | undefined,
): AppliedOp[] {
  const state = createImportState(target);
  const result: AppliedOp[] = [];

  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];

    if (op === undefined) continue;

    if (op.op === 'copyBlocks') result.push(copyBlocks(target, source, op, index, context, session, state));
    else if (op.op === 'copyRow') result.push(copyRow(target, source, op, index, context, session, state));
  }

  return result;
}
