import { DocxError } from '../../errors.ts';
import type { Cell, DocModel, Paragraph } from '../../model/types.ts';
import { resolveLocator, type Resolved } from '../../model/resolve.ts';
import { wordDiff } from '../../diff/words.ts';
import type { Op } from '../../plan/types.ts';
import { PatchSession } from '../session.ts';
import { rewriteParagraph, type PatchContext, type TextEdit } from '../text.ts';
import type { AppliedOp } from '../types.ts';

type TextOp = Extract<Op, { readonly op: 'replaceText' | 'insertText' | 'deleteText' }>;

interface ParagraphEdits {
  readonly paragraph: Paragraph;
  readonly edits: TextEdit[];
}

interface LocatedParagraph {
  readonly paragraph: Paragraph;
  readonly start: number;
  readonly end: number;
}

interface MappedParagraphEdit {
  readonly paragraph: Paragraph;
  readonly edit: TextEdit;
}

function operationName(op: Op): string {
  return op.id ?? op.op;
}

function findMatches(text: string, needle: string): number[] {
  const matches: number[] = [];
  let offset = 0;

  if (needle.length === 0) throw new DocxError('USAGE', 'Text anchors cannot be empty');

  while (offset <= text.length - needle.length) {
    const match = text.indexOf(needle, offset);

    if (match < 0) break;
    matches.push(match);
    offset = match + 1;
  }

  return matches;
}

function chooseMatch(matches: readonly number[], occurrence: number | undefined, op: TextOp): number {
  if (matches.length === 0) throw new DocxError('ANCHOR_NOT_FOUND', `${operationName(op)} anchor was not found in ${op.loc}`);

  if (occurrence === undefined && matches.length > 1) {
    throw new DocxError('ANCHOR_AMBIGUOUS', `${operationName(op)} anchor occurs ${matches.length} times in ${op.loc}; specify occurrence`);
  }

  const index = occurrence === undefined ? 0 : occurrence - 1;

  if (!Number.isInteger(index) || index < 0 || index >= matches.length) {
    throw new DocxError('ANCHOR_NOT_FOUND', `${operationName(op)} occurrence ${occurrence} was not found in ${op.loc}`);
  }

  return matches[index] ?? 0;
}

function wordEdits(before: string, after: string, opIndex: number, opName: string, tracked: boolean): TextEdit[] {
  const result: TextEdit[] = [];
  let offset = 0;
  let pendingStart: number | undefined;
  let pendingEnd = 0;
  let pendingText = '';

  const flush = (): void => {
    if (pendingStart === undefined) return;
    result.push({ start: pendingStart, end: pendingEnd, text: pendingText, opIndex, opName, tracked });
    pendingStart = undefined;
    pendingText = '';
  };

  for (const item of wordDiff(before, after)) {
    if (item.op === 'eq') {
      flush();
      offset += item.text.length;
      continue;
    }

    if (pendingStart === undefined) {
      pendingStart = offset;
      pendingEnd = offset;
    }

    if (item.op === 'del') {
      offset += item.text.length;
      pendingEnd = offset;
    } else pendingText += item.text;
  }

  flush();

  return result;
}

function selectEdits(text: string, op: TextOp, opIndex: number, tracked: boolean): TextEdit[] {
  const name = operationName(op);

  if (op.op === 'replaceText') {
    if (op.find === undefined) return wordEdits(text, op.text, opIndex, name, tracked);
    const start = chooseMatch(findMatches(text, op.find), op.occurrence, op);

    return [{ start, end: start + op.find.length, text: op.text, opIndex, opName: name, tracked }];
  }

  if (op.op === 'deleteText') {
    const start = chooseMatch(findMatches(text, op.find), op.occurrence, op);

    return [{ start, end: start + op.find.length, text: '', opIndex, opName: name, tracked }];
  }

  const hasAfter = op.after !== undefined;
  const hasBefore = op.before !== undefined;

  if (hasAfter && hasBefore) throw new DocxError('USAGE', `${name} must specify only one of after or before`);

  if (!hasAfter && !hasBefore) return [{ start: text.length, end: text.length, text: op.text, opIndex, opName: name, tracked }];

  const anchor = op.after ?? op.before ?? '';
  const start = chooseMatch(findMatches(text, anchor), op.occurrence, op);
  const offset = hasAfter ? start + anchor.length : start;

  return [{ start: offset, end: offset, text: op.text, opIndex, opName: name, tracked }];
}

function cellParagraphs(cell: Cell, loc: string): LocatedParagraph[] {
  const result: LocatedParagraph[] = [];
  let offset = 0;

  for (let index = 0; index < cell.blocks.length; index += 1) {
    const block = cell.blocks[index];

    if (block === undefined || block.kind !== 'p') {
      throw new DocxError('ANCHOR_AMBIGUOUS', `Text operations on ${loc} require paragraphs without nested tables`);
    }

    if (index > 0) offset += 1;
    const text = block.text('accepted');
    result.push({ paragraph: block, start: offset, end: offset + text.length });
    offset += text.length;
  }

  return result;
}

function paragraphsFor(resolved: Resolved, loc: string): LocatedParagraph[] {
  if (resolved.kind === 'paragraph') return [{ paragraph: resolved.paragraph, start: 0, end: resolved.paragraph.text('accepted').length }];

  if (resolved.kind !== 'cell') throw new DocxError('USAGE', `Text operation locator ${loc} must identify a paragraph or cell`);

  return cellParagraphs(resolved.cell, loc);
}

function mapEdit(located: readonly LocatedParagraph[], edit: TextEdit, loc: string): MappedParagraphEdit {
  for (const item of located) {
    const fits = edit.start >= item.start && edit.end <= item.end;

    if (!fits) continue;
    const mappedEdit: TextEdit = { ...edit, start: edit.start - item.start, end: edit.end - item.start };

    return { paragraph: item.paragraph, edit: mappedEdit };
  }

  throw new DocxError('ANCHOR_AMBIGUOUS', `Edit in ${loc} crosses paragraph boundaries`);
}

function editsOverlap(left: TextEdit, right: TextEdit): boolean {
  if (left.start === left.end && right.start === right.end) return left.start === right.start;

  if (left.start === left.end) return left.start >= right.start && left.start <= right.end;

  if (right.start === right.end) return right.start >= left.start && right.start <= left.end;

  return left.start < right.end && right.start < left.end;
}

function addTextOperation(
  target: DocModel,
  op: TextOp,
  opIndex: number,
  context: PatchContext,
  groups: Map<Paragraph, ParagraphEdits>,
  touched: Map<number, Set<string>>,
): void {
  const resolved = resolveLocator(target, op.loc);
  const paragraphs = paragraphsFor(resolved, op.loc);

  const fullText = resolved.kind === 'paragraph' ? resolved.paragraph.text('accepted')
    : resolved.kind === 'cell' ? resolved.cell.text('accepted')
      : '';

  const selected = selectEdits(fullText, op, opIndex, op.tracked ?? context.tracked);
  const touchedLocators = new Set<string>();

  for (const edit of selected) {
    const mapped = mapEdit(paragraphs, edit, op.loc);
    let group = groups.get(mapped.paragraph);

    if (group === undefined) {
      group = { paragraph: mapped.paragraph, edits: [] };
      groups.set(mapped.paragraph, group);
    }

    for (const prior of group.edits) {
      if (prior.opIndex !== opIndex && editsOverlap(mapped.edit, prior)) {
        throw new DocxError(
          'PATCH_CONFLICT',
          `Operations ${prior.opName} (op ${prior.opIndex + 1}) and ${mapped.edit.opName} (op ${opIndex + 1}) overlap in ${mapped.paragraph.loc}`,
        );
      }
    }

    group.edits.push(mapped.edit);
    touchedLocators.add(mapped.paragraph.loc);
  }

  if (touchedLocators.size === 0) {
    for (const item of paragraphs) touchedLocators.add(item.paragraph.loc);
  }

  touched.set(opIndex, touchedLocators);
}

export function applyTextOps(
  target: DocModel,
  ops: readonly Op[],
  context: PatchContext,
  session: PatchSession,
): AppliedOp[] {
  const groups = new Map<Paragraph, ParagraphEdits>();
  const touched = new Map<number, Set<string>>();

  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];

    if (op === undefined || (op.op !== 'replaceText' && op.op !== 'insertText' && op.op !== 'deleteText')) continue;
    addTextOperation(target, op, index, context, groups, touched);
  }

  for (const group of groups.values()) {
    group.edits.sort((left, right) => left.start - right.start || left.end - right.end || left.opIndex - right.opIndex);
    const splices = rewriteParagraph(group.paragraph, group.edits, context, session);
    const first = group.edits[0];

    if (first !== undefined) session.addSplices(group.paragraph.part, splices, first.opIndex, first.opName);
  }

  const applied: AppliedOp[] = [];

  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];

    if (op === undefined || (op.op !== 'replaceText' && op.op !== 'insertText' && op.op !== 'deleteText')) continue;
    applied.push({ index, op, touched: Array.from(touched.get(index) ?? []) });
  }

  return applied;
}
