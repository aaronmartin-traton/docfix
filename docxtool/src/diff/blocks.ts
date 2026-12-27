import type { Block, Paragraph, Table, View } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import { alignSequences, type SequenceEdit } from './align.ts';
import { diffTable } from './tables.ts';
import type { HunkDraft } from './types.ts';
import { diffToc, tocDisplayText } from './toc.ts';
import { RevisionTracker, revisionMarkChanged } from './revision.ts';
import { wordDiff, wordTokens } from './words.ts';
import { rowsInView } from './row-view.ts';

interface BlockPair {
  readonly left: number;
  readonly right: number;
}

interface BlockSequence {
  readonly blocks: Block[];
  readonly tocs: ReadonlyMap<string, readonly Paragraph[]>;
}

interface TokenCounts {
  readonly counts: Map<string, number>;
  readonly total: number;
  readonly text: string;
}

type TocParagraph = Paragraph & { readonly fieldResult: 'TOC' };

function isTocParagraph(block: Block): block is TocParagraph {
  return block.kind === 'p' && block.fieldResult === 'TOC';
}

function visibleInView(block: Block, view: View): boolean {
  if (block.kind === 'tbl') return block.rows.length === 0 || rowsInView(block, view).length > 0;

  if (block.kind !== 'p') return true;

  if (view === 'original' && block.markRevision?.kind === 'ins' && block.text(view).length === 0) return false;

  if (view === 'accepted' && block.markRevision?.kind === 'del' && block.text(view).length === 0) return false;

  return true;
}

export function blocksInView(blocks: readonly Block[], view: View): Block[] {
  const visible: Block[] = [];

  for (const block of blocks) {
    if (visibleInView(block, view)) visible.push(block);
  }

  return visible;
}

function blockText(block: Block, view: View): string {
  if (block.kind === 'p') return block.text(view);
  const rows: string[] = [];

  for (const row of rowsInView(block, view)) rows.push(row.text(view));

  return rows.join('\n');
}

function comparableText(block: Block, tocs: ReadonlyMap<string, readonly Paragraph[]>, view: View): string {
  if (!isTocParagraph(block)) return blockText(block, view);

  return tocDisplayText(tocs.get(block.loc) ?? [block], view);
}

function collapseTocParagraphs(source: readonly Block[]): BlockSequence {
  const blocks: Block[] = [];
  const tocs = new Map<string, readonly Paragraph[]>();
  let cursor = 0;

  while (cursor < source.length) {
    const block = source[cursor];

    if (block === undefined) {
      cursor += 1;
      continue;
    }

    if (!isTocParagraph(block)) {
      blocks.push(block);
      cursor += 1;
      continue;
    }

    const paragraphs: Paragraph[] = [block];
    cursor += 1;

    while (cursor < source.length) {
      const next = source[cursor];

      if (next === undefined || !isTocParagraph(next)) break;
      paragraphs.push(next);
      cursor += 1;
    }

    blocks.push(block);
    tocs.set(block.loc, paragraphs);
  }

  return { blocks, tocs };
}

function tableKey(table: Table, profile: Profile, view: View): string {
  const rows = rowsInView(table, view);
  const header = rows[0]?.text(view) ?? '';
  const bucket = rows.length === 0 ? 0 : Math.floor(Math.log2(rows.length));

  return `table\u0000${profile.normalize(header)}\u0000${bucket}`;
}

function sharedParagraphIds(left: readonly Block[], right: readonly Block[]): Set<string> {
  const rightIds = new Set<string>();

  for (const block of right) if (block.kind === 'p' && block.paraId !== undefined) rightIds.add(block.paraId);
  const shared = new Set<string>();

  for (const block of left) {
    if (block.kind === 'p' && block.paraId !== undefined && rightIds.has(block.paraId)) shared.add(block.paraId);
  }

  return shared;
}

function keyFor(block: Block, profile: Profile, view: View, sharedIds: ReadonlySet<string>): string {
  if (block.kind === 'tbl') return tableKey(block, profile, view);

  if (isTocParagraph(block)) return 'paragraph\u0000TOC';

  if (block.paraId !== undefined && sharedIds.has(block.paraId)) return `paragraph-id\u0000${block.paraId}`;

  return `paragraph\u0000${profile.normalize(block.text(view))}`;
}

function tokenCounts(text: string): TokenCounts {
  const counts = new Map<string, number>();
  let total = 0;

  for (const token of wordTokens(text)) {
    if (/^\s+$/u.test(token)) continue;
    counts.set(token, (counts.get(token) ?? 0) + 1);
    total += 1;
  }

  return { counts, total, text };
}

function dice(left: TokenCounts, right: TokenCounts): number {
  if (left.total + right.total === 0) return left.text === right.text ? 1 : 0;

  let intersection = 0;

  for (const [token, count] of left.counts) intersection += Math.min(count, right.counts.get(token) ?? 0);

  return (2 * intersection) / (left.total + right.total);
}

function sameParagraphMarkKind(left: Block, right: Block): boolean {
  if (left.kind !== 'p' || right.kind !== 'p') return true;

  return left.markRevision?.kind === right.markRevision?.kind;
}

function pairSimilarBlocks(left: readonly Block[], right: readonly Block[], view: View, leftTocs: ReadonlyMap<string, readonly Paragraph[]>, rightTocs: ReadonlyMap<string, readonly Paragraph[]>): BlockPair[] {
  const leftLength = left.length;
  const rightLength = right.length;
  const pairs: BlockPair[] = [];

  if (leftLength === 0 || rightLength === 0) return pairs;

  if (leftLength > 200 || rightLength > 200) {
    const count = Math.min(leftLength, rightLength);

    for (let index = 0; index < count; index += 1) {
      const leftBlock = left[index];
      const rightBlock = right[index];

      if (leftBlock === undefined || rightBlock === undefined || isTocParagraph(leftBlock) !== isTocParagraph(rightBlock) || !sameParagraphMarkKind(leftBlock, rightBlock)) continue;

      if (dice(tokenCounts(comparableText(leftBlock, leftTocs, view)), tokenCounts(comparableText(rightBlock, rightTocs, view))) >= 0.5) pairs.push({ left: index, right: index });
    }

    return pairs;
  }

  const leftTokens: TokenCounts[] = [];
  const rightTokens: TokenCounts[] = [];

  for (const block of left) leftTokens.push(tokenCounts(comparableText(block, leftTocs, view)));

  for (const block of right) rightTokens.push(tokenCounts(comparableText(block, rightTocs, view)));

  const width = rightLength + 1;
  const scores = new Float64Array((leftLength + 1) * width);
  const actions = new Uint8Array(scores.length);

  for (let leftIndex = leftLength - 1; leftIndex >= 0; leftIndex -= 1) {
    for (let rightIndex = rightLength - 1; rightIndex >= 0; rightIndex -= 1) {
      const slot = leftIndex * width + rightIndex;
      const skipLeft = scores[(leftIndex + 1) * width + rightIndex] ?? 0;
      const skipRight = scores[slot + 1] ?? 0;
      const leftBlock = left[leftIndex];
      const rightBlock = right[rightIndex];
      const leftText = leftTokens[leftIndex];
      const rightText = rightTokens[rightIndex];
      const compatible = leftBlock !== undefined && rightBlock !== undefined && isTocParagraph(leftBlock) === isTocParagraph(rightBlock) && sameParagraphMarkKind(leftBlock, rightBlock);
      const similarity = compatible && leftText !== undefined && rightText !== undefined ? dice(leftText, rightText) : 0;
      const pair = similarity >= 0.5 ? similarity + (scores[(leftIndex + 1) * width + rightIndex + 1] ?? 0) : -1;

      if (pair >= skipLeft && pair >= skipRight) {
        scores[slot] = pair;
        actions[slot] = 1;
      } else if (skipLeft >= skipRight) {
        scores[slot] = skipLeft;
        actions[slot] = 2;
      } else {
        scores[slot] = skipRight;
        actions[slot] = 3;
      }
    }
  }

  let leftIndex = 0;
  let rightIndex = 0;

  while (leftIndex < leftLength && rightIndex < rightLength) {
    const action = actions[leftIndex * width + rightIndex];

    if (action === 1) {
      pairs.push({ left: leftIndex, right: rightIndex });
      leftIndex += 1;
      rightIndex += 1;
    } else if (action === 2) leftIndex += 1;
    else rightIndex += 1;
  }

  return pairs;
}

function sameText(profile: Profile, left: string, right: string): boolean {
  const leftText = profile.name === 'ae' ? left : left.replace(/\u00a0/g, '\u0000');
  const rightText = profile.name === 'ae' ? right : right.replace(/\u00a0/g, '\u0000');

  return profile.normalize(leftText) === profile.normalize(rightText);
}

function simpleHunk(kind: HunkDraft['kind'], op: HunkDraft['op'], story: string, oldLoc: string | undefined, newLoc: string | undefined, oldText: string | undefined, newText: string | undefined, words: HunkDraft['words'], notes: readonly string[] = [], key: string | undefined = undefined): HunkDraft {
  return { kind, op, story, oldLoc, newLoc, key, oldText, newText, words, notes };
}

function appendChange(hunks: HunkDraft[], oldBlock: Block, newBlock: Block, story: string, profile: Profile, view: View, oldTocs: ReadonlyMap<string, readonly Paragraph[]>, newTocs: ReadonlyMap<string, readonly Paragraph[]>, revisions: RevisionTracker): void {
  const oldIsToc = isTocParagraph(oldBlock);
  const newIsToc = isTocParagraph(newBlock);

  if (oldIsToc || newIsToc) {
    if (oldIsToc && newIsToc) {
      const hunk = diffToc(oldTocs.get(oldBlock.loc), newTocs.get(newBlock.loc), profile, view, story);

      if (hunk !== undefined) hunks.push(hunk);
    }

    return;
  }

  if (oldBlock.kind === 'tbl' && newBlock.kind === 'tbl') {
    for (const hunk of diffTable(oldBlock, newBlock, profile, view, story, revisions)) hunks.push(hunk);

    return;
  }

  const oldText = blockText(oldBlock, view);
  const newText = blockText(newBlock, view);
  const kind = oldBlock.kind === 'p' || newBlock.kind === 'p' ? 'paragraph' : 'table';

  if (sameText(profile, oldText, newText)) {
    if (oldText === newText && oldBlock.kind === 'p' && newBlock.kind === 'p' && revisionMarkChanged(oldBlock.markRevision, newBlock.markRevision)) revisions.recordParagraph();

    return;
  }

   hunks.push(simpleHunk(kind, 'changed', story, oldBlock.loc, newBlock.loc, oldText, newText, wordDiff(oldText, newText)));
}

function appendSingle(hunks: HunkDraft[], op: 'added' | 'removed', block: Block, story: string, profile: Profile, view: View, tocs: ReadonlyMap<string, readonly Paragraph[]>): void {
  if (isTocParagraph(block)) {
    const group = tocs.get(block.loc);

    const hunk = op === 'added'
      ? diffToc(undefined, group, profile, view, story)
      : diffToc(group, undefined, profile, view, story);

    if (hunk !== undefined) hunks.push(hunk);

    return;
  }

  const text = blockText(block, view);

  hunks.push(simpleHunk(block.kind === 'p' ? 'paragraph' : 'table', op, story, op === 'removed' ? block.loc : undefined, op === 'added' ? block.loc : undefined, op === 'removed' ? text : undefined, op === 'added' ? text : undefined, undefined));
}

function indices(edits: readonly SequenceEdit[], start: number, end: number, op: 'delete' | 'insert'): number[] {
  const result: number[] = [];

  for (let index = start; index < end; index += 1) {
    const edit = edits[index];

    if (edit?.op === op) {
      const value = op === 'delete' ? edit.leftIndex : edit.rightIndex;

      if (value !== undefined) result.push(value);
    }
  }

  return result;
}

function flushRegion(hunks: HunkDraft[], oldBlocks: readonly Block[], newBlocks: readonly Block[], oldIndices: readonly number[], newIndices: readonly number[], story: string, profile: Profile, view: View, oldTocs: ReadonlyMap<string, readonly Paragraph[]>, newTocs: ReadonlyMap<string, readonly Paragraph[]>, revisions: RevisionTracker): void {
  const removed: Block[] = [];
  const added: Block[] = [];

  for (const index of oldIndices) {
    const block = oldBlocks[index];

    if (block !== undefined) removed.push(block);
  }

  for (const index of newIndices) {
    const block = newBlocks[index];

    if (block !== undefined) added.push(block);
  }

  const pairs = pairSimilarBlocks(removed, added, view, oldTocs, newTocs);
  const usedOld = new Set<number>();
  const usedNew = new Set<number>();

  for (const pair of pairs) {
    const oldBlock = removed[pair.left];
    const newBlock = added[pair.right];

    if (oldBlock === undefined || newBlock === undefined) continue;

    usedOld.add(pair.left);
    usedNew.add(pair.right);
    appendChange(hunks, oldBlock, newBlock, story, profile, view, oldTocs, newTocs, revisions);
  }

  for (let index = 0; index < removed.length; index += 1) {
    const block = removed[index];

    if (!usedOld.has(index) && block !== undefined) appendSingle(hunks, 'removed', block, story, profile, view, oldTocs);
  }

  for (let index = 0; index < added.length; index += 1) {
    const block = added[index];

    if (!usedNew.has(index) && block !== undefined) appendSingle(hunks, 'added', block, story, profile, view, newTocs);
  }
}

export function diffBlocks(oldBlocks: readonly Block[], newBlocks: readonly Block[], profile: Profile, view: View, story: string, revisions = new RevisionTracker()): HunkDraft[] {
  const oldSequence = collapseTocParagraphs(blocksInView(oldBlocks, view));
  const newSequence = collapseTocParagraphs(blocksInView(newBlocks, view));
  const sharedIds = sharedParagraphIds(oldSequence.blocks, newSequence.blocks);
  const oldKeys: string[] = [];
  const newKeys: string[] = [];

  for (const block of oldSequence.blocks) oldKeys.push(keyFor(block, profile, view, sharedIds));

  for (const block of newSequence.blocks) newKeys.push(keyFor(block, profile, view, sharedIds));

  const edits = alignSequences(oldKeys, newKeys, (key) => key);
  const hunks: HunkDraft[] = [];
  let cursor = 0;

  while (cursor < edits.length) {
    const edit = edits[cursor];

    if (edit?.op === 'equal') {
      const oldBlock = edit.leftIndex === undefined ? undefined : oldSequence.blocks[edit.leftIndex];
      const newBlock = edit.rightIndex === undefined ? undefined : newSequence.blocks[edit.rightIndex];

      if (oldBlock !== undefined && newBlock !== undefined) appendChange(hunks, oldBlock, newBlock, story, profile, view, oldSequence.tocs, newSequence.tocs, revisions);

      cursor += 1;
      continue;
    }

    const start = cursor;

    while (cursor < edits.length && edits[cursor]?.op !== 'equal') cursor += 1;

    flushRegion(hunks, oldSequence.blocks, newSequence.blocks, indices(edits, start, cursor, 'delete'), indices(edits, start, cursor, 'insert'), story, profile, view, oldSequence.tocs, newSequence.tocs, revisions);
  }

  return hunks;
}
