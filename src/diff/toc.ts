import type { Paragraph, View } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import { alignSequences } from './align.ts';
import { paragraphRangeLocator } from './locators.ts';
import type { HunkDraft, WordOp } from './types.ts';
import { wordDiff, wordTokens } from './words.ts';

interface TokenSummary {
  readonly counts: Map<string, number>;
  readonly total: number;
  readonly text: string;
}

interface TitlePair {
  readonly left: number;
  readonly right: number;
}

interface EntryDiff {
  changed: number;
  added: number;
  removed: number;
  readonly words: WordOp[];
}

function title(text: string): string {
  const tab = text.lastIndexOf('\t');

  return tab < 0 ? text : text.slice(0, tab).trimEnd();
}

function entries(paragraphs: readonly Paragraph[] | undefined, view: View): string[] {
  const result: string[] = [];

  if (paragraphs === undefined) return result;

  for (const paragraph of paragraphs) {
    const value = title(paragraph.text(view));

    if (value.trim().length > 0) result.push(value);
  }

  return result;
}

export function tocDisplayText(paragraphs: readonly Paragraph[], view: View): string {
  return entries(paragraphs, view).join('\n');
}

function tokenSummary(text: string): TokenSummary {
  const counts = new Map<string, number>();
  let total = 0;

  for (const token of wordTokens(text)) {
    if (/^\s+$/u.test(token)) continue;
    counts.set(token, (counts.get(token) ?? 0) + 1);
    total += 1;
  }

  return { counts, total, text };
}

function dice(left: TokenSummary, right: TokenSummary): number {
  if (left.total + right.total === 0) return left.text === right.text ? 1 : 0;

  let overlap = 0;

  for (const [token, count] of left.counts) overlap += Math.min(count, right.counts.get(token) ?? 0);

  return (2 * overlap) / (left.total + right.total);
}

function positionalPairs(oldIndices: readonly number[], newIndices: readonly number[]): TitlePair[] {
  const result: TitlePair[] = [];
  const length = Math.min(oldIndices.length, newIndices.length);

  for (let index = 0; index < length; index += 1) {
    const oldIndex = oldIndices[index];
    const newIndex = newIndices[index];

    if (oldIndex !== undefined && newIndex !== undefined) result.push({ left: oldIndex, right: newIndex });
  }

  return result;
}

function pairTitles(left: readonly string[], right: readonly string[], oldIndices: readonly number[], newIndices: readonly number[]): TitlePair[] {
  const result: TitlePair[] = [];

  if (oldIndices.length === 0 || newIndices.length === 0) return result;

  if (oldIndices.length === 1 && newIndices.length === 1) return [{ left: oldIndices[0] ?? 0, right: newIndices[0] ?? 0 }];

  if (oldIndices.length > 200 || newIndices.length > 200) return positionalPairs(oldIndices, newIndices);

  const width = newIndices.length + 1;
  const oldTokens: TokenSummary[] = [];
  const newTokens: TokenSummary[] = [];

  for (const index of oldIndices) oldTokens.push(tokenSummary(left[index] ?? ''));

  for (const index of newIndices) newTokens.push(tokenSummary(right[index] ?? ''));

  const scores = new Float64Array((oldIndices.length + 1) * width);
  const actions = new Uint8Array(scores.length);

  for (let oldPosition = oldIndices.length - 1; oldPosition >= 0; oldPosition -= 1) {
    for (let newPosition = newIndices.length - 1; newPosition >= 0; newPosition -= 1) {
      const slot = oldPosition * width + newPosition;
      const skipOld = scores[(oldPosition + 1) * width + newPosition] ?? 0;
      const skipNew = scores[slot + 1] ?? 0;
      const oldTitle = oldTokens[oldPosition];
      const newTitle = newTokens[newPosition];
      const similarity = oldTitle === undefined || newTitle === undefined ? 0 : dice(oldTitle, newTitle);
      const pair = similarity >= 0.5 ? similarity + (scores[(oldPosition + 1) * width + newPosition + 1] ?? 0) : -1;

      if (pair >= skipOld && pair >= skipNew) {
        scores[slot] = pair;
        actions[slot] = 1;
      } else if (skipOld >= skipNew) {
        scores[slot] = skipOld;
        actions[slot] = 2;
      } else {
        scores[slot] = skipNew;
        actions[slot] = 3;
      }
    }
  }

  let oldPosition = 0;
  let newPosition = 0;

  while (oldPosition < oldIndices.length && newPosition < newIndices.length) {
    const action = actions[oldPosition * width + newPosition];

    if (action === 1) {
      const leftIndex = oldIndices[oldPosition];
      const rightIndex = newIndices[newPosition];

      if (leftIndex !== undefined && rightIndex !== undefined) result.push({ left: leftIndex, right: rightIndex });
      oldPosition += 1;
      newPosition += 1;
    } else if (action === 2) oldPosition += 1;
    else newPosition += 1;
  }

  return result;
}

function appendWords(target: WordOp[], additions: readonly WordOp[]): void {
  for (const item of additions) {
    const previous = target[target.length - 1];

    if (previous?.op === item.op) target[target.length - 1] = { op: item.op, text: previous.text + item.text };
    else target.push(item);
  }
}

function collectEntryDiff(oldTitles: readonly string[], newTitles: readonly string[], profile: Profile): EntryDiff {
  const result: EntryDiff = { changed: 0, added: 0, removed: 0, words: [] };
  const oldKeys: string[] = [];
  const newKeys: string[] = [];

  for (const value of oldTitles) oldKeys.push(profile.normalize(value));

  for (const value of newTitles) newKeys.push(profile.normalize(value));

  const edits = alignSequences(oldKeys, newKeys, (key) => key);
  const oldMatched = new Set<number>();
  const newMatched = new Set<number>();
  let cursor = 0;

  while (cursor < edits.length) {
    const edit = edits[cursor];

    if (edit?.op === 'equal') {
      if (edit.leftIndex !== undefined) oldMatched.add(edit.leftIndex);

      if (edit.rightIndex !== undefined) newMatched.add(edit.rightIndex);
      cursor += 1;
      continue;
    }

    const start = cursor;

    while (cursor < edits.length && edits[cursor]?.op !== 'equal') cursor += 1;
    const oldIndices: number[] = [];
    const newIndices: number[] = [];

    for (let index = start; index < cursor; index += 1) {
      const change = edits[index];

      if (change?.op === 'delete' && change.leftIndex !== undefined) oldIndices.push(change.leftIndex);

      if (change?.op === 'insert' && change.rightIndex !== undefined) newIndices.push(change.rightIndex);
    }

    for (const pair of pairTitles(oldTitles, newTitles, oldIndices, newIndices)) {
      oldMatched.add(pair.left);
      newMatched.add(pair.right);
      result.changed += 1;
      const oldTitle = oldTitles[pair.left] ?? '';
      const newTitle = newTitles[pair.right] ?? '';

      if (result.words.length > 0) appendWords(result.words, [{ op: 'eq', text: '\n' }]);
      appendWords(result.words, wordDiff(oldTitle, newTitle));
    }
  }

  for (let index = 0; index < oldTitles.length; index += 1) if (!oldMatched.has(index)) result.removed += 1;

  for (let index = 0; index < newTitles.length; index += 1) if (!newMatched.has(index)) result.added += 1;

  return result;
}

function summaryNote(diff: EntryDiff): string {
  const parts: string[] = [];

  if (diff.changed > 0) parts.push(`${diff.changed} ${diff.changed === 1 ? 'entry' : 'entries'} changed`);

  if (diff.added > 0) parts.push(`${diff.added} added`);

  if (diff.removed > 0) parts.push(`${diff.removed} removed`);

  return parts.join(', ');
}

export function diffToc(oldParagraphs: readonly Paragraph[] | undefined, newParagraphs: readonly Paragraph[] | undefined, profile: Profile, view: View, story: string): HunkDraft | undefined {
  const oldTitles = entries(oldParagraphs, view);
  const newTitles = entries(newParagraphs, view);
  const entryDiff = collectEntryDiff(oldTitles, newTitles, profile);

  if (entryDiff.changed + entryDiff.added + entryDiff.removed === 0) return undefined;

  const oldFirst = oldParagraphs?.[0];
  const oldLast = oldParagraphs?.[oldParagraphs.length - 1];
  const newFirst = newParagraphs?.[0];
  const newLast = newParagraphs?.[newParagraphs.length - 1];
  const oldLoc = oldFirst === undefined || oldLast === undefined ? undefined : paragraphRangeLocator(oldFirst.loc, oldLast.loc);
  const newLoc = newFirst === undefined || newLast === undefined ? undefined : paragraphRangeLocator(newFirst.loc, newLast.loc);

  return {
    kind: 'paragraph',
    op: 'changed',
    story,
    oldLoc,
    newLoc,
    key: 'TOC',
    oldText: oldParagraphs === undefined ? undefined : oldTitles.join('\n'),
    newText: newParagraphs === undefined ? undefined : newTitles.join('\n'),
    words: entryDiff.changed === 0 ? undefined : entryDiff.words,
    notes: [summaryNote(entryDiff)],
  };
}
