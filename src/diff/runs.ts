import { areAdjacentParagraphLocators, paragraphRangeLocator } from './locators.ts';
import type { HunkDraft } from './types.ts';

function location(hunk: HunkDraft): string | undefined {
  if (hunk.op === 'added') return hunk.newLoc;

  if (hunk.op === 'removed') return hunk.oldLoc;

  return undefined;
}

function text(hunk: HunkDraft): string | undefined {
  if (hunk.op === 'added') return hunk.newText;

  if (hunk.op === 'removed') return hunk.oldText;

  return undefined;
}

function isParagraphRunHunk(hunk: HunkDraft): boolean {
  return hunk.kind === 'paragraph' && (hunk.op === 'added' || hunk.op === 'removed');
}

function isBlank(textValue: string | undefined): boolean {
  return textValue === undefined || textValue.trim().length === 0;
}

function collapsedRun(hunks: readonly HunkDraft[]): HunkDraft {
  const first = hunks[0];
  const last = hunks[hunks.length - 1];

  if (first === undefined || last === undefined) throw new Error('A paragraph run must contain at least one hunk.');

  const contents: string[] = [];

  for (const hunk of hunks) contents.push(text(hunk) ?? '');

  const joined = contents.join('\n');
  const firstLocation = location(first);
  const lastLocation = location(last);
  const range = firstLocation === undefined || lastLocation === undefined ? firstLocation : paragraphRangeLocator(firstLocation, lastLocation);

  return {
    ...first,
    oldLoc: first.op === 'removed' ? range : undefined,
    newLoc: first.op === 'added' ? range : undefined,
    oldText: first.op === 'removed' ? joined : undefined,
    newText: first.op === 'added' ? joined : undefined,
    words: undefined,
    notes: [`${hunks.length} paragraphs`],
  };
}

/** Collapses contiguous paragraph insertions/deletions in the same story and container. */
export function collapseParagraphRuns(drafts: readonly HunkDraft[]): HunkDraft[] {
  const result: HunkDraft[] = [];
  let cursor = 0;

  while (cursor < drafts.length) {
    const first = drafts[cursor];

    if (first === undefined || !isParagraphRunHunk(first)) {
      if (first !== undefined) result.push(first);
      cursor += 1;
      continue;
    }

    const firstLocation = location(first);

    if (firstLocation === undefined) {
      result.push(first);
      cursor += 1;
      continue;
    }

    const run: HunkDraft[] = [first];
    let previousLocation = firstLocation;
    cursor += 1;

    while (cursor < drafts.length) {
      const next = drafts[cursor];

      if (next === undefined || !isParagraphRunHunk(next) || next.op !== first.op || next.story !== first.story) break;
      const nextLocation = location(next);

      if (nextLocation === undefined || !areAdjacentParagraphLocators(previousLocation, nextLocation)) break;
      run.push(next);
      previousLocation = nextLocation;
      cursor += 1;
    }

    let hasText = false;

    for (const hunk of run) if (!isBlank(text(hunk))) hasText = true;

    if (!hasText) continue;
    result.push(run.length === 1 ? first : collapsedRun(run));
  }

  return result;
}
