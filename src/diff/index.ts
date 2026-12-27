import type { DocModel, View } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import { runGuard } from '../guard/index.ts';
import { diffComments } from './comments.ts';
import { diffFields } from './fields.ts';
import { diffMedia } from './media.ts';
import { diffMetadata } from './metadata.ts';
import { diffParts } from './parts.ts';
import { diffRequirements } from './requirements.ts';
import { diffSections } from './sections.ts';
import { diffStories } from './stories.ts';
import { summarize } from './summary.ts';
import { collapseParagraphRuns } from './runs.ts';
import type { DiffResult, Hunk, HunkDraft } from './types.ts';

export { summarize } from './summary.ts';

export { wordDiff } from './words.ts';

function pairMoves(hunks: readonly HunkDraft[]): HunkDraft[] {
  const additions = new Map<string, number[]>();

  for (let index = 0; index < hunks.length; index += 1) {
    const hunk = hunks[index];

    if (hunk === undefined || (hunk.kind !== 'paragraph' && hunk.kind !== 'table') || hunk.op !== 'added' || hunk.newText === undefined || hunk.newText.trim().length === 0 || hunk.notes.includes('whole story')) continue;
    let indices = additions.get(hunk.newText);

    if (indices === undefined) {
      indices = [];
      additions.set(hunk.newText, indices);
    }

    indices.push(index);
  }

  const consumed = new Set<number>();
  const moved = new Map<number, HunkDraft>();

  for (let oldIndex = 0; oldIndex < hunks.length; oldIndex += 1) {
    const oldHunk = hunks[oldIndex];

    if (oldHunk === undefined || (oldHunk.kind !== 'paragraph' && oldHunk.kind !== 'table') || oldHunk.op !== 'removed' || oldHunk.oldText === undefined || oldHunk.oldText.trim().length === 0 || oldHunk.notes.includes('whole story')) continue;
    const candidates = additions.get(oldHunk.oldText);

    if (candidates === undefined) continue;
    let newIndex: number | undefined;

    for (const candidate of candidates) {
      if (consumed.has(candidate)) continue;
      const newHunk = hunks[candidate];

      if (newHunk === undefined) continue;

      if (newHunk.newLoc !== oldHunk.oldLoc || newHunk.story !== oldHunk.story) {
        newIndex = candidate;
        break;
      }
    }

    if (newIndex === undefined) continue;
    const newHunk = hunks[newIndex];

    if (newHunk === undefined) continue;
    consumed.add(newIndex);
    moved.set(oldIndex, {
      kind: oldHunk.kind,
      op: 'moved',
      story: newHunk.story,
      oldLoc: oldHunk.oldLoc,
      newLoc: newHunk.newLoc,
      key: undefined,
      oldText: oldHunk.oldText,
      newText: newHunk.newText,
      words: undefined,
      notes: [],
    });
  }

  const result: HunkDraft[] = [];

  for (let index = 0; index < hunks.length; index += 1) {
    const replacement = moved.get(index);

    if (replacement !== undefined) result.push(replacement);
    else if (!consumed.has(index)) {
      const hunk = hunks[index];

      if (hunk !== undefined) result.push(hunk);
    }
  }

  return result;
}

function withIds(drafts: readonly HunkDraft[]): Hunk[] {
  const result: Hunk[] = [];

  for (let index = 0; index < drafts.length; index += 1) {
    const draft = drafts[index];

    if (draft !== undefined) result.push({ ...draft, id: `h${index + 1}` });
  }

  return result;
}

export function diffModels(a: DocModel, b: DocModel, profile: Profile, view: View, labelA: string, labelB: string): DiffResult {
  const storyHunks = collapseParagraphRuns(pairMoves(diffStories(a, b, profile, view)));
  const drafts: HunkDraft[] = [...storyHunks];
  const requirementDiff = diffRequirements(a, b, profile, view);

  drafts.push(...requirementDiff.hunks);

  for (const hunk of diffComments(a, b)) drafts.push(hunk);

  for (const hunk of diffFields(a, b)) drafts.push(hunk);

  for (const hunk of diffSections(a, b)) drafts.push(hunk);

  for (const hunk of diffMedia(a, b)) drafts.push(hunk);

  for (const hunk of diffMetadata(a, b)) drafts.push(hunk);

  for (const hunk of diffParts(a, b)) drafts.push(hunk);

  return {
    profile: profile.name,
    view,
    a: summarize(a, profile, view, labelA),
    b: summarize(b, profile, view, labelB),
    identityA: profile.identity(a),
    identityB: profile.identity(b),
    hunks: withIds(drafts),
    guard: [...runGuard(a, b, profile), ...requirementDiff.findings],
  };
}
