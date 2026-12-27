import type { Block, Comment, DocModel } from '../model/types.ts';
import { wordDiff } from './words.ts';
import type { HunkDraft, WordOp } from './types.ts';

function commentIdsPart(model: DocModel): boolean {
  return model.pkg.relsOfType(model.pkg.mainPart, '/commentsIds').length > 0;
}

function addPair(
  a: readonly Comment[],
  b: readonly Comment[],
  pairs: Map<number, number>,
  usedB: Set<number>,
  keyA: (comment: Comment) => string | undefined,
  keyB: (comment: Comment) => string | undefined,
): void {
  const byKey = new Map<string, number[]>();

  for (let index = 0; index < b.length; index += 1) {
    if (usedB.has(index)) continue;

    const comment = b[index];
    const key = comment === undefined ? undefined : keyB(comment);

    if (key === undefined) continue;

    const indices = byKey.get(key);

    if (indices === undefined) byKey.set(key, [index]);
    else indices.push(index);
  }

  for (let index = 0; index < a.length; index += 1) {
    if (pairs.has(index)) continue;

    const comment = a[index];
    const key = comment === undefined ? undefined : keyA(comment);
    const indices = key === undefined ? undefined : byKey.get(key);
    const other = indices?.shift();

    if (other !== undefined) {
      pairs.set(index, other);
      usedB.add(other);
    }
  }
}

function tuple(comment: Comment, includeDate: boolean): string {
  return JSON.stringify(includeDate
    ? [comment.author, comment.date, comment.text]
    : [comment.author, comment.text]);
}

function matching(a: DocModel, b: DocModel): Map<number, number> {
  const pairs = new Map<number, number>();
  const usedB = new Set<number>();
  const durableIds = commentIdsPart(a) && commentIdsPart(b);

  if (durableIds) {
    addPair(a.comments, b.comments, pairs, usedB, (comment) => comment.id, (comment) => comment.id);
  } else {
    addPair(a.comments, b.comments, pairs, usedB, (comment) => comment.paraId, (comment) => comment.paraId);
    addPair(
      a.comments,
      b.comments,
      pairs,
      usedB,
      (comment) => comment.date === undefined ? undefined : tuple(comment, true),
      (comment) => comment.date === undefined ? undefined : tuple(comment, true),
    );
    addPair(a.comments, b.comments, pairs, usedB, (comment) => tuple(comment, false), (comment) => tuple(comment, false));
  }

  return pairs;
}

function containsLocation(blocks: readonly Block[], location: string): boolean {
  for (const block of blocks) {
    if (block.loc === location) return true;

    if (block.kind !== 'tbl') continue;

    for (const row of block.rows) {
      for (const cell of row.cells) if (containsLocation(cell.blocks, location)) return true;
    }
  }

  return false;
}

function anchorStory(model: DocModel, location: string | undefined): string | undefined {
  if (location === undefined) return undefined;

  return model.stories.find((story) => containsLocation(story.blocks, location))?.id;
}

function draft(
  op: HunkDraft['op'],
  story: string,
  key: string,
  oldLoc: string | undefined,
  newLoc: string | undefined,
  oldText: string | undefined,
  newText: string | undefined,
  notes: readonly string[],
  wordOps: readonly WordOp[] | undefined = undefined,
): HunkDraft {
  return { kind: 'comment', op, story, oldLoc, newLoc, key, oldText, newText, words: wordOps, notes };
}

function commentDrafts(oldComment: Comment, newComment: Comment, oldModel: DocModel, newModel: DocModel): HunkDraft[] {
  const result: HunkDraft[] = [];
  const key = newComment.id;
  const oldLoc = oldComment.anchorLoc;
  const newLoc = newComment.anchorLoc;

  const oldStory = anchorStory(oldModel, oldLoc);
  const newStory = anchorStory(newModel, newLoc);
  const story = newStory ?? oldStory ?? 'package';

  if (oldComment.text !== newComment.text) {
    result.push(draft('changed', story, key, oldLoc, newLoc, oldComment.text, newComment.text, ['comment text changed'], wordDiff(oldComment.text, newComment.text)));
  }

  if (oldComment.done !== newComment.done) {
    result.push(draft(
      'changed',
      story,
      key,
      oldLoc,
      newLoc,
      String(oldComment.done),
      String(newComment.done),
      [`done ${String(oldComment.done)}→${String(newComment.done)}`],
    ));
  }

  if (oldComment.parentId !== newComment.parentId) {
    result.push(draft(
      'changed',
      story,
      key,
      oldLoc,
      newLoc,
      oldComment.parentId,
      newComment.parentId,
      [`parent ${oldComment.parentId ?? '(none)'}→${newComment.parentId ?? '(none)'}`],
    ));
  }

  if (oldComment.anchorText !== newComment.anchorText) {
    result.push(draft('changed', story, key, oldLoc, newLoc, oldComment.anchorText, newComment.anchorText, ['anchor text changed']));
  }

  if (oldLoc !== newLoc) {
    result.push(draft('moved', newStory ?? oldStory ?? 'package', key, oldLoc, newLoc, oldComment.anchorText, newComment.anchorText, ['anchor moved']));
  }

  return result;
}

export function diffComments(a: DocModel, b: DocModel): HunkDraft[] {
  const pairs = matching(a, b);
  const usedB = new Set(pairs.values());
  const result: HunkDraft[] = [];

  for (let index = 0; index < a.comments.length; index += 1) {
    const oldComment = a.comments[index];

    if (oldComment === undefined) continue;

    const newIndex = pairs.get(index);

    if (newIndex === undefined) {
      result.push(draft('removed', anchorStory(a, oldComment.anchorLoc) ?? 'package', oldComment.id, oldComment.anchorLoc, undefined, oldComment.text, undefined, ['comment lost']));
      continue;
    }

    const newComment = b.comments[newIndex];

    if (newComment !== undefined) result.push(...commentDrafts(oldComment, newComment, a, b));
  }

  for (let index = 0; index < b.comments.length; index += 1) {
    if (usedB.has(index)) continue;

    const comment = b.comments[index];

    if (comment !== undefined) result.push(draft('added', anchorStory(b, comment.anchorLoc) ?? 'package', comment.id, undefined, comment.anchorLoc, undefined, comment.text, ['comment added']));
  }

  return result;
}
