import type { DocModel, Story, View } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import { diffBlocks } from './blocks.ts';
import type { HunkDraft } from './types.ts';
import { RevisionTracker } from './revision.ts';

interface StoryPair {
  readonly oldStory: Story | undefined;
  readonly newStory: Story | undefined;
}

function storyText(story: Story, view: View): string {
  const parts: string[] = [];

  for (const block of story.blocks) {
    if (block.kind === 'p') parts.push(block.text(view));
    else for (const row of block.rows) parts.push(row.text(view));
  }

  return parts.join('\n');
}

function storyHunk(story: Story, op: 'added' | 'removed', view: View): HunkDraft {
  const text = storyText(story, view);

  return {
    kind: 'paragraph',
    op,
    story: story.id,
    oldLoc: op === 'removed' ? story.id : undefined,
    newLoc: op === 'added' ? story.id : undefined,
    key: undefined,
    oldText: op === 'removed' ? text : undefined,
    newText: op === 'added' ? text : undefined,
    words: undefined,
    notes: ['whole story'],
  };
}

function rawRevisionCount(model: DocModel): number {
  return model.revisions.ins + model.revisions.del + model.revisions.moveFrom + model.revisions.moveTo + model.revisions.rPrChange + model.revisions.pPrChange + model.revisions.tblChange;
}

function pairStories(oldStory: Story | undefined, newStory: Story | undefined, profile: Profile, view: View, oldRawMarks: number, newRawMarks: number, hunks: HunkDraft[]): void {
  if (oldStory !== undefined && newStory !== undefined) {
    const tracker = new RevisionTracker();

    for (const hunk of diffBlocks(oldStory.blocks, newStory.blocks, profile, view, newStory.id, tracker)) hunks.push(hunk);

    const revision = tracker.hunk(newStory.id, oldRawMarks, newRawMarks);

    if (revision !== undefined) hunks.push(revision);
  } else if (oldStory !== undefined) hunks.push(storyHunk(oldStory, 'removed', view));
  else if (newStory !== undefined) hunks.push(storyHunk(newStory, 'added', view));
}

function oneStory(model: DocModel, kind: Story['kind']): Story | undefined {
  for (const story of model.stories) if (story.kind === kind) return story;

  return undefined;
}

function storiesById(model: DocModel, kind: 'footnote' | 'endnote'): Map<string, Story> {
  const result = new Map<string, Story>();

  for (const story of model.stories) if (story.kind === kind) result.set(story.id, story);

  return result;
}

function storiesByPart(model: DocModel, kind: 'header' | 'footer'): Map<string, Story> {
  const result = new Map<string, Story>();

  for (const story of model.stories) if (story.kind === kind) result.set(story.part, story);

  return result;
}

function referencedStoryPairs(oldModel: DocModel, newModel: DocModel, kind: 'header' | 'footer'): StoryPair[] {
  const oldByPart = storiesByPart(oldModel, kind);
  const newByPart = storiesByPart(newModel, kind);
  const oldUsed = new Set<Story>();
  const newUsed = new Set<Story>();
  const result: StoryPair[] = [];
  const sectionCount = Math.max(oldModel.sections.length, newModel.sections.length);

  for (let sectionIndex = 0; sectionIndex < sectionCount; sectionIndex += 1) {
    const oldSection = oldModel.sections[sectionIndex];
    const newSection = newModel.sections[sectionIndex];
    const oldRefs = kind === 'header' ? oldSection?.headers : oldSection?.footers;
    const newRefs = kind === 'header' ? newSection?.headers : newSection?.footers;
    const types = new Set<string>();

    if (oldRefs !== undefined) for (const type of oldRefs.keys()) types.add(type);

    if (newRefs !== undefined) for (const type of newRefs.keys()) types.add(type);
    const orderedTypes = [...types].sort();

    for (const type of orderedTypes) {
      const oldPart = oldRefs?.get(type);
      const newPart = newRefs?.get(type);
      const oldStory = oldPart === undefined ? undefined : oldByPart.get(oldPart);
      const newStory = newPart === undefined ? undefined : newByPart.get(newPart);

      if (oldStory !== undefined && oldUsed.has(oldStory)) continue;

      if (newStory !== undefined && newUsed.has(newStory)) continue;

      if (oldStory !== undefined || newStory !== undefined) result.push({ oldStory, newStory });

      if (oldStory !== undefined) oldUsed.add(oldStory);

      if (newStory !== undefined) newUsed.add(newStory);
    }
  }

  for (const oldStory of oldByPart.values()) if (!oldUsed.has(oldStory)) result.push({ oldStory, newStory: undefined });

  for (const newStory of newByPart.values()) if (!newUsed.has(newStory)) result.push({ oldStory: undefined, newStory });

  return result;
}

function keyedStoryPairs(oldModel: DocModel, newModel: DocModel, kind: 'footnote' | 'endnote'): StoryPair[] {
  const oldStories = storiesById(oldModel, kind);
  const newStories = storiesById(newModel, kind);
  const ids = new Set<string>();

  for (const id of oldStories.keys()) ids.add(id);

  for (const id of newStories.keys()) ids.add(id);

  const orderedIds = [...ids].sort((left, right) => {
    const leftNumber = Number(left);
    const rightNumber = Number(right);

    if (Number.isFinite(leftNumber) && Number.isFinite(rightNumber)) return leftNumber - rightNumber;

    return left.localeCompare(right);
  });

  const result: StoryPair[] = [];

  for (const id of orderedIds) result.push({ oldStory: oldStories.get(id), newStory: newStories.get(id) });

  return result;
}

function textboxes(model: DocModel): Story[] {
  const result: Story[] = [];

  for (const story of model.stories) if (story.kind === 'textbox') result.push(story);

  return result;
}

function orderedStoryPairs(oldModel: DocModel, newModel: DocModel): StoryPair[] {
  const result: StoryPair[] = [{ oldStory: oneStory(oldModel, 'body'), newStory: oneStory(newModel, 'body') }];

  for (const kind of ['header', 'footer'] as const) {
    for (const pair of referencedStoryPairs(oldModel, newModel, kind)) result.push(pair);
  }

  for (const kind of ['footnote', 'endnote'] as const) {
    for (const pair of keyedStoryPairs(oldModel, newModel, kind)) result.push(pair);
  }

  const oldTextboxes = textboxes(oldModel);
  const newTextboxes = textboxes(newModel);
  const count = Math.max(oldTextboxes.length, newTextboxes.length);

  for (let index = 0; index < count; index += 1) result.push({ oldStory: oldTextboxes[index], newStory: newTextboxes[index] });

  return result;
}

export function diffStories(oldModel: DocModel, newModel: DocModel, profile: Profile, view: View): HunkDraft[] {
  const hunks: HunkDraft[] = [];
  const oldRawMarks = rawRevisionCount(oldModel);
  const newRawMarks = rawRevisionCount(newModel);

  for (const pair of orderedStoryPairs(oldModel, newModel)) pairStories(pair.oldStory, pair.newStory, profile, view, oldRawMarks, newRawMarks, hunks);

  return hunks;
}
