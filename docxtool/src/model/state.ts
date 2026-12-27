import type { DocxPackage } from '../pkg/package.ts';
import type { XmlElement } from '../xml/index.ts';
import { CommentRanges } from './comments.ts';
import type { Block, Field, Story, StoryKind } from './types.ts';
import { RevisionCounter } from './revisions.ts';

export interface StoryDraft {
  readonly kind: StoryKind;
  readonly part: string;
  readonly id: string;
  readonly blocks: Block[];
}

export interface ModelState {
  readonly pkg: DocxPackage;
  readonly publicCommentIds: ReadonlyMap<string, string>;
  readonly storyDrafts: StoryDraft[];
  readonly fields: Field[];
  readonly blockMap: Map<string, Block>;
  readonly revisions: RevisionCounter;
  readonly mediaReferences: Map<string, Set<string>>;
  readonly sectionElements: XmlElement[];
  readonly commentRanges: Map<string, CommentRanges>;
  nextTextbox: number;
}

export function createModelState(pkg: DocxPackage, publicCommentIds: ReadonlyMap<string, string>): ModelState {
  return {
    pkg,
    publicCommentIds,
    storyDrafts: [],
    fields: [],
    blockMap: new Map(),
    revisions: new RevisionCounter(),
    mediaReferences: new Map(),
    sectionElements: [],
    commentRanges: new Map(),
    nextTextbox: 0,
  };
}

export function modelStories(state: ModelState): Story[] {
  const result: Story[] = [];

  for (const draft of state.storyDrafts) {
    result.push({ kind: draft.kind, part: draft.part, id: draft.id, blocks: draft.blocks });
  }

  return result;
}
