import type { DocxPackage } from '../pkg/package.ts';
import type { Relationship } from '../pkg/opc.ts';
import type { DocModel } from './types.ts';
import { PartBuilder } from './blocks.ts';
import { finishComments, readCommentData } from './comments.ts';
import { loadMedia } from './media.ts';
import { loadMetadata } from './metadata.ts';
import { loadSections } from './sections.ts';
import { createModelState, modelStories } from './state.ts';
import { attr, child, elements, isWordElement } from './xml-util.ts';
import type { XmlElement } from '../xml/index.ts';

function storyPart(pkg: DocxPackage, source: string, suffix: string): Relationship[] {
  const result: Relationship[] = [];

  for (const relationship of pkg.relsOfType(source, suffix)) {
    if (relationship.part !== undefined) result.push(relationship);
  }

  return result;
}

function nameNumber(part: string, name: 'header' | 'footer', fallback: number): string {
  const filename = part.slice(part.lastIndexOf('/') + 1);
  const found = new RegExp(`${name}(\\d+)`, 'i').exec(filename)?.[1];

  return found === undefined ? String(fallback) : found;
}

function addRelatedStories(pkg: DocxPackage, state: ReturnType<typeof createModelState>, suffix: '/header' | '/footer', kind: 'header' | 'footer'): void {
  const relationships = storyPart(pkg, pkg.mainPart, suffix);
  const seen = new Set<string>();

  for (let index = 0; index < relationships.length; index += 1) {
    const relationship = relationships[index];

    if (relationship?.part === undefined || seen.has(relationship.part)) continue;
    seen.add(relationship.part);
    const number = nameNumber(relationship.part, kind, index + 1);
    const id = `${kind === 'header' ? 'hdr' : 'ftr'}${number}`;
    const builder = new PartBuilder(state, relationship.part, false);
    builder.buildStory(kind, id, pkg.xml(relationship.part).root, `${id}:`);
    builder.finish();
  }
}

function addNotes(pkg: DocxPackage, state: ReturnType<typeof createModelState>, suffix: '/footnotes' | '/endnotes', kind: 'footnote' | 'endnote'): void {
  const part = storyPart(pkg, pkg.mainPart, suffix)[0]?.part;

  if (part === undefined) return;

  const builder = new PartBuilder(state, part, false);
  const root = pkg.xml(part).root;
  let ordinal = 0;

  for (const note of elements(root)) {
    if (!isWordElement(note) || note.local !== kind) continue;
    const rawId = attr(note, 'id');
    const id = rawId === undefined ? String(ordinal) : rawId;
    ordinal += 1;

    const noteType = attr(note, 'type');

    if (noteType === 'separator' || noteType === 'continuationSeparator') {
      builder.countOnly(note);
      continue;
    }

    const prefix = `${kind === 'footnote' ? 'fn' : 'en'}${id}:`;
    builder.buildStory(kind, id, note, prefix);
  }

  builder.finish();
}

function mainBody(root: XmlElement): XmlElement {
  return child(root, 'body') ?? root;
}

export function loadModel(pkg: DocxPackage): DocModel {
  const commentData = readCommentData(pkg, pkg.mainPart);
  const state = createModelState(pkg, commentData.publicIds);
  const root = pkg.xml(pkg.mainPart).root;
  const body = mainBody(root);
  const bodyBuilder = new PartBuilder(state, pkg.mainPart, true);
  bodyBuilder.buildStory('body', 'body', body, '');
  bodyBuilder.finish();

  addRelatedStories(pkg, state, '/header', 'header');
  addRelatedStories(pkg, state, '/footer', 'footer');
  addNotes(pkg, state, '/footnotes', 'footnote');
  addNotes(pkg, state, '/endnotes', 'endnote');

  const stories = modelStories(state);

  const model: DocModel = {
    pkg,
    stories,
    comments: finishComments(commentData, state.commentRanges),
    fields: state.fields,
    sections: loadSections(pkg, pkg.mainPart, state.sectionElements),
    metadata: loadMetadata(pkg),
    media: loadMedia(pkg, state.mediaReferences),
    revisions: state.revisions.result(),
    block(loc) {
      return state.blockMap.get(loc);
    },
  };

  return model;
}
