import type { DocxPackage } from '../pkg/package.ts';
import { NS, descendants, type XmlElement } from '../xml/index.ts';
import type { Comment } from './types.ts';
import { attr, children, isWordElement, textContent } from './xml-util.ts';

const W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';

interface AnchorDraft {
  loc: string | undefined;
  referenceLoc: string | undefined;
  text: string;
}

export class CommentRanges {
  private readonly active: string[] = [];
  private readonly anchors = new Map<string, AnchorDraft>();

  constructor(private readonly publicIds: ReadonlyMap<string, string> = new Map<string, string>()) {}

  start(id: string, loc: string): void {
    this.active.push(id);
    const anchor = this.anchor(id);

    if (anchor.loc === undefined) anchor.loc = loc;
  }

  end(id: string): void {
    for (let index = this.active.length - 1; index >= 0; index -= 1) {
      if (this.active[index] === id) {
        this.active.splice(index, 1);

        return;
      }
    }
  }

  addText(value: string): readonly string[] {
    const publicIds: string[] = [];

    for (const id of this.active) {
      this.anchor(id).text += value;
      publicIds.push(this.publicIds.get(id) ?? id);
    }

    return publicIds;
  }

  reference(id: string, loc: string): void {
    const anchor = this.anchor(id);

    if (anchor.referenceLoc === undefined) anchor.referenceLoc = loc;
  }

  get(id: string): AnchorDraft | undefined {
    return this.anchors.get(id);
  }

  private anchor(id: string): AnchorDraft {
    let found = this.anchors.get(id);

    if (found === undefined) {
      found = { loc: undefined, referenceLoc: undefined, text: '' };
      this.anchors.set(id, found);
    }

    return found;
  }
}

interface CommentDetails {
  readonly author: string;
  readonly initials: string | undefined;
  readonly date: string | undefined;
  readonly text: string;
  readonly paraId: string | undefined;
  readonly parentId: string | undefined;
  readonly done: boolean;
}

interface CommentExtended {
  readonly parentId: string | undefined;
  readonly done: boolean;
}

interface ParsedComment {
  readonly id: string;
  readonly details: CommentDetails;
}

interface CommentDraft {
  readonly rawId: string;
  readonly id: string;
  readonly details: CommentDetails;
  readonly parentId: string | undefined;
}

export interface CommentData {
  readonly publicIds: ReadonlyMap<string, string>;
  readonly drafts: readonly CommentDraft[];
}

function relationPart(pkg: DocxPackage, source: string, suffix: string): string | undefined {
  return pkg.relsOfType(source, suffix)[0]?.part;
}

function commentBodyText(element: XmlElement): string {
  let result = '';

  const visit = (current: XmlElement): void => {
    if (!isWordElement(current)) return;

    if (current.local === 't' || current.local === 'delText') {
      result += textContent(current);

      return;
    }

    if (current.local === 'tab') {
      result += '\t';

      return;
    }

    if (current.local === 'br' || current.local === 'cr') {
      result += '\n';

      return;
    }

    for (const node of current.children) {
      if (node.kind === 'element' && isWordElement(node)) visit(node);
    }
  };

  visit(element);

  return result;
}

function readExtended(pkg: DocxPackage, part: string | undefined): Map<string, CommentExtended> {
  const result = new Map<string, CommentExtended>();

  if (part === undefined) return result;

  const root = pkg.xml(part).root;
  const pending: XmlElement[] = [root];

  while (pending.length > 0) {
    const current = pending.pop();

    if (current === undefined) continue;

    if (current.ns === NS.w15 && current.local === 'commentEx') {
      const paraId = attr(current, 'paraId', NS.w15);

      if (paraId !== undefined) {
        const parentParaId = attr(current, 'paraIdParent', NS.w15);
        const done = attr(current, 'done', NS.w15) === '1' || attr(current, 'done', NS.w15) === 'true';
        result.set(paraId, { parentId: parentParaId, done });
      }
    }

    for (let index = current.children.length - 1; index >= 0; index -= 1) {
      const node = current.children[index];

      if (node !== undefined && node.kind === 'element') pending.push(node);
    }
  }

  return result;
}

function readDurableIds(pkg: DocxPackage, part: string | undefined): Map<string, string> {
  const result = new Map<string, string>();

  if (part === undefined) return result;

  const pending: XmlElement[] = [pkg.xml(part).root];

  while (pending.length > 0) {
    const current = pending.pop();

    if (current === undefined) continue;

    if (current.ns === W16CID && current.local === 'commentId') {
      const paraId = attr(current, 'paraId', W16CID);
      const durableId = attr(current, 'durableId', W16CID);

      if (paraId !== undefined && durableId !== undefined) result.set(paraId, durableId);
    }

    for (let index = current.children.length - 1; index >= 0; index -= 1) {
      const node = current.children[index];

      if (node !== undefined && node.kind === 'element') pending.push(node);
    }
  }

  return result;
}

function commentParaId(element: XmlElement): string | undefined {
  let lastParaId: string | undefined;

  for (const paragraph of descendants(element, NS.w, 'p')) {
    const paraId = attr(paragraph, 'paraId', NS.w14);

    if (paraId !== undefined) lastParaId = paraId;
  }

  return lastParaId ?? attr(element, 'paraId', NS.w14);
}

function commentDetails(element: XmlElement, extended: ReadonlyMap<string, CommentExtended>, durable: ReadonlyMap<string, string>): ParsedComment {
  const rawValue = attr(element, 'id');
  const rawId = rawValue === undefined ? '' : rawValue;
  const paraId = commentParaId(element);
  const extra = paraId === undefined ? undefined : extended.get(paraId);
  const durableId = paraId === undefined ? undefined : durable.get(paraId);
  let publicId = rawId;

  if (durableId !== undefined) publicId = durableId;

  return {
    id: publicId,
    details: {
      author: attr(element, 'author') ?? '',
      initials: attr(element, 'initials'),
      date: attr(element, 'date'),
      text: commentBodyText(element),
      paraId,
      parentId: extra?.parentId,
      done: extra?.done ?? false,
    },
  };
}

export function readCommentData(pkg: DocxPackage, mainPart: string): CommentData {
  const commentsPart = relationPart(pkg, mainPart, '/comments');

  if (commentsPart === undefined) return { publicIds: new Map(), drafts: [] };

  const extended = readExtended(pkg, relationPart(pkg, mainPart, '/commentsExtended'));
  const durable = readDurableIds(pkg, relationPart(pkg, mainPart, '/commentsIds'));
  const drafts: CommentDraft[] = [];
  const publicIds = new Map<string, string>();

  for (const element of children(pkg.xml(commentsPart).root, 'comment')) {
    const parsed = commentDetails(element, extended, durable);
    const idValue = attr(element, 'id');
    const rawId = idValue === undefined ? '' : idValue;
    publicIds.set(rawId, parsed.id);
    drafts.push({
      rawId,
      id: parsed.id,
      details: parsed.details,
      parentId: extendedParentId(parsed.details.parentId, durable),
    });
  }

  return { publicIds, drafts };
}

export function finishComments(data: CommentData, ranges: ReadonlyMap<string, CommentRanges>): Comment[] {
  const comments: Comment[] = [];

  for (const draft of data.drafts) {
    const anchor = findAnchor(ranges, draft.rawId);
    comments.push({
      id: draft.id,
      author: draft.details.author,
      initials: draft.details.initials,
      date: draft.details.date,
      text: draft.details.text,
      paraId: draft.details.paraId,
      parentId: draft.parentId,
      done: draft.details.done,
      anchorLoc: anchor?.loc ?? anchor?.referenceLoc,
      anchorText: anchor?.text ?? '',
    });
  }

  return comments;
}

function findAnchor(ranges: ReadonlyMap<string, CommentRanges>, rawId: string): AnchorDraft | undefined {
  for (const tracker of ranges.values()) {
    const anchor = tracker.get(rawId);

    if (anchor !== undefined) return anchor;
  }

  return undefined;
}

function extendedParentId(parentParaId: string | undefined, durable: ReadonlyMap<string, string>): string | undefined {
  if (parentParaId === undefined) return undefined;
  const durableId = durable.get(parentParaId);

  return durableId === undefined ? parentParaId : durableId;
}
