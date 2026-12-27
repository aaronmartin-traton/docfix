import { DocxError } from '../../errors.ts';
import type { Block, DocModel } from '../../model/types.ts';
import type { Op } from '../../plan/types.ts';
import { NS, applySplices, type Splice, type XmlDocument, type XmlElement } from '../../xml/index.ts';
import { PatchSession } from '../session.ts';
import type { AppliedOp } from '../types.ts';

const decoder = new TextDecoder();

type RevisionOp = Extract<Op, { readonly op: 'acceptRevision' | 'rejectRevision' }>;

type RevisionKind = 'ins' | 'del' | 'moveFrom' | 'moveTo';

interface RevisionElement {
  readonly part: string;
  readonly document: XmlDocument;
  readonly element: XmlElement;
  readonly kind: RevisionKind;
}

function allElements(root: XmlElement): XmlElement[] {
  const result: XmlElement[] = [];
  const pending = [...root.children].reverse();

  while (pending.length > 0) {
    const node = pending.pop();

    if (node?.kind !== 'element') continue;
    result.push(node);

    for (let index = node.children.length - 1; index >= 0; index -= 1) {
      const child = node.children[index];

      if (child?.kind === 'element') pending.push(child);
    }
  }

  return result;
}

function ancestor(element: XmlElement, local: string): XmlElement | undefined {
  let current = element.parent;

  while (current !== undefined) {
    if (current.ns === NS.w && current.local === local) return current;
    current = current.parent;
  }

  return undefined;
}

function revisionElements(session: PatchSession, id: string): RevisionElement[] {
  const matches: RevisionElement[] = [];

  for (const part of session.pkg.partNames) {
    if (!part.toLowerCase().endsWith('.xml')) continue;
    const document = session.pkg.xml(part);

    for (const element of allElements(document.root)) {
      if (element.ns !== NS.w || element.attr(NS.w, 'id') !== id) continue;

      if (element.local !== 'ins' && element.local !== 'del' && element.local !== 'moveFrom' && element.local !== 'moveTo') continue;
      matches.push({ part, document, element, kind: element.local });
    }
  }

  return matches;
}

function raw(document: XmlDocument, start: number, end: number): string {
  return decoder.decode(document.source.subarray(start, end));
}

function isRowRevision(element: XmlElement): boolean {
  return element.parent?.ns === NS.w && element.parent.local === 'trPr';
}

function isParagraphMarkRevision(element: XmlElement): boolean {
  const runProperties = element.parent;

  return runProperties?.ns === NS.w && runProperties.local === 'rPr'
    && runProperties.parent?.ns === NS.w && runProperties.parent.local === 'pPr';
}

function retained(kind: RevisionKind, accept: boolean): boolean {
  if (accept) return kind === 'ins' || kind === 'moveTo';

  return kind === 'del' || kind === 'moveFrom';
}

function restoreDeletedText(document: XmlDocument, revision: XmlElement): string {
  const start = revision.openEnd;
  const end = revision.closeStart;
  const inner = document.source.slice(start, end);
  const changes: Splice[] = [];

  for (const element of allElements(revision)) {
    if (element.ns !== NS.w || element.local !== 'delText') continue;
    const localNameStart = element.start + 1 + (element.name.lastIndexOf(':') + 1);
    const localNameEnd = localNameStart + 'delText'.length;
    changes.push({ start: localNameStart - start, end: localNameEnd - start, insert: 't' });

    if (element.closeStart < element.end && raw(document, element.closeStart, element.closeStart + 2) === '</') {
      const closeNameStart = element.closeStart + 2 + (element.name.lastIndexOf(':') + 1);
      changes.push({ start: closeNameStart - start, end: closeNameStart - start + 'delText'.length, insert: 't' });
    }
  }

  return decoder.decode(applySplices(inner, changes));
}

function paragraphMarkMerge(document: XmlDocument, paragraph: XmlElement, mark: XmlElement): Splice[] {
  const parent = paragraph.parent;

  if (parent === undefined) return [];
  const siblings: XmlElement[] = [];

  for (const child of parent.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'p') siblings.push(child);
  }

  const currentIndex = siblings.indexOf(paragraph);
  const next = siblings[currentIndex + 1];
  const previous = siblings[currentIndex - 1];
  const destination = next === undefined ? previous : paragraph;
  const removed = next ?? paragraph;

  if (destination === undefined) return [];

  const sourceParagraph = next === undefined ? paragraph : next;
  let properties: XmlElement | undefined;

  for (const child of sourceParagraph.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'pPr') {
      properties = child;
      break;
    }
  }

  const contentStart = properties?.end ?? sourceParagraph.openEnd;
  const content = raw(document, contentStart, sourceParagraph.closeStart);

  const additions: Splice[] = [
    { start: destination.closeStart, end: destination.closeStart, insert: content },
    { start: removed.start, end: removed.end, insert: '' },
  ];

  if (next !== undefined) additions.push({ start: mark.start, end: mark.end, insert: '' });

  return additions;
}

function revisionSplices(revisions: readonly RevisionElement[], accept: boolean): Map<string, Splice[]> {
  const splicesByPart = new Map<string, Splice[]>();
  const selected = new Set(revisions.map((revision) => `${revision.part}:${revision.element.start}:${revision.element.end}`));

  for (const revision of revisions) {
    const { part, document, element, kind } = revision;
    let additions = splicesByPart.get(part);

    if (additions === undefined) {
      additions = [];
      splicesByPart.set(part, additions);
    }

    if (isRowRevision(element)) {
      if (retained(kind, accept)) additions.push({ start: element.start, end: element.end, insert: '' });
      else {
        const row = ancestor(element, 'tr');

        if (row === undefined) additions.push({ start: element.start, end: element.end, insert: '' });
        else additions.push({ start: row.start, end: row.end, insert: '' });
      }

      continue;
    }

    if (isParagraphMarkRevision(element)) {
      const merge = (kind === 'del' && accept) || (kind === 'ins' && !accept);

      if (merge) {
        const paragraph = ancestor(element, 'p');

        if (paragraph !== undefined) {
          for (const splice of paragraphMarkMerge(document, paragraph, element)) additions.push(splice);
        }
      } else additions.push({ start: element.start, end: element.end, insert: '' });
      continue;
    }

    if (retained(kind, accept)) {
      const content = kind === 'del' && !accept ? restoreDeletedText(document, element) : raw(document, element.openEnd, element.closeStart);
      additions.push({ start: element.start, end: element.end, insert: content });
    } else additions.push({ start: element.start, end: element.end, insert: '' });
  }

  for (const [part, additions] of splicesByPart) {
    const unique: Splice[] = [];
    const covered = new Set<string>();

    for (const revision of revisions) {
      if (revision.part !== part) continue;
      let parent = revision.element.parent;

      while (parent !== undefined) {
        if (selected.has(`${part}:${parent.start}:${parent.end}`)) {
          covered.add(`${revision.element.start}:${revision.element.end}`);
          break;
        }

        parent = parent.parent;
      }
    }

    const seen = new Set<string>();

    for (const splice of additions) {
      const key = `${splice.start}:${splice.end}`;

      if (covered.has(key) || seen.has(key)) continue;
      seen.add(key);
      unique.push(splice);
    }

    splicesByPart.set(part, unique);
  }

  return splicesByPart;
}

function addBlockLocs(blocks: readonly Block[], id: string, result: Set<string>): void {
  for (const block of blocks) {
    if (block.kind === 'p') {
      if (block.markRevision?.id === id || block.atoms.some((atom) => atom.revision?.id === id)) result.add(block.loc);
      continue;
    }

    for (const row of block.rows) {
      if (row.revision?.id === id) result.add(row.loc);

      for (const cell of row.cells) addBlockLocs(cell.blocks, id, result);
    }
  }
}

function touchedLocs(target: DocModel, id: string): string[] {
  const result = new Set<string>();

  for (const story of target.stories) addBlockLocs(story.blocks, id, result);

  return Array.from(result);
}

export function applyRevisionOp(
  session: PatchSession,
  op: RevisionOp,
  index: number,
  source: DocModel | undefined,
): AppliedOp {
  void source;
  const name = op.id ?? op.op;
  const revisions = revisionElements(session, op.revision);

  if (revisions.length === 0) throw new DocxError('ANCHOR_NOT_FOUND', `Revision ${op.revision} was not found`);
  const splices = revisionSplices(revisions, op.op === 'acceptRevision');

  for (const [part, additions] of splices) session.addSplices(part, additions, index, name);

  return { index, op, touched: touchedLocs(session.target, op.revision) };
}
