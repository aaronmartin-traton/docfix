import { DocxError } from '../errors.ts';
import type { Atom, Paragraph } from '../model/types.ts';
import { NS, escapeAttr, escapeText, type Splice, type XmlDocument, type XmlElement } from '../xml/index.ts';
import { PatchSession } from './session.ts';

export interface PatchContext {
  readonly author: string;
  readonly initials: string;
  readonly date: string;
  readonly tracked: boolean;
}

export interface TextEdit {
  readonly start: number;
  readonly end: number;
  readonly text: string;
  readonly opIndex: number;
  readonly opName: string;
  readonly tracked: boolean;
}

interface PositionedAtom {
  readonly atom: Atom;
  readonly start: number;
  readonly end: number;
  readonly element: XmlElement;
}

interface TextPart {
  readonly kind: 'plain' | 'ins' | 'del';
  readonly text: string;
  readonly atom: PositionedAtom;
  readonly raw: string | undefined;
  readonly tracked: boolean;
}

interface RunPiece {
  readonly kind: 'plain' | 'revision';
  readonly content: string;
}

function walkElements(root: XmlElement, visit: (element: XmlElement) => void): void {
  const pending = [root];

  while (pending.length > 0) {
    const element = pending.pop();

    if (element === undefined) continue;
    visit(element);

    for (const child of element.children) {
      if (child.kind === 'element') pending.push(child);
    }
  }
}

function isAccepted(atom: Atom): boolean {
  return atom.inField !== 'instr' && atom.revision?.kind !== 'del' && atom.revision?.kind !== 'moveFrom';
}

function positionedAtoms(paragraph: Paragraph): PositionedAtom[] {
  const elements = new Map<string, XmlElement>();
  walkElements(paragraph.el, (element) => elements.set(`${element.start}:${element.end}`, element));
  const result: PositionedAtom[] = [];
  let offset = 0;

  for (const atom of paragraph.atoms) {
    if (!isAccepted(atom)) continue;
    const element = elements.get(`${atom.start}:${atom.end}`);

    if (element === undefined) throw new DocxError('ANCHOR_AMBIGUOUS', `Cannot map text atom source in ${paragraph.loc}`);
    result.push({ atom, start: offset, end: offset + atom.text.length, element });
    offset += atom.text.length;
  }

  return result;
}

function ownsInsertion(edit: TextEdit, atom: PositionedAtom, atoms: readonly PositionedAtom[], textLength: number): boolean {
  if (edit.start !== edit.end) return edit.start >= atom.start && edit.start < atom.end;

  if (edit.start < textLength) return edit.start >= atom.start && edit.start < atom.end;

  return edit.start === textLength && atoms[atoms.length - 1] === atom;
}

function editTouches(edit: TextEdit, atom: PositionedAtom, atoms: readonly PositionedAtom[], textLength: number): boolean {
  if (edit.start === edit.end) return ownsInsertion(edit, atom, atoms, textLength);

  return edit.start < atom.end && edit.end > atom.start;
}

function sourceBoundary(atoms: readonly PositionedAtom[], textLength: number, offset: number, paragraph: Paragraph): number {
  if (atoms.length === 0) return paragraph.el.closeStart;

  for (const positioned of atoms) {
    if (offset <= positioned.start || offset < positioned.end) return positioned.atom.start;
  }

  return offset >= textLength ? atoms[atoms.length - 1]?.atom.end ?? paragraph.el.closeStart : paragraph.el.closeStart;
}

function validateMarkers(paragraph: Paragraph, atoms: readonly PositionedAtom[], textLength: number, edits: readonly TextEdit[]): void {
  const markers: XmlElement[] = [];
  walkElements(paragraph.el, (element) => {
    if (element.ns !== NS.w) return;

    if (element.local === 'fldChar' || element.local === 'instrText' || element.local === 'fldSimple'
      || element.local === 'commentRangeStart' || element.local === 'commentRangeEnd' || element.local === 'commentReference') markers.push(element);
  });

  for (const edit of edits) {
    const low = sourceBoundary(atoms, textLength, edit.start, paragraph);
    const high = sourceBoundary(atoms, textLength, edit.end, paragraph);

    for (const marker of markers) {
      if (marker.start >= low && marker.end <= high && marker.start !== low && marker.end !== high) {
        const kind = marker.local.startsWith('comment') ? 'comment range marker' : 'field instruction or boundary';
        throw new DocxError('ANCHOR_AMBIGUOUS', `${edit.opName} in ${paragraph.loc} crosses a ${kind}`);
      }
    }
  }
}

function textMarkup(text: string, tag = 't'): string {
  const pieces: string[] = [];
  let cursor = 0;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];

    if (character !== '\t' && character !== '\n') continue;

    if (index > cursor) pieces.push(`<w:${tag} xml:space="preserve">${escapeText(text.slice(cursor, index))}</w:${tag}>`);
    pieces.push(character === '\t' ? '<w:tab/>' : '<w:br/>');
    cursor = index + 1;
  }

  if (cursor < text.length) pieces.push(`<w:${tag} xml:space="preserve">${escapeText(text.slice(cursor))}</w:${tag}>`);

  return pieces.join('');
}

function revisionOpen(kind: 'ins' | 'del', context: PatchContext, id: number): string {
  return `<w:${kind} w:id="${id}" w:author="${escapeAttr(context.author)}" w:date="${escapeAttr(context.date)}">`;
}

function runProperties(run: XmlElement, document: XmlDocument): string {
  for (const child of run.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'rPr') return document.text(child.start, child.end);
  }

  return '';
}

function appendPart(
  parts: TextPart[],
  kind: TextPart['kind'],
  text: string,
  atom: PositionedAtom,
  raw: string | undefined = undefined,
  tracked = false,
): void {
  if (text.length === 0 && raw === undefined) return;
  parts.push({ kind, text, atom, raw, tracked });
}

function splitAtom(
  positioned: PositionedAtom,
  edits: readonly TextEdit[],
  atoms: readonly PositionedAtom[],
  textLength: number,
  document: XmlDocument,
  inserted: Set<TextEdit>,
): TextPart[] {
  const result: TextPart[] = [];
  const { atom, start, element } = positioned;
  const textAtom = element.local === 't' || element.local === 'delText';

  if (!edits.some((edit) => editTouches(edit, positioned, atoms, textLength))) {
    appendPart(result, 'plain', atom.text, positioned, document.text(atom.start, atom.end));

    return result;
  }

  if (!textAtom) {
    for (const edit of edits) {
      if (!editTouches(edit, positioned, atoms, textLength)) continue;

      if (edit.start === edit.end) {
        const original = document.text(atom.start, atom.end);

        if (edit.start === start) {
          appendPart(result, 'ins', edit.text, positioned, undefined, edit.tracked);
          appendPart(result, 'plain', atom.text, positioned, original);
        } else {
          appendPart(result, 'plain', atom.text, positioned, original);
          appendPart(result, 'ins', edit.text, positioned, undefined, edit.tracked);
        }

        inserted.add(edit);
      } else {
        if (edit.tracked) appendPart(result, 'del', atom.text, positioned, document.text(atom.start, atom.end), true);

        if (ownsInsertion(edit, positioned, atoms, textLength) && !inserted.has(edit)) {
          appendPart(result, 'ins', edit.text, positioned, undefined, edit.tracked);
          inserted.add(edit);
        }
      }
    }

    return result;
  }

  let cursor = 0;

  for (const edit of edits) {
    if (!editTouches(edit, positioned, atoms, textLength)) continue;
    const localStart = Math.max(0, edit.start - start);
    const localEnd = edit.start === edit.end ? localStart : Math.min(atom.text.length, edit.end - start);

    if (localStart > cursor) appendPart(result, 'plain', atom.text.slice(cursor, localStart), positioned);

    if (edit.start === edit.end) {
      if (!inserted.has(edit)) {
        appendPart(result, 'ins', edit.text, positioned, undefined, edit.tracked);
        inserted.add(edit);
      }

      cursor = Math.max(cursor, localStart);
      continue;
    }

    if (edit.tracked) appendPart(result, 'del', atom.text.slice(localStart, localEnd), positioned, undefined, true);

    if (ownsInsertion(edit, positioned, atoms, textLength) && !inserted.has(edit)) {
      appendPart(result, 'ins', edit.text, positioned, undefined, edit.tracked);
      inserted.add(edit);
    }

    cursor = Math.max(cursor, localEnd);
  }

  if (cursor < atom.text.length) appendPart(result, 'plain', atom.text.slice(cursor), positioned);

  return result;
}

function piecesForAtom(
  parts: readonly TextPart[],
  sourceOpen: string,
  sourceClose: string,
  properties: string,
  context: PatchContext,
  session: PatchSession,
): RunPiece[] {
  const result: RunPiece[] = [];

  for (const part of parts) {
    if (part.kind === 'plain') {
      const markup = part.raw ?? textMarkup(part.text);

      if (markup.length > 0) result.push({ kind: 'plain', content: markup });
      continue;
    }

    if (part.kind === 'ins') {
      const markup = textMarkup(part.text);

      if (markup.length === 0) continue;
      const existing = part.atom.atom.revision;

      if (!part.tracked || existing?.kind === 'ins') result.push({ kind: 'plain', content: markup });
      else {
        const id = session.allocateAnnotationId();
        result.push({ kind: 'revision', content: `${revisionOpen('ins', context, id)}${sourceOpen}${properties}${markup}${sourceClose}</w:ins>` });
      }

      continue;
    }

    const existing = part.atom.atom.revision;

    if (!part.tracked || existing?.kind === 'ins') continue;
    const id = session.allocateAnnotationId();
    const markup = part.raw ?? textMarkup(part.text, 'delText');
    result.push({ kind: 'revision', content: `${revisionOpen('del', context, id)}${sourceOpen}${properties}${markup}${sourceClose}</w:del>` });
  }

  return result;
}

function renderRun(
  run: XmlElement,
  atoms: readonly PositionedAtom[],
  edits: readonly TextEdit[],
  allAtoms: readonly PositionedAtom[],
  textLength: number,
  document: XmlDocument,
  context: PatchContext,
  session: PatchSession,
): string {
  const sourceOpen = document.text(run.start, run.openEnd);
  const sourceClose = run.openEnd === run.closeStart ? '' : document.text(run.closeStart, run.end);
  const properties = runProperties(run, document);
  const byElement = new Map<string, PositionedAtom>();
  const inserted = new Set<TextEdit>();
  const pieces: RunPiece[] = [];

  for (const positioned of atoms) {
    if (positioned.element.parent !== run) throw new DocxError('ANCHOR_AMBIGUOUS', 'Cannot safely edit text nested in a non-run container');
    byElement.set(`${positioned.element.start}:${positioned.element.end}`, positioned);
  }

  for (const child of run.children) {
    if (child.kind !== 'element' || (child.ns === NS.w && child.local === 'rPr')) continue;
    const positioned = byElement.get(`${child.start}:${child.end}`);

    if (positioned === undefined) {
      const content = document.text(child.start, child.end);
      const previous = pieces[pieces.length - 1];

      if (previous?.kind === 'plain') pieces[pieces.length - 1] = { kind: 'plain', content: previous.content + content };
      else pieces.push({ kind: 'plain', content });
      continue;
    }

    const parts = splitAtom(positioned, edits, allAtoms, textLength, document, inserted);
    const next = piecesForAtom(parts, sourceOpen, sourceClose, properties, context, session);

    for (const piece of next) {
      if (piece.kind === 'plain') {
        const previous = pieces[pieces.length - 1];

        if (previous?.kind === 'plain') pieces[pieces.length - 1] = { kind: 'plain', content: previous.content + piece.content };
        else pieces.push(piece);
      } else pieces.push(piece);
    }
  }

  let result = '';

  for (const piece of pieces) {
    result += piece.kind === 'plain' ? `${sourceOpen}${properties}${piece.content}${sourceClose}` : piece.content;
  }

  return result;
}

function insertionMarkup(text: string, tracked: boolean, context: PatchContext, session: PatchSession): string {
  const markup = textMarkup(text);

  if (!tracked || markup.length === 0) return `<w:r>${markup}</w:r>`;
  const id = session.allocateAnnotationId();

  return `${revisionOpen('ins', context, id)}<w:r>${markup}</w:r></w:ins>`;
}

export function rewriteParagraph(paragraph: Paragraph, edits: readonly TextEdit[], context: PatchContext, session: PatchSession): Splice[] {
  const effective = edits.filter((edit) => edit.start !== edit.end || edit.text.length > 0);

  if (effective.length === 0) return [];
  session.requireWordNamespace(paragraph.part);
  const atoms = positionedAtoms(paragraph);
  const textLength = paragraph.text('accepted').length;

  for (const edit of effective) {
    if (edit.start < 0 || edit.end < edit.start || edit.end > textLength) {
      throw new DocxError('USAGE', `Invalid text edit range [${edit.start}, ${edit.end}) in ${paragraph.loc}`);
    }
  }

  validateMarkers(paragraph, atoms, textLength, effective);
  const groups = new Map<XmlElement, PositionedAtom[]>();

  for (const atom of atoms) {
    if (!effective.some((edit) => editTouches(edit, atom, atoms, textLength))) continue;
    let group = groups.get(atom.atom.run);

    if (group === undefined) {
      group = [];
      groups.set(atom.atom.run, group);
    }

    group.push(atom);
  }

  const document = session.pkg.xml(paragraph.part);
  const splices: Splice[] = [];

  for (const [run, runAtoms] of groups) {
    const replacement = renderRun(run, runAtoms, effective, atoms, textLength, document, context, session);
    splices.push({ start: run.start, end: run.end, insert: replacement });
  }

  for (const edit of effective) {
    if (edit.start !== edit.end || atoms.length > 0) continue;
    const markup = insertionMarkup(edit.text, edit.tracked, context, session);
    const element = paragraph.el;

    if (element.openEnd === element.closeStart) {
      const opening = document.text(element.start, element.openEnd).replace(/\/>$/u, '>');
      splices.push({ start: element.start, end: element.end, insert: `${opening}${markup}</${element.name}>` });
    } else splices.push({ start: element.closeStart, end: element.closeStart, insert: markup });
  }

  return splices;
}
