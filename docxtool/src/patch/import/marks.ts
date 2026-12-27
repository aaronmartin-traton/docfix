import type { XmlDocument, XmlElement, Splice } from '../../xml/index.ts';
import { NS, escapeAttr, parseXml } from '../../xml/index.ts';
import type { PatchContext } from '../text.ts';
import { PatchSession } from '../session.ts';
import type { ImportState } from './state.ts';
import { encoder, isWord, raw, spliceXml, visitElements, wordAttribute } from './xml.ts';
import { childrenOf, setAttrSplice } from './definitions.ts';

export function bookmarkChanges(fragment: string, session: PatchSession, state: ImportState): string {
  const bytes = encoder.encode(fragment);
  const document = parseXml(bytes);
  const bookmarkIds = new Map<string, string>();
  const bookmarkNames = new Map<number, string>();
  const splices: Splice[] = [];

  visitElements(document.root, (element) => {
    if (!isWord(element)) return;

    if (element.local === 'bookmarkStart') {
      const oldId = wordAttribute(element, 'id');
      const oldName = wordAttribute(element, 'name');

      if (oldId !== undefined) bookmarkIds.set(oldId, String(session.allocateBookmarkId()));

      if (oldName !== undefined) {
        let name = oldName;
        let suffix = 1;

        while (state.bookmarkNames.has(name)) {
          const ending = `_copy${suffix}`;
          name = `${oldName.slice(0, 40 - ending.length)}${ending}`;
          suffix += 1;
        }

        state.bookmarkNames.add(name);
        bookmarkNames.set(element.start, name);
      }
    }
  });

  visitElements(document.root, (element) => {
    if (!isWord(element)) return;

    if (element.local === 'bookmarkStart' || element.local === 'bookmarkEnd') {
      const oldId = wordAttribute(element, 'id');
      const id = oldId === undefined ? undefined : bookmarkIds.get(oldId);

      if (id === undefined) {
        if (element.local === 'bookmarkEnd') splices.push({ start: element.start, end: element.end, insert: '' });
      } else splices.push(...setAttrSplice(element, NS.w, 'id', id));
    }

    if (element.local === 'bookmarkStart') {
      const newName = bookmarkNames.get(element.start);
      const oldName = wordAttribute(element, 'name');

      if (newName !== undefined && newName !== oldName) splices.push(...setAttrSplice(element, NS.w, 'name', newName));
    }
  });

  return splices.length === 0 ? fragment : spliceXml(bytes, splices);
}

export function addParaIds(fragment: string, session: PatchSession, enabled: boolean): string {
  if (!enabled) return fragment;
  const bytes = encoder.encode(fragment);
  const document = parseXml(bytes);
  const splices: Splice[] = [];

  visitElements(document.root, (element) => {
    if (!isWord(element) || element.local !== 'p') return;
    const paraId = session.allocateParaId();
    const textId = session.allocateTextId();
    const paraAttr = element.attrs.find((attribute) => attribute.ns === NS.w14 && attribute.local === 'paraId');
    const textAttr = element.attrs.find((attribute) => attribute.ns === NS.w14 && attribute.local === 'textId');

    if (paraAttr === undefined) splices.push({ start: element.openEnd - (element.openEnd === element.closeStart ? 2 : 1), end: element.openEnd - (element.openEnd === element.closeStart ? 2 : 1), insert: ` w14:paraId="${paraId}"` });
    else splices.push(...setAttrSplice(element, NS.w14, 'paraId', paraId));

    if (textAttr === undefined) splices.push({ start: element.openEnd - (element.openEnd === element.closeStart ? 2 : 1), end: element.openEnd - (element.openEnd === element.closeStart ? 2 : 1), insert: ` w14:textId="${textId}"` });
    else splices.push(...setAttrSplice(element, NS.w14, 'textId', textId));
  });

  return splices.length === 0 ? fragment : spliceXml(bytes, splices);
}

function revisionTag(id: number, context: PatchContext): string {
  return `<w:ins w:id="${id}" w:author="${escapeAttr(context.author)}" w:date="${escapeAttr(context.date)}"/>`;
}

function appendChild(document: XmlDocument, parent: XmlElement, insertion: string): Splice {
  if (parent.openEnd === parent.closeStart) {
    const opening = raw(document, parent.start, parent.openEnd).replace(/\/>$/u, '>');

    return { start: parent.start, end: parent.end, insert: `${opening}${insertion}</${parent.name}>` };
  }

  return { start: parent.closeStart, end: parent.closeStart, insert: insertion };
}

function insertFirstChild(document: XmlDocument, parent: XmlElement, insertion: string): Splice {
  if (parent.openEnd === parent.closeStart) return appendChild(document, parent, insertion);

  return { start: parent.openEnd, end: parent.openEnd, insert: insertion };
}

function trackedMarks(fragment: string, session: PatchSession, context: PatchContext): string {
  const bytes = encoder.encode(fragment);
  const document = parseXml(bytes);
  const splices: Splice[] = [];

  visitElements(document.root, (element) => {
    if (!isWord(element) || (element.local !== 'p' && element.local !== 'tr')) return;
    const mark = revisionTag(session.allocateAnnotationId(), context);

    if (element.local === 'p') {
      const pPr = childrenOf(element, 'pPr')[0];

      if (pPr === undefined) splices.push(insertFirstChild(document, element, `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`));
      else {
        const rPr = childrenOf(pPr, 'rPr')[0];
        splices.push(rPr === undefined ? appendChild(document, pPr, `<w:rPr>${mark}</w:rPr>`) : appendChild(document, rPr, mark));
      }
    } else {
      const trPr = childrenOf(element, 'trPr')[0];

      if (trPr === undefined) splices.push(insertFirstChild(document, element, `<w:trPr>${mark}</w:trPr>`));
      else splices.push(appendChild(document, trPr, mark));
    }
  });

  return splices.length === 0 ? fragment : spliceXml(bytes, splices);
}

function renderTracked(element: XmlElement, document: XmlDocument, session: PatchSession, context: PatchContext): string {
  const children: string[] = [];

  for (const child of element.children) {
    children.push(child.kind === 'text' ? raw(document, child.start, child.end) : renderTracked(child, document, session, context));
  }

  const open = raw(document, element.start, element.openEnd);
  const close = element.openEnd === element.closeStart ? '' : raw(document, element.closeStart, element.end);
  const rendered = `${open}${children.join('')}${close}`;

  if (isWord(element) && element.local === 'r') {
    const id = session.allocateAnnotationId();

    return `${revisionTag(id, context).replace(/\/>$/u, '>')}${rendered}</w:ins>`;
  }

  return rendered;
}

export function trackedImport(fragment: string, session: PatchSession, context: PatchContext): string {
  const marked = trackedMarks(fragment, session, context);
  const document = parseXml(encoder.encode(marked));

  return renderTracked(document.root, document, session, context);
}

