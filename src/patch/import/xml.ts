import { DocxError } from '../../errors.ts';
import type { Op } from '../../plan/types.ts';
import { NS, applySplices, escapeAttr, type Splice, type XmlDocument, type XmlElement } from '../../xml/index.ts';

export const W_STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
export const R_STRICT = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
export const encoder = new TextEncoder();
export const decoder = new TextDecoder('utf-8', { fatal: true });

export function visitElements(root: XmlElement, visit: (element: XmlElement) => void): void {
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

export function isWord(element: XmlElement): boolean {
  return element.ns === NS.w || element.ns === W_STRICT;
}

export function wordAttribute(element: XmlElement, local: string): string | undefined {
  return element.attrs.find((attribute) => attribute.local === local && (attribute.ns === NS.w || attribute.ns === W_STRICT))?.value;
}

export function isRelationshipNamespace(namespace: string): boolean {
  return namespace === NS.r || namespace === R_STRICT;
}

export function operationName(op: Op): string {
  return op.id ?? op.op;
}

export type InsertAnchor =
  | { readonly loc: string; readonly before: false }
  | { readonly loc: string; readonly before: true };

export function operationAnchor(op: Extract<Op, { readonly op: 'copyBlocks' | 'copyRow' }>): InsertAnchor {
  if (op.after !== undefined && op.before !== undefined) {
    throw new DocxError('USAGE', `${operationName(op)} must specify only one of after or before`);
  }

  if (op.after !== undefined) return { loc: op.after, before: false };

  if (op.before !== undefined) return { loc: op.before, before: true };

  throw new DocxError('USAGE', `${operationName(op)} requires an after or before locator`);
}

export function raw(document: XmlDocument, start: number, end: number): string {
  return document.text(start, end);
}

function renderChildren(element: XmlElement, document: XmlDocument, hiddenBookmarkIds: ReadonlySet<string>): string {
  let result = '';

  for (const child of element.children) {
    result += child.kind === 'text' ? raw(document, child.start, child.end) : renderNormalized(child, document, hiddenBookmarkIds);
  }

  return result;
}

function commentOnlyRun(element: XmlElement): boolean {
  let hasReference = false;

  for (const child of element.children) {
    if (child.kind === 'text') {
      if (child.value.trim().length > 0) return false;
      continue;
    }

    if (!isWord(child)) return false;

    if (child.local === 'commentReference') hasReference = true;
    else if (child.local !== 'rPr') return false;
  }

  return hasReference;
}

export function renderNormalized(element: XmlElement, document: XmlDocument, hiddenBookmarkIds: ReadonlySet<string>): string {
  if (isWord(element)) {
    if (element.local === 'del' || element.local === 'moveFrom' || element.local.endsWith('Change')) return '';

    if (element.local === 'commentRangeStart' || element.local === 'commentRangeEnd' || element.local === 'commentReference') return '';

    if (element.local === 'bookmarkStart' && wordAttribute(element, 'name')?.startsWith('_') === true) return '';

    if (element.local === 'bookmarkEnd' && hiddenBookmarkIds.has(wordAttribute(element, 'id') ?? '')) return '';

    if (element.local === 'r' && commentOnlyRun(element)) return '';

    if (element.local === 'ins' || element.local === 'moveTo') return renderChildren(element, document, hiddenBookmarkIds);
  }

  if (element.openEnd === element.closeStart) return raw(document, element.start, element.end);

  return `${raw(document, element.start, element.openEnd)}${renderChildren(element, document, hiddenBookmarkIds)}${raw(document, element.closeStart, element.end)}`;
}

export function hiddenBookmarkIds(element: XmlElement): Set<string> {
  const ids = new Set<string>();
  visitElements(element, (child) => {
    if (!isWord(child) || child.local !== 'bookmarkStart' || wordAttribute(child, 'name')?.startsWith('_') !== true) return;
    const id = wordAttribute(child, 'id');

    if (id !== undefined) ids.add(id);
  });

  return ids;
}

function ancestorNamespaces(element: XmlElement): Map<string, string> {
  const ancestors: XmlElement[] = [];
  let current: XmlElement | undefined = element.parent;

  while (current !== undefined) {
    ancestors.push(current);
    current = current.parent;
  }

  const namespaces = new Map<string, string>();

  for (let index = ancestors.length - 1; index >= 0; index -= 1) {
    const ancestor = ancestors[index];

    if (ancestor === undefined) continue;

    for (const attribute of ancestor.attrs) {
      if (attribute.name !== 'xmlns' && !attribute.name.startsWith('xmlns:')) continue;
      const prefix = attribute.name === 'xmlns' ? '' : attribute.name.slice('xmlns:'.length);
      namespaces.set(prefix, attribute.value);
    }
  }

  for (const attribute of element.attrs) {
    if (attribute.name !== 'xmlns' && !attribute.name.startsWith('xmlns:')) continue;
    const prefix = attribute.name === 'xmlns' ? '' : attribute.name.slice('xmlns:'.length);
    namespaces.set(prefix, attribute.value);
  }

  return namespaces;
}

function addRootNamespaces(xml: string, root: XmlElement, namespaces: ReadonlyMap<string, string>, extraW14: boolean): string {
  const existing = new Set<string>();

  for (const attribute of root.attrs) {
    if (attribute.name === 'xmlns') existing.add('');
    else if (attribute.name.startsWith('xmlns:')) existing.add(attribute.name.slice('xmlns:'.length));
  }

  const additions: string[] = [];

  for (const [prefix, uri] of namespaces) {
    if (existing.has(prefix)) continue;
    additions.push(` xmlns${prefix.length === 0 ? '' : `:${prefix}`}="${escapeAttr(uri)}"`);
    existing.add(prefix);
  }

  if (extraW14 && !existing.has('w14')) additions.push(` xmlns:w14="${NS.w14}"`);

  if (!existing.has('w')) additions.push(` xmlns:w="${NS.w}"`);

  if (additions.length === 0) return xml;

  let quote = '';
  let close = 1;

  for (; close < xml.length; close += 1) {
    const character = xml[close];

    if (quote.length > 0) {
      if (character === quote) quote = '';
    } else if (character === '"' || character === "'") quote = character;
    else if (character === '>') break;
  }

  const insertion = xml[close - 1] === '/' ? close - 1 : close;

  return `${xml.slice(0, insertion)}${additions.join('')}${xml.slice(insertion)}`;
}

export function ensureFragmentNamespaces(element: XmlElement, fragment: string): string {
  return addRootNamespaces(fragment, element, ancestorNamespaces(element), false);
}


export function spliceXml(source: Uint8Array, splices: readonly Splice[]): string {
  const ordered = splices.slice().sort((left, right) => left.start - right.start || left.end - right.end);

  return decoder.decode(applySplices(source, ordered));
}
