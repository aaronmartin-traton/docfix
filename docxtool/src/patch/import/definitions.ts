import type { DocModel } from '../../model/types.ts';
import type { XmlDocument, XmlElement, Splice } from '../../xml/index.ts';
import { NS, applySplices, escapeAttr, parseXml } from '../../xml/index.ts';
import { PatchSession } from '../session.ts';
import type { ImportState } from './state.ts';
import { W_STRICT, encoder, ensureFragmentNamespaces, isWord, raw, spliceXml, visitElements, wordAttribute } from './xml.ts';
import { relativePart, uniquePartName } from './relationships.ts';

const REL_STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const REL_NUMBERING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';
const CT_STYLES = 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
const CT_NUMBERING = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';

function relationshipPart(model: DocModel | undefined, type: string): string | undefined {
  if (model === undefined) return undefined;

  return model.pkg.rels(model.pkg.mainPart).find((relationship) => relationship.type.endsWith(`/${type}`))?.part;
}

function sourcePartMap(state: ImportState, source: DocModel, partType: 'styles' | 'numbering'): string | undefined {
  const cache = partType === 'styles' ? state.sourceStylesParts : state.sourceNumberingParts;
  const cached = cache.get(source);

  if (cached !== undefined || cache.has(source)) return cached;

  const part = relationshipPart(source, partType);
  cache.set(source, part);

  return part;
}

function ensureDefinitionPart(
  session: PatchSession,
  state: ImportState,
  kind: 'styles' | 'numbering',
  opIndex: number,
  opName: string,
): string {
  const previous = kind === 'styles' ? state.targetStylesPart : state.targetNumberingPart;

  if (previous !== undefined) return previous;

  const relType = kind === 'styles' ? REL_STYLES : REL_NUMBERING;
  const contentType = kind === 'styles' ? CT_STYLES : CT_NUMBERING;
  const existing = relationshipPart(session.target, kind);

  if (existing !== undefined) {
    if (kind === 'styles') state.targetStylesPart = existing;
    else state.targetNumberingPart = existing;

    return existing;
  }

  const mainDirectory = session.pkg.mainPart.slice(0, session.pkg.mainPart.lastIndexOf('/') + 1);
  let part = `${mainDirectory}${kind}.xml`;

  if (session.pkg.has(part) || state.createdParts.has(part.toLowerCase())) part = uniquePartName(part, session.target, state);
  else state.createdParts.add(part.toLowerCase());

  const root = kind === 'styles' ? `<w:styles xmlns:w="${NS.w}"></w:styles>` : `<w:numbering xmlns:w="${NS.w}"></w:numbering>`;

  session.addPart(part, encoder.encode(root));
  session.addRelationship(session.pkg.mainPart, relType, relativePart(session.pkg.mainPart, part), false, opIndex, opName);
  session.addOverride(part, contentType, opIndex, opName);

  if (kind === 'styles') {
    state.targetStylesPart = part;
    state.targetStylesIsNew = true;
  } else {
    state.targetNumberingPart = part;
    state.targetNumberingIsNew = true;
  }

  return part;
}

function stylePartForTarget(session: PatchSession, state: ImportState, opIndex: number, opName: string): string {
  const part = state.targetStylesPart ?? relationshipPart(session.target, 'styles');

  return part ?? ensureDefinitionPart(session, state, 'styles', opIndex, opName);
}

function numberingPartForTarget(session: PatchSession, state: ImportState, opIndex: number, opName: string): string {
  const part = state.targetNumberingPart ?? relationshipPart(session.target, 'numbering');

  return part ?? ensureDefinitionPart(session, state, 'numbering', opIndex, opName);
}


function loadStyleDefinitions(source: DocModel, state: ImportState): void {
  if (state.styleLoaded.has(source)) return;
  state.styleLoaded.add(source);
  const part = sourcePartMap(state, source, 'styles');

  if (part === undefined) return;

  const document = source.pkg.xml(part);
  visitElements(document.root, (element) => {
    if (element.ns !== NS.w && element.ns !== W_STRICT) return;

    if (element.local !== 'style') return;
    const id = wordAttribute(element, 'styleId');

    if (id !== undefined) state.styleDefinitions.set(id, element);
  });
}

function loadTargetStyles(session: PatchSession, state: ImportState, part: string): void {
  if (state.styleIds.size > 0 || state.targetStylesLoaded) return;
  state.targetStylesLoaded = true;
  const document = parseXml(session.partBytes(part));

  visitElements(document.root, (element) => {
    if (!isWord(element) || element.local !== 'style') return;
    const id = wordAttribute(element, 'styleId');

    if (id !== undefined) state.styleIds.add(id);
  });
}

function styleReferences(document: XmlDocument): Set<string> {
  const ids = new Set<string>();

  visitElements(document.root, (element) => {
    if (!isWord(element) || (element.local !== 'pStyle' && element.local !== 'rStyle' && element.local !== 'tblStyle')) return;
    const id = wordAttribute(element, 'val');

    if (id !== undefined) ids.add(id);
  });

  return ids;
}

function styleChain(state: ImportState, id: string, result: XmlElement[], visited: Set<string>): void {
  if (visited.has(id) || state.styleIds.has(id)) return;
  visited.add(id);
  const definition = state.styleDefinitions.get(id);

  if (definition === undefined) return;

  for (const child of definition.children) {
    if (child.kind !== 'element' || !isWord(child)) continue;

    if (child.local !== 'basedOn' && child.local !== 'link' && child.local !== 'next') continue;
    const reference = wordAttribute(child, 'val');

    if (reference !== undefined) styleChain(state, reference, result, visited);
  }

  result.push(definition);
}

export function importStyles(
  fragment: string,
  source: DocModel,
  session: PatchSession,
  state: ImportState,
  opIndex: number,
  opName: string,
): string {
  const sourcePart = sourcePartMap(state, source, 'styles');

  if (sourcePart === undefined) return fragment;
  const document = parseXml(encoder.encode(fragment));
  const references = styleReferences(document);

  if (references.size === 0) return fragment;
  loadStyleDefinitions(source, state);
  const part = stylePartForTarget(session, state, opIndex, opName);
  loadTargetStyles(session, state, part);
  const styleSourceDocument = source.pkg.xml(sourcePart);
  const definitions: XmlElement[] = [];
  const visited = new Set<string>();

  for (const id of references) styleChain(state, id, definitions, visited);

  if (definitions.length === 0) return fragment;
  const snippets: string[] = [];

  for (const definition of definitions) {
    const id = wordAttribute(definition, 'styleId');

    if (id === undefined || state.styleIds.has(id)) continue;
    snippets.push(ensureFragmentNamespaces(definition, raw(styleSourceDocument, definition.start, definition.end)));
    state.styleIds.add(id);
  }

  if (snippets.length === 0) return fragment;
  const insertion = snippets.join('');

  if (state.targetStylesIsNew) {
    const existing = session.partBytes(part);
    const stylesDocument = parseXml(existing);
    const updated = applySplices(existing, [{ start: stylesDocument.root.closeStart, end: stylesDocument.root.closeStart, insert: insertion }]);
    session.replacePart(part, updated);
  } else {
    const targetDocument = parseXml(session.partBytes(part));
    session.addSplices(part, [{ start: targetDocument.root.closeStart, end: targetDocument.root.closeStart, insert: insertion }], opIndex, opName);
  }

  return fragment;
}

export function childrenOf(element: XmlElement, local: string): XmlElement[] {
  const result: XmlElement[] = [];

  for (const child of element.children) {
    if (child.kind === 'element' && isWord(child) && child.local === local) result.push(child);
  }

  return result;
}

function canonical(element: XmlElement): string {
  const attributes = element.attrs
    .filter((attribute) => attribute.ns !== 'http://www.w3.org/2000/xmlns/'
      && !(isWord(element) && (attribute.ns === NS.w || attribute.ns === W_STRICT)
        && (attribute.local === 'nsid' || attribute.local === 'tmpl' || (element.local === 'abstractNum' && attribute.local === 'abstractNumId'))))
    .map((attribute) => `${attribute.ns}:${attribute.local}=${JSON.stringify(attribute.value)}`)
    .sort()
    .join('|');

  const children: string[] = [];

  for (const child of element.children) {
    if (child.kind === 'text') {
      if (child.value.trim().length > 0) children.push(`T${JSON.stringify(child.value)}`);
    } else if (isWord(child) && (child.local === 'nsid' || child.local === 'tmpl')) continue;
    else children.push(canonical(child));
  }

  return `E${element.ns}:${element.local}[${attributes}](${children.join('')})`;
}

export function setAttrSplice(element: XmlElement, namespace: string, local: string, value: string): Splice[] {
  const attr = element.attrs.find((candidate) => candidate.local === local
    && (candidate.ns === namespace || (namespace === NS.w && candidate.ns === W_STRICT)));

  if (attr === undefined) return [];

  return [{ start: attr.start, end: attr.end, insert: `${attr.name}="${escapeAttr(value)}"` }];
}

function numberingReferences(document: XmlDocument): Map<string, number> {
  const values = new Map<string, number>();

  visitElements(document.root, (element) => {
    if (!isWord(element) || element.local !== 'numId') return;
    const id = wordAttribute(element, 'val');

    if (id !== undefined) values.set(id, (values.get(id) ?? 0) + 1);
  });

  return values;
}

function loadTargetNumbering(session: PatchSession, state: ImportState, part: string): void {
  if (state.targetNumberingLoaded) return;
  state.targetNumberingLoaded = true;
  const document = parseXml(session.partBytes(part));

  for (const element of childrenOf(document.root, 'abstractNum')) {
    const id = wordAttribute(element, 'abstractNumId');

    if (id !== undefined) state.targetAbstracts.set(canonical(element), { id });
  }

  for (const element of childrenOf(document.root, 'num')) {
    const id = wordAttribute(element, 'numId');
    const abstract = wordAttribute(childrenOf(element, 'abstractNumId')[0] ?? element, 'val');

    if (id !== undefined && abstract !== undefined) state.targetNums.set(`${abstract}\u0000${id}`, id);
  }
}

function sourceNumberingElements(source: DocModel, state: ImportState, numId: string): { readonly document: XmlDocument; readonly num: XmlElement; readonly abstract: XmlElement } | undefined {
  const part = sourcePartMap(state, source, 'numbering');

  if (part === undefined) return undefined;
  const document = source.pkg.xml(part);
  let num: XmlElement | undefined;

  for (const candidate of childrenOf(document.root, 'num')) {
    if (wordAttribute(candidate, 'numId') === numId) num = candidate;
  }

  if (num === undefined) return undefined;
  const abstractId = wordAttribute(childrenOf(num, 'abstractNumId')[0] ?? num, 'val');

  if (abstractId === undefined) return undefined;
  let abstract: XmlElement | undefined;

  for (const candidate of childrenOf(document.root, 'abstractNum')) {
    if (wordAttribute(candidate, 'abstractNumId') === abstractId) abstract = candidate;
  }

  return abstract === undefined ? undefined : { document, num, abstract };
}

function appendDefinition(session: PatchSession, part: string, xml: string, isNew: boolean, opIndex: number, opName: string): void {
  const bytes = session.partBytes(part);
  const document = parseXml(bytes);

  if (isNew) session.replacePart(part, applySplices(bytes, [{ start: document.root.closeStart, end: document.root.closeStart, insert: xml }]));
  else session.addSplices(part, [{ start: document.root.closeStart, end: document.root.closeStart, insert: xml }], opIndex, opName);
}

export function importNumbering(
  fragment: string,
  source: DocModel,
  session: PatchSession,
  state: ImportState,
  opIndex: number,
  opName: string,
): string {
  const sourcePart = sourcePartMap(state, source, 'numbering');

  if (sourcePart === undefined) return fragment;
  const fragmentBytes = encoder.encode(fragment);
  const references = numberingReferences(parseXml(fragmentBytes));

  if (references.size === 0) return fragment;
  const part = numberingPartForTarget(session, state, opIndex, opName);
  loadTargetNumbering(session, state, part);
  const sourceDocument = source.pkg.xml(sourcePart);
  const replacements = new Map<string, string>();
  let addAbstracts = '';
  let addNums = '';
  const targetIsNew = state.targetNumberingIsNew;

  for (const numId of references.keys()) {
    const alreadyMapped = state.numberedIds.get(`${sourcePart}\u0000${numId}`);

    if (alreadyMapped !== undefined) {
      replacements.set(numId, alreadyMapped);
      continue;
    }

    const sourceDefinitions = sourceNumberingElements(source, state, numId);

    if (sourceDefinitions === undefined) continue;
    const sourceCanonical = canonical(sourceDefinitions.abstract);
    let abstract = state.targetAbstracts.get(sourceCanonical);

    if (abstract === undefined) {
      const abstractId = String(session.allocateAbstractNumId());
      const abstractCopy = ensureFragmentNamespaces(sourceDefinitions.abstract, raw(sourceDocument, sourceDefinitions.abstract.start, sourceDefinitions.abstract.end));
      const abstractDocument = parseXml(encoder.encode(abstractCopy));
      const abstractElement = abstractDocument.root;
      const updatedAbstract = spliceXml(abstractDocument.source, setAttrSplice(abstractElement, NS.w, 'abstractNumId', abstractId));
      abstract = { id: abstractId };
      state.targetAbstracts.set(sourceCanonical, abstract);
      addAbstracts += updatedAbstract;
    }

    let targetNumId: string | undefined;

    for (const [key, value] of state.targetNums) {
      if (key.startsWith(`${abstract.id}\u0000`)) {
        targetNumId = value;
        break;
      }
    }

    if (targetNumId === undefined) {
      targetNumId = String(session.allocateNumId());
      const numCopy = ensureFragmentNamespaces(sourceDefinitions.num, raw(sourceDocument, sourceDefinitions.num.start, sourceDefinitions.num.end));
      const numDocument = parseXml(encoder.encode(numCopy));

      const splices = [
        ...setAttrSplice(numDocument.root, NS.w, 'numId', targetNumId),
      ];

      const abstractIdElement = childrenOf(numDocument.root, 'abstractNumId')[0];

      if (abstractIdElement !== undefined) splices.push(...setAttrSplice(abstractIdElement, NS.w, 'val', abstract.id));
      const updatedNum = spliceXml(numDocument.source, splices);
      addNums += updatedNum;
      state.targetNums.set(`${abstract.id}\u0000${targetNumId}`, targetNumId);
    }

    state.numberedIds.set(`${sourcePart}\u0000${numId}`, targetNumId);
    replacements.set(numId, targetNumId);
  }

  if (addAbstracts.length > 0 || addNums.length > 0) appendDefinition(session, part, `${addAbstracts}${addNums}`, targetIsNew, opIndex, opName);

  if (replacements.size === 0) return fragment;

  const document = parseXml(fragmentBytes);
  const splices: Splice[] = [];

  visitElements(document.root, (element) => {
    if (!isWord(element) || element.local !== 'numId') return;
    const oldId = wordAttribute(element, 'val');
    const newId = oldId === undefined ? undefined : replacements.get(oldId);

    if (newId !== undefined) splices.push(...setAttrSplice(element, NS.w, 'val', newId));
  });

  return spliceXml(fragmentBytes, splices);
}

