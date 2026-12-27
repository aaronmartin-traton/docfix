import { DocxError } from '../../errors.ts';
import type { Block, Cell, Comment, Paragraph, DocModel } from '../../model/types.ts';
import { resolveLocator, type Resolved } from '../../model/resolve.ts';
import type { Op } from '../../plan/types.ts';
import { NS, descendants, escapeAttr, escapeText, type Splice, type XmlDocument, type XmlElement } from '../../xml/index.ts';
import type { PatchContext } from '../text.ts';
import { PatchSession } from '../session.ts';
import type { AppliedOp } from '../types.ts';

const W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const W16CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const COMMENTS_EXT_REL = 'http://schemas.microsoft.com/office/word/2012/wordml/commentsExtended';
const COMMENTS_IDS_REL = 'http://schemas.microsoft.com/office/word/2016/wordml/commentsIds';
const COMMENTS_CEX_REL = 'http://schemas.microsoft.com/office/word/2018/wordml/commentsExtensible';
const PEOPLE_REL = 'http://schemas.microsoft.com/office/word/2012/wordml/people';
const COMMENTS_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';
const COMMENTS_EXT_TYPE = 'application/vnd.ms-word.commentsExt+xml';
const COMMENTS_IDS_TYPE = 'application/vnd.ms-word.commentsIds+xml';
const COMMENTS_CEX_TYPE = 'application/vnd.ms-word.commentsExtensible+xml';
const PEOPLE_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml';
const encoder = new TextEncoder();
const decoder = new TextDecoder();

type CommentOp = Extract<Op, { readonly op: 'addComment' | 'replyComment' | 'resolveComment' | 'reopenComment' | 'deleteComment' }>;

interface CreatedParts {
  readonly names: Set<string>;
  readonly xml: Map<string, string>;
  readonly authors: Map<string, Set<string>>;
}

interface CommentEntry {
  readonly element: XmlElement;
  readonly rawId: string;
  readonly durableId: string | undefined;
  readonly paraId: string | undefined;
  readonly parentParaId: string | undefined;
}

interface TextPoint {
  readonly paragraph: Paragraph;
  readonly run: XmlElement;
  readonly leaf: XmlElement;
  readonly byte: number;
}

interface SpanPoints {
  readonly first: TextPoint;
  readonly last: TextPoint;
}

interface AnchorMarkers {
  readonly part: string;
  readonly splices: readonly Splice[];
  readonly firstLoc: string;
}

const generatedParts = new WeakMap<PatchSession, CreatedParts>();

function createdParts(session: PatchSession): CreatedParts {
  let created = generatedParts.get(session);

  if (created === undefined) {
    created = { names: new Set<string>(), xml: new Map<string, string>(), authors: new Map<string, Set<string>>() };
    generatedParts.set(session, created);
  }

  return created;
}

function directory(part: string): string {
  const separator = part.lastIndexOf('/');

  return separator < 0 ? '' : part.slice(0, separator + 1);
}

function relationPart(session: PatchSession, suffix: string): string | undefined {
  return session.pkg.relsOfType(session.pkg.mainPart, suffix)[0]?.part;
}

function ensurePart(
  session: PatchSession,
  fileName: string,
  relType: string,
  suffix: string,
  contentType: string,
  root: string,
): string {
  const existing = relationPart(session, suffix);

  if (existing !== undefined) return existing;

  const part = `${directory(session.pkg.mainPart)}${fileName}`;
  const state = createdParts(session);

  if (!state.names.has(suffix)) {
    session.addRelationship(session.pkg.mainPart, relType, fileName);
    session.addOverride(part, contentType);
    session.replacePart(part, encoder.encode(root));
    state.names.add(suffix);
    state.xml.set(part, root);
  }

  return part;
}

function addEntry(session: PatchSession, part: string, xml: string, index: number, name: string): void {
  const state = createdParts(session);
  const staged = state.xml.get(part);

  if (staged !== undefined) {
    const close = staged.lastIndexOf('</');

    if (close < 0) throw new DocxError('XML_SYNTAX', `Cannot find the root close tag in ${part}`);
    state.xml.set(part, `${staged.slice(0, close)}${xml}${staged.slice(close)}`);
  }

  session.insertXml(part, xml, index, name);
}

function rootForCommentParts(): string {
  return `<w:comments xmlns:w="${NS.w}" xmlns:w14="${NS.w14}"></w:comments>`;
}

function rootForExtended(): string {
  return `<w15:commentsEx xmlns:w15="${NS.w15}"></w15:commentsEx>`;
}

function rootForIds(): string {
  return `<w16cid:commentsIds xmlns:w16cid="${W16CID}"></w16cid:commentsIds>`;
}

function rootForExtensible(): string {
  return `<w16cex:commentsExtensible xmlns:w16cex="${W16CEX}"></w16cex:commentsExtensible>`;
}

function rootForPeople(): string {
  return `<w15:people xmlns:w15="${NS.w15}"></w15:people>`;
}

function commentPart(session: PatchSession): string {
  return ensurePart(session, 'comments.xml', `${REL_BASE}comments`, '/comments', COMMENTS_TYPE, rootForCommentParts());
}


function extendedPart(session: PatchSession): string {
  return ensurePart(session, 'commentsExtended.xml', COMMENTS_EXT_REL, '/commentsExtended', COMMENTS_EXT_TYPE, rootForExtended());
}

function idsPart(session: PatchSession): string {
  return ensurePart(session, 'commentsIds.xml', COMMENTS_IDS_REL, '/commentsIds', COMMENTS_IDS_TYPE, rootForIds());
}

function extensiblePart(session: PatchSession): string {
  return ensurePart(session, 'commentsExtensible.xml', COMMENTS_CEX_REL, '/commentsExtensible', COMMENTS_CEX_TYPE, rootForExtensible());
}

function peoplePart(session: PatchSession): string {
  return ensurePart(session, 'people.xml', PEOPLE_REL, '/people', PEOPLE_TYPE, rootForPeople());
}

function attr(element: XmlElement, local: string, ns: string = NS.w): string | undefined {
  return element.attr(ns, local);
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

function commentParaId(element: XmlElement): string | undefined {
  let lastParaId: string | undefined;

  for (const paragraph of allElements(element)) {
    if (paragraph.ns !== NS.w || paragraph.local !== 'p') continue;
    const paraId = attr(paragraph, 'paraId', NS.w14);

    if (paraId !== undefined) lastParaId = paraId;
  }

  return lastParaId ?? attr(element, 'paraId', NS.w14);
}

function commentsEntries(session: PatchSession): CommentEntry[] {
  const part = relationPart(session, '/comments');

  if (part === undefined) return [];

  const idsPartName = relationPart(session, '/commentsIds');
  const durableByParaId = new Map<string, string>();

  if (idsPartName !== undefined) {
    for (const element of allElements(session.pkg.xml(idsPartName).root)) {
      if (element.ns !== W16CID || element.local !== 'commentId') continue;
      const paraId = attr(element, 'paraId', W16CID);
      const durableId = attr(element, 'durableId', W16CID);

      if (paraId !== undefined && durableId !== undefined) durableByParaId.set(paraId, durableId);
    }
  }

  const extendedPartName = relationPart(session, '/commentsExtended');
  const parentByParaId = new Map<string, string>();

  if (extendedPartName !== undefined) {
    for (const element of allElements(session.pkg.xml(extendedPartName).root)) {
      if (element.ns !== NS.w15 || element.local !== 'commentEx') continue;
      const paraId = attr(element, 'paraId', NS.w15);
      const parentParaId = attr(element, 'paraIdParent', NS.w15);

      if (paraId !== undefined && parentParaId !== undefined) parentByParaId.set(paraId, parentParaId);
    }
  }

  const entries: CommentEntry[] = [];

  for (const element of allElements(session.pkg.xml(part).root)) {
    if (element.ns !== NS.w || element.local !== 'comment') continue;
    const rawId = attr(element, 'id') ?? '';
    const paraId = commentParaId(element);

    entries.push({
      element,
      rawId,
      durableId: paraId === undefined ? undefined : durableByParaId.get(paraId),
      paraId,
      parentParaId: paraId === undefined ? undefined : parentByParaId.get(paraId),
    });
  }

  return entries;
}

function commentEntry(session: PatchSession, id: string): CommentEntry {
  const entry = commentsEntries(session).find((item) => item.rawId === id || item.durableId === id);

  if (entry === undefined) throw new DocxError('ANCHOR_NOT_FOUND', `Comment ${id} was not found`);

  return entry;
}

function modelComment(target: DocModel, id: string): Comment {
  const comment = target.comments.find((item) => item.id === id);

  if (comment === undefined) throw new DocxError('ANCHOR_NOT_FOUND', `Comment ${id} was not found`);

  return comment;
}

function commentXmlPrefix(element: XmlElement, namespace: string, fallback: string): string {
  let current: XmlElement | undefined = element;

  while (current !== undefined) {
    for (const attribute of current.attrs) {
      if (attribute.name.startsWith('xmlns:') && attribute.value === namespace) return attribute.name.slice('xmlns:'.length);

      if (attribute.name === 'xmlns' && attribute.value === namespace) return '';
    }

    current = current.parent;
  }

  return fallback;
}

function wordTag(prefix: string, local: string): string {
  return prefix.length === 0 ? local : `${prefix}:${local}`;
}

function referenceRun(rawId: string, styled: boolean): string {
  const style = styled ? '<w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>' : '';

  return `<w:r xmlns:w="${NS.w}">${style}<w:commentReference w:id="${rawId}"/></w:r>`;
}

function hasCommentReferenceStyle(session: PatchSession): boolean {
  const stylesPart = relationPart(session, '/styles');

  if (stylesPart === undefined) return false;

  for (const element of allElements(session.pkg.xml(stylesPart).root)) {
    if (element.ns === NS.w && element.local === 'style' && attr(element, 'styleId') === 'CommentReference') return true;
  }

  return false;
}

function rawMarker(prefix: string, local: string, id: string): string {
  const tag = wordTag(prefix, local);

  return `<${tag} xmlns:w="${NS.w}" w:id="${id}"/>`;
}

function paragraphPropertiesEnd(paragraph: Paragraph): number {
  const properties = paragraph.el.children.find((child) => child.kind === 'element' && child.ns === NS.w && child.local === 'pPr');

  return properties?.kind === 'element' ? properties.end : paragraph.el.openEnd;
}

function paragraphsInCell(cell: Cell): Paragraph[] {
  const result: Paragraph[] = [];

  const visit = (blocks: readonly Block[]): void => {
    for (const block of blocks) {
      if (block.kind === 'p') result.push(block);
      else {
        for (const row of block.rows) {
          for (const nestedCell of row.cells) visit(nestedCell.blocks);
        }
      }
    }
  };

  visit(cell.blocks);

  return result;
}

function paragraphsFor(resolved: Resolved, loc: string): Paragraph[] {
  if (resolved.kind === 'paragraph') return [resolved.paragraph];

  if (resolved.kind === 'cell') return paragraphsInCell(resolved.cell);
  throw new DocxError('USAGE', `Comment anchor ${loc} must identify a paragraph or cell`);
}

function occurrenceOffset(text: string, find: string, occurrence: number | undefined, loc: string): number {
  if (find.length === 0) throw new DocxError('USAGE', 'Comment find anchors cannot be empty');
  const matches: number[] = [];
  let offset = 0;

  while (offset <= text.length - find.length) {
    const found = text.indexOf(find, offset);

    if (found < 0) break;
    matches.push(found);
    offset = found + 1;
  }

  if (matches.length === 0) throw new DocxError('ANCHOR_NOT_FOUND', `Comment anchor was not found in ${loc}`);

  if (occurrence === undefined && matches.length > 1) throw new DocxError('ANCHOR_AMBIGUOUS', `Comment anchor occurs ${matches.length} times in ${loc}; specify occurrence`);
  const selected = occurrence === undefined ? 0 : occurrence - 1;

  if (!Number.isInteger(selected) || selected < 0 || selected >= matches.length) {
    throw new DocxError('ANCHOR_NOT_FOUND', `Comment occurrence ${occurrence} was not found in ${loc}`);
  }

  return matches[selected] ?? 0;
}

function decodeEntity(entity: string): string {
  if (entity === '&amp;') return '&';

  if (entity === '&lt;') return '<';

  if (entity === '&gt;') return '>';

  if (entity === '&quot;') return '"';

  if (entity === '&apos;') return "'";
  const numeric = /^&#(?:x([\da-f]+)|(\d+));$/iu.exec(entity);
  const hex = numeric?.[1];
  const decimal = numeric?.[2];

  if (hex === undefined && decimal === undefined) return entity;
  const point = Number.parseInt(hex ?? decimal ?? '', hex === undefined ? 10 : 16);

  return Number.isFinite(point) ? String.fromCodePoint(point) : entity;
}

function utf8Length(value: string): number {
  const point = value.codePointAt(0);

  if (point === undefined || point <= 0x7f) return 1;

  if (point <= 0x7ff) return 2;

  if (point <= 0xffff) return 3;

  return 4;
}

function textByteBoundary(document: XmlDocument, leaf: XmlElement, offset: number): number {
  const textNode = leaf.children.find((child) => child.kind === 'text');

  if (textNode?.kind !== 'text') throw new DocxError('ANCHOR_AMBIGUOUS', 'Comment span does not map to a simple text node');
  const lexical = decoder.decode(document.source.subarray(textNode.start, textNode.end));
  let byte = textNode.start;
  let decoded = 0;

  for (const token of lexical.matchAll(/&(?:#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);|[\s\S]/giu)) {
    const raw = token[0];
    const value = raw.startsWith('&') ? decodeEntity(raw) : raw;

    if (decoded === offset) return byte;
    decoded += value.length;
    byte += raw.startsWith('&') ? raw.length : utf8Length(raw);
  }

  if (decoded === offset) return byte;
  throw new DocxError('ANCHOR_AMBIGUOUS', 'Comment span boundary falls inside an encoded character');
}

function findLeaf(paragraph: Paragraph, atomStart: number, atomEnd: number): XmlElement | undefined {
  for (const element of descendants(paragraph.el, NS.w, 't')) {
    if (element.start === atomStart && element.end === atomEnd) return element;
  }

  return undefined;
}

function textPiece(document: XmlDocument, leaf: XmlElement, start: number, end: number): string {
  const value = raw(document, start, end);
  const opening = raw(document, leaf.start, leaf.openEnd);
  const decoded = value.replace(/&(?:#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/giu, decodeEntity);
  const preserve = /^\s|\s$/u.test(decoded) && !/\bxml:space\s*=/u.test(opening);
  const tag = preserve ? opening.slice(0, -1) + ' xml:space="preserve">' : opening;

  return `${tag}${value}${raw(document, leaf.closeStart, leaf.end)}`;
}

function splitRunSplice(
  document: XmlDocument,
  run: XmlElement,
  leaf: XmlElement,
  boundaries: readonly { readonly byte: number; readonly marker: string }[],
): Splice {
  const properties = run.children.find((child) => child.kind === 'element' && child.ns === NS.w && child.local === 'rPr');
  const propsStart = properties?.kind === 'element' ? properties.end : run.openEnd;
  const prefix = decoder.decode(document.source.subarray(propsStart, leaf.start));
  const suffix = decoder.decode(document.source.subarray(leaf.end, run.closeStart));

  const propertiesXml = properties?.kind === 'element'
    ? decoder.decode(document.source.subarray(properties.start, properties.end))
    : '';

  const runOpen = decoder.decode(document.source.subarray(run.start, run.openEnd));
  const runClose = decoder.decode(document.source.subarray(run.closeStart, run.end));
  const points = boundaries.slice().sort((left, right) => left.byte - right.byte);
  const fragments: string[] = [];
  let cursor = leaf.openEnd;
  let before = prefix;

  for (let index = 0; index <= points.length; index += 1) {
    const point = points[index];
    const boundary = point?.byte ?? leaf.closeStart;
    const text = boundary > cursor ? textPiece(document, leaf, cursor, boundary) : '';
    const content = `${before}${text}${index === points.length ? suffix : ''}`;

    if (content.length > 0) fragments.push(`${runOpen}${propertiesXml}${content}${runClose}`);

    if (point !== undefined) fragments.push(point.marker);
    cursor = boundary;
    before = '';
  }

  return { start: run.start, end: run.end, insert: fragments.join('') };
}

function spanPoints(
  paragraphs: readonly Paragraph[],
  start: number,
  end: number,
  model: DocModel,
): SpanPoints {
  let base = 0;
  let first: TextPoint | undefined;
  let last: TextPoint | undefined;

  for (const paragraph of paragraphs) {
    const atoms = paragraph.atoms.filter((atom) => atom.inField !== 'instr' && atom.revision?.kind !== 'del' && atom.revision?.kind !== 'moveFrom');
    let offset = base;

    for (const atom of atoms) {
      const atomStart = offset;
      const atomEnd = atomStart + atom.text.length;
      const leaf = findLeaf(paragraph, atom.start, atom.end);

      if (start >= atomStart && start < atomEnd) {
        if (leaf === undefined || leaf.parent !== atom.run || leaf.local !== 't') {
          throw new DocxError('ANCHOR_AMBIGUOUS', 'Comment span boundary must be inside a text run');
        }

        first = { paragraph, run: atom.run, leaf, byte: textByteBoundary(model.pkg.xml(paragraph.part), leaf, start - atomStart) };
      }

      if (end > atomStart && end <= atomEnd) {
        if (leaf === undefined || leaf.parent !== atom.run || leaf.local !== 't') {
          throw new DocxError('ANCHOR_AMBIGUOUS', 'Comment span boundary must be inside a text run');
        }

        last = { paragraph, run: atom.run, leaf, byte: textByteBoundary(model.pkg.xml(paragraph.part), leaf, end - atomStart) };
      }

      offset = atomEnd;
    }

    base = offset + 1;
  }

  if (first === undefined || last === undefined) throw new DocxError('ANCHOR_AMBIGUOUS', 'Comment span is not contained in the anchor');

  return { first, last };
}

function anchorForAdd(
  model: DocModel,
  op: Extract<Op, { readonly op: 'addComment' }>,
  rawId: string,
  styled: boolean,
): AnchorMarkers {
  const paragraphs = paragraphsFor(resolveLocator(model, op.loc), op.loc);
  const first = paragraphs[0];
  const last = paragraphs.at(-1);

  if (first === undefined || last === undefined) throw new DocxError('ANCHOR_NOT_FOUND', `Comment anchor ${op.loc} contains no paragraphs`);

  if (first.part !== last.part) throw new DocxError('ANCHOR_AMBIGUOUS', 'Comment anchor crosses document parts');
  const prefix = commentXmlPrefix(first.el, NS.w, 'w');
  const startTag = rawMarker(prefix, 'commentRangeStart', rawId);
  const endTag = `${rawMarker(prefix, 'commentRangeEnd', rawId)}${referenceRun(rawId, styled)}`;

  if (op.find === undefined) {
    const start = paragraphPropertiesEnd(first);
    const end = last.el.closeStart;

    if (first === last && first.el.openEnd === first.el.end) {
      const document = model.pkg.xml(first.part);
      const open = decoder.decode(document.source.subarray(first.el.start, first.el.openEnd)).replace(/\/>$/u, '>');
      const closing = `</${first.el.name}>`;

      return {
        part: first.part,
        firstLoc: first.loc,
        splices: [{ start: first.el.start, end: first.el.end, insert: `${open}${startTag}${endTag}${closing}` }],
      };
    }

    return {
      part: first.part,
      firstLoc: first.loc,
      splices: [
        { start, end: start, insert: startTag },
        { start: end, end, insert: endTag },
      ],
    };
  }

  const anchorText = paragraphs.map((paragraph) => paragraph.text('accepted')).join('\n');
  const start = occurrenceOffset(anchorText, op.find, op.occurrence, op.loc);
  const points = spanPoints(paragraphs, start, start + op.find.length, model);
  const splices: Splice[] = [];

  if (points.first.run === points.last.run && points.first.leaf === points.last.leaf) {
    splices.push(splitRunSplice(model.pkg.xml(first.part), points.first.run, points.first.leaf, [
      { byte: points.first.byte, marker: startTag },
      { byte: points.last.byte, marker: endTag },
    ]));
  } else if (points.first.run === points.last.run) {
    splices.push({ start: points.first.run.start, end: points.first.run.start, insert: startTag });
    splices.push({ start: points.last.run.end, end: points.last.run.end, insert: endTag });
  } else {
    splices.push(splitRunSplice(model.pkg.xml(points.first.paragraph.part), points.first.run, points.first.leaf, [{ byte: points.first.byte, marker: startTag }]));
    splices.push(splitRunSplice(model.pkg.xml(points.last.paragraph.part), points.last.run, points.last.leaf, [{ byte: points.last.byte, marker: endTag }]));
  }

  return { part: first.part, splices, firstLoc: points.first.paragraph.loc };
}

function addCommentRecord(
  session: PatchSession,
  context: PatchContext,
  rawId: string,
  paraId: string,
  durableId: string,
  parentParaId: string | undefined,
  text: string,
  index: number,
  name: string,
): void {
  const comments = commentPart(session);
  const extended = extendedPart(session);
  const ids = idsPart(session);
  const extensible = extensiblePart(session);
  const people = peoplePart(session);
  const parent = parentParaId === undefined ? '' : ` w15:paraIdParent="${escapeAttr(parentParaId)}"`;
  const comment = `<w:comment xmlns:w="${NS.w}" xmlns:w14="${NS.w14}" w:id="${rawId}" w:author="${escapeAttr(context.author)}" w:initials="${escapeAttr(context.initials)}" w:date="${escapeAttr(context.date)}" w14:paraId="${paraId}"><w:p w14:paraId="${paraId}"><w:r><w:t xml:space="preserve">${escapeText(text)}</w:t></w:r></w:p></w:comment>`;
  const commentEx = `<w15:commentEx xmlns:w15="${NS.w15}" w15:paraId="${paraId}"${parent} w15:done="0"/>`;
  const commentId = `<w16cid:commentId xmlns:w16cid="${W16CID}" w16cid:paraId="${paraId}" w16cid:durableId="${escapeAttr(durableId)}"/>`;
  const extensibleEntry = `<w16cex:commentExtensible xmlns:w16cex="${W16CEX}" w16cex:durableId="${escapeAttr(durableId)}" w16cex:dateUtc="${escapeAttr(context.date)}"/>`;

  addEntry(session, comments, comment, index, name);
  addEntry(session, extended, commentEx, index, name);
  addEntry(session, ids, commentId, index, name);
  addEntry(session, extensible, extensibleEntry, index, name);

  const peoplePartName = people;

  const personExists = session.pkg.has(peoplePartName) && allElements(session.pkg.xml(peoplePartName).root).some((element) =>
    element.ns === NS.w15 && element.local === 'person' && element.attr(NS.w15, 'author') === context.author,
  );

  const stagedPeople = createdParts(session).xml.get(peoplePartName);
  const stagedHasPerson = stagedPeople?.includes(`w15:author="${escapeAttr(context.author)}"`) ?? false;
  const authorSet = createdParts(session).authors.get(peoplePartName) ?? new Set<string>();
  const alreadyAdded = authorSet.has(context.author);

  if (!personExists && !stagedHasPerson && !alreadyAdded) addEntry(session, peoplePartName, `<w15:person xmlns:w15="${NS.w15}" w15:author="${escapeAttr(context.author)}"/>`, index, name);
  authorSet.add(context.author);
  createdParts(session).authors.set(peoplePartName, authorSet);
}

function nextDurableId(session: PatchSession): string {
  const used = new Set<string>();
  const part = relationPart(session, '/commentsIds');

  if (part !== undefined) {
    for (const element of allElements(session.pkg.xml(part).root)) {
      if (element.ns === W16CID && element.local === 'commentId') {
        const id = attr(element, 'durableId', W16CID);

        if (id !== undefined) used.add(id.toLowerCase());
      }
    }
  }

  for (;;) {
    const candidate = session.allocateParaId();

    if (!used.has(candidate.toLowerCase())) return candidate;
  }
}

function findWordElements(session: PatchSession, local: string, id: string): { readonly part: string; readonly element: XmlElement }[] {
  const found: { part: string; element: XmlElement }[] = [];

  for (const part of session.pkg.partNames) {
    if (!part.toLowerCase().endsWith('.xml')) continue;
    const root = session.pkg.xml(part).root;

    for (const element of allElements(root)) {
      if (element.ns === NS.w && element.local === local && attr(element, 'id') === id) found.push({ part, element });
    }
  }

  return found;
}

function referenceRemoval(element: XmlElement): XmlElement {
  const run = element.parent;

  if (run === undefined || run.ns !== NS.w || run.local !== 'r') return element;
  const children = run.children.filter((child) => child.kind === 'element');

  const onlyReference = children.every((child) => child.kind === 'element' && (
    child.ns === NS.w && (child.local === 'rPr' || (child.local === 'commentReference' && attr(child, 'id') === attr(element, 'id')))
  ));

  return onlyReference ? run : element;
}

function commentDescendants(entries: readonly CommentEntry[], root: CommentEntry): Set<string> {
  const removed = new Set([root.rawId]);
  const pending = [root.paraId];

  while (pending.length > 0) {
    const parentParaId = pending.pop();

    if (parentParaId === undefined) continue;

    for (const entry of entries) {
      if (entry.parentParaId === parentParaId && !removed.has(entry.rawId)) {
        removed.add(entry.rawId);
        pending.push(entry.paraId);
      }
    }
  }

  return removed;
}

function entryForId(entries: readonly CommentEntry[], id: string): CommentEntry | undefined {
  return entries.find((entry) => entry.rawId === id || entry.durableId === id);
}

function plannedDeleteIds(session: PatchSession, ops: readonly Op[], index: number): Set<string> {
  const entries = commentsEntries(session);
  const planned = new Set<string>();

  for (let futureIndex = index + 1; futureIndex < ops.length; futureIndex += 1) {
    const operation = ops[futureIndex];

    if (operation?.op !== 'deleteComment') continue;
    const root = entryForId(entries, operation.comment);

    if (root === undefined) continue;

    for (const rawId of commentDescendants(entries, root)) planned.add(rawId);
  }

  return planned;
}

function hasLaterStatusChange(session: PatchSession, ops: readonly Op[], index: number, rawId: string): boolean {
  const entries = commentsEntries(session);

  for (let futureIndex = index + 1; futureIndex < ops.length; futureIndex += 1) {
    const operation = ops[futureIndex];

    if (operation?.op !== 'resolveComment' && operation?.op !== 'reopenComment') continue;

    if (entryForId(entries, operation.comment)?.rawId === rawId) return true;
  }

  return false;
}

function noOpComment(session: PatchSession, op: CommentOp, index: number, id: string): AppliedOp {
  const comment = session.target.comments.find((item) => item.id === id);

  return { index, op, touched: comment?.anchorLoc === undefined ? [] : [comment.anchorLoc] };
}

function elementRemovalSplices(session: PatchSession, part: string, elements: readonly XmlElement[], index: number, name: string): void {
  const seen = new Set<string>();
  const splices: Splice[] = [];

  for (const element of elements) {
    const key = `${element.start}:${element.end}`;

    if (seen.has(key)) continue;
    seen.add(key);
    splices.push({ start: element.start, end: element.end, insert: '' });
  }

  if (splices.length > 0) session.addSplices(part, splices, index, name);
}

function raw(document: XmlDocument, start: number, end: number): string {
  return decoder.decode(document.source.subarray(start, end));
}

function attributeInsertOffset(document: XmlDocument, element: XmlElement): number {
  return raw(document, element.openEnd - 2, element.openEnd) === '/>' ? element.openEnd - 2 : element.openEnd - 1;
}

function namespaceDeclaration(element: XmlElement, prefix: string, namespace: string): string {
  let current: XmlElement | undefined = element;

  while (current !== undefined) {
    if (current.attrs.some((attribute) => attribute.name === `xmlns:${prefix}` && attribute.value === namespace)) return '';
    current = current.parent;
  }

  return ` xmlns:${prefix}="${namespace}"`;
}

function addParaIdAttribute(document: XmlDocument, element: XmlElement, paraId: string): Splice {
  const found = element.attrs.find((attribute) => attribute.ns === NS.w14 && attribute.local === 'paraId');

  if (found !== undefined) {
    const current = raw(document, found.start, found.end);
    const equals = current.indexOf('=');
    const quote = current[equals + 1];

    if (quote === undefined) throw new DocxError('XML_SYNTAX', 'Malformed paragraph identity attribute');

    return { start: found.start + equals + 2, end: found.end - 1, insert: paraId };
  }

  return {
    start: attributeInsertOffset(document, element),
    end: attributeInsertOffset(document, element),
    insert: `${namespaceDeclaration(element, 'w14', NS.w14)} w14:paraId="${paraId}"`,
  };
}

function updateCommentDone(session: PatchSession, entry: CommentEntry, done: boolean, index: number, name: string): void {
  const commentsPartName = relationPart(session, '/comments');

  if (commentsPartName === undefined) throw new DocxError('ANCHOR_NOT_FOUND', `Comment ${entry.rawId} was not found`);
  const commentPartDoc = session.pkg.xml(commentsPartName);
  const paragraphs = allElements(entry.element).filter((element) => element.ns === NS.w && element.local === 'p');
  const lastParagraph = paragraphs.at(-1);
  let paraId = lastParagraph?.attr(NS.w14, 'paraId') ?? entry.element.attr(NS.w14, 'paraId');

  if (paraId === undefined) paraId = session.allocateParaId();
  const commentParaId = entry.element.attr(NS.w14, 'paraId');
  const additions: Splice[] = [];

  if (commentParaId !== paraId) additions.push(addParaIdAttribute(commentPartDoc, entry.element, paraId));

  if (lastParagraph !== undefined && lastParagraph.attr(NS.w14, 'paraId') !== paraId) {
    additions.push(addParaIdAttribute(commentPartDoc, lastParagraph, paraId));
  }

  if (additions.length > 0) session.addSplices(commentsPartName, additions, index, name);

  const extendedPartName = extendedPart(session);
  const extendedDoc = session.pkg.has(extendedPartName) ? session.pkg.xml(extendedPartName) : undefined;

  const current = extendedDoc === undefined ? undefined : allElements(extendedDoc.root).find((element) =>
    element.ns === NS.w15 && element.local === 'commentEx' && attr(element, 'paraId', NS.w15) === paraId,
  );

  if (extendedDoc === undefined || current === undefined) {
    addEntry(session, extendedPartName, `<w15:commentEx xmlns:w15="${NS.w15}" w15:paraId="${paraId}" w15:done="${done ? '1' : '0'}"/>`, index, name);

    return;
  }

  const doneAttribute = current.attrs.find((attribute) => attribute.ns === NS.w15 && attribute.local === 'done');

  if (doneAttribute === undefined) {
    const position = attributeInsertOffset(extendedDoc, current);
    const insertion = `${namespaceDeclaration(current, 'w15', NS.w15)} w15:done="${done ? '1' : '0'}"`;
    session.addSplices(extendedPartName, [{ start: position, end: position, insert: insertion }], index, name);

    return;
  }

  const attribute = raw(extendedDoc, doneAttribute.start, doneAttribute.end);
  const equals = attribute.indexOf('=');
  session.addSplices(extendedPartName, [{
    start: doneAttribute.start + equals + 2,
    end: doneAttribute.end - 1,
    insert: done ? '1' : '0',
  }], index, name);
}

function addComment(
  session: PatchSession,
  op: Extract<Op, { readonly op: 'addComment' }>,
  context: PatchContext,
  index: number,
  name: string,
): AppliedOp {
  const rawId = String(session.allocateAnnotationId());
  const paraId = session.allocateParaId();
  const durableId = nextDurableId(session);
  const anchor = anchorForAdd(session.target, op, rawId, hasCommentReferenceStyle(session));

  if (session.hasRootNamespace(anchor.part, 'w', NS.w)) session.requireWordNamespace(anchor.part);
  session.addSplices(anchor.part, anchor.splices, index, name);
  addCommentRecord(session, context, rawId, paraId, durableId, undefined, op.text, index, name);

  return { index, op, touched: [anchor.firstLoc] };
}

function replyComment(
  session: PatchSession,
  op: Extract<Op, { readonly op: 'replyComment' }>,
  context: PatchContext,
  index: number,
  name: string,
  ops: readonly Op[],
): AppliedOp {
  const parent = modelComment(session.target, op.comment);
  const parentEntry = commentEntry(session, op.comment);

  if (session.hasDeletedCommentId(parentEntry.rawId) || plannedDeleteIds(session, ops, index).has(parentEntry.rawId)) {
    return noOpComment(session, op, index, op.comment);
  }

  const starts = findWordElements(session, 'commentRangeStart', parentEntry.rawId);
  const ends = findWordElements(session, 'commentRangeEnd', parentEntry.rawId);
  const references = findWordElements(session, 'commentReference', parentEntry.rawId);
  const start = starts[0];
  const end = ends[0];
  const reference = references[0];

  if (start === undefined || end === undefined || start.part !== end.part) {
    throw new DocxError('ANCHOR_NOT_FOUND', `Comment ${op.comment} has no complete anchor`);
  }

  const referenceElement = reference?.element;
  const referenceRunElement = referenceElement?.parent?.ns === NS.w && referenceElement.parent.local === 'r' ? referenceElement.parent : referenceElement;

  if (session.hasRootNamespace(start.part, 'w', NS.w)) session.requireWordNamespace(start.part);
  const rawId = String(session.allocateAnnotationId());
  const paraId = session.allocateParaId();
  const durableId = nextDurableId(session);
  const prefix = commentXmlPrefix(start.element, NS.w, 'w');

  const insertions: Splice[] = [
    { start: start.element.start, end: start.element.start, insert: rawMarker(prefix, 'commentRangeStart', rawId) },
    { start: end.element.end, end: end.element.end, insert: rawMarker(prefix, 'commentRangeEnd', rawId) },
  ];

  if (referenceRunElement !== undefined && referenceRunElement.end >= 0) {
    insertions.push({ start: referenceRunElement.end, end: referenceRunElement.end, insert: referenceRun(rawId, hasCommentReferenceStyle(session)) });
  } else insertions.push({ start: end.element.end, end: end.element.end, insert: referenceRun(rawId, hasCommentReferenceStyle(session)) });

  session.addSplices(start.part, insertions, index, name);
  addCommentRecord(session, context, rawId, paraId, durableId, parent.paraId, op.text, index, name);

  return { index, op, touched: parent.anchorLoc === undefined ? [] : [parent.anchorLoc] };
}

function deleteComment(session: PatchSession, op: Extract<Op, { readonly op: 'deleteComment' }>, index: number, name: string): AppliedOp {
  const root = commentEntry(session, op.comment);

  if (session.hasDeletedCommentId(root.rawId)) return noOpComment(session, op, index, op.comment);

  const entries = commentsEntries(session);
  const thread = commentDescendants(entries, root);
  const removed = new Set<string>();

  for (const rawId of thread) {
    if (!session.hasDeletedCommentId(rawId)) removed.add(rawId);
  }

  if (removed.size === 0) return noOpComment(session, op, index, op.comment);

  const comments = relationPart(session, '/comments');
  const extended = relationPart(session, '/commentsExtended');
  const ids = relationPart(session, '/commentsIds');
  const extensible = relationPart(session, '/commentsExtensible');
  const deletedEntries = entries.filter((entry) => removed.has(entry.rawId));
  const touched = new Set<string>();

  for (const entry of deletedEntries) {
    const modelItem = session.target.comments.find((comment) => comment.id === entry.durableId || comment.id === entry.rawId);

    if (modelItem?.anchorLoc !== undefined) touched.add(modelItem.anchorLoc);

    if (comments !== undefined) elementRemovalSplices(session, comments, [entry.element], index, name);
  }

  const removeParaIds = new Set<string>();
  const durableIds = new Set<string>();

  for (const entry of deletedEntries) {
    if (entry.paraId !== undefined) removeParaIds.add(entry.paraId);

    if (entry.durableId !== undefined) durableIds.add(entry.durableId);
  }

  if (extended !== undefined) {
    elementRemovalSplices(session, extended, allElements(session.pkg.xml(extended).root).filter((element) =>
      element.ns === NS.w15 && element.local === 'commentEx' && removeParaIds.has(attr(element, 'paraId', NS.w15) ?? ''),
    ), index, name);
  }

  if (ids !== undefined) {
    elementRemovalSplices(session, ids, allElements(session.pkg.xml(ids).root).filter((element) =>
      element.ns === W16CID && element.local === 'commentId' && removeParaIds.has(attr(element, 'paraId', W16CID) ?? ''),
    ), index, name);
  }

  if (extensible !== undefined) {
    elementRemovalSplices(session, extensible, allElements(session.pkg.xml(extensible).root).filter((element) =>
      element.ns === W16CEX && element.local === 'commentExtensible' && durableIds.has(attr(element, 'durableId', W16CEX) ?? ''),
    ), index, name);
  }

  const removals = new Map<string, XmlElement[]>();

  for (const rawId of removed) {
    for (const local of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
      for (const match of findWordElements(session, local, rawId)) {
        let partElements = removals.get(match.part);

        if (partElements === undefined) {
          partElements = [];
          removals.set(match.part, partElements);
        }

        partElements.push(local === 'commentReference' ? referenceRemoval(match.element) : match.element);
      }
    }
  }

  for (const [part, elements] of removals) elementRemovalSplices(session, part, elements, index, name);

  for (const rawId of removed) session.markDeletedCommentId(rawId);

  return { index, op, touched: Array.from(touched) };
}

export function applyCommentOp(
  session: PatchSession,
  op: CommentOp,
  index: number,
  source: DocModel | undefined,
  context: PatchContext,
  ops: readonly Op[],
): AppliedOp {
  void source;
  const name = op.id ?? op.op;

  if (op.op === 'addComment') return addComment(session, op, context, index, name);

  if (op.op === 'replyComment') return replyComment(session, op, context, index, name, ops);

  if (op.op === 'resolveComment' || op.op === 'reopenComment') {
    const comment = modelComment(session.target, op.comment);
    const entry = commentEntry(session, op.comment);
    const willBeDeleted = plannedDeleteIds(session, ops, index).has(entry.rawId);
    const willChangeLater = hasLaterStatusChange(session, ops, index, entry.rawId);

    if (session.hasDeletedCommentId(entry.rawId) || willBeDeleted || willChangeLater) {
      return noOpComment(session, op, index, op.comment);
    }

    updateCommentDone(session, entry, op.op === 'resolveComment', index, name);

    return { index, op, touched: comment.anchorLoc === undefined ? [] : [comment.anchorLoc] };
  }

  return deleteComment(session, op, index, name);
}
