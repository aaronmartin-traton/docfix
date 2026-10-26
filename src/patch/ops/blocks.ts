import { DocxError } from '../../errors.ts';
import type { Block, DocModel, Paragraph, Row } from '../../model/types.ts';
import { resolveLocator, type Resolved } from '../../model/resolve.ts';
import type { Op } from '../../plan/types.ts';
import { NS, escapeAttr, escapeText, type Splice, type XmlElement } from '../../xml/index.ts';
import { PatchSession } from '../session.ts';
import { rewriteParagraph, type PatchContext, type TextEdit } from '../text.ts';
import type { AppliedOp } from '../types.ts';

function opName(op: Op): string {
  return op.id ?? op.op;
}

function revisionTag(kind: 'ins' | 'del', id: number, context: PatchContext): string {
  return `<w:${kind} w:id="${id}" w:author="${escapeAttr(context.author)}" w:date="${escapeAttr(context.date)}"/>`;
}

function textContentMarkup(text: string): string {
  const pieces: string[] = [];
  let cursor = 0;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];

    if (character !== '\t' && character !== '\n') continue;

    if (index > cursor) pieces.push(`<w:t xml:space="preserve">${escapeText(text.slice(cursor, index))}</w:t>`);
    pieces.push(character === '\t' ? '<w:tab/>' : '<w:br/>');
    cursor = index + 1;
  }

  if (cursor < text.length) pieces.push(`<w:t xml:space="preserve">${escapeText(text.slice(cursor))}</w:t>`);

  return pieces.join('');
}

function runProperties(template: Paragraph, session: PatchSession): string {
  const document = session.pkg.xml(template.part);

  for (const atom of template.atoms) {
    if (atom.inField === 'instr' || atom.revision?.kind === 'del' || atom.revision?.kind === 'moveFrom') continue;

    for (const child of atom.run.children) {
      if (child.kind === 'element' && child.ns === NS.w && child.local === 'rPr') return document.text(child.start, child.end);
    }
  }

  return '';
}

function paragraphMarkSplice(paragraph: Paragraph, kind: 'ins' | 'del', session: PatchSession, context: PatchContext): Splice {
  const document = session.pkg.xml(paragraph.part);
  const mark = revisionTag(kind, session.allocateAnnotationId(), context);
  let pPr: XmlElement | undefined;

  for (const child of paragraph.el.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'pPr') pPr = child;
  }

  if (pPr === undefined) return { start: paragraph.el.openEnd, end: paragraph.el.openEnd, insert: `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>` };

  let rPr: XmlElement | undefined;

  for (const child of pPr.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'rPr') rPr = child;
  }

  if (rPr === undefined) {
    if (pPr.openEnd === pPr.closeStart) {
      const opening = document.text(pPr.start, pPr.openEnd).replace(/\/>$/u, '>');

      return { start: pPr.start, end: pPr.end, insert: `${opening}<w:rPr>${mark}</w:rPr></${pPr.name}>` };
    }

    return { start: pPr.closeStart, end: pPr.closeStart, insert: `<w:rPr>${mark}</w:rPr>` };
  }

  if (rPr.openEnd === rPr.closeStart) {
    const opening = document.text(rPr.start, rPr.openEnd).replace(/\/>$/u, '>');

    return { start: rPr.start, end: rPr.end, insert: `${opening}${mark}</${rPr.name}>` };
  }

  return { start: rPr.closeStart, end: rPr.closeStart, insert: mark };
}

function rowDeleteSplice(row: Row, part: string, session: PatchSession, context: PatchContext): Splice {
  if (row.revision?.kind === 'ins') return { start: row.el.start, end: row.el.end, insert: '' };
  const document = session.pkg.xml(part);
  const marker = revisionTag('del', session.allocateAnnotationId(), context);
  let trPr: XmlElement | undefined;

  for (const child of row.el.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'trPr') trPr = child;
  }

  if (trPr === undefined) return { start: row.el.openEnd, end: row.el.openEnd, insert: `<w:trPr>${marker}</w:trPr>` };

  if (trPr.openEnd === trPr.closeStart) {
    const opening = document.text(trPr.start, trPr.openEnd).replace(/\/>$/u, '>');

    return { start: trPr.start, end: trPr.end, insert: `${opening}${marker}</${trPr.name}>` };
  }

  return { start: trPr.closeStart, end: trPr.closeStart, insert: marker };
}

function allParagraphs(block: Block): Paragraph[] {
  if (block.kind === 'p') return [block];
  const paragraphs: Paragraph[] = [];

  for (const row of block.rows) {
    for (const cell of row.cells) {
      for (const nested of cell.blocks) paragraphs.push(...allParagraphs(nested));
    }
  }

  return paragraphs;
}

function blocksFor(resolved: Resolved): readonly Block[] {
  if (resolved.kind === 'paragraph') return [resolved.paragraph];

  if (resolved.kind === 'table') return [resolved.table];

  if (resolved.kind === 'range') return resolved.blocks;

  throw new DocxError('USAGE', 'deleteBlocks expects a paragraph, table, or block range locator');
}

type InsertParagraphAnchor =
  | { readonly loc: string; readonly before: false }
  | { readonly loc: string; readonly before: true };

function insertAnchor(op: Extract<Op, { readonly op: 'insertParagraphs' }>): InsertParagraphAnchor {
  if (op.after !== undefined && op.before !== undefined) throw new DocxError('USAGE', `${opName(op)} must specify only one of after or before`);

  if (op.after !== undefined) return { loc: op.after, before: false };

  if (op.before !== undefined) return { loc: op.before, before: true };

  throw new DocxError('USAGE', `${opName(op)} requires an after or before locator`);
}

function paragraphProperties(template: Paragraph, session: PatchSession, mark: string | undefined): string {
  const document = session.pkg.xml(template.part);
  let pPr: XmlElement | undefined;

  for (const child of template.el.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'pPr') pPr = child;
  }

  if (pPr === undefined) return mark === undefined ? '' : `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`;

  if (mark === undefined) return document.text(pPr.start, pPr.end);

  let rPr: XmlElement | undefined;

  for (const child of pPr.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'rPr') rPr = child;
  }

  if (rPr === undefined) {
    if (pPr.openEnd === pPr.closeStart) {
      const opening = document.text(pPr.start, pPr.openEnd).replace(/\/>$/u, '>');

      return `${opening}<w:rPr>${mark}</w:rPr></${pPr.name}>`;
    }

    return `${document.text(pPr.start, pPr.closeStart)}<w:rPr>${mark}</w:rPr>${document.text(pPr.closeStart, pPr.end)}`;
  }

  const modified = rPr.openEnd === rPr.closeStart
    ? `${document.text(rPr.start, rPr.openEnd).replace(/\/>$/u, '>')}${mark}</${rPr.name}>`
    : `${document.text(rPr.start, rPr.closeStart)}${mark}${document.text(rPr.closeStart, rPr.end)}`;

  return `${document.text(pPr.start, rPr.start)}${modified}${document.text(rPr.end, pPr.end)}`;
}

function makeParagraph(text: string, template: Paragraph, session: PatchSession, context: PatchContext): string {
  const mark = context.tracked ? revisionTag('ins', session.allocateAnnotationId(), context) : undefined;
  const pPr = paragraphProperties(template, session, mark);
  const content = textContentMarkup(text);
  const rPr = runProperties(template, session);
  let runs = '';

  if (content.length > 0) {
    if (context.tracked) {
      const open = revisionTag('ins', session.allocateAnnotationId(), context).replace(/\/>$/u, '>');
      runs = `${open}<w:r>${rPr}${content}</w:r></w:ins>`;
    } else runs = `<w:r>${rPr}${content}</w:r>`;
  }

  let identifiers = '';

  if (session.hasRootNamespace(template.part, 'w14', NS.w14)) {
    identifiers = ` w14:paraId="${session.allocateParaId()}" w14:textId="${session.allocateTextId()}"`;
  }

  return `<w:p${identifiers}>${pPr}${runs}</w:p>`;
}

function insertParagraphs(
  target: DocModel,
  op: Extract<Op, { readonly op: 'insertParagraphs' }>,
  index: number,
  session: PatchSession,
  context: PatchContext,
): AppliedOp {
  const anchor = insertAnchor(op);
  const resolved = resolveLocator(target, anchor.loc);

  const element = resolved.kind === 'paragraph' ? resolved.paragraph.el
    : resolved.kind === 'table' ? resolved.table.el
      : undefined;

  const part = resolved.kind === 'paragraph' ? resolved.paragraph.part
    : resolved.kind === 'table' ? resolved.table.part
      : undefined;

  if (element === undefined || element.parent === undefined || part === undefined) {
    throw new DocxError('USAGE', `${opName(op)} anchor must identify a paragraph or table`);
  }

  let template: Paragraph | undefined;

  if (op.template !== undefined) {
    const templateResult = resolveLocator(target, op.template);

    if (templateResult.kind !== 'paragraph') throw new DocxError('USAGE', `${opName(op)} template must identify a paragraph`);
    template = templateResult.paragraph;
  } else if (resolved.kind === 'paragraph') template = resolved.paragraph;

  if (template === undefined) throw new DocxError('USAGE', `${opName(op)} needs a paragraph template when anchored to a table`);

  if (template.part !== part) throw new DocxError('USAGE', `${opName(op)} template and anchor must belong to the same part`);

  if (op.paragraphs.length > 0) {
    session.requireWordNamespace(part);
    const insert = op.paragraphs.map((text) => makeParagraph(text, template, session, context)).join('');
    const position = anchor.before ? element.start : element.end;
    session.addSplices(part, [{ start: position, end: position, insert }], index, opName(op));
  }

  return { index, op, touched: [anchor.loc] };
}

function deleteBlocks(
  target: DocModel,
  op: Extract<Op, { readonly op: 'deleteBlocks' }>,
  index: number,
  session: PatchSession,
  context: PatchContext,
): AppliedOp {
  const mode: PatchContext = { ...context, tracked: op.tracked ?? context.tracked };
  const blocks = blocksFor(resolveLocator(target, op.loc));
  const splices: Splice[] = [];

  for (const block of blocks) {
    if (!mode.tracked) {
      splices.push({ start: block.el.start, end: block.el.end, insert: '' });
      continue;
    }

    session.requireWordNamespace(block.part);

    if (block.kind === 'p') {
      const text = block.text('accepted');

      if (text.length > 0) {
        const edit: TextEdit = { start: 0, end: text.length, text: '', opIndex: index, opName: opName(op), tracked: true };
        splices.push(...rewriteParagraph(block, [edit], mode, session));
      }

      splices.push(paragraphMarkSplice(block, 'del', session, mode));
      continue;
    }

    for (const row of block.rows) {
      const insertedRow = row.revision?.kind === 'ins';

      splices.push(rowDeleteSplice(row, block.part, session, mode));

      if (insertedRow) continue;

      for (const cell of row.cells) {
        for (const nested of cell.blocks) {
          for (const paragraph of allParagraphs(nested)) {
            const text = paragraph.text('accepted');

            if (text.length === 0) continue;
            const edit: TextEdit = { start: 0, end: text.length, text: '', opIndex: index, opName: opName(op), tracked: true };
            splices.push(...rewriteParagraph(paragraph, [edit], mode, session));
          }
        }
      }
    }
  }

  const part = blocks[0]?.part;

  if (part !== undefined && splices.length > 0) session.addSplices(part, splices, index, opName(op));

  return { index, op, touched: [op.loc] };
}

export function applyBlockOps(
  target: DocModel,
  ops: readonly Op[],
  context: PatchContext,
  session: PatchSession,
): AppliedOp[] {
  const result: AppliedOp[] = [];

  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];

    if (op === undefined) continue;

    if (op.op === 'insertParagraphs') result.push(insertParagraphs(target, op, index, session, { ...context, tracked: op.tracked ?? context.tracked }));
    else if (op.op === 'deleteBlocks') result.push(deleteBlocks(target, op, index, session, { ...context, tracked: op.tracked ?? context.tracked }));
  }

  return result;
}
