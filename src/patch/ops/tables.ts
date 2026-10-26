import { DocxError } from '../../errors.ts';
import type { Cell, DocModel, Paragraph, Row, Table } from '../../model/types.ts';
import { resolveLocator } from '../../model/resolve.ts';
import type { Op } from '../../plan/types.ts';
import { wordDiff } from '../../diff/words.ts';
import { NS, escapeAttr, escapeText, type Splice, type XmlElement } from '../../xml/index.ts';
import type { PatchSession } from '../session.ts';
import type { PatchContext, TextEdit } from '../text.ts';
import { rewriteParagraph } from '../text.ts';
import type { AppliedOp } from '../types.ts';

type TableOp = Extract<Op, { readonly op: 'insertRow' | 'deleteRow' | 'setCell' }>;

type InsertRowOp = Extract<Op, { readonly op: 'insertRow' }>;

type DeleteRowOp = Extract<Op, { readonly op: 'deleteRow' }>;

type SetCellOp = Extract<Op, { readonly op: 'setCell' }>;

interface InsertRowAnchor {
  readonly loc: string;
  readonly before: boolean;
}

function operationName(op: Op): string {
  return op.id ?? op.op;
}

function effectiveContext(op: Op, context: PatchContext): PatchContext {
  if (op.tracked === undefined || op.tracked === context.tracked) return context;

  return { ...context, tracked: op.tracked };
}

function elementChild(parent: XmlElement, local: string): XmlElement | undefined {
  for (const child of parent.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === local) return child;
  }

  return undefined;
}

function revisionTag(kind: 'ins' | 'del', id: number, context: PatchContext): string {
  return `<w:${kind} w:id="${id}" w:author="${escapeAttr(context.author)}" w:date="${escapeAttr(context.date)}"/>`;
}

function paragraphMarkProperties(paragraph: Paragraph, session: PatchSession, context: PatchContext): string {
  const document = session.pkg.xml(paragraph.part);
  const marker = revisionTag('ins', session.allocateAnnotationId(), context);
  const pPr = elementChild(paragraph.el, 'pPr');

  if (pPr === undefined) return `<w:pPr><w:rPr>${marker}</w:rPr></w:pPr>`;

  const rPr = elementChild(pPr, 'rPr');

  if (rPr === undefined) {
    if (pPr.openEnd === pPr.closeStart) {
      return `${document.text(pPr.start, pPr.openEnd).replace(/\/>$/u, '>')}<w:rPr>${marker}</w:rPr></${pPr.name}>`;
    }

    return `${document.text(pPr.start, pPr.closeStart)}<w:rPr>${marker}</w:rPr>${document.text(pPr.closeStart, pPr.end)}`;
  }

  if (rPr.openEnd === rPr.closeStart) {
    return `${document.text(pPr.start, rPr.start)}${document.text(rPr.start, rPr.openEnd).replace(/\/>$/u, '>')}${marker}</${rPr.name}>${document.text(rPr.end, pPr.end)}`;
  }

  return `${document.text(pPr.start, rPr.start)}${document.text(rPr.start, rPr.closeStart)}${marker}${document.text(rPr.closeStart, rPr.end)}${document.text(rPr.end, pPr.end)}`;
}

function rowProperties(row: Row, part: string, session: PatchSession, context: PatchContext): string {
  const document = session.pkg.xml(part);
  let result = '';
  let trPr: XmlElement | undefined;

  for (const child of row.el.children) {
    if (child.kind !== 'element' || child.ns !== NS.w) continue;

    if (child.local === 'trPr') trPr = child;

    if (child.local === 'trPr' || child.local === 'tblPrEx') result += document.text(child.start, child.end);
  }

  if (!context.tracked) return result;

  const marker = revisionTag('ins', session.allocateAnnotationId(), context);

  if (trPr === undefined) return `${result}<w:trPr>${marker}</w:trPr>`;

  const original = document.text(trPr.start, trPr.end);

  const properties = trPr.openEnd === trPr.closeStart
    ? `${document.text(trPr.start, trPr.openEnd).replace(/\/>$/u, '>')}${marker}</${trPr.name}>`
    : `${document.text(trPr.start, trPr.closeStart)}${marker}${document.text(trPr.closeStart, trPr.end)}`;

  return result.replace(original, properties);
}

function runProperties(paragraph: Paragraph, session: PatchSession): string {
  const document = session.pkg.xml(paragraph.part);
  const pending = [paragraph.el];

  while (pending.length > 0) {
    const element = pending.pop();

    if (element === undefined) continue;

    if (element.ns === NS.w && element.local === 'r') {
      const properties = elementChild(element, 'rPr');

      if (properties !== undefined) return document.text(properties.start, properties.end);
    }

    for (let index = element.children.length - 1; index >= 0; index -= 1) {
      const child = element.children[index];

      if (child?.kind === 'element') pending.push(child);
    }
  }

  return '';
}

function paragraphProperties(paragraph: Paragraph, session: PatchSession): string {
  const properties = elementChild(paragraph.el, 'pPr');

  return properties === undefined ? '' : session.pkg.xml(paragraph.part).text(properties.start, properties.end);
}

function markupText(text: string): string {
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

function paragraphOpenTag(part: string, session: PatchSession): string {
  if (!session.hasRootNamespace(part, 'w14', NS.w14)) return '<w:p>';

  const paraId = session.allocateParaId();
  const textId = session.allocateTextId();

  return `<w:p w14:paraId="${paraId}" w14:textId="${textId}">`;
}

function insertParagraph(text: string, template: Paragraph | undefined, part: string, session: PatchSession, context: PatchContext): string {
  const pPr = template === undefined ? '' : paragraphProperties(template, session);
  const rPr = template === undefined ? '' : runProperties(template, session);
  let paragraphPr = pPr;
  let run = '';

  if (context.tracked) {
    if (template === undefined) {
      const marker = revisionTag('ins', session.allocateAnnotationId(), context);
      paragraphPr = `<w:pPr><w:rPr>${marker}</w:rPr></w:pPr>`;
    } else paragraphPr = paragraphMarkProperties(template, session, context);

    const markup = markupText(text);

    if (markup.length > 0) run = `${revisionTag('ins', session.allocateAnnotationId(), context).replace(/\/>$/u, '>')}<w:r>${rPr}${markup}</w:r></w:ins>`;
  } else if (text.length > 0) run = `<w:r>${rPr}${markupText(text)}</w:r>`;

  return `${paragraphOpenTag(part, session)}${paragraphPr}${run}</w:p>`;
}

function insertRowAnchor(op: InsertRowOp): InsertRowAnchor {
  if (op.after !== undefined && op.before !== undefined) throw new DocxError('USAGE', `${operationName(op)} must specify only one of after or before`);

  if (op.after !== undefined) return { loc: op.after, before: false };

  if (op.before !== undefined) return { loc: op.before, before: true };

  throw new DocxError('USAGE', `${operationName(op)} requires an after or before row locator`);
}

function templateParagraph(cell: Cell): Paragraph | undefined {
  for (const block of cell.blocks) {
    if (block.kind === 'p') return block;
  }

  return undefined;
}

function templateCellProperties(cell: Cell, part: string, session: PatchSession): string {
  const properties = elementChild(cell.el, 'tcPr');

  return properties === undefined ? '' : session.pkg.xml(part).text(properties.start, properties.end);
}


function insertRow(
  session: PatchSession,
  op: InsertRowOp,
  index: number,
  context: PatchContext,
): AppliedOp {
  const target = session.target;
  const anchor = insertRowAnchor(op);
  const tableResult = resolveLocator(target, op.table);
  const anchorResult = resolveLocator(target, anchor.loc);

  if (tableResult.kind !== 'table' || anchorResult.kind !== 'row' || anchorResult.table.loc !== tableResult.table.loc || anchorResult.table.part !== tableResult.table.part) {
    throw new DocxError('USAGE', `${operationName(op)} requires a table and an anchor row in that table`);
  }

  const templateResult = op.template === undefined ? anchorResult : resolveLocator(target, op.template);

  if (templateResult.kind !== 'row' || templateResult.table.part !== tableResult.table.part) {
    throw new DocxError('USAGE', `${operationName(op)} template must identify a row in the target document part`);
  }

  const template = templateResult.row;

  if (op.cells.length !== template.cells.length) {
    throw new DocxError('USAGE', `${operationName(op)} has ${op.cells.length} cell values; template row ${template.loc} has ${template.cells.length} physical cells`);
  }

  const effective = effectiveContext(op, context);
  session.requireWordNamespace(tableResult.table.part);
  let cellXml = '';

  for (const [cellIndex, cell] of template.cells.entries()) {
    const text = op.cells[cellIndex] ?? '';

    cellXml += `<w:tc>${templateCellProperties(cell, tableResult.table.part, session)}${insertParagraph(text, templateParagraph(cell), tableResult.table.part, session, effective)}</w:tc>`;
  }

  const properties = rowProperties(template, tableResult.table.part, session, effective);
  const rowXml = `<w:tr>${properties}${cellXml}</w:tr>`;
  const position = anchor.before ? anchorResult.row.el.start : anchorResult.row.el.end;
  session.addSplices(tableResult.table.part, [{ start: position, end: position, insert: rowXml }], index, operationName(op));

  return { index, op, touched: [anchor.loc, op.table] };
}

function gridStart(row: Row, cellIndex: number): number {
  let start = 0;

  for (let index = 0; index < cellIndex; index += 1) start += row.cells[index]?.gridSpan ?? 1;

  return start;
}

function cellAtGridPosition(row: Row, position: number): Cell | undefined {
  let start = 0;

  for (const cell of row.cells) {
    if (position >= start && position < start + cell.gridSpan) return cell;

    start += cell.gridSpan;
  }

  return undefined;
}

function continuedRows(table: Table, row: Row, cellIndex: number): Row[] {
  const sourceCell = row.cells[cellIndex];

  if (sourceCell === undefined || sourceCell.vMerge !== 'restart') return [];

  const position = gridStart(row, cellIndex);
  const result: Row[] = [];
  const rowIndex = table.rows.indexOf(row);

  for (let index = rowIndex + 1; index < table.rows.length; index += 1) {
    const next = table.rows[index];

    if (next === undefined) break;

    const continuation = cellAtGridPosition(next, position);

    if (continuation?.vMerge !== 'continue' || continuation.gridSpan !== sourceCell.gridSpan || gridStart(next, next.cells.indexOf(continuation)) !== position) break;

    result.push(next);
  }

  return result;
}

function rowDeleteSplice(row: Row, part: string, session: PatchSession, context: PatchContext): Splice {
  const document = session.pkg.xml(part);
  const marker = revisionTag('del', session.allocateAnnotationId(), context);
  const trPr = elementChild(row.el, 'trPr');

  if (trPr === undefined) return { start: row.el.openEnd, end: row.el.openEnd, insert: `<w:trPr>${marker}</w:trPr>` };


  if (trPr.openEnd === trPr.closeStart) {
    return {
      start: trPr.start,
      end: trPr.end,
      insert: `${document.text(trPr.start, trPr.openEnd).replace(/\/>$/u, '>')}${marker}</${trPr.name}>`,
    };
  }

  return { start: trPr.closeStart, end: trPr.closeStart, insert: marker };
}

function deleteRow(
  session: PatchSession,
  op: DeleteRowOp,
  index: number,
  context: PatchContext,
  ops: readonly Op[],
): AppliedOp {
  const result = resolveLocator(session.target, op.loc);

  if (result.kind !== 'row') throw new DocxError('USAGE', `${operationName(op)} locator must identify a table row`);


  const deleted = new Set<Row>();

  for (const candidate of ops) {
    if (candidate.op !== 'deleteRow') continue;

    const deletion = resolveLocator(session.target, candidate.loc);

    if (deletion.kind === 'row') deleted.add(deletion.row);
  }

  for (let cellIndex = 0; cellIndex < result.row.cells.length; cellIndex += 1) {
    for (const continuation of continuedRows(result.table, result.row, cellIndex)) {
      if (!deleted.has(continuation)) {
        throw new DocxError('ANCHOR_AMBIGUOUS', `${operationName(op)} cannot delete ${op.loc}: its vertical merge continues in ${continuation.loc}; delete every continued row in the same plan`);
      }
    }
  }

  const effective = effectiveContext(op, context);

  if (effective.tracked) session.requireWordNamespace(result.table.part);

  const splice = effective.tracked
    ? rowDeleteSplice(result.row, result.table.part, session, effective)
    : { start: result.row.el.start, end: result.row.el.end, insert: '' };

  session.addSplices(result.table.part, [splice], index, operationName(op));

  return { index, op, touched: [op.loc] };
}

function editsForReplacement(before: string, after: string, index: number, name: string, tracked: boolean): TextEdit[] {
  const result: TextEdit[] = [];
  let offset = 0;
  let pendingStart: number | undefined;
  let pendingEnd = 0;
  let pendingText = '';

  const flush = (): void => {
    if (pendingStart === undefined) return;

    result.push({ start: pendingStart, end: pendingEnd, text: pendingText, opIndex: index, opName: name, tracked });
    pendingStart = undefined;
    pendingText = '';
  };

  for (const item of wordDiff(before, after)) {
    if (item.op === 'eq') {
      flush();
      offset += item.text.length;
      continue;
    }

    if (pendingStart === undefined) {
      pendingStart = offset;
      pendingEnd = offset;
    }

    if (item.op === 'del') {
      offset += item.text.length;
      pendingEnd = offset;
    } else pendingText += item.text;
  }

  flush();

  return result;
}

function paragraphMarkDelete(paragraph: Paragraph, session: PatchSession, context: PatchContext): Splice {
  const document = session.pkg.xml(paragraph.part);
  const marker = revisionTag('del', session.allocateAnnotationId(), context);
  const pPr = elementChild(paragraph.el, 'pPr');

  if (pPr === undefined) return { start: paragraph.el.openEnd, end: paragraph.el.openEnd, insert: `<w:pPr><w:rPr>${marker}</w:rPr></w:pPr>` };

  const rPr = elementChild(pPr, 'rPr');

  if (rPr === undefined) {
    if (pPr.openEnd === pPr.closeStart) {
      return { start: pPr.start, end: pPr.end, insert: `${document.text(pPr.start, pPr.openEnd).replace(/\/>$/u, '>')}<w:rPr>${marker}</w:rPr></${pPr.name}>` };
    }

    return { start: pPr.closeStart, end: pPr.closeStart, insert: `<w:rPr>${marker}</w:rPr>` };
  }

  if (rPr.openEnd === rPr.closeStart) {
    return { start: rPr.start, end: rPr.end, insert: `${document.text(rPr.start, rPr.openEnd).replace(/\/>$/u, '>')}${marker}</${rPr.name}>` };
  }

  return { start: rPr.closeStart, end: rPr.closeStart, insert: marker };
}

function cellParagraphs(cell: Cell, op: SetCellOp): Paragraph[] {
  const paragraphs: Paragraph[] = [];

  for (const block of cell.blocks) {
    if (block.kind !== 'p') throw new DocxError('ANCHOR_AMBIGUOUS', `${operationName(op)} cannot replace text in a cell containing a nested table`);

    paragraphs.push(block);
  }

  return paragraphs;
}

function emptyCellParagraph(text: string, part: string, session: PatchSession, context: PatchContext): string {
  const markup = markupText(text);
  let pPr = '';
  let content = '';

  if (context.tracked) {
    const mark = revisionTag('ins', session.allocateAnnotationId(), context);
    pPr = `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`;

    if (markup.length > 0) content = `${revisionTag('ins', session.allocateAnnotationId(), context).replace(/\/>$/u, '>')}<w:r>${markup}</w:r></w:ins>`;
  } else if (markup.length > 0) content = `<w:r>${markup}</w:r>`;

  return `${paragraphOpenTag(part, session)}${pPr}${content}</w:p>`;
}

function setCell(session: PatchSession, op: SetCellOp, index: number, context: PatchContext): AppliedOp {
  const result = resolveLocator(session.target, op.loc);

  if (result.kind !== 'cell') throw new DocxError('USAGE', `${operationName(op)} locator must identify a table cell`);


  const effective = effectiveContext(op, context);
  session.requireWordNamespace(result.table.part);
  const paragraphs = cellParagraphs(result.cell, op);
  const first = paragraphs[0];

  if (first === undefined) {
    const document = session.pkg.xml(result.table.part);
    const cell = result.cell.el;
    const insertion = emptyCellParagraph(op.text, result.table.part, session, effective);


    if (cell.openEnd === cell.closeStart) {
      const opening = document.text(cell.start, cell.openEnd).replace(/\/>$/u, '>');
      session.addSplices(result.table.part, [{ start: cell.start, end: cell.end, insert: `${opening}${insertion}</${cell.name}>` }], index, operationName(op));
    } else session.addSplices(result.table.part, [{ start: cell.closeStart, end: cell.closeStart, insert: insertion }], index, operationName(op));

    return { index, op, touched: [op.loc] };
  }

  const splices: Splice[] = [];
  const edits = editsForReplacement(first.text('accepted'), op.text, index, operationName(op), effective.tracked);

  for (const splice of rewriteParagraph(first, edits, effective, session)) splices.push(splice);

  for (let paragraphIndex = 1; paragraphIndex < paragraphs.length; paragraphIndex += 1) {
    const paragraph = paragraphs[paragraphIndex];

    if (paragraph === undefined) continue;

    if (effective.tracked) {
      const text = paragraph.text('accepted');

      const deleteEdits: TextEdit[] = text.length === 0 ? [] : [{
        start: 0,
        end: text.length,
        text: '',
        opIndex: index,
        opName: operationName(op),
        tracked: true,
      }];

      for (const splice of rewriteParagraph(paragraph, deleteEdits, effective, session)) splices.push(splice);

      splices.push(paragraphMarkDelete(paragraph, session, effective));
    } else splices.push({ start: paragraph.el.start, end: paragraph.el.end, insert: '' });
  }

  session.addSplices(result.table.part, splices, index, operationName(op));

  return { index, op, touched: [op.loc] };
}

export function applyTableOp(
  session: PatchSession,
  op: TableOp,
  index: number,
  context: PatchContext,
  source: DocModel | undefined,
  ops: readonly Op[],
): AppliedOp {
  void source;

  if (op.op === 'insertRow') return insertRow(session, op, index, context);

  if (op.op === 'deleteRow') return deleteRow(session, op, index, context, ops);

  return setCell(session, op, index, context);
}
