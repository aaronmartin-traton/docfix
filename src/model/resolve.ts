import { DocxError } from '../errors.ts';
import type { Block, Cell, DocModel, Paragraph, Row, Table } from './types.ts';

export type Resolved =
  | { readonly kind: 'paragraph'; readonly paragraph: Paragraph }
  | { readonly kind: 'table'; readonly table: Table }
  | { readonly kind: 'row'; readonly table: Table; readonly row: Row }
  | { readonly kind: 'cell'; readonly table: Table; readonly row: Row; readonly cell: Cell }
  | { readonly kind: 'range'; readonly blocks: readonly Block[] };

interface ParagraphLocation {
  readonly container: string;
  readonly index: number;
}

function paragraphLocation(loc: string): ParagraphLocation | undefined {
  const match = /^(.*?p)(\d+)$/u.exec(loc);
  const container = match?.[1];
  const indexText = match?.[2];

  if (container === undefined || indexText === undefined) return undefined;
  const index = Number(indexText);

  if (!Number.isSafeInteger(index)) return undefined;

  return { container, index };
}

function rangeLocations(loc: string): { readonly first: ParagraphLocation; readonly last: ParagraphLocation } | undefined {
  const separator = loc.indexOf('..');

  if (separator < 0 || separator !== loc.lastIndexOf('..')) return undefined;

  const first = paragraphLocation(loc.slice(0, separator));

  if (first === undefined) return undefined;

  const lastText = loc.slice(separator + 2);
  const shorthand = /^p(\d+)$/u.exec(lastText)?.[1];
  let last = paragraphLocation(lastText);

  if (shorthand !== undefined) {
    const index = Number(shorthand);

    if (!Number.isSafeInteger(index)) return undefined;

    last = { container: first.container, index };
  }

  if (last === undefined || first.container !== last.container || first.index > last.index) return undefined;

  return { first, last };
}

function blockAt(blocks: readonly Block[], loc: string): Block | undefined {
  for (const block of blocks) {
    if (block.loc === loc) return block;

    if (block.kind !== 'tbl') continue;

    for (const row of block.rows) {
      for (const cell of row.cells) {
        const nested = blockAt(cell.blocks, loc);

        if (nested !== undefined) return nested;
      }
    }
  }

  return undefined;
}

function rangeAt(blocks: readonly Block[], loc: string): readonly Block[] | undefined {
  const range = rangeLocations(loc);

  if (range === undefined) return undefined;

  const firstLoc = `${range.first.container}${range.first.index}`;
  const lastLoc = `${range.last.container}${range.last.index}`;
  let firstIndex = -1;
  let lastIndex = -1;

  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index];

    if (block?.kind !== 'p') continue;

    if (block.loc === firstLoc) firstIndex = index;

    if (block.loc === lastLoc) lastIndex = index;
  }

  if (firstIndex < 0 || lastIndex < firstIndex) return undefined;

  const first = blocks[firstIndex];
  const last = blocks[lastIndex];

  if (first?.kind !== 'p' || last?.kind !== 'p') return undefined;

  if (paragraphLocation(first.loc)?.container !== range.first.container) return undefined;

  if (paragraphLocation(last.loc)?.container !== range.last.container) return undefined;

  return blocks.slice(firstIndex, lastIndex + 1);
}

function nestedRange(blocks: readonly Block[], loc: string): readonly Block[] | undefined {
  const direct = rangeAt(blocks, loc);

  if (direct !== undefined) return direct;

  for (const block of blocks) {
    if (block.kind !== 'tbl') continue;

    for (const row of block.rows) {
      for (const cell of row.cells) {
        const nested = nestedRange(cell.blocks, loc);

        if (nested !== undefined) return nested;
      }
    }
  }

  return undefined;
}

function rowOrCellAt(model: DocModel, loc: string, bodyOnly: boolean): Resolved | undefined {
  const match = /^(.*):r(\d+)(?::c(\d+))?$/u.exec(loc);
  const tableLoc = match?.[1];
  const rowText = match?.[2];
  const cellText = match?.[3];

  if (tableLoc === undefined || rowText === undefined) return undefined;

  const table = blockAtStories(model, tableLoc, bodyOnly);

  if (table?.kind !== 'tbl') return undefined;

  const rowIndex = Number(rowText);
  const row = table.rows[rowIndex];

  if (!Number.isSafeInteger(rowIndex) || row?.loc !== `${tableLoc}:r${rowIndex}`) return undefined;

  if (cellText === undefined) return { kind: 'row', table, row };

  const cellIndex = Number(cellText);
  const cell = row.cells[cellIndex];

  if (!Number.isSafeInteger(cellIndex) || cell?.loc !== `${row.loc}:c${cellIndex}`) return undefined;

  return { kind: 'cell', table, row, cell };
}

function blockAtStories(model: DocModel, loc: string, bodyOnly: boolean): Block | undefined {
  for (const story of model.stories) {
    if (bodyOnly && story.kind !== 'body') continue;
    const block = blockAt(story.blocks, loc);

    if (block !== undefined) return block;
  }

  return undefined;
}

function rangeAtStories(model: DocModel, loc: string, bodyOnly: boolean): readonly Block[] | undefined {
  for (const story of model.stories) {
    if (bodyOnly && story.kind !== 'body') continue;
    const range = nestedRange(story.blocks, loc);

    if (range !== undefined) return range;
  }

  return undefined;
}

export function resolveLocator(model: DocModel, loc: string): Resolved {
  const bodyOnly = loc.startsWith('body:');
  const normalized = bodyOnly ? loc.slice('body:'.length) : loc;
  const block = blockAtStories(model, normalized, bodyOnly);

  if (block?.kind === 'p') return { kind: 'paragraph', paragraph: block };

  if (block?.kind === 'tbl') return { kind: 'table', table: block };

  const rowOrCell = rowOrCellAt(model, normalized, bodyOnly);

  if (rowOrCell !== undefined) return rowOrCell;

  const range = rangeAtStories(model, normalized, bodyOnly);

  if (range !== undefined) return { kind: 'range', blocks: range };

  throw new DocxError('ANCHOR_NOT_FOUND', `Locator "${loc}" was not found.`);
}
