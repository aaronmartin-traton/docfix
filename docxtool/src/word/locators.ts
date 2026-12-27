import { DocxError } from '../errors.ts';
import type { Block, DocModel, Story } from '../model/types.ts';
import type { ComHints } from './types.ts';

export type ComHintResolution =
  | { readonly supported: true; readonly hint: ComHints }
  | { readonly supported: false; readonly reason: string };

interface BodyPositions {
  /** Paragraph locator → 0-based index in Word's `Document.Paragraphs`. */
  readonly paragraphs: ReadonlyMap<string, number>;
  /** Top-level table locator → 0-based index in Word's `Document.Tables`. */
  readonly tables: ReadonlyMap<string, number>;
}

interface PositionBuilder {
  readonly paragraphs: Map<string, number>;
  readonly tables: Map<string, number>;
  paragraphsSeen: number;
  tablesSeen: number;
}

const positionCache = new WeakMap<DocModel, BodyPositions>();

function collectPositions(blocks: readonly Block[], builder: PositionBuilder, topLevel: boolean): void {
  for (const block of blocks) {
    if (block.kind === 'p') {
      builder.paragraphs.set(block.loc, builder.paragraphsSeen);
      builder.paragraphsSeen += 1;
      continue;
    }

    if (topLevel) {
      builder.tables.set(block.loc, builder.tablesSeen);
      builder.tablesSeen += 1;
    }

    for (const row of block.rows) {
      for (const cell of row.cells) collectPositions(cell.blocks, builder, false);
      // Word lists each row's end-of-row mark as its own entry in `Document.Paragraphs`.
      builder.paragraphsSeen += 1;
    }
  }
}

/**
 * Word counts body paragraphs in document order, including paragraphs inside table cells, nested
 * tables and one end-of-row mark per table row, while `Document.Tables` holds only top-level
 * tables. Locators number paragraphs per container, so both spaces have to be rebuilt here.
 */
function bodyPositions(model: DocModel): BodyPositions {
  const cached = positionCache.get(model);

  if (cached !== undefined) return cached;
  const body = model.stories.find((story: Story) => story.kind === 'body');

  if (body === undefined) throw new DocxError('CORRUPT_ZIP', 'Document has no body story.');

  const builder: PositionBuilder = {
    paragraphs: new Map<string, number>(),
    tables: new Map<string, number>(),
    paragraphsSeen: 0,
    tablesSeen: 0,
  };

  collectPositions(body.blocks, builder, true);
  const positions = { paragraphs: builder.paragraphs, tables: builder.tables };

  positionCache.set(model, positions);

  return positions;
}

function numericSuffix(loc: string, pattern: RegExp): number | undefined {
  const match = pattern.exec(loc);

  if (match === null) return undefined;
  const value = Number(match[1]);

  return Number.isSafeInteger(value) ? value : undefined;
}

/** Resolves one op locator into 0-based COM indices, or explains why COM apply cannot use it. */
export function resolveComHints(model: DocModel, loc: string): ComHintResolution {
  const normalized = loc.startsWith('body:') ? loc.slice('body:'.length) : loc;
  const positions = bodyPositions(model);

  if (/^t\d+$/u.test(normalized)) {
    const tableIndex = positions.tables.get(normalized);

    if (tableIndex === undefined) return { supported: false, reason: `${loc} is not a top-level body table` };

    return { supported: true, hint: { tableIndex } };
  }

  if (/^t\d+:r\d+$/u.test(normalized)) {
    const tableIndex = positions.tables.get(normalized.slice(0, normalized.indexOf(':')));
    const rowIndex = numericSuffix(normalized, /:r(\d+)$/u);

    if (tableIndex === undefined) return { supported: false, reason: `${loc} is not a row of a top-level body table` };

    if (rowIndex === undefined) return { supported: false, reason: `${loc} has no row index` };

    return { supported: true, hint: { tableIndex, rowIndex } };
  }

  if (/^t\d+:r\d+:c\d+$/u.test(normalized)) {
    const tableIndex = positions.tables.get(normalized.slice(0, normalized.indexOf(':')));
    const rowIndex = numericSuffix(normalized, /:r(\d+):c\d+$/u);
    const cellIndex = numericSuffix(normalized, /:c(\d+)$/u);

    if (tableIndex === undefined) return { supported: false, reason: `${loc} is not a cell of a top-level body table` };

    if (rowIndex === undefined || cellIndex === undefined) return { supported: false, reason: `${loc} has no row and cell index` };

    return { supported: true, hint: { tableIndex, rowIndex, cellIndex } };
  }

  const block = model.block(normalized);

  if (block === undefined || block.kind !== 'p') {
    return { supported: false, reason: `${loc} is not a paragraph in the body story` };
  }

  const paragraphIndex = positions.paragraphs.get(normalized);

  if (paragraphIndex === undefined) return { supported: false, reason: `${loc} is not a paragraph in the body story` };

  return { supported: true, hint: { paragraphIndex } };
}

/** 0-based index in Word's `Document.Comments` for a docxtool comment id. */
export function commentComIndex(model: DocModel, commentId: string): number {
  for (let index = 0; index < model.comments.length; index += 1) {
    if (model.comments[index]?.id === commentId) return index;
  }

  throw new DocxError('ANCHOR_NOT_FOUND', `Comment ${commentId} does not exist in the document.`);
}
