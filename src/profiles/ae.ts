import type { Block, Cell, DocModel, Paragraph, Row, Table, View } from '../model/types.ts';
import type { Profile, Requirement } from './types.ts';

interface RequirementHeading {
  readonly id: string;
  readonly variant: string | undefined;
  readonly start: number;
}

interface TableHeader {
  readonly row: number;
  readonly column: number;
}

interface HeaderMatch {
  readonly column: number;
  readonly supported: boolean;
}

const HEADER_SCAN_LIMIT = 5;

const IDENTITY_KEYS: readonly string[] = [
  'MX_NAME',
  'objectId',
  'cdmObjectId',
  'MX_TITLE',
  'MX_TYPE',
  'vault',
];

const NAME_HEADERS = new Set([
  'internal signal name',
  'internal signal name fv',
  'signal name',
  'signal name fv',
  'parameter name',
  'parameter',
]);

const SUPPORT_HEADERS = new Set([
  'can message',
  'can signal',
  'description',
  'destination',
  'fv',
  'pin',
  'possible states',
  'range',
  'range values',
  'repl value',
  'required accuracy',
  'required range',
  'source',
  'unit',
  'source destination',
  'value',
  'values',
  'parameter value',
]);

const tableHeaders = new WeakMap<Table, TableHeader | undefined>();

// NBSP and tabs compare as ordinary spaces; paragraph text keeps its original tabs.
function normalize(text: string): string {
  return text.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
}

function heading(text: string, start: number): RequirementHeading | undefined {
  const match = /^\s*(AER\d+_\d+)(?:_([A-Za-z][A-Za-z0-9]*))?(?=\s|$)/i.exec(text);

  if (!match) return undefined;

  const id = match[1];

  if (id === undefined) return undefined;

  return {
    id,
    variant: match[2],
    start,
  };
}

function lastModified(text: string): string | undefined {
  const normalized = normalize(text);
  const match = /^Last\s+Modified\s+in\s+(TW\d{4})\b/i.exec(normalized);

  return match?.[1];
}

function addRequirement(
  output: Requirement[],
  paragraphs: readonly Paragraph[],
  start: RequirementHeading,
  end: number,
  modified: string | undefined,
): void {
  const selected = paragraphs.slice(start.start, end + 1);
  const firstParagraph = paragraphs[start.start];
  const lastParagraph = selected[selected.length - 1];

  if (!firstParagraph || !lastParagraph) return;

  output.push({
    id: start.id,
    variant: start.variant,
    context: /(?:^|:)t\d+:r\d+:c\d+:/.test(firstParagraph.loc) ? 'table' : 'body',
    startLoc: firstParagraph.loc,
    endLoc: lastParagraph.loc,
    lastModified: modified,
    text(view: View): string {
      const parts: string[] = [];

      for (const paragraph of selected) parts.push(paragraph.text(view));

      return parts.join('\n');
    },
  });
}

function collectRequirementContent(
  blocks: readonly Block[],
  paragraphs: Paragraph[],
  interfaceParagraphs: Set<string>,
  insideInterfaceTable: boolean,
): void {
  for (const block of blocks) {
    if (block.kind === 'p') {
      paragraphs.push(block);

      if (insideInterfaceTable) interfaceParagraphs.add(block.loc);

      continue;
    }

    const nestedInInterface = insideInterfaceTable || findTableHeader(block) !== undefined;

    for (const row of block.rows) {
      for (const cell of row.cells) {
        collectRequirementContent(cell.blocks, paragraphs, interfaceParagraphs, nestedInInterface);
      }
    }
  }
}

function findRequirements(model: DocModel, view: View): readonly Requirement[] {
  const paragraphs: Paragraph[] = [];
  const interfaceParagraphs = new Set<string>();

  for (const story of model.stories) {
    if (story.kind !== 'body') continue;

    collectRequirementContent(story.blocks, paragraphs, interfaceParagraphs, false);
  }

  const requirements: Requirement[] = [];
  let current: RequirementHeading | undefined;
  let end = -1;

  for (let index = 0; index < paragraphs.length; index += 1) {
    const paragraph = paragraphs[index];

    if (!paragraph) continue;

    const parsedHeading = interfaceParagraphs.has(paragraph.loc) ? undefined : heading(paragraph.text(view), index);

    if (parsedHeading) {
      if (current) addRequirement(requirements, paragraphs, current, Math.max(current.start, index - 1), undefined);
      current = parsedHeading;
      end = index;
    } else if (current) {
      end = index;
    }

    if (!current) continue;

    const modified = lastModified(paragraph.text(view));

    if (modified) {
      addRequirement(requirements, paragraphs, current, end, modified);
      current = undefined;
      end = -1;
    }
  }

  if (current) addRequirement(requirements, paragraphs, current, end, undefined);

  const tableIds = new Set<string>();

  for (const requirement of requirements) if (requirement.context === 'table') tableIds.add(requirement.id);

  return requirements.filter((requirement) => requirement.context === 'table' || !tableIds.has(requirement.id));
}

function normalizedHeader(text: string): string {
  return normalize(text).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function rowHeader(row: Row): HeaderMatch {
  let columnOffset = 0;
  let nameColumn = -1;
  let parameterColumn = -1;
  let supported = false;

  for (const cell of row.cells) {
    const header = normalizedHeader(cell.text('original'));

    if (NAME_HEADERS.has(header)) {
      if (header.startsWith('parameter')) parameterColumn = columnOffset;
      else nameColumn = columnOffset;
    }

    if (SUPPORT_HEADERS.has(header)) supported = true;
    columnOffset += cell.gridSpan;
  }

  return {
    column: parameterColumn >= 0 ? parameterColumn : nameColumn,
    supported,
  };
}

function findTableHeader(table: Table): TableHeader | undefined {
  if (tableHeaders.has(table)) return tableHeaders.get(table);

  const scanEnd = Math.min(table.rows.length, HEADER_SCAN_LIMIT);
  let found: TableHeader | undefined;

  for (let index = 0; index < scanEnd; index += 1) {
    const row = table.rows[index];

    if (!row) continue;

    const header = rowHeader(row);

    if (header.column < 0 || !header.supported) continue;

    found = { row: index, column: header.column };
    break;
  }

  tableHeaders.set(table, found);

  return found;
}

function cellAtColumn(row: Row, column: number): Cell | undefined {
  let columnOffset = 0;

  for (const cell of row.cells) {
    const columnEnd = columnOffset + cell.gridSpan;

    if (column >= columnOffset && column < columnEnd) return cell;

    columnOffset = columnEnd;
  }

  return undefined;
}

function cleanRowKey(text: string): string | undefined {
  let key = normalize(text);
  const annotations = [key.indexOf('('), key.indexOf('[')];
  const label = /\s+(?:RTDB\s+name|CAN:|FID:)/i.exec(key);

  if (label) annotations.push(label.index);

  const internalName = /\s+[A-Za-z][A-Za-z0-9]*_[A-Za-z0-9_]+$/.exec(key);

  if (internalName) annotations.push(internalName.index);

  let end = key.length;

  for (const index of annotations) {
    if (index >= 0 && index < end) end = index;
  }

  key = key.slice(0, end).trim();

  return key || undefined;
}

const ae: Profile = {
  name: 'ae',
  normalize,
  rowKey(table: Table, row: Row, view: View): string | undefined {
    const header = findTableHeader(table);

    if (!header) return undefined;

    const rowIndex = table.rows.indexOf(row);

    if (rowIndex <= header.row) return undefined;

    const cell = cellAtColumn(row, header.column);

    if (!cell) return undefined;

    let text = cell.text(view);

    if (cell.vMerge === 'continue') {
      let sourceCell: Cell | undefined;

      for (let previousIndex = rowIndex - 1; previousIndex > header.row; previousIndex -= 1) {
        const previousRow = table.rows[previousIndex];

        if (!previousRow) continue;

        const previousCell = cellAtColumn(previousRow, header.column);

        if (!previousCell) return undefined;

        if (previousCell.vMerge === 'continue') continue;

        if (previousCell.vMerge !== 'restart') return undefined;

        sourceCell = previousCell;
        break;
      }

      if (!sourceCell) return undefined;

      text = sourceCell.text(view);
    }

    return cleanRowKey(text);
  },
  requirements(model: DocModel, view: View): readonly Requirement[] {
    return findRequirements(model, view);
  },
  identity(model: DocModel): ReadonlyMap<string, string> {
    const identity = new Map<string, string>();

    for (const key of IDENTITY_KEYS) {
      const value = model.metadata.custom.get(key);

      if (value !== undefined) identity.set(key, value);
    }

    return identity;
  },
};

export default ae;
