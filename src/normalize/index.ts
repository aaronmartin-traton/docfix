import { applySplices, NS } from '../xml/index.ts';
import type { Splice, XmlAttr, XmlDocument, XmlElement } from '../xml/types.ts';
import type { DocModel, Table } from '../model/types.ts';
import type { Profile, Requirement } from '../profiles/types.ts';

const encoder = new TextEncoder();
const decoder = new TextDecoder();

/** AE99974 formatting constants: single-column requirement table, 9360 dxa (6.5 inches at 1440 dxa/inch). */
const REQ_TABLE_WIDTH = 9360;
const REQ_TABLE_BORDER = 4;
const REQ_CELL_MARGIN_LEFT = 108;
const REQ_CELL_MARGIN_RIGHT = 108;
const REQ_CELL_MARGIN_TOP = 0;
const REQ_CELL_MARGIN_BOTTOM = 0;
const REQ_SPACING_AFTER = 240;

/** Result of normalizing a single requirement table. */
export interface NormalizedRequirement {
  readonly tableLoc: string;
  readonly reqId: string;
  readonly changes: readonly string[];
}

/** A requirement table that was skipped because its structure is not safely normalizable. */
export interface SkippedRequirement {
  readonly tableLoc: string;
  readonly reqId: string;
  readonly reason: string;
}

/** Summary of a normalization run. */
export interface NormalizeReport {
  readonly normalized: readonly NormalizedRequirement[];
  readonly skipped: readonly SkippedRequirement[];
  /** Whether the document was actually modified. */
  readonly changed: boolean;
}

/** Result of a normalization run: report + splices to apply. */
export interface NormalizeResult {
  readonly report: NormalizeReport;
  readonly splices: Splice[];
}

/** Target formatting properties for AE99974-style requirement tables. */
interface TargetFormat {
  readonly tableWidth: number;
  readonly tableBorder: number;
  readonly cellMarginLeft: number;
  readonly cellMarginRight: number;
  readonly cellMarginTop: number;
  readonly cellMarginBottom: number;
  readonly spacingAfter: number;
  /** When true, explicit table widths (w:type="dxa") are preserved. Only auto-width tables get the target. */
  readonly preserveWidths: boolean;
  /** When true, paragraph spacing after the last paragraph in a requirement cell is normalized. */
  readonly applySpacing: boolean;
}

const DEFAULT_TARGET: TargetFormat = {
  tableWidth: REQ_TABLE_WIDTH,
  tableBorder: REQ_TABLE_BORDER,
  cellMarginLeft: REQ_CELL_MARGIN_LEFT,
  cellMarginRight: REQ_CELL_MARGIN_RIGHT,
  cellMarginTop: REQ_CELL_MARGIN_TOP,
  cellMarginBottom: REQ_CELL_MARGIN_BOTTOM,
  spacingAfter: REQ_SPACING_AFTER,
  preserveWidths: true,
  applySpacing: false,
};

/**
 * Find the table loc for a requirement by matching the requirement's startLoc
 * to the table that contains it.
 */
function findTableForRequirement(model: DocModel, req: Requirement): Table | undefined {
  // Walk the story blocks to find the table containing the requirement's start paragraph.
  for (const story of model.stories) {
    if (story.kind !== 'body') continue;

    for (const block of story.blocks) {
      if (block.kind === 'tbl') {
        // Check if any paragraph in this table has the requirement's startLoc prefix.
        const contains = block.rows.some(row => row.cells.some(cell =>
          cell.blocks.some(b => b.kind === 'p' && b.loc === req.startLoc),
        ));

        if (contains) return block;
      }
    }
  }

  return undefined;
}

/** Check whether a table is a safe single-cell requirement table. */
function isSafeRequirementTable(table: Table): string | undefined {
  // Must have exactly one row with exactly one cell.
  if (table.rows.length !== 1) return `expected 1 row, found ${table.rows.length}`;

  const row = table.rows[0];

  if (row === undefined) return 'row missing';

  if (row.cells.length !== 1) return `expected 1 cell, found ${row.cells.length}`;

  const cell = row.cells[0];

  if (cell === undefined) return 'cell missing';

  // Must not contain nested tables.
  for (const block of cell.blocks) {
    if (block.kind === 'tbl') return 'contains nested table';
  }

  // Must not have vMerge on the cell.
  if (cell.vMerge !== undefined) return `cell has vMerge (${cell.vMerge})`;

  return undefined;
}

/** Get the tblPr element for a table. */
function getTblPr(table: Table): XmlElement | undefined {
  for (const child of table.el.children) {
    if (child.kind === 'element' && child.ns === NS.w && child.local === 'tblPr') return child;
  }

  return undefined;
}

/** Get a numeric attribute value from an XML element. */
function numAttr(el: XmlElement, local: string, ns?: string): number | undefined {
  for (const attr of el.attrs) {
    if (attr.local === local && (ns === undefined || attr.ns === ns)) {
      const value = Number(attr.value);

      return Number.isFinite(value) ? value : undefined;
    }
  }

  return undefined;
}

/** Get the first direct child element with the given namespace/local, or undefined. */
function childElement(parent: XmlElement, ns: string, local: string): XmlElement | undefined {
  for (const child of parent.children) {
    if (child.kind === 'element' && child.ns === ns && child.local === local) return child;
  }

  return undefined;
}

/**
 * Check if a table already has the target formatting.
 * Returns the list of changes that would be made (empty if already normalized).
 */
function changesNeeded(table: Table, target: TargetFormat): string[] {
  const changes: string[] = [];
  const tblPr = getTblPr(table);

  // Check table width.
  if (tblPr !== undefined) {
    const tblW = tblPr.children.find(c => c.kind === 'element' && c.ns === NS.w && c.local === 'tblW');

    if (tblW !== undefined && tblW.kind === 'element') {
      const width = numAttr(tblW, 'w', NS.w);
      const type = tblW.attr(NS.w, 'type');

      if (!(target.preserveWidths && type === 'dxa' && width !== undefined)
        && (width !== target.tableWidth || type !== 'dxa')) {
        changes.push('table width');
      }
    } else {
      changes.push('table width');
    }
    // Check table borders.

    const tblBorders = tblPr.children.find(c => c.kind === 'element' && c.ns === NS.w && c.local === 'tblBorders');

    if (tblBorders !== undefined && tblBorders.kind === 'element') {
      for (const side of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) {
        const border = tblBorders.children.find(b => b.kind === 'element' && b.local === side);

        if (border !== undefined && border.kind === 'element') {
          const size = numAttr(border, 'sz', NS.w);

          if (size !== target.tableBorder) {
            changes.push(`border ${side}`);
            break;
          }
        }
      }
    }
  } else {
    // No tblPr — the table is missing width and borders entirely.
    changes.push('table width');
  }

  // Check cell margins.
  const row = table.rows[0];

  if (row !== undefined) {
    const cell = row.cells[0];

    if (cell !== undefined) {
      for (const child of cell.el.children) {
        if (child.kind === 'element' && child.ns === NS.w && child.local === 'tcPr') {
          const margin = child.children.find(m => m.kind === 'element' && m.ns === NS.w && m.local === 'tcMar');

          if (margin !== undefined && margin.kind === 'element') {
            for (const side of ['left', 'right', 'top', 'bottom']) {
              const edge = margin.children.find(e => e.kind === 'element' && e.local === side);

              if (edge !== undefined && edge.kind === 'element') {
                const targetMargin = side === 'left' ? target.cellMarginLeft : side === 'right' ? target.cellMarginRight : side === 'top' ? target.cellMarginTop : target.cellMarginBottom;
                const value = numAttr(edge, 'w', NS.w);

                if (value !== targetMargin) {
                  changes.push(`cell margin ${side}`);
                  break;
                }
              }
            }
          }

          break;
        }
      }
    }
  }

  // Check spacing after the table (via paragraph spacing of the last paragraph in the last cell).
  // Only applied when the caller explicitly requests it — internal spacing does not
  // create separation between adjacent requirement tables.
  if (target.applySpacing && row !== undefined) {
    const cell = row.cells[0];

    if (cell !== undefined && cell.blocks.length > 0) {
      const lastBlock = cell.blocks[cell.blocks.length - 1];

      if (lastBlock !== undefined && lastBlock.kind === 'p') {
        for (const child of lastBlock.el.children) {
          if (child.kind === 'element' && child.ns === NS.w && child.local === 'pPr') {
            const spacing = child.children.find(s => s.kind === 'element' && s.ns === NS.w && s.local === 'spacing');

            if (spacing !== undefined && spacing.kind === 'element') {
              const after = numAttr(spacing, 'after', NS.w);

              if (after !== target.spacingAfter) changes.push('spacing after');
            } else {
              changes.push('spacing after');
            }

            break;
          }
        }
      }
    }
  }

  return changes;
}


/**
 * Normalize recognized AE requirement tables toward AE99974 formatting.
 *
 * Only single-cell requirement tables are normalized. Tables with nested
 * tables, vMerge, or multiple rows/cells are skipped with a reason.
 *
 * The operation is idempotent: running it twice produces no additional changes.
 */
export function normalizeRequirementTables(
  model: DocModel,
  profile: Profile,
  target: Partial<TargetFormat> = {},
): NormalizeResult {
  const format: TargetFormat = { ...DEFAULT_TARGET, ...target };
  const requirements = profile.requirements(model, 'original');
  const normalized: NormalizedRequirement[] = [];
  const skipped: SkippedRequirement[] = [];
  const splices: Splice[] = [];

  // Build a map from table loc to requirement for quick lookup.
  const tableReqs = new Map<string, Requirement>();

  for (const req of requirements) {
    const table = findTableForRequirement(model, req);

    if (table !== undefined) tableReqs.set(table.loc, req);
  }

  // Collect all table locs in the document that are NOT requirement tables.
  const allTableLocs: string[] = [];

  for (const story of model.stories) {
    if (story.kind !== 'body') continue;

    for (const block of story.blocks) {
      if (block.kind === 'tbl' && !tableReqs.has(block.loc)) allTableLocs.push(block.loc);
    }
  }

  // Skip tables that don't contain a recognized requirement ID.
  for (const loc of allTableLocs) {
    skipped.push({ tableLoc: loc, reqId: '', reason: 'no requirement ID found in table' });
  }

  for (const [tableLoc, req] of tableReqs) {
    const table = model.block(tableLoc);

    if (table === undefined || table.kind !== 'tbl') continue;

    const skipReason = isSafeRequirementTable(table);

    if (skipReason !== undefined) {
      skipped.push({ tableLoc, reqId: req.id, reason: skipReason });
      continue;
    }

    const changes = changesNeeded(table, format);

    if (changes.length === 0) {
      // Already normalized — still count it for the report.
      normalized.push({ tableLoc, reqId: req.id, changes: [] });
      continue;
    }

    // Generate splices for the changes.
    const doc = model.pkg.xml(model.pkg.mainPart);
    splices.push(...generateNormalizingSplices(table, format, doc, changes));

    normalized.push({ tableLoc, reqId: req.id, changes });
  }

  return {
    report: {
      normalized,
      skipped,
      changed: normalized.some(n => n.changes.length > 0),
    },
    splices,
  };
}

/**
 * Generate XML splices that normalize a single requirement table.
 *
 * The splices modify:
 * - tblPr/tblW (table width)
 * - tblPr/tblBorders (table borders)
 * - tcPr/tcMar (cell margins)
 * - pPr/spacing (paragraph spacing after the last paragraph)
 */
function generateNormalizingSplices(table: Table, target: TargetFormat, doc: XmlDocument, changes: readonly string[]): Splice[] {
  const splices: Splice[] = [];
  const start = table.el.start;
  const end = table.el.end;
  const xml = doc.text(start, end);
  const newXml = applyNormalization(xml, target, changes, table.el);

  if (newXml !== xml) {
    splices.push({ start, end, insert: newXml });
  }

  return splices;
}

/**
 * Apply normalization transforms to a table XML string.
 *
 * This is a targeted string transformation — it only modifies the specific
 * properties that need changing, leaving all other XML (including unknown
 * properties, comments, and revision marks) untouched.
 */
function applyNormalization(xml: string, target: TargetFormat, changes: readonly string[], tableEl: XmlElement): string {
  let result = xml;

  // Normalize table width: ensure tblPr/tblW has the target width.
  if (changes.includes('table width')) {
    result = setTableWidth(result, target.tableWidth, target.preserveWidths, tableEl);
  }

  // Normalize table borders: ensure tblPr/tblBorders has consistent border sizes.
  if (changes.some(c => c.startsWith('border'))) {
    result = setTableBorders(result, target.tableBorder);
  }

  // Normalize cell margins: ensure tcPr/tcMar has the target margins.
  if (changes.some(c => c.startsWith('cell margin'))) {
    result = setCellMargins(result, target);
  }

  // Normalize spacing after: ensure the last paragraph in the last cell has the target spacing.
  if (changes.includes('spacing after')) {
    result = setSpacingAfter(result, target.spacingAfter);
  }

  return result;
}

/** Set the table width on a tblW element.
 *
 * Tag-bounded edit via the XML tree: finds the tblW element by namespace
 * and local name, mutates its attribute offset ranges, and emits splices
 * to keep everything else byte-identical. This avoids fragile regex matching
 * on attribute order, extra attributes, and quotation style.
 */
function setTableWidth(xml: string, width: number, preserveWidths: boolean, table: XmlElement): string {
  const source = encoder.encode(xml);
  const prefixEnd = table.name.indexOf(':');

  if (prefixEnd < 1) return xml;

  const prefix = `${table.name.slice(0, prefixEnd)}:`;
  const tblPr = childElement(table, NS.w, 'tblPr');
  const tblW = tblPr === undefined ? undefined : childElement(tblPr, NS.w, 'tblW');

  if (tblW === undefined) {
    const widthXml = `<${prefix}tblW ${prefix}w="${width}" ${prefix}type="dxa"/>`;

    if (tblPr === undefined) {
      const grid = childElement(table, NS.w, 'tblGrid');
      const insertionPoint = (grid?.start ?? table.openEnd) - table.start;
      const tblPrXml = `<${prefix}tblPr>${widthXml}</${prefix}tblPr>`;

      return decoder.decode(applySplices(source, [{
        start: insertionPoint,
        end: insertionPoint,
        insert: tblPrXml,
      }]));
    }

    const tblPrStart = tblPr.start - table.start;
    const tblPrOpenEnd = tblPr.openEnd - table.start;
    const selfClosing = source[tblPrOpenEnd - 2] === 0x2f;

    if (selfClosing) {
      const openTag = decoder.decode(source.subarray(tblPrStart, tblPrOpenEnd));
      const expanded = `${openTag.slice(0, -2)}>${widthXml}</${tblPr.name}>`;

      return decoder.decode(applySplices(source, [{
        start: tblPrStart,
        end: tblPrOpenEnd,
        insert: expanded,
      }]));
    }

    const insertionPoint = tblPr.closeStart - table.start;

    return decoder.decode(applySplices(source, [{
      start: insertionPoint,
      end: insertionPoint,
      insert: widthXml,
    }]));
  }

  const widthAttr = tblW.attrs.find(attribute => attribute.ns === NS.w && attribute.local === 'w');
  const typeAttr = tblW.attrs.find(attribute => attribute.ns === NS.w && attribute.local === 'type');

  if (preserveWidths && typeAttr?.value === 'dxa' && widthAttr !== undefined
    && Number.isFinite(Number(widthAttr.value))) {
    return xml;
  }

  const splices: Splice[] = [];

  for (const attribute of tblW.attrs) {
    if (attribute.ns !== NS.w) continue;

    if (attribute.local === 'w' && attribute.value !== String(width)) {
      splices.push(attributeValueSplice(source, table.start, attribute, String(width)));
    } else if (attribute.local === 'type' && attribute.value !== 'dxa') {
      splices.push(attributeValueSplice(source, table.start, attribute, 'dxa'));
    }
  }

  const missingAttributes: string[] = [];

  if (widthAttr === undefined) missingAttributes.push(`${prefix}w="${width}"`);

  if (typeAttr === undefined) missingAttributes.push(`${prefix}type="dxa"`);

  if (missingAttributes.length > 0) {
    const openEnd = tblW.openEnd - table.start;
    const closingBracket = openEnd - 1;

    const insertionPoint = source[closingBracket - 1] === 0x2f
      ? closingBracket - 1
      : closingBracket;

    splices.push({
      start: insertionPoint,
      end: insertionPoint,
      insert: ` ${missingAttributes.join(' ')}`,
    });
  }

  if (splices.length === 0) return xml;

  return decoder.decode(applySplices(source, splices));
}

function attributeValueSplice(source: Uint8Array, baseOffset: number, attribute: XmlAttr, value: string): Splice {
  const attributeEnd = attribute.end - baseOffset;
  let cursor = attribute.start - baseOffset;

  while (cursor < attributeEnd && source[cursor] !== 0x3d) cursor += 1;

  if (cursor === attributeEnd) return { start: cursor, end: attributeEnd, insert: value };
  cursor += 1;

  while (cursor < attributeEnd && (
    source[cursor] === 0x20
    || source[cursor] === 0x09
    || source[cursor] === 0x0a
    || source[cursor] === 0x0d
  )) {
    cursor += 1;
  }

  return {
    start: cursor + 1,
    end: attributeEnd - 1,
    insert: value,
  };
}

/** Set table borders in tblPr/tblBorders. */
function setTableBorders(xml: string, size: number): string {
  const sides = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  const bordersXml = sides.map(side => `<w:${side} w:val="single" w:sz="${size}" w:space="0" w:color="auto"/>`).join('');
  const tblBorders = `<w:tblBorders>${bordersXml}</w:tblBorders>`;

  // Check if tblBorders already exists.
  if (/<w:tblBorders\b/.test(xml)) {
    // Replace existing tblBorders.
    return xml.replace(/<w:tblBorders>.*?<\/w:tblBorders>/u, tblBorders);
  }

  // Insert into tblPr.
  const tblPrRegex = /<w:tblPr(?:\s[^>]*)?>/u;
  const tblPrMatch = tblPrRegex.exec(xml);

  if (tblPrMatch !== null) {
    const tblPr = tblPrMatch[0];

    if (tblPr.endsWith('/>')) {
      const open = tblPr.slice(0, -2) + `>${tblBorders}</w:tblPr>`;

      return xml.replace(tblPr, open);
    }

    const open = tblPr + tblBorders;

    return xml.replace(tblPr, open);
  }

  // No tblPr — create one before tblGrid.
  const tblGridRegex = /<w:tblGrid\b/u;
  const tblGridMatch = tblGridRegex.exec(xml);

  if (tblGridMatch !== null) {
    const tblPr = `<w:tblPr>${tblBorders}</w:tblPr>`;

    return xml.replace(tblGridMatch[0], `${tblPr}${tblGridMatch[0]}`);
  }

  return xml;
}

/** Set cell margins in tcPr/tcMar. */
function setCellMargins(xml: string, target: TargetFormat): string {
  const marginsXml = `<w:tcMar><w:left w:w="${target.cellMarginLeft}" w:type="dxa"/><w:right w:w="${target.cellMarginRight}" w:type="dxa"/><w:top w:w="${target.cellMarginTop}" w:type="dxa"/><w:bottom w:w="${target.cellMarginBottom}" w:type="dxa"/></w:tcMar>`;

  // Check if tcMar already exists.
  if (/<w:tcMar\b/.test(xml)) {
    return xml.replace(/<w:tcMar>.*?<\/w:tcMar>/u, marginsXml);
  }

  // Insert into tcPr.
  const tcPrRegex = /<w:tcPr(?:\s[^>]*)?>/u;
  const tcPrMatch = tcPrRegex.exec(xml);

  if (tcPrMatch !== null) {
    const tcPr = tcPrMatch[0];

    if (tcPr.endsWith('/>')) {
      const open = tcPr.slice(0, -2) + `>${marginsXml}</w:tcPr>`;

      return xml.replace(tcPr, open);
    }

    const open = tcPr + marginsXml;

    return xml.replace(tcPr, open);
  }

  // No tcPr — create one before the cell content.
  const tcOpenRegex = /(<w:tc(?:\s[^>]*)?>)/u;
  const tcMatch = tcOpenRegex.exec(xml);

  if (tcMatch !== null) {
    const tcOpen = tcMatch[0];
    const tcPr = `<w:tcPr>${marginsXml}</w:tcPr>`;

    return xml.replace(tcOpen, `${tcOpen}${tcPr}`);
  }

  return xml;
}

/** Set spacing after on the last paragraph in the table. */
function setSpacingAfter(xml: string, after: number): string {
  // Find the last w:p in the XML and ensure its pPr/spacing has the target after value.
  // We need to find the last <w:p>...</w:p> and modify its spacing.
  const pMatches = [...xml.matchAll(/<w:p(?:\s[^>]*)?>.*?<\/w:p>/gu)];

  if (pMatches.length === 0) return xml;

  const lastP = pMatches[pMatches.length - 1];

  if (lastP === undefined) return xml;

  let pXml = lastP[0];

  // Check if pPr/spacing already has the target value.
  if (/<w:spacing\b/.test(pXml)) {
    const spacingRegex = /<w:spacing[^>]*>/u;
    const spacingMatch = spacingRegex.exec(pXml);

    if (spacingMatch !== null) {
      const spacingTag = spacingMatch[0];

      // Check if w:after is already set to the target.
      const afterRegex = /w:after="(\d+)"/u;
      const afterMatch = afterRegex.exec(spacingTag);

      if (afterMatch !== null && afterMatch[1] === String(after)) return xml;

      if (afterMatch !== null) {
        pXml = pXml.replace(spacingTag, spacingTag.replace(afterRegex, `w:after="${after}"`));
      } else {
        // Add w:after to the existing spacing tag.
        pXml = pXml.replace(spacingTag, spacingTag.replace(/\/>$/u, ` w:after="${after}"/>`).replace(/>$/u, ` w:after="${after}">`));
      }

      return xml.replace(lastP[0], pXml);
    }
  }

  // No spacing element — add pPr/spacing to the paragraph.
  const spacingXml = `<w:spacing w:after="${after}"/>`;

  if (/<w:pPr\b/.test(pXml)) {
    const pPrRegex = /<w:pPr(?:\s[^>]*)?>/u;
    const pPrMatch = pPrRegex.exec(pXml);

    if (pPrMatch !== null) {
      const pPr = pPrMatch[0];

      if (pPr.endsWith('/>')) {
        const open = pPr.slice(0, -2) + `>${spacingXml}</w:pPr>`;
        pXml = pXml.replace(pPr, open);
      } else {
        pXml = pXml.replace(pPr, pPr + spacingXml);
      }

      return xml.replace(lastP[0], pXml);
    }
  }

  // No pPr — insert one after the opening w:p tag.
  const pOpenRegex = /(<w:p(?:\s[^>]*)?>)/u;
  const pOpenMatch = pOpenRegex.exec(pXml);

  if (pOpenMatch !== null) {
    const pOpen = pOpenMatch[0];
    const pPr = `<w:pPr>${spacingXml}</w:pPr>`;
    pXml = pXml.replace(pOpen, `${pOpen}${pPr}`);

    return xml.replace(lastP[0], pXml);
  }

  return xml;
}
