import type { Relationship } from '../pkg/opc.ts';
import type { Block, Cell, Paragraph, RevisionMark, Row, StoryKind, Table, View } from './types.ts';
import { NS, type XmlElement } from '../xml/index.ts';
import { AtomBuilder, paragraphMarkRevision, revisionMark } from './atoms.ts';
import { CommentRanges } from './comments.ts';
import { FieldTracker } from './fields.ts';
import type { ModelState, StoryDraft } from './state.ts';
import { alternateBranch, attr, child, children, elements, isRelationshipNamespace, isWordElement } from './xml-util.ts';

interface Counters {
  paragraphs: number;
  tables: number;
}

function numberValue(element: XmlElement | undefined, name: string): number | undefined {
  if (element === undefined) return undefined;
  const value = attr(element, name);

  if (value === undefined) return undefined;
  const parsed = Number(value);

  return Number.isFinite(parsed) ? parsed : undefined;
}

function excludedFromView(revision: RevisionMark | undefined, view: View): boolean {
  while (revision !== undefined) {
    if (view === 'accepted' && (revision.kind === 'del' || revision.kind === 'moveFrom')) return true;

    if (view === 'original' && (revision.kind === 'ins' || revision.kind === 'moveTo')) return true;
    revision = revision.within;
  }

  return false;
}

function pText(atoms: readonly import('./types.ts').Atom[], view: View): string {
  let result = '';

  for (const atom of atoms) {
    if (atom.inField === 'instr' || excludedFromView(atom.revision, view)) continue;

    result += atom.text;
  }

  return result;
}

function lazyText(read: (view: View) => string): (view: View) => string {
  const cache = new Map<View, string>();

  return (view: View): string => {
    const cached = cache.get(view);

    if (cached !== undefined) return cached;
    const value = read(view);
    cache.set(view, value);

    return value;
  };
}

function childValue(parent: XmlElement | undefined, local: string, attribute: string): string | undefined {
  if (parent === undefined) return undefined;
  const valueElement = child(parent, local);

  return valueElement === undefined ? undefined : attr(valueElement, attribute);
}

function numbering(paragraph: XmlElement): Paragraph['numbering'] {
  const properties = child(paragraph, 'pPr');
  const numberProperties = child(properties ?? paragraph, 'numPr');
  const numberId = childValue(numberProperties, 'numId', 'val');

  if (numberId === undefined) return undefined;

  return { numId: numberId, level: numberValue(child(numberProperties ?? paragraph, 'ilvl'), 'val') ?? 0 };
}

function paragraphStyle(paragraph: XmlElement): string | undefined {
  return childValue(child(paragraph, 'pPr'), 'pStyle', 'val');
}

function rowMark(row: XmlElement): ReturnType<typeof revisionMark> {
  const properties = child(row, 'trPr');

  if (properties === undefined) return undefined;

  for (const local of ['ins', 'del']) {
    const mark = children(properties, local)[0];

    if (mark !== undefined) return revisionMark(mark);
  }

  return undefined;
}

function numberAttr(parent: XmlElement | undefined, local: string, attribute: string): number | undefined {
  if (parent === undefined) return undefined;

  return numberValue(child(parent, local), attribute);
}

function gridValues(table: XmlElement): number[] {
  const result: number[] = [];
  const grid = child(table, 'tblGrid');

  if (grid === undefined) return result;

  for (const column of children(grid, 'gridCol')) {
    const width = numberValue(column, 'w');

    if (width !== undefined) result.push(width);
  }

  return result;
}

interface CellProperties {
  readonly gridSpan: number;
  readonly vMerge: Cell['vMerge'];
  readonly width: number | undefined;
}

function cellProperties(cell: XmlElement): CellProperties {
  const properties = child(cell, 'tcPr');
  const span = numberAttr(properties, 'gridSpan', 'val') ?? 1;
  const merge = child(properties ?? cell, 'vMerge');
  const mergeValue = merge === undefined ? undefined : attr(merge, 'val') ?? 'continue';
  const vMerge = mergeValue === 'restart' || mergeValue === 'continue' ? mergeValue : undefined;
  const width = numberAttr(properties, 'tcW', 'w');

  return { gridSpan: Math.max(1, span), vMerge, width };
}

export class PartBuilder {
  private readonly fields: FieldTracker;
  private readonly comments: CommentRanges;
  private readonly relationships = new Map<string, Relationship>();

  constructor(
    private readonly state: ModelState,
    private readonly part: string,
    private readonly isBody: boolean,
  ) {
    this.fields = new FieldTracker(part, state.fields);
    this.comments = new CommentRanges(state.publicCommentIds);
    state.commentRanges.set(part, this.comments);

    for (const relationship of state.pkg.rels(part)) this.relationships.set(relationship.id, relationship);
  }

  finish(): void {
    this.fields.finishOpen();
  }

  countOnly(root: XmlElement): void {
    this.countTree(root);
  }

  buildStory(kind: StoryKind, id: string, root: XmlElement, prefix: string, countRoot = true): StoryDraft {
    const draft: StoryDraft = { kind, part: this.part, id, blocks: [] };
    this.state.storyDrafts.push(draft);
    draft.blocks.push(...this.buildBlocks(root, prefix, countRoot));

    return draft;
  }

  private buildBlocks(container: XmlElement, prefix: string, countRoot: boolean): Block[] {
    if (countRoot) this.touch(container);
    const counters: Counters = { paragraphs: 0, tables: 0 };
    const result: Block[] = [];
    this.collectBlocks(container, prefix, counters, result);

    return result;
  }

  private collectBlocks(container: XmlElement, prefix: string, counters: Counters, result: Block[]): void {
    for (const element of elements(container)) {
      if (element.ns === NS.mc && element.local === 'AlternateContent') {
        this.touch(element);

        const branch = alternateBranch(element);

        if (branch !== undefined) {
          this.touch(branch);
          this.collectBlocks(branch, prefix, counters, result);
        }

        continue;
      }

      if (!isWordElement(element)) continue;

      if (element.local === 'p') {
        const paragraph = this.buildParagraph(element, `${prefix}p${counters.paragraphs}`);
        counters.paragraphs += 1;
        result.push(paragraph);
        this.state.blockMap.set(paragraph.loc, paragraph);
      } else if (element.local === 'tbl') {
        const table = this.buildTable(element, `${prefix}t${counters.tables}`);
        counters.tables += 1;
        result.push(table);
        this.state.blockMap.set(table.loc, table);
      } else if (element.local === 'sectPr') {
        this.countTree(element);
      } else {
        this.touch(element);
        this.collectBlocks(element, prefix, counters, result);
      }
    }
  }

  private buildParagraph(element: XmlElement, loc: string): Paragraph {
    const builder = new AtomBuilder(
      this.part,
      this.fields,
      this.comments,
      this.state.revisions,
      (current, paragraphLoc) => this.visitParagraphElement(current, paragraphLoc),
      (textbox) => this.buildTextbox(textbox),
    );

    const atoms = builder.build(element, loc);
    const fieldResult = builder.fieldResult();
    const text = lazyText((view) => pText(atoms, view));

    return {
      kind: 'p',
      loc,
      paraId: attr(element, 'paraId', NS.w14),
      el: element,
      part: this.part,
      style: paragraphStyle(element),
      numbering: numbering(element),
      markRevision: paragraphMarkRevision(element),
      atoms,
      text,
      fieldResult,
    };
  }

  private buildTable(element: XmlElement, loc: string): Table {
    this.touch(element);
    const rows: Row[] = [];

    for (const nested of elements(element)) {
      if (isWordElement(nested) && nested.local === 'tr') rows.push(this.buildRow(nested, loc, rows.length));
      else this.countTree(nested);
    }

    return { kind: 'tbl', loc, el: element, part: this.part, grid: gridValues(element), rows };
  }

  private buildRow(element: XmlElement, tableLoc: string, rowIndex: number): Row {
    this.touch(element);
    const cells: Cell[] = [];

    for (const nested of elements(element)) {
      if (isWordElement(nested) && nested.local === 'tc') cells.push(this.buildCell(nested, tableLoc, rowIndex, cells.length));
      else this.countTree(nested);
    }

    return { loc: `${tableLoc}:r${rowIndex}`, el: element, cells, revision: rowMark(element), text: lazyText((view) => rowText(cells, view)) };
  }

  private buildCell(element: XmlElement, tableLoc: string, rowIndex: number, cellIndex: number): Cell {
    this.touch(element);
    const loc = `${tableLoc}:r${rowIndex}:c${cellIndex}`;
    const blocks: Block[] = [];
    const counters: Counters = { paragraphs: 0, tables: 0 };
    this.collectBlocks(element, `${loc}:`, counters, blocks);
    const properties = cellProperties(element);

    for (const block of blocks) this.state.blockMap.set(block.loc, block);

    return {
      loc,
      el: element,
      gridSpan: properties.gridSpan,
      vMerge: properties.vMerge,
      width: properties.width,
      blocks,
      text: lazyText((view) => blocksText(blocks, view)),
    };
  }

  private buildTextbox(element: XmlElement): void {
    const index = this.state.nextTextbox;
    this.state.nextTextbox += 1;
    const id = `tb${index}`;
    this.buildStory('textbox', id, element, `${id}:`, false);
  }

  private visitParagraphElement(element: XmlElement, paragraphLoc: string): void {
    const parent = element.parent;

    if (this.isBody && isWordElement(element) && element.local === 'sectPr' && parent !== undefined && isWordElement(parent) && parent.local === 'pPr') this.state.sectionElements.push(element);

    for (const attribute of element.attrs) {
      if (attribute.local !== 'id' && attribute.local !== 'embed' && attribute.local !== 'link') continue;

      if (!isRelationshipNamespace(attribute.ns)) continue;
      const target = this.relationships.get(attribute.value)?.part;

      if (target === undefined) continue;
      let references = this.state.mediaReferences.get(target);

      if (references === undefined) {
        references = new Set<string>();
        this.state.mediaReferences.set(target, references);
      }

      references.add(paragraphLoc);
    }
  }

  private touch(element: XmlElement): void {
    this.state.revisions.record(element);

    const parent = element.parent;

    if (this.isBody && isWordElement(element) && element.local === 'sectPr' && parent !== undefined && isWordElement(parent) && parent.local === 'body') this.state.sectionElements.push(element);
  }

  private countTree(element: XmlElement): void {
    this.touch(element);

    for (const nested of elements(element)) this.countTree(nested);
  }
}

function blocksText(blocks: readonly Block[], view: View): string {
  let result = '';

  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index];

    if (block === undefined) continue;

    if (index > 0) result += '\n';
    result += block.kind === 'p' ? block.text(view) : tableText(block, view);
  }

  return result;
}

function rowText(cells: readonly Cell[], view: View): string {
  let result = '';

  for (let index = 0; index < cells.length; index += 1) {
    const cell = cells[index];

    if (cell === undefined) continue;

    if (index > 0) result += '\t';
    result += cell.text(view);
  }

  return result;
}

function tableText(table: Table, view: View): string {
  let result = '';

  for (let index = 0; index < table.rows.length; index += 1) {
    const row = table.rows[index];

    if (row === undefined) continue;

    if (index > 0) result += '\n';
    result += row.text(view);
  }

  return result;
}
