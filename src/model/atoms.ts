import type { Atom, RevisionMark } from './types.ts';
import { NS, type XmlElement } from '../xml/index.ts';
import { alternateBranch, attr, child, children, elements, isWordElement, revisionKind, textContent } from './xml-util.ts';
import { CommentRanges } from './comments.ts';
import { FieldTracker } from './fields.ts';
import { RevisionCounter } from './revisions.ts';

export type ElementHandler = (element: XmlElement, paragraphLoc: string) => void;

export type TextboxHandler = (element: XmlElement) => void;

function revision(element: XmlElement): RevisionMark | undefined {
  const kind = revisionKind(element);

  if (kind === undefined) return undefined;

  return {
    kind,
    id: attr(element, 'id') ?? '',
    author: attr(element, 'author') ?? '',
    date: attr(element, 'date'),
  };
}

function atomText(element: XmlElement): string | undefined {
  if (!isWordElement(element)) return undefined;

  // OMML m:t is intentionally excluded; paragraph atoms represent WordprocessingML text only.
  if (element.local === 't' || element.local === 'delText' || element.local === 'instrText') return textContent(element);

  if (element.local === 'tab') return '\t';

  if (element.local === 'br' || element.local === 'cr') return '\n';

  if (element.local === 'noBreakHyphen') return '\u2011';

  if (element.local === 'softHyphen') return '\u00ad';

  if (element.local === 'sym') {
    const value = attr(element, 'char');

    if (value === undefined) return '';
    const codePoint = Number.parseInt(value, 16);

    if (!Number.isFinite(codePoint) || codePoint < 0 || codePoint > 0x10ffff) return '';

    return String.fromCodePoint(codePoint);
  }

  return undefined;
}

export function revisionMark(element: XmlElement): RevisionMark | undefined {
  return revision(element);
}

export function paragraphMarkRevision(paragraph: XmlElement): RevisionMark | undefined {
  const properties = child(paragraph, 'pPr');

  if (properties === undefined) return undefined;
  const runProperties = child(properties, 'rPr');

  if (runProperties === undefined) return undefined;

  for (const element of children(runProperties, 'ins')) {
    const mark = revision(element);

    if (mark !== undefined) return mark;
  }

  for (const element of children(runProperties, 'del')) {
    const mark = revision(element);

    if (mark !== undefined) return mark;
  }

  return undefined;
}

export class AtomBuilder {
  private fieldResultValue: string | undefined;

  constructor(
    private readonly part: string,
    private readonly fields: FieldTracker,
    private readonly comments: CommentRanges,
    private readonly revisions: RevisionCounter,
    private readonly onElement: ElementHandler,
    private readonly onTextbox: TextboxHandler,
  ) {}

  build(paragraph: XmlElement, loc: string): Atom[] {
    const atoms: Atom[] = [];
    this.fields.beginParagraph(loc);
    this.visit(paragraph, loc, undefined, undefined, atoms);
    this.fieldResultValue = this.fields.endParagraph();

    return atoms;
  }

  fieldResult(): string | undefined {
    return this.fieldResultValue;
  }

  private visit(
    element: XmlElement,
    paragraphLoc: string,
    run: XmlElement | undefined,
    inheritedRevision: RevisionMark | undefined,
    atoms: Atom[],
  ): void {
    this.revisions.record(element);
    this.onElement(element, paragraphLoc);

    if (isWordElement(element) && element.local === 'txbxContent') {
      this.onTextbox(element);

      return;
    }

    if (isWordElement(element) && element.local === 'commentRangeStart') {
      const id = attr(element, 'id');

      if (id !== undefined) this.comments.start(id, paragraphLoc);

      return;
    }

    if (isWordElement(element) && element.local === 'commentRangeEnd') {
      const id = attr(element, 'id');

      if (id !== undefined) this.comments.end(id);

      return;
    }

    if (isWordElement(element) && element.local === 'commentReference') {
      const id = attr(element, 'id');

      if (id !== undefined) this.comments.reference(id, paragraphLoc);

      return;
    }

    if (isWordElement(element) && element.local === 'fldChar') {
      this.fields.fieldChar(element);

      return;
    }

    if (element.ns === NS.mc && element.local === 'AlternateContent') {
      const branch = alternateBranch(element);

      if (branch !== undefined) this.visit(branch, paragraphLoc, run, inheritedRevision, atoms);

      return;
    }

    const currentRun = isWordElement(element) && element.local === 'r' ? element : run;
    const own = revision(element);
    const currentRevision = own !== undefined && inheritedRevision !== undefined ? { ...own, within: inheritedRevision } : own ?? inheritedRevision;
    const value = atomText(element);

    if (isWordElement(element) && element.local === 'fldSimple') this.fields.simpleStart(element);

    if (value !== undefined && currentRun !== undefined) {
      const mode = this.fields.textMode(element.local, value);
      const commentIds = this.comments.addText(value);
      atoms.push({
        text: value,
        part: this.part,
        start: element.start,
        end: element.end,
        run: currentRun,
        revision: currentRevision,
        inField: mode,
        commentIds,
      });
    } else {
      for (const nested of elements(element)) this.visit(nested, paragraphLoc, currentRun, currentRevision, atoms);
    }

    if (isWordElement(element) && element.local === 'fldSimple') this.fields.simpleEnd();
  }
}

