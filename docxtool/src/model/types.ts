import type { DocxPackage } from '../pkg/package.ts';
import type { XmlElement } from '../xml/index.ts';

export type View = 'original' | 'accepted';

export type RevisionKind = 'ins' | 'del' | 'moveFrom' | 'moveTo';

export interface RevisionMark {
  readonly kind: RevisionKind;
  readonly id: string;
  readonly author: string;
  readonly date: string | undefined;
  /** The revision wrapping this one, e.g. the `w:ins` around another author's `w:del`. */
  readonly within?: RevisionMark | undefined;
}

/** Smallest source-mapped text unit: one w:t/w:delText/w:tab/w:br/w:sym... node. */
export interface Atom {
  readonly text: string;
  readonly part: string;
  readonly start: number;
  readonly end: number;
  readonly run: XmlElement;
  readonly revision: RevisionMark | undefined;
  readonly inField: 'instr' | 'result' | undefined;
  readonly commentIds: readonly string[];
}

export interface Numbering {
  readonly numId: string;
  readonly level: number;
}

export interface Paragraph {
  readonly kind: 'p';
  readonly loc: string;
  readonly paraId: string | undefined;
  readonly el: XmlElement;
  readonly part: string;
  readonly style: string | undefined;
  readonly numbering: Numbering | undefined;
  readonly markRevision: RevisionMark | undefined;
  /** Keyword of the enclosing complex field (e.g. 'TOC') when the whole paragraph lies in that field's result. */
  readonly fieldResult: string | undefined;
  readonly atoms: readonly Atom[];
  text(view: View): string;
}

export interface Cell {
  readonly loc: string;
  readonly el: XmlElement;
  readonly gridSpan: number;
  readonly vMerge: 'restart' | 'continue' | undefined;
  readonly width: number | undefined;
  readonly blocks: readonly Block[];
  text(view: View): string;
}

export interface Row {
  readonly loc: string;
  readonly el: XmlElement;
  readonly cells: readonly Cell[];
  readonly revision: RevisionMark | undefined;
  text(view: View): string;
}

export interface Table {
  readonly kind: 'tbl';
  readonly loc: string;
  readonly el: XmlElement;
  readonly part: string;
  readonly grid: readonly number[];
  readonly rows: readonly Row[];
}

export type Block = Paragraph | Table;

export type StoryKind = 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'textbox';

export interface Story {
  readonly kind: StoryKind;
  readonly part: string;
  readonly id: string;
  readonly blocks: readonly Block[];
}

export interface Comment {
  readonly id: string;
  readonly author: string;
  readonly initials: string | undefined;
  readonly date: string | undefined;
  readonly text: string;
  readonly paraId: string | undefined;
  readonly parentId: string | undefined;
  readonly done: boolean;
  readonly anchorLoc: string | undefined;
  readonly anchorText: string;
}

export interface Field {
  readonly loc: string;
  readonly part: string;
  readonly instr: string;
  readonly result: string;
}

export type MarginSide = 'top' | 'bottom' | 'left' | 'right' | 'header' | 'footer';

export interface Section {
  readonly index: number;
  readonly pageWidth: number | undefined;
  readonly pageHeight: number | undefined;
  readonly orient: string | undefined;
  readonly margins: Readonly<Record<MarginSide, number | undefined>>;
  /** Header/footer reference type (default/first/even) → part name. */
  readonly headers: ReadonlyMap<string, string>;
  readonly footers: ReadonlyMap<string, string>;
}

export interface Metadata {
  readonly core: ReadonlyMap<string, string>;
  readonly app: ReadonlyMap<string, string>;
  readonly custom: ReadonlyMap<string, string>;
  readonly customXmlParts: readonly string[];
}

export interface MediaItem {
  readonly part: string;
  readonly sha256: string;
  readonly size: number;
  readonly referencedBy: readonly string[];
}

/** Raw OOXML element counts; not Word's grouped Revisions.Count. */
export interface RevisionStats {
  readonly ins: number;
  readonly del: number;
  readonly moveFrom: number;
  readonly moveTo: number;
  readonly rPrChange: number;
  readonly pPrChange: number;
  readonly tblChange: number;
}

export interface DocModel {
  readonly pkg: DocxPackage;
  readonly stories: readonly Story[];
  readonly comments: readonly Comment[];
  readonly fields: readonly Field[];
  readonly sections: readonly Section[];
  readonly metadata: Metadata;
  readonly media: readonly MediaItem[];
  readonly revisions: RevisionStats;
  block(loc: string): Block | undefined;
}
