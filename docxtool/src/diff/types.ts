import type { View } from '../model/types.ts';

export type HunkKind =
  | 'paragraph'
  | 'table'
  | 'row'
  | 'cell'
  | 'requirement'
  | 'comment'
  | 'metadata'
  | 'field'
  | 'revision'
  | 'section'
  | 'media'
  | 'part';

export type HunkOp = 'added' | 'removed' | 'changed' | 'moved';

export interface WordOp {
  readonly op: 'eq' | 'ins' | 'del';
  readonly text: string;
}

export interface Hunk {
  /** Deterministic id in report order: h1, h2, ... */
  readonly id: string;
  readonly kind: HunkKind;
  readonly op: HunkOp;
  /** Story id the hunk belongs to (body, hdr1, ...); package-level hunks use 'package'. */
  readonly story: string;
  readonly oldLoc: string | undefined;
  readonly newLoc: string | undefined;
  /** Last locator of a requirement hunk's span, so table requirements can be matched row by row. */
  readonly oldEndLoc?: string | undefined;
  readonly newEndLoc?: string | undefined;
  /** Row key, requirement id, comment id, property name, part name, field instruction. */
  readonly key: string | undefined;
  readonly oldText: string | undefined;
  readonly newText: string | undefined;
  /** Inline word diff for 'changed' text hunks. */
  readonly words: readonly WordOp[] | undefined;
  /** Short human-readable facts, e.g. 'comment lost', 'gridSpan 2→1', 'author Twining→Martin'. */
  readonly notes: readonly string[];
}

/** A hunk before the orchestrator assigns its report-order id. */
export type HunkDraft = Omit<Hunk, 'id'>;

export interface DocSummary {
  readonly label: string;
  readonly blocks: number;
  readonly tables: number;
  readonly requirements: number;
  readonly comments: number;
  readonly openComments: number;
  readonly revisions: number;
  readonly fields: number;
  readonly sections: number;
  readonly media: number;
}

export type GuardSeverity = 'error' | 'warning';

export interface GuardFinding {
  readonly code: 'IDENTITY_MISMATCH' | 'FIELD_STALE' | 'METADATA_CHANGED' | 'LABEL_CHANGED' | 'CUSTOMXML_CHANGED' | 'REQUIREMENT_MATCH_AMBIGUOUS';
  readonly severity: GuardSeverity;
  readonly message: string;
}

export interface DiffResult {
  readonly profile: string;
  readonly view: View;
  readonly a: DocSummary;
  readonly b: DocSummary;
  readonly identityA: ReadonlyMap<string, string>;
  readonly identityB: ReadonlyMap<string, string>;
  readonly hunks: readonly Hunk[];
  readonly guard: readonly GuardFinding[];
}
