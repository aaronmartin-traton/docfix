import type { DocModel, Row, Table, View } from '../model/types.ts';

export interface Requirement {
  readonly id: string;
  readonly variant: string | undefined;
  readonly context: 'body' | 'table';
  readonly startLoc: string;
  readonly endLoc: string;
  readonly lastModified: string | undefined;
  text(view: View): string;
}

export interface Profile {
  readonly name: 'generic' | 'ae';
  normalize(text: string): string;
  rowKey(table: Table, row: Row, view: View): string | undefined;
  requirements(model: DocModel, view: View): readonly Requirement[];
  identity(model: DocModel): ReadonlyMap<string, string>;
}

