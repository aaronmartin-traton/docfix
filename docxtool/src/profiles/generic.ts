import type { DocModel, Row, Table, View } from '../model/types.ts';
import type { Profile } from './types.ts';

const generic: Profile = {
  name: 'generic',
  normalize(text: string): string {
    return text.replace(/\s+/g, ' ').trim();
  },
  rowKey(_table: Table, _row: Row, _view: View): string | undefined {
    return undefined;
  },
  requirements(_model: DocModel, _view: View) {
    return [];
  },
  identity(_model: DocModel): ReadonlyMap<string, string> {
    return new Map<string, string>();
  },
};

export default generic;
