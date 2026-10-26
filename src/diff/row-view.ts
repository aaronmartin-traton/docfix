import type { Row, Table, View } from '../model/types.ts';

export function rowsInView(table: Table, view: View): Row[] {
  const rows: Row[] = [];

  for (const row of table.rows) {
    if (view === 'original' && row.revision?.kind === 'ins') continue;

    if (view === 'accepted' && row.revision?.kind === 'del') continue;

    rows.push(row);
  }

  return rows;
}
