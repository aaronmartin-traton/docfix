/** Rows of one table that a multi-row requirement (heading row plus body/modified rows) spans. */
export interface RowScope {
  readonly table: string;
  readonly firstRow: number;
  readonly lastRow: number;
}

export function stripBodyPrefix(location: string): string {
  return location.startsWith('body:') ? location.slice('body:'.length) : location;
}

/** The table rows between two locators in the same table, or undefined when they are not table locators. */
export function rowScope(startLoc: string, endLoc: string): RowScope | undefined {
  const pattern = /^(.*?t\d+):r(\d+):c\d+/u;
  const first = pattern.exec(stripBodyPrefix(startLoc));
  const last = pattern.exec(stripBodyPrefix(endLoc));

  if (first === null || last === null || first[1] !== last[1]) return undefined;

  return { table: first[1] ?? '', firstRow: Number(first[2]), lastRow: Number(last[2]) };
}

export function locatorWithinRowScope(scope: RowScope, candidate: string): boolean {
  const normalized = stripBodyPrefix(candidate);
  const prefix = `${scope.table}:r`;

  if (!normalized.startsWith(prefix)) return false;

  const row = /^(\d+)/u.exec(normalized.slice(prefix.length));

  return row !== null && Number(row[1]) >= scope.firstRow && Number(row[1]) <= scope.lastRow;
}
