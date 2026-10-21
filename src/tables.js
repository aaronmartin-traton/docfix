// Row-grid repair shared by the importers (SPEC §8).
//
// Word documents and web pages routinely contain tables whose rows do not add up:
// a title cell spans fewer columns than the body, or a row is entirely covered by
// a `rowspan` from above. Both are legal in the source format and invalid in the
// document format (and in HTML validators), so the importers normalize the grid
// instead of copying the inconsistency.

const span = (cell) => {
  const n = Number(cell.attrs?.colspan ?? 1);
  return Number.isFinite(n) && n >= 1 ? Math.min(n, 1000) : 1;
};

const rowWidth = (tr) => (tr.children || []).reduce((n, cell) => n + span(cell), 0);

/**
 * Mutates `rows` (all `tr` nodes of one table) so that:
 * - every row has at least one cell (`rowspan` covers an empty row visually);
 * - no row is wider than the widest row;
 * - a row narrower than the grid is padded, except a single spanning cell,
 *   which is widened instead (that is the title-row shape).
 */
export function normalizeRows(rows) {
  const isTr = (n) => n?.type === 'element' && n.name === 'tr';
  const trs = rows.filter(isTr);
  if (!trs.length) return rows;
  // Record disagreement before padding makes every row look alike.
  const inconsistent = new Set(trs.map(rowWidth)).size > 1;
  const grid = Math.max(...trs.map(rowWidth));

  for (const tr of trs) {
    const cells = (tr.children || []).filter((c) => c.type === 'element');
    if (!cells.length) { tr.drop = true; continue; }
    tr.children = cells;
    let total = rowWidth(tr);
    if (total < grid) {
      if (cells.length === 1 && span(cells[0]) > 1) {
        cells[0].attrs = { ...cells[0].attrs, colspan: String(grid) };
        total = grid;
      } else {
        for (; total < grid; total += 1) cells.push({ type: 'element', name: 'td', attrs: {}, children: [] });
      }
    }
    let over = total - grid;
    for (let i = cells.length - 1; i >= 0 && over > 0; i -= 1) {
      const have = span(cells[i]);
      if (have <= 1) continue;
      const keep = Math.max(1, have - over);
      over -= have - keep;
      cells[i].attrs = { ...cells[i].attrs, colspan: String(keep) };
    }
  }

  // A column that no cell *begins* in is invalid (a `colspan` may cover it, but
  // some row has to start a cell there). Only inconsistent rows are compacted:
  // a document whose rows all agree keeps the spans its author wrote.
  if (!inconsistent) return rows.filter((n) => !n.drop);
  for (let guard = 0; guard < 200; guard += 1) {
    const starts = new Set();
    for (const tr of trs) {
      let c = 0;
      for (const cell of tr.children) { starts.add(c); c += span(cell); }
    }
    const grid2 = Math.max(...trs.map(rowWidth));
    let missing = -1;
    for (let c = 0; c < grid2; c += 1) if (!starts.has(c)) { missing = c; break; }
    if (missing < 0) break;
    let fixed = false;
    for (const tr of trs) {
      let c = 0;
      for (const cell of tr.children) {
        const have = span(cell);
        if (have > 1 && c < missing && c + have > missing) {
          cell.attrs = { ...cell.attrs, colspan: String(have - 1) };
          fixed = true;
          break;
        }
        c += have;
      }
      if (fixed) break;
    }
    if (!fixed) break;
    // Re-align every row to the possibly narrower grid.
    const grid3 = Math.max(...trs.map(rowWidth));
    for (const tr of trs) {
      let total = rowWidth(tr);
      while (total > grid3) {
        const wide = tr.children.findLast((c) => span(c) > 1);
        if (!wide) break;
        const have = span(wide);
        wide.attrs = { ...wide.attrs, colspan: String(have - 1) };
        total -= 1;
      }
      while (total < grid3) {
        tr.children.push({ type: 'element', name: 'td', attrs: {}, children: [] });
        total += 1;
      }
    }
  }

  return rows.filter((n) => !n.drop);
}
