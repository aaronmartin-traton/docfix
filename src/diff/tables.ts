import type { Cell, Row, Table, View } from '../model/types.ts';
import type { Profile } from '../profiles/types.ts';
import { alignSequences, type SequenceEdit } from './align.ts';
import { diffBlocks } from './blocks.ts';
import { RevisionTracker, revisionMarkChanged } from './revision.ts';
import type { HunkDraft } from './types.ts';
import { wordDiff, wordTokens } from './words.ts';
import { rowsInView } from './row-view.ts';

interface RowPair {
  readonly oldIndex: number;
  readonly newIndex: number;
  readonly key: string | undefined;
}

interface TokenSummary {
  readonly text: string;
  readonly total: number;
  readonly counts: Map<string, number>;
}

function sameText(profile: Profile, left: string, right: string): boolean {
  const leftText = profile.name === 'ae' ? left : left.replace(/\u00a0/g, '\u0000');
  const rightText = profile.name === 'ae' ? right : right.replace(/\u00a0/g, '\u0000');

  return profile.normalize(leftText) === profile.normalize(rightText);
}

function tokenSummary(text: string): TokenSummary {
  const counts = new Map<string, number>();
  let total = 0;

  for (const token of wordTokens(text)) {
    if (/^\s+$/u.test(token)) continue;
    counts.set(token, (counts.get(token) ?? 0) + 1);
    total += 1;
  }

  return { text, total, counts };
}

function similarity(left: TokenSummary, right: TokenSummary): number {
  if (left.total + right.total === 0) return left.text === right.text ? 1 : 0;

  let overlap = 0;

  for (const [token, count] of left.counts) overlap += Math.min(count, right.counts.get(token) ?? 0);

  return (2 * overlap) / (left.total + right.total);
}

class TableDiffer {
  private readonly hunks: HunkDraft[] = [];
  private readonly oldRows: Row[];
  private readonly newRows: Row[];

  constructor(
    private readonly oldTable: Table,
    private readonly newTable: Table,
    private readonly profile: Profile,
    private readonly view: View,
    private readonly story: string,
    private readonly revisions: RevisionTracker,
  ) {
    this.oldRows = rowsInView(oldTable, view);
    this.newRows = rowsInView(newTable, view);
  }

  diff(): HunkDraft[] {
    this.diffGrid();

    const oldKeys = this.rowKeys(this.oldTable, this.oldRows);
    const newKeys = this.rowKeys(this.newTable, this.newRows);
    const anyKeyed = oldKeys.some((key) => key !== undefined) || newKeys.some((key) => key !== undefined);

    if (anyKeyed) this.diffKeyedRows(oldKeys, newKeys);
    else this.diffUnkeyedRows();

    return this.hunks;
  }

  private diffGrid(): void {
    if (this.oldTable.grid.length === this.newTable.grid.length && this.oldTable.grid.every((width, index) => width === this.newTable.grid[index])) return;

    const oldText = this.oldRows.map((row) => row.text(this.view)).join('\n');
    const newText = this.newRows.map((row) => row.text(this.view)).join('\n');
    const notes: string[] = [];

    if (this.oldTable.grid.length !== this.newTable.grid.length) notes.push(`grid columns ${this.oldTable.grid.length}→${this.newTable.grid.length}`);
    else notes.push('grid column widths changed');

    this.hunks.push({
      kind: 'table',
      op: 'changed',
      story: this.story,
      oldLoc: this.oldTable.loc,
      newLoc: this.newTable.loc,
      key: undefined,
      oldText,
      newText,
      words: undefined,
      notes,
    });
  }

  private rowKeys(table: Table, rows: readonly Row[]): (string | undefined)[] {
    const result: (string | undefined)[] = [];

    for (const row of rows) result.push(this.profile.rowKey(table, row, this.view));

    return result;
  }

  private keyedPairs(oldKeys: readonly (string | undefined)[], newKeys: readonly (string | undefined)[]): RowPair[] {
    const positions = new Map<string, number[]>();

    for (let index = 0; index < newKeys.length; index += 1) {
      const key = newKeys[index];

      if (key === undefined) continue;

      let bucket = positions.get(key);

      if (bucket === undefined) {
        bucket = [];
        positions.set(key, bucket);
      }

      bucket.push(index);
    }

    const used = new Map<string, number>();
    const result: RowPair[] = [];

    for (let oldIndex = 0; oldIndex < oldKeys.length; oldIndex += 1) {
      const key = oldKeys[oldIndex];

      if (key === undefined) continue;

      const bucket = positions.get(key);
      const offset = used.get(key) ?? 0;
      const newIndex = bucket?.[offset];

      if (newIndex === undefined) continue;

      used.set(key, offset + 1);
      result.push({ oldIndex, newIndex, key });
    }

    return result;
  }

  private diffKeyedRows(oldKeys: readonly (string | undefined)[], newKeys: readonly (string | undefined)[]): void {
    const pairs = this.keyedPairs(oldKeys, newKeys);
    const oldMatched = new Set<number>();
    const newMatched = new Set<number>();
    const orderedNew: number[] = [];

    for (const pair of pairs) orderedNew.push(pair.newIndex);

    const expected = [...orderedNew].sort((left, right) => left - right);
    const reordered = orderedNew.some((index, position) => index !== expected[position]);

    for (const pair of pairs) {
      oldMatched.add(pair.oldIndex);
      newMatched.add(pair.newIndex);
      this.appendRowPair(pair, reordered && pair.oldIndex !== pair.newIndex);
    }

    const oldUnkeyed: number[] = [];
    const newUnkeyed: number[] = [];

    for (let index = 0; index < oldKeys.length; index += 1) if (oldKeys[index] === undefined) oldUnkeyed.push(index);

    for (let index = 0; index < newKeys.length; index += 1) if (newKeys[index] === undefined) newUnkeyed.push(index);

    this.appendUnkeyedSubset(oldUnkeyed, newUnkeyed, oldMatched, newMatched);
    this.appendUnmatchedRows(this.oldRows, oldMatched, 'removed', oldKeys);
    this.appendUnmatchedRows(this.newRows, newMatched, 'added', newKeys);
  }

  private diffUnkeyedRows(): void {
    const oldTextKeys: string[] = [];
    const newTextKeys: string[] = [];

    for (const row of this.oldRows) oldTextKeys.push(this.profile.normalize(row.text(this.view)));

    for (const row of this.newRows) newTextKeys.push(this.profile.normalize(row.text(this.view)));

    this.appendUnkeyedRegion(alignSequences(oldTextKeys, newTextKeys, (key) => key));
  }

  private pairRows(oldRows: readonly Row[], newRows: readonly Row[], oldIndices: readonly number[], newIndices: readonly number[]): [number, number][] {
    const pairs: [number, number][] = [];
    const oldLength = oldIndices.length;
    const newLength = newIndices.length;

    if (oldLength === 0 || newLength === 0) return pairs;

    if (oldLength > 200 || newLength > 200) {
      for (let index = 0; index < Math.min(oldLength, newLength); index += 1) {
        const oldRow = oldRows[oldIndices[index] ?? -1];
        const newRow = newRows[newIndices[index] ?? -1];

        if (oldRow !== undefined && newRow !== undefined && similarity(tokenSummary(oldRow.text(this.view)), tokenSummary(newRow.text(this.view))) >= 0.5) pairs.push([index, index]);
      }

      return pairs;
    }

    const oldTokens: TokenSummary[] = [];
    const newTokens: TokenSummary[] = [];

    for (const index of oldIndices) oldTokens.push(tokenSummary(oldRows[index]?.text(this.view) ?? ''));

    for (const index of newIndices) newTokens.push(tokenSummary(newRows[index]?.text(this.view) ?? ''));

    const width = newLength + 1;
    const scores = new Float64Array((oldLength + 1) * width);
    const actions = new Uint8Array(scores.length);

    for (let oldIndex = oldLength - 1; oldIndex >= 0; oldIndex -= 1) {
      for (let newIndex = newLength - 1; newIndex >= 0; newIndex -= 1) {
        const slot = oldIndex * width + newIndex;
        const skipOld = scores[(oldIndex + 1) * width + newIndex] ?? 0;
        const skipNew = scores[slot + 1] ?? 0;
        const oldRow = oldTokens[oldIndex];
        const newRow = newTokens[newIndex];
        const score = oldRow === undefined || newRow === undefined ? 0 : similarity(oldRow, newRow);
        const match = score >= 0.5 ? score + (scores[(oldIndex + 1) * width + newIndex + 1] ?? 0) : -1;

        if (match >= skipOld && match >= skipNew) {
          scores[slot] = match;
          actions[slot] = 1;
        } else if (skipOld >= skipNew) {
          scores[slot] = skipOld;
          actions[slot] = 2;
        } else {
          scores[slot] = skipNew;
          actions[slot] = 3;
        }
      }
    }

    let oldIndex = 0;
    let newIndex = 0;

    while (oldIndex < oldLength && newIndex < newLength) {
      const action = actions[oldIndex * width + newIndex];

      if (action === 1) {
        pairs.push([oldIndex, newIndex]);
        oldIndex += 1;
        newIndex += 1;
      } else if (action === 2) oldIndex += 1;
      else newIndex += 1;
    }

    return pairs;
  }

  private structuralNotes(oldRow: Row, newRow: Row): string[] {
    const notes: string[] = [];

    if (oldRow.cells.length !== newRow.cells.length) notes.push(`cell count ${oldRow.cells.length}→${newRow.cells.length}`);

    const count = Math.min(oldRow.cells.length, newRow.cells.length);

    for (let index = 0; index < count; index += 1) {
      const oldCell = oldRow.cells[index];
      const newCell = newRow.cells[index];

      if (oldCell === undefined || newCell === undefined) continue;

      if (oldCell.gridSpan !== newCell.gridSpan) notes.push(`gridSpan ${oldCell.gridSpan}→${newCell.gridSpan}`);

      if (oldCell.vMerge !== newCell.vMerge) notes.push(`vMerge ${oldCell.vMerge ?? 'none'}→${newCell.vMerge ?? 'none'}`);

      if (oldCell.width !== newCell.width) notes.push(`cell width ${oldCell.width ?? 'none'}→${newCell.width ?? 'none'}`);
    }

    return notes;
  }

  private rowHunk(op: HunkDraft['op'], oldRow: Row | undefined, newRow: Row | undefined, key: string | undefined, notes: readonly string[] = []): HunkDraft {
    const oldText = oldRow?.text(this.view);
    const newText = newRow?.text(this.view);

    return {
      kind: 'row',
      op,
      story: this.story,
      oldLoc: oldRow?.loc,
      newLoc: newRow?.loc,
      key,
      oldText,
      newText,
      words: op === 'changed' && oldText !== undefined && newText !== undefined && oldText !== newText ? wordDiff(oldText, newText) : undefined,
      notes,
    };
  }

  private cellHunk(op: HunkDraft['op'], oldCell: Cell | undefined, newCell: Cell | undefined): HunkDraft {
    const oldText = oldCell?.text(this.view);
    const newText = newCell?.text(this.view);

    return {
      kind: 'cell',
      op,
      story: this.story,
      oldLoc: oldCell?.loc,
      newLoc: newCell?.loc,
      key: undefined,
      oldText,
      newText,
      words: op === 'changed' && oldText !== undefined && newText !== undefined ? wordDiff(oldText, newText) : undefined,
      notes: [],
    };
  }

  private appendRowPair(pair: RowPair, reordered: boolean): void {
    const oldRow = this.oldRows[pair.oldIndex];
    const newRow = this.newRows[pair.newIndex];

    if (oldRow === undefined || newRow === undefined) return;

    const notes = this.structuralNotes(oldRow, newRow);
    const revisionChanged = revisionMarkChanged(oldRow.revision, newRow.revision);
    const sameRowText = oldRow.text(this.view) === newRow.text(this.view);

    if (sameRowText && revisionChanged && notes.length === 0 && !reordered) this.revisions.recordRow();
    else {
      if (revisionChanged) notes.push(`row revision ${oldRow.revision?.kind ?? 'none'}→${newRow.revision?.kind ?? 'none'}`);

      if (reordered) notes.push(`row reordered ${pair.oldIndex}→${pair.newIndex}`);

      if (notes.length > 0) this.hunks.push(this.rowHunk('changed', oldRow, newRow, pair.key, notes));
    }

    this.diffCells(oldRow, newRow);
  }

  private diffCells(oldRow: Row, newRow: Row): void {
    const count = Math.min(oldRow.cells.length, newRow.cells.length);

    for (let index = 0; index < count; index += 1) {
      const oldCell = oldRow.cells[index];
      const newCell = newRow.cells[index];

      if (oldCell === undefined || newCell === undefined) continue;

      if (oldCell.blocks.length > 1 || newCell.blocks.length > 1) {
        for (const hunk of diffBlocks(oldCell.blocks, newCell.blocks, this.profile, this.view, this.story, this.revisions)) this.hunks.push(hunk);
        continue;
      }

      const oldText = oldCell.text(this.view);
      const newText = newCell.text(this.view);
      const oldBlock = oldCell.blocks[0];
      const newBlock = newCell.blocks[0];

      if (!sameText(this.profile, oldText, newText)) this.hunks.push(this.cellHunk('changed', oldCell, newCell));
      else if (oldText === newText && oldBlock?.kind === 'p' && newBlock?.kind === 'p' && revisionMarkChanged(oldBlock.markRevision, newBlock.markRevision)) this.revisions.recordParagraph();
    }

    for (let index = count; index < oldRow.cells.length; index += 1) {
      const cell = oldRow.cells[index];

      if (cell !== undefined) this.hunks.push(this.cellHunk('removed', cell, undefined));
    }

    for (let index = count; index < newRow.cells.length; index += 1) {
      const cell = newRow.cells[index];

      if (cell !== undefined) this.hunks.push(this.cellHunk('added', undefined, cell));
    }
  }

  private appendUnmatchedRows(rows: readonly Row[], matched: ReadonlySet<number>, op: 'added' | 'removed', keys: readonly (string | undefined)[]): void {
    for (let index = 0; index < rows.length; index += 1) {
      if (matched.has(index)) continue;

      const row = rows[index];

      if (row !== undefined) this.hunks.push(this.rowHunk(op, op === 'removed' ? row : undefined, op === 'added' ? row : undefined, keys[index]));
    }
  }

  private appendUnkeyedRegion(edits: readonly SequenceEdit[]): void {
    const oldMatched = new Set<number>();
    const newMatched = new Set<number>();
    let cursor = 0;

    while (cursor < edits.length) {
      const edit = edits[cursor];

      if (edit?.op === 'equal') {
        if (edit.leftIndex !== undefined && edit.rightIndex !== undefined) {
          oldMatched.add(edit.leftIndex);
          newMatched.add(edit.rightIndex);
          this.appendRowPair({ oldIndex: edit.leftIndex, newIndex: edit.rightIndex, key: undefined }, false);
        }

        cursor += 1;
        continue;
      }

      const start = cursor;

      while (cursor < edits.length && edits[cursor]?.op !== 'equal') cursor += 1;
      const oldIndices: number[] = [];
      const newIndices: number[] = [];

      for (let index = start; index < cursor; index += 1) {
        const change = edits[index];

        if (change?.op === 'delete' && change.leftIndex !== undefined) oldIndices.push(change.leftIndex);

        if (change?.op === 'insert' && change.rightIndex !== undefined) newIndices.push(change.rightIndex);
      }

      for (const [oldPosition, newPosition] of this.pairRows(this.oldRows, this.newRows, oldIndices, newIndices)) {
        const oldIndex = oldIndices[oldPosition];
        const newIndex = newIndices[newPosition];

        if (oldIndex === undefined || newIndex === undefined) continue;
        oldMatched.add(oldIndex);
        newMatched.add(newIndex);
        this.appendRowPair({ oldIndex, newIndex, key: undefined }, false);
      }
    }

    this.appendUnmatchedRows(this.oldRows, oldMatched, 'removed', []);
    this.appendUnmatchedRows(this.newRows, newMatched, 'added', []);
  }

  private appendUnkeyedSubset(oldIndices: readonly number[], newIndices: readonly number[], oldMatched: Set<number>, newMatched: Set<number>): void {
    const oldRows: Row[] = [];
    const newRows: Row[] = [];
    const oldRowIndices: number[] = [];
    const newRowIndices: number[] = [];
    const oldTextKeys: string[] = [];
    const newTextKeys: string[] = [];

    for (const index of oldIndices) {
      const row = this.oldRows[index];

      if (row !== undefined) {
        oldRows.push(row);
        oldRowIndices.push(index);
        oldTextKeys.push(this.profile.normalize(row.text(this.view)));
      }
    }

    for (const index of newIndices) {
      const row = this.newRows[index];

      if (row !== undefined) {
        newRows.push(row);
        newRowIndices.push(index);
        newTextKeys.push(this.profile.normalize(row.text(this.view)));
      }
    }

    const edits = alignSequences(oldTextKeys, newTextKeys, (key) => key);
    let cursor = 0;

    while (cursor < edits.length) {
      const edit = edits[cursor];

      if (edit?.op === 'equal') {
        const oldIndex = edit.leftIndex === undefined ? undefined : oldRowIndices[edit.leftIndex];
        const newIndex = edit.rightIndex === undefined ? undefined : newRowIndices[edit.rightIndex];

        if (oldIndex !== undefined && newIndex !== undefined) {
          oldMatched.add(oldIndex);
          newMatched.add(newIndex);
          this.appendRowPair({ oldIndex, newIndex, key: undefined }, false);
        }

        cursor += 1;
        continue;
      }

      const start = cursor;

      while (cursor < edits.length && edits[cursor]?.op !== 'equal') cursor += 1;
      const oldPositions: number[] = [];
      const newPositions: number[] = [];

      for (let index = start; index < cursor; index += 1) {
        const change = edits[index];

        if (change?.op === 'delete' && change.leftIndex !== undefined) oldPositions.push(change.leftIndex);

        if (change?.op === 'insert' && change.rightIndex !== undefined) newPositions.push(change.rightIndex);
      }

      for (const [oldPosition, newPosition] of this.pairRows(oldRows, newRows, oldPositions, newPositions)) {
        const oldIndex = oldRowIndices[oldPositions[oldPosition] ?? -1];
        const newIndex = newRowIndices[newPositions[newPosition] ?? -1];

        if (oldIndex === undefined || newIndex === undefined) continue;
        oldMatched.add(oldIndex);
        newMatched.add(newIndex);
        this.appendRowPair({ oldIndex, newIndex, key: undefined }, false);
      }
    }
  }
}

export function diffTable(oldTable: Table, newTable: Table, profile: Profile, view: View, story: string, revisions = new RevisionTracker()): HunkDraft[] {
  return new TableDiffer(oldTable, newTable, profile, view, story, revisions).diff();
}
