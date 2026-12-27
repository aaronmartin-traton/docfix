import { describe, expect, test } from 'bun:test';
import { alignSequences } from '../../src/diff/align.ts';
import type { SequenceEdit } from '../../src/diff/align.ts';

function sequences(maxLength: number, alphabet: readonly string[]): string[][] {
  const result: string[][] = [[]];

  for (let length = 1; length <= maxLength; length += 1) {
    const count = alphabet.length ** length;

    for (let encoded = 0; encoded < count; encoded += 1) {
      let value = encoded;

      const sequence = Array.from({ length }, () => {
        const item = alphabet[value % alphabet.length];

        value = Math.floor(value / alphabet.length);

        return item ?? '';
      });

      result.push(sequence);
    }
  }

  return result;
}

function referenceLcs(left: readonly string[], right: readonly string[]): number {
  const lengths = Array.from({ length: left.length + 1 }, () => Array<number>(right.length + 1).fill(0));

  for (let leftIndex = left.length - 1; leftIndex >= 0; leftIndex -= 1) {
    for (let rightIndex = right.length - 1; rightIndex >= 0; rightIndex -= 1) {
      const row = lengths[leftIndex];
      const nextRow = lengths[leftIndex + 1];

      if (row === undefined || nextRow === undefined) throw new Error('Missing LCS row.');
      row[rightIndex] = left[leftIndex] === right[rightIndex]
        ? (nextRow[rightIndex + 1] ?? 0) + 1
        : Math.max(nextRow[rightIndex] ?? 0, row[rightIndex + 1] ?? 0);
    }
  }

  return lengths[0]?.[0] ?? 0;
}

function expectValidAlignment(left: readonly string[], right: readonly string[], edits: readonly SequenceEdit[]): void {
  const matched: string[] = [];
  let leftIndex = 0;
  let rightIndex = 0;

  for (const edit of edits) {
    if (edit.op === 'equal') {
      expect(edit.leftIndex).toBe(leftIndex);
      expect(edit.rightIndex).toBe(rightIndex);
      expect(left[leftIndex]).toBe(right[rightIndex]);
      matched.push(left[leftIndex] ?? '');
      leftIndex += 1;
      rightIndex += 1;
    } else if (edit.op === 'delete') {
      expect(edit.leftIndex).toBe(leftIndex);
      expect(edit.rightIndex).toBeUndefined();
      leftIndex += 1;
    } else {
      expect(edit.leftIndex).toBeUndefined();
      expect(edit.rightIndex).toBe(rightIndex);
      rightIndex += 1;
    }
  }

  expect(leftIndex).toBe(left.length);
  expect(rightIndex).toBe(right.length);
  expect(edits.filter((edit) => edit.op !== 'equal')).toHaveLength(left.length + right.length - 2 * matched.length);
}

describe('sequence alignment properties', () => {
  test('bounded exhaustive inputs produce a minimum edit alignment without mutating sources', () => {
    const samples = sequences(4, ['a', 'b', 'c']);

    for (const left of samples) {
      for (const right of samples) {
        const originalLeft = [...left];
        const originalRight = [...right];
        const edits = alignSequences(left, right, (item) => item);

        expectValidAlignment(left, right, edits);
        expect(edits.filter((edit) => edit.op === 'equal')).toHaveLength(referenceLcs(left, right));
        expect(left).toEqual(originalLeft);
        expect(right).toEqual(originalRight);
      }
    }
  });

  test('uses source-local indices when the two sides have distinct key selectors', () => {
    const left = [{ id: 'a', value: 1 }, { id: 'b', value: 2 }, { id: 'c', value: 3 }];
    const right = [{ id: 'x', value: 1 }, { id: 'z', value: 9 }, { id: 'y', value: 3 }];
    const edits = alignSequences(left, right, (item) => String(item.value), (item) => String(item.value));

    expect(edits).toEqual([
      { op: 'equal', leftIndex: 0, rightIndex: 0 },
      { op: 'delete', leftIndex: 1, rightIndex: undefined },
      { op: 'insert', leftIndex: undefined, rightIndex: 1 },
      { op: 'equal', leftIndex: 2, rightIndex: 2 },
    ]);
    expect(left.map((item) => item.id)).toEqual(['a', 'b', 'c']);
    expect(right.map((item) => item.id)).toEqual(['x', 'z', 'y']);
  });

  test('aligns identical duplicate-key sequences beyond the bounded Myers region', () => {
    const left = Array<string>(1_000).fill('same');
    const right = Array<string>(1_000).fill('same');
    const edits = alignSequences(left, right, (item) => item);

    expect(edits).toHaveLength(1_000);
    expect(edits.every((edit) => edit.op === 'equal')).toBe(true);
    expectValidAlignment(left, right, edits);
  });

  test('preserves repeated equal regions around a unique anchor beyond the bounded Myers region', () => {
    const left = [...Array<string>(1_000).fill('same'), 'anchor', ...Array<string>(1_000).fill('same')];
    const right = [...left];
    const edits = alignSequences(left, right, (item) => item);

    expect(edits).toHaveLength(left.length);
    expect(edits.every((edit) => edit.op === 'equal')).toBe(true);
    expectValidAlignment(left, right, edits);
  });

  test('keeps the minimum edit path when unique anchors cross before a long shared suffix', () => {
    const left = ['b', 'a', 'a', ...Array<string>(748).fill('x')];
    const right = ['a', 'a', 'b', ...Array<string>(748).fill('x')];
    const leftBefore = [...left];
    const rightBefore = [...right];
    const edits = alignSequences(left, right, (item) => item);

    expect(edits.filter((edit) => edit.op === 'equal')).toHaveLength(750);
    expectValidAlignment(left, right, edits);
    expect(left).toEqual(leftBefore);
    expect(right).toEqual(rightBefore);
  });

  test('retains repeated optimal matches in large unanchored regions', () => {
    const left = ['b', 'a', 'a', ...Array<string>(748).fill('x'), 'c'];
    const right = ['a', 'a', 'b', ...Array<string>(748).fill('x'), 'd'];
    const edits = alignSequences(left, right, (item) => item);

    expect(edits.filter((edit) => edit.op === 'equal')).toHaveLength(750);
    expectValidAlignment(left, right, edits);
  });

  test('matches reference LCS on deterministic large histogram inputs', () => {
    let state = 0x5eed;

    const nextSymbol = (): string => {
      state = (Math.imul(state, 1_664_525) + 1_013_904_223) >>> 0;

      return String(state % 4);
    };

    for (let trial = 0; trial < 8; trial += 1) {
      const left = Array.from({ length: 751 }, nextSymbol);
      const right = Array.from({ length: 751 }, nextSymbol);
      const edits = alignSequences(left, right, (item) => item);

      expect(edits.filter((edit) => edit.op === 'equal')).toHaveLength(referenceLcs(left, right));
      expectValidAlignment(left, right, edits);
    }
  });
});
