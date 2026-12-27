import { describe, expect, test } from 'bun:test';
import { pairPagePaths } from '../../src/render/pages.ts';

describe('page alignment', () => {
  test('locates inserted pages between equal-hash anchors', () => {
    expect(pairPagePaths(
      ['left-1.png', 'left-2.png', 'left-3.png'],
      ['right-1.png', 'inserted.png', 'right-2.png', 'right-3.png'],
      ['a', 'b', 'c'],
      ['a', 'x', 'b', 'c'],
    )).toEqual([
      { page: 1, status: 'same', leftPage: 1, rightPage: 1, left: 'left-1.png', right: 'right-1.png' },
      { page: 2, status: 'added', leftPage: undefined, rightPage: 2, left: undefined, right: 'inserted.png' },
      { page: 3, status: 'same', leftPage: 2, rightPage: 3, left: 'left-2.png', right: 'right-2.png' },
      { page: 4, status: 'same', leftPage: 3, rightPage: 4, left: 'left-3.png', right: 'right-3.png' },
    ]);
  });

  test('locates deleted pages between equal-hash anchors', () => {
    expect(pairPagePaths(
      ['left-1.png', 'deleted.png', 'left-2.png', 'left-3.png'],
      ['right-1.png', 'right-2.png', 'right-3.png'],
      ['a', 'x', 'b', 'c'],
      ['a', 'b', 'c'],
    )).toEqual([
      { page: 1, status: 'same', leftPage: 1, rightPage: 1, left: 'left-1.png', right: 'right-1.png' },
      { page: 2, status: 'removed', leftPage: 2, rightPage: undefined, left: 'deleted.png', right: undefined },
      { page: 2, status: 'same', leftPage: 3, rightPage: 2, left: 'left-2.png', right: 'right-2.png' },
      { page: 3, status: 'same', leftPage: 4, rightPage: 3, left: 'left-3.png', right: 'right-3.png' },
    ]);
  });

  test('pairs a changed middle page between equal-hash anchors', () => {
    expect(pairPagePaths(
      ['left-1.png', 'left-2.png', 'left-3.png'],
      ['right-1.png', 'right-2.png', 'right-3.png'],
      ['a', 'b', 'c'],
      ['a', 'changed', 'c'],
    )).toEqual([
      { page: 1, status: 'same', leftPage: 1, rightPage: 1, left: 'left-1.png', right: 'right-1.png' },
      { page: 2, status: 'paired', leftPage: 2, rightPage: 2, left: 'left-2.png', right: 'right-2.png' },
      { page: 3, status: 'same', leftPage: 3, rightPage: 3, left: 'left-3.png', right: 'right-3.png' },
    ]);
  });

  test('returns no pairs for two empty documents', () => {
    expect(pairPagePaths([], [], [], [])).toEqual([]);
  });
});
