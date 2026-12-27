import { describe, expect, test } from 'bun:test';
import { parseRenderManifest } from '../../src/render/manifest.ts';

describe('render manifest parsing', () => {
  test('parses the single-line page manifest including an empty page list', () => {
    expect(parseRenderManifest('{"pdf":"C:\\\\out\\\\doc.pdf","pageCount":0,"pages":[],"wordPageCount":0}\n')).toEqual({
      pdf: 'C:\\out\\doc.pdf',
      pageCount: 0,
      pages: [],
      wordPageCount: 0,
    });
  });

  test('requires one valid JSON line and consistent page counts', () => {
    expect(() => parseRenderManifest('not json')).toThrow();
    expect(() => parseRenderManifest('{"pdf":"x","pageCount":1,"pages":[],"wordPageCount":1}')).toThrow('invalid manifest');
    expect(() => parseRenderManifest('{"pdf":"x","pageCount":0,"pages":[],"wordPageCount":0}\n{}')).toThrow('exactly one');
  });
});
