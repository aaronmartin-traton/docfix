import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { loadModel } from '../../src/model/index.ts';
import { resolveLocator } from '../../src/model/resolve.ts';
import type { DocModel } from '../../src/model/types.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { buildDocx } from '../support/docx.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKGREL = 'http://schemas.openxmlformats.org/package/2006/relationships';

function createModel(): DocModel {
  const body = '<w:p><w:r><w:t>before</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>inside</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>';
  const relationships = `<Relationships xmlns="${PKGREL}"><Relationship Id="header" Type="${R}/header" Target="header1.xml"/></Relationships>`;

  const bytes = buildDocx(new Map([
    ['word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`],
    ['word/_rels/document.xml.rels', relationships],
    ['word/header1.xml', `<w:hdr xmlns:w="${W}"><w:p><w:r><w:t>heading</w:t></w:r></w:p></w:hdr>`],
  ]));

  return loadModel(DocxPackage.open(bytes));
}

describe('resolveLocator', () => {
  test('resolves paragraphs, tables, rows, cells, nested paragraphs, and header stories', () => {
    const model = createModel();

    const cases: { readonly loc: string; readonly kind: 'paragraph' | 'table' | 'row' | 'cell' }[] = [
      { loc: 'p0', kind: 'paragraph' },
      { loc: 'body:p0', kind: 'paragraph' },
      { loc: 't0', kind: 'table' },
      { loc: 't0:r0', kind: 'row' },
      { loc: 't0:r0:c0', kind: 'cell' },
      { loc: 't0:r0:c0:p0', kind: 'paragraph' },
      { loc: 't0:r0:c0:t0:r0:c0:p0', kind: 'paragraph' },
      { loc: 'hdr1:p0', kind: 'paragraph' },
    ];

    for (const { loc, kind } of cases) expect(resolveLocator(model, loc).kind).toBe(kind);

    const row = resolveLocator(model, 't0:r0');
    const cell = resolveLocator(model, 't0:r0:c0');
    const header = resolveLocator(model, 'hdr1:p0');

    expect(row).toMatchObject({ kind: 'row', table: { loc: 't0' }, row: { loc: 't0:r0' } });
    expect(cell).toMatchObject({ kind: 'cell', table: { loc: 't0' }, row: { loc: 't0:r0' }, cell: { loc: 't0:r0:c0' } });
    expect(header).toMatchObject({ kind: 'paragraph', paragraph: { loc: 'hdr1:p0', part: 'word/header1.xml' } });
  });

  test('resolves inclusive paragraph ranges only within their container', () => {
    const model = createModel();
    const resolved = resolveLocator(model, 'p0..p1');

    expect(resolved.kind).toBe('range');

    if (resolved.kind === 'range') expect(resolved.blocks.map((block) => block.loc)).toEqual(['p0', 't0', 'p1']);

    const nested = resolveLocator(model, 't0:r0:c0:p0..p0');

    expect(nested.kind).toBe('range');

    if (nested.kind === 'range') expect(nested.blocks.map((block) => block.loc)).toEqual(['t0:r0:c0:p0']);
  });

  test('reports malformed, missing, and cross-story locators as anchor misses', () => {
    const model = createModel();

    for (const loc of ['p99', 'p0..p99', 'p0..hdr1:p0', 'not-a-locator']) {
      try {
        resolveLocator(model, loc);
        throw new Error(`Expected ${loc} to be rejected`);
      } catch (error) {
        expect(error).toBeInstanceOf(DocxError);
        expect(error).toMatchObject({ code: 'ANCHOR_NOT_FOUND' });
      }
    }
  });
});
