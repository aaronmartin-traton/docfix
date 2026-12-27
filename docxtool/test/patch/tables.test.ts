import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { loadModel } from '../../src/model/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import type { Op } from '../../src/plan/types.ts';
import { NS } from '../../src/xml/index.ts';
import { buildDocx } from '../support/docx.ts';

const W = NS.w;
const context = { author: 'Table Author', initials: 'TA', date: '2026-10-26T12:00:00Z', tracked: true } as const;

function para(text: string): string {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function cell(text: string, properties = '', paragraphProperties = '', runProperties = ''): string {
  const paragraph = `<w:p>${paragraphProperties}<w:r>${runProperties}<w:t>${text}</w:t></w:r></w:p>`;

  return `<w:tc>${properties ? `<w:tcPr>${properties}</w:tcPr>` : ''}${paragraph}</w:tc>`;
}

function row(...cells: string[]): string {
  return `<w:tr>${cells.join('')}</w:tr>`;
}

function table(...rows: string[]): string {
  return `<w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
}

function model(body: string) {
  const xml = `<w:document xmlns:w="${W}" xmlns:w14="${NS.w14}"><w:body>${body}</w:body></w:document>`;

  return loadModel(DocxPackage.open(buildDocx(new Map([['word/document.xml', xml]]))));
}

function output(bytes: Uint8Array) {
  return loadModel(DocxPackage.open(bytes));
}

function xmlText(target: ReturnType<typeof model>): string {
  const bytes = target.pkg.bytes('word/document.xml');

  return target.pkg.xml('word/document.xml').text(0, bytes.length);
}

describe('table patch operations', () => {
  test('inserts tracked and direct rows from a keyed template and preserves cell properties', () => {
    const target = model(table(
      row(cell('key', '<w:tcW w:w="1111" w:type="dxa"/>', '<w:pPr><w:jc w:val="center"/></w:pPr>', '<w:rPr><w:b/></w:rPr>'), cell('value', '<w:tcW w:w="2222" w:type="dxa"/>')),
      row(cell('tail', '<w:tcW w:w="3333" w:type="dxa"/>'), cell('end', '<w:tcW w:w="4444" w:type="dxa"/>')),
    ));

    const op: Op = { op: 'insertRow', table: 't0', after: 't0:r0', cells: ['new-key', 'new-value'], tracked: true };
    const tracked = output(applyOps(target, [op], context, undefined).bytes);
    const trackedTable = tracked.block('t0');

    expect(trackedTable?.kind).toBe('tbl');

    if (trackedTable?.kind !== 'tbl') throw new Error('Expected table');
    expect(trackedTable.rows).toHaveLength(3);
    expect(trackedTable.rows[1]?.revision?.kind).toBe('ins');
    expect(trackedTable.rows[1]?.cells.map((item) => item.text('accepted'))).toEqual(['new-key', 'new-value']);
    expect(trackedTable.rows[1]?.cells[0]?.blocks).toHaveLength(1);
    expect(xmlText(tracked)).toContain('<w:tcW w:w="1111" w:type="dxa"/>');
    expect(xmlText(tracked)).toContain('<w:tcW w:w="2222" w:type="dxa"/>');
    expect(xmlText(tracked)).toContain('<w:jc w:val="center"/>');
    expect(xmlText(tracked)).toContain('<w:rPr><w:b/></w:rPr>');

    const direct = output(applyOps(target, [{ ...op, tracked: false }], context, undefined).bytes);
    const directTable = direct.block('t0');

    expect(directTable?.kind === 'tbl' ? directTable.rows[1]?.revision : undefined).toBeUndefined();
    expect(directTable?.kind === 'tbl' ? directTable.rows[1]?.cells.map((item) => item.text('original')) : []).toEqual(['new-key', 'new-value']);
    expect(xmlText(direct)).not.toContain('<w:ins');
  });

  test('deletes a row as a tracked revision or removes it directly', () => {
    const target = model(table(row(cell('remove'), cell('row')), row(cell('keep'), cell('row'))));
    const tracked = output(applyOps(target, [{ op: 'deleteRow', loc: 't0:r0' }], context, undefined).bytes);
    const trackedTable = tracked.block('t0');

    expect(trackedTable?.kind === 'tbl' ? trackedTable.rows[0]?.revision?.kind : undefined).toBe('del');

    const direct = output(applyOps(target, [{ op: 'deleteRow', loc: 't0:r0', tracked: false }], context, undefined).bytes);
    const directTable = direct.block('t0');

    expect(directTable?.kind === 'tbl' ? directTable.rows : []).toHaveLength(1);
    expect(directTable?.kind === 'tbl' ? directTable.rows[0]?.text('accepted') : '').toBe('keep\trow');
  });

  test('sets cell text through tracked and direct text edits and removes extra paragraphs', () => {
    const target = model(table(row(`<w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr>${para('before')}<w:p><w:r><w:t>extra</w:t></w:r></w:p></w:tc>`, cell('other'))));
    const tracked = output(applyOps(target, [{ op: 'setCell', loc: 't0:r0:c0', text: 'after' }], context, undefined).bytes);
    const trackedTable = tracked.block('t0');

    const trackedCell = trackedTable?.kind === 'tbl' ? trackedTable.rows[0]?.cells[0] : undefined;
    expect(trackedCell?.text('accepted')).toBe('after\n');
    expect(trackedCell?.text('original')).toBe('before\nextra');
    expect(trackedCell?.blocks[1]?.kind === 'p' ? trackedCell.blocks[1].markRevision?.kind : undefined).toBe('del');

    const direct = output(applyOps(target, [{ op: 'setCell', loc: 't0:r0:c0', text: 'direct', tracked: false }], context, undefined).bytes);
    const directTable = direct.block('t0');

    expect(directTable?.kind === 'tbl' ? directTable.rows[0]?.cells[0]?.text('accepted') : '').toBe('direct');
    expect(directTable?.kind === 'tbl' ? directTable.rows[0]?.cells[0]?.blocks : []).toHaveLength(1);
  });

  test('refuses deleting a vertical-merge start unless all continuation rows are also deleted', () => {
    const target = model(table(
      row(cell('merged', '<w:vMerge w:val="restart"/>'), cell('top')),
      row(cell('', '<w:vMerge/>'), cell('middle')),
      row(cell('', '<w:vMerge w:val="continue"/>'), cell('bottom')),
      row(cell('keep'), cell('tail')),
    ));

    try {
      applyOps(target, [{ op: 'deleteRow', loc: 't0:r0', tracked: false }], context, undefined);
      throw new Error('Expected vertical merge deletion to be refused');
    } catch (error) {
      if (!(error instanceof DocxError)) throw error;
      expect(error.code).toBe('ANCHOR_AMBIGUOUS');
      expect(error.message).toContain('t0:r1');
    }

    const inserted = output(applyOps(target, [{ op: 'insertRow', table: 't0', after: 't0:r1', cells: ['continued', 'value'], tracked: false }], context, undefined).bytes);
    const insertedTable = inserted.block('t0');

    expect(insertedTable?.kind === 'tbl' ? insertedTable.rows[2]?.cells[0]?.vMerge : undefined).toBe('continue');
    expect(xmlText(inserted)).toContain('<w:vMerge/>');

    const result = output(applyOps(target, [
      { op: 'deleteRow', loc: 't0:r0', tracked: false },
      { op: 'deleteRow', loc: 't0:r1', tracked: false },
      { op: 'deleteRow', loc: 't0:r2', tracked: false },
    ], context, undefined).bytes);

    const resultTable = result.block('t0');

    expect(resultTable?.kind === 'tbl' ? resultTable.rows : []).toHaveLength(1);
    expect(resultTable?.kind === 'tbl' ? resultTable.rows[0]?.text('accepted') : '').toBe('keep\ttail');
  });

  test('uses one value per physical template cell and preserves gridSpan', () => {
    const target = model(table(row(
      cell('wide', '<w:gridSpan w:val="2"/><w:tcW w:w="3000" w:type="dxa"/>'),
      cell('last', '<w:tcW w:w="3000" w:type="dxa"/>'),
    )));

    const result = output(applyOps(target, [{ op: 'insertRow', table: 't0', after: 't0:r0', cells: ['one', 'two'], tracked: false }], context, undefined).bytes);
    const resultTable = result.block('t0');

    expect(resultTable?.kind === 'tbl' ? resultTable.rows[1]?.cells.map((item) => item.gridSpan) : []).toEqual([2, 1]);
    expect(resultTable?.kind === 'tbl' ? resultTable.rows[1]?.cells.map((item) => item.text('accepted')) : []).toEqual(['one', 'two']);
    expect(xmlText(result)).toContain('<w:gridSpan w:val="2"/>');

    try {
      applyOps(target, [{ op: 'insertRow', table: 't0', after: 't0:r0', cells: ['too-few'], tracked: false }], context, undefined);
      throw new Error('Expected the physical cell count mismatch to fail');
    } catch (error) {
      if (!(error instanceof DocxError)) throw error;
      expect(error.code).toBe('USAGE');
    }
  });

  test('cancels a prior inserted row during tracked table deletion', () => {
    const inserted = `<w:tr><w:trPr><w:ins w:id="7"/></w:trPr><w:tc>${para('Inserted row')}</w:tc></w:tr>`;
    const target = model(table(inserted, row(cell('Existing'))));
    const result = output(applyOps(target, [{ op: 'deleteBlocks', loc: 't0' }], context, undefined).bytes);
    const resultTable = result.block('t0');

    expect(resultTable?.kind === 'tbl' ? resultTable.rows : []).toHaveLength(1);
    expect(resultTable?.kind === 'tbl' ? resultTable.rows[0]?.revision?.kind : undefined).toBe('del');
    expect(resultTable?.kind === 'tbl' ? resultTable.rows[0]?.cells[0]?.text('original') : undefined).toBe('Existing');
  });
});
