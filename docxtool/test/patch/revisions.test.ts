import { describe, expect, test } from 'bun:test';
import { loadModel, type DocModel } from '../../src/model/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import type { Op } from '../../src/plan/types.ts';
import { NS } from '../../src/xml/index.ts';
import { buildDocx } from '../support/docx.ts';

const W = NS.w;
const context = { author: 'Revision Author', initials: 'RA', date: '2026-10-26T12:00:00Z', tracked: true } as const;

function document(body: string): string {
  return `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`;
}

function model(bytes: Uint8Array): DocModel {
  return loadModel(DocxPackage.open(bytes));
}

function patch(xml: string, op: Op): DocModel {
  const target = model(buildDocx(new Map([['word/document.xml', document(xml)]])));
  const output = applyOps(target, [op], context, undefined).bytes;

  return model(output);
}

function paragraphText(target: DocModel, loc: string): string | undefined {
  const block = target.block(loc);

  return block?.kind === 'p' ? block.text('accepted') : undefined;
}

const textCases = [
  { kind: 'ins', xml: '<w:ins w:id="7"><w:r><w:t>inserted</w:t></w:r></w:ins>', accept: 'inserted', reject: '' },
  { kind: 'del', xml: '<w:del w:id="7"><w:r><w:delText>deleted</w:delText></w:r></w:del>', accept: '', reject: 'deleted' },
  { kind: 'moveFrom', xml: '<w:moveFrom w:id="7"><w:r><w:t>moved away</w:t></w:r></w:moveFrom>', accept: '', reject: 'moved away' },
  { kind: 'moveTo', xml: '<w:moveTo w:id="7"><w:r><w:t>moved here</w:t></w:r></w:moveTo>', accept: 'moved here', reject: '' },
] as const;

describe('revision accept and reject patch operations', () => {
  for (const revision of textCases) {
    test(`accepts and rejects w:${revision.kind}`, () => {
      const body = `<w:p>${revision.xml}</w:p>`;
      const accepted = patch(body, { op: 'acceptRevision', revision: '7' });
      const rejected = patch(body, { op: 'rejectRevision', revision: '7' });

      expect(paragraphText(accepted, 'p0')).toBe(revision.accept);
      expect(paragraphText(rejected, 'p0')).toBe(revision.reject);
    });
  }

  test('cancels a prior insertion when tracking block deletion', () => {
    const target = model(buildDocx(new Map([['word/document.xml', document('<w:p><w:r><w:t>Old </w:t></w:r><w:ins w:id="7" w:author="Earlier Author"><w:r><w:t>inserted</w:t></w:r></w:ins></w:p>')]])));
    const result = applyOps(target, [{ op: 'deleteBlocks', loc: 'p0' }], context, undefined);
    const output = model(result.bytes);
    const before = target.block('p0');
    const after = output.block('p0');

    expect(before?.kind === 'p' ? before.text('original') : undefined).toBe('Old ');
    expect(after?.kind === 'p' ? after.text('original') : undefined).toBe('Old ');
    expect(after?.kind === 'p' ? after.text('accepted') : undefined).toBe('');
  });

  test('accepts and rejects paragraph-mark revisions by merging the removed boundary', () => {
    const deletedMark = '<w:p><w:pPr><w:rPr><w:del w:id="12"/></w:rPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>';
    const acceptedDeletion = patch(deletedMark, { op: 'acceptRevision', revision: '12' });
    const rejectedDeletion = patch(deletedMark, { op: 'rejectRevision', revision: '12' });
    const insertedMark = deletedMark.replace('<w:del w:id="12"/>', '<w:ins w:id="12"/>');
    const acceptedInsertion = patch(insertedMark, { op: 'acceptRevision', revision: '12' });
    const rejectedInsertion = patch(insertedMark, { op: 'rejectRevision', revision: '12' });

    expect(paragraphText(acceptedDeletion, 'p0')).toBe('FirstSecond');
    expect(rejectedDeletion.block('p1')?.kind === 'p').toBe(true);
    expect(acceptedInsertion.block('p1')?.kind === 'p').toBe(true);
    expect(paragraphText(rejectedInsertion, 'p0')).toBe('FirstSecond');
  });

  test('accepts and rejects row insertion and deletion revisions', () => {
    const row = '<w:tbl><w:tr><w:trPr><w:del w:id="13"/></w:trPr><w:tc><w:p><w:r><w:t>row</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    const acceptedDeletion = patch(row, { op: 'acceptRevision', revision: '13' });
    const rejectedDeletion = patch(row, { op: 'rejectRevision', revision: '13' });
    const insertedRow = row.replace('<w:del w:id="13"/>', '<w:ins w:id="13"/>');
    const acceptedInsertion = patch(insertedRow, { op: 'acceptRevision', revision: '13' });
    const rejectedInsertion = patch(insertedRow, { op: 'rejectRevision', revision: '13' });
    const acceptedTable = acceptedDeletion.block('t0');
    const rejectedTable = rejectedDeletion.block('t0');
    const insertedTable = acceptedInsertion.block('t0');
    const removedTable = rejectedInsertion.block('t0');

    expect(acceptedTable?.kind === 'tbl' ? acceptedTable.rows : undefined).toHaveLength(0);
    expect(rejectedTable?.kind === 'tbl' ? rejectedTable.rows : undefined).toHaveLength(1);
    expect(insertedTable?.kind === 'tbl' ? insertedTable.rows : undefined).toHaveLength(1);
    expect(removedTable?.kind === 'tbl' ? removedTable.rows : undefined).toHaveLength(0);
  });
});
