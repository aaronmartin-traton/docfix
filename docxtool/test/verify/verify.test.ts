import { describe, expect, test } from 'bun:test';
import { loadModel, type DocModel } from '../../src/model/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import type { AppliedOp } from '../../src/patch/types.ts';
import type { Op } from '../../src/plan/types.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { getProfile } from '../../src/profiles/index.ts';
import { locatorContainsOrAdjacent, verifyPatch } from '../../src/verify/index.ts';
import { NS } from '../../src/xml/index.ts';
import { buildDocx } from '../support/docx.ts';

const W = NS.w;
const context = { author: 'Verifier', initials: 'V', date: '2026-10-26T12:00:00Z', tracked: true } as const;
const profile = getProfile('generic');

function paragraph(text: string, paraId?: string): string {
  const identifier = paraId === undefined ? '' : ` w14:paraId="${paraId}"`;

  return `<w:p${identifier}><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function document(...paragraphs: string[]): string {
  return `<w:document xmlns:w="${W}" xmlns:w14="${NS.w14}"><w:body>${paragraphs.join('')}</w:body></w:document>`;
}

function model(parts: ReadonlyMap<string, string>): DocModel {
  return loadModel(DocxPackage.open(buildDocx(parts)));
}

function apply(modelA: DocModel, op: Op) {
  return applyOps(modelA, [op], context, undefined);
}

describe('patch verifier', () => {
  test('passes a tracked patch whose accepted changes are scoped and original view is preserved', () => {
    const input = model(new Map([['word/document.xml', document(paragraph('Before.'))]]));
    const result = apply(input, { op: 'replaceText', loc: 'p0', text: 'After.' });
    const output = loadModel(DocxPackage.open(result.bytes));
    const report = verifyPatch(input, output, result.applied, true, profile);

    expect(report).toEqual({ status: 'PASS', violations: [], warnings: [] });
  });

  test('warns without failing when an AE requirement TW token is unchanged', () => {
    const requirement = `<w:tbl><w:tr><w:tc>${paragraph('AER576_1 Requirement title')}${paragraph('Old requirement behavior')}${paragraph('Last Modified in TW2545')}</w:tc></w:tr></w:tbl>`;
    const input = model(new Map([['word/document.xml', document(requirement)]]));
    const result = apply(input, { op: 'replaceText', loc: 't0:r0:c0:p1', find: 'Old requirement behavior', text: 'Updated requirement behavior' });
    const output = loadModel(DocxPackage.open(result.bytes));
    const report = verifyPatch(input, output, result.applied, true, getProfile('ae'), result.changedParts);

    expect(report.status).toBe('PASS');
    expect(report.violations).toEqual([]);
    expect(report.warnings).toEqual([
      expect.objectContaining({
        check: 'requirement-tw-token',
        message: expect.stringMatching(/still says "Last Modified in TW\d{4}"/u),
        hunk: expect.any(String),
      }),
    ]);
  });

  test('scopes a requirement spanning table rows to edits in its other columns', () => {
    const row = (...cells: string[]) => `<w:tr>${cells.map((cell) => `<w:tc>${cell}</w:tc>`).join('')}</w:tr>`;
    const requirement = `<w:tbl>${row(paragraph('AER576_1 Requirement title'), paragraph('Old requirement behavior'))}${row(paragraph('Last Modified in TW2545'), paragraph('Notes'))}</w:tbl>`;
    const input = model(new Map([['word/document.xml', document(requirement)]]));
    const result = apply(input, { op: 'setCell', loc: 't0:r0:c1', text: 'Updated requirement behavior' });
    const output = loadModel(DocxPackage.open(result.bytes));
    const report = verifyPatch(input, output, result.applied, true, getProfile('ae'), result.changedParts);

    expect(report.violations).toEqual([]);
    expect(report.status).toBe('PASS');
  });

  test('accepts edited paragraphs inside single-paragraph cell hunks', () => {
    for (let trial = 0; trial < 8; trial += 1) {
      const before = `Cell before ${trial}`;
      const after = `Cell after ${trial}`;
      const cell = `<w:tbl><w:tr><w:tc>${paragraph(before)}</w:tc></w:tr></w:tbl>`;
      const input = model(new Map([['word/document.xml', document(cell)]]));
      const result = apply(input, { op: 'replaceText', loc: 't0:r0:c0:p0', find: before, text: after });
      const output = loadModel(DocxPackage.open(result.bytes));
      const report = verifyPatch(input, output, result.applied, true, profile, result.changedParts);

      expect(report).toEqual({ status: 'PASS', violations: [], warnings: [] });
    }
  });

  test('accepts a declared styles.xml change only for operations that copy content', () => {
    const styles = (...ids: string[]) => `<w:styles xmlns:w="${W}">${ids.map((id) => `<w:style w:styleId="${id}"/>`).join('')}</w:styles>`;
    const body = document(paragraph('Same.'));
    const input = model(new Map([['word/document.xml', body], ['word/styles.xml', styles('A')]]));
    const output = model(new Map([['word/document.xml', body], ['word/styles.xml', styles('A', 'B')]]));
    const copy: AppliedOp[] = [{ index: 0, op: { op: 'copyBlocks', from: 'p0', after: 'p0' }, touched: ['p0'] }];
    const replace: AppliedOp[] = [{ index: 0, op: { op: 'replaceText', loc: 'p0', text: 'Same.' }, touched: ['p0'] }];

    expect(verifyPatch(input, output, copy, false, profile, ['word/document.xml', 'word/styles.xml']).violations).toEqual([]);
    expect(verifyPatch(input, output, replace, false, profile, ['word/document.xml', 'word/styles.xml']).status).toBe('FAIL');
    expect(verifyPatch(input, output, copy, false, profile, ['word/document.xml']).status).toBe('FAIL');
  });

  test('fails a hand-crafted change outside every applied locator', () => {
    const input = model(new Map([['word/document.xml', document(paragraph('First.'), paragraph('Second.'))]]));
    const output = model(new Map([['word/document.xml', document(paragraph('First.'), paragraph('Changed second.'))]]));
    const applied: AppliedOp[] = [{ index: 0, op: { op: 'replaceText', loc: 'p0', text: 'Ignored.' }, touched: ['p0'] }];
    const report = verifyPatch(input, output, applied, false, profile, ['word/document.xml']);

    expect(report.status).toBe('FAIL');
    expect(report.violations.some((violation) => violation.check === 'planned-scope' && violation.hunk !== undefined)).toBe(true);
  });

  test('fails when tracked output changes the original view', () => {
    const input = model(new Map([['word/document.xml', document(paragraph('Before.'))]]));
    const output = model(new Map([['word/document.xml', document(paragraph('Changed.'))]]));
    const applied: AppliedOp[] = [{ index: 0, op: { op: 'replaceText', loc: 'p0', text: 'Changed.' }, touched: ['p0'] }];
    const report = verifyPatch(input, output, applied, true, profile, ['word/document.xml']);

    expect(report.status).toBe('FAIL');
    expect(report.violations.some((violation) => violation.check === 'tracked-original-view')).toBe(true);
  });

  test('fails when custom XML and protected metadata change', () => {
    const baseParts = new Map([
      ['word/document.xml', document(paragraph('Same.'))],
      ['customXml/item1.xml', '<root>before</root>'],
    ]);

    const changedParts = new Map([
      ['word/document.xml', document(paragraph('Same.'))],
      ['customXml/item1.xml', '<root>after</root>'],
    ]);

    const base = model(baseParts);
    const output = model(changedParts);

    const inputWithMetadata: DocModel = {
      ...base,
      metadata: { ...base.metadata, custom: new Map([['MX_STATUS', 'Draft']]), customXmlParts: ['customXml/item1.xml'] },
    };

    const outputWithMetadata: DocModel = {
      ...output,
      metadata: { ...output.metadata, custom: new Map([['MX_STATUS', 'Released']]), customXmlParts: ['customXml/item1.xml'] },
    };

    const report = verifyPatch(inputWithMetadata, outputWithMetadata, [], false, profile, ['customXml/item1.xml']);

    expect(report.status).toBe('FAIL');
    expect(report.violations.some((violation) => violation.check === 'guard' && violation.message.includes('METADATA_CHANGED'))).toBe(true);
    expect(report.violations.some((violation) => violation.check === 'guard' && violation.message.includes('CUSTOMXML_CHANGED'))).toBe(true);
  });

  test('fails verification when AE identity properties are removed', () => {
    const base = model(new Map([['word/document.xml', document(paragraph('Same.'))]]));

    const input: DocModel = {
      ...base,
      metadata: { ...base.metadata, custom: new Map([['objectId', '123'], ['cdmObjectId', '456']]) },
    };

    const output: DocModel = { ...base, metadata: { ...base.metadata, custom: new Map() } };
    const report = verifyPatch(input, output, [], false, getProfile('ae'));

    expect(report.status).toBe('FAIL');
    expect(report.violations.filter((violation) => violation.check === 'guard').map((violation) => violation.message)).toEqual([
      'IDENTITY_MISMATCH: Document identity cdmObjectId is missing from B: A=456.',
      'IDENTITY_MISMATCH: Document identity objectId is missing from B: A=123.',
    ]);
  });

  test('fails when an unmodeled XML package part does not parse', () => {
    const input = model(new Map([
      ['word/document.xml', document(paragraph('Same.'))],
      ['word/extension.xml', '<extension/>'],
    ]));

    const output = model(new Map([
      ['word/document.xml', document(paragraph('Same.'))],
      ['word/extension.xml', '<extension>'],
    ]));

    const report = verifyPatch(input, output, [], false, profile, ['word/extension.xml']);

    expect(report.status).toBe('FAIL');
    expect(report.violations.some((violation) => violation.check === 'output-xml' && violation.message.includes('word/extension.xml'))).toBe(true);
  });

  test('fails when an untouched ZIP member differs', () => {
    const input = model(new Map([
      ['word/document.xml', document(paragraph('Before.'))],
      ['word/extension.xml', '<extension>original</extension>'],
    ]));

    const output = model(new Map([
      ['word/document.xml', document(paragraph('After.'))],
      ['word/extension.xml', '<extension>changed</extension>'],
    ]));

    const applied: AppliedOp[] = [{ index: 0, op: { op: 'replaceText', loc: 'p0', text: 'After.' }, touched: ['p0'] }];
    const report = verifyPatch(input, output, applied, false, profile, ['word/document.xml']);

    expect(report.status).toBe('FAIL');
    expect(report.violations.some((violation) => violation.check === 'untouched-parts' && violation.message.includes('extension.xml'))).toBe(true);
  });

  test('contains ranges, nested cells, and inserted blocks adjacent to anchors', () => {
    const input = model(new Map([['word/document.xml', document(paragraph('Anchor.'))]]));
    const table = `<w:tbl><w:tr><w:tc>${paragraph('Cell.')}</w:tc></w:tr></w:tbl>`;
    const output = model(new Map([['word/document.xml', document(paragraph('Anchor.'), table)]]));

    expect(locatorContainsOrAdjacent('p2..p5', 'p4')).toBe(true);
    expect(locatorContainsOrAdjacent('t3:r2:c1:p0..p5', 't3:r2:c1:p3')).toBe(true);
    expect(locatorContainsOrAdjacent('t3:r2:c1:p3', 't3:r2:c1:p4')).toBe(true);
    expect(locatorContainsOrAdjacent('t3:r2', 't3:r3')).toBe(true);
    expect(locatorContainsOrAdjacent('t3:r2:c1', 't3:r2:c2:p3')).toBe(false);
    expect(locatorContainsOrAdjacent('p0', 't0', input, output)).toBe(true);
  });
  test('matches shifted block anchors by paragraph identity', () => {
    const input = model(new Map([['word/document.xml', document(paragraph('Anchor.', 'anchor'))]]));
    const table = `<w:tbl><w:tr><w:tc>${paragraph('Cell.')}</w:tc></w:tr></w:tbl>`;
    const output = model(new Map([['word/document.xml', document(paragraph('Inserted.', 'inserted'), paragraph('Anchor.', 'anchor'), table)]]));

    expect(locatorContainsOrAdjacent('p0', 't0', input, output)).toBe(true);
  });

});
