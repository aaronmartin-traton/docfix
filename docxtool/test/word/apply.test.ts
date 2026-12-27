import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { loadModel } from '../../src/model/index.ts';
import type { DocModel } from '../../src/model/types.ts';
import { applyOps } from '../../src/patch/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import type { Op } from '../../src/plan/types.ts';
import { getProfile } from '../../src/profiles/index.ts';
import { isWordSerializedMember, planComApply, verifyWordApply } from '../../src/word/apply.ts';
import { buildDocx } from '../support/docx.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const COMMENTS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const context = { author: 'Martin, Aaron (TGRAMBD)', initials: 'MA', date: '2026-10-26T12:00:00Z', tracked: true } as const;
const profile = getProfile('generic');

function paragraph(text: string): string {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function commentedParagraph(text: string, id: string): string {
  return `<w:p><w:commentRangeStart w:id="${id}"/><w:r><w:t>${text}</w:t></w:r><w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r></w:p>`;
}

function table(rows: readonly (readonly string[])[]): string {
  const grid = '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/></w:tblGrid>';
  const body = rows.map((cells) => `<w:tr>${cells.map((text) => `<w:tc>${paragraph(text)}</w:tc>`).join('')}</w:tr>`).join('');

  return `<w:tbl>${grid}${body}</w:tbl>`;
}

function document(inner: string): string {
  return `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${inner}<w:sectPr/></w:body></w:document>`;
}

function comments(ids: readonly string[]): string {
  const entries = ids.map((id) => `<w:comment w:id="${id}" w:author="Reviewer" w:initials="R" w:date="2026-01-01T00:00:00Z"><w:p><w:r><w:t>Existing ${id}</w:t></w:r></w:p></w:comment>`).join('');

  return `<w:comments xmlns:w="${W}">${entries}</w:comments>`;
}

function documentRels(commentParts: boolean): string {
  const relationships = [
    `<Relationship Id="rId10" Type="${COMMENTS_REL}" Target="comments.xml"/>`,
  ];

  if (!commentParts) relationships.length = 0;

  return `<Relationships xmlns="${RELS_NS}">${relationships.join('')}</Relationships>`;
}

function model(inner: string, commentIds: readonly string[] = []): DocModel {
  const parts = new Map<string, string>([
    ['word/document.xml', document(inner)],
    ['word/_rels/document.xml.rels', documentRels(commentIds.length > 0)],
  ]);

  if (commentIds.length > 0) parts.set('word/comments.xml', comments(commentIds));

  return loadModel(DocxPackage.open(buildDocx(parts)));
}

/**
 * Rebuilds a package with selected members replaced, the way Word's save rewrites parts.
 */
function rewrite(bytes: Uint8Array, overrides: ReadonlyMap<string, string>): Uint8Array {
  const decoder = new TextDecoder();
  const pkg = DocxPackage.open(bytes);
  const parts = new Map<string, string>();

  for (const name of pkg.partNames) {
    if (overrides.has(name)) continue;

    parts.set(name, decoder.decode(pkg.bytes(name)));
  }

  for (const [name, text] of overrides) parts.set(name, text);

  return buildDocx(parts);
}

const BODY = `${paragraph('Alpha')}${table([['Left', 'Right'], ['Left 2', 'Right 2']])}${paragraph('Bravo')}`;

describe('Word COM apply mapping', () => {
  test('resolves paragraph hints against document order, counting table paragraphs and end-of-row marks', () => {
    const target = model(BODY);

    const plan = planComApply(target, [
      { op: 'replaceText', loc: 'p0', text: 'Alpha 2' },
      { op: 'replaceText', loc: 'p1', text: 'Bravo 2' },
      { op: 'replaceText', loc: 't0:r1:c1:p0', text: 'Cell paragraph 2' },
      { op: 'setCell', loc: 't0:r1:c0', text: 'Cell 2' },
    ], true);

    // Word's Document.Paragraphs lists Alpha, row 0 cells and its end-of-row mark, row 1 cells and
    // its end-of-row mark, then Bravo: 0, 1-2, 3, 4-5, 6, 7.
    expect(plan.operations).toEqual([
      { op: 'replaceText', loc: 'p0', text: 'Alpha 2', paragraphIndex: 0 },
      { op: 'replaceText', loc: 'p1', text: 'Bravo 2', paragraphIndex: 7 },
      { op: 'replaceText', loc: 't0:r1:c1:p0', text: 'Cell paragraph 2', paragraphIndex: 5 },
      { op: 'setCell', loc: 't0:r1:c0', text: 'Cell 2', tableIndex: 0, rowIndex: 1, cellIndex: 0 },
    ]);
    expect(plan.applied.map((applied) => applied.touched)).toEqual([['p0'], ['p1'], ['t0:r1:c1:p0'], ['t0:r1:c0']]);
  });

  test('counts the end-of-row marks of nested tables', () => {
    const nested = `<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc>${paragraph('In')}</w:tc></w:tr></w:tbl>`;
    const outer = `<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc>${nested}${paragraph('Out')}</w:tc></w:tr></w:tbl>`;
    const target = model(`${outer}${paragraph('After')}`);

    const plan = planComApply(target, [{ op: 'replaceText', loc: 'p0', text: 'After 2' }], true);

    // In (0), nested end-of-row (1), Out (2), outer end-of-row (3), After (4).
    expect(plan.operations).toEqual([{ op: 'replaceText', loc: 'p0', text: 'After 2', paragraphIndex: 4 }]);
  });

  test('maps body paragraphs after every generated table row past all end-of-row marks', () => {
    for (let prefixCount = 0; prefixCount <= 2; prefixCount += 1) {
      for (let rowCount = 1; rowCount <= 5; rowCount += 1) {
        const before = Array.from({ length: prefixCount }, (_, index) => paragraph(`Before ${index}`)).join('');
        const rows = Array.from({ length: rowCount }, (_, index) => [`Left ${index}`, `Right ${index}`]);
        const target = model(`${before}${table(rows)}${paragraph('After')}`);
        const plan = planComApply(target, [{ op: 'replaceText', loc: `p${prefixCount}`, text: 'After edited' }], true);

        expect(plan.operations[0]).toMatchObject({
          op: 'replaceText',
          loc: `p${prefixCount}`,
          paragraphIndex: prefixCount + rowCount * 3,
        });
      }
    }
  });

  test('maps row, cell, paragraph insertion, and find-based text operations', () => {
    const target = model(BODY);

    const plan = planComApply(target, [
      { op: 'insertRow', table: 't0', after: 't0:r0', cells: ['A', 'B'] },
      { op: 'deleteRow', loc: 't0:r1' },
      { op: 'insertParagraphs', after: 'p0', paragraphs: ['Inserted'] },
      { op: 'replaceText', loc: 'p1', find: 'Bravo', occurrence: 1, text: 'Bravo 2' },
      { op: 'replaceText', loc: 't0:r0:c1', text: 'Right 2' },
    ], true);

    expect(plan.operations).toEqual([
      { op: 'insertRow', table: 't0', after: 't0:r0', cells: ['A', 'B'], tableIndex: 0, afterRowIndex: 0 },
      { op: 'deleteRow', loc: 't0:r1', tableIndex: 0, rowIndex: 1 },
      { op: 'insertParagraphs', after: 'p0', paragraphs: ['Inserted'], afterParagraphIndex: 0 },
      { op: 'replaceText', loc: 'p1', find: 'Bravo', occurrence: 1, text: 'Bravo 2', paragraphIndex: 7 },
      { op: 'replaceText', loc: 't0:r0:c1', text: 'Right 2', tableIndex: 0, rowIndex: 0, cellIndex: 1 },
    ]);
  });

  test('maps comment operations to a 0-based comment index and the parent anchor', () => {
    const target = model(`${commentedParagraph('Alpha', '0')}${commentedParagraph('Bravo', '1')}`, ['0', '1']);

    const plan = planComApply(target, [
      { op: 'addComment', loc: 'p0', find: 'Alpha', text: 'New comment' },
      { op: 'replyComment', comment: '0', text: 'Reply' },
      { op: 'resolveComment', comment: '0' },
      { op: 'reopenComment', comment: '1' },
      { op: 'deleteComment', comment: '1' },
    ], true);

    expect(plan.operations).toEqual([
      { op: 'addComment', loc: 'p0', find: 'Alpha', text: 'New comment', paragraphIndex: 0 },
      { op: 'replyComment', comment: '0', text: 'Reply', commentId: 0 },
      { op: 'resolveComment', comment: '0', commentId: 0 },
      { op: 'reopenComment', comment: '1', commentId: 1 },
      { op: 'deleteComment', comment: '1', commentId: 1 },
    ]);
    expect(plan.applied[0]?.touched).toEqual(['p0']);
    expect(plan.applied[1]?.touched).toEqual(['p0']);
  });

  test('rejects every unsupported operation in one USAGE error before touching Word', () => {
    const target = model(BODY);

    const ops: Op[] = [
      { op: 'insertText', loc: 'p0', text: 'x' },
      { op: 'copyRow', from: 't9:r0', table: 't0' },
      { op: 'acceptRevision', revision: 'r1' },
      { op: 'replaceText', loc: 'p0', text: 'ok' },
    ];

    try {
      planComApply(target, ops, true);
      throw new Error('expected a USAGE error');
    } catch (error) {
      expect(error).toBeInstanceOf(DocxError);
      // SAFETY: the preceding assertion established the DocxError instance.
      const failure = error as DocxError;

      expect(failure.code).toBe('USAGE');
      expect(failure.message).toContain('#0 insertText');
      expect(failure.message).toContain('#1 copyRow');
      expect(failure.message).toContain('#2 acceptRevision');
      expect(failure.message).not.toContain('#3');
    }
  });

  test('rejects locators COM cannot address and per-op tracked overrides', () => {
    const target = model(BODY, ['0']);

    const ops: Op[] = [
      { op: 'replaceText', loc: 'hdr1:p0', text: 'x' },
      { op: 'replaceText', loc: 'p0', text: 'y', tracked: false },
      { op: 'insertRow', table: 't0', cells: ['A'] },
    ];

    expect(() => planComApply(target, ops, true)).toThrow('not a paragraph in the body story');
    expect(() => planComApply(target, ops, true)).toThrow('per-op "tracked"');
    expect(() => planComApply(target, ops, true)).toThrow('insertRow requires after or before');
  });

  test('refuses original targets removed by an earlier row, cell, or comment edit', () => {
    const target = model(`${commentedParagraph('Alpha', '0')}${table([['Left', 'Right'], ['Last', 'Row']])}`, ['0']);

    expect(() => planComApply(target, [
      { op: 'deleteRow', loc: 'body:t0:r0' },
      { op: 'replaceText', loc: 't0:r0:c0:p0', text: 'Not another row' },
    ], false)).toThrow('original target t0:r0:c0:p0 is removed');
    expect(() => planComApply(target, [
      { op: 'setCell', loc: 't0:r0:c0', text: 'Replacement' },
      { op: 'insertParagraphs', before: 't0:r0:c0:p0', paragraphs: ['No original anchor'] },
    ], false)).toThrow('original target t0:r0:c0:p0 is removed');
    expect(() => planComApply(target, [
      { op: 'deleteComment', comment: '0' },
      { op: 'resolveComment', comment: '0' },
    ], false)).toThrow('comment 0 is removed');
  });

  test('never binds a row insertion to the same offset in a different table', () => {
    const target = model(`${table([['A', 'B']])}${paragraph('Between')}${table([['C', 'D']])}`);

    expect(() => planComApply(target, [
      { op: 'insertRow', table: 't0', after: 't1:r0', cells: ['Wrong target'] },
    ], false)).toThrow('t1:r0 is not a row of t0');
  });
});

describe('Word post-apply verification', () => {
  test('passes when the saved file contains exactly the planned tracked change', () => {
    const input = model(paragraph('Alpha'));
    const result = applyOps(input, [{ op: 'replaceText', loc: 'p0', text: 'Alpha changed' }], context, undefined);
    const output = loadModel(DocxPackage.open(result.bytes));
    const report = verifyWordApply(input, output, result.applied, true, profile);

    expect(report.status).toBe('PASS');
    expect(report.violations).toEqual([]);
  });

  test('fails when Word changed content outside the applied operations', () => {
    const input = model(`${paragraph('Alpha')}${paragraph('Bravo')}`);
    const planned = applyOps(input, [{ op: 'replaceText', loc: 'p0', text: 'Alpha changed' }], context, undefined);

    const actual = applyOps(input, [
      { op: 'replaceText', loc: 'p0', text: 'Alpha changed' },
      { op: 'replaceText', loc: 'p1', text: 'Bravo changed' },
    ], context, undefined);

    const output = loadModel(DocxPackage.open(actual.bytes));
    const report = verifyWordApply(input, output, planned.applied, true, profile);

    expect(report.status).toBe('FAIL');
    expect(report.violations.some((violation) => violation.check === 'planned-scope')).toBe(true);
    expect(report.violations.some((violation) => violation.message.includes('paragraph'))).toBe(true);
  });

  test('classifies the package members Word rewrites on save', () => {
    const serialized = [
      'ZIP member [Content_Types].xml changed outside the patch changedParts list.',
      'ZIP member word/_rels/document.xml.rels changed outside the patch changedParts list.',
      'ZIP member docMetadata/LabelInfo.xml changed outside the patch changedParts list.',
      'ZIP member word/media/image1.png changed outside the patch changedParts list.',
      'ZIP member docProps/core.xml changed outside the patch changedParts list.',
    ];

    for (const message of serialized) expect(isWordSerializedMember(message)).toBe(true);

    expect(isWordSerializedMember('ZIP member word/document.xml changed outside the patch changedParts list.')).toBe(false);
    expect(isWordSerializedMember('ZIP member word/comments.xml changed outside the patch changedParts list.')).toBe(false);
  });

  test('demotes a punctuation-only change outside the applied operations', () => {
    const input = model(`${paragraph('Alpha')}${paragraph('0x00 - No')}`);
    const planned = applyOps(input, [{ op: 'replaceText', loc: 'p0', text: 'Alpha changed' }], context, undefined);

    const actual = applyOps(input, [
      { op: 'replaceText', loc: 'p0', text: 'Alpha changed' },
      { op: 'replaceText', loc: 'p1', text: '0x00- No' },
    ], context, undefined);

    const output = loadModel(DocxPackage.open(actual.bytes));
    const report = verifyWordApply(input, output, planned.applied, true, profile);

    expect(report.status).toBe('PASS');
    expect(report.violations).toEqual([]);
    expect(report.warnings.some((w) => w.check === 'word-save' && w.message.includes('punctuation'))).toBe(true);
  });

  test('keeps a word change outside the applied operations as a violation', () => {
    const input = model(`${paragraph('Alpha')}${paragraph('0x00 - No')}`);
    const planned = applyOps(input, [{ op: 'replaceText', loc: 'p0', text: 'Alpha changed' }], context, undefined);

    const actual = applyOps(input, [
      { op: 'replaceText', loc: 'p0', text: 'Alpha changed' },
      { op: 'replaceText', loc: 'p1', text: '0x00- No words' },
    ], context, undefined);

    const output = loadModel(DocxPackage.open(actual.bytes));
    const report = verifyWordApply(input, output, planned.applied, true, profile);

    expect(report.status).toBe('FAIL');
    expect(report.violations.some((v) => v.check === 'planned-scope' && v.message.includes('paragraph'))).toBe(true);
  });

  test('demotes Word-serialized package members but keeps content changes as violations', () => {
    const input = model(`${paragraph('Alpha')}${paragraph('Bravo')}`);
    const planned = applyOps(input, [{ op: 'replaceText', loc: 'p0', text: 'Alpha changed' }], context, undefined);

    const actual = applyOps(input, [
      { op: 'replaceText', loc: 'p0', text: 'Alpha changed' },
      { op: 'replaceText', loc: 'p1', text: 'Bravo changed' },
    ], context, undefined);

    const decoder = new TextDecoder();
    const plannedParts = DocxPackage.open(planned.bytes);

    const contentTypes = decoder.decode(plannedParts.bytes('[Content_Types].xml'))
      .replace('encoding="UTF-8"', 'encoding="utf-8"');

    const rels = decoder.decode(plannedParts.bytes('word/_rels/document.xml.rels'))
      .replace('></Relationships>', '><!-- Word rewrote relationships --></Relationships>');

    const serialization = rewrite(planned.bytes, new Map([
      ['[Content_Types].xml', contentTypes],
      ['word/_rels/document.xml.rels', rels],
    ]));

    const serializationReport = verifyWordApply(input, loadModel(DocxPackage.open(serialization)), planned.applied, true, profile);

    expect(serializationReport.status).toBe('PASS');
    expect(serializationReport.violations).toEqual([]);
    expect(serializationReport.warnings.some((w) => w.check === 'word-save' && w.message.includes('[Content_Types].xml'))).toBe(true);
    expect(serializationReport.warnings.some((w) => w.check === 'word-save' && w.message.includes('word/_rels/document.xml.rels'))).toBe(true);
    expect(serializationReport.warnings.filter((w) => w.check === 'word-save')).toHaveLength(1);

    const contentReport = verifyWordApply(input, loadModel(DocxPackage.open(rewrite(actual.bytes, new Map([
      ['[Content_Types].xml', contentTypes],
    ])))), planned.applied, true, profile);

    expect(contentReport.status).toBe('FAIL');
    expect(contentReport.violations.some((v) => v.check === 'planned-scope' && v.message.includes('paragraph'))).toBe(true);
    expect(contentReport.warnings.some((w) => w.check === 'word-save' && w.message.includes('[Content_Types].xml'))).toBe(true);
  });
});
