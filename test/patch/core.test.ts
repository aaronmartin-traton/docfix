import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { loadModel, type DocModel, type View } from '../../src/model/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import { PatchSession } from '../../src/patch/session.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { ZipArchive } from '../../src/pkg/zip.ts';
import type { Op } from '../../src/plan/types.ts';
import { NS, descendants } from '../../src/xml/index.ts';
import { buildDocx } from '../support/docx.ts';

const W = NS.w;
const W14 = NS.w14;
const context = { author: 'Patch Author', initials: 'PA', date: '2026-10-26T12:00:00Z', tracked: true } as const;

function document(body: string): string {
  return `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${body}</w:body></w:document>`;
}

function paragraph(text: string): string {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function run(text: string, properties = ''): string {
  return `<w:r>${properties}<w:t xml:space="preserve">${text}</w:t></w:r>`;
}

function model(parts: ReadonlyMap<string, string>): DocModel {
  return loadModel(DocxPackage.open(buildDocx(parts)));
}

function outputModel(bytes: Uint8Array): DocModel {
  return loadModel(DocxPackage.open(bytes));
}

function paragraphText(target: DocModel, loc: string, view: View): string | undefined {
  const block = target.block(loc);

  return block?.kind === 'p' ? block.text(view) : undefined;
}

function xmlText(target: DocModel): string {
  const bytes = target.pkg.bytes('word/document.xml');

  return target.pkg.xml('word/document.xml').text(0, bytes.length);
}

function memberRaw(bytes: Uint8Array, name: string): Uint8Array {
  const entry = ZipArchive.read(bytes).get(name);

  if (entry === undefined) throw new Error(`Missing ZIP member ${name}`);

  return entry.raw;
}

describe('headless patch core', () => {
  test('rewrites partial run text, preserves rPr, tracks revisions, and leaves unrelated ZIP bytes intact', () => {
    const input = buildDocx(new Map([
      ['word/document.xml', document(`<w:p>${run('The quick', '<w:rPr><w:b w:val="0"/></w:rPr>')}${run(' brown fox', '<w:rPr><w:i/></w:rPr>')}</w:p><w:p><w:del w:id="14" w:author="Old"><w:r><w:delText>legacy</w:delText></w:r></w:del></w:p>`) ],
      ['customXml/item1.xml', '<item><preserve>custom bytes</preserve></item>'],
    ]));

    const target = loadModel(DocxPackage.open(input));
    const result = applyOps(target, [{ op: 'replaceText', id: 'replace', loc: 'p0', find: 'quick', text: 'slow' }], context, undefined);
    const output = outputModel(result.bytes);
    const documentXml = xmlText(output);

    const revisions = Array.from(descendants(output.pkg.xml('word/document.xml').root, W, 'del'))
      .concat(Array.from(descendants(output.pkg.xml('word/document.xml').root, W, 'ins')))
      .filter((revision) => revision.attr(W, 'author') === context.author);

    expect(paragraphText(output, 'p0', 'accepted')).toBe('The slow brown fox');
    expect(paragraphText(output, 'p0', 'original')).toBe('The quick brown fox');
    expect(documentXml).toContain('<w:rPr><w:b w:val="0"/></w:rPr>');
    expect(revisions.length).toBeGreaterThanOrEqual(2);
    expect(revisions.every((revision) => Number(revision.attr(W, 'id')) > 14)).toBe(true);
    expect(result.changedParts).toEqual(['word/document.xml']);
    expect(Array.from(memberRaw(input, 'customXml/item1.xml'))).toEqual(Array.from(memberRaw(result.bytes, 'customXml/item1.xml')));
  });

  test('applies direct replacement and merges disjoint text operations in one paragraph', () => {
    const target = model(new Map([['word/document.xml', document(paragraph('The quick brown fox'))]]));

    const ops: readonly Op[] = [
      { op: 'replaceText', id: 'quick', loc: 'p0', find: 'quick', text: 'slow', tracked: false },
      { op: 'insertText', id: 'adverb', loc: 'p0', before: 'brown', text: 'very ', tracked: false },
    ];

    const result = applyOps(target, ops, context, undefined);
    const output = outputModel(result.bytes);
    const documentXml = xmlText(output);

    expect(paragraphText(output, 'p0', 'accepted')).toBe('The slow very brown fox');
    expect(paragraphText(output, 'p0', 'original')).toBe('The slow very brown fox');
    expect(documentXml).not.toContain('<w:ins');
    expect(documentXml).not.toContain('<w:del');
    expect(result.applied.map((item) => item.touched)).toEqual([['p0'], ['p0']]);
  });

  test('throws PATCH_CONFLICT and names both overlapping operations', () => {
    const target = model(new Map([['word/document.xml', document(paragraph('alpha beta gamma'))]]));

    const ops: readonly Op[] = [
      { op: 'deleteText', id: 'first-delete', loc: 'p0', find: 'beta' },
      { op: 'replaceText', id: 'second-replace', loc: 'p0', find: 'beta gamma', text: 'delta' },
    ];

    try {
      applyOps(target, ops, context, undefined);
      throw new Error('Expected overlapping edits to fail');
    } catch (error) {
      if (!(error instanceof DocxError)) throw error;
      expect(error.code).toBe('PATCH_CONFLICT');
      expect(error.message).toContain('first-delete');
      expect(error.message).toContain('second-replace');
    }
  });

  test('inserts tracked and direct paragraphs with copied pPr and rPr', () => {
    const source = document(`<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${run('anchor', '<w:rPr><w:b/></w:rPr>')}</w:p>`);
    const target = model(new Map([['word/document.xml', source]]));
    const tracked = applyOps(target, [{ op: 'insertParagraphs', after: 'p0', paragraphs: ['new text'] }], context, undefined);
    const trackedModel = outputModel(tracked.bytes);
    const inserted = trackedModel.block('p1');
    const insertedXml = Array.from(descendants(trackedModel.pkg.xml('word/document.xml').root, W, 'p'))[1];
    const paraId = inserted?.kind === 'p' ? inserted.paraId : undefined;
    const textId = insertedXml?.attr(W14, 'textId');

    expect(paragraphText(trackedModel, 'p1', 'accepted')).toBe('new text');
    expect(paragraphText(trackedModel, 'p1', 'original')).toBe('');
    expect(inserted?.kind === 'p' ? inserted.markRevision?.kind : undefined).toBe('ins');
    expect(paraId).toMatch(/^[0-7][0-9a-f]{7}$/u);
    expect(textId).toMatch(/^[0-7][0-9a-f]{7}$/u);
    expect(paraId).not.toBe(textId);
    expect(xmlText(trackedModel)).toContain('<w:jc w:val="center"/>');
    expect(xmlText(trackedModel)).toContain('<w:rPr><w:b/></w:rPr>');

    const direct = applyOps(target, [{ op: 'insertParagraphs', after: 'p0', paragraphs: ['plain'], tracked: false }], context, undefined);
    const directModel = outputModel(direct.bytes);
    expect(paragraphText(directModel, 'p1', 'original')).toBe('plain');
    expect(xmlText(directModel)).not.toContain('<w:ins');
  });

  test('deletes paragraphs and tables in tracked and direct modes', () => {
    const body = `${paragraph('remove me')}<w:tbl><w:tr><w:tc>${paragraph('cell text')}</w:tc></w:tr></w:tbl>${paragraph('keep me')}`;
    const target = model(new Map([['word/document.xml', document(body)]]));
    const trackedParagraph = outputModel(applyOps(target, [{ op: 'deleteBlocks', loc: 'p0' }], context, undefined).bytes);

    expect(paragraphText(trackedParagraph, 'p0', 'accepted')).toBe('');
    expect(paragraphText(trackedParagraph, 'p0', 'original')).toBe('remove me');
    const deletedParagraph = trackedParagraph.block('p0');
    expect(deletedParagraph?.kind === 'p' ? deletedParagraph.markRevision?.kind : undefined).toBe('del');

    const trackedTable = outputModel(applyOps(target, [{ op: 'deleteBlocks', loc: 't0' }], context, undefined).bytes);
    const table = trackedTable.block('t0');
    expect(table?.kind).toBe('tbl');

    if (table?.kind !== 'tbl') throw new Error('Expected tracked table');
    expect(table.rows[0]?.revision?.kind).toBe('del');
    expect(table.rows[0]?.text('accepted')).toBe('');
    expect(table.rows[0]?.text('original')).toBe('cell text');

    const directParagraph = outputModel(applyOps(target, [{ op: 'deleteBlocks', loc: 'p0', tracked: false }], context, undefined).bytes);
    expect(paragraphText(directParagraph, 'p0', 'accepted')).toBe('keep me');
    const directTable = outputModel(applyOps(target, [{ op: 'deleteBlocks', loc: 't0', tracked: false }], context, undefined).bytes);
    expect(directTable.block('t0')).toBeUndefined();
    expect(paragraphText(directTable, 'p1', 'accepted')).toBe('keep me');
  });

  test('adds fresh relationships and content-type overrides transactionally', () => {
    const numbering = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="5"/><w:num w:numId="12"><w:abstractNumId w:val="5"/></w:num></w:numbering>`;

    const target = model(new Map([
      ['word/document.xml', document(paragraph('content'))],
      ['word/numbering.xml', numbering],
    ]));

    const session = new PatchSession(target);
    const first = session.addRelationship('word/document.xml', 'http://example.test/relationship/one', 'one.xml');
    const second = session.addRelationship('word/document.xml', 'http://example.test/relationship/two', 'two.xml');
    session.addPart('word/comments.xml', new TextEncoder().encode(`<w:comments xmlns:w="${W}"></w:comments>`));
    session.insertXml('word/comments.xml', '<w:comment w:id="0"/>', 0, 'comment-copy');
    session.addOverride('word/comments.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml');
    expect(new TextDecoder().decode(session.partBytes('word/comments.xml'))).toContain('<w:comment w:id="0"/>');
    session.addOverride('word/custom-part.xml', 'application/x-custom-test+xml');
    session.addDefault('png', 'image/png');
    expect(session.allocateNumId()).toBe(13);
    expect(session.allocateAbstractNumId()).toBe(6);
    const result = session.commit();
    const output = outputModel(result.bytes);

    expect(first).toBe('rId1');
    expect(second).toBe('rId2');
    expect(output.pkg.rels('word/document.xml').map((relationship) => relationship.id)).toEqual(['rId1', 'rId2']);
    expect(output.pkg.contentType('word/custom-part.xml')).toBe('application/x-custom-test+xml');
    expect(output.pkg.contentType('word/comments.xml')).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml');
    expect(output.pkg.contentType('word/image1.png')).toBe('image/png');
    expect(output.pkg.xml('word/comments.xml').root.local).toBe('comments');
    expect(result.changedParts).toEqual(['word/_rels/document.xml.rels', 'word/comments.xml', '[Content_Types].xml']);
  });

  test('deletes tab and break atoms as deleted OOXML runs', () => {
    const target = model(new Map([['word/document.xml', document('<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>A</w:t><w:tab/><w:br/><w:t>B</w:t></w:r></w:p>')]]));
    const tracked = outputModel(applyOps(target, [{ op: 'deleteText', loc: 'p0', find: '\t\n' }], context, undefined).bytes);
    const trackedXml = xmlText(tracked);

    expect(paragraphText(tracked, 'p0', 'accepted')).toBe('AB');
    expect(paragraphText(tracked, 'p0', 'original')).toBe('A\t\nB');
    expect(trackedXml).toContain('<w:del w:id=');
    expect(trackedXml).toContain('<w:tab/>');
    expect(trackedXml).toContain('<w:br/>');

    const direct = outputModel(applyOps(target, [{ op: 'deleteText', loc: 'p0', find: '\t\n', tracked: false }], context, undefined).bytes);
    expect(paragraphText(direct, 'p0', 'accepted')).toBe('AB');
    expect(xmlText(direct)).not.toContain('<w:del');
  });

  test('requires root w namespace and omits unavailable w14 paragraph ids', () => {
    const noW14 = `<w:document xmlns:w="${W}"><w:body>${paragraph('anchor')}</w:body></w:document>`;
    const target = model(new Map([['word/document.xml', noW14]]));
    const result = applyOps(target, [{ op: 'insertParagraphs', after: 'p0', paragraphs: ['inserted'] }], context, undefined);
    const output = outputModel(result.bytes);

    expect(paragraphText(output, 'p1', 'accepted')).toBe('inserted');
    const inserted = output.block('p1');
    expect(inserted?.kind === 'p' ? inserted.paraId : undefined).toBeUndefined();
    expect(xmlText(output)).not.toContain('w14:');

    const noWPrefix = `<document xmlns="${W}"><body><p><r><t>alpha</t></r></p></body></document>`;
    const invalidTarget = model(new Map([['word/document.xml', noWPrefix]]));
    expect(() => applyOps(invalidTarget, [{ op: 'replaceText', loc: 'p0', find: 'alpha', text: 'beta', tracked: false }], context, undefined))
      .toThrow(/root must declare xmlns:w/u);
  });

  test('refuses edits crossing fields or comment range markers', () => {
    const field = '<w:p><w:r><w:t>left</w:t><w:fldChar w:fldCharType="begin"/><w:instrText> DATE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>today</w:t><w:fldChar w:fldCharType="end"/><w:t>right</w:t></w:r></w:p>';
    const fieldTarget = model(new Map([['word/document.xml', document(field)]]));
    expect(() => applyOps(fieldTarget, [{ op: 'replaceText', loc: 'p0', find: 'lefttodayright', text: 'changed' }], context, undefined)).toThrow(/field instruction or boundary/u);

    const comment = '<w:p><w:r><w:t>left</w:t><w:commentRangeStart w:id="1"/><w:t>marked</w:t><w:commentRangeEnd w:id="1"/><w:t>right</w:t></w:r></w:p>';
    const commentTarget = model(new Map([['word/document.xml', document(comment)]]));
    expect(() => applyOps(commentTarget, [{ op: 'replaceText', loc: 'p0', find: 'leftmarkedright', text: 'changed' }], context, undefined)).toThrow(/comment range marker/u);
  });
});
