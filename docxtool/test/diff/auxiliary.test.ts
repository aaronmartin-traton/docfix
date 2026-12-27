import { describe, expect, test } from 'bun:test';
import { diffComments } from '../../src/diff/comments.ts';
import { diffFields } from '../../src/diff/fields.ts';
import { diffMedia } from '../../src/diff/media.ts';
import { diffMetadata } from '../../src/diff/metadata.ts';
import { diffParts } from '../../src/diff/parts.ts';
import { diffSections } from '../../src/diff/sections.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { loadModel } from '../../src/model/index.ts';
import type { Comment, DocModel, Field, MediaItem, Metadata, Section } from '../../src/model/types.ts';
import { buildDocx } from '../support/docx.ts';

function packageFor(parts: ReadonlyMap<string, string> = new Map()): DocxPackage {
  return DocxPackage.open(buildDocx(parts));
}

function model(
  overrides: Partial<Pick<DocModel, 'comments' | 'fields' | 'sections' | 'metadata' | 'media'>> = {},
  parts: ReadonlyMap<string, string> = new Map(),
): DocModel {
  const base = loadModel(packageFor(parts));

  return { ...base, ...overrides };
}

function metadata(core = new Map<string, string>(), app = new Map<string, string>(), custom = new Map<string, string>(), customXmlParts: readonly string[] = []): Metadata {
  return { core, app, custom, customXmlParts };
}

function comment(id: string, overrides: Partial<Comment> = {}): Comment {
  return {
    id,
    author: 'Ada',
    initials: undefined,
    date: '2026-01-01T00:00:00Z',
    text: 'Existing note',
    paraId: `para-${id}`,
    parentId: undefined,
    done: false,
    anchorLoc: 'p0',
    anchorText: 'anchor',
    ...overrides,
  };
}

function section(index: number, overrides: Partial<Section> = {}): Section {
  return {
    index,
    pageWidth: 12240,
    pageHeight: 15840,
    orient: 'portrait',
    margins: { top: 1440, bottom: 1440, left: 1440, right: 1440, header: 720, footer: 720 },
    headers: new Map([['default', 'word/header1.xml']]),
    footers: new Map(),
    ...overrides,
  };
}

describe('auxiliary document diffs', () => {
  test('matches comments and reports text, done, parent, and anchor lifecycle changes', () => {
    const a = model({ comments: [comment('c1')] });

    const b = model({ comments: [comment('c1', {
      text: 'Revised note',
      done: true,
      parentId: 'parent-1',
      anchorText: 'new anchor',
      anchorLoc: 'p4',
    })] });

    const hunks = diffComments(a, b);

    expect(hunks.map((hunk) => hunk.op)).toEqual(['changed', 'changed', 'changed', 'changed', 'moved']);
    expect(hunks.map((hunk) => hunk.key)).toEqual(['c1', 'c1', 'c1', 'c1', 'c1']);
    expect(hunks[0]?.words).toEqual([
      { op: 'del', text: 'Existing' },
      { op: 'ins', text: 'Revised' },
      { op: 'eq', text: ' note' },
    ]);
    expect(hunks[1]?.notes).toEqual(['done false→true']);
    expect(hunks[2]?.notes).toEqual(['parent (none)→parent-1']);
    expect(hunks[3]?.notes).toEqual(['anchor text changed']);
    expect(hunks[4]).toMatchObject({ oldLoc: 'p0', newLoc: 'p4', notes: ['anchor moved'] });
  });

  test('attributes comment hunks to the story containing their anchor', () => {
    const document = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p></w:body></w:document>';
    const parts = new Map([['word/document.xml', document]]);
    const a = model({ comments: [comment('c1')] }, parts);
    const b = model({ comments: [comment('c1', { text: 'Updated note' })] }, parts);

    expect(diffComments(a, b)).toMatchObject([{ story: 'body' }]);
  });

  test('attributes table-cell comment hunks to the enclosing story', () => {
    const document = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>';
    const parts = new Map([['word/document.xml', document]]);
    const a = model({ comments: [comment('c1', { anchorLoc: 't0:r0:c0:p0' })] }, parts);
    const b = model({ comments: [comment('c1', { anchorLoc: 't0:r0:c0:p0', text: 'Updated note' })] }, parts);

    expect(diffComments(a, b)).toMatchObject([{ story: 'body' }]);
  });

  test('reports lost comments and newly added replies', () => {
    const a = model({ comments: [comment('lost')] });
    const b = model({ comments: [comment('reply', { parentId: 'thread-root', text: 'Reply', anchorLoc: undefined })] });
    const hunks = diffComments(a, b);

    expect(hunks).toHaveLength(2);
    expect(hunks[0]).toMatchObject({ op: 'removed', key: 'lost', notes: ['comment lost'] });
    expect(hunks[1]).toMatchObject({ op: 'added', key: 'reply', newText: 'Reply' });
  });

  test('matches comments by paraId when durable comment IDs are unavailable', () => {
    const a = model({ comments: [comment('raw-old', { paraId: 'stable-para' })] });
    const b = model({ comments: [comment('raw-new', { paraId: 'stable-para', text: 'Updated note' })] });

    expect(diffComments(a, b).map((hunk) => hunk.key)).toEqual(['raw-new']);
  });

  test('matches comments by durable id when both packages expose commentsIds', () => {
    const relationships = new Map([
      ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/word/2016/wordml/commentsIds" Target="commentsIds.xml"/></Relationships>'],
    ]);

    const a = model({ comments: [comment('durable-1', { paraId: 'old-para' })] }, relationships);
    const b = model({ comments: [comment('durable-1', { paraId: 'new-para', text: 'Updated note' })] }, relationships);

    expect(diffComments(a, b)).toMatchObject([{ op: 'changed', key: 'durable-1', oldText: 'Existing note', newText: 'Updated note' }]);
  });

  test('falls back to author/date/text and author/text comment identities', () => {
    const a = model({ comments: [
      comment('dated-old', { paraId: undefined, author: 'Ada', date: '2026-02-01', text: 'Dated note' }),
      comment('undated-old', { paraId: undefined, author: 'Bob', date: undefined, text: 'Undated note' }),
    ] });

    const b = model({ comments: [
      comment('dated-new', { paraId: undefined, author: 'Ada', date: '2026-02-01', text: 'Dated note' }),
      comment('undated-new', { paraId: undefined, author: 'Bob', date: undefined, text: 'Undated note' }),
    ] });

    expect(diffComments(a, b)).toEqual([]);
  });

  test('diffs metadata by property and folds volatile app values together', () => {
    const a = model({ metadata: metadata(
      new Map([['title', 'Old']]),
      new Map([['Pages', '2'], ['Words', '100'], ['Company', 'Old Co']]),
      new Map([['MX_STATUS', 'Draft']]),
      ['customXml/item0.xml', 'customXml/item1.xml'],
    ) });

    const b = model({ metadata: metadata(
      new Map([['title', 'New']]),
      new Map([['Pages', '3'], ['Words', '110'], ['Company', 'New Co']]),
      new Map([['MX_STATUS', 'Released']]),
      ['customXml/item1.xml', 'customXml/item2.xml'],
    ) });

    const hunks = diffMetadata(a, b);

    expect(hunks.map((hunk) => hunk.key)).toEqual(['core:title', 'app:Company', 'app:volatile', 'custom:MX_STATUS', 'customXml:customXml/item0.xml', 'customXml:customXml/item2.xml']);
    expect(hunks.find((hunk) => hunk.key === 'app:volatile')).toMatchObject({ notes: ['Pages 2→3', 'Words 100→110'] });
  });

  test('matches fields by normalized instruction and ordinal, and reports changed, added, and removed fields', () => {
    const oldFields: Field[] = [
      { loc: 'p0:f0', part: 'word/document.xml', instr: ' DOCPROPERTY  "MX_NAME" ', result: 'Old' },
      { loc: 'p1:f0', part: 'word/document.xml', instr: 'PAGE', result: '1' },
      { loc: 'p2:f0', part: 'word/document.xml', instr: 'DATE', result: 'today' },
    ];

    const newFields: Field[] = [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'DOCPROPERTY "MX_NAME"', result: 'New' },
      { loc: 'p1:f0', part: 'word/document.xml', instr: 'NUMPAGES', result: '2' },
      { loc: 'p3:f0', part: 'word/document.xml', instr: 'AUTHOR', result: 'Ada' },
    ];

    const hunks = diffFields(model({ fields: oldFields }), model({ fields: newFields }));

    expect(hunks).toHaveLength(4);
    expect(hunks.map((hunk) => [hunk.op, hunk.key])).toEqual([
      ['changed', 'DOCPROPERTY "MX_NAME"'],
      ['changed', 'NUMPAGES'],
      ['removed', 'DATE'],
      ['added', 'AUTHOR'],
    ]);
    expect(hunks[0]).toMatchObject({ oldText: 'Old', newText: 'New' });
    expect(hunks[1]).toMatchObject({ oldText: 'PAGE', newText: 'NUMPAGES', notes: ['field instruction changed'] });
  });

  test('folds numeric layout field result churn into one hunk per keyword', () => {
    const oldFields: Field[] = [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'PAGE', result: '1' },
      { loc: 'p1:f0', part: 'word/document.xml', instr: 'PAGE', result: '2' },
      { loc: 'p2:f0', part: 'word/document.xml', instr: 'PAGEREF anchorA', result: '8' },
      { loc: 'p3:f0', part: 'word/document.xml', instr: 'PAGEREF anchorB', result: '9' },
      { loc: 'p4:f0', part: 'word/document.xml', instr: 'DOCPROPERTY MX_NAME', result: 'Old' },
    ];

    const newFields: Field[] = [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'PAGE', result: '3' },
      { loc: 'p1:f0', part: 'word/document.xml', instr: 'PAGE', result: '4' },
      { loc: 'p2:f0', part: 'word/document.xml', instr: 'PAGEREF anchorA', result: '10' },
      { loc: 'p3:f0', part: 'word/document.xml', instr: 'PAGEREF anchorB', result: '11' },
      { loc: 'p4:f0', part: 'word/document.xml', instr: 'DOCPROPERTY MX_NAME', result: 'New' },
    ];

    const hunks = diffFields(model({ fields: oldFields }), model({ fields: newFields }));

    expect(hunks).toHaveLength(3);
    expect(hunks.find((hunk) => hunk.key === 'PAGE')).toMatchObject({ notes: ['2 results changed'] });
    expect(hunks.find((hunk) => hunk.key === 'PAGEREF')).toMatchObject({ notes: ['2 results changed'] });
    expect(hunks.find((hunk) => hunk.key === 'DOCPROPERTY MX_NAME')).toMatchObject({ notes: ['field result changed'] });
  });

  test('normalizes hidden bookmark names before pairing layout fields', () => {
    const oldFields: Field[] = [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'PAGEREF _Toc239934064 \\h', result: '8' },
      { loc: 'p1:f1', part: 'word/document.xml', instr: 'PAGEREF _Ref31000421 \\h', result: '9' },
      { loc: 'p2:f2', part: 'word/document.xml', instr: 'PAGEREF _Hlk574001 \\h', result: '10' },
    ];

    const newFields: Field[] = [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'PAGEREF _Toc882001004 \\h', result: '11' },
      { loc: 'p1:f1', part: 'word/document.xml', instr: 'PAGEREF _Ref88001005 \\h', result: '12' },
      { loc: 'p2:f2', part: 'word/document.xml', instr: 'PAGEREF _Hlk998802 \\h', result: '10' },
    ];

    expect(diffFields(model({ fields: oldFields }), model({ fields: newFields }))).toMatchObject([
      { key: 'PAGEREF', notes: ['2 results changed'] },
    ]);
  });

  test('omits TOC field results handled by the TOC diff', () => {
    const a = model({ fields: [{ loc: 'p0:f0', part: 'word/document.xml', instr: 'TOC \\o "1-3"', result: 'Brake 10' }] });
    const b = model({ fields: [{ loc: 'p0:f0', part: 'word/document.xml', instr: 'TOC \\o "1-3"', result: 'Brake 11' }] });

    expect(diffFields(a, b)).toEqual([]);
  });

  test('suppresses changed, added, and removed fields inside TOC result paragraphs', () => {

    const docXml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>TOC page</w:t></w:r></w:p></w:body></w:document>';
    const parts = new Map([['word/document.xml', docXml]]);

    const oldModel = model({ fields: [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'PAGEREF anchor', result: '1' },
      { loc: 'p0:f1', part: 'word/document.xml', instr: 'PAGE', result: '1' },
      { loc: 'p0:f2', part: 'word/document.xml', instr: 'DATE', result: 'today' },
    ] }, parts);

    const newModel = model({ fields: [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'PAGEREF anchor', result: '2' },
      { loc: 'p0:f3', part: 'word/document.xml', instr: 'NUMPAGES', result: '2' },
      { loc: 'p0:f2', part: 'word/document.xml', instr: 'DOCPROPERTY MX_NAME', result: 'Ada' },
    ] }, parts);

    const oldParagraph = oldModel.block('p0');
    const newParagraph = newModel.block('p0');

    if (oldParagraph?.kind !== 'p' || newParagraph?.kind !== 'p') throw new Error('Expected synthetic paragraphs');

    const oldTocModel = { ...oldModel, block(loc: string) { return loc === 'p0' ? { ...oldParagraph, fieldResult: 'TOC' } : oldModel.block(loc); } };
    const newTocModel = { ...newModel, block(loc: string) { return loc === 'p0' ? { ...newParagraph, fieldResult: 'TOC' } : newModel.block(loc); } };

    expect(diffFields(oldTocModel, newTocModel)).toEqual([]);
  });

  test('reports section dimension, margin, reference, added, and removed changes', () => {
    const oldSections = [section(0), section(1)];

    const newSections = [section(0, {
      pageWidth: 10000,
      margins: { top: 1000, bottom: 1440, left: 1440, right: 1440, header: 720, footer: 720 },
      headers: new Map([['default', 'word/header2.xml']]),
    }), section(1), section(2)];

    const changed = diffSections(model({ sections: oldSections }), model({ sections: newSections }));

    expect(changed).toHaveLength(2);
    expect(changed[0]?.notes).toEqual([
      'page width 12240→10000',
      'margin top 1440→1000',
      'header default word/header1.xml→word/header2.xml',
    ]);
    expect(changed[1]).toMatchObject({ op: 'added', key: '2' });
    expect(diffSections(model({ sections: newSections }), model({ sections: oldSections }))[1]).toMatchObject({ op: 'removed', key: '2' });
  });

  test('pairs renamed media by content hash and reports true content changes', () => {
    const a = model({ media: [
      { part: 'word/media/old.png', sha256: 'same', size: 4, referencedBy: [] },
      { part: 'word/media/change.png', sha256: 'before', size: 6, referencedBy: [] },
    ] satisfies readonly MediaItem[] });

    const b = model({ media: [
      { part: 'word/media/new.png', sha256: 'same', size: 4, referencedBy: [] },
      { part: 'word/media/change.png', sha256: 'after', size: 5, referencedBy: [] },
    ] satisfies readonly MediaItem[] });

    const hunks = diffMedia(a, b);

    expect(hunks.map((hunk) => [hunk.op, hunk.oldLoc, hunk.newLoc])).toEqual([
      ['moved', 'word/media/old.png', 'word/media/new.png'],
      ['changed', 'word/media/change.png', 'word/media/change.png'],
    ]);
  });

  test('reports only package parts not covered by specialized diffs', () => {
    const aParts = new Map([
      ['word/styles.xml', '<styles>old</styles>'],
      ['word/numbering.xml', '<numbering/>'],
      ['docProps/core.xml', '<core>old</core>'],
      ['customXml/item1.xml', '<item>old</item>'],
    ]);

    const bParts = new Map([
      ['word/styles.xml', '<styles>new</styles>'],
      ['word/settings.xml', '<settings/>'],
      ['docProps/core.xml', '<core>new</core>'],
      ['customXml/item1.xml', '<item>new</item>'],
    ]);

    const hunks = diffParts(model({}, aParts), model({}, bParts));

    expect(hunks.map((hunk) => [hunk.op, hunk.key])).toEqual([
      ['removed', 'word/numbering.xml'],
      ['added', 'word/settings.xml'],
      ['changed', 'word/styles.xml'],
    ]);
  });
});
