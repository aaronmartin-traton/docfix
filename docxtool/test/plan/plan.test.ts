import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { diffModels } from '../../src/diff/index.ts';
import type { DiffResult } from '../../src/diff/types.ts';
import { loadModel } from '../../src/model/index.ts';
import type { Comment, DocModel, Field } from '../../src/model/types.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { getProfile } from '../../src/profiles/index.ts';
import { compilePlan, formatOps, parseOps } from '../../src/plan/index.ts';
import type { Op } from '../../src/plan/types.ts';
import { buildDocx } from '../support/docx.ts';

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WORD14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

function escapeXml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function paragraph(text: string, paraId: string): string {
  return `<w:p w14:paraId="${paraId}"><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function plainParagraph(text: string): string {
  return `<w:p><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function cell(text: string): string {
  return `<w:tc>${paragraph(text, `cell-${text.replace(/[^A-Za-z0-9]/g, '')}`)}</w:tc>`;
}

function row(values: readonly string[]): string {
  return `<w:tr>${values.map((value) => cell(value)).join('')}</w:tr>`;
}

interface RichPair {
  readonly a: DocModel;
  readonly b: DocModel;
  readonly diff: DiffResult;
}

function table(rows: readonly string[]): string {
  return `<w:tbl>${rows.join('')}</w:tbl>`;
}

function requirementBox(body: string, modified: string): string {
  return table([`<w:tr><w:tc>${paragraph('AER576_1 Brake control requirement', 'req-head')}${paragraph(body, 'req-body')}<w:p w14:paraId="req-mod"><w:r><w:t>Last Modified in</w:t><w:tab/><w:t>${modified}</w:t></w:r></w:p></w:tc></w:tr>`]);
}

function document(content: string): string {
  return `<w:document xmlns:w="${WORD_NS}" xmlns:w14="${WORD14_NS}"><w:body>${content}<w:sectPr/></w:body></w:document>`;
}

function comment(id: string, overrides: Partial<Comment> = {}): Comment {
  return {
    id,
    author: 'Ada',
    initials: 'A',
    date: '2026-01-01T00:00:00Z',
    text: 'Existing note',
    paraId: `comment-${id}`,
    parentId: undefined,
    done: false,
    anchorLoc: 'p0',
    anchorText: 'Start',
    ...overrides,
  };
}

function model(content: string, comments: readonly Comment[] = [], fields: readonly Field[] = []): DocModel {
  const base = loadModel(DocxPackage.open(buildDocx(new Map([['word/document.xml', document(content)]]))));

  return { ...base, comments, fields };
}

function pair(a: DocModel, b: DocModel, profile = 'generic'): DiffResult {
  return diffModels(a, b, getProfile(profile), 'original', 'A', 'B');
}

function richPair(): RichPair {
  const aContent = [
    paragraph('Start', 'start'),
    paragraph('Old sentence', 'change'),
    paragraph('Move me', 'move'),
    paragraph('Delete me', 'drop'),
    paragraph('Tail', 'tail'),
    table([
      row(['Signal Name', 'Description']),
      row(['brakeSignal', 'Old description']),
      row(['removedSignal', 'Obsolete row']),
    ]),
    requirementBox('Requirement body old wording.', 'TW2618'),
  ].join('');

  const bContent = [
    paragraph('Start', 'start'),
    paragraph('New sentence', 'change'),
    paragraph('Tail', 'tail'),
    paragraph('Move me', 'move'),
    paragraph('Added paragraph', 'added'),
    table([
      row(['Signal Name', 'Description']),
      row(['brakeSignal', 'New description']),
      row(['addedSignal', 'New row']),
    ]),
    requirementBox('Requirement body new wording.', 'TW2618'),
  ].join('');

  const a = model(aContent, [
    comment('lost', { text: 'Lost note', paraId: 'lost-comment' }),
    comment('done', { text: 'State note', paraId: 'done-comment' }),
  ], []);

  const b = model(bContent, [
    comment('done', { text: 'State note', paraId: 'done-comment', done: true }),
    comment('added-comment', { text: 'New note', paraId: 'new-comment' }),
  ], [{ loc: 'p0:f0', part: 'word/document.xml', instr: 'AUTHOR', result: 'Ada' }]);

  return { a, b, diff: pair(a, b, 'ae') };
}

describe('plan JSONL', () => {
  test('formats and parses operation records losslessly', () => {
    const ops: Op[] = [
      { op: 'replaceText', id: 'replace', tracked: false, loc: 'p0', find: 'old', occurrence: 2, text: 'new' },
      { op: 'insertText', loc: 'p0', after: 'left', occurrence: 1, text: ' middle' },
      { op: 'deleteText', loc: 'p1', find: 'remove', occurrence: 1 },
      { op: 'insertParagraphs', before: 'p1', paragraphs: ['one', 'two'], template: 'p0' },
      { op: 'deleteBlocks', loc: 'p2..p4' },
      { op: 'copyBlocks', from: 'p3..p4', after: 'p2' },
      { op: 'insertRow', table: 't0', after: 't0:r0', cells: ['left', 'right'] },
      { op: 'copyRow', from: 't1:r2', table: 't0', before: 't0:r1' },
      { op: 'deleteRow', loc: 't0:r3' },
      { op: 'setCell', loc: 't0:r1:c0', text: 'updated' },
      { op: 'addComment', loc: 'p0', find: 'phrase', text: 'note' },
      { op: 'replyComment', comment: 'c1', text: 'reply' },
      { op: 'resolveComment', comment: 'c1' },
      { op: 'reopenComment', comment: 'c1' },
      { op: 'deleteComment', comment: 'c1' },
      { op: 'acceptRevision', revision: 'rev1' },
      { op: 'rejectRevision', revision: 'rev2' },
    ];

    const jsonl = formatOps(ops);

    expect(jsonl.split('\n')).toHaveLength(ops.length);
    expect(parseOps(jsonl)).toEqual(ops);
  });

  test('rejects unknown keys and operations, missing fields, and bad anchors with line numbers', () => {
    const invalid: readonly (readonly [string, string])[] = [
      ['{}', 'op must be a string'],
      ['{"op":"unknown"}', 'unknown operation'],
      ['{"op":"deleteBlocks","loc":"p0","extra":1}', 'unknown field'],
      ['{"op":"replaceText","loc":"p0"}', 'missing required field "text"'],
      ['{"op":"insertText","loc":"p0","text":"x"}', 'exactly one of'],
      ['{"op":"insertText","loc":"p0","after":"a","before":"b","text":"x"}', 'exactly one of'],
      ['{"op":"insertParagraphs","paragraphs":["x"]}', 'exactly one of'],
      ['{"op":"replaceText","loc":"p0","text":"x","occurrence":1}', 'occurrence requires'],
      ['{"op":"deleteText","loc":"p0","find":"x","occurrence":0}', 'positive integer'],
    ];

    for (const [json, message] of invalid) {
      try {
        parseOps(`{"op":"deleteBlocks","loc":"p0"}\n${json}`);
      } catch (error) {
        expect(error).toBeInstanceOf(DocxError);

        if (error instanceof DocxError) {
          expect(error.code).toBe('USAGE');
          expect(error.message).toContain('line 2');
          expect(error.message).toContain(message);
        }

        continue;
      }

      throw new Error(`Expected invalid JSONL record to fail: ${json}`);
    }
  });
});

describe('plan compiler', () => {
  test('compiles paragraph add/remove/change/move, keyed rows, cell edits, comments, and reports unsupported kinds', () => {
    const { a, b, diff } = richPair();
    const result = compilePlan(diff, a, b, 'all');

    expect(result.ops).toContainEqual({ op: 'replaceText', loc: 'p1', text: 'New sentence' });
    expect(result.ops).toContainEqual({ op: 'deleteBlocks', loc: 'p3' });
    expect(result.ops).toContainEqual(expect.objectContaining({ op: 'copyBlocks', from: 'p4' }));
    expect(result.ops).toContainEqual(expect.objectContaining({ op: 'deleteBlocks', loc: 'p2' }));
    expect(result.ops).toContainEqual(expect.objectContaining({ op: 'copyBlocks', from: 'p3' }));
    expect(result.ops).toContainEqual(expect.objectContaining({ op: 'copyRow', from: 't0:r2', table: 't0', after: 't0:r1' }));
    expect(result.ops).toContainEqual({ op: 'deleteRow', loc: 't0:r2' });
    expect(result.ops).toContainEqual({ op: 'setCell', loc: 't0:r1:c1', text: 'New description' });
    expect(result.ops).toContainEqual({ op: 'deleteComment', comment: 'lost' });
    expect(result.ops).toContainEqual(expect.objectContaining({ op: 'addComment', loc: 'p0', text: 'New note' }));
    expect(result.ops).toContainEqual({ op: 'resolveComment', comment: 'done' });
    expect(result.skipped).toContainEqual(expect.objectContaining({ hunk: expect.any(String), reason: expect.stringContaining('field') }));
    expect(result.ops.every((op) => op.op !== 'replaceText' || !op.loc.startsWith('t0:'))).toBe(true);
  });

  test('anchors after the sequence-aligned occurrence of repeated text', () => {
    const a = model([
      plainParagraph('prefix'),
      plainParagraph('repeated'),
      plainParagraph('repeated'),
      plainParagraph('tail'),
    ].join(''));

    const b = model([
      plainParagraph('inserted one'),
      plainParagraph('inserted two'),
      plainParagraph('inserted three'),
      plainParagraph('prefix'),
      plainParagraph('repeated'),
      plainParagraph('repeated'),
      plainParagraph('inserted after repeats'),
      plainParagraph('tail'),
    ].join(''));

    const result = compilePlan(pair(a, b), a, b, 'all');

    expect(result.skipped).toEqual([]);
    expect(result.ops).toContainEqual({ op: 'copyBlocks', from: 'p6', after: 'p2' });
  });

  test('expands requirement hunks to nested paragraph body hunks', () => {
    const { a, b, diff } = richPair();
    const requirement = diff.hunks.find((hunk) => hunk.kind === 'requirement');

    expect(requirement).toBeDefined();

    if (requirement === undefined) throw new Error('Expected the fixture to produce a requirement hunk.');
    const result = compilePlan(diff, a, b, [requirement.id]);

    expect(result.skipped).toEqual([]);
    expect(result.ops).toHaveLength(1);
    expect(result.ops[0]).toMatchObject({ op: 'replaceText', loc: 't1:r0:c0:p1', text: 'Requirement body new wording.' });
  });


  test('selects the exact table occurrence when an ID has multiple additions', () => {
    const narrativeA = plainParagraph('AER576_9 Old prose mention.');
    const narrativeB = plainParagraph('AER576_9 Updated prose mention.');
    const sharedRows = ['Shared context one.', 'Shared context two.', 'Shared context three.'].map((text) => row([text]));

    const a = model(`${narrativeA}${table([
      ...sharedRows,
      `<w:tr><w:tc>${paragraph('Old first heading', 'first-head')}${paragraph('Old first detail.', 'first-body')}</w:tc></w:tr>`,
      `<w:tr><w:tc>${paragraph('Old second heading', 'second-head')}${paragraph('Old second detail.', 'second-body')}</w:tc></w:tr>`,
    ])}`);

    const b = model(`${narrativeB}${table([
      ...sharedRows,
      `<w:tr><w:tc>${paragraph('AER576_9 First table requirement', 'first-head')}${paragraph('First table detail.', 'first-body')}</w:tc></w:tr>`,
      `<w:tr><w:tc>${paragraph('AER576_9 Second table requirement', 'second-head')}${paragraph('Second table detail.', 'second-body')}</w:tc></w:tr>`,
    ])}`);

    const diff = pair(a, b, 'ae');

    const requirement = diff.hunks.find((hunk) => hunk.kind === 'requirement' && hunk.newLoc === 't0:r3:c0:p0');

    if (requirement === undefined) throw new Error('Expected the first table occurrence to produce a requirement hunk.');

    const result = compilePlan(diff, a, b, [requirement.id]);

    expect(result.skipped).toEqual([]);
    expect(result.ops.length).toBeGreaterThan(0);
    expect(result.ops.every((op) => JSON.stringify(op).includes('t0:r3'))).toBe(true);
  });
  test('expands a requirement spanning table rows to body edits in its other column', () => {
    const spanning = (body: string): string => table([
      `<w:tr><w:tc>${paragraph('AER576_2', 'req2-id')}</w:tc><w:tc>${paragraph(body, 'req2-body')}</w:tc></w:tr>`,
      `<w:tr><w:tc><w:p w14:paraId="req2-mod"><w:r><w:t>Last Modified in TW2618</w:t></w:r></w:p></w:tc><w:tc>${plainParagraph('')}</w:tc></w:tr>`,
    ]);

    const a = model(spanning('Old wording.'));
    const b = model(spanning('New wording.'));
    const diff = pair(a, b, 'ae');
    const requirement = diff.hunks.find((hunk) => hunk.kind === 'requirement');

    if (requirement === undefined) throw new Error('Expected the fixture to produce a requirement hunk.');
    const result = compilePlan(diff, a, b, [requirement.id]);

    expect(result.skipped).toEqual([]);
    expect(result.ops).toHaveLength(1);
    expect(result.ops[0]).toMatchObject({ op: 'setCell', loc: 't0:r0:c1', text: 'New wording.' });
  });

  test('reports non-compilable selected hunks and rejects unknown hunk ids', () => {
    const a = model(paragraph('Old', 'p'));
    const b = model(paragraph('New', 'p'), [], [{ loc: 'p0:f0', part: 'word/document.xml', instr: 'AUTHOR', result: 'Ada' }]);
    const diff = pair(a, b);
    const field = diff.hunks.find((hunk) => hunk.kind === 'field');

    expect(field).toBeDefined();

    if (field !== undefined) expect(compilePlan(diff, a, b, [field.id]).skipped).toEqual([{ hunk: field.id, reason: 'field hunks are not supported by the plan compiler' }]);

    expect(() => compilePlan(diff, a, b, ['h999'])).toThrow('Unknown hunk id: h999');
  });

  test('skips TOC field results and changed paragraph ranges instead of emitting text ops', () => {
    const { a, b, diff } = richPair();
    const template = diff.hunks[0];

    if (template === undefined) throw new Error('Expected a diff hunk template.');

    const toc = {
      ...template,
      id: 'toc-range',
      kind: 'paragraph' as const,
      op: 'changed' as const,
      key: 'TOC',
      oldLoc: 'p0..p1',
      newLoc: 'p0..p1',
    };

    const regular = { ...toc, id: 'regular-range', key: undefined };
    const tocResult = compilePlan({ ...diff, hunks: [toc] }, a, b, [toc.id]);
    const rangeResult = compilePlan({ ...diff, hunks: [regular] }, a, b, [regular.id]);

    expect(tocResult.ops).toEqual([]);
    expect(tocResult.skipped).toEqual([{ hunk: toc.id, reason: 'TOC field result: update fields in Word (F9) after patching' }]);
    expect(rangeResult.ops).toEqual([]);
    expect(rangeResult.skipped).toEqual([{ hunk: regular.id, reason: 'range paragraph changes are not supported by the plan compiler' }]);
  });
});
