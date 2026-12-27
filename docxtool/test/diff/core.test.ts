import { describe, expect, test } from 'bun:test';
import { diffModels, wordDiff } from '../../src/diff/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import type { DiffResult, Hunk } from '../../src/diff/types.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { loadModel } from '../../src/model/index.ts';
import { getProfile } from '../../src/profiles/index.ts';
import type { View } from '../../src/model/types.ts';
import { buildDocx } from '../support/docx.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

function escapeXml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function paragraph(text: string, paraId?: string): string {
  const id = paraId === undefined ? '' : ` w14:paraId="${paraId}"`;

  return `<w:p${id}><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function tocEntry(title: string, page: string): string {
  return `<w:p><w:r><w:t xml:space="preserve">${escapeXml(title)}</w:t><w:tab/></w:r><w:fldSimple w:instr=" PAGEREF _TocShared "><w:r><w:t>${escapeXml(page)}</w:t></w:r></w:fldSimple></w:p>`;
}


function tocBody(entries: readonly (readonly [string, string])[]): string {
  const begin = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>';
  const end = '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
  const content: string[] = [];

  for (const [titleText, page] of entries) content.push(tocEntry(titleText, page));

  return `${begin}${content.join('')}${end}`;
}

function documentXml(body: string): string {
  return `<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`;
}

function model(body: string, extra: ReadonlyMap<string, string> = new Map()) {
  const parts = new Map<string, string>([['word/document.xml', documentXml(body)]]);

  for (const [name, content] of extra) parts.set(name, content);

  return loadModel(DocxPackage.open(buildDocx(parts)));
}

function diff(oldBody: string, newBody: string, profile = 'generic', oldParts: ReadonlyMap<string, string> = new Map(), newParts: ReadonlyMap<string, string> = new Map(), view: View = 'original'): DiffResult {
  return diffModels(model(oldBody, oldParts), model(newBody, newParts), getProfile(profile), view, 'old', 'new');
}

function row(cells: readonly string[]): string {
  return `<w:tr>${cells.map((text) => `<w:tc>${paragraph(text)}</w:tc>`).join('')}</w:tr>`;
}

function table(rows: readonly string[]): string {
  return `<w:tbl>${rows.join('')}</w:tbl>`;
}

function headerParts(part: string, text: string): ReadonlyMap<string, string> {
  return new Map([
    ['word/_rels/document.xml.rels', `<Relationships xmlns="${PKG_REL}"><Relationship Id="header" Type="${R}/header" Target="${part}"/></Relationships>`],
    [`word/${part}`, `<w:hdr xmlns:w="${W}">${paragraph(text)}</w:hdr>`],
  ]);
}

function matching(result: DiffResult, kind: Hunk['kind'], op: Hunk['op']): Hunk[] {
  const matches: Hunk[] = [];

  for (const hunk of result.hunks) if (hunk.kind === kind && hunk.op === op) matches.push(hunk);

  return matches;
}

describe('diff core', () => {
  test('reports paragraph insertions, deletions, changes, and exact-text moves deterministically', () => {
    const oldBody = [
      paragraph('Start'),
      paragraph('Move unique token'),
      paragraph('Tail'),
      paragraph('Changed old words'),
      paragraph('Delete obsolete text'),
    ].join('');

    const newBody = [
      paragraph('Start'),
      paragraph('Tail'),
      paragraph('Changed new words'),
      paragraph('Move unique token'),
      paragraph('Added fresh sentence'),
    ].join('');

    const result = diff(oldBody, newBody);
    const repeated = diff(oldBody, newBody);

    expect(matching(result, 'paragraph', 'changed').map((hunk) => [hunk.oldText, hunk.newText])).toContainEqual(['Changed old words', 'Changed new words']);
    expect(matching(result, 'paragraph', 'moved').map((hunk) => [hunk.oldText, hunk.newText])).toContainEqual(['Move unique token', 'Move unique token']);
    expect(matching(result, 'paragraph', 'removed').map((hunk) => hunk.oldText)).toContain('Delete obsolete text');
    expect(matching(result, 'paragraph', 'added').map((hunk) => hunk.newText)).toContain('Added fresh sentence');
    expect(result.hunks.map((hunk) => hunk.id)).toEqual(repeated.hunks.map((hunk) => hunk.id));
    expect(result.hunks.map((hunk) => hunk.id)).toEqual(result.hunks.map((_hunk, index) => `h${index + 1}`));
    expect(matching(result, 'paragraph', 'moved')[0]?.oldLoc).not.toBe(matching(result, 'paragraph', 'moved')[0]?.newLoc);
  });

  test('folds TOC entry titles and ignores page-number-only changes', () => {
    const before = tocBody([['Brake Function', '2'], ['Activation', '3']]);
    const pageRefresh = tocBody([['Brake Function', '9'], ['Activation', '8']]);
    const titleChange = tocBody([['Brake Control', '9'], ['Activation', '8'], ['Safety', '10']]);
    const pageOnly = diff(before, pageRefresh, 'generic');
    const toc = diff(before, titleChange, 'generic').hunks.filter((hunk) => hunk.kind === 'paragraph' && hunk.key === 'TOC');

    expect(pageOnly.hunks).toEqual([]);
    expect(toc).toHaveLength(1);
    expect(toc[0]?.op).toBe('changed');
    expect(toc[0]?.notes).toEqual(['1 entry changed, 1 added']);
    expect(toc[0]?.oldText).toBe('Brake Function\nActivation');
    expect(toc[0]?.newText).toBe('Brake Control\nActivation\nSafety');
    expect(toc[0]?.words?.map((operation) => operation.text).join('')).not.toContain('9');
  });

  test('collapses inserted paragraphs and absorbs blank entries into the run', () => {
    const before = [paragraph('Start'), paragraph('End')].join('');
    const after = [paragraph('Start'), paragraph('Added first'), '<w:p/>', paragraph('Added last'), paragraph('End')].join('');
    const added = matching(diff(before, after), 'paragraph', 'added');

    expect(added).toHaveLength(1);
    expect(added[0]?.newLoc).toBe('p1..p3');
    expect(added[0]?.newText).toBe('Added first\n\nAdded last');
    expect(added[0]?.notes).toEqual(['3 paragraphs']);
  });

  test('suppresses standalone empty-paragraph deletions', () => {
    const before = [paragraph('Start'), '<w:p/>', paragraph('End')].join('');
    const after = [paragraph('Start'), paragraph('End')].join('');

    expect(diff(before, after).hunks).toEqual([]);
  });

  test('aggregates row and paragraph revision-only changes by story', () => {
    const oldBody = [
      '<w:p><w:pPr><w:rPr><w:ins w:id="1" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t>Paragraph text</w:t></w:r></w:p>',
      '<w:tbl><w:tr><w:trPr><w:ins w:id="2" w:author="Ada"/></w:trPr><w:tc><w:p><w:r><w:t>Row text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
    ].join('');

    const newBody = [paragraph('Paragraph text'), table([row(['Row text'])])].join('');
    const result = diff(oldBody, newBody, 'generic', new Map(), new Map(), 'accepted');
    const revision = result.hunks.filter((hunk) => hunk.kind === 'revision');

    expect(revision).toHaveLength(1);
    expect(revision[0]?.story).toBe('body');
    expect(revision[0]?.key).toBe('tracked-changes');
    expect(revision[0]?.notes).toContain('A raw marks 2 → B 0');
    expect(revision[0]?.notes).toContain('1 row and 1 paragraph differ only in revision state');
    expect(result.hunks.filter((hunk) => hunk.kind === 'paragraph' || hunk.kind === 'row')).toEqual([]);
    expect(diff(newBody, newBody).hunks.filter((hunk) => hunk.kind === 'revision')).toEqual([]);
  });

  test('hides fully inserted and deleted paragraph and row revisions in their excluded views', () => {
    const input = model([
      paragraph('Start'),
      paragraph('Delete paragraph'),
      table([row(['Keep one']), row(['Keep two']), row(['Delete row'])]),
      paragraph('End'),
    ].join(''));

    const patched = applyOps(input, [
      { op: 'insertParagraphs', after: 'p0', paragraphs: ['Inserted paragraph'] },
      { op: 'deleteBlocks', loc: 'p1' },
      { op: 'deleteRow', loc: 't0:r2' },
    ], { author: 'Diff Test', initials: 'DT', date: '2026-10-26T12:00:00Z', tracked: true }, undefined);

    const output = loadModel(DocxPackage.open(patched.bytes));
    const original = diffModels(input, output, getProfile('generic'), 'original', 'input', 'output');
    const accepted = diffModels(input, output, getProfile('generic'), 'accepted', 'input', 'output');

    expect(original.hunks.filter((hunk) => hunk.kind === 'paragraph' || hunk.kind === 'row')).toEqual([]);
    expect(matching(accepted, 'paragraph', 'added').map((hunk) => hunk.newText)).toEqual(['Inserted paragraph']);
    expect(matching(accepted, 'paragraph', 'removed').map((hunk) => hunk.oldText)).toEqual(['Delete paragraph']);
    expect(matching(accepted, 'row', 'removed').map((hunk) => hunk.oldText)).toEqual(['Delete row']);
  });

  test('hides a fully deleted table in accepted view and preserves it in original view', () => {
    const input = model(table([row(['Delete table'])]));
    const patched = applyOps(input, [{ op: 'deleteBlocks', loc: 't0' }], { author: 'Diff Test', initials: 'DT', date: '2026-10-26T12:00:00Z', tracked: true }, undefined);
    const output = loadModel(DocxPackage.open(patched.bytes));
    const accepted = diffModels(input, output, getProfile('generic'), 'accepted', 'input', 'output');
    const original = diffModels(input, output, getProfile('generic'), 'original', 'input', 'output');

    expect(matching(accepted, 'table', 'removed')).toHaveLength(1);
    expect(original.hunks.filter((hunk) => hunk.kind === 'paragraph' || hunk.kind === 'table' || hunk.kind === 'row')).toEqual([]);
  });

  test('does not classify whitespace-only paragraphs as moves', () => {
    const oldBody = [paragraph('Start'), paragraph('   '), paragraph('Tail')].join('');
    const newBody = [paragraph('Start'), paragraph('Tail'), paragraph('   ')].join('');
    const result = diff(oldBody, newBody);

    expect(matching(result, 'paragraph', 'moved')).toEqual([]);
    expect(result.hunks.some((hunk) => hunk.oldText?.trim() === '' || hunk.newText?.trim() === '')).toBe(false);
  });

  test('uses shared paraId as an anchor and applies profile-specific NBSP normalization', () => {
    const oldParagraph = paragraph('Keep\u00a0spacing', 'A1');
    const sameTextDifferentId = paragraph('Keep\u00a0spacing', 'A2');
    const newParagraph = paragraph('Keep spacing', 'A1');

    expect(diff(oldParagraph, newParagraph, 'ae').hunks).toEqual([]);
    expect(matching(diff(oldParagraph, newParagraph), 'paragraph', 'changed')).toHaveLength(1);
    expect(matching(diff(oldParagraph, sameTextDifferentId), 'paragraph', 'changed')).toHaveLength(0);
  });

  test('diffs words, numbers, punctuation, and whitespace as token runs', () => {
    expect(wordDiff('Brake 42.', 'Brake 43.')).toEqual([
       { op: 'eq', text: 'Brake ' },
       { op: 'del', text: '42' },
       { op: 'ins', text: '43' },
      { op: 'eq', text: '.' },
     ]);
  });

  test('uses AE row keys for inserted rows and generic row alignment without keys', () => {
    const before = table([
      row(['Signal Name', 'Description']),
      row(['alpha', 'First signal']),
    ]);

    const after = table([
      row(['Signal Name', 'Description']),
      row(['alpha', 'First signal']),
      row(['beta', 'Second signal']),
    ]);

    const ae = diff(before, after, 'ae');
    const generic = diff(before, after, 'generic');
    const aeRow = matching(ae, 'row', 'added').find((hunk) => hunk.oldText === undefined);
    const genericRow = matching(generic, 'row', 'added').find((hunk) => hunk.oldText === undefined);

    expect(aeRow?.key).toBe('beta');
    expect(aeRow?.newText).toBe('beta\tSecond signal');
    expect(genericRow?.key).toBeUndefined();
    expect(genericRow?.newText).toBe('beta\tSecond signal');
  });

  test('recurses into multi-paragraph cells with nested paragraph locators', () => {
    const before = table([`<w:tr><w:tc>${paragraph('Old paragraph')}${paragraph('Second paragraph')}</w:tc></w:tr>`]);
    const after = table([`<w:tr><w:tc>${paragraph('New paragraph')}${paragraph('Second paragraph')}</w:tc></w:tr>`]);
    const changed = matching(diff(before, after), 'paragraph', 'changed');

    expect(changed).toHaveLength(1);
    expect(changed[0]?.oldLoc).toContain(':r0:c0:p0');
    expect(changed[0]?.newLoc).toContain(':r0:c0:p0');
  });

  test('pairs a changed header by section reference when its part is renamed', () => {
    const body = `<w:sectPr><w:headerReference w:type="default" r:id="header"/></w:sectPr>`;
    const oldParts = headerParts('header1.xml', 'Standard Header');
    const newParts = headerParts('header2.xml', 'Standard Footer');
    const changed = matching(diff(body, body, 'generic', oldParts, newParts), 'paragraph', 'changed');

    expect(changed).toHaveLength(1);
    expect(changed[0]?.story).toBe('hdr2');
    expect(changed[0]?.oldLoc).toBe('hdr1:p0');
    expect(changed[0]?.newLoc).toBe('hdr2:p0');
  });

  test('notes a changed AE requirement whose TW token did not advance', () => {
    const oldBody = [
      paragraph('AER576_1 Requirement title'),
      paragraph('Old required behavior'),
      paragraph('Last Modified in TW2618'),
    ].join('');

    const newBody = [
      paragraph('AER576_1 Requirement title'),
      paragraph('New required behavior'),
      paragraph('Last Modified in TW2618'),
    ].join('');

    const requirement = matching(diff(oldBody, newBody, 'ae'), 'requirement', 'changed')[0];

    expect(requirement?.key).toBe('AER576_1');
    expect(requirement?.words).toBeDefined();
    expect(requirement?.notes).toContain('lastModified TW token did not advance or is missing');
  });

  test('accepts an unchanged TW token only when other requirements share it as the newest', () => {
    const body = (first: string, third: string): string => [
      paragraph('AER576_1 Requirement title'),
      paragraph(first),
      paragraph('Last Modified in TW2618'),
      paragraph('AER576_2 Other requirement'),
      paragraph('Untouched behavior'),
      paragraph('Last Modified in TW2618'),
      paragraph('AER576_3 Older requirement'),
      paragraph(third),
      paragraph('Last Modified in TW2500'),
    ].join('');

    const current = matching(diff(body('Old', 'Stale'), body('New', 'Stale'), 'ae'), 'requirement', 'changed');
    const stale = matching(diff(body('Old', 'Stale'), body('Old', 'Changed'), 'ae'), 'requirement', 'changed');

    expect(current[0]?.key).toBe('AER576_1');
    expect(current[0]?.notes).toEqual([]);
    expect(stale[0]?.key).toBe('AER576_3');
    expect(stale[0]?.notes).toContain('lastModified TW token did not advance or is missing');
  });
});
