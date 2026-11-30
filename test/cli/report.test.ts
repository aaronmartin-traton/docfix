import { describe, expect, test } from 'bun:test';
import type { DiffResult, DocSummary, Hunk } from '../../src/diff/types.ts';
import { formatDiffMarkdown } from '../../src/report/markdown.ts';

const summary: DocSummary = {
  label: 'document',
  blocks: 1,
  tables: 0,
  requirements: 1,
  comments: 0,
  openComments: 0,
  revisions: 0,
  fields: 0,
  sections: 0,
  media: 0,
};

const requirement: Hunk = {
  id: 'h1',
  kind: 'requirement',
  op: 'changed',
  story: 'body',
  oldLoc: 'p10',
  newLoc: 'p10',
  key: 'AER576_1',
  oldText: 'AER576_1 Old heading\nOld requirement body\nLast Modified in TW1000',
  newText: 'AER576_1 New heading\nNew requirement body\nLast Modified in TW1001',
  words: undefined,
  notes: [],
};

const bodyHunk: Hunk = {
  id: 'h2',
  kind: 'paragraph',
  op: 'changed',
  story: 'body',
  oldLoc: 'p11',
  newLoc: 'p11',
  key: undefined,
  oldText: 'Old requirement body',
  newText: 'New requirement body',
  words: undefined,
  notes: [],
};

const rangeHunk: Hunk = {
  id: 'h3',
  kind: 'paragraph',
  op: 'removed',
  story: 'body',
  oldLoc: 'p20..p25',
  newLoc: undefined,
  key: undefined,
  oldText: 'line one\nline two\nline three\nline four\nline five',
  newText: undefined,
  words: undefined,
  notes: [],
};

const rowHunk: Hunk = {
  id: 'h4',
  kind: 'row',
  op: 'changed',
  story: 'body',
  oldLoc: 't2:r2',
  newLoc: 't2:r2',
  key: 'signal',
  oldText: 'old\tvalue\nsecond line',
  newText: 'new\tvalue\nsecond line',
  words: undefined,
  notes: [],
};

const revisionHunk: Hunk = {
  id: 'h5',
  kind: 'revision',
  op: 'changed',
  story: 'body',
  oldLoc: undefined,
  newLoc: undefined,
  key: undefined,
  oldText: 'insertions: 1',
  newText: 'insertions: 2',
  words: undefined,
  notes: [],
};

const equalTokenRequirement: Hunk = {
  id: 'h6',
  kind: 'requirement',
  op: 'changed',
  story: 'body',
  oldLoc: 'p30',
  newLoc: 'p30',
  key: 'AER576_2',
  oldText: 'AER576_2 Original\nLast Modified in TW2626',
  newText: '\n  \tAER576_2 Updated\nLast Modified in TW2626',
  words: undefined,
  notes: [],
};

const missingTokenRequirement: Hunk = {
  id: 'h7',
  kind: 'requirement',
  op: 'changed',
  story: 'body',
  oldLoc: 'p40',
  newLoc: 'p40',
  key: 'AER576_3',
  oldText: 'AER576_3 Original',
  newText: 'AER576_3 Updated',
  words: undefined,
  notes: [],
};

const oneMissingTokenRequirement: Hunk = {
  id: 'h8',
  kind: 'requirement',
  op: 'changed',
  story: 'body',
  oldLoc: 'p50',
  newLoc: 'p50',
  key: 'AER576_4',
  oldText: 'AER576_4 Original\nLast Modified in TW2626',
  newText: 'AER576_4 Updated',
  words: undefined,
  notes: [],
};

const result: DiffResult = {
  profile: 'ae',
  view: 'accepted',
  a: summary,
  b: summary,
  identityA: new Map(),
  identityB: new Map(),
  hunks: [requirement, bodyHunk, rangeHunk, rowHunk, revisionHunk, equalTokenRequirement, missingTokenRequirement, oneMissingTokenRequirement],
  guard: [],
};

describe('Markdown requirement and collapsed-run output', () => {
  test('summarizes requirements and links touching body hunks', () => {
    const markdown = formatDiffMarkdown(result, false, 200, undefined);
    const requirements = markdown.split('## Requirements\n')[1]?.split('\n## Body and stories')[0] ?? '';

    expect(requirements).toContain('AER576_1 **changed**');
    expect(requirements).toContain('AER576_1 New heading');
    expect(requirements).toContain('TW: Tw1000→Tw1001');
    expect(requirements).toContain('TW: missing (not bumped)');

    const equalTokenLine = requirements.split('\n').find((line) => line.includes('AER576_2')) ?? '';
    expect(equalTokenLine).toContain('AER576_2 Updated');
    expect(equalTokenLine).toContain('TW: Tw2626 (not bumped)');

    const oneMissingTokenLine = requirements.split('\n').find((line) => line.includes('AER576_4')) ?? '';
    expect(oneMissingTokenLine).toContain('TW: Tw2626 (not bumped)');
    expect(requirements).not.toContain('New requirement body');
  });

  test('keeps full requirement text in detail and limits range runs to three lines', () => {
    const markdown = formatDiffMarkdown(result, false, 200, undefined);

    expect(markdown).toContain('body:p20..p25');
    expect(markdown).toContain('line one ⏎ line two ⏎ line three ⏎ … 2 more lines');

    const rowLine = markdown.split('\n').find((line) => line.includes('h4')) ?? '';
    expect(rowLine).toContain('old → value ⏎ second line → new → value ⏎ second line');
    expect(rowLine).not.toContain('\t');
    expect(markdown).toContain('| revision |');
    expect(markdown).toContain('## Tracked changes');
    expect(markdown).toContain('h5');

    const detailed = formatDiffMarkdown(result, true, 1, undefined);
    expect(detailed).toContain('New requirement body');
    expect(detailed).toContain('line five');
    expect(detailed).not.toContain('… 2 more lines');
});
});

describe('Markdown table requirement links', () => {
  test('links body hunks in other cells and rows of a table requirement', () => {
    const tableRequirement: Hunk = {
      ...requirement,
      id: 'h1',
      oldLoc: 't5:r0:c0:p0',
      newLoc: 't5:r0:c0:p0',
      oldEndLoc: 't5:r1:c0:p0',
      newEndLoc: 't5:r1:c0:p0',
      key: 'AER576_9',
    };

    const inside: Hunk = { ...bodyHunk, id: 'h2', oldLoc: 't5:r0:c1:p3', newLoc: 't5:r0:c1:p3' };
    const cell: Hunk = { ...bodyHunk, id: 'h3', kind: 'cell', oldLoc: 't5:r0:c2', newLoc: 't5:r0:c2' };
    const otherTable: Hunk = { ...bodyHunk, id: 'h4', oldLoc: 't6:r0:c1:p0', newLoc: 't6:r0:c1:p0' };
    const markdown = formatDiffMarkdown({ ...result, hunks: [tableRequirement, inside, cell, otherTable] }, false, 200, undefined);
    const line = markdown.split('\n').find((candidate) => candidate.includes('AER576_9')) ?? '';

    expect(line).toContain('body hunks: h2, h3');
  });
});
