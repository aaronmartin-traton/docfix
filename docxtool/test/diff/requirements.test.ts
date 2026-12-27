import { describe, expect, test } from 'bun:test';
import { diffModels } from '../../src/diff/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { loadModel } from '../../src/model/index.ts';
import { getProfile } from '../../src/profiles/index.ts';
import type { View } from '../../src/model/types.ts';
import { buildDocx } from '../support/docx.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function paragraph(text: string): string {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function fixture(prose: string, definitions: readonly string[]): Uint8Array {
  const table = `<w:tbl>${definitions.map((definition) => `<w:tr><w:tc>${paragraph(definition)}</w:tc></w:tr>`).join('')}</w:tbl>`;
  const xml = `<w:document xmlns:w="${W}"><w:body>${paragraph(`AER123_1 Background explanation: ${prose}`)}${table}</w:body></w:document>`;

  return buildDocx(new Map([['word/document.xml', xml]]));
}

function model(content: Uint8Array) {
  return loadModel(DocxPackage.open(content));
}

function diff(oldProse: string, newProse: string, oldDefinitions: readonly string[], newDefinitions: readonly string[], view: View) {
  return diffModels(model(fixture(oldProse, oldDefinitions)), model(fixture(newProse, newDefinitions)), getProfile('ae'), view, 'old', 'new');
}

function requirementHunks(result: ReturnType<typeof diffModels>) {
  return result.hunks.filter((hunk) => hunk.kind === 'requirement');
}

describe('AE requirement matching', () => {
  for (const view of ['accepted', 'original'] satisfies readonly View[]) {
    test(`ignores prose occurrence when table requirement is unchanged (${view})`, () => {
      const doc = model(fixture('explains intent', ['AER123_1 The defined behavior.']));
      const requirements = getProfile('ae').requirements(doc, view);
      const result = diff('explains intent', 'explains intent', ['AER123_1 The defined behavior.'], ['AER123_1 The defined behavior.'], view);

      expect(requirements).toHaveLength(1);
      expect(requirements[0]?.startLoc).toContain('t0:r0:c0:');
      expect(requirementHunks(result)).toEqual([]);
    });

    test(`reports only a table definition edit (${view})`, () => {
      const result = diff('unchanged', 'unchanged', ['AER123_1 The old behavior.'], ['AER123_1 The new behavior.'], view);
      const hunks = requirementHunks(result);

      expect(hunks).toHaveLength(1);
      expect(hunks[0]?.op).toBe('changed');
      expect(hunks[0]?.oldLoc).toContain('t0:r0:c0:');
      expect(hunks[0]?.newLoc).toContain('t0:r0:c0:');
    });
  }

  test('does not cross-pair reordered duplicate table definitions', () => {
    const result = diff(
      'unchanged',
      'unchanged',
      ['AER123_1 First definition.', 'AER123_1 Second definition.'],
      ['AER123_1 Second definition.', 'AER123_1 First definition.'],
      'accepted',
    );

    const finding = result.guard.find((item) => item.code === 'REQUIREMENT_MATCH_AMBIGUOUS');

    expect(requirementHunks(result)).toEqual([]);
    expect(finding?.severity).toBe('warning');
    expect(finding?.message).toContain('AER123_1');
  });
});

