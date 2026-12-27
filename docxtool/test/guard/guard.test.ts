import { describe, expect, test } from 'bun:test';
import { runGuard } from '../../src/guard/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { loadModel } from '../../src/model/index.ts';
import type { DocModel, Field, Metadata } from '../../src/model/types.ts';
import { getProfile } from '../../src/profiles/index.ts';
import { buildDocx } from '../support/docx.ts';

function model(
  custom = new Map<string, string>(),
  fields: readonly Field[] = [],
  customXmlParts: readonly string[] = [],
  parts: ReadonlyMap<string, string> = new Map(),
): DocModel {
  const pkg = DocxPackage.open(buildDocx(parts));
  const base = loadModel(pkg);
  const metadata: Metadata = { ...base.metadata, custom, customXmlParts };

  return { ...base, metadata, fields };
}

const ae = getProfile('ae');

describe('document guard', () => {
  test('never drops or changes a source identity, while allowing output-only identities', () => {
    const keys = ['cdmObjectId', 'objectId'] as const;
    const values = [undefined, 'one', 'two'];
    const states = values.flatMap((first) => values.map((second) => [first, second] as const));

    for (const source of states) {
      for (const output of states) {
        const sourceMap = new Map(keys.flatMap((key, index) => source[index] === undefined ? [] : [[key, source[index]!]]));
        const outputMap = new Map(keys.flatMap((key, index) => output[index] === undefined ? [] : [[key, output[index]!]]));

        const expected = keys.flatMap((key, index) => {
          const before = source[index];
          const after = output[index];

          if (before === undefined || before === after) return [];

          return [after === undefined
            ? `Document identity ${key} is missing from B: A=${before}.`
            : `Document identity ${key} differs: A=${before}; B=${after}.`];
        });

        const actual = runGuard(model(sourceMap), model(outputMap), ae)
          .filter((finding) => finding.code === 'IDENTITY_MISMATCH')
          .map((finding) => finding.message);

        expect(actual).toEqual(expected);
      }
    }
  });

  test('warns when DOCPROPERTY results do not match B custom properties', () => {
    const fields: Field[] = [
      { loc: 'p0:f0', part: 'word/document.xml', instr: 'DOCPROPERTY "MX_STATUS" \\* MERGEFORMAT', result: 'Draft' },
      { loc: 'p1:f0', part: 'word/document.xml', instr: 'DOCPROPERTY MX_OWNER', result: 'Ada' },
      { loc: 'p2:f0', part: 'word/document.xml', instr: 'DOCPROPERTY MX_EMPTY', result: '  ' },
    ];

    const a = model(new Map([['MX_STATUS', 'Released'], ['MX_OWNER', 'Ada'], ['MX_EMPTY', '']]), fields);
    const b = model(new Map([['MX_STATUS', 'Released'], ['MX_OWNER', 'Ada'], ['MX_EMPTY', '']]), fields);
    const findings = runGuard(a, b, ae);

    expect(findings).toHaveLength(1);
    expect(findings[0]).toMatchObject({ code: 'FIELD_STALE', severity: 'warning' });
    expect(findings[0]?.message).toContain('DOCPROPERTY MX_STATUS at p0:f0');
    expect(findings[0]?.message).toContain('custom property is "Released"');
  });

  test('warns on changed MX and MSIP metadata and custom XML content', () => {
    const a = model(
      new Map([['MX_STATUS', 'Draft'], ['MSIP_Label_abc_Name', 'Public']]),
      [],
      ['customXml/item1.xml'],
      new Map([['customXml/item1.xml', '<root>old</root>']]),
    );

    const b = model(
      new Map([['MX_STATUS', 'Released'], ['MSIP_Label_abc_Name', 'Confidential']]),
      [],
      ['customXml/item1.xml'],
      new Map([['customXml/item1.xml', '<root>new</root>']]),
    );

    const findings = runGuard(a, b, ae);

    expect(findings.map((finding) => finding.code)).toEqual(['METADATA_CHANGED', 'LABEL_CHANGED', 'CUSTOMXML_CHANGED']);
    expect(findings[2]?.message).toContain('customXml/item1.xml content changed');
  });

  test('treats customXml renumbering as unchanged content for every item rotation', () => {
    const contents = [
      ['<x:root xmlns:x="urn:example"><x:value>alpha</x:value></x:root>', 'customXml/item1.xml'],
      ['<root xmlns="urn:example"><value>beta</value></root>', 'customXml/item2.xml'],
      ['<root xmlns="urn:example"><value>alpha</value></root>', 'customXml/item3.xml'],
    ] as const;

    const sourceParts = new Map(contents.map(([xml, name]) => [name, xml]));

    const source = model(new Map(), [], contents.map(([, name]) => name), sourceParts);

    for (let shift = 1; shift < contents.length; shift += 1) {
      const renamed = contents.map(([xml], index) => [
        `customXml/item${((index + shift) % contents.length) + 1}.xml`,
        xml,
      ] as const);

      const output = model(new Map(), [], renamed.map(([name]) => name), new Map(renamed.map(([name, xml]) => [name, xml])));
      const customXmlFindings = runGuard(source, output, ae).filter((finding) => finding.code === 'CUSTOMXML_CHANGED');

      expect(customXmlFindings).toEqual([]);
    }
  });
});
