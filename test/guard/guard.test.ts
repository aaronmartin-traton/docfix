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
  test('reports every shared identity mismatch with both values', () => {
    const a = model(new Map([['MX_NAME', 'Brake'], ['objectId', '123'], ['cdmObjectId', '456']]));
    const b = model(new Map([['MX_NAME', 'Clutch'], ['objectId', '789'], ['cdmObjectId', '999']]));
    const findings = runGuard(a, b, ae);

    expect(findings.map((finding) => finding.code)).toEqual(['IDENTITY_MISMATCH', 'IDENTITY_MISMATCH', 'IDENTITY_MISMATCH', 'METADATA_CHANGED']);
    expect(findings).toContainEqual({ code: 'IDENTITY_MISMATCH', severity: 'error', message: 'Document identity MX_NAME differs: A=Brake; B=Clutch.' });

    expect(findings).toContainEqual({ code: 'IDENTITY_MISMATCH', severity: 'error', message: 'Document identity objectId differs: A=123; B=789.' });

    expect(findings).toContainEqual({ code: 'IDENTITY_MISMATCH', severity: 'error', message: 'Document identity cdmObjectId differs: A=456; B=999.' });
  });

  test('fails when output drops a source identity property', () => {
    const a = model(new Map([['objectId', '123'], ['cdmObjectId', '456']]));
    const b = model(new Map());
    const findings = runGuard(a, b, ae);

    expect(findings).toEqual([
      { code: 'IDENTITY_MISMATCH', severity: 'error', message: 'Document identity cdmObjectId is missing from B: A=456.' },
      { code: 'IDENTITY_MISMATCH', severity: 'error', message: 'Document identity objectId is missing from B: A=123.' },
    ]);
  });

  test('does not flag identity properties that only the output has', () => {
    const a = model(new Map());
    const b = model(new Map([['objectId', '123']]));

    expect(runGuard(a, b, ae)).toEqual([]);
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
});
