import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { getProfile } from '../../src/profiles/index.ts';
import type { Row, Table } from '../../src/model/types.ts';
import { loadModel } from '../../src/model/index.ts';
import { buildDocx } from '../support/docx.ts';

const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PACKAGE_RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function escapeXml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function paragraph(text: string): string {
  return `<w:p><w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function tableCell(text: string, properties = ''): string {
  const cellProperties = properties ? `<w:tcPr>${properties}</w:tcPr>` : '';

  return `<w:tc>${cellProperties}${paragraph(text)}</w:tc>`;
}

function tableRow(cells: readonly string[]): string {
  return `<w:tr>${cells.join('')}</w:tr>`;
}

function documentXml(content: string): string {
  return `<w:document xmlns:w="${WORD_NS}"><w:body>${content}<w:sectPr/></w:body></w:document>`;
}

function loadDocument(content: string, extraParts?: ReadonlyMap<string, string>) {
  const parts = new Map<string, string>();
  parts.set('word/document.xml', documentXml(content));

  if (extraParts) {
    for (const [name, text] of extraParts) parts.set(name, text);
  }

  return loadModel(DocxPackage.open(buildDocx(parts)));
}

function firstTable(model: ReturnType<typeof loadDocument>): Table {
  for (const story of model.stories) {
    for (const block of story.blocks) {
      if (block.kind === 'tbl') return block;
    }
  }

  throw new Error('Expected a table in the document.');
}

function rowAt(table: Table, index: number): Row {
  const row = table.rows[index];

  if (!row) throw new Error(`Expected table row ${index}.`);

  return row;
}

function customProperty(name: string, value: string, pid: number): string {
  return `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${pid}" name="${name}"><vt:lpwstr>${escapeXml(value)}</vt:lpwstr></property>`;
}

function customRelationships(): string {
  return `<Relationships xmlns="${PACKAGE_RELS_NS}"><Relationship Id="rId1" Type="${OFFICE_REL}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="${OFFICE_REL}/custom-properties" Target="docProps/custom.xml"/></Relationships>`;
}

describe('document profiles', () => {
  test('normalizes generic whitespace and keeps generic behavior empty', () => {
    const model = loadDocument(paragraph('ordinary text'));
    const profile = getProfile('generic');

    expect(profile.normalize('  alpha\t\n beta\u00a0gamma  ')).toBe('alpha beta gamma');
    expect(getProfile('ae').normalize('  alpha\t\u00a0 beta  ')).toBe('alpha beta');
    expect(profile.requirements(model, 'original')).toEqual([]);
    expect(profile.identity(model).size).toBe(0);
    expect(profile.name).toBe('generic');
  });

  test('unknown profile names raise a usage error', () => {
    try {
      getProfile('missing');
    } catch (error) {
      expect(error).toBeInstanceOf(DocxError);

      if (error instanceof DocxError) expect(error.code).toBe('USAGE');

      return;
    }

    throw new Error('Expected an unknown profile to fail.');
  });

  test('segments requirement boxes by heading and tab or NBSP modification token', () => {
    const firstRequirement = [
      paragraph('AER576_57_Valid if up_bfshBrakeHold_U08s == 10'),
      paragraph('The requirement body references AER576_99 but does not start with its ID.'),
      `<w:p><w:r><w:t>Last Modified in</w:t><w:tab/><w:t>TW2618</w:t></w:r></w:p>`,
    ].join('');

    const secondRequirement = [
      paragraph('AER576_58 Valid for brake switch input'),
      paragraph('Second requirement body.'),
      paragraph('Last\u00a0Modified\u00a0in\u00a0Tw2620'),
    ].join('');

    const finalRequirement = [
      paragraph('AER576_59 shall retain the selected state.'),
      paragraph('Error handling: AER576_35, AER576_36'),
      paragraph(''),
      paragraph('AER576_60 Valid for a later requirement'),
      paragraph('Last Modified in TW2621'),
    ].join('');

    const content = [
      paragraph('Cross reference: AER576_35, AER576_36'),
      paragraph('This narrative mentions AER576_55 but is not a requirement heading.'),
      `<w:tbl><w:tr><w:tc>${firstRequirement}${secondRequirement}${finalRequirement}</w:tc></w:tr></w:tbl>`,
      `<w:tbl>${tableRow([tableCell('Signal Name'), tableCell('Description')])}${tableRow([tableCell('normalSignal'), tableCell('AER576_700 reference')])}</w:tbl>`,
    ].join('');

    const model = loadDocument(content);
    const requirements = getProfile('ae').requirements(model, 'original');

    expect(requirements).toHaveLength(4);
    expect(requirements.map((requirement) => [requirement.id, requirement.variant])).toEqual([
      ['AER576_57', 'Valid'],
      ['AER576_58', undefined],
      ['AER576_59', undefined],
      ['AER576_60', undefined],
    ]);
    expect(requirements[0]?.lastModified).toBe('TW2618');
    expect(requirements[1]?.lastModified).toBe('Tw2620');
    expect(requirements[2]?.lastModified).toBeUndefined();
    expect(requirements[3]?.lastModified).toBe('TW2621');
    expect(requirements[0]?.startLoc).toContain(':p0');
    expect(requirements[0]?.endLoc).toContain(':p2');
    expect(requirements[0]?.text('original')).toContain('Last Modified in\tTW2618');
    expect(requirements[2]?.text('original')).toContain('Error handling: AER576_35, AER576_36');
  });

  test('uses the signal-name column after merged interface cells', () => {
    const header = tableRow([
      tableCell('Interface', '<w:gridSpan w:val="2"/>'),
      tableCell('Signal Name'),
      tableCell('Unit'),
      tableCell('Required Range'),
      tableCell('Description'),
    ]);

    const mergedFirstRow = tableRow([
      tableCell('Fifth Wheel Slide Switch Request', '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>'),
      tableCell('slideSwitch (fwsl_s_fifthWhlSlideSw_U08s)'),
      tableCell('State'),
      tableCell('0x0 - 0x3'),
      tableCell('Input signal.'),
    ]);

    const mergedSecondRow = tableRow([
      tableCell('', '<w:gridSpan w:val="2"/><w:vMerge/>'),
      tableCell('slideSwitchFeedback (fwsl_s_fifthWhlSlideFeedback_U08s)'),
      tableCell('State'),
      tableCell('0x0 - 0x3'),
      tableCell('Feedback signal.'),
    ]);

    const model = loadDocument(`<w:tbl><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/><w:gridCol w:w="100"/><w:gridCol w:w="100"/><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid>${header}${mergedFirstRow}${mergedSecondRow}</w:tbl>`);
    const table = firstTable(model);
    const profile = getProfile('ae');

    expect(profile.rowKey(table, rowAt(table, 0), 'original')).toBeUndefined();
    expect(profile.rowKey(table, rowAt(table, 1), 'original')).toBe('slideSwitch');
    expect(profile.rowKey(table, rowAt(table, 2), 'original')).toBe('slideSwitchFeedback');
  });

  test('maps AE identity keys from custom properties', () => {
    const properties = [
      customProperty('MX_NAME', '3120519', 2),
      customProperty('objectId', '4834.21381.26204.17768', 3),
      customProperty('cdmObjectId', '4834.21381.26204.17768', 4),
      customProperty('MX_TITLE', 'AE576 Brake Function Switch Handler', 5),
      customProperty('MX_TYPE', 'Allocation Element Requirement', 6),
      customProperty('vault', 'eService Production', 7),
    ].join('');

    const customXml = `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">${properties}</Properties>`;

    const extras = new Map<string, string>([
      ['_rels/.rels', customRelationships()],
      ['docProps/custom.xml', customXml],
    ]);

    const model = loadDocument(paragraph('identity'), extras);
    const identity = getProfile('ae').identity(model);

    expect([...identity]).toEqual([
      ['MX_NAME', '3120519'],
      ['objectId', '4834.21381.26204.17768'],
      ['cdmObjectId', '4834.21381.26204.17768'],
      ['MX_TITLE', 'AE576 Brake Function Switch Handler'],
      ['MX_TYPE', 'Allocation Element Requirement'],
      ['vault', 'eService Production'],
    ]);
  });

  test('generic row keys stay undefined even for recognized AE tables', () => {
    const header = tableRow([tableCell('Parameter Name'), tableCell('Parameter Value'), tableCell('Description')]);
    const data = tableRow([tableCell('HP_BFSH_E'), tableCell('1'), tableCell('Brake application active')]);
    const model = loadDocument(`<w:tbl>${header}${data}</w:tbl>`);
    const table = firstTable(model);

    expect(getProfile('generic').rowKey(table, rowAt(table, 1), 'original')).toBeUndefined();
  });

  test('keys parameter-name columns and ignores unrecognized tables', () => {
    const header = tableRow([tableCell('Parameter Name'), tableCell('Possible states'), tableCell('Description')]);

    const row = tableRow([
      tableCell('HP_BFSH_E (feature parameter)', '<w:vMerge w:val="restart"/>'),
      tableCell('0'),
      tableCell('Brake application active'),
    ]);

    const continuation = tableRow([
      tableCell('', '<w:vMerge/>'),
      tableCell('1'),
      tableCell('Brake application active'),
    ]);

    const model = loadDocument(`<w:tbl>${header}${row}${continuation}</w:tbl>`);
    const profile = getProfile('ae');
    const parameterTable = firstTable(model);

    expect(profile.rowKey(parameterTable, rowAt(parameterTable, 1), 'original')).toBe('HP_BFSH_E');
    expect(profile.rowKey(parameterTable, rowAt(parameterTable, 2), 'original')).toBe('HP_BFSH_E');

    const unknown = loadDocument(`<w:tbl>${tableRow([tableCell('Item'), tableCell('Description')])}${tableRow([tableCell('one'), tableCell('two')])}</w:tbl>`);
    const unknownTable = firstTable(unknown);

    expect(profile.rowKey(unknownTable, rowAt(unknownTable, 1), 'original')).toBeUndefined();
  });
});
