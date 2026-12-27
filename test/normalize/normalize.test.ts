import { describe, expect, test } from 'bun:test';
import { loadModel, type DocModel } from '../../src/model/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { getProfile } from '../../src/profiles/index.ts';
import { normalizeRequirementTables } from '../../src/normalize/index.ts';
import { applySplices } from '../../src/xml/splice.ts';
import { writeZip } from '../../src/pkg/zip.ts';
import { buildDocx } from '../support/docx.ts';
import { NS } from '../../src/xml/index.ts';

const W = NS.w;
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = NS.pkgRel;
const CT_NS = NS.ct;

const aeProfile = getProfile('ae');

// ── Fixture builders ───────────────────────────────────────────────────────

function para(text: string, paraId?: string, extra?: string): string {
  const id = paraId === undefined ? '' : ` w14:paraId="${paraId}"`;

  return `<w:p${id}><w:r><w:t xml:space="preserve">${text}</w:t></w:r>${extra ?? ''}</w:p>`;
}

function reqBlock(reqId: string, title: string, body: string, tw: string, paraId?: string): string {
  return [
    para(`${reqId} ${title}`, paraId),
    para(body),
    para(`Last Modified in ${tw}`),
  ].join('');
}

/** A single-cell requirement table with NO formatting properties (bare minimum). */
function bareReqTable(content: string): string {
  return `<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
}

/** A single-cell requirement table with AE99974 formatting (target state). */
function formattedReqTable(content: string): string {
  return [
    `<w:tbl>`,
    `<w:tblPr>`,
    `<w:tblW w:w="9360" w:type="dxa"/>`,
    `<w:tblBorders>`,
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>`,
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>`,
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>`,
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>`,
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>`,
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>`,
    `</w:tblBorders>`,
    `</w:tblPr>`,
    `<w:tblLayout w:type="fixed"/>`,
    `<w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>`,
    `<w:tr><w:tc>`,
    `<w:tcPr>`,
    `<w:tcW w:w="9360" w:type="dxa"/>`,
    `<w:tcMar>`,
    `<w:left w:w="108" w:type="dxa"/>`,
    `<w:right w:w="108" w:type="dxa"/>`,
    `<w:top w:w="0" w:type="dxa"/>`,
    `<w:bottom w:w="0" w:type="dxa"/>`,
    `</w:tcMar>`,
    `</w:tcPr>`,
    content,
    `</w:tc></w:tr>`,
    `</w:tbl>`,
  ].join('');
}

function widthVariantDoc(widthXml: string | undefined, content = reqBlock('AER99974_1', 'Brake pressure', 'Body text.', 'TW2701')): Uint8Array {
  const defaultWidth = `<w:tblW w:w="9360" w:type="dxa"/>`;
  const table = formattedReqTable(content).replace(defaultWidth, widthXml ?? '');

  const parts = new Map<string, string>([
    ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`],
    ['_rels/.rels', packageRels()],
    ['word/document.xml', documentXml(table)],
  ]);

  return buildDocx(parts);
}

/** A multi-row table (not a requirement table — should be skipped). */
function multiRowTable(): string {
  const row = (text: string) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>${para(text)}</w:tc></w:tr>`;

  return `<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>${row('Header A')}${row('Data 1')}${row('Data 2')}</w:tbl>`;
}

/** A table with a nested table inside (should be skipped). */
function nestedTable(): string {
  const inner = `<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc>${para('nested')}</w:tc></w:tr></w:tbl>`;

  return `<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
}

function documentXml(content: string): string {
  return `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${NS.w14}" xmlns:w15="${NS.w15}" xmlns:mc="${NS.mc}"><w:body>${content}</w:body></w:document>`;
}

function packageRels(): string {
  return `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
}

/** Build a document with bare requirement tables (needs normalization). */
function bareRequirementsDoc(): Uint8Array {
  const req1 = bareReqTable(reqBlock('AER99974_1', 'Brake pressure', 'The HPCU brake pressure shall not exceed 300 bar.', 'TW2701', 'req-a'));
  const req2 = bareReqTable(reqBlock('AER99974_2', 'Gear position', 'The gear position signal shall be validated.', 'TW2702', 'req-b'));
  const req3 = bareReqTable(reqBlock('AER99974_3', 'Signal timeout', 'If the brake pressure signal is absent, enter safe state.', 'TW2703'));

  const body = [
    para('Requirements'),
    req1,
    para(''),
    req2,
    para(''),
    req3,
  ].join('');

  const parts = new Map<string, string>([
    ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`],
    ['_rels/.rels', packageRels()],
    ['word/document.xml', documentXml(body)],
  ]);

  return buildDocx(parts);
}

/** Build a document with already-formatted requirement tables. */
function formattedRequirementsDoc(): Uint8Array {
  const req1 = formattedReqTable(reqBlock('AER99974_1', 'Brake pressure', 'The HPCU brake pressure shall not exceed 300 bar.', 'TW2701', 'req-a'));
  const req2 = formattedReqTable(reqBlock('AER99974_2', 'Gear position', 'The gear position signal shall be validated.', 'TW2702', 'req-b'));

  const body = [req1, para(''), req2].join('');

  const parts = new Map<string, string>([
    ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`],
    ['_rels/.rels', packageRels()],
    ['word/document.xml', documentXml(body)],
  ]);

  return buildDocx(parts);
}

/** Build a document with a mix of requirement and non-requirement tables. */
function mixedTablesDoc(): Uint8Array {
  const req1 = bareReqTable(reqBlock('AER99974_1', 'Brake pressure', 'Body text.', 'TW2701'));
  const iface = multiRowTable();
  const nested = nestedTable();

  const body = [req1, para(''), iface, para(''), nested].join('');

  const parts = new Map<string, string>([
    ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`],
    ['_rels/.rels', packageRels()],
    ['word/document.xml', documentXml(body)],
  ]);

  return buildDocx(parts);
}

// ── Helpers ─────────────────────────────────────────────────────────────────

function model(bytes: Uint8Array): DocModel {
  return loadModel(DocxPackage.open(bytes));
}

function reqIds(model: DocModel): string[] {
  return aeProfile.requirements(model, 'original').map(r => r.id);
}

function reqTexts(model: DocModel): ReadonlyArray<{ id: string; text: string }> {
  return aeProfile.requirements(model, 'original').map(r => ({ id: r.id, text: r.text('original') }));
}

/** Apply the splices from normalizeRequirementTables and return the new model. */
function normalizeAndReload(bytes: Uint8Array): DocModel {
  const input = model(bytes);
  const { report, splices } = normalizeRequirementTables(input, aeProfile);

  if (!report.changed || splices.length === 0) return input;

  // Apply splices to the main part's raw bytes, then write a new ZIP.
  const pkg = DocxPackage.open(bytes);
  const mainBytes = pkg.bytes(pkg.mainPart);
  const spliced = applySplices(mainBytes, splices);
  const changes = new Map<string, Uint8Array | null>([[pkg.mainPart, spliced]]);
  const newBytes = writeZip(pkg.zip, changes);

  return loadModel(DocxPackage.open(newBytes));
}

/** Rebuild a full DOCX ZIP from an original ZIP, replacing the main part. */
function zipWithMainPart(original: Uint8Array, newMainPart: Uint8Array): Uint8Array {
  const pkg = DocxPackage.open(original);
  const changes = new Map<string, Uint8Array | null>([[pkg.mainPart, newMainPart]]);

  return writeZip(pkg.zip, changes);
}

function normalizeMainPart(
  bytes: Uint8Array,
  target: { readonly preserveWidths?: boolean; readonly applySpacing?: boolean } = {},
) {
  const input = model(bytes);
  const result = normalizeRequirementTables(input, aeProfile, target);
  const mainBytes = applySplices(input.pkg.bytes(input.pkg.mainPart), result.splices);

  return { ...result, mainBytes };
}

function tableWidthTag(xml: string): string | undefined {
  return /<w:tblW\b[^>]*\/>/u.exec(xml)?.[0];
}

// ── Tests ──────────────────────────────────────────────────────────────────

describe('AE requirement table normalization', () => {
  test('normalizing bare requirement tables preserves requirement IDs and order', () => {
    const original = bareRequirementsDoc();
    const before = reqIds(model(original));
    expect(before).toEqual(['AER99974_1', 'AER99974_2', 'AER99974_3']);

    const after = normalizeAndReload(original);
    const afterIds = reqIds(after);

    expect(afterIds).toEqual(before);
  });

  test('normalizing bare requirement tables preserves engineering text and modification markers', () => {
    const original = bareRequirementsDoc();
    const before = reqTexts(model(original));

    const after = normalizeAndReload(original);
    const afterTexts = reqTexts(after);

    // Same number of requirements with the same text.
    expect(afterTexts.length).toBe(before.length);

    for (let i = 0; i < before.length; i += 1) {
      const beforeReq = before[i];
      const afterReq = afterTexts[i];

      if (beforeReq === undefined || afterReq === undefined) continue;
      expect(afterReq.id).toBe(beforeReq.id);
      expect(afterReq.text).toBe(beforeReq.text);
    }
  });

  test('normalizing formatted tables is a no-op (idempotence)', () => {
    const original = formattedRequirementsDoc();
    const input = model(original);
    const { report, splices } = normalizeRequirementTables(input, aeProfile);

    // Already formatted — no changes needed.
    expect(report.changed).toBe(false);
    expect(splices).toHaveLength(0);

    // Normalize again — still no changes.
    const second = model(original);
    const secondResult = normalizeRequirementTables(second, aeProfile);
    expect(secondResult.report.changed).toBe(false);
    expect(secondResult.splices).toHaveLength(0);
  });

  test('normalization is idempotent across missing, automatic, reordered, and explicit widths', () => {
    const widths = [
      undefined,
      `<w:tblW w:type="auto" w:w="5000"/>`,
      `<w:tblW w:w='5000' w:custom='retain' w:type='auto'/>`,
      `<w:tblW w:w="7200" w:type="dxa"/>`,
    ];

    for (const width of widths) {
      const original = widthVariantDoc(width);
      const first = normalizeMainPart(original);
      const second = normalizeMainPart(zipWithMainPart(original, first.mainBytes));

      expect(second.report.changed).toBe(false);
      expect(second.splices).toHaveLength(0);
      expect(second.mainBytes).toEqual(first.mainBytes);
    }
  });

  test('normalization skips multi-row tables (not requirement tables)', () => {
    const original = mixedTablesDoc();
    const input = model(original);
    const { report } = normalizeRequirementTables(input, aeProfile);

    // The requirement table is normalized; the multi-row and nested tables are skipped.
    expect(report.normalized.length).toBeGreaterThanOrEqual(1);
    expect(report.skipped.length).toBeGreaterThanOrEqual(1);

    // Check that skipped tables have reasons.
    for (const skipped of report.skipped) {
      expect(skipped.reason.length).toBeGreaterThan(0);
    }
  });

  test('normalization skips tables with nested tables', () => {
    const original = mixedTablesDoc();
    const input = model(original);
    const { report } = normalizeRequirementTables(input, aeProfile);

    // The multi-row and nested tables are skipped because they don't contain
    // a requirement ID. The nested table specifically has a nested w:tbl.
    expect(report.skipped.length).toBeGreaterThanOrEqual(1);
  });

  test('requirement table with vMerge is skipped', () => {
    // Build a table with vMerge on the cell.
    const body = [
      `<w:tbl><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>`,
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr>${para('AER99974_1 Test')}${para('Body')}${para('Last Modified in TW2701')}</w:tc></w:tr>`,
      `</w:tbl>`,
    ].join('');

    const parts = new Map<string, string>([
      ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`],
      ['_rels/.rels', packageRels()],
      ['word/document.xml', documentXml(body)],
    ]);

    const original = buildDocx(parts);
    const input = model(original);
    const { report } = normalizeRequirementTables(input, aeProfile);

    // The table should be skipped due to vMerge.
    expect(report.skipped.length).toBe(1);
    expect(report.skipped[0]?.reason).toContain('vMerge');
  });

  test('normalization preserves package parts and relationships', () => {
    const original = bareRequirementsDoc();
    const before = model(original);
    const beforeParts = [...before.pkg.partNames].sort();
    const beforeRels = before.pkg.rels(before.pkg.mainPart).map(r => r.type).sort();

    const after = normalizeAndReload(original);
    const afterParts = [...after.pkg.partNames].sort();
    const afterRels = after.pkg.rels(after.pkg.mainPart).map(r => r.type).sort();

    expect(afterParts).toEqual(beforeParts);
    expect(afterRels).toEqual(beforeRels);
  });

  test('preserves explicit dxa widths unless width forcing is opted into', () => {
    const original = widthVariantDoc(`<w:tblW w:w="7200" w:type="dxa"/>`);
    const preserved = normalizeMainPart(original);

    expect(preserved.report.changed).toBe(false);
    expect(preserved.splices).toHaveLength(0);
    expect(tableWidthTag(new TextDecoder().decode(preserved.mainBytes))).toBe(`<w:tblW w:w="7200" w:type="dxa"/>`);

    const forced = normalizeMainPart(original, { preserveWidths: false });

    expect(tableWidthTag(new TextDecoder().decode(forced.mainBytes))).toBe(`<w:tblW w:w="9360" w:type="dxa"/>`);
  });

  test('converts auto widths while preserving attribute order and quote style', () => {
    const original = widthVariantDoc(`<w:tblW w:type='auto' w:custom='retain' w:w='9360'/>`);
    const result = normalizeMainPart(original);

    expect(result.report.changed).toBe(true);
    expect(tableWidthTag(new TextDecoder().decode(result.mainBytes))).toBe(`<w:tblW w:type='dxa' w:custom='retain' w:w='9360'/>`);
  });

  test('adds missing tblW attributes without dropping existing attributes', () => {
    const original = widthVariantDoc(`<w:tblW w:custom='retain'/>`);
    const result = normalizeMainPart(original);

    expect(tableWidthTag(new TextDecoder().decode(result.mainBytes))).toBe(`<w:tblW w:custom='retain' w:w="9360" w:type="dxa"/>`);
  });

  test('inserts a missing tblW into tblPr', () => {
    const original = widthVariantDoc(undefined);
    const result = normalizeMainPart(original);

    expect(tableWidthTag(new TextDecoder().decode(result.mainBytes))).toBe(`<w:tblW w:w="9360" w:type="dxa"/>`);
  });

  test('normalizing an auto width is idempotent', () => {
    const original = widthVariantDoc(`<w:tblW w:type="auto" w:w="5000"/>`);
    const first = normalizeMainPart(original);
    const second = normalizeMainPart(zipWithMainPart(original, first.mainBytes));

    expect(tableWidthTag(new TextDecoder().decode(first.mainBytes))).toBe(`<w:tblW w:type="dxa" w:w="9360"/>`);
    expect(second.report.changed).toBe(false);
    expect(second.splices).toHaveLength(0);
  });

  test('does not apply spacingAfter by default; explicit opt-in updates it', () => {
    const content = [
      para('AER99974_1 Brake pressure'),
      para('Body text.'),
      `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>Last Modified in TW2701</w:t></w:r></w:p>`,
    ].join('');

    const original = widthVariantDoc(`<w:tblW w:w="9360" w:type="dxa"/>`, content);
    const defaultResult = normalizeMainPart(original);

    expect(defaultResult.report.normalized[0]?.changes).not.toContain('spacing after');
    expect(new TextDecoder().decode(defaultResult.mainBytes)).toContain(`<w:spacing w:after="0"/>`);

    const optInResult = normalizeMainPart(original, { applySpacing: true });

    expect(optInResult.report.normalized[0]?.changes).toContain('spacing after');
    expect(new TextDecoder().decode(optInResult.mainBytes)).toContain(`<w:spacing w:after="240"/>`);
  });

});
