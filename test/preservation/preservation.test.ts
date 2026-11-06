import { describe, expect, test } from 'bun:test';
import { loadModel, type DocModel } from '../../src/model/index.ts';
import type { Table } from '../../src/model/types.ts';
import { applyOps } from '../../src/patch/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { getProfile } from '../../src/profiles/index.ts';
import { runGuard } from '../../src/guard/index.ts';
import { NS } from '../../src/xml/index.ts';
import { readFileSync } from 'node:fs';
import { buildDocx } from '../support/docx.ts';

const W = NS.w;
const W14 = NS.w14;
const W15 = NS.w15;
const W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const W16CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = NS.pkgRel;
const CT_NS = NS.ct;
const CUSTOM_NS = NS.customProps;
const VT_NS = NS.vt;
const A_NS = NS.a;
const WP_NS = NS.wp;

const context = { author: 'Preservation Test', initials: 'PT', date: '2026-11-05T12:00:00Z', tracked: true } as const;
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

function singleCellTable(content: string): string {
  return `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
}

function interfaceTable(): string {
  const headerRow = `<w:tr><w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>${para('Signal Name')}</w:tc><w:tc><w:tcPr><w:tcW w:w="5760" w:type="dxa"/></w:tcPr>${para('Description')}</w:tc></w:tr>`;
  const dataRow1 = `<w:tr><w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>${para('brakePressureSignal')}</w:tc><w:tc><w:tcPr><w:tcW w:w="5760" w:type="dxa"/></w:tcPr>${para('HPCU brake pressure in bar')}</w:tc></w:tr>`;
  const dataRow2 = `<w:tr><w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/></w:tcPr>${para('gearPositionSignal')}</w:tc><w:tc><w:tcPr><w:tcW w:w="5760" w:type="dxa"/></w:tcPr>${para('Transmission gear selection')}</w:tc></w:tr>`;

  return `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="5760"/></w:tblGrid>${headerRow}${dataRow1}${dataRow2}</w:tbl>`;
}

function commentPart(): string {
  return `<w:comments xmlns:w="${W}"><w:comment w:id="1" w:author="Reviewer" w:initials="RV" w:date="2026-11-01T10:00:00Z"><w:p><w:r><w:t>Check requirement body</w:t></w:r></w:p></w:comment></w:comments>`;
}

function commentsExtended(): string {
  return `<w15:commentsEx xmlns:w15="${W15}" xmlns:w="${W}"><w15:commentEx w15:paraId="cmt-a" w15:done="0"/></w15:commentsEx>`;
}

function commentsIds(): string {
  return `<w16cid:commentsIds xmlns:w16cid="${W16CID}" xmlns:w="${W}"><w16cid:commentId w16cid:paraId="cmt-a" w16cid:durableId="1001"/></w16cid:commentsIds>`;
}

function commentsExtensible(): string {
  return `<w16cex:commentsEx xmlns:w16cex="${W16CEX}"></w16cex:commentsEx>`;
}

function people(): string {
  return `<w:people xmlns:w="${W}" xmlns:w15="${W15}"><w:person w15:authorId="0" w:initials="RV" w:name="Reviewer" w15:authorId2="0" w15:initials2="RV"/></w:people>`;
}

function customXmlPart(): string {
  return `<Data xmlns="http://schemas.example.com/custom"><Object objectId="AE99974"><Name>AE99974</Name></Object></Data>`;
}

function customProperties(): string {
  return `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VT_NS}"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="MX_NAME"><vt:lpwstr>AE99974</vt:lpwstr></property><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="MX_TYPE"><vt:lpwstr>Allocation Element</vt:lpwstr></property></Properties>`;
}

function documentXml(content: string): string {
  return `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${W14}" xmlns:w15="${W15}" xmlns:mc="${NS.mc}" xmlns:w16cid="${W16CID}" xmlns:w16cex="${W16CEX}" xmlns:a="${A_NS}" xmlns:wp="${WP_NS}"><w:body>${content}</w:body></w:document>`;
}

function relsXml(): string {
  return `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rId3" Type="${R}/commentsExtended" Target="commentsExtended.xml"/><Relationship Id="rId4" Type="${R}/commentsIds" Target="commentsIds.xml"/><Relationship Id="rId5" Type="${R}/commentsExtensible" Target="commentsExtensible.xml"/><Relationship Id="rId6" Type="${R}/people" Target="people.xml"/><Relationship Id="rId7" Type="${R}/custom-properties" Target="../docProps/custom.xml"/><Relationship Id="rId8" Type="${R}/image" Target="media/image1.png"/></Relationships>`;
}

function contentTypesXml(): string {
  const overrides = [
    ['/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
    ['/word/comments.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'],
    ['/word/commentsExtended.xml', 'application/vnd.ms-word.commentsExtended+xml'],
    ['/word/commentsIds.xml', 'application/vnd.ms-word.commentsIds+xml'],
    ['/word/commentsExtensible.xml', 'application/vnd.ms-word.commentsExtensible+xml'],
    ['/word/people.xml', 'application/vnd.ms-word.people+xml'],
    ['/docProps/custom.xml', 'application/vnd.openxmlformats-officedocument.custom-properties+xml'],
    ['/word/media/image1.png', 'image/png'],
    ['/customXml/item1.xml', 'application/xml'],
  ].map(([p, ct]) => `<Override PartName="${p}" ContentType="${ct}"/>`).join('');

  return `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/>${overrides}</Types>`;
}

function packageRels(): string {
  return `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
}

/** A representative AE document with requirements, interface tables, comments, revisions, custom XML, and relationships. */
function aeDocument(): Uint8Array {
  const req1 = singleCellTable(reqBlock('AER99974_1', 'Brake pressure limit', 'The HPCU brake pressure shall not exceed 300 bar during normal operation.', 'TW2701', 'req-a'));
  const req2 = singleCellTable(reqBlock('AER99974_2_Extended', 'Gear position validation', 'The gear position signal shall be validated against the transmission state before actuation.', 'TW2702', 'req-b'));
  const req3 = singleCellTable(reqBlock('AER99974_3', 'Signal timeout handling', 'If the brake pressure signal is absent for more than 500 ms, the system shall enter a safe state.', 'TW2703'));
  const iface = interfaceTable();

  const body = [
    req1,
    req2,
    req3,
    iface,
    // Tracked insertion
    `<w:p><w:ins w:id="100" w:author="Editor"><w:r><w:t>Tracked insertion text</w:t></w:r></w:ins></w:p>`,
    // Tracked deletion
    `<w:p><w:del w:id="101" w:author="Editor"><w:r><w:delText>Deleted tracked text</w:delText></w:r></w:del></w:p>`,
  ].join('');

  const parts = new Map<string, string>([
    ['[Content_Types].xml', contentTypesXml()],
    ['_rels/.rels', packageRels()],
    ['word/document.xml', documentXml(body)],
    ['word/_rels/document.xml.rels', relsXml()],
    ['word/comments.xml', commentPart()],
    ['word/commentsExtended.xml', commentsExtended()],
    ['word/commentsIds.xml', commentsIds()],
    ['word/commentsExtensible.xml', commentsExtensible()],
    ['word/people.xml', people()],
    ['customXml/item1.xml', customXmlPart()],
  ]);

  return buildDocx(parts);
}

// ── Snapshot functions ─────────────────────────────────────────────────────

interface Invariants {
  readonly reqIds: readonly string[];
  readonly reqOrder: readonly string[];
  readonly reqTexts: ReadonlyArray<{ readonly id: string; readonly text: string }>;
  readonly reqTextsAccepted: ReadonlyArray<{ readonly id: string; readonly text: string }>;
  readonly comments: ReadonlyArray<{ readonly id: string; readonly author: string; readonly text: string; readonly done: boolean; readonly anchorText: string }>;
  readonly revisions: Readonly<{
    readonly ins: number; readonly del: number; readonly moveFrom: number; readonly moveTo: number;
    readonly rPrChange: number; readonly pPrChange: number; readonly tblChange: number;
  }>;
  readonly metadata: {
    readonly custom: Record<string, string>;
    readonly customXmlParts: readonly string[];
  };
  readonly media: ReadonlyArray<{ readonly part: string; readonly sha256: string; readonly size: number }>;
  readonly parts: readonly string[];
  readonly rels: ReadonlyArray<{ readonly type: string; readonly target: string }>;
  readonly fields: readonly string[];
  readonly sections: number;
}

function captureInvariants(model: DocModel): Invariants {
  const requirements = aeProfile.requirements(model, 'original');
  const reqIds = requirements.map(r => r.id).sort();
  const reqTexts = requirements.map(r => ({ id: r.id, text: r.text('original') }));
  const reqTextsAccepted = requirements.map(r => ({ id: r.id, text: r.text('accepted') }));
  const reqOrder = requirements.map(r => r.id);

  return {
    reqIds,
    reqOrder,
    reqTexts,
    reqTextsAccepted,
    comments: model.comments.map(c => ({
      id: c.id,
      author: c.author,
      text: c.text,
      done: c.done,
      anchorText: c.anchorText,
    })),
    revisions: {
      ins: model.revisions.ins,
      del: model.revisions.del,
      moveFrom: model.revisions.moveFrom,
      moveTo: model.revisions.moveTo,
      rPrChange: model.revisions.rPrChange,
      pPrChange: model.revisions.pPrChange,
      tblChange: model.revisions.tblChange,
    },
    metadata: {
      custom: Object.fromEntries(model.metadata.custom),
      customXmlParts: [...model.metadata.customXmlParts].sort(),
    },
    media: model.media.map(m => ({ part: m.part, sha256: m.sha256, size: m.size })).sort((a, b) => a.part.localeCompare(b.part)),
    parts: [...model.pkg.partNames].sort(),
    rels: model.pkg.rels(model.pkg.mainPart).map(r => ({
      type: r.type,
      target: r.part ?? r.target,
    })),
    fields: model.fields.map(f => f.instr).sort(),
    sections: model.sections.length,
  };
}

function captureAcceptedRevisions(model: DocModel) {
  return { ins: model.revisions.ins, del: model.revisions.del };
}

function model(bytes: Uint8Array): DocModel {
  return loadModel(DocxPackage.open(bytes));
}

function applyOpsAndLoad(bytes: Uint8Array, ops: readonly import('../../src/plan/types.ts').Op[]): DocModel {
  const input = loadModel(DocxPackage.open(bytes));
  const result = applyOps(input, ops, context, undefined);

  return loadModel(DocxPackage.open(result.bytes));
}

// ── Tests ──────────────────────────────────────────────────────────────────

describe('AE preservation baseline', () => {
  test('unchanged document preserves all invariants', () => {
    const original = aeDocument();
    const input = model(original);
    const invariants = captureInvariants(input);

    // Verify the fixture actually contains what we expect
    expect(invariants.reqIds).toEqual(['AER99974_1', 'AER99974_2', 'AER99974_3']);
    expect(invariants.reqOrder).toEqual(['AER99974_1', 'AER99974_2', 'AER99974_3']);
    expect(invariants.comments.length).toBeGreaterThanOrEqual(1);
    expect(invariants.metadata.customXmlParts.length).toBeGreaterThanOrEqual(1);
    expect(invariants.revisions.ins).toBeGreaterThanOrEqual(1);
    expect(invariants.revisions.del).toBeGreaterThanOrEqual(1);
    expect(invariants.parts.length).toBeGreaterThanOrEqual(10);
    expect(invariants.rels.length).toBeGreaterThanOrEqual(5);
  });

  test('identity is stable across document loads', () => {
    const original = aeDocument();
    const id1 = aeProfile.identity(model(original));
    const id2 = aeProfile.identity(model(original));
    expect(id1).toEqual(id2);
  });

  test('replaceText on a requirement body preserves all invariants', () => {
    const original = aeDocument();
    const before = captureInvariants(model(original));

    const ops = [{
      op: 'replaceText' as const,
      loc: 't0:r0:c0:p1',
      find: 'The HPCU brake pressure shall not exceed 300 bar during normal operation.',
      text: 'The HPCU brake pressure shall not exceed 320 bar during normal operation.',
    }];

    const after = applyOpsAndLoad(original, ops);
    const afterInv = captureInvariants(after);

    // The requirement ID set and order is preserved
    expect(afterInv.reqIds).toEqual(before.reqIds);
    expect(afterInv.reqOrder).toEqual(before.reqOrder);

    // Comments, metadata, media, parts, and relationships are all preserved
    expect(afterInv.comments).toEqual(before.comments);
    expect(afterInv.metadata).toEqual(before.metadata);
    expect(afterInv.media).toEqual(before.media);
    expect(afterInv.parts).toEqual(before.parts);
    expect(afterInv.rels).toEqual(before.rels);
    expect(afterInv.fields).toEqual(before.fields);

    // The tracked replaceText adds 1 insertion and 1 deletion; the original
    // revision entries are preserved (total = original + new tracked changes).
    expect(afterInv.revisions.ins).toBeGreaterThanOrEqual(before.revisions.ins);
    expect(afterInv.revisions.del).toBeGreaterThanOrEqual(before.revisions.del);

    // The changed requirement text reflects the new content in the accepted view
    const changedReq = afterInv.reqTextsAccepted.find(r => r.id === 'AER99974_1');
    expect(changedReq?.text).toContain('320 bar');
  });

  test('unchanged document produces no guard findings', () => {
    const original = aeDocument();
    const input = model(original);
    const findings = runGuard(input, input, aeProfile);
    expect(findings).toHaveLength(0);
  });

  test('removing a requirement table is detected', () => {
    const original = aeDocument();
    const before = captureInvariants(model(original));

    const ops = [{ op: 'deleteBlocks' as const, loc: 't1', tracked: false }];
    const after = applyOpsAndLoad(original, ops);
    const afterInv = captureInvariants(after);

    // AER99974_2 should be missing
    expect(afterInv.reqIds).not.toEqual(before.reqIds);
    expect(afterInv.reqIds).not.toContain('AER99974_2');
  });

  test('removing a comment is detected', () => {
    const original = aeDocument();
    const before = captureInvariants(model(original));

    const ops = [{ op: 'deleteComment' as const, comment: '1' }];
    const after = applyOpsAndLoad(original, ops);
    const afterInv = captureInvariants(after);

    expect(afterInv.comments).not.toEqual(before.comments);
    expect(afterInv.comments.length).toBe(before.comments.length - 1);
  });

  test('removing a custom XML part is detected', () => {
    const original = aeDocument();
    const before = captureInvariants(model(original));

    // Build a document without the custom XML part
    const body = documentXml(
      singleCellTable(reqBlock('AER99974_1', 'Brake pressure limit', 'The HPCU brake pressure shall not exceed 300 bar during normal operation.', 'TW2701', 'req-a'))
    );

    const noCustomParts = new Map<string, string>([
      ['[Content_Types].xml', contentTypesXml()],
      ['_rels/.rels', packageRels()],
      ['word/document.xml', body],
      ['word/_rels/document.xml.rels', relsXml()],
      ['word/comments.xml', commentPart()],
      ['word/commentsExtended.xml', commentsExtended()],
      ['word/commentsIds.xml', commentsIds()],
      ['word/commentsExtensible.xml', commentsExtensible()],
      ['word/people.xml', people()],
      ['docProps/custom.xml', customProperties()],
    ]);

    const withoutCustom = buildDocx(noCustomParts);
    const after = model(withoutCustom);
    const afterInv = captureInvariants(after);

    // The custom XML part should be missing
    expect(afterInv.metadata.customXmlParts).not.toEqual(before.metadata.customXmlParts);
    expect(afterInv.metadata.customXmlParts.length).toBe(before.metadata.customXmlParts.length - 1);
  });

  test('accepting a revision removes tracked insertion from revision stats', () => {
    const original = aeDocument();
    const before = captureAcceptedRevisions(model(original));

    const ops = [{ op: 'acceptRevision' as const, revision: '100' }];
    const after = applyOpsAndLoad(original, ops);
    const afterStats = captureAcceptedRevisions(after);

    expect(afterStats.ins).toBe(before.ins - 1);
  });

  test('rejecting a revision removes tracked deletion from revision stats', () => {
    const original = aeDocument();
    const before = captureAcceptedRevisions(model(original));

    const ops = [{ op: 'rejectRevision' as const, revision: '101' }];
    const after = applyOpsAndLoad(original, ops);
    const afterStats = captureAcceptedRevisions(after);

    expect(afterStats.del).toBe(before.del - 1);
  });

  test('package parts and relationships are stable after a text edit', () => {
    const original = aeDocument();
    const before = captureInvariants(model(original));

    const ops = [{
      op: 'replaceText' as const,
      loc: 't2:r0:c0:p1',
      find: 'If the brake pressure signal is absent for more than 500 ms, the system shall enter a safe state.',
      text: 'If the brake pressure signal is absent for more than 600 ms, the system shall enter a safe state.',
    }];

    const after = applyOpsAndLoad(original, ops);
    const afterInv = captureInvariants(after);

    expect(afterInv.parts).toEqual(before.parts);
    expect(afterInv.rels).toEqual(before.rels);
  });

  test('interface table structure and content are preserved', () => {
    const original = aeDocument();
    const input = model(original);

    // SAFETY: stories[0] is the main body story; blocks with loc 't3' are tables in document order.
    const ifaceTable = input.stories[0]?.blocks.find(b => b.kind === 'tbl' && b.loc === 't3') as Table | undefined;
    expect(ifaceTable).toBeDefined();

    if (ifaceTable !== undefined) {
      const headerText = ifaceTable.rows[0]?.text('original') ?? '';
      expect(headerText).toContain('Signal Name');
      expect(headerText).toContain('Description');
      expect(ifaceTable.rows.length).toBe(3);
    }
  });

  test('AE requirement ID detection finds all AER headings', () => {
    const original = aeDocument();
    const input = model(original);
    const reqs = aeProfile.requirements(input, 'original');

    expect(reqs.map(r => r.id)).toEqual(['AER99974_1', 'AER99974_2', 'AER99974_3']);

    for (const req of reqs) {
      expect(req.text('original')).toContain(req.id);
    }
  });

  test('TagCoverage parser availability check', () => {
    const original = aeDocument();
    const input = model(original);
    const reqs = aeProfile.requirements(input, 'original');

    // The AE profile's AER ID detection is what TagCoverage uses.
    // If the external TagCoverage tool is not installed, report that explicitly.
    const detectedIds = reqs.map(r => r.id);
    expect(detectedIds.length).toBe(3);

    // TagCoverage is an external tool — check if it's available as a dependency.
    // The package.json declares it as an optional peer dependency; when absent,
    // the AER ID detection above is a local approximation, not the real coverage check.
    const packageJson = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8'));

    const tcAvailable = packageJson.optionalDependencies?.tagcoverage !== undefined ||
                        packageJson.dependencies?.tagcoverage !== undefined;

    if (!tcAvailable) {
      console.log('TagCoverage parser: unavailable (external dependency not installed)');
    }
    // When unavailable, the AER ID detection above is a local approximation
    // — not equivalent to passing the real coverage check.
  });
});
