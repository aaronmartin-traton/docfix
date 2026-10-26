import { describe, expect, test } from 'bun:test';
import { loadModel, type DocModel, type Table } from '../../src/model/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { NS, descendants } from '../../src/xml/index.ts';
import { buildDocx } from '../support/docx.ts';

const W = NS.w;
const W14 = NS.w14;
const R = NS.r;
const context = { author: 'Copy Author', initials: 'CA', date: '2026-10-26T12:00:00Z', tracked: true } as const;
const MAIN_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const RELS_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
const decoder = new TextDecoder();

function document(body: string): string {
  return `<w:document xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="${R}" xmlns:a="${NS.a}"><w:body>${body}</w:body></w:document>`;
}

function contentTypes(extra: readonly string[] = []): string {
  return `<Types xmlns="${NS.ct}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="${RELS_CONTENT_TYPE}"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${MAIN_CONTENT_TYPE}"/>${extra.join('')}</Types>`;
}

function relationships(items: readonly string[]): string {
  return `<Relationships xmlns="${NS.pkgRel}">${items.join('')}</Relationships>`;
}

function rel(id: string, type: string, target: string, external = false): string {
  const mode = external ? ' TargetMode="External"' : '';

  return `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"${mode}/>`;
}

function model(parts: ReadonlyMap<string, string>): DocModel {
  return loadModel(DocxPackage.open(buildDocx(parts)));
}

function requireTable(target: DocModel): Table {
  for (const story of target.stories) {
    for (const block of story.blocks) {
      if (block.kind === 'tbl') return block;
    }
  }

  throw new Error('Expected a table in the model');
}

function paragraphNumId(target: DocModel, loc: string): string | undefined {
  const paragraph = target.block(loc);

  if (paragraph?.kind !== 'p') return undefined;

  for (const element of descendants(paragraph.el, W, 'numId')) return element.attr(W, 'val');

  return undefined;
}

function row(key: string, text: string): string {
  return `<w:tr><w:tc><w:p><w:r><w:t>${key}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr>`;
}

describe('copy patch operations', () => {
  test('imports blocks, nested relationships, styles, numbering, bookmarks, and accepted revision content', () => {
    const sourceParts = new Map<string, string>([
      ['[Content_Types].xml', contentTypes([
        `<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
        `<Override PartName="/word/embeddings/book1.xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>`,
      ])],
      ['word/document.xml', document(`<w:p w14:paraId="11111111" w14:textId="11111112"><w:pPr><w:pStyle w:val="Fancy"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr><w:pPrChange w:id="10"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>before </w:t></w:r><w:del w:id="11"><w:r><w:delText>deleted</w:delText></w:r></w:del><w:ins w:id="12"><w:r><w:t>inserted </w:t></w:r></w:ins><w:moveFrom w:id="13"><w:r><w:delText>moved-away</w:delText></w:r></w:moveFrom><w:moveTo w:id="14"><w:r><w:t>moved </w:t></w:r></w:moveTo><w:commentRangeStart w:id="15"/><w:r><w:commentReference w:id="15"/></w:r><w:commentRangeEnd w:id="15"/><w:bookmarkStart w:id="1" w:name="Existing"/><w:r><w:drawing><a:blip r:embed="rId20"/><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId40"/></w:drawing></w:r><w:hyperlink r:id="rId30"><w:r><w:t>link</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="_Hidden"/><w:bookmarkEnd w:id="2"/></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr><w:r><w:t>direct</w:t></w:r></w:p>`) ],
      ['word/_rels/document.xml.rels', relationships([
        rel('rId1', 'styles', 'styles.xml'),
        rel('rId2', 'numbering', 'numbering.xml'),
        rel('rId20', 'image', 'media/image1.png'),
        rel('rId30', 'hyperlink', 'https://example.test/copy', true),
        rel('rId40', 'chart', 'charts/chart1.xml'),
      ])],
      ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Fancy"><w:name w:val="Fancy"/><w:basedOn w:val="Base"/></w:style><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`],
      ['word/numbering.xml', `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="10"><w:nsid w:val="AAAA"/><w:tmpl w:val="1111"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="11"><w:nsid w:val="BBBB"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="4"><w:abstractNumId w:val="10"/></w:num><w:num w:numId="5"><w:abstractNumId w:val="11"/></w:num></w:numbering>`],
      ['word/media/image1.png', 'PNG fixture bytes'],
      ['word/charts/chart1.xml', `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}"><c:externalData r:id="rId5"/></c:chartSpace>`],
      ['word/charts/_rels/chart1.xml.rels', relationships([rel('rId5', 'package', '../embeddings/book1.xlsx')])],
      ['word/embeddings/book1.xlsx', 'embedded workbook bytes'],
    ]);

    const targetParts = new Map<string, string>([
      ['[Content_Types].xml', contentTypes()],
      ['word/document.xml', document(`<w:p><w:bookmarkStart w:id="4" w:name="Existing"/><w:r><w:t>anchor</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>`) ],
      ['word/_rels/document.xml.rels', relationships([rel('rId1', 'styles', 'styles.xml'), rel('rId2', 'numbering', 'numbering.xml')])],
      ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`],
      ['word/numbering.xml', `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="2"><w:nsid w:val="CCCC"/><w:tmpl w:val="2222"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="2"/></w:num></w:numbering>`],
    ]);

    const source = model(sourceParts);
    const target = model(targetParts);

    const result = applyOps(target, [
      { op: 'copyBlocks', from: 'p0', after: 'p0' },
      { op: 'copyBlocks', from: 'p1', after: 'p0', tracked: false },
    ], context, source);

    const output = loadModel(DocxPackage.open(result.bytes));
    const copiedTracked = output.block('p1');
    const copiedDirect = output.block('p2');
    const xml = output.pkg.xml(output.pkg.mainPart).text(0, output.pkg.bytes(output.pkg.mainPart).length);
    const stylesPart = output.pkg.rels(output.pkg.mainPart).find((relationship) => relationship.type.endsWith('/styles'))?.part;
    const numberingPart = output.pkg.rels(output.pkg.mainPart).find((relationship) => relationship.type.endsWith('/numbering'))?.part;
    const styles = stylesPart === undefined ? undefined : output.pkg.xml(stylesPart);
    const numbering = numberingPart === undefined ? undefined : output.pkg.xml(numberingPart);
    const styleIds = styles === undefined ? [] : Array.from(descendants(styles.root, W, 'style')).map((style) => style.attr(W, 'styleId'));
    const abstractIds = numbering === undefined ? [] : Array.from(descendants(numbering.root, W, 'abstractNum')).map((item) => item.attr(W, 'abstractNumId'));
    const numIds = numbering === undefined ? [] : Array.from(descendants(numbering.root, W, 'num')).map((item) => item.attr(W, 'numId'));
    const rels = output.pkg.rels(output.pkg.mainPart);
    const imageRelationship = rels.find((relationship) => relationship.type.endsWith('/image'));
    const chartRelationship = rels.find((relationship) => relationship.type.endsWith('/chart'));
    const hyperlinkRelationship = rels.find((relationship) => relationship.type.endsWith('/hyperlink'));

    const copiedImageId = copiedTracked?.kind === 'p'
      ? Array.from(descendants(copiedTracked.el, NS.a, 'blip'))[0]?.attr(R, 'embed')
      : undefined;

    const copiedHyperlinkId = copiedTracked?.kind === 'p'
      ? Array.from(descendants(copiedTracked.el, W, 'hyperlink'))[0]?.attr(R, 'id')
      : undefined;

    expect(copiedTracked?.kind === 'p' ? copiedTracked.text('accepted') : '').toBe('before inserted moved link');
    expect(copiedTracked?.kind === 'p' ? copiedTracked.text('original') : '').toBe('');

    expect(copiedTracked?.kind === 'p' ? copiedTracked.paraId : undefined).toMatch(/^[0-7][0-9a-f]{7}$/u);
    expect(copiedTracked?.kind === 'p' ? copiedTracked.el.attr(W14, 'textId') : undefined).toMatch(/^[0-7][0-9a-f]{7}$/u);
    expect(copiedTracked?.kind === 'p' ? copiedTracked.paraId : undefined).not.toBe('11111111');
    expect(copiedTracked?.kind === 'p' ? copiedTracked.el.attr(W14, 'textId') : undefined).not.toBe('11111112');
    expect(copiedDirect?.kind === 'p' ? copiedDirect.text('accepted') : '').toBe('direct');
    expect(copiedDirect?.kind === 'p' ? copiedDirect.text('original') : '').toBe('direct');
    expect(xml).not.toContain('deleted');
    expect(xml).not.toContain('moved-away');
    expect(xml).not.toContain('commentRange');
    expect(xml).not.toContain('commentReference');
    expect(xml).not.toContain('_Hidden');
    expect(xml).toContain('<w:ins');
    expect(xml).toContain('w:name="Existing_copy1"');
    expect(styleIds).toContain('Base');
    expect(styleIds).toContain('Fancy');
    expect(paragraphNumId(output, 'p1')).toBe('7');
    expect(paragraphNumId(output, 'p2')).not.toBe('5');
    expect(abstractIds).toContain('2');
    expect(abstractIds).toContain('3');
    expect(numIds).toContain('7');
    expect(numIds).toContain('8');
    expect(imageRelationship?.part).toBeDefined();
    expect(imageRelationship?.id).not.toBe('rId20');
    expect(copiedImageId).toBe(imageRelationship?.id);
    expect(copiedHyperlinkId).toBe(hyperlinkRelationship?.id);
    expect(imageRelationship?.part === undefined ? undefined : output.pkg.contentType(imageRelationship.part)).toBe('image/png');
    expect(imageRelationship?.part === undefined ? '' : decoder.decode(output.pkg.bytes(imageRelationship.part))).toBe('PNG fixture bytes');
    expect(hyperlinkRelationship?.external).toBe(true);
    expect(hyperlinkRelationship?.target).toBe('https://example.test/copy');
    expect(chartRelationship?.part).toBeDefined();

    const chartPart = chartRelationship?.part;
    const chartRels = chartPart === undefined ? [] : output.pkg.rels(chartPart);
    const workbookPart = chartRels.find((relationship) => relationship.type.endsWith('/package'))?.part;

    expect(workbookPart).toBeDefined();
    expect(workbookPart === undefined ? '' : decoder.decode(output.pkg.bytes(workbookPart))).toBe('embedded workbook bytes');
    expect(workbookPart === undefined ? undefined : output.pkg.contentType(workbookPart)).toBe('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    expect(result.applied).toHaveLength(2);
  });

  test('reuses byte-identical target media instead of importing a duplicate', () => {
    const source = model(new Map([
      ['[Content_Types].xml', contentTypes()],
      ['word/document.xml', document(`<w:p><w:r><w:drawing><a:blip r:embed="rId9"/></w:drawing></w:r></w:p>`) ],
      ['word/_rels/document.xml.rels', relationships([rel('rId9', 'image', 'media/source.png')])],
      ['word/media/source.png', 'same image bytes'],
    ]));

    const target = model(new Map([
      ['[Content_Types].xml', contentTypes()],
      ['word/document.xml', document('<w:p><w:r><w:t>anchor</w:t></w:r></w:p>')],
      ['word/media/existing.png', 'same image bytes'],
    ]));

    const result = applyOps(target, [{ op: 'copyBlocks', from: 'p0', after: 'p0', tracked: false }], context, source);
    const output = loadModel(DocxPackage.open(result.bytes));
    const image = output.pkg.rels(output.pkg.mainPart).find((relationship) => relationship.type.endsWith('/image'));

    expect(image?.part).toBe('word/media/existing.png');
    expect(output.pkg.partNames.filter((part) => part.startsWith('word/media/'))).toEqual(['word/media/existing.png']);
    expect(output.pkg.contentType('word/media/existing.png')).toBe('image/png');
  });

  test('copies a source row into the matching target table and tracks row insertion', () => {
    const source = model(new Map([
      ['word/document.xml', document(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>${row('KEY-2', 'new row')}</w:tbl>`)],
    ]));

    const target = model(new Map([
      ['word/document.xml', document(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>${row('KEY-1', 'existing row')}</w:tbl>`)],
    ]));

    const sourceTable = requireTable(source);
    const targetTable = requireTable(target);
    const sourceRow = sourceTable.rows[0];
    const targetRow = targetTable.rows[0];

    if (sourceRow === undefined || targetRow === undefined) throw new Error('Expected source and target rows');
    const result = applyOps(target, [{ op: 'copyRow', from: sourceRow.loc, table: targetTable.loc, after: targetRow.loc }], context, source);
    const output = loadModel(DocxPackage.open(result.bytes));
    const outputTable = requireTable(output);
    const copied = outputTable.rows[1];
    const xml = output.pkg.xml(output.pkg.mainPart).text(0, output.pkg.bytes(output.pkg.mainPart).length);

    expect(outputTable.rows).toHaveLength(2);
    expect(copied?.cells[0]?.text('accepted')).toBe('KEY-2');
    expect(copied?.cells[1]?.text('accepted')).toBe('new row');
    expect(xml).toContain('<w:trPr><w:ins');
    expect(xml).toContain('<w:ins w:id=');
    expect(result.applied[0]?.touched).toEqual([targetTable.loc, targetRow.loc]);
  });
  test('normalizes source revisions and removes comment and hidden bookmark markers', () => {
    const source = model(new Map([
      ['word/document.xml', document('<w:p><w:bookmarkStart w:id="8" w:name="Collision"/><w:ins w:id="10"><w:r><w:t>inserted </w:t></w:r></w:ins><w:del w:id="11"><w:r><w:delText>deleted</w:delText></w:r></w:del><w:moveFrom w:id="12"><w:r><w:delText>old move</w:delText></w:r></w:moveFrom><w:moveTo w:id="13"><w:r><w:t>moved</w:t></w:r></w:moveTo><w:commentRangeStart w:id="14"/><w:r><w:commentReference w:id="14"/></w:r><w:commentRangeEnd w:id="14"/><w:bookmarkEnd w:id="8"/><w:bookmarkStart w:id="9" w:name="_Hidden"/><w:bookmarkEnd w:id="9"/></w:p>')],
    ]));

    const target = model(new Map([
      ['word/document.xml', document('<w:p><w:bookmarkStart w:id="2" w:name="Collision"/><w:r><w:t>anchor</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>')],
    ]));

    const result = applyOps(target, [{ op: 'copyBlocks', from: 'p0', after: 'p0', tracked: false }], context, source);
    const output = loadModel(DocxPackage.open(result.bytes));
    const copied = output.block('p1');
    const xml = output.pkg.xml(output.pkg.mainPart).text(0, output.pkg.bytes(output.pkg.mainPart).length);
    const bookmarks = Array.from(descendants(output.pkg.xml(output.pkg.mainPart).root, W, 'bookmarkStart'));

    expect(copied?.kind === 'p' ? copied.text('accepted') : '').toBe('inserted moved');
    expect(copied?.kind === 'p' ? copied.text('original') : '').toBe('inserted moved');
    expect(xml).not.toContain('<w:del');
    expect(xml).not.toContain('<w:moveFrom');
    expect(xml).not.toContain('<w:moveTo');
    expect(xml).not.toContain('commentRange');
    expect(xml).not.toContain('commentReference');
    expect(xml).not.toContain('_Hidden');
    expect(bookmarks[1]?.attr(W, 'name')).toBe('Collision_copy1');
    expect(bookmarks[1]?.attr(W, 'id')).not.toBe('8');
  });

  test('imports a missing style chain into target styles.xml', () => {
    const source = model(new Map([
      ['word/document.xml', document('<w:p><w:pPr><w:pStyle w:val="Leaf"/></w:pPr><w:r><w:t>styled</w:t></w:r></w:p>')],
      ['word/_rels/document.xml.rels', relationships([rel('rId1', 'styles', 'styles.xml')])],
      ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Parent"><w:name w:val="Parent"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Leaf"><w:name w:val="Leaf"/><w:basedOn w:val="Parent"/></w:style></w:styles>`],
    ]));

    const target = model(new Map([
      ['word/document.xml', document('<w:p><w:r><w:t>anchor</w:t></w:r></w:p>')],
      ['word/_rels/document.xml.rels', relationships([rel('rId1', 'styles', 'styles.xml')])],
      ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`],
    ]));

    const result = applyOps(target, [{ op: 'copyBlocks', from: 'p0', after: 'p0', tracked: false }], context, source);
    const output = loadModel(DocxPackage.open(result.bytes));
    const stylesPart = output.pkg.rels(output.pkg.mainPart).find((relationship) => relationship.type.endsWith('/styles'))?.part;

    if (stylesPart === undefined) throw new Error('Expected target styles part');
    const styleIds = Array.from(descendants(output.pkg.xml(stylesPart).root, W, 'style')).map((style) => style.attr(W, 'styleId'));

    expect(styleIds).toContain('Normal');
    expect(styleIds).toContain('Parent');
    expect(styleIds).toContain('Leaf');
  });

  test('creates numbering.xml and remaps source numbering when target has no numbering part', () => {
    const source = model(new Map([
      ['word/document.xml', document('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="8"/></w:numPr></w:pPr><w:r><w:t>numbered</w:t></w:r></w:p>')],
      ['word/_rels/document.xml.rels', relationships([rel('rId1', 'numbering', 'numbering.xml')])],
      ['word/numbering.xml', `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="5"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="8"><w:abstractNumId w:val="5"/></w:num></w:numbering>`],
    ]));

    const target = model(new Map([
      ['word/document.xml', document('<w:p><w:r><w:t>anchor</w:t></w:r></w:p>')],
    ]));

    const result = applyOps(target, [{ op: 'copyBlocks', from: 'p0', after: 'p0', tracked: false }], context, source);
    const output = loadModel(DocxPackage.open(result.bytes));
    const numberingRelationship = output.pkg.rels(output.pkg.mainPart).find((relationship) => relationship.type.endsWith('/numbering'));
    const numberingPart = numberingRelationship?.part;

    expect(numberingPart).toBeDefined();
    expect(numberingPart === undefined ? undefined : output.pkg.contentType(numberingPart)).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
    expect(output.pkg.partNames).toContain('word/numbering.xml');
    expect(paragraphNumId(output, 'p1')).not.toBe('8');
  });

  test('preserves tracked versus direct copy semantics independently', () => {
    const source = model(new Map([
      ['word/document.xml', document('<w:p><w:r><w:t>tracked text</w:t></w:r></w:p><w:p><w:r><w:t>direct text</w:t></w:r></w:p>')],
    ]));

    const target = model(new Map([
      ['word/document.xml', document('<w:p><w:r><w:t>anchor</w:t></w:r></w:p>')],
    ]));

    const result = applyOps(target, [
      { op: 'copyBlocks', from: 'p0', after: 'p0', tracked: true },
      { op: 'copyBlocks', from: 'p1', after: 'p0', tracked: false },
    ], context, source);

    const output = loadModel(DocxPackage.open(result.bytes));
    const tracked = output.block('p1');
    const direct = output.block('p2');

    expect(tracked?.kind === 'p' ? tracked.text('accepted') : '').toBe('tracked text');
    expect(tracked?.kind === 'p' ? tracked.text('original') : '').toBe('');
    expect(direct?.kind === 'p' ? direct.text('accepted') : '').toBe('direct text');
    expect(direct?.kind === 'p' ? direct.text('original') : '').toBe('direct text');
  });

});
