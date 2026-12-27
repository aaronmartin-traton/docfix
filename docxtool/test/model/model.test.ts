import { describe, expect, test } from 'bun:test';
import { DocxPackage } from '../../src/pkg/package.ts';
import { loadModel } from '../../src/model/index.ts';
import { buildDocx } from '../support/docx.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const PKGREL = 'http://schemas.openxmlformats.org/package/2006/relationships';

function model(parts: ReadonlyMap<string, string>) {
  return loadModel(DocxPackage.open(buildDocx(parts)));
}

function document(body: string): string {
  return `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${W14}" xmlns:w15="${W15}" xmlns:w16cid="${W16CID}"><w:body>${body}</w:body></w:document>`;
}

describe('DOCX model', () => {
  test('builds original and accepted paragraph views and maps text atoms to source runs', () => {
    const result = model(new Map([
      ['word/document.xml', document('<w:p><w:r><w:t>A</w:t></w:r><w:ins w:id="1" w:author="Ada"><w:r><w:t>I</w:t></w:r></w:ins><w:del w:id="2" w:author="Bob"><w:r><w:delText>D</w:delText></w:r></w:del><w:moveFrom w:id="3"><w:r><w:delText>F</w:delText></w:r></w:moveFrom><w:moveTo w:id="4"><w:r><w:t>T</w:t></w:r></w:moveTo></w:p><w:p><w:r><w:t>A&#160;</w:t><w:tab/><w:br/><w:noBreakHyphen/><w:sym w:char="2603"/></w:r></w:p>')],
    ]));

    const first = result.block('p0');
    const second = result.block('p1');

    expect(first?.kind).toBe('p');

    if (first?.kind !== 'p' || second?.kind !== 'p') throw new Error('Expected paragraph blocks');
    expect(first.text('original')).toBe('ADF');
    expect(first.text('accepted')).toBe('AIT');
    expect(first.atoms[0]?.run.local).toBe('r');
    expect(first.atoms[0]?.start).toBeLessThan(first.atoms[0]?.end ?? 0);
    expect(second.text('accepted')).toBe('A\u00a0\t\n\u2011☃');
    expect(second.atoms.map((atom) => atom.text)).toEqual(['A\u00a0', '\t', '\n', '\u2011', '☃']);
    expect(result.revisions).toMatchObject({ ins: 1, del: 1, moveFrom: 1, moveTo: 1 });
  });

  test('text deleted inside another author\'s insertion is in neither view', () => {
    const result = model(new Map([
      ['word/document.xml', document('<w:p><w:r><w:t>A</w:t></w:r><w:ins w:id="1" w:author="Ada"><w:del w:id="2" w:author="Bob"><w:r><w:delText>X</w:delText></w:r></w:del></w:ins></w:p>')],
    ]));

    const paragraph = result.block('p0');

    if (paragraph?.kind !== 'p') throw new Error('Expected a paragraph block');

    expect(paragraph.text('original')).toBe('A');
    expect(paragraph.text('accepted')).toBe('A');
  });

  test('composes accepted and original visibility through every nested revision pair', () => {
    const kinds = ['ins', 'del', 'moveFrom', 'moveTo'] as const;

    for (const outer of kinds) {
      for (const inner of kinds) {
        const text = inner === 'del' || inner === 'moveFrom' ? '<w:delText>X</w:delText>' : '<w:t>X</w:t>';
        const body = `<w:p><w:${outer} w:id="1" w:author="Ada"><w:${inner} w:id="2" w:author="Bob"><w:r>${text}</w:r></w:${inner}></w:${outer}></w:p>`;
        const result = model(new Map([['word/document.xml', document(body)]]));
        const paragraph = result.block('p0');
        const hiddenInAccepted = [outer, inner].some((kind) => kind === 'del' || kind === 'moveFrom');
        const hiddenInOriginal = [outer, inner].some((kind) => kind === 'ins' || kind === 'moveTo');

        if (paragraph?.kind !== 'p') throw new Error('Expected a paragraph block');

        expect(paragraph.text('accepted')).toBe(hiddenInAccepted ? '' : 'X');
        expect(paragraph.text('original')).toBe(hiddenInOriginal ? '' : 'X');
      }
    }
  });

  test('locates tables, nested tables, merged cells, row revisions, and linked stories', () => {
    const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="h1" Type="${R}/header" Target="header1.xml"/><Relationship Id="f1" Type="${R}/footer" Target="footer1.xml"/><Relationship Id="fn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`;
    const body = '<w:p><w:r><w:t>before</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:ins w:id="10" w:author="Ada"/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>outer</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>next</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr><w:headerReference w:type="default" r:id="h1"/><w:footerReference w:type="first" r:id="f1"/><w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/></w:sectPr>';

    const result = model(new Map([
      ['word/document.xml', document(body)],
      ['word/_rels/document.xml.rels', rels],
      ['word/header1.xml', `<w:hdr xmlns:w="${W}"><w:p><w:r><w:t>head</w:t></w:r></w:p></w:hdr>`],
      ['word/footer1.xml', `<w:ftr xmlns:w="${W}"><w:p><w:r><w:t>foot</w:t></w:r></w:p></w:ftr>`],
      ['word/footnotes.xml', `<w:footnotes xmlns:w="${W}"><w:footnote w:id="2"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote></w:footnotes>`],
    ]));

    const table = result.block('t0');

    expect(result.stories.map((story) => `${story.kind}:${story.id}`)).toContain('header:hdr1');
    expect(result.stories.map((story) => `${story.kind}:${story.id}`)).toContain('footer:ftr1');
    expect(result.stories.find((story) => story.kind === 'footnote')?.blocks[0]?.loc).toBe('fn2:p0');
    expect(table?.kind).toBe('tbl');

    if (table?.kind !== 'tbl') throw new Error('Expected table block');
    expect(table.grid).toEqual([1000, 2000]);
    expect(table.rows[0]?.revision?.kind).toBe('ins');
    expect(result.revisions.ins).toBe(1);
    expect(table.rows[0]?.cells[0]?.gridSpan).toBe(2);
    expect(table.rows[0]?.cells[1]?.vMerge).toBe('continue');
    expect(result.block('t0:r0:c0:p0')?.kind).toBe('p');
    expect(result.block('t0:r0:c0:t0:r0:c0:p0')?.kind).toBe('p');
    expect(result.sections[0]?.headers.get('default')).toBe('word/header1.xml');
    expect(result.sections[0]?.footers.get('first')).toBe('word/footer1.xml');
    expect(result.sections[0]?.pageWidth).toBe(12240);
  });

  test('tracks nested complex fields and simple fields while excluding instructions from text', () => {
    const xml = '<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> REF </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>A</w:t><w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>7</w:t><w:fldChar w:fldCharType="end"/><w:t>B</w:t><w:fldChar w:fldCharType="end"/><w:fldSimple w:instr=" DATE "><w:r><w:t>today</w:t></w:r></w:fldSimple></w:r></w:p>';
    const result = model(new Map([['word/document.xml', document(xml)]]));
    const paragraph = result.block('p0');

    if (paragraph?.kind !== 'p') throw new Error('Expected paragraph block');
    expect(paragraph.text('accepted')).toBe('A7Btoday');
    const instructions: string[] = [];

    for (const atom of paragraph.atoms) {
      if (atom.inField === 'instr') instructions.push(atom.text);
    }

    expect(instructions).toEqual([' REF ', ' PAGE ']);
    expect(result.fields.map((field) => field.instr.trim())).toEqual(['REF', 'PAGE', 'DATE']);
    expect(result.fields.map((field) => field.result)).toEqual(['A7B', '7', 'today']);
  });

  test('uses only the Choice branch of AlternateContent', () => {
    const body = '<w:p><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:r><w:t>choice</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:t>fallback</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>';
    const result = model(new Map([['word/document.xml', document(body)]]));

    const paragraph = result.block('p0');

    if (paragraph?.kind !== 'p') throw new Error('Expected paragraph block');

    expect(paragraph.text('accepted')).toBe('choice');
  });

  test('excludes DrawingML and OMML text from Word paragraph text', () => {
    const body = '<w:p><w:r><w:t>word</w:t><w:drawing><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><a:t>drawing</a:t><a:br/></a:graphicData></a:graphic></w:drawing><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>math</m:t></m:r></m:oMath></w:r></w:p>';
    const result = model(new Map([['word/document.xml', document(body)]]));

    const paragraph = result.block('p0');

    if (paragraph?.kind !== 'p') throw new Error('Expected paragraph block');

    expect(paragraph.text('accepted')).toBe('word');
    expect(paragraph.atoms.map((atom) => atom.text)).toEqual(['word']);
  });

  test('marks every paragraph wholly inside a multi-paragraph TOC result', () => {
    const body = '<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> TOC \\o &quot;1-3&quot; </w:instrText><w:fldChar w:fldCharType="separate"/></w:r></w:p>'
      + '<w:p><w:r><w:t>Entry 1</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGEREF _Toc1 \\h </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>'
      + '<w:p/>'
      + '<w:p><w:r><w:t>Entry 2</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGEREF _Toc2 \\h </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>2</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>'
      + '<w:p><w:r><w:t>Entry 3</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGEREF _Toc3 \\h </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>3</w:t><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="end"/></w:r></w:p>'
      + '<w:p><w:r><w:t>After TOC</w:t></w:r></w:p>';

    const result = model(new Map([['word/document.xml', document(body)]]));
    const expected: readonly (string | undefined)[] = [undefined, 'TOC', 'TOC', 'TOC', 'TOC', undefined];

    for (let index = 0; index < expected.length; index += 1) {
      const paragraph = result.block(`p${index}`);

      if (paragraph?.kind !== 'p') throw new Error('Expected paragraph block');

      expect(paragraph.fieldResult).toBe(expected[index]);
    }

    expect(result.fields.map((field) => field.instr.trim().split(' ')[0])).toEqual(['TOC', 'PAGEREF', 'PAGEREF', 'PAGEREF']);

  });

  test('connects comment ranges to atoms and resolves extended thread state and durable IDs', () => {
    const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="c" Type="${R}/comments" Target="comments.xml"/><Relationship Id="ce" Type="${R}/commentsExtended" Target="commentsExtended.xml"/><Relationship Id="ci" Type="${R}/commentsIds" Target="commentsIds.xml"/></Relationships>`;

    const parts = new Map<string, string>([
      ['word/document.xml', document('<w:p w14:paraId="AA"><w:commentRangeStart w:id="0"/><w:r><w:t>anchor</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>')],
      ['word/_rels/document.xml.rels', rels],
      ['word/comments.xml', `<w:comments xmlns:w="${W}" xmlns:w14="${W14}"><w:comment w:id="0" w:author="Ada" w:initials="A" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="0001"><w:r><w:t>Root </w:t></w:r></w:p><w:p w14:paraId="1111"><w:r><w:t>note</w:t></w:r></w:p></w:comment><w:comment w:id="1" w:author="Bob"><w:p w14:paraId="2222"><w:r><w:t>Reply</w:t></w:r></w:p></w:comment></w:comments>`],
      ['word/commentsExtended.xml', `<w15:commentsEx xmlns:w15="${W15}"><w15:commentEx w15:paraId="1111" w15:done="1"/><w15:commentEx w15:paraId="2222" w15:paraIdParent="1111" w15:done="0"/></w15:commentsEx>`],
      ['word/commentsIds.xml', `<w16cid:commentsIds xmlns:w16cid="${W16CID}"><w16cid:commentId w16cid:paraId="1111" w16cid:durableId="A1"/><w16cid:commentId w16cid:paraId="2222" w16cid:durableId="B2"/></w16cid:commentsIds>`],
    ]);

    const result = model(parts);
    const paragraph = result.block('p0');

    expect(result.comments).toMatchObject([
      { id: 'A1', text: 'Root note', done: true, anchorLoc: 'p0', anchorText: 'anchor' },
      { id: 'B2', text: 'Reply', parentId: 'A1', done: false },
    ]);

    if (paragraph?.kind !== 'p') throw new Error('Expected paragraph block');
    expect(paragraph.atoms[0]?.commentIds).toEqual(['A1']);
  });

  test('records deleted paragraph marks, textboxes, and custom properties', () => {
    const rootRels = `<Relationships xmlns="${PKGREL}"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/><Relationship Id="core" Type="${PKGREL}/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="app" Type="${R}/extended-properties" Target="docProps/app.xml"/><Relationship Id="custom" Type="${R}/custom-properties" Target="docProps/custom.xml"/></Relationships>`;

    const result = model(new Map([
      ['_rels/.rels', rootRels],
      ['docProps/core.xml', `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Model</dc:title></cp:coreProperties>`],
      ['docProps/app.xml', '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Word</Application></Properties>'],
      ['docProps/custom.xml', `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property name="MX_NAME" pid="2"><vt:lpwstr>Vehicle</vt:lpwstr></property><property name="MX_TYPE" pid="3"><vt:i4>7</vt:i4></property></Properties>`],
      ['word/document.xml', document('<w:p><w:pPr><w:rPr><w:del w:id="8" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t>outer</w:t><w:drawing><w:txbxContent><w:p><w:r><w:t>inside</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>')],
      ['customXml/item1.xml', '<item>preserved</item>'],
    ]));

    const paragraph = result.block('p0');

    if (paragraph?.kind !== 'p') throw new Error('Expected paragraph block');
    expect(paragraph.markRevision?.kind).toBe('del');
    expect(paragraph.text('accepted')).toBe('outer');
    expect(result.stories.find((story) => story.kind === 'textbox')?.blocks[0]?.loc).toBe('tb0:p0');
    expect(result.metadata.custom.get('MX_NAME')).toBe('Vehicle');
    expect(result.metadata.custom.get('MX_TYPE')).toBe('7');
    expect(result.metadata.core.get('title')).toBe('Model');
    expect(result.metadata.app.get('Application')).toBe('Word');
    expect(result.metadata.customXmlParts).toEqual(['customXml/item1.xml']);
  });

  test('hashes media parts and records referencing paragraph locators', () => {
    const types = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/media/image1.png" ContentType="image/png"/></Types>`;
    const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="${R}/image" Target="media/image1.png"/></Relationships>`;
    const bytes = new TextEncoder().encode('synthetic image bytes');

    const result = model(new Map([
      ['[Content_Types].xml', types],
      ['word/document.xml', document('<w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="img"/></w:drawing></w:r></w:p>')],
      ['word/_rels/document.xml.rels', rels],
      ['word/media/image1.png', 'synthetic image bytes'],
    ]));

    const image = result.media[0];

    expect(image?.part).toBe('word/media/image1.png');
    expect(image?.size).toBe(bytes.length);
    expect(image?.sha256).toMatch(/^[0-9a-f]{64}$/);
    expect(image?.referencedBy).toEqual(['p0']);
  });

});
