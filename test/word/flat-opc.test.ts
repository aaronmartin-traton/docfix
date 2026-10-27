import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { auditRelationshipParts, parseFlatOpc, synthesizeContentTypes } from '../../src/word/flat-opc.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import { buildDocx } from '../support/docx.ts';

const PACKAGE_NS = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const HEADER_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
const PNG_CONTENT_TYPE = 'image/png';
const RELS_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';

function flatPart(name: string, contentType: string, body: string): string {
  return `<pkg:part pkg:name="/${name}" pkg:contentType="${contentType}">${body}</pkg:part>`;
}

function xmlPart(name: string, contentType: string, xml: string): string {
  return flatPart(name, contentType, `<pkg:xmlData>${xml}</pkg:xmlData>`);
}

function flatPackage(...parts: string[]): string {
  return `<?xml version="1.0" encoding="UTF-8"?><pkg:package xmlns:pkg="${PACKAGE_NS}">${parts.join('')}</pkg:package>`;
}

function documentXml(inner: string): string {
  return `<w:document xmlns:w="${WORD_NS}" xmlns:r="${R_NS}"><w:body>${inner}</w:body></w:document>`;
}

function paragraph(text: string): string {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

describe('Flat OPC conversion', () => {
  test('converts xmlData and binaryData parts and synthesizes content types from pkg:contentType', () => {
    const binary = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]).toString('base64');

    const source = flatPackage(
      xmlPart('word/document.xml', MAIN_CONTENT_TYPE, documentXml(paragraph('Live buffer text.'))),
      xmlPart(
        'word/_rels/document.xml.rels',
        RELS_CONTENT_TYPE,
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
      ),
      flatPart('word/media/image1.png', PNG_CONTENT_TYPE, `<pkg:binaryData>${binary}</pkg:binaryData>`),
    );

    const result = parseFlatOpc(source);

    expect(result.xmlParts).toBe(2);
    expect(result.binaryParts).toBe(1);
    expect(result.parts.map((part) => part.name)).toEqual([
      'word/document.xml',
      'word/_rels/document.xml.rels',
      'word/media/image1.png',
    ]);
    expect(new TextDecoder().decode(result.parts[0]?.bytes)).toContain('Live buffer text.');
    expect(Array.from(result.parts[2]?.bytes ?? [])).toEqual([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    expect(result.missingRelationshipParts).toEqual([]);

    expect(result.contentTypesXml).toContain(`<Default Extension="rels" ContentType="${RELS_CONTENT_TYPE}"/>`);
    expect(result.contentTypesXml).toContain('<Override PartName="/word/document.xml"');
    expect(result.contentTypesXml).toContain('<Override PartName="/word/media/image1.png" ContentType="image/png"/>');
    expect(result.contentTypesXml).not.toContain('PartName="/word/_rels/document.xml.rels"');
  });

  test('reports relationship parts that a part references but the package lacks', () => {
    const source = flatPackage(
      xmlPart('word/document.xml', MAIN_CONTENT_TYPE, documentXml(paragraph('Header reference.'))),
      xmlPart('word/header1.xml', HEADER_CONTENT_TYPE, documentXml('<w:p><w:r><w:drawing r:embed="rId1"/></w:r></w:p>')),
    );

    const result = parseFlatOpc(source);

    expect(result.missingRelationshipParts).toEqual(['word/_rels/header1.xml.rels']);
  });

  test('audits a DOCX package itself for missing relationship parts', () => {
    const parts = new Map<string, string>([
      ['word/document.xml', documentXml(paragraph('Body.'))],
      ['word/header1.xml', `<w:hdr xmlns:w="${WORD_NS}" xmlns:r="${R_NS}"><w:p><w:hyperlink r:id="rId9"/></w:p></w:hdr>`],
      ['word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'],
    ]);

    const pkg = DocxPackage.open(buildDocx(parts));

    const missing = auditRelationshipParts(pkg.partNames.map((name) => ({
      name,
      contentType: pkg.contentType(name),
      bytes: pkg.bytes(name),
    })));

    expect(missing).toEqual(['word/_rels/header1.xml.rels']);
  });

  test('rejects a document that is not a pkg:package and parts without payloads', () => {
    expect(() => parseFlatOpc(`<pkg:notpackage xmlns:pkg="${PACKAGE_NS}"/>`)).toThrow(DocxError);
    expect(() => parseFlatOpc('<root/>')).toThrow('pkg:package');
    expect(() => parseFlatOpc(flatPackage(flatPart('word/document.xml', MAIN_CONTENT_TYPE, '')))).toThrow('pkg:xmlData');
  });

  test('synthesizes content types without overrides for parts a default already covers', () => {
    const xml = synthesizeContentTypes([
      { name: 'word/document.xml', contentType: MAIN_CONTENT_TYPE, bytes: new Uint8Array() },
      { name: 'customXml/item1.xml', contentType: 'application/xml', bytes: new Uint8Array() },
    ]);

    expect(xml).toContain('<Override PartName="/word/document.xml"');
    expect(xml).not.toContain('PartName="/customXml/item1.xml"');
  });
});
