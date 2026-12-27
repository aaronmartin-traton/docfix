import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors';
import { DocxPackage } from '../../src/pkg/package';
import { ZipArchive, writeZip } from '../../src/pkg/zip';
import { buildDocx } from '../support/docx';

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function expectDocxError(action: () => void, code: DocxError['code']): void {
  try {
    action();
    throw new Error(`Expected DocxError(${code}).`);
  } catch (error) {
    if (!(error instanceof DocxError)) throw error;
    expect(error.code).toBe(code);
  }
}

function relationship(id: string, type: string, target: string, targetMode = ''): string {
  const mode = targetMode.length === 0 ? '' : ` TargetMode="${targetMode}"`;

  return `<Relationship Id="${id}" Type="${type}" Target="${target}"${mode}/>`;
}

function packageRels(body: string, namespace = REL_NS): string {
  return `<Relationships xmlns="${namespace}">${body}</Relationships>`;
}

const docRels = (body: string): string => packageRels(body);

function fixture(parts: ReadonlyMap<string, string>): DocxPackage {
  return DocxPackage.open(buildDocx(parts));
}

describe('DOCX package', () => {
  test('resolves the transitional officeDocument relationship', () => {
    const pkg = fixture(new Map([['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>']]));

    expect(pkg.mainPart).toBe('word/document.xml');
    expect(pkg.contentType(pkg.mainPart)).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml');
  });

  test('resolves the strict officeDocument relationship', () => {
    const strictType = 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument';
    const strictRels = packageRels(relationship('rId1', strictType, '/word/document.xml'), 'http://purl.oclc.org/ooxml/package/relationships');

    const pkg = fixture(new Map([
      ['_rels/.rels', strictRels],
      ['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>'],
    ]));

    expect(pkg.mainPart).toBe('word/document.xml');
  });

  test('resolves relative parent paths and percent-encoded targets', () => {
    const relationships = docRels([
      relationship('rId1', `${DOC_REL_NS}/image`, '../media/brake%20diagram.png'),
      relationship('rId2', `${DOC_REL_NS}/image`, '/media/absolute.png'),
    ].join(''));

    const pkg = fixture(new Map([
      ['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>'],
      ['word/_rels/document.xml.rels', relationships],
      ['media/brake diagram.png', 'image'],
      ['media/absolute.png', 'absolute'],
    ]));

    const rels = pkg.rels('word/document.xml');

    expect(rels[0]?.part).toBe('media/brake diagram.png');
    expect(rels[1]?.part).toBe('media/absolute.png');
    expect(pkg.relsOfType('word/document.xml', '/image')).toHaveLength(2);
  });

  test('preserves external hyperlink targets without a part name', () => {
    const target = 'https://example.invalid/a?b=c';

    const pkg = fixture(new Map([
      ['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>'],
      ['word/_rels/document.xml.rels', docRels(relationship('rIdLink', `${DOC_REL_NS}/hyperlink`, target, 'External'))],
    ]));

    const rel = pkg.rels('word/document.xml')[0];

    expect(rel?.external).toBe(true);
    expect(rel?.target).toBe(target);
    expect(rel?.part).toBeUndefined();
  });

  test('returns no relationships for absent relationship parts', () => {
    const pkg = fixture(new Map([['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>']]));

    expect(pkg.rels('word/document.xml')).toBe(pkg.rels('word/document.xml'));
    expect(pkg.rels('word/document.xml')).toEqual([]);
  });

  test('looks up parts case-insensitively and caches bytes and XML', () => {
    const pkg = fixture(new Map([['WORD/DOCUMENT.XML', '<w:document xmlns:w="urn:w"><w:body/></w:document>']]));
    const bytes = pkg.bytes('word/document.xml');

    expect(pkg.mainPart).toBe('WORD/DOCUMENT.XML');
    expect(pkg.has('Word/Document.Xml')).toBe(true);
    expect(pkg.bytes('word/DOCUMENT.xml')).toBe(bytes);
    expect(pkg.xml('word/document.xml')).toBe(pkg.xml('WORD/DOCUMENT.XML'));
  });

  test('gives content type overrides precedence over case-insensitive defaults', () => {
    const customContentType = 'application/vnd.example.word-main+xml';
    const contentTypes = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="XML" ContentType="application/example-default"/><Override PartName="/WORD/DOCUMENT.XML" ContentType="${customContentType}"/></Types>`;

    const pkg = fixture(new Map([
      ['[Content_Types].xml', contentTypes],
      ['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>'],
      ['word/custom.XML', '<data/>'],
    ]));

    expect(pkg.contentType('word/document.xml')).toBe(customContentType);
    expect(pkg.contentType('WORD/CUSTOM.xml')).toBe('application/example-default');
  });

  test('rejects packages with no officeDocument relationship', () => {
    const bytes = buildDocx(new Map([
      ['_rels/.rels', packageRels('')],
      ['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>'],
    ]));

    expectDocxError(() => DocxPackage.open(bytes), 'CORRUPT_ZIP');
  });

  test('rejects officeDocument relationships to absent main parts', () => {
    const rootRels = packageRels(relationship('rId1', `${DOC_REL_NS}/officeDocument`, 'word/missing.xml'));
    const bytes = buildDocx(new Map([['_rels/.rels', rootRels]]));

    expectDocxError(() => DocxPackage.open(bytes), 'CORRUPT_ZIP');
  });

  test('rejects packages without content types', () => {
    const archive = ZipArchive.read(buildDocx(new Map()));
    const bytes = writeZip(archive, new Map([['[Content_Types].xml', null]]));

    expectDocxError(() => DocxPackage.open(bytes), 'CORRUPT_ZIP');
  });

  test('lets XML syntax errors bubble from OPC parts', () => {
    const bytes = buildDocx(new Map([
      ['[Content_Types].xml', '<Types>'],
      ['word/document.xml', '<w:document xmlns:w="urn:w"><w:body/></w:document>'],
    ]));

    expectDocxError(() => DocxPackage.open(bytes), 'XML_SYNTAX');
  });

  test('computes SHA-256 over decompressed part bytes', () => {
    const pkg = fixture(new Map([['word/document.xml', 'abc']]));

    expect(pkg.sha256('WORD/DOCUMENT.XML')).toBe('ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad');
  });
});
