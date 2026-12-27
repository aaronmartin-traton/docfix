import { ZipArchive, writeZip } from '../../src/pkg/zip';

const EMPTY_ZIP = new Uint8Array([
  0x50, 0x4b, 0x05, 0x06,
  0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
]);

const encoder = new TextEncoder();
const CONTENT_TYPES = '[Content_Types].xml';
const PACKAGE_RELS = '_rels/.rels';
const MAIN_PART = 'word/document.xml';
const MAIN_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const XML_CONTENT_TYPE = 'application/xml';
const RELS_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
const OFFICE_DOCUMENT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

function hasPart(parts: ReadonlyMap<string, string>, name: string): boolean {
  const normalized = name.toLowerCase();

  for (const part of parts.keys()) {
    if (part.toLowerCase() === normalized) return true;
  }

  return false;
}

function generatedContentTypes(parts: ReadonlyMap<string, string>): string {
  const overrides: string[] = [];

  for (const part of parts.keys()) {
    if (part.toLowerCase() === CONTENT_TYPES.toLowerCase()) continue;

    const contentType = part.toLowerCase() === MAIN_PART.toLowerCase()
      ? MAIN_CONTENT_TYPE
      : part.toLowerCase().endsWith('.rels')
        ? RELS_CONTENT_TYPE
        : XML_CONTENT_TYPE;

    const partName = part.split('/').map((segment) => encodeURIComponent(segment)).join('/');

    overrides.push(`<Override PartName="/${partName}" ContentType="${contentType}"/>`);
  }

  if (!hasPart(parts, MAIN_PART)) {
    overrides.push(`<Override PartName="/${MAIN_PART}" ContentType="${MAIN_CONTENT_TYPE}"/>`);
  }

  return `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="${XML_CONTENT_TYPE}"/><Default Extension="rels" ContentType="${RELS_CONTENT_TYPE}"/>${overrides.join('')}</Types>`;
}

function generatedPackageRels(): string {
  return `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE_DOCUMENT_REL}" Target="${MAIN_PART}"/></Relationships>`;
}

export function buildDocx(parts: ReadonlyMap<string, string>): Uint8Array {
  const entries = new Map<string, Uint8Array>();

  for (const [name, text] of parts) entries.set(name, encoder.encode(text));

  if (!hasPart(parts, MAIN_PART)) {
    entries.set(MAIN_PART, encoder.encode('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>'));
  }

  if (!hasPart(parts, CONTENT_TYPES)) entries.set(CONTENT_TYPES, encoder.encode(generatedContentTypes(parts)));

  if (!hasPart(parts, PACKAGE_RELS)) entries.set(PACKAGE_RELS, encoder.encode(generatedPackageRels()));

  return writeZip(ZipArchive.read(EMPTY_ZIP), entries);
}
