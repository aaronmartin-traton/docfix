import { DocxError } from '../errors';
import { parseXml, type XmlDocument } from '../xml';
import {
  parseContentTypes,
  parseRelationships,
  resolveTarget,
  type ContentTypes,
  type Relationship,
} from './opc';
import { ZipArchive, type ZipEntry } from './zip';

interface PackageParts {
  readonly byName: ReadonlyMap<string, ZipEntry>;
  readonly names: readonly string[];
}

function indexEntries(entries: readonly ZipEntry[]): PackageParts {
  const byName = new Map<string, ZipEntry>();
  const names: string[] = [];

  for (const entry of entries) {
    names.push(entry.name);
    const normalized = entry.name.toLowerCase();

    if (!byName.has(normalized)) byName.set(normalized, entry);
  }

  return { byName, names };
}

function normalizePart(part: string): string {
  return part.startsWith('/') ? part.slice(1) : part;
}

/** `word/document.xml` → `word/_rels/document.xml.rels`; the package root maps to `_rels/.rels`. */
export function relationshipPart(source: string): string {
  if (source.length === 0) return '_rels/.rels';

  const separator = source.lastIndexOf('/');
  const directory = separator < 0 ? '' : source.slice(0, separator + 1);
  const name = separator < 0 ? source : source.slice(separator + 1);

  return `${directory}_rels/${name}.rels`;
}

export class DocxPackage {
  readonly zip: ZipArchive;
  readonly mainPart: string;
  readonly partNames: readonly string[];

  private readonly parts: PackageParts;
  private readonly contentTypes: ContentTypes;
  private readonly byteCache = new Map<string, Uint8Array>();
  private readonly xmlCache = new Map<string, XmlDocument>();
  private readonly relsCache = new Map<string, readonly Relationship[]>();
  private readonly shaCache = new Map<string, string>();

  private constructor(zip: ZipArchive, parts: PackageParts, contentTypes: ContentTypes, mainPart: string, rootRels: readonly Relationship[]) {
    this.zip = zip;
    this.parts = parts;
    this.contentTypes = contentTypes;
    this.mainPart = mainPart;
    this.relsCache.set('', rootRels);
    this.partNames = parts.names;
  }

  static open(bytes: Uint8Array): DocxPackage {
    const zip = ZipArchive.read(bytes);
    const parts = indexEntries(zip.entries);
    const contentTypesEntry = parts.byName.get('[content_types].xml');

    if (contentTypesEntry === undefined) {
      throw new DocxError('CORRUPT_ZIP', 'DOCX package is missing [Content_Types].xml.');
    }

    const contentTypesBytes = zip.data(contentTypesEntry.name);
    const contentTypesXml = parseXml(contentTypesBytes);
    const contentTypes = parseContentTypes(contentTypesXml);
    const packageRelsEntry = parts.byName.get('_rels/.rels');

    if (packageRelsEntry === undefined) {
      throw new DocxError('CORRUPT_ZIP', 'DOCX package is missing its package relationships.');
    }

    const packageRelsBytes = zip.data(packageRelsEntry.name);
    const packageRelsXml = parseXml(packageRelsBytes);
    const rootRels = parseRelationships(packageRelsXml, '', resolveTarget);
    let mainPart: string | undefined;

    for (const relationship of rootRels) {
      if (!relationship.external && relationship.type.endsWith('/officeDocument') && relationship.part !== undefined) {
        mainPart = parts.byName.get(relationship.part.toLowerCase())?.name;

        if (mainPart !== undefined) break;
      }
    }

    if (mainPart === undefined) {
      throw new DocxError('CORRUPT_ZIP', 'DOCX package has no valid officeDocument relationship or main part.');
    }

    const packageFile = new DocxPackage(zip, parts, contentTypes, mainPart, rootRels);
    packageFile.byteCache.set(contentTypesEntry.name.toLowerCase(), contentTypesBytes);
    packageFile.byteCache.set(packageRelsEntry.name.toLowerCase(), packageRelsBytes);
    packageFile.xmlCache.set(contentTypesEntry.name.toLowerCase(), contentTypesXml);
    packageFile.xmlCache.set(packageRelsEntry.name.toLowerCase(), packageRelsXml);

    if (packageFile.contentType(mainPart) === undefined) {
      throw new DocxError('CORRUPT_ZIP', `DOCX main part has no content type: ${mainPart}`);
    }

    return packageFile;
  }

  has(part: string): boolean {
    return this.parts.byName.has(normalizePart(part).toLowerCase());
  }

  bytes(part: string): Uint8Array {
    const normalized = normalizePart(part).toLowerCase();
    const cached = this.byteCache.get(normalized);

    if (cached !== undefined) return cached;

    const entry = this.parts.byName.get(normalized);

    if (entry === undefined) {
      throw new DocxError('CORRUPT_ZIP', `DOCX part not found: ${part}`);
    }

    const data = this.zip.data(entry.name);
    this.byteCache.set(normalized, data);

    return data;
  }

  xml(part: string): XmlDocument {
    const normalized = normalizePart(part).toLowerCase();
    const cached = this.xmlCache.get(normalized);

    if (cached !== undefined) return cached;

    const document = parseXml(this.bytes(part));
    this.xmlCache.set(normalized, document);

    return document;
  }

  contentType(part: string): string | undefined {
    const normalized = normalizePart(part).toLowerCase();
    const override = this.contentTypes.overrides.get(normalized);

    if (override !== undefined) return override;

    const separator = normalized.lastIndexOf('/');
    const name = separator < 0 ? normalized : normalized.slice(separator + 1);
    const extensionSeparator = name.lastIndexOf('.');

    if (extensionSeparator < 0 || extensionSeparator === name.length - 1) return undefined;

    return this.contentTypes.defaults.get(name.slice(extensionSeparator + 1));
  }

  rels(source: string): readonly Relationship[] {
    const normalizedSource = normalizePart(source);
    const sourceName = this.parts.byName.get(normalizedSource.toLowerCase())?.name ?? normalizedSource;
    const cacheKey = sourceName.toLowerCase();
    const cached = this.relsCache.get(cacheKey);

    if (cached !== undefined) return cached;

    const relsName = relationshipPart(sourceName);
    const relsEntry = this.parts.byName.get(relsName.toLowerCase());

    if (relsEntry === undefined) {
      const missing: readonly Relationship[] = [];
      this.relsCache.set(cacheKey, missing);

      return missing;
    }

    const relationships = parseRelationships(
      this.xml(relsEntry.name),
      sourceName,
      (target, owner) => {
        const resolved = resolveTarget(target, owner);

        return this.parts.byName.get(resolved.toLowerCase())?.name ?? resolved;
      },
    );

    this.relsCache.set(cacheKey, relationships);

    return relationships;
  }

  relsOfType(source: string, typeSuffix: string): readonly Relationship[] {
    const relationships = this.rels(source);
    const matches: Relationship[] = [];

    for (const relationship of relationships) {
      if (relationship.type.endsWith(typeSuffix)) matches.push(relationship);
    }

    return matches;
  }

  sha256(part: string): string {
    const normalized = normalizePart(part).toLowerCase();
    const cached = this.shaCache.get(normalized);

    if (cached !== undefined) return cached;

    const digest = new Bun.CryptoHasher('sha256').update(this.bytes(part)).digest('hex');
    this.shaCache.set(normalized, digest);

    return digest;
  }
}
