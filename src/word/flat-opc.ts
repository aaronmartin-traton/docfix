import { DocxError } from '../errors.ts';
import { relationshipPart } from '../pkg/package.ts';
import { NS, escapeAttr, parseXml, type XmlElement } from '../xml/index.ts';

const FLAT_PACKAGE_NS = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const CONTENT_TYPES_PART = '[Content_Types].xml';
const RELATIONSHIPS_CONTENT_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
const XML_CONTENT_TYPE = 'application/xml';
const encoder = new TextEncoder();

/** One OPC part with the content type Flat OPC declared for it. */
export interface PartBlob {
  readonly name: string;
  readonly contentType: string | undefined;
  readonly bytes: Uint8Array;
}

export interface FlatOpcPackage {
  /** Parts in document order; `[Content_Types].xml` is never included and is synthesized. */
  readonly parts: readonly PartBlob[];
  readonly contentTypesXml: string;
  readonly xmlParts: number;
  readonly binaryParts: number;
  readonly missingRelationshipParts: readonly string[];
}

function elementChildren(element: XmlElement): XmlElement[] {
  const result: XmlElement[] = [];

  for (const child of element.children) {
    if (child.kind === 'element') result.push(child);
  }

  return result;
}

function requiredAttribute(element: XmlElement, local: string, part: string): string {
  const value = element.attr(FLAT_PACKAGE_NS, local) ?? element.attr('', local);

  if (value === undefined || value.trim().length === 0) {
    throw new DocxError('XML_SYNTAX', `Flat OPC part ${part} has no pkg:${local}.`);
  }

  return value.trim();
}

function relationshipAttribute(local: string): boolean {
  return local === 'id' || local === 'embed' || local === 'link';
}

function referencesRelationships(root: XmlElement): boolean {
  const pending: XmlElement[] = [root];

  while (pending.length > 0) {
    const current = pending.pop();

    if (current === undefined) continue;

    for (const attribute of current.attrs) {
      if (attribute.ns === NS.r && relationshipAttribute(attribute.local)) return true;
    }

    for (const child of current.children) {
      if (child.kind === 'element') pending.push(child);
    }
  }

  return false;
}

function isXmlPart(part: PartBlob): boolean {
  if (/\.(?:xml|rels|vml)$/iu.test(part.name)) return true;
  const contentType = (part.contentType ?? '').toLowerCase();

  return contentType.endsWith('+xml') || contentType.endsWith('/xml');
}

/**
 * Reports relationship parts that a part's `r:id`/`r:embed`/`r:link` attributes require but
 * the package does not contain. Word's `WordOpenXML` snapshot omits some of them.
 */
export function auditRelationshipParts(parts: readonly PartBlob[]): readonly string[] {
  const present = new Set(parts.map((part) => part.name.toLowerCase()));
  const missing = new Set<string>();

  for (const part of parts) {
    if (!isXmlPart(part)) continue;

    let document;

    try {
      document = parseXml(part.bytes);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);

      throw new DocxError('XML_SYNTAX', `Flat OPC part ${part.name} does not parse: ${message}`);
    }

    if (!referencesRelationships(document.root)) continue;
    const relationships = relationshipPart(part.name);

    if (!present.has(relationships.toLowerCase())) missing.add(relationships);
  }

  return Array.from(missing).sort();
}

/** Builds `[Content_Types].xml` from the per-part content types Flat OPC declares. */
export function synthesizeContentTypes(parts: readonly PartBlob[]): string {
  const overrides: string[] = [];

  for (const part of parts) {
    const contentType = part.contentType ?? XML_CONTENT_TYPE;
    const separator = part.name.lastIndexOf('.');
    const extension = separator < 0 ? '' : part.name.slice(separator + 1).toLowerCase();

    const fallback = extension === 'rels'
      ? RELATIONSHIPS_CONTENT_TYPE
      : extension === 'xml'
        ? XML_CONTENT_TYPE
        : undefined;

    if (fallback !== undefined && fallback === contentType.toLowerCase()) continue;

    overrides.push(`<Override PartName="/${escapeAttr(part.name)}" ContentType="${escapeAttr(contentType)}"/>`);
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${CONTENT_TYPES_NS}"><Default Extension="rels" ContentType="${RELATIONSHIPS_CONTENT_TYPE}"/><Default Extension="xml" ContentType="${XML_CONTENT_TYPE}"/>${overrides.join('')}</Types>`;
}

/** Converts a Flat OPC (`pkg:package`) document into package parts. Pure: no I/O. */
export function parseFlatOpc(source: string): FlatOpcPackage {
  const document = parseXml(encoder.encode(source));
  const root = document.root;

  if (root.local !== 'package' || root.ns !== FLAT_PACKAGE_NS) {
    throw new DocxError('XML_SYNTAX', 'Flat OPC document root must be pkg:package.');
  }

  const parts: PartBlob[] = [];
  let xmlParts = 0;
  let binaryParts = 0;

  for (const element of elementChildren(root)) {
    if (element.local !== 'part' || element.ns !== FLAT_PACKAGE_NS) {
      throw new DocxError('XML_SYNTAX', `Flat OPC package contains an unsupported element: ${element.name}.`);
    }

    const declaredName = requiredAttribute(element, 'name', `#${parts.length}`);
    const name = declaredName.startsWith('/') ? declaredName.slice(1) : declaredName;

    if (name === CONTENT_TYPES_PART) continue;
    const contentType = requiredAttribute(element, 'contentType', name);
    let xmlData: XmlElement | undefined;
    let binaryData: XmlElement | undefined;

    for (const child of elementChildren(element)) {
      if (child.ns !== FLAT_PACKAGE_NS) continue;

      if (child.local === 'xmlData') xmlData = child;
      else if (child.local === 'binaryData') binaryData = child;
    }

    if (xmlData !== undefined && binaryData !== undefined) {
      throw new DocxError('XML_SYNTAX', `Flat OPC part ${name} has both pkg:xmlData and pkg:binaryData.`);
    }

    if (binaryData !== undefined) {
      const text = document.text(binaryData.openEnd, binaryData.closeStart);

      if (text.trim().length === 0) throw new DocxError('XML_SYNTAX', `Flat OPC part ${name} has an empty pkg:binaryData element.`);
      parts.push({ name, contentType, bytes: new Uint8Array(Buffer.from(text.replaceAll(/\s/gu, ''), 'base64')) });
      binaryParts += 1;
      continue;
    }

    if (xmlData === undefined) {
      throw new DocxError('XML_SYNTAX', `Flat OPC part ${name} has neither pkg:xmlData nor pkg:binaryData.`);
    }

    if (xmlData.closeStart <= xmlData.openEnd) {
      throw new DocxError('XML_SYNTAX', `Flat OPC part ${name} has an empty pkg:xmlData element.`);
    }

    parts.push({ name, contentType, bytes: encoder.encode(document.text(xmlData.openEnd, xmlData.closeStart)) });
    xmlParts += 1;
  }

  return {
    parts,
    contentTypesXml: synthesizeContentTypes(parts),
    xmlParts,
    binaryParts,
    missingRelationshipParts: auditRelationshipParts(parts),
  };
}
