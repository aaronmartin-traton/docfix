import { DocxError } from '../errors';
import { NS, type XmlDocument, type XmlElement } from '../xml';

const STRICT_PACKAGE_REL_NS = 'http://purl.oclc.org/ooxml/package/relationships';

export interface Relationship {
  readonly source: string;
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
  readonly part: string | undefined;
}

export interface ContentTypes {
  readonly overrides: ReadonlyMap<string, string>;
  readonly defaults: ReadonlyMap<string, string>;
}

function childElements(element: XmlElement): XmlElement[] {
  const children: XmlElement[] = [];

  for (const child of element.children) {
    if (child.kind === 'element') children.push(child);
  }

  return children;
}

function requiredAttribute(element: XmlElement, name: string): string {
  const value = element.attr('', name);

  if (value === undefined || value.length === 0) {
    throw new DocxError('CORRUPT_ZIP', `Malformed OPC XML: missing ${name} attribute.`);
  }

  return value;
}

function normalizePartName(name: string): string {
  return name.startsWith('/') ? name.slice(1) : name;
}

function decodePackPath(path: string): string {
  try {
    return decodeURIComponent(path);
  } catch {
    throw new DocxError('CORRUPT_ZIP', `Malformed percent escape in OPC part target: ${path}`);
  }
}

export function parseContentTypes(document: XmlDocument): ContentTypes {
  const root = document.root;

  if (root.local !== 'Types' || root.ns !== NS.ct) {
    throw new DocxError('CORRUPT_ZIP', 'Malformed [Content_Types].xml root element.');
  }

  const overrides = new Map<string, string>();
  const defaults = new Map<string, string>();

  for (const child of childElements(root)) {
    if (child.ns !== NS.ct) continue;

    if (child.local === 'Override') {
      const part = decodePackPath(normalizePartName(requiredAttribute(child, 'PartName'))).toLowerCase();
      const contentType = requiredAttribute(child, 'ContentType');
      overrides.set(part, contentType);
    } else if (child.local === 'Default') {
      const extension = requiredAttribute(child, 'Extension').toLowerCase();
      const contentType = requiredAttribute(child, 'ContentType');
      defaults.set(extension, contentType);
    }
  }

  return { overrides, defaults };
}

export function parseRelationships(
  document: XmlDocument,
  source: string,
  resolvePart: (target: string, source: string) => string,
): readonly Relationship[] {
  const root = document.root;

  if (root.local !== 'Relationships' || (root.ns !== NS.pkgRel && root.ns !== STRICT_PACKAGE_REL_NS)) {
    throw new DocxError('CORRUPT_ZIP', 'Malformed relationship part root element.');
  }

  const relationships: Relationship[] = [];

  for (const child of childElements(root)) {
    if (child.local !== 'Relationship' || child.ns !== root.ns) continue;

    const id = requiredAttribute(child, 'Id');
    const type = requiredAttribute(child, 'Type');
    const target = requiredAttribute(child, 'Target');
    const external = child.attr('', 'TargetMode')?.toLowerCase() === 'external';

    relationships.push({
      source,
      id,
      type,
      target,
      external,
      part: external ? undefined : resolvePart(target, source),
    });
  }

  return relationships;
}

export function resolveTarget(target: string, source: string): string {
  const separator = target.search(/[?#]/u);
  const targetPath = separator < 0 ? target : target.slice(0, separator);
  const decodedPath = decodePackPath(targetPath);
  const absolute = decodedPath.startsWith('/');
  const segments = absolute || source.length === 0 ? [] : source.split('/').slice(0, -1);

  for (const segment of decodedPath.split('/')) {
    if (segment.length === 0 || segment === '.') continue;

    if (segment === '..') {
      if (segments.length === 0) {
        throw new DocxError('CORRUPT_ZIP', `OPC relationship target escapes the package root: ${target}`);
      }

      segments.pop();
      continue;
    }

    segments.push(segment);
  }

  if (segments.length === 0) {
    throw new DocxError('CORRUPT_ZIP', `OPC relationship target does not identify a part: ${target}`);
  }

  return segments.join('/');
}
