import type { DocxPackage } from '../pkg/package.ts';
import type { Metadata } from './types.ts';
import { NS, type XmlElement } from '../xml/index.ts';
import { attr, elements, textContent } from './xml-util.ts';

const DC_NS = 'http://purl.org/dc/elements/1.1/';
const DCTERMS_NS = 'http://purl.org/dc/terms/';
const APP_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const CORE_NAMESPACES: ReadonlySet<string> = new Set([NS.cp, DC_NS, DCTERMS_NS]);
const APP_NAMESPACES: ReadonlySet<string> = new Set([APP_NS]);

function relationPart(pkg: DocxPackage, suffix: string): string | undefined {
  return pkg.relsOfType('', suffix)[0]?.part;
}

function values(pkg: DocxPackage, part: string | undefined, namespaces: ReadonlySet<string>): Map<string, string> {
  const result = new Map<string, string>();

  if (part === undefined) return result;

  for (const element of elements(pkg.xml(part).root)) {
    if (namespaces.has(element.ns)) result.set(element.local, textContent(element));
  }

  return result;
}

function customValues(pkg: DocxPackage, part: string | undefined): Map<string, string> {
  const result = new Map<string, string>();

  if (part === undefined) return result;

  const pending: XmlElement[] = [pkg.xml(part).root];

  while (pending.length > 0) {
    const current = pending.pop();

    if (current === undefined) continue;

    if (current.ns === NS.customProps && current.local === 'property') {
      const name = attr(current, 'name', '');
      const value = firstPropertyValue(current);

      if (name !== undefined && value !== undefined) result.set(name, value);
      continue;
    }

    for (let index = current.children.length - 1; index >= 0; index -= 1) {
      const nested = current.children[index];

      if (nested !== undefined && nested.kind === 'element') pending.push(nested);
    }
  }

  return result;
}

function firstPropertyValue(element: XmlElement): string | undefined {
  for (const node of element.children) {
    if (node.kind === 'element' && node.ns === NS.vt) return textContent(node);
  }

  return undefined;
}

export function loadMetadata(pkg: DocxPackage): Metadata {
  const core = values(pkg, relationPart(pkg, '/metadata/core-properties'), CORE_NAMESPACES);
  const app = values(pkg, relationPart(pkg, '/extended-properties'), APP_NAMESPACES);
  const custom = customValues(pkg, relationPart(pkg, '/custom-properties'));
  const customXmlParts: string[] = [];

  for (const part of pkg.partNames) {
    if (/^customxml\/item[^/]*\.xml$/i.test(part)) customXmlParts.push(part);
  }

  return { core, app, custom, customXmlParts };
}
