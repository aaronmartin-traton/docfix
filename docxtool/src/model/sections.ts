import type { DocxPackage } from '../pkg/package.ts';
import type { Relationship } from '../pkg/opc.ts';
import type { MarginSide, Section } from './types.ts';
import { attr, child, elements, isWordElement } from './xml-util.ts';
import { NS, type XmlElement } from '../xml/index.ts';

function relationshipMap(pkg: DocxPackage, part: string): Map<string, Relationship> {
  const result = new Map<string, Relationship>();

  for (const relationship of pkg.rels(part)) result.set(relationship.id, relationship);

  return result;
}

function dimension(parent: XmlElement | undefined, name: string): number | undefined {
  if (parent === undefined) return undefined;
  const value = attr(parent, name);

  if (value === undefined) return undefined;
  const parsed = Number(value);

  return Number.isFinite(parsed) ? parsed : undefined;
}

function references(element: XmlElement, local: 'headerReference' | 'footerReference', relationships: ReadonlyMap<string, Relationship>): Map<string, string> {
  const result = new Map<string, string>();

  for (const reference of elements(element)) {
    if (!isWordElement(reference) || reference.local !== local) continue;
    const id = attr(reference, 'id', NS.r);
    const type = attr(reference, 'type') ?? 'default';
    const part = id === undefined ? undefined : relationships.get(id)?.part;

    if (part !== undefined) result.set(type, part);
  }

  return result;
}

function makeSection(element: XmlElement, index: number, relationships: ReadonlyMap<string, Relationship>): Section {
  const size = child(element, 'pgSz');
  const marginElement = child(element, 'pgMar');

  const margins: Record<MarginSide, number | undefined> = {
    top: dimension(marginElement, 'top'),
    bottom: dimension(marginElement, 'bottom'),
    left: dimension(marginElement, 'left'),
    right: dimension(marginElement, 'right'),
    header: dimension(marginElement, 'header'),
    footer: dimension(marginElement, 'footer'),
  };

  return {
    index,
    pageWidth: dimension(size, 'w'),
    pageHeight: dimension(size, 'h'),
    orient: size === undefined ? undefined : attr(size, 'orient'),
    margins,
    headers: references(element, 'headerReference', relationships),
    footers: references(element, 'footerReference', relationships),
  };
}

export function loadSections(pkg: DocxPackage, mainPart: string, sectionElements: readonly XmlElement[]): Section[] {
  const relationships = relationshipMap(pkg, mainPart);
  const result: Section[] = [];

  for (let index = 0; index < sectionElements.length; index += 1) {
    const element = sectionElements[index];

    if (element !== undefined) result.push(makeSection(element, index, relationships));
  }

  return result;
}
