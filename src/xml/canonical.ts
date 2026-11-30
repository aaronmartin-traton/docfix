import { parseXml } from './parse.ts';
import type { XmlElement } from './types.ts';

/** Attributes Word renumbers or regenerates on every save without any content meaning. */
function isVolatileAttribute(name: string, local: string): boolean {
  return name === 'xmlns'
    || name.startsWith('xmlns:')
    || local === 'Ignorable'
    || local === 'paraId'
    || local === 'textId'
    || local.startsWith('rsid');
}

function canonicalElement(element: XmlElement): string {
  const attrs = element.attrs
    .filter((attr) => !isVolatileAttribute(attr.name, attr.local))
    .map((attr) => `${attr.ns}|${attr.local}=${attr.value}`)
    .sort()
    .join(' ');

  let children = '';

  for (const child of element.children) {
    if (child.kind === 'element') children += canonicalElement(child);
    else if (child.value.trim().length > 0) children += child.value;
  }

  return `<${element.ns}|${element.local} ${attrs}>${children}</>`;
}

/**
 * A serialization-independent form of an XML part: namespace prefixes and declarations, attribute
 * order, indentation between elements, and Word's rsid/paraId bookkeeping do not affect it.
 * Returns undefined when the bytes are not well-formed XML.
 */
export function canonicalXml(bytes: Uint8Array): string | undefined {
  try {
    return canonicalElement(parseXml(bytes).root);
  } catch {
    return undefined;
  }
}
