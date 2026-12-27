import { NS } from './namespaces.ts';
import { parseXml } from './parse.ts';
import type { XmlAttr, XmlElement } from './types.ts';

function ignoredAttribute(attr: XmlAttr): boolean {
  return attr.name === 'xmlns'
    || attr.name.startsWith('xmlns:')
    || (attr.ns === NS.w && attr.local.startsWith('rsid'))
    || (attr.ns === NS.w14 && (attr.local === 'paraId' || attr.local === 'textId'));
}

function canonicalElement(element: XmlElement, tokens: string[], preserveSpace: boolean): void {
  const attrs = element.attrs
    .filter((attr) => !ignoredAttribute(attr))
    .map((attr) => JSON.stringify([attr.ns, attr.local, attr.value]))
    .sort();

  const space = element.attr('http://www.w3.org/XML/1998/namespace', 'space');
  const preserve = space === 'preserve' || (space !== 'default' && preserveSpace);

  tokens.push(JSON.stringify([element.ns, element.local, attrs]));

  for (const child of element.children) {
    if (child.kind === 'element') canonicalElement(child, tokens, preserve);
    else if (preserve || element.ns !== NS.w || !/^[\t\n\r ]*$/u.test(child.value)
      || element.local === 't' || element.local === 'delText' || element.local === 'instrText' || element.local === 'delInstrText') {
      tokens.push(JSON.stringify(child.value));
    }
  }

  tokens.push(']');
}

/**
 * Compares expanded names, attributes and text without encoding collisions. Ignores ordinary
 * Word markup indentation and namespaced revision IDs, not arbitrary custom XML whitespace.
 * Returns undefined when the bytes are not well-formed XML.
 */
export function canonicalXml(bytes: Uint8Array): string | undefined {
  try {
    const tokens: string[] = [];

    canonicalElement(parseXml(bytes).root, tokens, false);

    return tokens.join('');
  } catch {
    return undefined;
  }
}
