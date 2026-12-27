import { NS, type XmlElement, type XmlNode } from '../xml/index.ts';

const STRICT_W = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const STRICT_R = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

export function isWordElement(element: XmlElement): boolean {
  return element.ns === NS.w || element.ns === STRICT_W;
}

export function isRelationshipNamespace(namespace: string): boolean {
  return namespace === NS.r || namespace === STRICT_R;
}

export function* elements(element: XmlElement): Generator<XmlElement> {
  for (const node of element.children) {
    if (node.kind === 'element') yield node;
  }
}

export function child(element: XmlElement, local: string, namespace: string = NS.w): XmlElement | undefined {
  for (const node of element.children) {
    if (node.kind === 'element' && node.local === local && matchesNamespace(node.ns, namespace)) return node;
  }

  return undefined;
}

export function alternateBranch(element: XmlElement): XmlElement | undefined {
  if (element.ns !== NS.mc) return undefined;

  return child(element, 'Choice', NS.mc) ?? child(element, 'Fallback', NS.mc);
}

export function children(element: XmlElement, local: string, namespace: string = NS.w): XmlElement[] {
  const result: XmlElement[] = [];

  for (const node of element.children) {
    if (node.kind === 'element' && node.local === local && matchesNamespace(node.ns, namespace)) result.push(node);
  }

  return result;
}

export function attr(element: XmlElement, local: string, namespace: string = NS.w): string | undefined {
  for (const value of element.attrs) {
    if (value.local === local && matchesNamespace(value.ns, namespace)) return value.value;
  }

  return undefined;
}

export function textContent(element: XmlElement): string {
  let result = '';
  const pending: XmlNode[] = [];

  for (let index = element.children.length - 1; index >= 0; index -= 1) {
    const child = element.children[index];

    if (child !== undefined) pending.push(child);
  }

  while (pending.length > 0) {
    const current = pending.pop();

    if (current === undefined) continue;

    if (current.kind === 'text') {
      result += current.value;
      continue;
    }

    for (let index = current.children.length - 1; index >= 0; index -= 1) {
      const nested = current.children[index];

      if (nested !== undefined) pending.push(nested);
    }
  }

  return result;
}

export function revisionKind(element: XmlElement): 'ins' | 'del' | 'moveFrom' | 'moveTo' | undefined {
  if (!isWordElement(element)) return undefined;

  if (element.local === 'ins' || element.local === 'del' || element.local === 'moveFrom' || element.local === 'moveTo') return element.local;

  return undefined;
}

function matchesNamespace(actual: string, expected: string): boolean {
  if (actual === expected) return true;

  return (expected === NS.w && actual === STRICT_W) || (expected === NS.r && actual === STRICT_R);
}
