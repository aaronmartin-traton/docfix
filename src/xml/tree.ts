import type { XmlElement } from './types.ts';

export function* descendants(el: XmlElement, ns: string, local: string): Generator<XmlElement> {
  const pending: XmlElement[] = [];
  pushChildren(el, pending);

  while (pending.length > 0) {
    const current = pending.pop();

    if (current === undefined) {
      continue;
    }

    if (current.ns === ns && current.local === local) {
      yield current;
    }

    pushChildren(current, pending);
  }
}

function pushChildren(element: XmlElement, pending: XmlElement[]): void {
  for (let index = element.children.length - 1; index >= 0; index -= 1) {
    const child = element.children[index];

    if (child !== undefined && child.kind === 'element') {
      pending.push(child);
    }
  }
}

export function escapeText(value: string): string {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

export function escapeAttr(value: string): string {
  return escapeText(value).replaceAll('"', '&quot;').replaceAll("'", '&apos;');
}
