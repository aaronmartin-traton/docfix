// XML elements as character ranges of the original source (docs/WORD-EDITING.md).
//
// Editing by range is what keeps an edit lossless: nothing is re-serialized, so
// namespaces, attribute order, entities and unknown markup cannot change. The
// scanner is strict for the same reason. It refuses input it does not fully
// understand, because a wrong range would corrupt the document.

const TAG = /<([^\s/>!?"'=]+)((?:\s+[^\s=>/"']+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>/y;
const CLOSE = /<\/([^\s>]+)\s*>/y;
const MAX_DEPTH = 512;

/** `{name, start, openEnd, closeStart, end, children, parent, attrText, misc}`; `misc` marks comments, CDATA or PIs inside. */
export function scanXml(src) {
  const root = { name: '#root', start: 0, openEnd: 0, closeStart: src.length, end: src.length, children: [], parent: null, attrText: '', misc: false };
  let top = root;
  let depth = 0;
  const bad = (at, why) => { throw new Error(`malformed XML at offset ${at}: ${why}`); };
  const skip = (from, mark, at) => {
    const to = src.indexOf(mark, from);
    if (to < 0) bad(at, `no closing ${mark}`);
    return to + mark.length;
  };
  for (let i = src.indexOf('<'); i >= 0; i = src.indexOf('<', i)) {
    if (src.startsWith('<!--', i)) { top.misc = true; i = skip(i + 4, '-->', i); continue; }
    if (src.startsWith('<![CDATA[', i)) { top.misc = true; i = skip(i + 9, ']]>', i); continue; }
    if (src.startsWith('<?', i)) { top.misc = true; i = skip(i + 2, '?>', i); continue; }
    if (src.startsWith('<!', i)) bad(i, 'document type declarations are not allowed in Office files');
    if (src[i + 1] === '/') {
      CLOSE.lastIndex = i;
      const m = CLOSE.exec(src);
      if (!m || m[1] !== top.name) bad(i, `expected </${top.name}>`);
      top.closeStart = i;
      top.end = CLOSE.lastIndex;
      top = top.parent;
      depth--;
      i = CLOSE.lastIndex;
      continue;
    }
    TAG.lastIndex = i;
    const m = TAG.exec(src);
    if (!m) bad(i, 'unreadable tag');
    const end = TAG.lastIndex;
    const node = { name: m[1], start: i, openEnd: end, closeStart: end, end, children: [], parent: top, attrText: m[2], misc: false };
    top.children.push(node);
    if (!m[3]) {
      if (++depth > MAX_DEPTH) bad(i, 'nested too deeply');
      top = node;
    }
    i = end;
  }
  if (top !== root) bad(src.length, `<${top.name}> is never closed`);
  if (root.children.length !== 1) bad(0, 'expected one root element');
  return root.children[0];
}

const NAMED = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const REF = /&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi;

function decodeRef(all, hex, dec, name) {
  if (name) {
    if (!NAMED[name]) throw new Error(`unknown XML entity ${all}`);
    return NAMED[name];
  }
  return String.fromCodePoint(hex ? parseInt(hex, 16) : parseInt(dec, 10));
}

export const decodeText = (raw) => (raw.includes('&') ? raw.replace(REF, decodeRef) : raw);

/** The offset in `raw` of decoded character `index`: an entity is one (or two) characters. */
export function rawOffset(raw, index) {
  if (!raw.includes('&')) return index;
  let decoded = 0;
  let at = 0;
  for (const m of raw.matchAll(REF)) {
    if (decoded + (m.index - at) >= index) break;
    decoded += m.index - at + decodeRef(...m).length;
    at = m.index + m[0].length;
  }
  return at + (index - decoded);
}

export const escapeText = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
export const escapeAttribute = (s) => escapeText(s).replace(/"/g, '&quot;');

export function attr(node, name) {
  if (!node?.attrText.includes(name)) return undefined;
  for (const m of node.attrText.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    if (m[1] === name) return decodeText(m[2] ?? m[3]);
  }
  return undefined;
}

export const child = (node, name) => node?.children.find((c) => c.name === name);

export function* descendantsNamed(node, name) {
  for (const c of node.children) {
    if (c.name === name) yield c;
    yield* descendantsNamed(c, name);
  }
}
