// Neodoc tree model — the in-memory document. Shared by CLI and browser.

export const VOID = new Set(['br', 'hr', 'img', 'meta']);

export const INLINE = new Set([
  'strong', 'em', 'code', 's', 'u', 'mark', 'sub', 'sup', 'ins', 'del', 'a', 'img', 'br',
]);

export const HEADINGS = new Set(['h1', 'h2', 'h3', 'h4', 'h5', 'h6']);

/** Layout grouping: children of these go one per line. Also includes forbidden
 *  elements (div/script/link) so that a file we must not destroy still formats. */
export const BLOCK = new Set([
  'html', 'head', 'body', 'meta', 'title', 'style', 'script', 'link',
  ...HEADINGS,
  'p', 'blockquote', 'pre', 'ul', 'ol', 'li',
  'table', 'thead', 'tbody', 'tr', 'th', 'td', 'figure', 'figcaption', 'hr', 'section',
  'aside', 'div',
]);

/** Elements allowed in a Neodoc document. Everything else is a lint error. */
export const VOCAB = new Set([
  'html', 'head', 'body', 'meta', 'title', 'style',
  ...HEADINGS,
  'p', 'blockquote', 'pre', 'ul', 'ol', 'li',
  'table', 'thead', 'tbody', 'tr', 'th', 'td', 'figure', 'figcaption', 'hr', 'section',
  'aside',
  ...INLINE,
]);

export const GLOBAL_ATTRS = new Set(['id', 'title', 'lang', 'dir']);

/** Metadata elements that belong in `<head>` and nowhere else (docs/SPEC.md §3).
 *  `lint` reports them anywhere else. */
export const HEAD_ONLY = new Set(['title', 'meta', 'style', 'link', 'base']);

/** Of those, the ones `fmt` relocates into `<head>`: a `<title>` is the document's
 *  name, and a browser moves it there too. `style`/`link`/`base`/`meta` in a body
 *  are forbidden constructs that `fmt` leaves exactly where they are — the editor
 *  refuses to load a document containing them, which it could not do if `fmt` had
 *  quietly promoted them into the head. */
export const HEAD_MOVED = new Set(['title']);

/**
 * The URL's scheme, after the stripping a URL parser does: tab/LF/CR anywhere, and leading
 * C0 controls and spaces. Nothing else — a `\u00A0` before a scheme makes the whole thing a
 * *relative* URL, which is why this is not `\s`.
 */
function schemeOf(href) {
  const url = String(href).replace(/[\t\n\r]/g, '').replace(/^[\u0000-\u0020]+/, '');
  const m = /^([a-z][a-z0-9+.-]*):/i.exec(url);
  return m ? m[1].toLowerCase() : '';
}

/** A URL that may run or replace the page that shows the document. */
export const isExecutableUrl = (href) => ['javascript', 'vbscript', 'data'].includes(schemeOf(href));

/** The subset that executes in that page: a `data:` image is inert, `data:text/html` is not. */
export const isScriptUrl = (href) => ['javascript', 'vbscript'].includes(schemeOf(href));

/** Attribute values SPEC §3 fixes as an enumeration. */
export const ATTR_VALUES = {
  'data-align': new Set(['left', 'center', 'right']),
  'data-checked': new Set(['true', 'false']),
  'data-state': new Set(['open', 'resolved']),
  'data-note': new Set(['info', 'warn', 'danger', 'tip']),
};

export const ATTRS = {
  a: new Set(['href', 'target', 'rel']),
  img: new Set(['src', 'alt', 'width', 'height']),
  ol: new Set(['start', 'reversed']),
  td: new Set(['colspan', 'rowspan', 'scope', 'data-align']),
  th: new Set(['colspan', 'rowspan', 'scope', 'data-align']),
  li: new Set(['data-checked']),
  pre: new Set(['data-lang']),
  section: new Set(['data-title']),
  mark: new Set(['data-c']),
  aside: new Set(['data-thread', 'data-state', 'data-note']),
  p: new Set(['data-author', 'data-at']),
  ins: new Set(['data-author', 'data-at']),
  del: new Set(['data-author', 'data-at']),
  meta: new Set(['name', 'content', 'charset']),
  html: new Set(['data-neodoc']),
};

/** Elements that hold inline flow, where an HTML comment must not force a line
 *  break: both the whitespace model and the serializer decide with this one set
 *  (SPEC §4.1, §4.4). */
export const INLINE_FLOW = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'figcaption', 'li', 'td', 'th']);

/** Is `name` part of the vocabulary for `elName`? This is the closed set the
 *  editor keeps from *paste*; `fmt` keeps unknown attributes too (see below). */
export function isAttrAllowed(elName, name) {
  if (GLOBAL_ATTRS.has(name) || name.startsWith('data-')) return true;
  const set = ATTRS[elName];
  return !!set && set.has(name);
}

/** Attributes no document keeps: the presentational set (`class` soup is what makes
 *  Word HTML unmaintainable) and event handlers, which are code, not content. */
export const DROP_ATTRS = new Set(['align', 'border', 'cellpadding', 'cellspacing', 'bgcolor',
  'color', 'face', 'valign', 'style', 'class', 'role']);

// `onclick`, `onerror`, ... but not a name that merely starts with "on" (`only`).
const EVENT_ATTR = /^on[a-z]{3,}$/;

/** Everything else survives `fmt`, known or not: content we do not understand is
 *  still content (docs/SPEC.md §4.6), and `lint` reports what is unknown. */
export function isDroppedAttr(name) {
  return DROP_ATTRS.has(name) || EVENT_ATTR.test(name);
}

export const RENAMES = { b: 'strong', i: 'em', strike: 's' };

/** Does this child list require block layout (one child per line)? */
export function hasBlockChild(children) {
  return (children || []).some((c) => c.type === 'comment' || (c.type === 'element' && BLOCK.has(c.name)));
}

/** An inline element with nothing inside it is dropped by the normalizer. */
export function isEmptyInline(node) {
  return node.type === 'element' && INLINE.has(node.name) && !VOID.has(node.name)
    && (node.children || []).length === 0;
}

export function el(name, attrs = {}, children = []) {
  return { type: 'element', name, attrs, children };
}
export function txt(text) {
  return { type: 'text', text };
}


export const isEl = (n, name) => n.type === 'element' && (name === undefined || n.name === name);

export function textOf(node) {
  let out = '';
  walk(node, (n) => {
    if (n.type === 'text') out += n.text;
    if (n.type === 'element' && n.name === 'br') out += '\n';
  });
  return out;
}

export function walk(node, fn) {
  fn(node);
  if (node.children) for (const c of node.children) walk(c, fn);
}

export function* descendants(node) {
  // Explicit stack: a recursive `yield*` chain costs O(depth) per node, which made
  // every full-tree walk quadratic on deeply nested documents (16x the depth cost
  // 100x the time). Pre-order document order is unchanged.
  const stack = [];
  const push = (kids) => { for (let i = kids.length - 1; i >= 0; i--) stack.push(kids[i]); };
  push(node.children || []);
  while (stack.length > 0) {
    const next = stack.pop();
    yield next;
    if (next.children) push(next.children);
  }
}


/** Is this id usable as `#id` in a selector: one node, and a plain identifier? */
const idIsAddressable = (id) => /^[A-Za-z_][-\w]*$/.test(id);

/** Parent links and duplicated ids from one walk. `pathOf` alone re-walks the
 *  whole tree per level of the path, and every caller that paths a list of nodes
 *  (`get --json`, `note ls`) would multiply that by its hits: build one index
 *  per tree instead — nothing memoizes it, because the tree may be mutated
 *  between two paths within one command. */
export function treeIndex(root) {
  const parents = new Map();
  const seen = new Set();
  const dupes = new Set();
  // Same-tag position and total per parent, so building 11 000 paths does not
  // filter the body's 11 000 children once per path (that was quadratic).
  const positions = new Map();
  const totals = new Map();
  const visit = (node, parent) => {
    if (parent) parents.set(node, parent);
    if (parent && node.type === 'element') {
      let group = totals.get(parent);
      if (!group) { group = new Map(); totals.set(parent, group); }
      const at = group.get(node.name) ?? 0;
      group.set(node.name, at + 1);
      positions.set(node, at);
    }
    const id = node.type === 'element' && node.attrs && node.attrs.id;
    if (id) {
      if (seen.has(id)) dupes.add(id);
      else seen.add(id);
    }
    for (const c of node.children || []) visit(c, node);
  };
  visit(root, null);
  return {
    dupes,
    parentOf: (node) => parents.get(node) ?? null,
    pathOf: (target) => pathWith(root, target, parents, dupes, positions, totals),
  };
}

function pathWith(root, target, parents, dupes, positions, totals) {
  const parts = [];
  let node = target;
  while (node && node !== root) {
    const parent = parents.get(node);
    if (!parent) break;
    const sameTag = totals.get(parent)?.get(node.name) ?? 1;
    let seg = node.name;
    // A tag that occurs once among its siblings needs no positional suffix, so
    // `body` stays `body`; only genuinely ambiguous siblings get indexed.
    // A duplicated or awkward id does not round-trip (`set` would edit the first
    // match, or the selector would not parse), so those fall back to a position.
    const id = node.attrs && node.attrs.id;
    if (id && !dupes.has(id) && idIsAddressable(id)) seg += `#${id}`;
    else if (sameTag > 1) seg += `:nth-of-type(${(positions.get(node) ?? 0) + 1})`;
    parts.unshift(seg);
    node = parent;
  }
  return parts.join(' > ');
}

/** Round-trippable selector for `node` under `root`, e.g. `body > p:nth-of-type(1)`. */
export function pathOf(root, target) {
  return treeIndex(root).pathOf(target);
}

export function parentOf(root, target) {
  for (const d of descendants(root)) if ((d.children || []).includes(target)) return d;
  return null;
}
