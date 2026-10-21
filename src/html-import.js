// Web page → Neodoc body tree (docs/SPEC.md §8, the ← HTML direction).
//
// The source is arbitrary HTML, so the rules are about what to keep rather than
// what to parse: pick the document's main content, drop chrome (navigation,
// scripts, forms), and map every element the vocabulary can carry. Anything else
// is unwrapped — the text stays, the wrapper does not — and reported once.

import { parse } from './parse.js';
import { normalizeRows } from './tables.js';

const DROP = new Set([
  'script', 'style', 'link', 'meta', 'noscript', 'iframe', 'object', 'embed',
  'canvas', 'svg', 'form', 'input', 'button', 'select', 'option', 'textarea',
  'template', 'dialog', 'nav', 'menu', 'video', 'audio', 'source', 'track', 'map',
]);
const UNWRAP = new Set([
  'div', 'span', 'main', 'article', 'header', 'footer', 'address', 'details',
  'summary', 'fieldset', 'legend', 'font', 'big', 'small', 'label', 'abbr',
  'acronym', 'dfn', 'cite', 'q', 'time', 'bdi', 'bdo', 'wbr', 'picture', 'hgroup',
  'dl', 'dt', 'dd', 'ruby', 'rt', 'rp', 'center', 'nobr', 'tt', 'kbd', 'samp',
  'var', 'ins', 'del', 'strike', 's', 'b', 'i', 'u', 'mark', 'sub', 'sup',
]);
const BLOCKY = new Set([
  'p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'blockquote', 'pre',
  'table', 'figure', 'figcaption', 'hr', 'section', 'aside', 'div', 'form',
  'header', 'footer', 'main', 'article', 'nav', 'details', 'summary', 'dl', 'dt', 'dd',
]);

/** Page furniture that MediaWiki and friends mark in class names. It is chrome,
 *  not article content, and dropping it is what the site's own print stylesheet does. */
const CHROME_CLASS = /(^|\s)(mw-editsection|navbox|catlinks|printfooter|noprint|metadata|mw-jump-link|sistersitebox|mw-indicators|mw-cite-backlink|prev-next|example-header|language-name)(\s|$)/;

const CHROME_CLASS_ALSO = /^(feedback|mdn-content-feedback|mdn-survey)$/;
/** Inner markup of a code block is presentation (syntax highlighting); only its
 *  text is the code. A literal tag in code is normally escaped, and an unbalanced
 *  one is left alone, so `&lt;div&gt;` stays a `<div>` in the output. */
const PRE_INLINE = 'span|code|var|kbd|samp|b|i|em|strong|u|s|mark|small|big|abbr|cite|q|a|sub|sup|font|del|ins';

function stripPreMarkup(raw, warn) {
  let out = raw;
  let changed = false;
  for (let i = 0; i < 50; i++) {
    const next = out.replace(new RegExp(`<(${PRE_INLINE})(?:\\s[^<>]*)?>([\\s\\S]*?)<\\/\\1>`, 'gi'), (all, tag, body) => {
      changed = true;
      return body;
    });
    if (next === out) break;
    out = next;
  }
  const withBreaks = out.replace(/<br\s*\/?>/gi, '\n');
  if (withBreaks !== out) changed = true;
  if (changed) warn('removed syntax-highlighting markup from a code block');
  return withBreaks;
}

/** Fragment links that point nowhere are lint errors; keep the text, drop the href. */
function pruneFragmentLinks(nodes, warn) {
  const ids = new Set();
  const walkIds = (n) => {
    if (n.type !== 'element') return;
    if (n.attrs?.id) ids.add(n.attrs.id);
    (n.children || []).forEach(walkIds);
  };
  nodes.forEach(walkIds);
  let dropped = 0;
  const walk = (n) => {
    if (n.type !== 'element') return;
    const href = n.attrs?.href;
    if (n.name === 'a' && href !== undefined && href.startsWith('#')) {
      const target = href.slice(1);
      if (target && !ids.has(target) && !ids.has(decodeURIComponent(target))) {
        delete n.attrs.href;
        dropped += 1;
      }
    }
    (n.children || []).forEach(walk);
  };
  nodes.forEach(walk);
  if (dropped) warn(`${dropped} link(s) pointed at fragments that were not imported; their text was kept`);
}

const isChrome = (node) => CHROME_CLASS.test(String(node.attrs?.class || ''))
  || CHROME_CLASS_ALSO.test(String(node.attrs?.id || ''))
  || /^(mdn-content-feedback|mdn-survey|interactive-example)$/.test(node.name);

// HTML void elements the document parser does not list are parsed as containers,
// so dropping them would take everything after them with it. Unwrap instead.
const VOID_DROPPED = new Set(['link', 'base', 'input', 'source', 'track', 'area', 'embed', 'param', 'col', 'wbr']);

const INLINE_MAP = {
  b: 'strong', i: 'em', strike: 's', del: 'del', ins: 'ins', kbd: 'code',
  samp: 'code', tt: 'code', var: 'code', code: 'code', mark: 'mark', sub: 'sub',
  sup: 'sup', u: 'u', s: 's', em: 'em', strong: 'strong', small: null, big: null,
};

// The document's own data attributes, and nothing a web page happens to carry.
const KEEP_DATA = new Set(['data-align', 'data-checked', 'data-lang', 'data-note',
  'data-thread', 'data-state', 'data-c', 'data-author', 'data-at', 'data-title']);
const KEEP_ATTR = new Set(['id', 'title', 'lang', 'dir']);

/** Attributes a mapped element may keep: the closed set, never `class`/`style`. */
function keepAttrs(node, into = {}) {
  const attrs = node.attrs || {};
  for (const [key, value] of Object.entries(attrs)) {
    if (KEEP_DATA.has(key) || KEEP_ATTR.has(key)) into[key] = value;
  }
  return into;
}

const el = (name, attrs, children) => ({ type: 'element', name, attrs: attrs || {}, children: children || [] });
const isEl = (node, name) => node?.type === 'element' && node.name === name;
const textNode = (text) => ({ type: 'text', text });

const attr = (n, name) => n.attrs?.[name];

function find(node, name) {
  for (const c of node.children || []) {
    if (c.type !== 'element') continue;
    if (c.name === name) return c;
    const hit = find(c, name);
    if (hit) return hit;
  }
  return null;
}

function textOf(node) {
  return (node?.children || []).map((c) => (c.type === 'text' ? c.text : textOf(c))).join('');
}

/** The element whose content is the document: `<main>`, `<article>`, else `<body>`. */
function contentRoot(root) {
  const body = find(root, 'body') || root;
  return find(body, 'main') || find(body, 'article') || body;
}

class Ctx {
  constructor(opts = {}) {
    this.warnings = [];
    this.dropped = new Set();
    this.unwrapped = new Set();
    this.title = '';
    this.base = opts.base || '';
  }

  warn(message) {
    if (this.warnings.includes(message)) return;
    this.warnings.push(message);
  }
}

// What a document may carry. Everything else (`javascript:`, `vbscript:`,
// `file:`, `blob:`, non-image `data:`) is dropped: a browser removes tabs and
// newlines *inside* a scheme, so the decision is made after doing the same.
const SAFE_SCHEMES = new Set(['http', 'https', 'mailto', 'tel']);

function cleanUrl(href, base, { image = false } = {}) {
  let value = String(href ?? '')
    .replace(/[\t\n\r]/g, '')
    .replace(/^[\u0000-\u0020]+/, '')
    .trim();
  if (!value) return '';
  const scheme = (/^([a-z][a-z0-9+.-]*):/i.exec(value)?.[1] || '').toLowerCase();
  if (scheme === 'data') return image && /^data:image\//i.test(value) ? value : '';
  if (scheme && !SAFE_SCHEMES.has(scheme)) return '';
  if (base) {
    try {
      const resolved = new URL(value, base);
      const got = resolved.protocol.slice(0, -1);
      if (!SAFE_SCHEMES.has(got)) return '';
      return resolved.href;
    } catch { return value; }
  }
  return value;
}

const classLang = (value) => String(value || '')
  .match(/(?:language|lang|highlight-source)-([a-z0-9+#.-]+)|brush:\s*([a-z0-9+#.-]+)/i)
  ?.slice(1).find(Boolean) || '';

function numberAttr(value) {
  return /^\d+(?:\.\d+)?$/.test(String(value ?? '').trim()) ? String(value).trim() : '';
}

function inline(nodes, ctx) {
  const out = [];
  for (const n of nodes || []) {
    if (n.type === 'text') { out.push(textNode(n.text)); continue; }
    if (n.type !== 'element') continue;
    out.push(...inlineElement(n, ctx));
  }
  return out;
}

function inlineElement(n, ctx) {
  const name = n.name;
  // A void element the parser treated as a container holds what *follows* it;
  // unwrap instead of dropping the subtree.
  if (DROP.has(name) && VOID_DROPPED.has(name)) return inline(n.children, ctx);
  if (DROP.has(name) || isChrome(n)) return [];
  // MathML is a machine linearization of the formula; its fallback `<img>` is
  // what the page shows, and the two together printed the formula three times.
  if (name === 'math' || name === 'semantics' || name === 'annotation' || name === 'annotation-xml') return [];
  if (n.attrs?.class?.includes('mwe-math-element')) {
    // Keep only the fallback image inside a Wikipedia math span.
    const img = n.children?.find((c) => isEl(c, 'img'));
    return img ? inlineElement(img, ctx) : [];
  }
  if (name === 'br') return [el('br', {}, [])];
  if (name === 'img') {
    // Prefer a raster entry when the source is SVG: PDF cannot embed SVG, and
    // thumbnail services offer PNG variants of the same drawing in `srcset`.
    const srcset = String(attr(n, 'srcset') || '');
    const raster = srcset.split(',').map((s) => s.trim().split(/\s+/)[0])
      .find((u) => /\.(png|jpe?g|webp)([?#]|$)/i.test(u));
    let raw = attr(n, 'src');
    if (!raw && attr(n, 'data-src')) raw = attr(n, 'data-src'); // lazy-loaded pages
    const src = cleanUrl(/\.svg([?#]|$)/i.test(raw || '') && raster ? raster : raw, ctx.base, { image: true });
    if (!src) {
      const alt = attr(n, 'alt');
      if (alt) ctx.warn(`image dropped, kept its alt text: ${cleanUrl(attr(n, 'src')) || '(no src)'}`);
      return alt ? [textNode(alt)] : [];
    }
    const attrs = keepAttrs(n, { src, alt: attr(n, 'alt') || '' });
    const w = numberAttr(attr(n, 'width'));
    const h = numberAttr(attr(n, 'height'));
    if (w) attrs.width = w;
    if (h) attrs.height = h;
    return [el('img', attrs, [])];
  }
  if (name === 'a') {
    const href = cleanUrl(attr(n, 'href'), ctx.base);
    const kids = inline(n.children, ctx);
    if (!href) return kids;
    // An icon-only link (its content was an svg) carries no text: not content.
    if (!kids.some((k) => (k.type === 'text' ? k.text.trim() : k.name === 'img' || k.name === 'br' || k.children?.length))) return [];
    const attrs = keepAttrs(n, { href });
    if (attr(n, 'target') === '_blank') { attrs.target = '_blank'; attrs.rel = 'noopener'; }
    return [el('a', attrs, kids)];
  }
  const mapped = INLINE_MAP[name];
  if (mapped === null) return inline(n.children, ctx);
  if (mapped) {
    const attrs = keepAttrs(n);
    if ((mapped === 'ins' || mapped === 'del') && attr(n, 'datetime') && !attrs['data-at']) {
      attrs['data-at'] = attr(n, 'datetime');
    }
    return [el(mapped, attrs, inline(n.children, ctx))];
  }
  if (BLOCKY.has(name)) return [...inline(n.children, ctx), textNode(' ')];
  // Unknown inline element: keep the text, drop the wrapper, say so once.
  if (!ctx.unwrapped.has(name)) { ctx.unwrapped.add(name); ctx.warn(`unwrapped unknown inline <${name}>`); }
  return inline(n.children, ctx);
}

function list(node, ctx, ordered) {
  const attrs = {};
  const start = attr(node, 'start');
  if (ordered && /^\d+$/.test(start || '')) attrs.start = String(Number(start));
  if (ordered && node.attrs.reversed !== undefined) attrs.reversed = '';
  const items = [];
  for (const c of node.children || []) {
    if (c.type !== 'element') continue;
    if (c.name !== 'li') { items.push(...blocks([c], ctx)); continue; }
    const kids = [];
    const blocksInside = [];
    for (const k of c.children || []) {
      if (k.type === 'element' && BLOCKY.has(k.name) && !['p', 'span', 'a', 'b', 'i', 'strong', 'em', 'code', 'img', 'br', 'mark', 'u', 's', 'sub', 'sup'].includes(k.name)) {
        blocksInside.push(k);
      } else if (k.type === 'element' && k.name === 'p') {
        blocksInside.push(k);
      } else kids.push(k);
    }
    const item = el('li', keepAttrs(c), inline(kids, ctx));
    for (const b of blocksInside) {
      if (b.name === 'ul' || b.name === 'ol') item.children.push(list(b, ctx, b.name === 'ol'));
      else if (b.name === 'p') item.children.push(el('p', {}, inline(b.children, ctx)));
      else item.children.push(...blocks([b], ctx));
    }
    if (textOf(item).trim() || item.children.some((c) => c.type === 'element' && c.name === 'img')) items.push(item);
  }
  return el(ordered ? 'ol' : 'ul', attrs, items);
}

function table(node, ctx) {
  const caption = (node.children || []).find((c) => isEl(c, 'caption'));
  const captionNode = caption && textOf(caption).trim()
    ? el('p', { 'data-align': 'center' }, [textNode(textOf(caption).trim())])
    : null;
  const row = (tr) => {
    const cells = [];
    for (const c of tr.children || []) {
      if (c.type !== 'element' || (c.name !== 'td' && c.name !== 'th')) continue;
      const attrs = {};
      const span = attr(c, 'colspan');
      if (span && Number(span) > 1) attrs.colspan = String(Math.min(Number(span), 1000));
      const rowspan = attr(c, 'rowspan');
      if (rowspan && Number(rowspan) > 1) attrs.rowspan = String(Math.min(Number(rowspan), 1000));
      const align = attr(c, 'align') || (attr(c, 'style') || '').match(/text-align:\s*(left|center|right)/)?.[1];
      if (align && ['left', 'center', 'right'].includes(align)) attrs['data-align'] = align;
      if (attr(c, 'scope')) attrs.scope = attr(c, 'scope');
      cells.push(el(c.name, keepAttrs(c, attrs), blockContent(c.children, ctx)));
    }
    return el('tr', {}, cells);
  };
  // Keep the source's row groups: `<thead>` is what marks a header row for
  // screen readers and for the docx writer's `tblHeader`.
  const groups = [];
  let loose = [];
  for (const c of node.children || []) {
    if (c.type !== 'element') continue;
    if (['thead', 'tbody', 'tfoot'].includes(c.name)) {
      if (loose.length) { groups.push(el('tbody', {}, loose)); loose = []; }
      const rows = (c.children || []).filter((x) => isEl(x, 'tr')).map(row);
      // `<tfoot>` is not part of the vocabulary; its rows join the body group.
      if (c.name === 'tbody') groups.push(el('tbody', {}, rows));
      else if (c.name === 'thead') groups.push(el('thead', {}, rows));
      else loose.push(...rows);
    } else if (c.name === 'tr') loose.push(row(c));
  }
  if (loose.length) groups.push(el('tbody', {}, loose));
  if (!groups.length) return el('table', {}, []);
  const allRows = groups.flatMap((g) => g.children || []);
  const kept = new Set(normalizeRows(allRows));
  for (const g of groups) g.children = (g.children || []).filter((tr) => kept.has(tr));
  const nonEmpty = groups.filter((g) => g.children.length);
  if (!nonEmpty.length) return el('table', {}, []);
  const one = nonEmpty.length === 1 && nonEmpty[0].name === 'tbody';
  const built = el('table', {}, one ? nonEmpty[0].children : nonEmpty);
  return captionNode ? [captionNode, built] : built;
}

function figure(node, ctx) {
  const kids = [];
  for (const c of node.children || []) {
    if (c.type !== 'element') continue;
    if (c.name === 'img') kids.push(...inlineElement(c, ctx));
    else if (c.name === 'figcaption') kids.push(el('figcaption', {}, inline(c.children, ctx)));
    else kids.push(...blocks([c], ctx));
  }
  return el('figure', {}, kids);
}

/** One element → zero or more block nodes. */
function blocks(nodes, ctx) {
  const out = [];
  let run = [];
  const flush = () => {
    if (!run.length) return;
    const kids = inline(run, ctx);
    const p = el('p', {}, kids);
    // A run of whitespace between two blocks is not a paragraph. An image may sit
    // inside a link (`Figure > a > img`), so the test is recursive.
    const hasImg = (ns) => ns.some((k) => k.type === 'element' && (k.name === 'img' || hasImg(k.children || [])));
    if (textOf(p).trim() || hasImg(kids)) out.push(p);
    run = [];
  };
  for (const n of nodes || []) {
    if (n.type === 'text') { run.push(n); continue; }
    if (n.type !== 'element') continue;
    // Inline flow between two blocks belongs in ONE paragraph: a sentence split
    // by a `<div>` or a `<span>` must not become one paragraph per fragment.
    if (!BLOCKY.has(n.name) || n.name === 'br') { run.push(n); continue; }
    flush();
    const name = n.name;
    if (DROP.has(name) || isChrome(n) || n.attrs?.hidden !== undefined || n.attrs?.['aria-hidden'] === 'true') {
      if (['script', 'style'].includes(name)) ctx.warn(`dropped <${name}> (documents contain no code)`);
      // A void element has no children of its own; the nodes under it here are
      // what follows it in the source.
      if (DROP.has(name) && VOID_DROPPED.has(name)) {
        run.push(...(n.children || []));
      }
      continue;
    }
    if (/^h[1-6]$/.test(name)) {
      out.push(el(name, keepAttrs(n), inline(n.children, ctx)));
      continue;
    }
    switch (name) {
      case 'p': out.push(el('p', keepAttrs(n), inline(n.children, ctx))); break;
      case 'blockquote': {
        const inner = blocks(n.children, ctx);
        out.push(el('blockquote', {}, inner.length ? inner : [el('p', {}, inline(n.children, ctx))]));
        break;
      }
      case 'pre': {
        // This parser keeps `<pre>` content as text (it is a document's code, not
        // markup), so a page's `<pre><code>` wrapper arrives literally. Unwrap one
        // layer for the language hint; anything else is the reader's code.
        let raw = textOf(n);
        let lang = n.attrs?.['data-lang'] || classLang(n.attrs?.class || '');
        const wrapper = /^\s*<code([^>]*)>([\s\S]*)<\/code>\s*$/.exec(raw);
        if (wrapper) { lang = lang || classLang(wrapper[1]); raw = wrapper[2]; }
        const text = stripPreMarkup(raw, (m) => ctx.warn(m)).replace(/^\n/, '').replace(/\n$/, '');
        out.push(el('pre', lang ? { 'data-lang': lang } : {}, [{ type: 'text', text, mode: 'pre' }]));
        break;
      }
      case 'ul': case 'ol': out.push(list(n, ctx, name === 'ol')); break;
      case 'table': out.push(...[table(n, ctx)].flat()); break;
      case 'figure': out.push(figure(n, ctx)); break;
      case 'img': {
        const img = inlineElement(n, ctx);
        if (img.length) out.push(el('figure', {}, img));
        break;
      }
      case 'hr': out.push(el('hr', {}, [])); break;
      case 'aside': {
        // A page's sidebar is chrome; an aside inside an article is a callout.
        if (n.attrs?.['aria-label'] || /sidebar/i.test(n.attrs?.class || '')) break;
        const content = blockContent(n.children, ctx);
        if (content.length) out.push(el('aside', keepAttrs(n), content));
        break;
      }
      case 'section': {
        const content = blockContent(n.children, ctx);
        if (content.length) out.push(el('section', keepAttrs(n), content));
        break;
      }
      case 'summary': out.push(el('p', {}, [el('strong', {}, inline(n.children, ctx))])); break;
      case 'dt': out.push(el('p', {}, [el('strong', {}, inline(n.children, ctx))])); break;
      case 'dd': out.push(el('p', {}, inline(n.children, ctx))); break;
      case 'li': out.push(list(el('ul', {}, [n]), ctx, false)); break;
      default: {
        if (['div', 'main', 'article', 'header', 'footer'].includes(name) || BLOCKY.has(name)) {
          out.push(...blocks(n.children, ctx));
        } else {
          if (!ctx.unwrapped.has(name)) { ctx.unwrapped.add(name); ctx.warn(`unwrapped unknown block <${name}>`); }
          out.push(...blocks(n.children, ctx));
        }
      }
    }
  }
  flush();
  return out;
}

/** Children of a container (li/td/aside/section): blocks, or inline in a `p`. */
function blockContent(nodes, ctx) {
  const hasBlock = (nodes || []).some((c) => c.type === 'element' && BLOCKY.has(c.name));
  if (!hasBlock) return inline(nodes, ctx);
  return blocks(nodes, ctx);
}

/** A page → `{ nodes, title, warnings }`. */
export function fromHtml(src, opts = {}) {
  const ctx = new Ctx(opts);
  const { root, errors } = parse(src);
  for (const e of errors) ctx.warn(`parse: ${e.message}`);
  const titleEl = find(root, 'title');
  const title = (titleEl ? textOf(titleEl) : '').trim()
    || (find(root, 'h1') ? textOf(find(root, 'h1')).trim() : '')
    || opts.fallbackTitle || 'Untitled';
  ctx.title = title;
  // A Neodoc file is already the target format: mapping it through the web-page
  // rules would strip comment ids, tracked changes and section groups. Return its
  // body as parsed; the CLI's normalizer still canonicalizes it.
  const html = find(root, 'html');
  if (html?.attrs?.['data-neodoc'] !== undefined) {
    const body = html.children?.find((c) => isEl(c, 'body'));
    return { nodes: (body ? body.children : html.children).filter((c) => c.type !== 'doctype'), title, warnings: ctx.warnings };
  }
  const main = contentRoot(root);
  const nodes = blocks(main.children, ctx);
  pruneFragmentLinks(nodes, (m) => ctx.warn(m));
  return { nodes, title, warnings: ctx.warnings };
}
