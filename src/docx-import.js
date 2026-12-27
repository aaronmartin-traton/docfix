// .docx → Neodoc body tree (docs/SPEC.md §8, the ← direction).
//
// The zip reader inflates with `DecompressionStream('deflate-raw')` and the XML
// reader is a small scanner: the package is machine-generated, so a full parser
// is not needed, but malformed input must never hang or throw. Every construct
// the vocabulary can carry is mapped; anything else keeps its text and warns.
//
// ponytail: comments import only when the anchor sits inside one paragraph;
// upgrade when real feedback documents show cross-paragraph anchors.

import { normalizeRows } from './tables.js';

const LOCAL = (name) => (name.includes(':') ? name.slice(name.indexOf(':') + 1) : name);

const utf8 = new TextDecoder();

/**
 * Inflate with a hard byte ceiling. The central directory's size can lie, and a
 * 2 MB deflate bomb expands to gigabytes, so the limit is enforced on the data
 * that comes out, not on the header that describes it.
 */
export async function inflateRaw(bytes, limit) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  const reader = stream.getReader();
  const chunks = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > limit) { await reader.cancel(); throw new Error('over the size limit'); }
    chunks.push(value);
  }
  const out = new Uint8Array(total);
  let at = 0;
  for (const c of chunks) { out.set(c, at); at += c.length; }
  return out;
}

const MAX_ENTRY = 64 * 1024 * 1024;
const MAX_TOTAL = 256 * 1024 * 1024;
const MAX_ENTRIES = 4096;

// -------------------------------------------------------------------- zip

const dataAtBeyond = (bytes, local, compSize, view) => {
  const lname = view.getUint16(local + 26, true);
  const lextra = view.getUint16(local + 28, true);
  return local + 30 + lname + lextra + compSize > bytes.length;
};

export async function unzip(bytes, warnings = []) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('not a zip file (no end-of-central-directory record)');
  const count = Math.min(view.getUint16(eocd + 10, true), MAX_ENTRIES);
  let at = view.getUint32(eocd + 16, true);
  const files = new Map();
  let total = 0;

  for (let i = 0; i < count; i++) {
    if (view.getUint32(at, true) !== 0x02014b50) break;
    const method = view.getUint16(at + 10, true);
    let compSize = view.getUint32(at + 20, true);
    let uncompSize = view.getUint32(at + 24, true);
    const nameLen = view.getUint16(at + 28, true);
    const extraLen = view.getUint16(at + 30, true);
    const commentLen = view.getUint16(at + 32, true);
    const local = view.getUint32(at + 42, true);
    const name = utf8.decode(bytes.subarray(at + 46, at + 46 + nameLen));
    const extra = bytes.subarray(at + 46 + nameLen, at + 46 + nameLen + extraLen);
    if (compSize === 0xffffffff || uncompSize === 0xffffffff) {
      // Zip64: the 0x0001 extra block holds *only* the fields that overflowed,
      // in order — uncompressed, compressed, header offset.
      let e = 0;
      while (e + 4 <= extra.length) {
        const id = extra[e] | (extra[e + 1] << 8);
        const len = extra[e + 2] | (extra[e + 3] << 8);
        if (id === 0x0001) {
          const d = new DataView(extra.buffer, extra.byteOffset + e + 4, len);
          let p = 0;
          if (uncompSize === 0xffffffff && p + 8 <= len) { uncompSize = Number(d.getBigUint64(p, true)); p += 8; }
          if (compSize === 0xffffffff && p + 8 <= len) { compSize = Number(d.getBigUint64(p, true)); p += 8; }
          break;
        }
        e += 4 + len;
      }
    }
    if (compSize > bytes.length || dataAtBeyond(bytes, local, compSize, view)) {
      warnings.push(`${name.slice(0, 120).replace(/[\u0000-\u001f\u007f-\u009f]/g, '?')}: skipped (bad zip entry)`);
      at += 46 + nameLen + extraLen + commentLen;
      continue;
    }
    const lnameLen = view.getUint16(local + 26, true);
    const lextraLen = view.getUint16(local + 28, true);
    const dataAt = local + 30 + lnameLen + lextraLen;
    const raw = bytes.subarray(dataAt, dataAt + compSize);
    const label = name.slice(0, 120).replace(/[\u0000-\u001f\u007f-\u009f]/g, '?');
    if (uncompSize > MAX_ENTRY || total + uncompSize > MAX_TOTAL) {
      warnings.push(`${label}: skipped (over the size limit)`);
    } else {
      try {
        const data = method === 0 ? raw : method === 8 ? await inflateRaw(raw, Math.min(MAX_ENTRY, MAX_TOTAL - total)) : null;
        if (!data) warnings.push(`${label}: unsupported zip method ${method}, skipped`);
        else { files.set(name, data); total += data.length; }
      } catch {
        warnings.push(`${label}: could not be inflated, skipped`);
      }
    }
    at += 46 + nameLen + extraLen + commentLen;
  }

  return files;
}

// -------------------------------------------------------------------- XML

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decodeEntities(s) {
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (all, ref) => {
    if (ref[0] === '#') {
      const cp = ref[1] === 'x' || ref[1] === 'X' ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10);
      try { return String.fromCodePoint(cp); } catch { return all; }
    }
    return ENTITIES[ref.toLowerCase()] ?? all;
  });
}

function tagEnd(src, from) {
  let quote = '';
  for (let i = from; i < src.length; i++) {
    const ch = src[i];
    if (quote) { if (ch === quote) quote = ''; continue; }
    if (ch === '"' || ch === "'") { quote = ch; continue; }
    if (ch === '>') return i;
  }
  return src.length;
}

const ATTR_RE = /([^\s=/]+)\s*=\s*("([^"]*)"|'([^']*)')/g;

function parseTag(inner) {
  const el = { type: 'element', name: '', attrs: {}, children: [] };
  const m = /^([^\s/>]+)/.exec(inner);
  el.name = LOCAL(m ? m[1] : inner.trim());
  const rest = inner.slice(m ? m[0].length : 0);
  ATTR_RE.lastIndex = 0;
  for (let a; (a = ATTR_RE.exec(rest));) {
    el.attrs[LOCAL(a[1])] = decodeEntities(a[3] ?? a[4] ?? '');
  }
  return el;
}

/** A lenient XML scan into `{type:'element', name, attrs, children}` nodes. */
/** Nesting and size ceilings: a 7 KB zip can carry a 100 000-deep document. */
const MAX_DEPTH = 512;
const MAX_TAGS = 1_000_000;

export function parseXml(src) {
  const root = { type: 'root', name: '#root', attrs: {}, children: [] };
  const stack = [root];
  const open = new Map(); // name -> indices in `stack`, so a close is O(1)
  const top = () => stack[stack.length - 1];
  let tags = 0;
  const pushText = (text) => {
    const decoded = decodeEntities(text);
    if (!decoded) return;
    const last = top().children[top().children.length - 1];
    if (last && last.type === 'text') last.text += decoded;
    else top().children.push({ type: 'text', text: decoded });
  };
  let i = 0;
  while (i < src.length) {
    if (++tags > MAX_TAGS) break;
    const lt = src.indexOf('<', i);
    if (lt < 0) { pushText(src.slice(i)); break; }
    if (lt > i) pushText(src.slice(i, lt));
    if (src.startsWith('<!--', lt)) { const end = src.indexOf('-->', lt + 4); i = end < 0 ? src.length : end + 3; continue; }
    if (src.startsWith('<![CDATA[', lt)) {
      const end = src.indexOf(']]>', lt + 9);
      pushText(src.slice(lt + 9, end < 0 ? src.length : end));
      i = end < 0 ? src.length : end + 3;
      continue;
    }
    if (src.startsWith('<?', lt)) { const end = src.indexOf('?>', lt + 2); i = end < 0 ? src.length : end + 2; continue; }
    if (src.startsWith('<!', lt)) { const end = src.indexOf('>', lt); i = end < 0 ? src.length : end + 1; continue; }
    const gt = tagEnd(src, lt + 1);
    const inner = src.slice(lt + 1, gt);
    if (inner.startsWith('/')) {
      const name = LOCAL(inner.slice(1).trim());
      const indices = open.get(name);
      if (indices && indices.length) {
        const at2 = indices[indices.length - 1];
        // Close every element above the match. They were the innermost tags, so
        // each is the last entry of its own name's stack: this is linear overall,
        // unlike a full-stack scan per unmatched close tag.
        for (let k = stack.length - 1; k > at2; k--) {
          const arr = open.get(stack[k].name);
          if (arr && arr[arr.length - 1] === k) arr.pop();
        }
        stack.length = at2;
        indices.pop();
      }
    } else {
      const selfClose = inner.endsWith('/');
      const el = parseTag(selfClose ? inner.slice(0, -1) : inner);
      top().children.push(el);
      if (!selfClose && stack.length < MAX_DEPTH) {
        stack.push(el);
        const indices = open.get(el.name);
        if (indices) indices.push(stack.length - 1);
        else open.set(el.name, [stack.length - 1]);
      }
    }
    i = gt + 1;
  }
  return root;
}

// ------------------------------------------------------------- tree helpers

const el = (name, attrs, children) => ({ type: 'element', name, attrs: attrs || {}, children: children || [] });
const textNode = (text) => ({ type: 'text', text });
const kids = (node, name) => (node?.children || []).filter((c) => c.type === 'element' && c.name === name);
/** First child with that name; no array for the common "is it there" question. */
function kid(node, name) {
  for (const c of node?.children || []) if (c.type === 'element' && c.name === name) return c;
  return null;
}
const has = (node, name) => kid(node, name) !== null;
const val = (node, name) => kid(node, name)?.attrs.val;
/** ST_OnOff: an explicit `0`/`false`/`none` is an off switch, not a missing value. */
const off = (node) => /^(?:0|false|none)$/i.test(String(node?.attrs.val ?? ''));

function descendants(node, name, out = []) {
  for (const c of node?.children || []) {
    if (c.type !== 'element') continue;
    if (c.name === name) out.push(c);
    descendants(c, name, out);
  }
  return out;
}

const firstDeep = (node, name) => descendants(node, name)[0] ?? null;
function textOf(node) {
  const kids = node?.children;
  if (!kids || !kids.length) return '';
  if (kids.length === 1) return kids[0].type === 'text' ? kids[0].text : textOf(kids[0]);
  let out = '';
  for (const c of kids) out += c.type === 'text' ? c.text : textOf(c);
  return out;
}

const B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

function base64(bytes) {
  let out = '';
  for (let i = 0; i < bytes.length; i += 3) {
    const a = bytes[i], b = bytes[i + 1], c = bytes[i + 2];
    out += B64[a >> 2] + B64[((a & 3) << 4) | ((b ?? 0) >> 4)];
    out += b === undefined ? '=' : B64[((b & 15) << 2) | ((c ?? 0) >> 6)];
    out += c === undefined ? '=' : B64[c & 63];
  }
  return out;
}

const MIME = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  webp: 'image/webp', bmp: 'image/bmp', tiff: 'image/tiff', svg: 'image/svg+xml',
};

const ALIGN = new Set(['center', 'right', 'left', 'justify']);

// ------------------------------------------------------------------ mapping

class Ctx {
  constructor(files, warnings) {
    this.files = files;
    this.warnings = warnings;
    this.styles = new Map();
    this.charStyles = new Map();
    this.nums = new Map();
    this.rels = new Map();
    this.comments = new Map();
    this.commentSeq = 0;
    this.commentIds = new Map();
    this.asides = [];
    this.notes = [];
    this.noteNumber = new Map();
    this.noteDefs = new Map();
    this.media = new Map();
  }

  read(name) {
    const bytes = this.files.get(name);
    return bytes ? utf8.decode(bytes) : '';
  }

  warn(message) { this.warnings.push(message); }

  /** The document's comment id (`c1`…) for a Word comment id, and its aside. */
  commentFor(id) {
    if (!this.commentIds.has(id)) {
      const canonical = `c${++this.commentSeq}`;
      this.commentIds.set(id, canonical);
      const c = this.comments.get(id);
      if (c) { c.aside.attrs['data-thread'] = canonical; this.asides.push(c.aside); }
    }
    return this.commentIds.get(id);
  }
}

function loadStyles(ctx) {
  const root = parseXml(ctx.read('word/styles.xml'));
  const raw = new Map();
  for (const style of descendants(root, 'style')) {
    const id = style.attrs.styleId || '';
    const name = val(style, 'name') || id;
    ctx.styles.set(id, name);
    raw.set(id, { name, type: style.attrs.type || 'paragraph', basedOn: val(style, 'basedOn') || '', props: runPropsOf(kid(style, 'rPr')) });
  }
  ctx.rawStyles = raw;
  // Resolve `basedOn` chains once: LibreOffice's Strong/Emphasis/SourceText carry
  // their formatting here, not on the runs that use them.
  const resolve = (id, seen = new Set()) => {
    const st = raw.get(id);
    if (!st || seen.has(id)) return {};
    seen.add(id);
    return { ...resolve(st.basedOn, seen), ...st.props };
  };
  for (const [id, st] of raw) if (st.type === 'character') ctx.charStyles.set(id, resolve(id));
}

/** What a style and its ancestors say it is (`basedOn` is inheritance, not a hint). */
function classifyStyle(ctx, id) {
  if (!id) return {};
  const seen = new Set();
  for (let at = id; at && !seen.has(at);) {
    seen.add(at);
    const st = ctx.rawStyles?.get(at);
    if (!st) break;
    const heading = /^heading\s*([1-6])$/i.exec(st.name || '') || /^Heading([1-6])$/.exec(at);
    if (heading) return { heading: Number(heading[1]) };
    if (/^title$/i.test(st.name)) return { title: true };
    if (/^(caption)$/i.test(st.name)) return { caption: true };
    if (/^(quote|block\s*quotation|quotation)$/i.test(st.name)) return { quote: true };
    if (/^(neodoc\s*code|preformatted(\s*text)?)$/i.test(st.name)) return { pre: true };
    at = st.basedOn;
  }
  return {};
}

/** `xsd:dateTime` with milliseconds is valid OOXML and not the canonical `data-at`. */
const canonicalDate = (value) => {
  const text = String(value ?? '');
  return /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2})?(\.\d+)?(Z|[+-]\d{2}:\d{2})?$/.test(text)
    ? text.replace(/\.\d+/, '')
    : undefined;
};

/** The run properties a `w:rPr` (or a style's) declares. */
function runPropsOf(rPr) {
  if (!rPr) return {};
  const props = {};
  if (isBold(rPr)) props.bold = true;
  if (isItalic(rPr)) props.italic = true;
  const face = String(kid(rPr, 'rFonts')?.attrs.ascii || kid(rPr, 'rFonts')?.attrs.hAnsi || '').toLowerCase();
  if (/consolas|courier|mono|menlo|monaco/.test(face)) props.mono = true;
  // Google Docs stamps explicit negations (`<w:strike w:val="0"/>`) on every
  // run; an off switch must not read as the property.
  if (has(rPr, 'strike') && !off(kid(rPr, 'strike'))) props.strike = true;
  if (has(rPr, 'dstrike') && !off(kid(rPr, 'dstrike'))) props.strike = true;
  if (has(rPr, 'u') && !off(kid(rPr, 'u'))) props.underline = true;
  const vert = val(rPr, 'vertAlign');
  if (vert) props.vert = vert;
  // Google Docs writes `<w:highlight w:val="white"/>` on ordinary runs; white
  // and none highlight nothing, so they must not become a visible `<mark>`.
  const hl = kid(rPr, 'highlight')?.attrs.val;
  if (has(rPr, 'highlight') && hl !== 'white' && hl !== 'none') props.highlight = true;
  return props;
}

function loadNumbering(ctx) {
  const root = parseXml(ctx.read('word/numbering.xml'));
  const abstracts = new Map();
  for (const an of descendants(root, 'abstractNum')) {
    const id = an.attrs.abstractNumId;
    const levels = new Map();
    for (const lvl of kids(an, 'lvl')) {
      const ilvl = Number(lvl.attrs.ilvl ?? 0);
      const fmt = val(lvl, 'numFmt') || 'decimal';
      levels.set(ilvl, {
        ordered: fmt !== 'bullet', fmt, start: Number(val(lvl, 'start') ?? 1), text: val(lvl, 'lvlText') || '',
      });
    }
    abstracts.set(id, levels);
  }
  for (const num of descendants(root, 'num')) {
    const id = num.attrs.numId;
    const aid = val(num, 'abstractNumId');
    const levels = new Map(abstracts.get(aid) || []);
    for (const override of kids(num, 'lvlOverride')) {
      const lvl = kids(override, 'lvl')[0];
      const ilvl = Number(override.attrs.ilvl ?? 0);
      const prev = levels.get(ilvl) || { ordered: true, start: 1 };
      const startOverride = Number(val(override, 'startOverride'));
      const start = Number.isFinite(startOverride) ? startOverride : prev.start;
      const fmt = lvl ? (val(lvl, 'numFmt') || 'decimal') : (prev.fmt || 'decimal');
      const text = lvl ? (val(lvl, 'lvlText') || prev.text || '') : (prev.text || '');
      levels.set(ilvl, { ordered: fmt !== 'bullet', fmt, start, text });
    }
    ctx.nums.set(id, levels);
  }
}

function loadRels(ctx) {
  const root = parseXml(ctx.read('word/_rels/document.xml.rels'));
  for (const rel of descendants(root, 'Relationship')) {
    ctx.rels.set(rel.attrs.Id, { target: rel.attrs.Target || '', external: rel.attrs.TargetMode === 'External' });
  }
}

function loadNotes(ctx) {
  for (const [part, kind] of [['word/footnotes.xml', 'footnote'], ['word/endnotes.xml', 'endnote']]) {
    const root = parseXml(ctx.read(part));
    for (const note of descendants(root, kind)) {
      const type = note.attrs.type || 'normal';
      if (type !== 'normal') continue; // separator / continuationSeparator
      ctx.noteDefs.set(`${kind}:${note.attrs.id}`, blockNodes(note.children || [], ctx));
    }
  }
}

function loadComments(ctx) {
  const root = parseXml(ctx.read('word/comments.xml'));
  for (const c of descendants(root, 'comment')) {
    const id = c.attrs.id;
    const author = c.attrs.author || 'Unknown';
    const at = c.attrs.date || '';
    const paras = kids(c, 'p').map((p) => inlineOf(p, ctx));
    const aside = el('aside', { 'data-thread': '' }, paras.map((nodes, i) => {
      if (i === 0) {
        const attrs = { 'data-author': author };
        const date = canonicalDate(at);
        if (date) attrs['data-at'] = date;
        return el('p', attrs, nodes);
      }
      // A reply carries its author as an italic lead-in run (`ken: `), because a
      // Word comment thread is flat: that run is attribution, not emphasis.
      const lead = nodes[0];
      const match = lead?.type === 'element' && lead.name === 'em'
        && /^([^:]{1,80}):\s*$/.exec(textOf(lead));
      if (match) {
        let rest = nodes.slice(1);
        // Older exports italicised the whole reply; that emphasis was the reply
        // marker, not the author's, so it unwraps.
        if (rest.length === 1 && rest[0]?.name === 'em') rest = rest[0].children;
        if (rest[0]?.type === 'text' && !rest[0].mode) rest[0] = { ...rest[0], text: ` ${rest[0].text}` };
        return el('p', { 'data-author': match[1].trim() }, rest);
      }
      return el('p', { 'data-author': author }, nodes);
    }));
    ctx.comments.set(id, { aside });
  }
}

const isBold = (rPr) => has(rPr, 'b') && !off(kid(rPr, 'b'));
const isItalic = (rPr) => has(rPr, 'i') && !off(kid(rPr, 'i'));

function drawingToImg(drawing, ctx) {
  const blip = firstDeep(drawing, 'blip');
  const rel = blip ? ctx.rels.get(blip.attrs.embed) : null;
  const extent = firstDeep(drawing, 'extent');
  const attrs = {};
  let src = '';
  if (rel) {
    const name = `word/${rel.target.replace(/^\.\//, '')}`;
    const bytes = ctx.files.get(name);
    if (bytes) {
      const ext = (name.split('.').pop() || '').toLowerCase();
      if (!ctx.media.has(name)) {
        ctx.media.set(name, `data:${MIME[ext] || 'application/octet-stream'};base64,${base64(bytes)}`);
      }
      src = ctx.media.get(name);
    }
  }
  if (!src) return null;
  if (extent) {
    const w = Math.round(Number(extent.attrs.cx || 0) / 9525);
    const h = Math.round(Number(extent.attrs.cy || 0) / 9525);
    if (w > 0) attrs.width = String(w);
    if (h > 0) attrs.height = String(h);
  }
  const docPr = firstDeep(drawing, 'docPr');
  attrs.src = src;
  attrs.alt = docPr?.attrs.descr || docPr?.attrs.name || '';
  return el('img', attrs);
}

function wrapInline(nodes, style) {
  // A `commentReference` run has a superscript character style but no text: an
  // empty `<sup></sup>` is not content and would survive into the document.
  if (!nodes.length) return [];
  let out = nodes;
  if (style.highlight) out = [el('mark', {}, out)];
  if (style.strike) out = [el('s', {}, out)];
  if (style.underline) out = [el('u', {}, out)];
  if (style.italic) out = [el('em', {}, out)];
  if (style.bold) out = [el('strong', {}, out)];
  if (style.vert === 'superscript') out = [el('sup', {}, out)];
  if (style.vert === 'subscript') out = [el('sub', {}, out)];
  if (style.mono) out = [el('code', {}, out)];
  return out;
}

/** `[n]` at the reference, with a link to the note body in the Notes section. */
function noteMarker(kind, id, ctx) {
  const key = `${kind}:${id}`;
  let num = ctx.noteNumber.get(key);
  if (!num) {
    num = ctx.notes.length + 1;
    ctx.noteNumber.set(key, num);
    ctx.notes.push({ num, nodes: ctx.noteDefs.get(key) || [] });
  }
  return el('sup', {}, [el('a', { href: `#fn-${num}` }, [textNode(`[${num}]`)])]);
}

function runNodes(run, ctx, base = {}) {
  const rPr = kid(run, 'rPr');
  const rStyle = val(rPr, 'rStyle') || '';
  const charStyle = ctx.charStyles.get(rStyle) || {};
  const own = runPropsOf(rPr);
  const style = {
    ...base,
    ...charStyle,
    ...own,
    bold: base.bold || charStyle.bold || own.bold || false,
    italic: base.italic || charStyle.italic || own.italic || false,
    underline: base.underline || charStyle.underline || own.underline || false,
    strike: base.strike || charStyle.strike || own.strike || false,
    vert: own.vert || charStyle.vert || '',
    mono: base.mono || charStyle.mono || own.mono || rStyle === 'NeodocCode' || false,
    highlight: base.highlight || charStyle.highlight || own.highlight || false,
  };
  // A hyperlink's colour/underline are the reader's affordance, not document
  // emphasis: `<a><u>text</u></a>` is not what the author wrote.
  if (rStyle === 'Hyperlink') { style.link = true; style.underline = false; style.mono = false; }

  const out = [];
  for (const c of run.children || []) {
    if (c.type === 'text') { if (c.text) out.push(textNode(c.text)); continue; }
    if (c.type !== 'element') continue;
    switch (c.name) {
      case 't': case 'delText': {
        const text = textOf(c);
        if (text) out.push(textNode(text));
        break;
      }
      case 'tab': out.push(textNode('\t')); break;
      case 'br': out.push(el('br', {}, [])); break;
      case 'drawing': case 'pict': {
        // Google Docs draws its "insert horizontal line" as a VML rect with
        // `o:hr`, not as a paragraph border; that is an `<hr>`, not an image.
        const rect = c.name === 'pict' ? firstDeep(c, 'rect') : null;
        if (rect && /^(?:t(?:rue)?|1)$/i.test(String(rect.attrs.hr || ''))) {
          out.push(el('hr', {}, []));
          break;
        }
        const img = drawingToImg(c, ctx);
        if (img) out.push(img);
        else ctx.warnings.push('an embedded image could not be resolved and is missing');
        break;
      }
      case 'noBreakHyphen': out.push(textNode('-')); break;
      case 'softHyphen': out.push(textNode('\u00ad')); break;
      case 'sym': {
        // Wingdings and Symbol glyphs are font-encoded, not Unicode. The common
        // list bullets have an unambiguous mapping; anything else is reported.
        const code = parseInt(String(c.attrs.char || ''), 16);
        const map = { 0xf0b7: '\u2022', 0xf0a7: '\u25aa', 0xf0d8: '\u27a2', 0xb7: '\u00b7' };
        if (map[code]) out.push(textNode(map[code]));
        else if (!ctx.symWarned) { ctx.symWarned = true; ctx.warn(`symbol character 0x${code.toString(16)} is not imported`); }
        break;
      }
      case 'AlternateContent': {
        const pick = (c.children || []).find((x) => x.name === 'Fallback')
          || (c.children || []).find((x) => x.name === 'Choice');
        if (pick) out.push(...inlineChildren(pick, ctx, base));
        break;
      }
      case 'footnoteReference': out.push(noteMarker('footnote', c.attrs.id, ctx)); break;
      case 'endnoteReference': out.push(noteMarker('endnote', c.attrs.id, ctx)); break;
      default: break;
    }
  }
  return wrapInline(out, style);
}

/** Text of a code block: `w:br` nodes are the line breaks the author wrote. */
function codeText(node) {
  let out = '';
  const walk = (n) => {
    if (n.type === 'text') { out += n.text; return; }
    if (n.type !== 'element') return;
    if (n.name === 'br') { out += '\n'; return; }
    (n.children || []).forEach(walk);
  };
  walk(node);
  return out;
}

function inlineOf(p, ctx, base = {}) {
  const out = [];
  const open = new Map();
  const append = (nodes) => out.push(...nodes);
  for (const c of p.children || []) {
    if (c.type === 'text') { if (c.text.trim()) append([textNode(c.text)]); continue; }
    if (c.type !== 'element') continue;
    switch (c.name) {
      case 'r': append(runNodes(c, ctx, base)); break;
      case 'hyperlink': {
        const rel = ctx.rels.get(c.attrs.id);
        const nodes = inlineChildren(c, ctx, base);
        if (rel && /^https?:|^mailto:/i.test(rel.target)) append([el('a', { href: rel.target }, nodes)]);
        else append(nodes);
        break;
      }
      case 'ins': case 'del': {
        const attrs = {};
        if (c.attrs.author) attrs['data-author'] = c.attrs.author;
        const at = canonicalDate(c.attrs.date);
        if (at) attrs['data-at'] = at;
        append([el(c.name, attrs, inlineChildren(c, ctx, { ...base, [c.name]: true }))]);
        break;
      }
      case 'footnoteReference': case 'endnoteReference':
        out.push(noteMarker(c.name === 'footnoteReference' ? 'footnote' : 'endnote', c.attrs.id, ctx));
        break;
      case 'commentReference': {
        // A LibreOffice export anchors a comment with only a reference run.
        if (!ctx.commentIds.has(c.attrs.id)) {
          ctx.commentFor(c.attrs.id);
          ctx.warn(`comment ${c.attrs.id} has no text range; kept as a document note`);
        }
        break;
      }
      case 'commentRangeStart': open.set(c.attrs.id, out.length); break;
      case 'commentRangeEnd': {
        const start = open.get(c.attrs.id);
        if (start !== undefined) {
          const id = ctx.commentFor(c.attrs.id);
          const wrapped = el('mark', { 'data-c': id }, out.splice(start));
          out.push(wrapped);
          open.delete(c.attrs.id);
        }
        break;
      }
      case 'sdt': case 'sdtContent': case 'smartTag': case 'fldSimple':
        append(inlineChildren(c, ctx, base));
        break;
      default: append(inlineChildren(c, ctx, base));
    }
  }
  return out;
}

function inlineChildren(node, ctx, base) {
  const out = [];
  for (const c of node.children || []) {
    if (c.type === 'text') { if (c.text.trim()) out.push(textNode(c.text)); continue; }
    if (c.type !== 'element') continue;
    if (c.name === 'r') out.push(...runNodes(c, ctx, base));
    else if (c.name === 'hyperlink') {
      const rel = ctx.rels.get(c.attrs.id);
      const nodes = inlineChildren(c, ctx, base);
      if (rel && /^https?:|^mailto:/i.test(rel.target)) out.push(el('a', { href: rel.target }, nodes));
      else out.push(...nodes);
    } else out.push(...inlineChildren(c, ctx, base));
  }
  return out;
}

/** One `w:p` → a block node (or null for an empty paragraph). */
function paragraphNode(p, ctx) {
  const pPr = kid(p, 'pPr');
  const styleId = val(pPr, 'pStyle') || '';
  const styleName = ctx.styles.get(styleId) || styleId;
  const cls = classifyStyle(ctx, styleId);
  const JC = { end: 'right', right: 'right', center: 'center', start: 'left', left: 'left' };
  const jc = JC[val(pPr, 'jc') || ''];
  const align = jc && jc !== 'left' ? { 'data-align': jc } : {};

  if (!textOf(p).trim() && kids(pPr, 'pBdr').length) return el('hr', {}, []);
  // A symbol has no `w:t`, so the paragraph's *content* decides emptiness: a
  // Wingdings bullet is a character even though the XML holds no text run.
  const content = trimEdgeBreaks(inlineOf(p, ctx));
  const meaningful = content.some((c) => (c.type === 'text' ? c.text.trim() !== '' : true));
  if (!meaningful && !textOf(p).trim()) return null;

  if (cls.heading) return el(`h${cls.heading}`, {}, unwrapUniform(content));
  if (cls.title) return el('h1', {}, unwrapUniform(content));
  if (cls.pre || styleId === 'NeodocCode') return el('pre', {}, content);
  const numPr = kid(pPr, 'numPr');
  if (numPr) {
    return { type: 'list-item', content, numId: val(numPr, 'numId'), ilvl: Number(val(numPr, 'ilvl') ?? 0) };
  }
  if (cls.quote) return el('blockquote', {}, [el('p', align, content)]);
  if (cls.caption) return el('figcaption', {}, unwrapUniform(content));
  const onlyImage = content.length > 0
    && content.every((c) => (c.type === 'text' ? !c.text.trim() : c.type === 'element' && c.name === 'img'))
    && content.some((c) => c.name === 'img');
  if (onlyImage) return el('figure', {}, content);
  return el('p', align, content);
}

/** A `<th>` is bold already: the exporter's bold runs must not become `<strong>`. */
function unwrapBold(nodes) {
  const out = [];
  for (const n of nodes || []) {
    if (n.type === 'element' && n.name === 'strong') out.push(...unwrapBold(n.children));
    else if (n.type === 'element') out.push({ ...n, children: unwrapBold(n.children) });
    else out.push(n);
  }
  return out;
}

/** A `<br>` at the very edge of a paragraph carries nothing in any consumer;
 * producers emit them as run noise at heading and list-paragraph edges. */
function trimEdgeBreaks(nodes) {
  const out = [...nodes];
  while (out.length && out[0].type === 'element' && out[0].name === 'br') out.shift();
  while (out.length && out[out.length - 1].type === 'element' && out[out.length - 1].name === 'br') out.pop();
  return out;
}

/** A heading or caption whose every run is bold/italic is the paragraph style
 * talking, not emphasis (Google Docs restyles whole headings this way). */
function unwrapUniform(nodes) {
  if (!nodes.length || !nodes.every((n) => n.type === 'element' && (n.name === 'strong' || n.name === 'em'))) return nodes;
  const flat = (ns) => ns.flatMap((n) => (n.type === 'element' && (n.name === 'strong' || n.name === 'em') ? flat(n.children) : [n]));
  return flat(nodes);
}

function cellContent(tc, ctx) {
  const blocks = blockNodes(tc.children || [], ctx);
  // Alignment is a property of the cell in Neodoc: lifting it from the paragraphs
  // keeps `<td data-align="center">€</td>` inline-shaped instead of turning every
  // aligned cell into `<td><p data-align="center">…</p></td>`.
  const aligns = blocks.map((b) => (b.type === 'element' ? b.attrs?.['data-align'] : undefined)).filter(Boolean);
  const align = aligns.length && aligns.every((a) => a === aligns[0]) ? aligns[0] : '';
  // A single paragraph becomes inline content: that is the shape `neodoc` uses for
  // `td`/`th`, and it keeps the cell's text on one canonical line. Anything else
  // (two paragraphs, a list, a nested table) stays a block sequence — filtering
  // paragraphs out by name used to delete a nested table silently.
  const content = blocks.length === 1 && blocks[0].name === 'p' ? blocks[0].children : blocks;
  return { content, align };
}

function tableNode(tbl, ctx) {
  const grid = [];
  const rowsMeta = [];
  for (const tr of kids(tbl, 'tr')) {
    const header = has(kid(tr, 'trPr') || { children: [] }, 'tblHeader');
    const r = grid.length;
    grid[r] = [];
    rowsMeta.push(header);
    let c = 0;
    for (const tc of kids(tr, 'tc')) {
      while (grid[r][c] !== undefined) c += 1;
      const tcPr = kid(tc, 'tcPr');
      const colspan = Math.max(1, Math.min(1000, Number(val(tcPr, 'gridSpan') || 1)));
      const vMerge = kid(tcPr, 'vMerge');
      const cont = !!vMerge && (vMerge.attrs.val || 'continue') !== 'restart';
      if (cont) {
        const above = grid[r - 1]?.[c];
        if (above && !above.cont) {
          above.rowspan += 1;
          for (let dc = 0; dc < colspan; dc++) grid[r][c + dc] = { cont: true };
          c += colspan;
          continue;
        }
      }
      const attrs = {};
      if (colspan > 1) attrs.colspan = String(colspan);
      const JC = { end: 'right', right: 'right', center: 'center' };
      const jc = JC[val(tcPr, 'jc') || ''];
      if (jc) attrs['data-align'] = jc;
      // A shaded cell is the header marker the writer uses (and the one Word's
      // table styles use); without it a `<th>` would come back as a bold `<td>`.
      const shaded = String(kid(tcPr, 'shd')?.attrs.fill || '').toUpperCase() === 'D9D9D9';
      const tag = header || shaded ? 'th' : 'td';
      const { content, align } = cellContent(tc, ctx);
      if (align && !attrs['data-align']) attrs['data-align'] = align;
      const slot = { tag, attrs, content: tag === 'th' ? unwrapBold(content) : content, colspan, rowspan: 1 };
      grid[r][c] = slot;
      c += colspan;
    }
  }

  const rows = normalizeRows(grid.map((slots, r) => {
    const cells = [];
    for (const slot of slots) {
      if (!slot || slot.cont) continue;
      const attrs = { ...slot.attrs };
      if (slot.rowspan > 1) attrs.rowspan = String(slot.rowspan);
      cells.push(el(slot.tag, attrs, slot.content));
    }
    void rowsMeta[r];
    return el('tr', {}, cells);
  }));
  return el('table', {}, [el('tbody', {}, rows)]);
}

function makeList(numId, ilvl, ctx) {
  const level = ctx.nums.get(numId)?.get(ilvl);
  const ordered = level ? level.ordered : true;
  const attrs = {};
  if (ordered && level?.start && level.start !== 1) attrs.start = String(level.start);
  // The vocabulary counts in decimals; a roman/alpha/hierarchical list is a
  // numbering *style*, which is presentation. Say so once per list.
  if (ordered && level?.fmt && !['decimal', 'decimalZero'].includes(level.fmt) && !ctx.numWarned?.has(numId)) {
    (ctx.numWarned ??= new Set()).add(numId);
    ctx.warnings.push(`list numbering "${level.fmt}" becomes decimal (the format has one counter style)`);
  }
  // `%1.` is one number; `%1.%2.` and `NEW-%1-FORMAT` are labels this document
  // model cannot compose (a level is one counter with one style).
  const label = level?.text || '';
  const simple = /^%\d+[.)]?$/.test(label);
  if (ordered && label && !simple && !ctx.labelWarned?.has(numId)) {
    (ctx.labelWarned ??= new Set()).add(numId);
    ctx.warnings.push(`list label "${label}" becomes one number per level`);
  }
  return el(ordered ? 'ol' : 'ul', attrs, []);
}

/** Body children → blocks, grouping numbering paragraphs into nested lists. */
function blockNodes(nodes, ctx) {
  const out = [];
  const stack = [];
  let pre = null;

  const resetLists = () => { stack.length = 0; };
  const flushPre = () => { if (pre) { out.push(pre); pre = null; } };

  const addListItem = (item) => {
    let level = Math.max(0, Math.min(8, item.ilvl || 0));
    if (level > stack.length) level = stack.length;
    while (stack.length > level + 1) stack.pop();
    if (stack.length === level + 1 && stack[level].numId !== item.numId) {
      // A different numbering instance at the same depth starts a new list.
      stack.length = level;
    }
    if (stack.length <= level) {
      const list = makeList(item.numId, level, ctx);
      const parent = stack[stack.length - 1];
      if (parent) {
        const li = parent.list.children[parent.list.children.length - 1];
        (li ? li.children : parent.list.children).push(list);
      } else out.push(list);
      stack.push({ numId: item.numId, list });
    }
    const list = stack[stack.length - 1].list;
    // Word has no checkbox list: the writer emits the ballot glyph as text, so
    // the reader recognises it and restores `data-checked` instead of a glyph.
    let content = item.content;
    const first = content.findIndex((c) => c.type === 'text' && c.text.trim());
    let checked = null;
    if (first !== -1) {
      const text = content[first].text;
      const m = /^\s*([\u2610\u2611\u2612])\s*/.exec(text);
      if (m) {
        checked = m[1] === '\u2611' ? 'true' : 'false';
        const trimmed = text.slice(m[0].length);
        content = content.slice();
        content[first] = { ...content[first], text: trimmed };
        if (!trimmed) content.splice(first, 1);
      }
    }
    list.children.push(el('li', checked ? { 'data-checked': checked } : {}, content));
  };

  for (const node of nodes) {
    if (node.type === 'text') {
      if (node.text.trim()) { flushPre(); resetLists(); out.push(el('p', {}, [textNode(node.text.trim())])); }
      continue;
    }
    if (node.type !== 'element') continue;
    switch (node.name) {
      case 'p': {
        const block = paragraphNode(node, ctx);
        if (!block) continue;
        if (block.type === 'list-item') { flushPre(); addListItem(block); continue; }
        resetLists();
        if (block.name === 'pre') {
          // Consecutive code paragraphs are one code block: one text node, so the
          // whitespace model cannot merge them with a space.
          if (!pre) pre = el('pre', {}, [{ type: 'text', text: '', mode: 'pre' }]);
          const text = codeText(block);
          const node = pre.children[0];
          node.text += `${node.text ? '\n' : ''}${text}`;
          continue;
        }
        flushPre();
        out.push(block);
        break;
      }
      case 'tbl': flushPre(); resetLists(); out.push(tableNode(node, ctx)); break;
      case 'sdt': case 'sdtContent': flushPre(); resetLists(); out.push(...blockNodes(node.children || [], ctx)); break;
      case 'AlternateContent': {
        // mc:Choice and mc:Fallback carry the same object twice; the fallback is
        // the representation every consumer can read. Take exactly one.
        const pick = (node.children || []).find((c) => c.name === 'Fallback')
          || (node.children || []).find((c) => c.name === 'Choice');
        flushPre(); resetLists();
        if (pick) out.push(...blockNodes(pick.children || [], ctx));
        break;
      }
      case 'ins': case 'del': {
        // A paragraph-level revision wraps whole paragraphs. The model's marks are
        // inline, so the change mark goes inside each block instead of vanishing.
        flushPre(); resetLists();
        const attrs = {};
        if (node.attrs.author) attrs['data-author'] = node.attrs.author;
        const at = canonicalDate(node.attrs.date);
        if (at) attrs['data-at'] = at;
        for (const block of blockNodes(node.children || [], ctx)) {
          if (block.type === 'element' && (block.name === 'p' || /^h[1-6]$/.test(block.name))) {
            block.children = [el(node.name, attrs, block.children)];
            out.push(block);
          } else {
            ctx.warn(`a tracked change around <${block.name}> is imported as plain content`);
            out.push(block);
          }
        }
        break;
      }
      case 'sectPr': break;
      default: break;
    }
  }
  flushPre();
  return out;
}

/** .docx bytes → `{ nodes, title, warnings }`. */
export async function fromDocx(bytes, opts = {}) {
  const warnings = [];
  const files = await unzip(bytes, warnings);
  const ctx = new Ctx(files, warnings);
  loadStyles(ctx);
  loadNumbering(ctx);
  loadRels(ctx);
  loadComments(ctx);
  loadNotes(ctx);

  const documentXml = ctx.read('word/document.xml');
  const doc = parseXml(documentXml);
  const body = firstDeep(doc, 'body');
  if (!body) throw new Error('not a Word document (no word/document.xml body)');

  // Page furniture and embedded objects have no place in a flowing document; say
  // what is not coming across instead of returning a document that looks complete.
  const furniture = [];
  for (const name of ctx.files.keys()) {
    const m = /^word\/(header|footer)\d*\.xml$/.exec(name);
    if (!m) continue;
    const part = parseXml(ctx.read(name));
    const plain = (n) => {
      if (n.type === 'text') return n.text;
      if (n.type === 'element' && (n.name === 'tab' || n.name === 'ptab')) return ' ';
      return (n.children || []).map(plain).join('');
    };
    const paras = [];
    (function walk(n) {
      if (n.name === 'p') {
        const t = plain(n).replace(/\s+/g, ' ').trim();
        if (t) paras.push(t);
        return;
      }
      for (const c of n.children || []) if (c.type === 'element') walk(c);
    })(part);
    if (paras.length) {
      const text = paras.join(' / ');
      furniture.push(`${m[1]}: ${text.slice(0, 100)}${text.length > 100 ? '…' : ''}`);
    }
  }
  if (furniture.length) {
    ctx.warn(`headers and footers are not imported (${furniture.slice(0, 2).join('; ')}${furniture.length > 2 ? `; +${furniture.length - 2} more` : ''})`);
  }
  // Two full-document scans for fields, on a tree that can be megabytes. The raw
  // XML is already in memory; ask it first, so a fieldless document pays nothing.
  const fields = new Set();
  if (/<w:(?:instrText|fldSimple)[\s>]/.test(documentXml)) {
    for (const n of descendants(doc, 'instrText')) {
      const code = String(textOf(n)).trim().split(/\s+/)[0];
      if (code) fields.add(code);
    }
    for (const n of descendants(doc, 'fldSimple')) {
      const code = String(n.attrs?.instr || '').trim().split(/\s+/)[0];
      if (code) fields.add(code);
    }
  }
  if (fields.size) {
    ctx.warn(`fields keep their computed text; instructions are not kept (${[...fields].slice(0, 4).join(', ')})`);
  }
  const embedded = [...ctx.files.keys()].filter((name) => name.startsWith('word/embeddings/'));
  if (embedded.length) {
    ctx.warn(`${embedded.length} embedded object${embedded.length === 1 ? '' : 's'} not imported (no representation): ${embedded[0].split('/').pop()}`);
  }

  const nodes = blockNodes(body.children || [], ctx).filter(Boolean);
  // A Word caption is the paragraph after its picture; re-attach it so the
  // document has the `figure > figcaption` shape it was written in.
  for (let i = nodes.length - 1; i > 0; i--) {
    if (nodes[i].name === 'figcaption' && nodes[i - 1].name === 'figure') {
      nodes[i - 1].children.push(nodes.splice(i, 1)[0]);
    }
  }

  // A range that never closed (or an id we never met) still has text: keep it.
  for (const id of ctx.comments.keys()) {
    if (!ctx.commentIds.has(id)) {
      ctx.commentFor(id);
      ctx.warn(`comment ${id} spans paragraphs or has no reference; kept as a document note`);
    }
  }
  nodes.push(...ctx.asides);
  if (ctx.notes.length) {
    const items = ctx.notes.map(({ num, nodes: kids }) => {
      const simple = kids.length === 1 && kids[0].name === 'p';
      return el('li', { id: `fn-${num}` }, simple ? kids[0].children : kids);
    });
    nodes.push(el('section', { 'data-title': 'Notes' }, [el('ol', {}, items)]));
  }

  const core = parseXml(ctx.read('docProps/core.xml'));
  const title = textOf(firstDeep(core, 'title') || { children: [] }).trim()
    || textOf(nodes.find((n) => n.type === 'element' && /^h[1-6]$/.test(n.name)) || { children: [] }).trim()
    || (opts.fallbackTitle || 'Untitled');

  return { nodes, title, warnings };
}
