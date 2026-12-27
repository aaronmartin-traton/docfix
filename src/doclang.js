// DocLang projection of an existing .docx (docs/research/docling-doclang.md, spec
// doclang-project/doclang v0.x). The .docx stays canonical; this projection is
// what an agent or a model reads and addresses. Paragraphs become `<text>`
// (or `<heading level>`) elements; each carries a `<thread thread_id="N"/>` in
// its element head whose id is the paragraph id the editor takes (`w14:paraId`
// when present and unique, otherwise `#n`). Cell position, style, bookmarks and
// lock reasons live in the element head as `<label>`/`<custom>` so no payload
// text is fabricated. Projections are never written back — `src/word-edit.js`
// owns mutation, and `neodoc word verify` owns the verdict.
//
// ponytail: one projection, no options; extend when a real document needs
// pictures, formulas or page geometry in the projection.

import { openWord, outline } from './word-model.js';

const XML_INVALID = new RegExp('[\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\u007F]', 'g');
const esc = (s) => String(s).replace(XML_INVALID, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const escA = (s) => esc(s).replace(/"/g, '&quot;');

// Positional ids (`#n`) collide with hex paraIds, so threads use the position
// offset by a base above the whole paraId range (MS-DOCX cap: below
// 0x80000000), keeping thread ids unique across both id shapes.
const THREAD_POSITION_BASE = 0x80000000;

const LOCKS = {
  'field result': 'field',
  'tracked insertion': 'tracked',
  'tracked deletion': 'tracked',
};

/** The thread id of a paragraph: the editor's own paragraph id, `>`-free and integer-only. */
function threadId(p) {
  const m = /^#(\d+)$/.exec(p.id);
  if (m) return THREAD_POSITION_BASE + Number(m[1]);
  const hex = parseInt(p.id, 16);
  if (/^[0-9A-Fa-f]{8}$/.test(p.id) && hex > 0 && hex < 0x80000000) return hex;
  throw new Error(`paragraph id "${p.id}" is neither a position nor a usable paraId`);
}

/** Element head: thread id first (addressing), then facts as label/custom. */
function head(p, depth) {
  const pad = '  '.repeat(depth);
  const parts = [`${pad}    <thread thread_id="${threadId(p)}"/>`];
  if (p.heading !== undefined) parts.push(`${pad}    <label value="heading"/>`);
  else if (p.style && p.style !== 'Normal') parts.push(`${pad}    <label value="${escA(p.style)}"/>`);
  if (p.list) parts.push(`${pad}    <label value="list ${escA(p.list.numId)}/${p.list.level}"/>`);
  if (p.cell) parts.push(`${pad}    <label value="cell ${p.cell.table}.${p.cell.row}.${p.cell.column}"/>`);
  const facts = [];
  for (const b of p.bookmarks ?? []) facts.push(`<bookmark name="${escA(b)}"/>`);
  for (const c of p.control ? [p.control] : []) facts.push(`<control bound="${!!c.bound}" locked="${!!c.locked}"/>`);
  for (const l of p.locked ?? []) facts.push(`<locked why="${escA(LOCKS[l.why] ?? 'markup')}"/>`);
  if (facts.length) parts.push(`${pad}    <custom>${facts.join('')}</custom>`);
  return parts.join('\n');
}

function element(p, depth) {
  const pad = '  '.repeat(depth);
  const tag = p.heading !== undefined && p.list === undefined ? `heading level="${p.heading}"` : 'text';
  const body = esc(p.text).trim();
  return `${pad}  <${tag}>\n${head(p, depth)}\n${pad}    ${body}\n${pad}  </${tag}>`;
}

/**
 * Project a .docx to a DocLang instance (XML text). `doc` may be an already
 * opened package from `openWord` or raw bytes. Headless output: no `<head>`,
 * no geometry — the source document is the archive's `source` part.
 */
export function toDoclang(docOrBytes) {
  const doc = typeof docOrBytes === 'object' && docOrBytes.paragraphs ? docOrBytes : null;
  return docOrBytes === null || docOrBytes === undefined
    ? Promise.reject(new TypeError('toDoclang needs a package or bytes'))
    : (doc ? Promise.resolve(doc) : openWord(docOrBytes)).then((opened) => {
      const view = outline(opened);
      const lines = ['<doclang version="0.7">'];
      for (const p of view.paragraphs) lines.push(element(p, 0));
      lines.push('</doclang>');
      return { xml: `${lines.join('\n')}\n`, revision: view.revision, warnings: view.warnings };
    });
}

/**
 * Map DocLang thread ids back to editor ops. A model emits, per edit, the
 * thread id it means and the same fields `src/word-edit.js` takes; this builds
 * that request body. Anything else is the host's job.
 */
export function editsFromThreads(request) {
  const { author, edits, revision, mode, date, protect } = request;
  return {
    revision,
    author,
    ...(mode ? { mode } : {}),
    ...(date ? { date } : {}),
    ...(protect ? { protect } : {}),
    edits: edits.map((e) => ({
      op: e.op,
      id: idFromThread(e.thread),
      ...Object.fromEntries(Object.entries(e).filter(([k]) => !['op', 'thread'].includes(k))),
    })),
  };
}

/** The inverse of `threadId`: a thread back to the editor's paragraph id. */
export function idFromThread(thread) {
  const n = Number(thread);
  if (!Number.isSafeInteger(n) || n <= 0) throw new TypeError(`thread "${thread}" is not a positive integer`);
  if (n >= THREAD_POSITION_BASE) return `#${n - THREAD_POSITION_BASE}`;
  const hex = n.toString(16).toUpperCase().padStart(8, '0');
  return hex;
}
