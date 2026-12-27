// Surgical edits to an existing .docx (docs/WORD-EDITING.md).
//
// Edits become replacements of character ranges in the main part. The rules are
// conservative on purpose: whatever another system may use to identify content
// (bookmarks, content controls, field results) is refused, not worked around.
//
// Every batch is built as tracked changes, even in direct mode, because that form
// can be checked: rejecting the new revisions must give back the original.

import { child, escapeAttribute, escapeText } from './xml-span.js';
import { openWord, protectionOf, rawIndex } from './word-model.js';
import { compareMain } from './word-verify.js';

const OPS = {
  replace_text: ['id', 'find', 'replace'],
  set_text: ['id', 'expect', 'text'],
  insert_paragraph: ['id', 'text'],
  delete_paragraph: ['id', 'expect'],
};
const OPTIONAL = { replace_text: ['occurrence'], insert_paragraph: ['position', 'like'] };

class Refusal extends Error {
  constructor(code, message) { super(message); this.code = code; }
}
const refuse = (code, message) => { throw new Refusal(code, message); };

// ------------------------------------------------------------------ text edits

const TOKENS = /\d+(?:[.,]\d+)*|[\p{L}\p{N}_]+|\s+|[^\p{L}\p{N}_\s]/gu;

/** Shrink a replacement to the words that differ, so a reviewer sees only those. */
function narrow(before, after, from) {
  const a = before.match(TOKENS) ?? [];
  const b = after.match(TOKENS) ?? [];
  let head = 0;
  while (head < a.length && head < b.length && a[head] === b[head]) head++;
  let tail = 0;
  while (tail < a.length - head && tail < b.length - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++;
  const start = from + a.slice(0, head).join('').length;
  return { from: start, to: start + a.slice(head, a.length - tail).join('').length, insert: b.slice(head, b.length - tail).join('') };
}

function checkText(text, field) {
  if (/[\u0000-\u001f\ufffc\ufffe\uffff]/.test(text) || /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/.test(text)) {
    refuse('bad_text', `"${field}" contains a tab, line break or control character; use insert_paragraph for a new line`);
  }
}

function occurrences(text, find) {
  const at = [];
  for (let i = text.indexOf(find); i >= 0; i = text.indexOf(find, i + 1)) at.push(i);
  return at;
}

/** Resolve a text range to editable `w:t` pieces: `[{item, from, to, insert}]`, offsets local to the item. */
function locate(p, { from, to, insert }) {
  if (from === to) {
    const open = p.items.filter((i) => i.kind === 'text' && !i.lock && i.from <= from && from <= i.to);
    const item = open.find((i) => i.from < from) ?? open[0];
    if (item) return [{ item, from: from - item.from, to: from - item.from, insert }];
    if (!p.items.every((i) => /^w:bookmark/.test(i.what ?? ''))) refuse('locked', 'there is no editable text at this position');
    return [];
  }
  const inside = p.items.map((item, index) => ({ item, index })).filter(({ item }) => item.to > item.from && item.from < to && item.to > from);
  for (const { item } of inside) {
    if (item.lock) refuse('locked', `the change touches a ${item.lock}`);
    if (item.kind !== 'text') refuse('locked', `the change spans a tab, break or object (${item.what})`);
  }
  const between = p.items.slice(inside[0].index, inside[inside.length - 1].index + 1);
  const anchor = between.find((i) => i.kind !== 'text');
  if (anchor) refuse('anchor', `the change crosses ${anchor.what}; edit the text on each side separately`);
  if (inside.some(({ item }) => item.run.parent !== inside[0].item.run.parent)) refuse('anchor', 'the change crosses the edge of a hyperlink; edit each side separately');
  return inside.map(({ item }, n) => ({
    item,
    from: Math.max(0, from - item.from),
    to: Math.min(item.to, to) - item.from,
    insert: n === 0 ? insert : '',
  }));
}

// --------------------------------------------------------------------- output

const textTag = (raw, name = 'w:t') => (raw ? `<${name}${/^[ \t\r\n]|[ \t\r\n]$/.test(raw) ? ' xml:space="preserve"' : ''}>${raw}</${name}>` : '');

class Writer {
  constructor(doc, { author, date, tracked }) {
    this.doc = doc;
    this.src = doc.src;
    this.tracked = tracked;
    this.who = `w:author="${escapeAttribute(author)}" w:date="${escapeAttribute(date)}"`;
    this.used = new Set(Array.from(doc.src.matchAll(/\bw:id="(\d+)"/g), (m) => Number(m[1])));
    this.next = 0;
    this.paraIds = new Set(Array.from(doc.src.matchAll(/\bw14:paraId="([0-9A-Fa-f]{8})"/g), (m) => parseInt(m[1], 16)));
    this.nextParaId = 0x4e440000;
    this.splices = [];
  }

  raw(node) { return this.src.slice(node.start, node.end); }

  splice(from, to, text) { this.splices.push({ from, to, text, order: this.splices.length }); }

  /** Attributes of a new revision. Ids share one space with bookmarks and comments. */
  revision() {
    do this.next++; while (this.used.has(this.next));
    return `w:id="${this.next}" ${this.who}`;
  }

  /** In a file that uses paragraph ids, one paragraph without an id can make Word renumber the rest. */
  paragraphTag() {
    if (!this.paraIds.size) return '<w:p>';
    do this.nextParaId++; while (this.paraIds.has(this.nextParaId));
    return `<w:p w14:paraId="${this.nextParaId.toString(16).toUpperCase()}">`;
  }

  inserted(content) { return this.tracked ? `<w:ins ${this.revision()}>${content}</w:ins>` : content; }

  /** Rewrite one run, given the cuts in its text nodes. Formatting is copied, never recomputed. */
  run(run, cuts) {
    const open = this.src.slice(run.start, run.openEnd);
    const rPr = child(run, 'w:rPr');
    const props = rPr ? this.raw(rPr) : '';
    const wrap = (content) => (content ? `${open}${props}${content}</w:r>` : '');
    let out = '';
    let kept = '';
    const flush = () => { out += wrap(kept); kept = ''; };
    for (const node of run.children) {
      if (node === rPr) continue;
      const own = cuts.filter((c) => c.item.node === node).sort((a, b) => a.from - b.from);
      if (!own.length) { kept += this.raw(node); continue; }
      const { item } = own[0];
      const piece = (from, to) => this.src.slice(rawIndex(item, from), rawIndex(item, to));
      let at = 0;
      if (!this.tracked) {
        let text = '';
        for (const c of own) { text += piece(at, c.from) + escapeText(c.insert); at = c.to; }
        kept += textTag(text + piece(at, item.to - item.from));
        continue;
      }
      for (const c of own) {
        kept += textTag(piece(at, c.from));
        flush();
        if (c.to > c.from) out += `<w:del ${this.revision()}>${wrap(textTag(piece(c.from, c.to), 'w:delText'))}</w:del>`;
        if (c.insert) out += this.inserted(wrap(textTag(escapeText(c.insert))));
        at = c.to;
      }
      kept += textTag(piece(at, item.to - item.from));
    }
    flush();
    this.splice(run.start, run.end, out);
  }

  /** Text for a paragraph that has none: it takes the paragraph mark's formatting. */
  fill(p, text) {
    const content = this.inserted(`<w:r>${this.markProps(p)}${textTag(escapeText(text))}</w:r>`);
    const { node } = p;
    if (node.openEnd === node.end) this.splice(node.start, node.end, `${this.src.slice(node.start, node.end - 2).trimEnd()}>${content}</w:p>`);
    else this.splice(node.closeStart, node.closeStart, content);
  }

  /** The paragraph mark's run properties, without revision marks. */
  markInner(p) {
    const inner = (child(p.pPr, 'w:rPr')?.children ?? []).filter((c) => !/^w:(?:ins|del|moveFrom|moveTo|rPrChange)$/.test(c.name));
    return inner.map((c) => this.raw(c)).join('');
  }

  markProps(p) { const inner = this.markInner(p); return inner ? `<w:rPr>${inner}</w:rPr>` : ''; }

  paragraph(like, text) {
    const props = (like.pPr?.children ?? []).filter((c) => !/^w:(?:rPr|sectPr|pPrChange)$/.test(c.name)).map((c) => this.raw(c)).join('');
    const mark = `${this.tracked ? `<w:ins ${this.revision()}/>` : ''}${this.markInner(like)}`;
    const pPr = props || mark ? `<w:pPr>${props}${mark ? `<w:rPr>${mark}</w:rPr>` : ''}</w:pPr>` : '';
    const model = like.items.find((i) => i.kind === 'text' && !i.lock && i.to > i.from && i.run.parent === like.node);
    const rPr = model && child(model.run, 'w:rPr');
    const format = rPr ? rPr.children.filter((c) => c.name !== 'w:rPrChange').map((c) => this.raw(c)).join('') : this.markInner(like);
    return `${this.paragraphTag()}${pPr}${this.inserted(`<w:r>${format ? `<w:rPr>${format}</w:rPr>` : ''}${textTag(escapeText(text))}</w:r>`)}</w:p>`;
  }

  remove(p) {
    const { node, pPr } = p;
    if (!this.tracked) { this.splice(node.start, node.end, ''); return; }
    const mark = `<w:del ${this.revision()}/>`;
    const rPr = child(pPr, 'w:rPr');
    if (rPr) this.splice(rPr.start, rPr.end, `<w:rPr>${mark}${this.src.slice(rPr.openEnd, rPr.closeStart)}</w:rPr>`);
    else if (pPr) {
      const before = pPr.children.find((c) => c.name === 'w:pPrChange')?.start ?? pPr.closeStart;
      if (pPr.openEnd === pPr.end) this.splice(pPr.start, pPr.end, `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`);
      else this.splice(before, before, `<w:rPr>${mark}</w:rPr>`);
    } else if (node.openEnd === node.end) this.splice(node.start, node.end, `${this.src.slice(node.start, node.end - 2).trimEnd()}><w:pPr><w:rPr>${mark}</w:rPr></w:pPr></w:p>`);
    else this.splice(node.openEnd, node.openEnd, `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`);
    for (const run of new Set(p.items.map((i) => i.run))) {
      const body = run.children.map((c) => (c.name === 'w:t' ? this.raw(c).replace(/^<w:t\b/, '<w:delText').replace(/<\/w:t\s*>$/, '</w:delText>') : this.raw(c))).join('');
      this.splice(run.start, run.end, `<w:del ${this.revision()}>${this.src.slice(run.start, run.openEnd)}${body}</w:r></w:del>`);
    }
  }

  finish() {
    const sorted = this.splices.sort((a, b) => a.from - b.from || a.order - b.order);
    let out = '';
    let at = 0;
    for (const s of sorted) {
      if (s.from < at) throw new Error('internal error: overlapping edits');
      out += this.src.slice(at, s.from) + s.text;
      at = s.to;
    }
    return out + this.src.slice(at);
  }
}

// ----------------------------------------------------------------------- plan

function checkFields(edit) {
  const required = OPS[edit?.op];
  if (!required) refuse('bad_edit', `unknown op "${edit?.op}"; use ${Object.keys(OPS).join(', ')}`);
  for (const key of required) if (Object.prototype.toString.call(edit[key]) !== '[object String]') refuse('bad_edit', `${edit.op} needs "${key}" as a string`);
  const allowed = new Set(['op', 'allowContentControl', ...required, ...(OPTIONAL[edit.op] ?? [])]);
  const extra = Object.keys(edit).find((key) => !allowed.has(key));
  if (extra) refuse('bad_edit', `${edit.op} does not take "${extra}"`);
}

/** Content-control text may be unlocked one edit at a time, unless Word itself would discard or forbid it. */
function unlock(p, edit) {
  const closed = [p.control, ...p.controls].find((c) => c && (c.bound || c.locked));
  if (edit.allowContentControl && !closed) {
    return { ...p, control: undefined, items: p.items.map((i) => (i.lock?.startsWith('content control') ? { ...i, lock: '' } : i)) };
  }
  if (p.control) refuse('locked', closed ? 'the paragraph is in a content control that is locked or bound to a data store' : 'the paragraph is in a content control; set "allowContentControl": true if that is intended');
  return p;
}

function nextBlock(p) {
  const siblings = p.node.parent.children;
  return siblings.slice(siblings.indexOf(p.node) + 1).find((c) => !/^w:bookmark(?:Start|End)$/.test(c.name));
}

const numberingWarning = 'automatic numbering after this point may shift; update fields in Word and check references';

function plan(doc, edits) {
  const byId = new Map(doc.paragraphs.map((p) => [p.id, p]));
  const find = (id) => byId.get(id) ?? refuse('not_found', `no paragraph "${id}"`);
  const text = new Map();
  const removed = new Set();
  const added = [];
  const warnings = new Set();
  const problems = [];

  edits.forEach((edit, index) => {
    try {
      checkFields(edit);
      const p = unlock(find(edit.id), edit);
      if (edit.expect !== undefined && edit.expect !== p.text) refuse('stale', `"expect" does not match; the paragraph reads: ${JSON.stringify(p.text)}`);
      if (edit.op === 'insert_paragraph') {
        checkText(edit.text, 'text');
        const position = edit.position ?? 'after';
        if (position !== 'before' && position !== 'after') refuse('bad_edit', '"position" is "before" or "after"');
        if (position === 'before' ? p.fieldBefore : p.fieldAfter) refuse('locked', 'this place is inside a field such as a table of contents');
        if (position === 'after' && nextBlock(p)?.name !== 'w:p') refuse('no_place', 'no paragraph follows this one (end of a cell, or a table is next); use "position": "before" on another paragraph');
        const like = edit.like === undefined ? p : find(edit.like);
        added.push({ p, position, like, text: edit.text });
        if (like.list) warnings.add(numberingWarning);
        return;
      }
      if (p.trackedMark) refuse('locked', 'the paragraph itself is a tracked change; accept or reject it in Word first');
      if (edit.op === 'delete_paragraph') {
        const blocker = p.items.find((i) => i.lock || i.kind === 'mark' || (i.kind === 'object' && !/^w:(?:tab|br|noBreakHyphen|softHyphen)$/.test(i.what)));
        if (blocker) refuse('anchor', `the paragraph contains ${blocker.lock ? `a ${blocker.lock}` : blocker.what}; delete it in Word`);
        if (p.fieldBefore || p.fieldAfter || child(p.pPr, 'w:sectPr') || p.controls.length) refuse('anchor', 'the paragraph holds a field, section break or content control; delete it in Word');
        if (nextBlock(p)?.name !== 'w:p') refuse('no_place', 'no paragraph follows this one (end of a cell, or a table is next), so it cannot be deleted; clear its text with set_text');
        removed.add(edit.id);
        if (p.list) warnings.add(numberingWarning);
        return;
      }
      let change;
      if (edit.op === 'set_text') {
        checkText(edit.text, 'text');
        change = narrow(p.text, edit.text, 0);
      } else {
        checkText(edit.replace, 'replace');
        const hits = edit.find ? occurrences(p.text, edit.find) : [];
        if (!hits.length) refuse('no_match', `"find" is not in the paragraph, which reads: ${JSON.stringify(p.text)}`);
        if (hits.length > 1 && edit.occurrence === undefined) refuse('ambiguous', `"find" occurs ${hits.length} times; add "occurrence" (1 to ${hits.length}) or a longer "find"`);
        const at = hits[(edit.occurrence ?? 1) - 1] ?? refuse('no_match', `"occurrence" must be 1 to ${hits.length}`);
        change = narrow(edit.find, edit.replace, at);
      }
      if (change.from === change.to && !change.insert) refuse('no_change', 'the text already reads that way');
      const list = text.get(edit.id) ?? [];
      if (list.some((c) => change.from <= c.to && c.from <= change.to)) refuse('overlap', 'two edits touch the same text; combine them');
      list.push({ ...change, pieces: locate(p, change) });
      text.set(edit.id, list);
    } catch (e) {
      if (!(e instanceof Refusal)) throw e;
      problems.push({ edit: index, code: e.code, message: e.message });
    }
  });
  for (const id of removed) if (text.has(id)) problems.push({ edit: edits.findIndex((e) => e.op === 'delete_paragraph' && e.id === id), code: 'overlap', message: 'the paragraph is both edited and deleted' });
  return { byId, text, removed, added, warnings, problems };
}

function render(doc, steps, options) {
  const writer = new Writer(doc, options);
  for (const { p, position, like, text } of steps.added) {
    const at = position === 'before' ? p.node.start : p.node.end;
    writer.splice(at, at, writer.paragraph(like, text));
  }
  for (const id of steps.removed) writer.remove(steps.byId.get(id));
  for (const [id, changes] of steps.text) {
    const pieces = changes.flatMap((c) => c.pieces);
    if (!pieces.length) { writer.fill(steps.byId.get(id), changes[0].insert); continue; }
    for (const run of new Set(pieces.map((c) => c.item.run))) writer.run(run, pieces.filter((c) => c.item.run === run));
  }
  return writer.finish();
}

/** Text such as requirement ids must read the same, and as often, after the edits. */
function protectedText(changes, patterns) {
  const problems = [];
  for (const pattern of patterns) {
    const found = (text) => ((text ?? '').match(pattern) ?? []).join('\n');
    for (const c of changes) {
      if (found(c.before) !== found(c.after)) problems.push({ code: 'protected_text', message: `the edits change text matching ${pattern.source} in: ${JSON.stringify(c.before ?? c.after)}` });
    }
  }
  return problems;
}

/**
 * Apply a batch: all of it or none. `request` is `{revision, author, edits, mode?, date?, protect?}`,
 * where `protect` lists regular expressions for text no edit may add, change or remove.
 * Returns `{ok, bytes, changes, warnings}` or `{ok: false, problems}`.
 */
export async function editWord(bytes, request) {
  const { revision, author, edits, protect = [], mode = 'tracked', date = new Date().toISOString().replace(/\.\d+Z$/, 'Z') } = request;
  const stop = (code, message) => ({ ok: false, problems: [{ code, message }] });
  if (!Array.isArray(edits) || !edits.length) return stop('bad_request', '"edits" must be a non-empty list');
  if (!String(author ?? '').trim()) return stop('bad_request', '"author" is required: it names who the revisions belong to');
  if (mode !== 'tracked' && mode !== 'direct') return stop('bad_request', '"mode" is "tracked" or "direct"');
  if (!/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$/.test(date)) return stop('bad_request', '"date" must look like 2026-01-31T09:00:00Z');

  let patterns;
  try { patterns = protect.map((source) => new RegExp(source, 'gu')); } catch (e) { return stop('bad_request', `"protect" must be a list of regular expressions: ${e.message}`); }

  const doc = await openWord(bytes);
  if (revision !== doc.revision) return stop('stale', 'the file is not the revision these edits were written for; read it again');
  if (doc.pkg.entries.some((e) => e.name.startsWith('_xmlsignatures/'))) return stop('signed', 'the file is digitally signed; any edit would break the signature');
  const protection = await protectionOf(doc);
  if (protection && !(protection === 'trackedChanges' && mode === 'tracked')) return stop('protected', `Word protects this file (${protection}); remove the protection in Word first`);

  const steps = plan(doc, edits);
  if (steps.problems.length) return { ok: false, problems: steps.problems };
  const tracked = render(doc, steps, { author, date, tracked: true });
  const proof = compareMain(doc.src, tracked);
  if (!proof.reversible) throw new Error('internal check failed: rejecting the edits would not restore the original; nothing was written');
  const touched = protectedText(proof.changes, patterns);
  if (touched.length) return { ok: false, problems: touched };
  const main = mode === 'tracked' ? tracked : render(doc, steps, { author, date, tracked: false });
  if (mode === 'direct' && !compareMain(main, tracked).accepted) throw new Error('internal check failed: the direct edit differs from its tracked form; nothing was written');
  return {
    ok: true,
    bytes: await doc.pkg.replace(new Map([[doc.main, new TextEncoder().encode(main)]])),
    changes: proof.changes,
    warnings: [...steps.warnings],
  };
}
