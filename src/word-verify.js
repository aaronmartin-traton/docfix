// What changed between two .docx files (docs/WORD-EDITING.md).
//
// The editor uses this to prove its own output before returning it. It is also
// useful alone: run it on any tool's before and after to see what that tool lost.

import { attr, child, scanXml } from './xml-span.js';
import { anchorsOf, openWord, textOf } from './word-model.js';

const REVISIONS = /^w:(?:ins|del)$/;
const INLINE = new Set(['w:hyperlink', 'w:smartTag', 'w:customXml', 'w:sdt', 'w:sdtContent', 'w:fldSimple', 'w:ins', 'w:del', 'w:moveTo', 'w:moveFrom', 'w:dir', 'w:bdo']);

const revisionIds = (root, ids = new Set()) => {
  for (const c of root.children) {
    if (REVISIONS.test(c.name)) ids.add(attr(c, 'w:id'));
    revisionIds(c, ids);
  }
  return ids;
};

/**
 * Flatten a document into comparable tokens. Paragraph text is merged across runs
 * with equal formatting, so splitting a run is not a difference; everything else
 * is compared as source. `view` says how to read revisions listed in `fresh`:
 * 'original' rejects them, 'final' accepts them. Runs without content are ignored.
 */
function flatten(src, root, fresh, view) {
  const tokens = [];
  const isFresh = (n) => REVISIONS.test(n.name) && fresh.has(attr(n, 'w:id'));
  const dropped = view === 'original' ? 'w:ins' : 'w:del';
  const raw = (n) => src.slice(n.start, n.end);
  // rsids record editing sessions, not content.
  const openTag = (n) => src.slice(n.start, n.openEnd).replace(/\s+w:rsid\w*="[^"]*"/g, '').replace(/\s*\/?>$/, '>');

  const paragraph = (p) => {
    const parts = [];
    let shown = '';
    let format = null;
    let touched = false;
    const put = (runFormat, value, isText) => {
      const last = parts[parts.length - 1];
      if (isText && last?.isText && format === runFormat) last.value += value;
      else {
        if (format !== runFormat) parts.push({ value: runFormat });
        parts.push({ value, isText });
      }
      format = runFormat;
    };
    const mark = child(child(p, 'w:pPr'), 'w:rPr');
    const pPr = child(p, 'w:pPr');
    if (pPr) {
      const inner = pPr.children.flatMap((c) => {
        if (c !== mark) return [raw(c)];
        const rest = mark.children.filter((m) => !isFresh(m)).map(raw).join('');
        return rest ? [`<w:rPr>${rest}</w:rPr>`] : [];
      });
      if (inner.length) parts.push({ value: `<w:pPr>${inner.join('')}</w:pPr>` });
    }
    const inline = (parent, hidden) => {
      for (const c of parent.children) {
        if (c === pPr) continue;
        if (isFresh(c)) {
          touched = true;
          if (c.name !== dropped) inline(c, hidden);
        } else if (c.name === 'w:r') {
          const runFormat = `${openTag(c)}${child(c, 'w:rPr') ? raw(child(c, 'w:rPr')) : ''}`;
          const restored = isFresh(c.parent) && c.parent.name === 'w:del';
          for (const item of c.children) {
            if (item.name === 'w:rPr') continue;
            if (item.name === 'w:t' || (restored && item.name === 'w:delText')) {
              const { text } = textOf(src, item);
              if (text) put(runFormat, text, true);
              if (!hidden) shown += text;
            } else {
              put(runFormat, raw(item));
              if (!hidden && /^w:(?:tab|br)$/.test(item.name)) shown += ' ';
            }
          }
        } else if (INLINE.has(c.name)) {
          format = null;
          parts.push({ value: openTag(c) });
          inline(c, hidden || c.name === 'w:del' || c.name === 'w:moveFrom');
          parts.push({ value: `</${c.name}>` });
          format = null;
        } else {
          format = null;
          parts.push({ value: raw(c) });
        }
      }
    };
    inline(p, false);
    const freshMark = mark?.children.find(isFresh);
    tokens.push({
      paragraph: true,
      id: attr(p, 'w14:paraId'),
      key: `${openTag(p)}${parts.map((x) => x.value).join('\u0000')}`,
      frame: `${openTag(p)}${parts.flatMap((x) => (x.isText ? [] : [x.value])).join('\u0000')}`,
      text: shown,
      gone: freshMark?.name === dropped,
      touched: touched || !!freshMark,
    });
  };

  const walk = (node) => {
    if (node.name === 'w:p') { paragraph(node); return; }
    if (!node.children.length) { tokens.push({ key: raw(node) }); return; }
    tokens.push({ key: openTag(node) });
    node.children.forEach(walk);
    tokens.push({ key: `</${node.name}>` });
  };
  walk(root);
  return tokens;
}

const same = (a, b, key) => a.length === b.length && a.every((t, i) => t[key] === b[i][key]);
const present = (tokens) => tokens.filter((t) => !t.gone);

/**
 * Compare two main parts. `reversible`: rejecting the new revisions in `after`
 * gives `before`. `accepted`: accepting them does. `textOnly`: only wording differs.
 */
export function compareMain(before, after) {
  const oldRoot = scanXml(before);
  const newRoot = scanXml(after);
  const known = revisionIds(oldRoot);
  const fresh = new Set([...revisionIds(newRoot)].filter((id) => !known.has(id)));
  const a = flatten(before, oldRoot, new Set(), 'final');
  const original = flatten(after, newRoot, fresh, 'original');
  const final = flatten(after, newRoot, fresh, 'final');
  const reversible = same(a, present(original), 'key');
  const accepted = same(a, present(final), 'key');
  const textOnly = a.length === final.length && a.every((t, i) => (t.frame ?? t.key) === (final[i].frame ?? final[i].key));
  const changes = [];
  const note = (id, was, now) => changes.push({ id: id ?? null, before: was, after: now });
  if (reversible) {
    original.forEach((t, i) => { if (t.touched) note(t.id, t.gone ? null : t.text, final[i].gone ? null : final[i].text); });
  } else if (textOnly) {
    a.forEach((t, i) => { if (t.key !== final[i].key) note(t.id, t.text, final[i].text); });
  }
  return { reversible, accepted, textOnly, changes };
}

function missing(before, after) {
  const left = new Map();
  for (const key of after) left.set(key, (left.get(key) ?? 0) + 1);
  return before.filter((key) => {
    const n = left.get(key) ?? 0;
    if (n) left.set(key, n - 1);
    return !n;
  });
}

const sameBytes = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

/** Compare two packages. `ok` means: only the main part differs, by revisions that can be rejected or by wording alone. */
export async function compareWord(beforeBytes, afterBytes) {
  const before = await openWord(beforeBytes);
  const after = await openWord(afterBytes);
  const names = (doc) => doc.pkg.entries.map((e) => e.name);
  const oldNames = new Set(names(before));
  const newNames = new Set(names(after));
  const changedParts = [];
  for (const name of oldNames) {
    if (newNames.has(name) && !sameBytes(await before.pkg.read(name), await after.pkg.read(name))) changedParts.push(name);
  }
  const main = compareMain(before.src, after.src);
  const was = anchorsOf(before);
  const is = anchorsOf(after);
  const lost = {};
  for (const [kind, list] of Object.entries(was)) {
    const gone = missing(list, is[kind]);
    if (gone.length) lost[kind] = gone;
  }
  const others = changedParts.filter((name) => name !== before.main);
  const removedParts = [...oldNames].filter((n) => !newNames.has(n));
  const addedParts = [...newNames].filter((n) => !oldNames.has(n));
  let verdict = 'structure changed';
  if (main.accepted) verdict = 'identical';
  else if (main.reversible) verdict = 'tracked changes only';
  else if (main.textOnly) verdict = 'text changed';
  return {
    ok: !others.length && !removedParts.length && !addedParts.length && before.main === after.main && verdict !== 'structure changed',
    mainPart: verdict,
    changes: main.changes,
    otherPartsChanged: others,
    removedParts,
    addedParts,
    lost,
  };
}
