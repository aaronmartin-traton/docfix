// Semantic diff of two documents (docs/SPEC.md §7, `neodoc diff`).
//
// A block is "the same" when its canonical serialization is byte-identical, so a
// reformat, a rewrap or a moved attribute never shows up as a change. Alignment
// is patience diff: blocks whose text occurs exactly once on both sides are
// anchors (prose is nearly always unique), the longest increasing subsequence of
// anchors is the skeleton, and everything between skeleton points is a
// replacement. That pairs a rewritten paragraph with its old self even when the
// paragraphs around it were added or removed — which a line differ cannot do.

import { emitBlock } from './format.js';

const linesOf = (node) => {
  const lines = [];
  emitBlock(node, 0, lines);
  return lines.join('\n');
};

/** `[{op:'same'|'del'|'add', a?, b?, ai, bi}]` in document order; `ai`/`bi` are
 *  0-based block indexes into the old/new body. Runs of `del` followed by `add`
 *  between the same two anchors are what the caller reports as "replaced". */
export function diffBodies(oldBlocks, newBlocks) {
  const oldSigs = oldBlocks.map(linesOf);
  const newSigs = newBlocks.map(linesOf);
  const ops = [];
  let oi = 0;
  let ni = 0;
  for (const [a, b] of anchors(oldSigs, newSigs)) {
    flush(ops, oldBlocks, newBlocks, oi, a, ni, b);
    ops.push({ op: 'same', a: oldBlocks[a], b: newBlocks[b], ai: a, bi: b });
    oi = a + 1;
    ni = b + 1;
  }
  flush(ops, oldBlocks, newBlocks, oi, oldBlocks.length, ni, newBlocks.length);
  return ops;
}

function flush(ops, oldBlocks, newBlocks, fromA, toA, fromB, toB) {
  for (let i = fromA; i < toA; i++) ops.push({ op: 'del', a: oldBlocks[i], ai: i });
  for (let j = fromB; j < toB; j++) ops.push({ op: 'add', b: newBlocks[j], bi: j });
}

/** Index pairs of signatures that occur exactly once on each side, ordered by old
 *  index and thinned to the longest increasing run of new indexes (patience). */
function anchors(oldSigs, newSigs) {
  const last = (arr) => {
    const m = new Map();
    arr.forEach((s, i) => m.set(s, i));
    return m;
  };
  const oldOnce = uniqueOnly(oldSigs);
  const newOnce = uniqueOnly(newSigs);
  const pairs = [];
  for (const [sig, oi] of oldOnce) {
    const ni = newOnce.get(sig);
    if (ni !== undefined) pairs.push([oi, ni]);
  }
  return lis(pairs);
}

function uniqueOnly(sigs) {
  const seen = new Map();
  for (const s of sigs) seen.set(s, (seen.get(s) ?? 0) + 1);
  const once = new Map();
  sigs.forEach((s, i) => { if (seen.get(s) === 1) once.set(s, i); });
  return once;
}

/** Longest increasing subsequence of `pairs` by new index, in old order. */
function lis(pairs) {
  const tails = [];
  const prev = new Array(pairs.length).fill(-1);
  for (let i = 0; i < pairs.length; i++) {
    const n = pairs[i][1];
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (pairs[tails[mid]][1] < n) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) prev[i] = tails[lo - 1];
    tails[lo] = i;
  }
  const out = [];
  for (let i = tails.length ? tails[tails.length - 1] : -1; i !== -1; i = prev[i]) out.push(pairs[i]);
  return out.reverse();
}

/** The blocks a diff walks: a body's element and comment children, in order. */
export function bodyBlocks(body) {
  return (body?.children ?? []).filter((n) => n.type === 'element' || n.type === 'comment');
}
