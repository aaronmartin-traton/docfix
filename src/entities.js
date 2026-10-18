// Entity encode/decode for the canonical escaping rules (docs/SPEC.md §4.3).
// Canonical output escapes exactly & < > in text and & < " in attributes.
// Input may contain any HTML character reference; decoding it to a literal
// character is what makes the file converge on literal UTF-8.
//
// The named table is the whole HTML5 set (src/entities-data.js). A subset is not
// an option: a valid reference we fail to decode gets escaped back into text, so
// a browser would show `Jos&eacute;` where the file said `José`.

import { LEGACY_DATA, NAMED_DATA } from './entities-data.js';

// A reference is `&name;`, `&#123;`, `&#x1F600;` — or one of the legacy names
// HTML5 also accepts without the semicolon (`&nbsp`), which the callback filters.
const REFERENCE = /&(#[0-9]+|#[xX][0-9a-fA-F]+|[a-zA-Z][a-zA-Z0-9]*)(;?)/g;

const VALUE_ESCAPES = { n: '\n', r: '\r', t: '\t', '\\': '\\' };
const unescape = (value) => value.replace(/\\(.)/g, (all, ch) => VALUE_ESCAPES[ch] ?? ch);

/** `named` holds every reference we decode; `bare` only those HTML5 also accepts
 *  without a semicolon, so `&nbsp` is a reference but `&middot` is plain text. */
let named = null;
let bare = null;

function tables() {
  if (named) return;
  named = new Map();
  for (const line of NAMED_DATA.split('\n')) {
    if (line === '') continue;
    const tab = line.indexOf('\t');
    named.set(line.slice(0, tab), unescape(line.slice(tab + 1)));
  }
  bare = new Map();
  for (const name of LEGACY_DATA.split(',')) bare.set(name, named.get(name));
}

// HTML5 remaps the C1 controls (0x80–0x9F) to Windows-1252 before emitting: a
// browser shows `—` for `&#151;`, so writing the raw code point would put an
// invisible character in the file where the author saw a dash. Five of them have
// no mapping and keep their code points.
const C1 = new Map([
  [0x80, 0x20ac], [0x82, 0x201a], [0x83, 0x0192], [0x84, 0x201e], [0x85, 0x2026],
  [0x86, 0x2020], [0x87, 0x2021], [0x88, 0x02c6], [0x89, 0x2030], [0x8a, 0x0160],
  [0x8b, 0x2039], [0x8c, 0x0152], [0x8e, 0x017d], [0x91, 0x2018], [0x92, 0x2019],
  [0x93, 0x201c], [0x94, 0x201d], [0x95, 0x2022], [0x96, 0x2013], [0x97, 0x2014],
  [0x98, 0x02dc], [0x99, 0x2122], [0x9a, 0x0161], [0x9b, 0x203a], [0x9c, 0x0153],
  [0x9e, 0x017e], [0x9f, 0x0178],
]);

function numeric(body) {
  const hex = body[1] === 'x' || body[1] === 'X';
  const cp = parseInt(hex ? body.slice(2) : body.slice(1), hex ? 16 : 10);
  // HTML5 turns an out-of-range, zero or surrogate code point into U+FFFD. A lone
  // surrogate would also reach the file as invalid UTF-8, so there is no option
  // to keep it.
  if (!Number.isFinite(cp) || cp <= 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff)) return '\uFFFD';
  return String.fromCodePoint(C1.get(cp) ?? cp);
}

export function decodeEntities(s, opts = {}) {
  if (!s.includes('&')) return s;
  const attribute = !!opts.attribute;
  return s.replace(REFERENCE, (match, body, semi, offset, whole) => {
    if (body[0] === '#') return numeric(body);
    tables();
    const hit = semi ? named.get(body) : bare.get(body);
    if (hit === undefined) return match;
    // In an attribute value a semicolon-less legacy reference followed by `=` or
    // an alphanumeric is left alone (HTML5): `?a=1&not=2&copy=2024` is a query
    // string, not `?a=1¬=2©=2024`.
    const after = whole[offset + match.length];
    if (!semi && attribute && after !== undefined && /[=\w]/.test(after)) return match;
    return hit;
  });
}

// Most text carries nothing to escape. Probing once and returning the input is
// several times cheaper than three scans that find nothing.
const NEEDS_TEXT_ESCAPE = /[&<>]/;
const NEEDS_ATTR_ESCAPE = /["&<]/;

export function escapeText(s) {
  if (!NEEDS_TEXT_ESCAPE.test(s)) return s;
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function escapeAttr(s) {
  if (!NEEDS_ATTR_ESCAPE.test(s)) return s;
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
}
