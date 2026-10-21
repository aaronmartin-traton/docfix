// Text primitives for the PDF writer: the base-14 font set, WinAnsi encoding and
// advance widths (docs/SPEC.md §8). Kept apart from layout so both stay readable.

import { HELVETICA, HELVETICA_BOLD, COURIER } from './afm-data.js';

// Helvetica-Oblique and Helvetica-BoldOblique share the advances of their
// upright siblings; Courier is monospaced.
export const FONTS = {
  F1: { base: 'Helvetica', widths: HELVETICA },
  F2: { base: 'Helvetica-Bold', widths: HELVETICA_BOLD },
  F3: { base: 'Helvetica-Oblique', widths: HELVETICA },
  F4: { base: 'Helvetica-BoldOblique', widths: HELVETICA_BOLD },
  F5: { base: 'Courier', widths: COURIER },
  F6: { base: 'Courier-Bold', widths: COURIER },
};

/** Pick the face for a style. Monospace is the family; bold/italic apply inside it. */
export const fontFor = (bold, italic, mono) => (mono ? (bold ? 'F6' : 'F5') : bold ? (italic ? 'F4' : 'F2') : italic ? 'F3' : 'F1');

// WinAnsiEncoding: bytes 0x20-0x7E and 0xA0-0xFF are Latin-1; 0x80-0x9F carry
// the Windows typographic set. This is the inverse table, plus the substitutions a
// document's text needs often enough to be worth naming.
const HIGH = {
  0x20ac: 0x80, 0x201a: 0x82, 0x0192: 0x83, 0x201e: 0x84, 0x2026: 0x85,
  0x2020: 0x86, 0x2021: 0x87, 0x02c6: 0x88, 0x2030: 0x89, 0x0160: 0x8a,
  0x2039: 0x8b, 0x0152: 0x8c, 0x017d: 0x8e, 0x2018: 0x91, 0x2019: 0x92,
  0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97,
  0x02dc: 0x98, 0x2122: 0x99, 0x0161: 0x9a, 0x203a: 0x9b, 0x0153: 0x9c,
  0x017e: 0x9e, 0x0178: 0x9f,
};

export const ENCODE = new Map();

for (let c = 0x20; c <= 0x7e; c++) ENCODE.set(c, c);
for (let c = 0xa0; c <= 0xff; c++) ENCODE.set(c, c);
for (const [u, b] of Object.entries(HIGH)) ENCODE.set(Number(u), b);
// Punctuation that has one obvious WinAnsi shape.
ENCODE.set(0x2010, 0x2d).set(0x2011, 0x2d).set(0x2212, 0x2d).set(0x00ad, 0xad);
for (const space of [0x2002, 0x2003, 0x2005, 0x2007, 0x2009, 0x202f, 0x205f, 0x3000]) ENCODE.set(space, 0x20);
export const DROPPED = new Set([0x200b, 0x200c, 0x200d, 0x2060, 0xfeff]);
// Symbols with a stand-in that stays readable on paper. Greek is spelled out
// rather than transliterated, because a paper reader reads "Sigma", not "S".
const ASCII_FALLBACK = {
  0x2191: '^', 0x2193: 'v', 0x2192: '->', 0x2190: '<-', 0x21d2: '=>',
  0x2264: '<=', 0x2265: '>=', 0x2260: '!=', 0x221e: 'inf',
  0x2200: 'forall', 0x2203: 'exists', 0x2208: ' in ', 0x2209: ' not in ',
  0x2205: '\u00d8', 0x222a: 'U', 0x2229: 'n', 0x2227: 'and', 0x2228: 'or',
  0x00ac: '!', 0x2223: '|', 0x2217: '*', 0x22c5: '.', 0x22ef: '...',
  0x22ee: '...', 0x2211: 'Sum', 0x220f: 'Prod', 0x222b: 'int', 0x221a: 'sqrt',
  0x23df: '_', 0x2113: 'l', 0x210f: 'h', 0x2126: 'Ohm',
  0x0391: 'Alpha', 0x0392: 'Beta', 0x0393: 'Gamma', 0x0394: 'Delta', 0x0398: 'Theta',
  0x039b: 'Lambda', 0x039e: 'Xi', 0x03a0: 'Pi', 0x03a3: 'Sigma', 0x03a5: 'Upsilon',
  0x03a6: 'Phi', 0x03a8: 'Psi', 0x03a9: 'Omega',
  // Lower-case Greek is a variable name: one Latin letter reads closer to the
  // original than a spelled-out word in the middle of a formula.
  0x03b1: 'a', 0x03b2: 'b', 0x03b3: 'g', 0x03b4: 'd', 0x03b5: 'e',
  0x03b6: 'z', 0x03b7: 'n', 0x03b8: 'th', 0x03b9: 'i', 0x03ba: 'k',
  0x03bb: 'l', 0x03bc: 'm', 0x03bd: 'n', 0x03be: 'x', 0x03c0: 'p',
  0x03c1: 'r', 0x03c2: 's', 0x03c3: 's', 0x03c4: 't', 0x03c5: 'u',
  0x03c6: 'f', 0x03c7: 'ch', 0x03c8: 'ps', 0x03c9: 'w',
};

/**
 * Text → WinAnsi bytes as a Latin-1 string. A code point the encoding cannot
 * carry becomes `?` and is reported once through `missing(cp)` — a PDF reader
 * cannot be told to substitute, so the alternative is an invisible omission.
 */
export function encode(text, missing) {
  let out = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0);
    const byte = ENCODE.get(cp);
    if (byte !== undefined) out += String.fromCharCode(byte);
    else if (ASCII_FALLBACK[cp]) out += ASCII_FALLBACK[cp];
    else if (!DROPPED.has(cp)) { out += '?'; missing?.(cp); }
  }
  return out;
}

/** Advance width of already-encoded text, in points. */
export function measure(text, font, size) {
  const widths = FONTS[font].widths;
  let total = 0;
  for (let i = 0; i < text.length; i++) {
    const b = text.charCodeAt(i);
    if (b >= 32) total += widths[b - 32] || 0;
  }
  return (total * size) / 1000;
}

const SPECIAL = new Set(['(', ')', '\\']);

/** A PDF literal string; control and high bytes go out as octal. */
export function pdfString(text) {
  let out = '(';
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const code = text.charCodeAt(i);
    if (SPECIAL.has(ch)) out += `\\${ch}`;
    else if (code < 32 || code > 126) out += `\\${code.toString(8).padStart(3, '0')}`;
    else out += ch;
  }
  return `${out})`;
}

/** Bytes of a Latin-1 string (PDF syntax, and WinAnsi text inside it). */
export function latin1(text) {
  const bytes = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i) & 0xff;
  return bytes;
}

export const rgb = (r, g, b) => `${r} ${g} ${b} rg`;
export const gray = (v) => `${v} g`;
