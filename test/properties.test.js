// The properties `format()` is defined by, checked on generated documents rather than
// on hand-written ones: the hand-written cases in test/format.test.js pin shapes, and
// these four catch the shapes nobody thought of.
//
//   1. idempotence: `fmt(fmt(x)) === fmt(x)`                       (SPEC §4.7)
//   2. canonical output lints clean of everything lint calls fixable (SPEC §10, AGENTS.md 4)
//   3. no character of the content is lost or duplicated            (AGENTS.md 5)
//   4. no input throws                                            (a file must be reportable)
//
// The generators are fixed-seed and the assertions are on properties, not on bytes, so
// the test stays deterministic and does not need editing when canonical output changes.
// That regression found two real non-idempotences (BACKLOG.md), which is the point.

import test from 'node:test';
import assert from 'node:assert/strict';
import { format } from '../src/format.js';
import { lint } from '../src/lint.js';
import { parse } from '../src/parse.js';

/** Same mode the CLI uses: keep the head `<style>` if the document has one. */
const hasStyle = (text) => /<style[\s>]/i.test(text);
const fmt = (text) => format(text, { style: hasStyle(text) ? 'inline' : 'none' }).text;

/** Deterministic LCG: a fixed seed is what makes a failing case reproducible. */
function makeRandom(seed) {
  let state = seed;
  return (n) => {
    state = (state * 1103515245 + 12345) & 0x7fffffff;
    return Math.floor((state / 0x7fffffff) * n);
  };
}

// ------------------------------------------------------------------ generators

const JUNK_TAGS = ['h1', 'p', 'blockquote', 'pre', 'ul', 'ol', 'li', 'table', 'tr', 'td',
  'figure', 'hr', 'section', 'aside', 'strong', 'em', 'mark', 'sub', 'ins', 'del', 'a',
  'img', 'br', 'div', 'span', 'template', 'title', 'meta', 'link', 'head', 'body', 'html',
  'b', 'strike', 'custom-x', 'noscript', 'style', 'script', ''];
const JUNK_ATTRS = ['id="x"', 'data-c="c1"', 'data-thread="c1"', 'class="c"', 'style="color:red"',
  'onclick="x()"', 'align="center"', 'href="#x"', 'target="_blank"', 'src="x.png"', 'alt="a"',
  'mystery="1"', ''];
const TEXT = ['a', 'word', '&amp;', '&eacute;', '&nbsp2;', '&hellip', '&#8212;', '&#0;',
  'x <y', 'é', 'space  run', '--', ' ', '\n'];
const VOIDISH = ['br', 'hr', 'img', 'meta', 'link'];
const RAW = ['script', 'style', 'textarea'];

/** A document built from markup a real file may contain, plus the malformed shapes
 *  `fmt` promises to report instead of crashing: stray end tags, loose scaffolding,
 *  unknown elements, empty inline elements, raw text and character references. */
function junkDocument(rand) {
  const pick = (list) => list[rand(list.length)];
  const text = () => pick(TEXT);
  const tag = () => pick(JUNK_TAGS);
  const attrs = () => (rand(2) ? Array.from({ length: 1 + rand(2) }, () => pick(JUNK_ATTRS)).filter(Boolean).join(' ') : '');
  const node = (depth) => {
    const name = tag();
    const at = attrs();
    const open = `<${name}${at ? ` ${at}` : ''}>`;
    if (VOIDISH.includes(name)) return open;
    if (name === '') return pick(['</pre>', '</div>', '</body>', '</p>', '<!-- x -->', text()]);
    if (RAW.includes(name)) return `${open}${pick(['var a=1;', 'body{color:red}', 'plain text'])}</${name}>`;
    if (name === 'pre') return `${open}code\n  more\n</pre>`;
    if (depth > 5) return text();
    const kids = Array.from({ length: rand(4) }, () => (rand(3) === 0 ? text()
      : rand(6) === 0 ? `<!-- ${text()} -->` : node(depth + 1)));
    return open + kids.join(rand(5) === 0 ? ' ' : '') + `</${name}>`;
  };
  return Array.from({ length: 1 + rand(4) }, () => node(0)).join('\n');
}

const VOCAB_TAGS = ['h1', 'h2', 'p', 'blockquote', 'pre', 'ul', 'ol', 'li', 'table', 'thead',
  'tbody', 'tr', 'th', 'td', 'figure', 'figcaption', 'hr', 'section', 'aside', 'strong', 'em',
  'code', 's', 'u', 'mark', 'sub', 'sup', 'ins', 'del', 'a', 'img', 'br'];

/** A well-formed document: everything the first generator does is legal, and no file
 *  the format calls canonical should ever break a property. */
function cleanDocument(rand) {
  const pick = (list) => list[rand(list.length)];
  const node = (depth) => {
    const name = pick(VOCAB_TAGS);
    if (name === 'img') return '<img alt="a" src="x.png">';
    if (['br', 'hr'].includes(name)) return `<${name}>`;
    if (name === 'pre') return `<pre>${pick(['a\n  b\n', 'x'])}</pre>`;
    if (depth > 4) return pick(['a', 'word', 'x y']);
    const kids = Array.from({ length: rand(3) }, () => (rand(2) ? pick(['a', 'word', 'x y', 'é']) : node(depth + 1)));
    return `<${name}>${kids.join(rand(2) ? ' ' : '')}</${name}>`;
  };
  return `<body>${Array.from({ length: 1 + rand(4) }, () => node(0)).join('\n')}</body>`;
}

// --------------------------------------------------------------------- properties

/** Non-whitespace characters of the content. Raw text is excluded: `<style>`/`<script>`
 *  bodies are replaced by the canonical stylesheet and code, which is a documented
 *  change of content, not a loss of it. Sorting makes the check insensitive to the
 *  order `fmt` puts head content in (SPEC §3 moves head text into the body). */
function contentChars(node, out = []) {
  if (node.type === 'text') {
    out.push(...node.text.replace(/\s+/g, ''));
    return out;
  }
  if (node.type === 'element' && ['style', 'script', 'title'].includes(node.name)) return out;
  for (const child of node.children || []) contentChars(child, out);
  return out;
}

function violations(input) {
  let once;
  try {
    once = fmt(input);
  } catch (e) {
    return [`fmt threw on ${JSON.stringify(input)}: ${e.message}`];
  }
  const out = [];
  if (fmt(once) !== once) out.push(`not idempotent: ${JSON.stringify(input)}`);
  const fixable = lint(once).filter((f) => f.fixable);
  if (fixable.length) {
    out.push(`canonical output still has a fixable finding (${fixable[0].rule}): ${JSON.stringify(input)}`);
  }
  const before = contentChars(parse(input).root).sort().join('');
  const after = contentChars(parse(once).root).sort().join('');
  if (before !== after) out.push(`content changed: ${JSON.stringify(input)}`);
  return out;
}

function run(name, generate, docs) {
  const rand = makeRandom(0x5eed);
  const bad = [];
  for (let i = 0; i < docs && bad.length < 3; i += 1) {
    const input = generate(rand);
    bad.push(...violations(input));
    if (bad.length) bad.push(`  input was generated under seed 0x5eed, document #${i}`);
  }
  assert.deepEqual(bad, [], `${name}: ${docs} generated documents must satisfy every property`);
}

test('generated junk documents keep every format property', () => run('junk', junkDocument, 2000));
test('generated well-formed documents keep every format property', () => run('clean', cleanDocument, 2000));
