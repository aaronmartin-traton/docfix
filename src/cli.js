// Neodoc CLI — the agent and scripting interface (docs/SPEC.md §7).
//
// Contract: opening a document canonicalizes it, commands mutate the tree, and
// writing serializes that tree. So every write leaves the file canonical, and a
// write to an already-canonical file changes only what the command touched.
// (If the file was not canonical, the write normalizes it; the CLI says so.)

import { chmodSync, closeSync, existsSync, openSync, readdirSync, readFileSync, realpathSync, renameSync, statSync, unlinkSync, writeFileSync } from 'node:fs';
import { isUtf8 } from 'node:buffer';
import * as net from 'node:net';
import { basename, dirname, extname, join, resolve, sep } from 'node:path';
import { format, normalizeDocument, normalizeFragment, emitBlock, serialize } from './format.js';
import { parse } from './parse.js';
import { INLINE, descendants, isEl, textOf, treeIndex } from './tree.js';
import { lint } from './lint.js';
import { THEME_CSS } from './theme.js';
import { queryAll } from './select.js';
import { addComment, acceptChanges, listComments, rejectChanges, removeComment, replyToComment, resolveComment } from './comments.js';
import { fromMarkdown, toMarkdown } from './markdown.js';
import { bodyBlocks, diffBodies } from './diff.js';
import { VERSION } from './version.js';

const out = (s) => process.stdout.write(`${s}\n`);
/** A warning may quote untrusted input (a zip entry name, a URL): keep one line. */
const cleanWarning = (s) => String(s).replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]/g, ' ').slice(0, 300);
const err = (s) => process.stderr.write(`${s}\n`);
const fail = (message) => { err(`neodoc: ${message}`); return 2; };
const now = () => new Date().toISOString().replace(/\.\d+Z$/, 'Z');

export async function main(argv) {
  // `neodoc md x.nd.html -o - | head` closes the pipe; that is not an error.
  process.stdout.on('error', (e) => { if (e.code === 'EPIPE') process.exit(0); throw e; });
  const [name, ...rest] = argv;
  const args = parseArgs(rest);
  try {
    const command = COMMANDS[name];
    if (!command) {
      if (name === undefined || name === 'help' || name === '--help' || name === '-h') { out(USAGE); return 0; }
      return fail(`unknown command "${name}" — run: neodoc help`);
    }
    if (args.flags.help) { out(USAGE); return 0; }
    return await command(args);
  } catch (e) {
    if (e?.noMatch) { err(`neodoc: ${e.message}`); return 1; }
    return fail(e?.message ?? String(e));
  }
}

// ------------------------------------------------------------------- arguments

const BOOLEAN_FLAGS = new Set(['check', 'write', 'w', 'json', 'text', 'stdin', 'fix', 'open', 'done', 'markdown', 'help', 'inline-images']);

// Flags that take a value. Listing them keeps a value that looks like a flag intact
// (`--md '-- x'`), while a following *known* flag still means "no value"
// (`--file x --md` is markdown from that file). Keep in sync with USAGE below.
const VALUE_FLAGS = new Set(['after', 'as', 'at', 'base', 'before', 'by', 'comments', 'file', 'find', 'for', 'format', 'html', 'into', 'md', 'o', 'on', 'port', 'protect', 'range', 'rounds', 'say', 'style', 'title']);

/** A flag we recognize — `-x`, `--x` or `--x=y` — as opposed to a file called `-w`. */
function isKnownFlag(token) {
  if (!token.startsWith('-')) return false;
  return BOOLEAN_FLAGS.has(token.replace(/^--?/, '').split('=')[0]) || VALUE_FLAGS.has(token.replace(/^--?/, '').split('=')[0]);
}

/** Read a text file (or stdin) as UTF-8, refusing bytes that are not UTF-8: the
 *  decoder would turn each of them into U+FFFD, and writing that back destroys the
 *  original bytes for good. */
function readText(file, label = file) {
  const bytes = readFileSync(file);
  // `isUtf8` reads the bytes once; decoding and re-encoding to compare copied the
  // whole file a second time on every command.
  if (!isUtf8(bytes)) {
    throw new Error(`${label}: not valid UTF-8 — refusing to replace the undecodable bytes`);
  }
  return bytes.toString('utf8');
}

const readStdin = () => readText(0, '<stdin>');

function parseArgs(argv) {
  const positional = [];
  const flags = {};
  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (token === '--') { positional.push(...argv.slice(i + 1)); break; }
    if (token.startsWith('--')) {
      const eq = token.indexOf('=');
      const key = eq === -1 ? token.slice(2) : token.slice(2, eq);
      if (eq !== -1) { flags[key] = token.slice(eq + 1); continue; }
      const next = argv[i + 1];
      // A value-taking flag may also be used as a bare modifier (`--file x --md`).
      if (!BOOLEAN_FLAGS.has(key) && next !== undefined && !isKnownFlag(next)) { flags[key] = next; i++; } else flags[key] = true;
      continue;
    }
    if (token.startsWith('-') && token.length === 2) {
      const key = token.slice(1);
      const next = argv[i + 1];
      if (!BOOLEAN_FLAGS.has(key) && next !== undefined && !isKnownFlag(next)) { flags[key] = next; i++; } else flags[key] = true;
      continue;
    }
    positional.push(token);
  }
  return { positional, flags };
}

// ---------------------------------------------------------------------- doc IO

/** `report.nd.html`, `report.ndoc.html`, `report.ndoc` → `report`. */
const stripExt = (path) => path.replace(/\.(?:nd\.|ndoc\.)?html?$/i, '').replace(/\.ndoc$/i, '');

function hasStyle(text) {

  return /<style[\s>]/i.test(text);
}

/** Parse + normalize + serialize the text, yielding a canonical tree we can mutate. */
function docFrom(text, mode) {
  const { root } = parse(text);
  const warnings = [];
  normalizeDocument(root, warnings, { style: mode });
  return { root, warnings };
}

function openDoc(file, { serialize: wanted = true } = {}) {
  const raw = readText(file);
  const mode = hasStyle(raw) ? 'inline' : 'none';
  const doc = docFrom(raw, mode);
  // Read-only commands never look at `text`; building it costs a full serializer
  // pass over the document. Mutating commands need `reformatted` for the message.
  const text = wanted ? serialize(doc.root) : null;
  const html = doc.root.children.find((c) => isEl(c, 'html'));
  return {
    file,
    raw,
    text,
    root: doc.root,
    warnings: doc.warnings,
    html,
    head: html.children.find((c) => isEl(c, 'head')),
    body: html.children.find((c) => isEl(c, 'body')),
    mode,
    reformatted: wanted ? text !== raw : false,
  };
}

/** Temp file + rename. `wx` so a planted symlink cannot make us write through it,
 *  and the target's own mode is restored so `fmt -w` never widens permissions.
 *  A failed write removes the temp file (serve.js has the async twin of this
 *  recipe — change both or neither). */
function writeAtomic(file, text, bytes = null) {
  const tmp = `${file}.neodoc-${process.pid}.tmp`;
  let mode = 0o644;
  try { mode = statSync(file).mode & 0o777; } catch { /* new file */ }
  const data = bytes ?? text;
  const fd = openSync(tmp, 'wx', 0o600);
  try {
    writeFileSync(fd, data);
    chmodSync(tmp, mode);
    renameSync(tmp, file);
  } catch (e) {
    try { closeSync(fd); } catch { /* already closed */ }
    try { unlinkSync(tmp); } catch { /* nothing to clean up */ }
    throw e;
  }
  closeSync(fd);
}

function saveDoc(doc, target = doc.file) {
  // Re-normalize so the invariant holds for every mutation: what lands on disk
  // is canonical even when the edit itself produced a stray space or a wrapped
  // block (see docs/SPEC.md §4).
  normalizeDocument(doc.root, [], { style: doc.mode });
  const text = serialize(doc.root);
  if (target === '-') { process.stdout.write(text); return; }
  writeAtomic(target, text);
  for (const w of doc.warnings) err(`${target}: ${cleanWarning(w)}`);
  out(`${target}  ${Buffer.byteLength(text)} bytes${doc.reformatted ? '  (was not canonical: reformatted)' : ''}`);
}

function fragmentDoc(nodes, title) {
  const skeleton = '<!doctype html><html data-neodoc="1" lang="en"><head><title></title></head><body></body></html>';
  const doc = docFrom(skeleton, 'inline');
  const html = doc.root.children.find((c) => isEl(c, 'html'));
  html.children.find((c) => isEl(c, 'head')).children.find((c) => isEl(c, 'title')).children = [{ type: 'text', text: title }];
  html.children.find((c) => isEl(c, 'body')).children = nodes;
  return doc;
}

function inBody(doc, node, parents) {
  for (let p = node; p; p = parents.parentOf(p)) if (p === doc.head) return false;
  return true;
}

function bodyHits(doc, selector) {
  const hits = queryAll(doc.html, selector);
  // "No match" is a document fact, not a usage error: SPEC §7 gives it exit 1,
  // the same as `get`. A selector that does not parse stays a usage error (2).
  if (!hits.length) { const e = new Error(`no element matches selector: ${selector}`); e.noMatch = true; throw e; }
  // One parent map for all hits: asking `parentOf` per hit re-walked the whole
  // tree for each of them, so `get p` on a 4 MB document spent a second here.
  const parents = treeIndex(doc.root);
  const outside = hits.filter((h) => !inBody(doc, h.node, parents));
  if (outside.length) throw new Error(`selector matched outside <body>: ${selector}`);
  return hits;
}

function linesOf(node) {
  const lines = [];
  emitBlock(node, 0, lines);
  return lines.join('\n');
}

/** Text of the fragment given by --md/--html/--file/--stdin. */
function fragmentSource(flags) {
  if (flags.md !== undefined && flags.md !== true) return markdown(flags.md);
  if (flags.html !== undefined) return normalizeFragment(String(flags.html));
  if (flags.file) {
    const text = flags.file === '-' ? readStdin() : readText(String(flags.file));
    return maybeMarkdown(text, flags.md === true);
  }
  if (flags.stdin) return maybeMarkdown(readStdin(), flags.md === true);
  throw new Error('needs one of --md, --html, --file, --stdin');
}

function markdown(text) {
  const { html } = fromMarkdown(text);
  return normalizeFragment(html);
}

function maybeMarkdown(text, asMarkdown) {
  if (!asMarkdown) return normalizeFragment(text);
  return markdown(text);
}

// -------------------------------------------------------------------- commands

function cmdFmt(args) {
  if (!args.positional.length) return fail('fmt: expected at least one FILE');
  let bad = 0;
  for (const file of args.positional) {
    const raw = readText(file);
    const { text, warnings } = format(raw, { style: args.flags.style ?? (hasStyle(raw) ? 'inline' : 'none') });
    for (const w of warnings) err(`${file}: ${w}`);
    if (args.flags.check) {
      if (text === raw) out(`${file}: ok`);
      else {
        // The most common cross-platform surprise: a CRLF checkout. Say so.
        err(`${file}: not canonical${raw.includes('\r\n') ? ' (CRLF line endings — the canonical form is LF)' : ''}`);
        bad++;
      }
      continue;
    }
    if (args.flags.w || args.flags.write) {
      writeAtomic(file, text);
      out(`${file}  ${Buffer.byteLength(text)} bytes${text === raw ? '  (unchanged)' : ''}`);
    } else process.stdout.write(text);
  }
  return bad ? 1 : 0;
}

function cmdLint(args) {
  if (!args.positional.length) return fail('lint: expected at least one FILE');
  const report = [];
  let bad = 0;
  for (const file of args.positional) {
    if (args.flags.fix) {
      const raw = readText(file);
      const fixed = format(raw, { style: hasStyle(raw) ? 'inline' : 'none' }).text;
      if (fixed !== raw) writeAtomic(file, fixed);
    }
    const findings = lint(readText(file)).map((f) => ({ file, ...f }));
    report.push(...findings);
    if (findings.some((f) => f.severity === 'error')) bad = 1;
  }
  if (args.flags.json) out(JSON.stringify({ ok: bad === 0, findings: report }, null, 2));
  else for (const f of report) out(`${f.file}:${f.line}: ${f.severity} ${f.rule}: ${f.message}`);
  return bad;
}

function cmdNew(args) {
  const file = args.positional[0];
  const fromStdin = args.flags.stdin || file === '-';
  const nodes = fromStdin
    ? markdown(readStdin()).nodes
    : [
      { type: 'element', name: 'h1', attrs: {}, children: [{ type: 'text', text: 'Untitled' }] },
      { type: 'element', name: 'p', attrs: {}, children: [] },
    ];
  const fallbackTitle = (fromStdin ? firstHeadingText(nodes) : null)
    ?? (file && file !== '-' ? stripExt(basename(file)) : 'Untitled');
  const title = String(args.flags.title ?? fallbackTitle);
  const doc = { ...fragmentDoc(nodes, title), file: file ?? '-', reformatted: false };
  if (!file || file === '-') { process.stdout.write(serialize(doc.root)); return 0; }
  saveDoc(doc);
  return 0;
}

function cmdGet(args) {
  const [file, selector] = args.positional;
  if (!file || !selector) return fail('get: usage: neodoc get FILE SELECTOR');
  const doc = openDoc(file, { serialize: false });
  const hits = queryAll(doc.html, selector);
  if (args.flags.json) {
    const ix = treeIndex(doc.html);
    out(JSON.stringify({
      ok: hits.length > 0,
      file,
      count: hits.length,
      matches: hits.map((h) => ({
        path: ix.pathOf(h.node),
        tag: h.node.name,
        id: h.node.attrs.id ?? null,
        attrs: h.node.attrs,
        text: textOf(h.node),
        html: linesOf(h.node),
      })),
    }, null, 2));
  } else {
    const ix = treeIndex(doc.html);
    for (const h of hits) out(`${ix.pathOf(h.node)}\t${args.flags.text ? textOf(h.node) : linesOf(h.node)}`);
  }
  return hits.length ? 0 : 1;
}

function cmdSet(args) {
  const [file, selector] = args.positional;
  if (!file || !selector) return fail('set: usage: neodoc set FILE SELECTOR (--md S | --html S | --file F | --stdin)');
  const doc = openDoc(file);
  const [hit] = bodyHits(doc, selector);
  const { nodes } = fragmentSource(args.flags);
  if (!nodes.length) throw new Error('set: the replacement is empty (use rm to delete)');
  if (INLINE.has(hit.node.name) && nodes.some((n) => n.type === 'element' && !INLINE.has(n.name))) {
    throw new Error(`set: cannot put block content into inline <${hit.node.name}>`);
  }
  renumberThreads(doc, nodes);
  hit.parent.children.splice(hit.index, 1, ...nodes);
  saveDoc(doc);
  return 0;
}

function cmdAdd(args) {
  const [file] = args.positional;
  const mode = ['before', 'after', 'into'].find((k) => args.flags[k] !== undefined);
  if (!file || !mode) return fail('add: usage: neodoc add FILE (--before SEL | --after SEL | --into SEL) (--md S | --html S | --file F | --stdin)');
  const flagValue = args.flags[mode];
  const target = String(flagValue === true ? args.positional[1] : flagValue);
  if (target === 'undefined') throw new Error(`add: --${mode} needs a selector`);
  const doc = openDoc(file);
  const [hit] = bodyHits(doc, target);
  const { nodes } = fragmentSource(args.flags);
  renumberThreads(doc, nodes);
  if (mode === 'into') {
    if (INLINE.has(hit.node.name)) throw new Error(`add: <${hit.node.name}> cannot contain blocks`);
    // `--into 'ul' --md '- x'` means "add an item", not "nest a list": when the
    // fragment's tag matches the target's, splice in the fragment's children.
    const merged = nodes.flatMap((n) => (n.type === 'element' && n.name === hit.node.name ? n.children : [n]));
    hit.node.children.push(...merged);
  } else hit.parent.children.splice(mode === 'before' ? hit.index : hit.index + 1, 0, ...nodes);
  saveDoc(doc);
  return 0;
}

function cmdRm(args) {
  const [file, selector] = args.positional;
  if (!file || !selector) return fail('rm: usage: neodoc rm FILE SELECTOR');
  const doc = openDoc(file);
  const hits = bodyHits(doc, selector);
  const byParent = new Map();
  for (const h of hits) {
    if (!byParent.has(h.parent)) byParent.set(h.parent, []);
    byParent.get(h.parent).push(h.index);
  }
  for (const [parent, indexes] of byParent) {
    for (const index of indexes.sort((a, b) => b - a)) parent.children.splice(index, 1);
  }
  saveDoc(doc);
  out(`removed ${hits.length} block(s)`);
  return 0;
}

/** A fragment's comment ids always start at `c1`, and the document may already
 *  use those: renumber the fragment's `data-c`/`data-thread` pairs past every id
 *  the document has, keeping each mark↔thread pair on one id (SPEC §5). */
function renumberThreads(doc, nodes) {
  let next = 0;
  for (const n of descendants(doc.root)) {
    const m = /^c(\d+)$/.exec(n.attrs?.['data-c'] ?? n.attrs?.['data-thread'] ?? '');
    if (m) next = Math.max(next, Number(m[1]));
  }
  const map = new Map();
  for (const n of nodes.flatMap((top) => [top, ...descendants(top)])) {
    for (const key of ['data-c', 'data-thread']) {
      const id = n.attrs?.[key];
      // Attrs are strings or absent; anything else is not a comment id.
      if (!id || id[0] !== 'c') continue;
      if (!map.has(id)) map.set(id, `c${++next}`);
      n.attrs[key] = map.get(id);
    }
  }
}

function cmdId(args) {
  const [file] = args.positional;
  const selector = args.flags.for;
  const id = args.flags.as;
  if (!file || !selector || !id) return fail('id: usage: neodoc id FILE --for SELECTOR --as NAME');
  const doc = openDoc(file);
  const [hit] = bodyHits(doc, selector);
  // Walk the tree rather than build `[id="…"]`: an id may hold a quote, and the
  // selector engine has no way to escape one inside an attribute value.
  let taken = false;
  for (const n of descendants(doc.html)) {
    if (n.type === 'element' && n.attrs && n.attrs.id === String(id)) { taken = true; break; }
  }
  if (taken) throw new Error(`id "${id}" is already used`);
  hit.node.attrs.id = String(id);
  saveDoc(doc);
  return 0;
}

function cmdNote(args) {
  const [sub, file, selector] = args.positional;
  if (!sub || !file) return fail('note: usage: neodoc note add|ls|reply|done|undo|rm FILE [...]');
  const doc = openDoc(file);
  const author = String(args.flags.by ?? process.env.USER ?? process.env.USERNAME ?? 'unknown');
  const at = String(args.flags.at ?? now());

  if (sub === 'ls') {
    const state = args.flags.open ? 'open' : args.flags.done ? 'resolved' : 'all';
    const items = listComments(doc.html).filter((c) => state === 'all' || c.state === state);
    if (args.flags.json) out(JSON.stringify({ ok: true, count: items.length, notes: items }, null, 2));
    else for (const c of items) out(`${c.id}  ${c.state}  ${c.path}\n    "${c.anchorText}"\n    ${c.author} ${c.at}: ${c.text}`);
    return 0;
  }
  if (sub === 'add') {
    if (args.flags.say === undefined) throw new Error('note add: needs --say "text"');
    const on = args.flags.on === undefined ? undefined : String(args.flags.on).trim();
    if (on === '') throw new Error('note add: --on needs a selector (leave it out to annotate the whole block)');
    const info = addComment(doc.html, {
      body: doc.html,
      selector,
      quote: on,
      text: String(args.flags.say),
      author,
      at,
    });
    saveDoc(doc);
    out(`note ${info.id} ${info.anchor ? `on "${textOf(info.anchor)}"` : '(on the block, no anchor text)'}`);
    return 0;
  }
  const id = selector;
  if (sub === 'reply') replyToComment(doc.html, id, { text: String(args.flags.say ?? ''), author, at });
  else if (sub === 'done') resolveComment(doc.html, id, true);
  else if (sub === 'undo') resolveComment(doc.html, id, false);
  else if (sub === 'rm') {
    const dropped = removeComment(doc.html, id);
    // `note done`/`reply` throw for an unknown id; `rm` used to succeed silently and
    // rewrite (and reformat) the file for a typo.
    if (!dropped.marks && !dropped.threads) throw new Error(`no comment thread ${id}`);
  }
  else return fail(`note: unknown subcommand "${sub}"`);
  saveDoc(doc);
  return 0;
}

function cmdAccept(args) {
  return foldChanges(args, 'accept');
}

function cmdReject(args) {
  return foldChanges(args, 'reject');
}

function foldChanges(args, mode) {
  const [file, selector] = args.positional;
  if (!file) return fail(`${mode}: usage: neodoc ${mode} FILE [SELECTOR]`);
  const doc = openDoc(file);
  const apply = mode === 'accept' ? acceptChanges : rejectChanges;
  const counts = apply(doc.html, selector);
  const total = (counts.ins ?? 0) + (counts.del ?? 0);
  if (total === 0) {
    // Nothing to fold: do not rewrite (and reformat) the file, and say so with the
    // documented no-match exit code, so a typo in SELECTOR cannot look like success.
    out(`${mode}: no tracked changes matched${selector ? ` ${selector}` : ''}`);
    return 1;
  }
  saveDoc(doc);
  out(`${mode}ed ${counts.ins ?? 0} insertion(s) and ${counts.del ?? 0} deletion(s)`);
  return 0;
}

async function cmdImport(args) {
  const [source] = args.positional;
  const ext = source && source !== '-' ? extname(source).toLowerCase() : '';
  const format = String(args.flags.format ?? (ext === '.docx' ? 'docx' : ext === '.html' || ext === '.htm' ? 'html' : 'md'));
  let nodes, warnings = [], title;

  if (format === 'docx') {
    const { fromDocx } = await import('./docx-import.js');
    if (!source || source === '-') return fail('import: --format=docx needs a .docx file, not stdin');
    const got = await fromDocx(readFileSync(source), { fallbackTitle: stripExt(basename(source)) });
    ({ nodes, warnings, title } = got);
  } else if (format === 'html') {
    const text = source && source !== '-' ? readText(source) : readStdin();
    const { fromHtml } = await import('./html-import.js');
    const got = fromHtml(text, {
      fallbackTitle: source ? stripExt(basename(source)) : 'Untitled',
      base: args.flags.base ? String(args.flags.base) : '',
    });
    ({ nodes, warnings, title } = got);
    if (source && source !== '-') inlineLocalImages(nodes, dirname(resolve(source)));
    if (args.flags['inline-images']) await inlineRemoteImages(nodes);
  } else if (format === 'md') {
    const text = source && source !== '-' ? readText(source) : readStdin();
    const got = markdown(text);
    nodes = got.nodes;
    warnings = got.warnings;
    title = firstHeadingText(nodes) ?? (source ? stripExt(basename(source)) : 'Untitled');
  } else {
    return fail(`import: unknown format "${format}" — one of md, html, docx`);
  }

  for (const w of warnings) err(`import: ${cleanWarning(w)}`);
  const doc = { ...fragmentDoc(nodes, title), file: outputPath(args.flags, '-'), reformatted: false };
  saveDoc(doc, doc.file);
  return 0;
}

const MIME_BY_EXT = {
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
  '.webp': 'image/webp', '.bmp': 'image/bmp', '.svg': 'image/svg+xml', '.avif': 'image/avif',
};

const PRIVATE_V4 = [
  [/^0\./, 'this network'], [/^10\./, 'private'], [/^100\.(6[4-9]|[7-9]\d|1[01]\d|12[0-7])\./, 'CGNAT'],
  [/^127\./, 'loopback'], [/^169\.254\./, 'link-local'], [/^172\.(1[6-9]|2\d|3[01])\./, 'private'],
  [/^192\.0\.0\./, 'IETF'], [/^192\.0\.2\./, 'documentation'], [/^192\.168\./, 'private'],
  [/^198\.(1[8-9]|2\d|3[01])\./, 'benchmark'], [/^198\.51\.100\./, 'documentation'],
  [/^203\.0\.113\./, 'documentation'], [/^22[4-9]\.|^2[3-5]\d\./, 'multicast/reserved'],
  [/^255\.255\.255\.255$/, 'broadcast'],
];

/** The reason an IP is not public, or `''` when it is. */
export function privateAddress(address) {
  const ip = String(address).toLowerCase().replace(/^\[|\]$/g, '');
  if (net.isIPv4(ip)) {
    for (const [re, why] of PRIVATE_V4) if (re.test(ip)) return why;
    return '';
  }
  if (!net.isIPv6(ip)) return '';
  if (ip === '::' || ip === '::1') return 'loopback';
  if (/^f[cd]/.test(ip)) return 'unique-local';
  if (/^fe[89ab]/.test(ip)) return 'link-local';
  if (/^ff/.test(ip)) return 'multicast';
  // IPv4-mapped (::ffff:a.b.c.d) and NAT64 (64:ff9b::a.b.c.d) hide an IPv4 address,
  // in dotted form or in the hex pair form (`::ffff:7f00:1` is 127.0.0.1).
  const mapped = /(?:^|:)((?:\d{1,3}\.){3}\d{1,3})$/.exec(ip);
  if (mapped) return privateAddress(mapped[1]) || 'IPv4-mapped';
  const hex4 = /(?:^|:)([0-9a-f]{1,4}):([0-9a-f]{1,4})$/.exec(ip);
  const embedded = ['::ffff:', '64:ff9b::'].some((prefix) => ip.startsWith(prefix));
  if (embedded && hex4) {
    const hi = parseInt(hex4[1], 16);
    const lo = parseInt(hex4[2], 16);
    const v4 = `${hi >> 8}.${hi & 255}.${lo >> 8}.${lo & 255}`;
    return privateAddress(v4) || (ip.startsWith('64:ff9b:') ? 'NAT64' : 'IPv4-mapped');
  }
  if (ip.startsWith('64:ff9b:')) return 'NAT64';
  return '';
}

/** Refuse a URL that would make `--inline-images` reach this machine or its LAN. */
async function isPublicUrl(href) {
  let url;
  try { url = new URL(href); } catch { return false; }
  if (!/^https?:$/.test(url.protocol)) return false;
  const host = url.hostname.replace(/^\[|\]$/g, '');
  if (net.isIP(host)) return !privateAddress(host);
  try {
    const { lookup } = await import('node:dns/promises');
    const addresses = await lookup(host, { all: true });
    return addresses.length > 0 && addresses.every(({ address }) => !privateAddress(address));
  } catch { return false; }
}

/** `fetch` with redirects followed by hand, re-checking every hop (SSRF). */
async function fetchPublic(url, { hops = 3 } = {}) {
  for (let hop = 0; hop <= hops; hop++) {
    if (!await isPublicUrl(url)) throw new Error('not a public http(s) URL');
    const res = await fetch(url, { redirect: 'manual', signal: AbortSignal.timeout(10_000) });
    if (res.status >= 300 && res.status < 400 && res.headers.get('location')) {
      if (hop === hops) throw new Error('too many redirects');
      url = new URL(res.headers.get('location'), url).href;
      continue;
    }
    return res;
  }
  throw new Error('too many redirects');
}

/** Read at most `limit` bytes of a response body. */
async function readCapped(res, limit) {
  const declared = Number(res.headers.get('content-length') ?? 0);
  if (declared > limit) throw new Error(`${declared} bytes is over the limit`);
  const reader = res.body?.getReader();
  if (!reader) return new Uint8Array(0);
  const chunks = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > limit) { await reader.cancel(); throw new Error('response is over the size limit'); }
    chunks.push(value);
  }
  const out = new Uint8Array(total);
  let at = 0;
  for (const c of chunks) { out.set(c, at); at += c.length; }
  return out;
}

/** Remote images → data URIs, when the page cannot be carried by reference. */
async function inlineRemoteImages(nodes) {
  const jobs = [];
  const walk = (n) => {
    if (n.type !== 'element') return;
    if (n.name === 'img' && /^https?:/i.test(n.attrs.src || '')) jobs.push(n);
    (n.children || []).forEach(walk);
  };
  nodes.forEach(walk);
  for (const node of jobs) {
    const src = node.attrs.src;
    try {
      const res = await fetchPublic(src);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const type = res.headers.get('content-type')?.split(';')[0] || 'application/octet-stream';
      if (!/^image\//.test(type)) throw new Error(`not an image (${type})`);
      const bytes = await readCapped(res, 25 * 1024 * 1024);
      node.attrs.src = `data:${type};base64,${Buffer.from(bytes).toString('base64')}`;
    } catch (e) {
      err(`import: could not inline ${cleanWarning(src)}: ${cleanWarning(e.message)}`);
    }
  }
}

/** Local `img` references become data URIs so the result stands alone. */
function inlineLocalImages(nodes, baseDir) {
  const root = realpathSync(resolve(baseDir));
  const MAX_IMAGE = 25 * 1024 * 1024;
  const walk = (n) => {
    if (n.type !== 'element') return;
    if (n.name === 'img' && n.attrs.src && !/^[a-z][a-z0-9+.-]*:/i.test(n.attrs.src)) {
      const candidate = resolve(root, n.attrs.src);
      try {
        // `resolve` is lexical: a symlink inside the directory could point anywhere.
        // The real path must stay under the document's own directory, and only a
        // regular file with an image extension is embedded.
        const file = realpathSync(candidate);
        const inside = file === root || file.startsWith(root + sep);
        const ext = extname(file).toLowerCase();
        const stat = statSync(file);
        if (!inside) err(`import: not embedding ${n.attrs.src}: outside ${root}`);
        else if (!stat.isFile()) err(`import: not embedding ${n.attrs.src}: not a regular file`);
        else if (!MIME_BY_EXT[ext]) err(`import: not embedding ${n.attrs.src}: not an image`);
        else if (stat.size > MAX_IMAGE) err(`import: not embedding ${n.attrs.src}: ${stat.size} bytes is over the 25 MB limit`);
        else {
          const bytes = readFileSync(file);
          n.attrs.src = `data:${MIME_BY_EXT[ext]};base64,${bytes.toString('base64')}`;
        }
      } catch {
        /* the reference stays; the reader resolves it */
      }
    }
    (n.children || []).forEach(walk);
  };
  nodes.forEach(walk);
}

function outputPath(flags, fallback) {
  if (flags.o === undefined) return fallback;
  if (flags.o === true) throw new Error('-o needs a path (use -o - for stdout)');
  return flags.o;
}

/**
 * Editors whose HTML reader is CSS1-level (LibreOffice Writer) honor
 * `text-align` only from inline styles and draw cell borders only from the
 * `border` attribute. Browsers ignore both hints wherever THEME_CSS already
 * speaks, so the duplicates cost a browser nothing.
 */
function legacyHtmlHints(nodes) {
  for (const n of nodes) {
    if (n.type !== 'element') continue;
    const align = n.attrs['data-align'];
    if (align && (n.name === 'p' || n.name === 'td' || n.name === 'th')) {
      n.attrs.style = `text-align: ${align};`;
    }
    if (n.name === 'table') {
      n.attrs.border = '1';
      n.attrs.cellspacing = '0';
    }
    legacyHtmlHints(n.children || []);
  }
}

function firstHeadingText(nodes) {
  for (const node of nodes) {
    if (node.type === 'element' && /^h[1-6]$/.test(node.name)) return textOf(node);
  }
  return null;
}

async function cmdMd(args) {
  return convert(args, 'md');
}

async function cmdDocx(args) {
  return convert(args, 'docx');
}

/** Standalone HTML: the document as a browser renders it, theme inlined, local
 *  images embedded, so one file carries everything. */
function cmdHtml(args) {
  const [file] = args.positional;
  if (!file) return fail('html: usage: neodoc html FILE [-o OUT]');
  const doc = openDoc(file, { serialize: false });
  normalizeDocument(doc.root, [], { style: 'inline' });
  // `normalizeDocument` rebuilds head and body, so mutations must attach to the
  // rebuilt nodes — the pre-normalize references are detached copies.
  const html = doc.root.children.find((c) => isEl(c, 'html'));
  const liveBody = html.children.find((c) => isEl(c, 'body')).children;
  inlineLocalImages(liveBody, dirname(resolve(file)));
  legacyHtmlHints(liveBody);
  const text = serialize(doc.root);
  const target = outputPath(args.flags, `${stripExt(file)}.standalone.html`);
  if (target !== '-' && resolve(target) === resolve(file)) {
    return fail('html: refusing to overwrite the input; use -o OUT');
  }
  for (const w of doc.warnings) err(`html: ${cleanWarning(w)}`);
  if (target === '-') process.stdout.write(text);
  else { writeAtomic(target, text); out(`${target}  ${Buffer.byteLength(text)} bytes`); }
  return 0;
}

async function cmdPdf(args) {
  return convert(args, 'pdf');
}

async function convert(args, kind) {
  const [file] = args.positional;
  if (!file) return fail(`${kind}: usage: neodoc ${kind} FILE [-o OUT]`);
  const doc = openDoc(file, { serialize: false });
  const target = outputPath(args.flags, kind === 'md'
    ? `${stripExt(file)}.md`
    : `${stripExt(file)}.${kind}`);
  if (kind === 'md') {
    const md = toMarkdown(doc.body, { comments: String(args.flags.comments ?? 'html') });
    if (target === '-') process.stdout.write(md);
    else { writeAtomic(target, md); out(`${target}  ${Buffer.byteLength(md)} bytes`); }
    return 0;
  }
  // Loaded on demand so every other command skips the converters and, more
  // importantly, serve.js — whose node:http import alone costs ~15ms of startup.
  const meta = {
    title: textOf(doc.head.children.find((c) => isEl(c, 'title')) ?? { children: [] }),
    author: metaOf(doc, 'author'),
    date: metaOf(doc, 'date'),
    lang: doc.html.attrs.lang,
    resolveImage: imageResolver(dirname(resolve(file))),
  };
  let bytes;
  if (kind === 'pdf') {
    const { toPdf } = await import('./pdf.js');
    const result = await toPdf(doc.body, { ...meta, version: VERSION });
    for (const w of result.warnings) err(`pdf: ${cleanWarning(w)}`);
    bytes = result.bytes;
  } else {
    const { toDocx } = await import('./docx.js');
    const warnings = [];
    bytes = await toDocx(doc.body, { ...meta, warnings });
    for (const w of warnings) err(`docx: ${cleanWarning(w)}`);
  }
  if (target === '-') process.stdout.write(Buffer.from(bytes));
  else { writeAtomic(target, null, bytes); out(`${target}  ${bytes.length} bytes`); }
  return 0;
}

function metaOf(doc, name) {
  const meta = doc.head.children.find((c) => isEl(c, 'meta') && c.attrs.name === name);
  return meta ? meta.attrs.content : undefined;
}

/** `neodoc diff A B`: what changed between two documents, block by block. Both
 *  sides are canonicalized first, so a reformat or a rewrapped attribute is not a
 *  change; exit 1 when they differ (the diff(1) convention). */
function cmdDiff(args) {
  const [aFile, bFile] = args.positional;
  if (!aFile || !bFile) return fail('diff: usage: neodoc diff FILE_A FILE_B [--markdown] [--json]');
  const a = openDoc(aFile, { serialize: false });
  const b = openDoc(bFile, { serialize: false });
  const ops = diffBodies(bodyBlocks(a.body), bodyBlocks(b.body));
  const asMarkdown = args.flags.markdown === true;
  const render = (node) => {
    if (!asMarkdown || node.type !== 'element') return linesOf(node);
    return toMarkdown({ type: 'element', name: 'body', attrs: {}, children: [node] }, { comments: 'html' }).trimEnd();
  };
  const titleOf = (doc) => (doc.head ? linesOf(doc.head.children.find((c) => isEl(c, 'title')) ?? { type: 'element', name: 'title', attrs: {}, children: [] }) : '');
  const titleA = titleOf(a);
  const titleB = titleOf(b);
  const changed = ops.some((op) => op.op !== 'same') || titleA !== titleB;
  const s = summarize(ops);
  if (args.flags.json) {
    out(JSON.stringify({
      ok: !changed,
      a: aFile,
      b: bFile,
      title: titleA === titleB ? null : { a: titleA, b: titleB },
      summary: s,
      hunks: hunksOf(ops, render),
    }, null, 2));
    return changed ? 1 : 0;
  }
  if (!changed) { out(`${aFile} and ${bFile} are the same document`); return 0; }
  out(`--- ${aFile}`);
  out(`+++ ${bFile}`);
  if (titleA !== titleB) {
    out(`~ title ${titleA ? `- ${titleA}` : '(none)'}`);
    out(`~ title ${titleB ? `+ ${titleB}` : '(none)'}`);
  }
  for (const hunk of hunksOf(ops, render)) {
    out(`@@ -${hunk.aStart},${hunk.aCount} +${hunk.bStart},${hunk.bCount} @@`);
    for (const line of hunk.lines) out(line);
  }
  out(`summary: ${s.replaced} replaced, ${s.added} added, ${s.removed} removed, ${s.same} unchanged`);
  return 1;
}

/** Edit an existing .docx in place, without converting it (docs/WORD-EDITING.md). Always prints JSON. */
async function cmdWord(args) {
  const [action, file, other] = args.positional;
  const usage = 'word: usage: neodoc word inspect|read FILE, word edit FILE EDITS.json -o OUT, word verify BEFORE AFTER';
  const print = (value) => out(JSON.stringify(value, null, 2));
  if (!file) return fail(usage);
  const bytes = new Uint8Array(readFileSync(file));
  if (action === 'inspect') {
    const { inspect, openWord } = await import('./word-model.js');
    print(await inspect(await openWord(bytes)));
    return 0;
  }
  if (action === 'read') {
    const { openWord, outline } = await import('./word-model.js');
    const view = outline(await openWord(bytes));
    const total = view.paragraphs.length;
    if (args.flags.range !== undefined) {
      const m = /^(\d+)-(\d+)$/.exec(String(args.flags.range));
      if (!m) return fail('word read: --range looks like 1-200');
      view.paragraphs = view.paragraphs.slice(Math.max(0, Number(m[1]) - 1), Number(m[2]));
    }
    if (args.flags.find !== undefined) {
      const wanted = String(args.flags.find).toLowerCase();
      view.paragraphs = view.paragraphs.filter((p) => p.text.toLowerCase().includes(wanted));
    }
    print({ ...view, total });
    return 0;
  }
  if (action === 'verify' && other) {
    const { compareWord } = await import('./word-verify.js');
    const report = await compareWord(bytes, new Uint8Array(readFileSync(other)));
    print(report);
    return report.ok ? 0 : 1;
  }
  if (action === 'edit' && other) {
    const target = args.flags.o;
    if (target === undefined || target === true || target === '-') return fail('word edit: -o OUT is required; the source file is never overwritten');
    if (existsSync(target)) return fail(`word edit: ${target} already exists; choose a new name`);
    let request;
    try { request = JSON.parse((other === '-' ? readStdin() : readText(other)).replace(/^\ufeff/, '')); } catch (e) { return fail(`word edit: ${other}: ${e.message}`); }
    const { editWord } = await import('./word-edit.js');
    // The calling program can protect text here; the agent's own request cannot undo it.
    const guard = args.flags.protect === undefined ? [] : [String(args.flags.protect)];
    const { bytes: edited, ...report } = await editWord(bytes, { ...request, protect: [...(request?.protect ?? []), ...guard] });
    if (edited) writeAtomic(target, null, edited);
    print(edited ? { ...report, file: target } : report);
    return report.ok ? 0 : 1;
  }
  return fail(usage);
}

/** Group the ops into git-like hunks: maximal runs of change between `same`s.
 *  The hunk header counts *blocks* (1-based), not lines: a block is the unit a
 *  document is written and reviewed in. */
function hunksOf(ops, render) {
  const hunks = [];
  let run = [];
  const push = () => {
    if (!run.length) return;
    const aIdx = run.map((op) => op.ai).filter((i) => i !== undefined);
    const bIdx = run.map((op) => op.bi).filter((i) => i !== undefined);
    hunks.push({
      aStart: (aIdx.length ? Math.min(...aIdx) : Math.min(...bIdx) - 1) + 1,
      aCount: aIdx.length,
      bStart: (bIdx.length ? Math.min(...bIdx) : Math.min(...aIdx) - 1) + 1,
      bCount: bIdx.length,
      lines: run.flatMap((op) => render(op.a ?? op.b).split('\n').map((l) => `${op.op === 'del' ? '-' : '+'} ${l}`)),
    });
    run = [];
  };
  for (const op of ops) {
    if (op.op === 'same') push();
    else run.push(op);
  }
  push();
  return hunks;
}

/** A deletion paired with an insertion of the *same kind of block* is one
 *  replacement, not a delete plus an unrelated insert: a reviewer wants "3
 *  paragraphs rewritten", not "3 added, 3 removed". Different tags (a list
 *  replaced by a paragraph) stay separate. */
function summarize(ops) {
  let replaced = 0;
  let added = 0;
  let removed = 0;
  let same = 0;
  let run = [];
  const settle = () => {
    if (!run.length) return;
    const pool = new Map(); // tag -> queue of as-yet-unpaired deletions
    for (const op of run) {
      if (op.op === 'add') {
        const kind = op.b.type === 'comment' ? '#comment' : op.b.name;
        const q = pool.get(kind);
        if (q && q.length) { q.shift(); replaced++; }
        else added++;
      } else {
        const kind = op.a.type === 'comment' ? '#comment' : op.a.name;
        if (!pool.has(kind)) pool.set(kind, []);
        pool.get(kind).push(op);
      }
    }
    for (const q of pool.values()) removed += q.length;
    run = [];
  };
  for (const op of ops) {
    if (op.op === 'same') { settle(); same++; }
    else run.push(op);
  }
  settle();
  return { replaced, added, removed, same };
}

const MIME = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  webp: 'image/webp', svg: 'image/svg+xml', bmp: 'image/bmp', avif: 'image/avif',
};
/** A `data:` URI's media type is document input, so it must look like one. */
const MIME_TYPE = /^[a-z0-9][a-z0-9!#$&^_.+-]*\/[a-z0-9][a-z0-9!#$&^_.+-]*$/i;

function imageResolver(baseDir) {
  const root = resolve(baseDir);
  return (src) => {
    const data = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
    if (data) {
      const mime = MIME_TYPE.test(data[1]) ? data[1].toLowerCase() : 'application/octet-stream';
      try {
        const bytes = data[2] ? Buffer.from(data[3], 'base64') : Buffer.from(decodeURIComponent(data[3]));
        return { mime, bytes };
      } catch {
        return null; // a malformed percent escape is a broken image, not a crash
      }
    }
    if (/^https?:/i.test(src)) return null;
    // Confined to the document's own directory (docs/CLI.md): a document received
    // from someone else must not be able to name /etc/hostname or ~/.ssh/id_rsa and
    // have it embedded in the file we hand back.
    const path = resolve(root, src.replace(/^[/\\]+/, ''));
    if (path !== root && !path.startsWith(root + sep)) return null;
    if (!existsSync(path)) return null;
    let real = path;
    try { real = realpathSync(path); } catch { return null; }
    const rootReal = realpathSync(root);
    if (real !== rootReal && !real.startsWith(rootReal + sep)) return null;
    return { mime: MIME[extname(real).slice(1).toLowerCase()] ?? 'application/octet-stream', bytes: readFileSync(real) };
  };
}

function cmdCss() {
  process.stdout.write(THEME_CSS);
  return 0;
}

async function cmdBench(args) {
  const [file] = args.positional;
  if (!file) return fail('bench: usage: neodoc bench FILE [--rounds N]');
  const rounds = Number(args.flags.rounds ?? 15);
  const doc = openDoc(file);
  const raw = doc.raw;
  const rows = [];
  const measure = async (label, fn) => {
    await fn();
    const times = [];
    for (let i = 0; i < rounds; i++) {
      const t0 = performance.now();
      await fn();
      times.push(performance.now() - t0);
    }
    times.sort((a, b) => a - b);
    rows.push([label, times[Math.floor(times.length / 2)]]);
  };
  await measure('fmt', () => format(raw, { style: 'none' }));
  await measure('lint', () => lint(raw));
  await measure('parse', () => parse(doc.text));
  await measure('get p', () => queryAll(doc.html, 'p'));
  const { toDocx } = await import('./docx.js');
  const { toPdf } = await import('./pdf.js');
  await measure('to md', () => toMarkdown(doc.body, {}));
  await measure('to docx', () => toDocx(doc.body, { title: 'bench', resolveImage: () => null }));
  await measure('to pdf', () => toPdf(doc.body, { title: 'bench', resolveImage: () => null }));
  await measure('to html', () => format(doc.text, { style: 'inline' }));
  out(`${file}: ${raw.length} bytes, ${queryAll(doc.html, 'body > *').length} top-level blocks`);
  for (const [label, ms] of rows) out(`${label.padEnd(10)} ${ms.toFixed(1)} ms  (median of ${rounds})`);
  return 0;
}

/** SPEC §10: canonical fixtures are byte-stable, non-canonical inputs converge. */
function cmdTest(args) {
  const dir = args.positional[0] ?? 'fixtures';
  let bad = 0;
  const check = (label, ok, detail) => {
    if (!ok) bad++;
    out(`${ok ? 'PASS' : 'FAIL'} ${label}`);
    if (!ok && detail) out(`     ${detail}`);
  };
  for (const name of readdirSync(dir).filter((f) => f.endsWith('.nd.html')).sort()) {
    const file = join(dir, name);
    const text = readFileSync(file, 'utf8');
    const mode = hasStyle(text) ? 'inline' : 'none';
    const findings = lint(text);
    check(`${file} canonical`, format(text, { style: mode }).text === text, 'fmt would change this file');
    check(`${file} lint`, findings.length === 0, findings.map((f) => `line ${f.line}: ${f.rule}: ${f.message}`).join('; '));
  }
  const ncDir = join(dir, 'noncanonical');
  if (existsSync(ncDir)) {
    for (const name of readdirSync(ncDir).sort()) {
      const expected = join(dir, `${name.replace(/\.html?$/, '')}.nd.html`);
      if (!existsSync(expected)) { check(`${ncDir}/${name}`, false, `no ${expected} to compare against`); continue; }
      const want = readFileSync(expected, 'utf8');
      const got = format(readFileSync(join(ncDir, name), 'utf8'), { style: hasStyle(want) ? 'inline' : 'none' }).text;
      const firstDiff = got.split('\n').findIndex((l, i) => l !== want.split('\n')[i]);
      check(`${ncDir}/${name} → ${expected}`, got === want, `first differing line ${firstDiff + 1}`);
    }
  }
  out(bad ? `${bad} check(s) failed` : 'all checks passed');
  return bad ? 1 : 0;
}

async function cmdServe(args) {
  const file = args.positional[0];
  if (!file) return fail('serve: usage: neodoc serve FILE [--port N] [--open]');
  const { serve } = await import('./serve.js');
  await serve({ file: resolve(file), port: Number(args.flags.port ?? 8765), open: !!args.flags.open });
  return 0;
}

const COMMANDS = {
  new: cmdNew,
  fmt: cmdFmt,
  lint: cmdLint,
  test: cmdTest,
  get: cmdGet,
  set: cmdSet,
  add: cmdAdd,
  rm: cmdRm,
  id: cmdId,
  note: cmdNote,
  accept: cmdAccept,
  reject: cmdReject,
  import: cmdImport,
  md: cmdMd,
  docx: cmdDocx,
  pdf: cmdPdf,
  html: cmdHtml,
  css: cmdCss,
  bench: cmdBench,
  serve: cmdServe,
  diff: cmdDiff,
  word: cmdWord,
};

const USAGE = `neodoc ${VERSION} — plaintext HTML documents

  neodoc new [FILE] [--title T] [--stdin]     create (--stdin reads markdown)
  neodoc fmt [-w] [--check] [--style=inline|none] FILE...
  neodoc lint [--json] [--fix] FILE...
  neodoc test [DIR]                           conformance corpus

  neodoc get FILE SELECTOR [--json] [--text]
  neodoc set FILE SELECTOR (--md S | --html S | --file F | --stdin)
  neodoc add FILE (--before SEL | --after SEL | --into SEL) (--md S | --html S | --file F | --stdin)
  neodoc rm FILE SELECTOR
  neodoc id FILE --for SELECTOR --as NAME

  neodoc note add FILE SELECTOR --say T [--on QUOTE] [--by AUTHOR] [--at TS]
  neodoc note ls FILE [--json] [--open | --done]
  neodoc note reply FILE ID --say T
  neodoc note done|undo|rm FILE ID
  neodoc accept FILE [SELECTOR]               fold <ins>, drop <del>
  neodoc reject FILE [SELECTOR]

  neodoc import [FILE.md|.html|.docx] [-o OUT] [--format md|html|docx] [--base URL] [--inline-images]
                                              markdown / HTML / Word -> neodoc
  neodoc md FILE [-o OUT] [--comments html|critic|drop]
  neodoc docx FILE [-o OUT]
  neodoc pdf FILE [-o OUT]
  neodoc html FILE [-o OUT]                   standalone HTML (theme + images inlined)
  neodoc diff FILE_A FILE_B [--markdown] [--json]      semantic diff (blocks, not bytes)

  neodoc word inspect FILE.docx               metadata, controls, bookmarks, fields (JSON)
  neodoc word read FILE.docx [--find TEXT] [--range 1-200]
  neodoc word edit FILE.docx EDITS.json -o OUT.docx [--protect REGEX]
                                              lossless edits, as tracked changes
  neodoc word verify BEFORE.docx AFTER.docx   what a tool changed or lost

  neodoc serve FILE [--port N] [--open]
  neodoc bench FILE [--rounds N]
  neodoc css

Selectors are CSS (SPEC §7) matched against the whole document, so
\`body > section:nth-child(2) > p\` works. Writing commands save in place;
use -o - for stdout. Exit codes: 0 ok, 1 lint/--check violation, no match, or
diff found a difference, 2 usage error.`;
