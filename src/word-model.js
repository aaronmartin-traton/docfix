// A read model over an untouched .docx (docs/WORD-EDITING.md).
//
// Every paragraph is a list of items with offsets into the original XML. Text an
// edit must not reach (field results, content controls, existing revisions) stays
// visible to the agent and carries the reason it is locked.
//
// ponytail: only the main document part is modelled, and only files that bind the
// usual `w:` prefix; extend when a real document needs headers or another prefix.

import { openPackage } from './opc.js';
import { attr, child, decodeText, descendantsNamed, rawOffset, scanXml } from './xml-span.js';

const NS = /^http:\/\/(?:schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main|purl\.oclc\.org\/ooxml\/wordprocessingml\/main)$/;
const NS_W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const strictUtf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

const val = (node, name) => attr(child(node, name), 'w:val');

async function sha256(bytes) {
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
  return Array.from(digest, (b) => b.toString(16).padStart(2, '0')).join('');
}

export async function readXml(pkg, name) {
  const bytes = await pkg.read(name);
  if (!bytes) return null;
  let src;
  try { src = strictUtf8.decode(bytes); } catch { throw new Error(`${name}: not UTF-8`); }
  return { src, root: scanXml(src) };
}

const folderOf = (part) => part.slice(0, part.lastIndexOf('/') + 1);

/** Relationships of a part (`''` is the package itself), with internal targets resolved. */
async function relationsOf(pkg, part) {
  const folder = folderOf(part);
  const xml = await readXml(pkg, `${folder}_rels/${part.slice(folder.length)}.rels`);
  return (xml?.root.children ?? []).map((node) => {
    const target = attr(node, 'Target') ?? '';
    const external = attr(node, 'TargetMode') === 'External';
    const kind = (attr(node, 'Type') ?? '').split('/').pop();
    if (external) return { kind, external, target };
    // Part names resolve like URLs, against the folder of the part that names them.
    const { pathname } = new URL(target, `http://package/${folder}`);
    return { kind, external, target: decodeURIComponent(pathname.slice(1)) };
  });
}

/** Style id → name, outline level and numbering, with `basedOn` resolved. */
function readStyles(xml) {
  const styles = new Map();
  for (const node of xml?.root.children ?? []) {
    if (node.name !== 'w:style') continue;
    const pPr = child(node, 'w:pPr');
    styles.set(attr(node, 'w:styleId'), {
      name: val(node, 'w:name'),
      basedOn: val(node, 'w:basedOn'),
      outline: val(pPr, 'w:outlineLvl'),
      numId: val(child(pPr, 'w:numPr'), 'w:numId'),
      level: val(child(pPr, 'w:numPr'), 'w:ilvl'),
      isDefault: attr(node, 'w:type') === 'paragraph' && /^(?:1|true|on)$/.test(attr(node, 'w:default') ?? ''),
    });
  }
  return styles;
}

function inherited(styles, id, key) {
  const seen = new Set();
  for (let s = styles.get(id); s && !seen.has(s); s = styles.get(s.basedOn)) {
    if (s[key] !== undefined) return s[key];
    seen.add(s);
  }
  return undefined;
}

// ------------------------------------------------------------------ text runs

/** The text of a `w:t` as Word shows it, plus where it sits in the source. */
export function textOf(src, node) {
  const raw = src.slice(node.openEnd, node.closeStart);
  // Without xml:space="preserve", Word drops whitespace at both ends.
  const lead = attr(node, 'xml:space') === 'preserve' ? 0 : /^[ \t\r\n]*/.exec(raw)[0].length;
  const kept = lead === 0 && attr(node, 'xml:space') === 'preserve' ? raw : raw.slice(lead).replace(/[ \t\r\n]+$/, '');
  return { raw: kept, at: node.openEnd + lead, text: decodeText(kept).replace(/[\t\r\n]/g, ' ') };
}

export const rawIndex = (item, index) => item.at + rawOffset(item.raw, index);

const OBJECT = '\ufffc';
const IN_RUN = { 'w:tab': '\t', 'w:ptab': '\t', 'w:br': '\n', 'w:cr': '\n', 'w:noBreakHyphen': '\u2011', 'w:softHyphen': '' };
const HIDDEN = new Set(['w:instrText', 'w:delText', 'w:delInstrText']);
const WRAPPERS = new Set(['w:hyperlink', 'w:smartTag', 'w:customXml', 'w:dir', 'w:bdo']);
const IGNORED = new Set(['w:proofErr', 'w:lastRenderedPageBreak']);

function controlOf(node) {
  const pr = child(node, 'w:sdtPr');
  const lock = val(pr, 'w:lock');
  return {
    tag: val(pr, 'w:tag'),
    title: val(pr, 'w:alias'),
    bound: !!(child(pr, 'w:dataBinding') || child(pr, 'w15:dataBinding')),
    locked: lock === 'contentLocked' || lock === 'sdtContentLocked',
  };
}

const controlLock = (c) => `content control${c.title || c.tag ? ` "${c.title || c.tag}"` : ''}${c.bound ? ' (bound to a data store)' : ''}${c.locked ? ' (locked)' : ''}`;

/** Walk one paragraph. `fields` is the open-field stack: fields may span paragraphs. */
function readParagraph(src, node, fields) {
  const items = [];
  const bookmarks = [];
  const controls = [];
  let text = '';
  const add = (item, shown) => { items.push({ ...item, from: text.length, to: text.length + shown.length }); text += shown; };

  const run = (r, lock) => {
    for (const c of r.children) {
      if (c.name === 'w:rPr' || IGNORED.has(c.name)) continue;
      if (c.name === 'w:fldChar') {
        const type = attr(c, 'w:fldCharType');
        if (type === 'begin') fields.push(false);
        else if (type === 'separate' && fields.length) fields[fields.length - 1] = true;
        else if (type === 'end') fields.pop();
        add({ kind: 'mark', what: 'a field' }, '');
        continue;
      }
      const why = lock || (fields.length ? 'field result' : '') || (r.misc || c.misc ? 'unusual markup' : '');
      if (c.name === 'w:t') {
        if (fields.includes(false)) continue;
        const t = textOf(src, c);
        add({ kind: 'text', node: c, run: r, lock: why, raw: t.raw, at: t.at }, t.text);
      } else if (HIDDEN.has(c.name)) add({ kind: 'mark', what: c.name === 'w:instrText' ? 'a field' : 'deleted text' }, '');
      else add({ kind: 'object', what: c.name, run: r, lock: why }, IN_RUN[c.name] ?? OBJECT);
    }
  };

  const inline = (parent, lock) => {
    for (const c of parent.children) {
      if (c.name === 'w:pPr' || IGNORED.has(c.name)) continue;
      if (c.name === 'w:r') run(c, lock);
      else if (WRAPPERS.has(c.name)) inline(c, lock);
      else if (c.name === 'w:ins' || c.name === 'w:moveTo') inline(c, lock || 'tracked insertion');
      else if (c.name === 'w:del' || c.name === 'w:moveFrom') add({ kind: 'mark', what: 'a tracked deletion' }, '');
      else if (c.name === 'w:fldSimple') inline(c, lock || 'field result');
      else if (c.name === 'w:sdt') {
        const control = controlOf(c);
        controls.push(control);
        const content = child(c, 'w:sdtContent');
        if (content) inline(content, lock || controlLock(control));
      } else {
        if (c.name === 'w:bookmarkStart') bookmarks.push(attr(c, 'w:name'));
        const zeroWidth = /^w:(?:bookmark|commentRange|perm|move(?:From|To)Range|customXml\w+Range)/.test(c.name);
        add({ kind: zeroWidth ? 'mark' : 'object', what: c.name }, zeroWidth ? '' : OBJECT);
      }
    }
  };

  const openBefore = fields.length;
  inline(node, '');
  const pPr = child(node, 'w:pPr');
  const mark = child(pPr, 'w:rPr');
  return {
    node,
    pPr,
    items,
    bookmarks,
    controls,
    text,
    fieldBefore: openBefore > 0,
    fieldAfter: fields.length > 0,
    trackedMark: ['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'].some((name) => child(mark, name)),
  };
}

// ------------------------------------------------------------------- document

const CONTAINERS = new Set(['w:sdtContent', 'w:customXml', 'w:smartTag', 'w:ins', 'w:moveTo']);

function readBlocks(src, body, styles, hasIds) {
  const paragraphs = [];
  const fields = [];
  let tables = 0;
  let unread = 0;
  const defaultStyle = [...styles].find(([, s]) => s.isDefault)?.[0];

  const walk = (parent, where) => {
    for (const c of parent.children) {
      if (c.name === 'w:p') {
        const p = readParagraph(src, c, fields);
        const style = val(p.pPr, 'w:pStyle') ?? defaultStyle;
        const numPr = child(p.pPr, 'w:numPr');
        const numId = val(numPr, 'w:numId') ?? inherited(styles, style, 'numId');
        const outline = val(p.pPr, 'w:outlineLvl') ?? inherited(styles, style, 'outline');
        Object.assign(p, {
          index: paragraphs.length + 1,
          paraId: hasIds ? attr(c, 'w14:paraId') : undefined,
          style: styles.get(style)?.name ?? style,
          heading: outline !== undefined && Number(outline) < 9 ? Number(outline) + 1 : undefined,
          list: numId && numId !== '0' ? { numId, level: Number(val(numPr, 'w:ilvl') ?? inherited(styles, style, 'level') ?? 0) } : undefined,
          cell: where.cell,
          control: where.control,
        });
        paragraphs.push(p);
      } else if (c.name === 'w:tbl') walk(c, { ...where, rows: { seen: 0 }, cell: { table: ++tables } });
      else if (c.name === 'w:tr') walk(c, { ...where, columns: { seen: 0 }, cell: { table: where.cell?.table, row: ++where.rows.seen } });
      else if (c.name === 'w:tc') walk(c, { ...where, cell: { ...where.cell, column: ++where.columns.seen } });
      else if (c.name === 'w:sdt') walk(c, { ...where, control: where.control ?? controlOf(c) });
      else if (CONTAINERS.has(c.name)) walk(c, where);
      else if (c.name === 'mc:AlternateContent' || c.name === 'w:altChunk') unread++;
    }
  };
  walk(body, {});

  // `w14:paraId` survives edits elsewhere in the file; a position does not. Use the
  // position only when the id is missing or, against the spec, not unique.
  const uses = new Map();
  for (const p of paragraphs) if (p.paraId) uses.set(p.paraId, (uses.get(p.paraId) ?? 0) + 1);
  for (const p of paragraphs) p.id = uses.get(p.paraId) === 1 ? p.paraId : `#${p.index}`;
  return { paragraphs, unread };
}

/** Open a .docx for reading or editing. Throws when it cannot be edited losslessly. */
export async function openWord(bytes) {
  const pkg = openPackage(bytes);
  const main = (await relationsOf(pkg, '')).find((r) => r.kind === 'officeDocument')?.target;
  const xml = main && await readXml(pkg, main);
  if (!xml) throw new Error('no main document part: is this a Word file?');
  if (!NS.test(attr(xml.root, 'xmlns:w') ?? '')) throw new Error('the main part does not use the usual w: prefix; refusing to guess');
  const body = child(xml.root, 'w:body');
  if (!body) throw new Error('the main part has no body');
  const relations = await relationsOf(pkg, main);
  const partOf = (kind) => relations.find((r) => r.kind === kind && !r.external)?.target;
  const styles = readStyles(partOf('styles') && await readXml(pkg, partOf('styles')));
  const blocks = readBlocks(xml.src, body, styles, attr(xml.root, 'xmlns:w14') === NS_W14);
  return { pkg, main, ...xml, relations, partOf, ...blocks, revision: await sha256(bytes) };
}

const clean = (o) => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined && v !== false && !(Array.isArray(v) && !v.length)));

/** What an agent sees: one entry per paragraph, in document order. */
export function outline(doc) {
  const paragraphs = doc.paragraphs.map((p) => clean({
    n: p.index,
    id: p.id,
    text: p.text,
    style: p.style,
    heading: p.heading,
    list: p.list,
    cell: p.cell,
    control: p.control && clean(p.control),
    bookmarks: p.bookmarks,
    locked: p.items.flatMap((i) => (i.lock && i.to > i.from ? [{ text: p.text.slice(i.from, i.to), why: i.lock }] : [])),
  }));
  const boxes = [...descendantsNamed(doc.root, 'w:txbxContent')].length;
  const warnings = [];
  if (boxes) warnings.push(`${boxes} text box bodies are not listed (Word usually stores each box twice)`);
  if (doc.unread) warnings.push(`${doc.unread} alternate or embedded blocks are not listed`);
  return { revision: doc.revision, paragraphs, warnings };
}

// ----------------------------------------------------------------- inventory

const count = (list) => {
  const totals = {};
  for (const key of list) totals[key] = (totals[key] ?? 0) + 1;
  return totals;
};

/** The first word of each field instruction: `REF`, `SEQ`, `DOCPROPERTY`... */
function fieldCodes(doc) {
  const codes = [];
  for (const node of descendantsNamed(doc.root, 'w:fldSimple')) codes.push(attr(node, 'w:instr') ?? '');
  const open = [];
  for (const run of descendantsNamed(doc.root, 'w:r')) {
    for (const c of run.children) {
      const type = c.name === 'w:fldChar' && attr(c, 'w:fldCharType');
      if (type === 'begin') open.push('');
      else if (type === 'separate' && open.length) { codes.push(open.pop()); open.push(null); }
      else if (type === 'end' && open.length) { const code = open.pop(); if (code !== null) codes.push(code); }
      else if (c.name === 'w:instrText' && open.length && open[open.length - 1] !== null) open[open.length - 1] += decodeText(doc.src.slice(c.openEnd, c.closeStart));
    }
  }
  return codes.map((code) => code.trim().split(/\s+/)[0].toUpperCase() || '(empty)');
}

/** The things other systems key on. `compareWord` reports any that go missing. */
export function anchorsOf(doc) {
  const names = (tag, name) => Array.from(descendantsNamed(doc.root, tag), (n) => attr(n, name) ?? '');
  return {
    bookmarks: names('w:bookmarkStart', 'w:name'),
    contentControls: Array.from(descendantsNamed(doc.root, 'w:sdt'), (n) => { const c = controlOf(n); return c.tag ?? c.title ?? '(unnamed)'; }),
    fields: fieldCodes(doc),
    paragraphIds: doc.paragraphs.flatMap((p) => (p.paraId ? [p.paraId] : [])),
    comments: names('w:commentReference', 'w:id'),
  };
}

export async function protectionOf(doc) {
  const name = doc.partOf('settings');
  const node = name && child((await readXml(doc.pkg, name))?.root, 'w:documentProtection');
  return node && /^(?:1|true|on)$/i.test(attr(node, 'w:enforcement') ?? '') ? attr(node, 'w:edit') ?? 'unknown' : null;
}

async function propertiesOf(pkg, name) {
  const xml = await readXml(pkg, name);
  const found = {};
  for (const node of xml?.root.children ?? []) {
    const key = attr(node, 'name') ?? node.name.split(':').pop();
    const leaf = node.children[0] ?? node;
    found[key] = decodeText(xml.src.slice(leaf.openEnd, leaf.closeStart));
  }
  return found;
}

/** Everything in the file that another system might depend on. Contains document data: keep it local. */
export async function inspect(doc) {
  const names = doc.pkg.entries.map((e) => e.name);
  const anchors = anchorsOf(doc);
  return {
    revision: doc.revision,
    mainPart: doc.main,
    paragraphs: doc.paragraphs.length,
    withStableId: doc.paragraphs.filter((p) => p.id === p.paraId).length,
    styles: count(doc.paragraphs.map((p) => p.style ?? '(none)')),
    bookmarks: anchors.bookmarks,
    contentControls: Array.from(descendantsNamed(doc.root, 'w:sdt'), (n) => clean(controlOf(n))),
    fields: count(anchors.fields),
    comments: anchors.comments.length,
    trackedChanges: ['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo'].reduce((n, tag) => n + [...descendantsNamed(doc.root, tag)].length, 0),
    protection: await protectionOf(doc),
    signed: names.some((n) => n.startsWith('_xmlsignatures/')),
    sensitivityLabel: names.some((n) => /^docMetadata\/LabelInfo\.xml$/i.test(n)),
    properties: await propertiesOf(doc.pkg, 'docProps/core.xml'),
    customProperties: await propertiesOf(doc.pkg, 'docProps/custom.xml'),
    customXml: names.filter((n) => /^customXml\/item\d*\.xml$/i.test(n)),
    embedded: names.filter((n) => /\/embeddings\//.test(n)),
    externalLinks: doc.relations.filter((r) => r.external).length,
    parts: Object.fromEntries(doc.pkg.entries.map((e) => [e.name, e.size])),
  };
}
