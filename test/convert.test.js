// Format conversions: PDF export, DOCX import, HTML import/export (SPEC §8).
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, symlinkSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { deflateSync, crc32 } from 'node:zlib';
import { parse } from '../src/parse.js';
import { normalizeDocument, normalizeFragment, serialize } from '../src/format.js';
import { toPdf } from '../src/pdf.js';
import { toDocx } from '../src/docx.js';
import { fromDocx } from '../src/docx-import.js';
import { fromHtml } from '../src/html-import.js';
import { measure } from '../src/pdf-fonts.js';
import { privateAddress } from '../src/cli.js';

const CLI = fileURLToPath(new URL('../bin/neodoc.js', import.meta.url));

const cli = (args) => {
  const res = spawnSync(process.execPath, [CLI, ...args], { encoding: 'utf8' });
  return { status: res.status, stdout: res.stdout ?? '', stderr: res.stderr ?? '' };
};

const tmpFile = (name, text) => {
  const dir = mkdtempSync(join(tmpdir(), 'neodoc-convert-'));
  const path = join(dir, name);
  writeFileSync(path, text);
  return path;
};

const DOC = '<!doctype html>\n<html data-neodoc="1" lang="en">\n  <head>\n    <meta charset="utf-8">\n'
  + '    <title>t</title>\n    <meta content="neodoc 1.0.0" name="generator">\n  </head>\n  <body>\n'
  + '    <p>hi</p>\n  </body>\n</html>\n';

const bodyOf = (html) => {
  const { root } = parse(html);
  normalizeDocument(root, []);
  const el = root.children.find((c) => c.name === 'html');
  return el.children.find((c) => c.name === 'body');
};

const textOf = (nodes) => (nodes.children || nodes).map((n) => (n.type === 'text' ? n.text : ` ${textOf(n)} `)).join('');
const words = (s) => s.replace(/\s+/g, ' ').trim().split(' ').filter(Boolean);

// --------------------------------------------------------------- PDF checks

/** Every xref offset must land on the object it claims; `startxref` must exist. */
function validatePdf(bytes) {
  const latin = Buffer.from(bytes).toString('latin1');
  assert.match(latin, /^%PDF-1\.4\n/);
  const startxref = Number(/startxref\n(\d+)\n%%EOF\n$/.exec(latin)?.[1]);
  assert.ok(Number.isFinite(startxref), 'trailer has startxref');
  assert.equal(latin.slice(startxref, startxref + 4), 'xref');
  const head = /xref\n0 (\d+)\n/.exec(latin.slice(startxref));
  const count = Number(head[1]);
  const entries = latin.slice(startxref + head[0].length).split('\n').slice(0, count);
  for (let id = 1; id < count; id++) {
    const offset = Number(entries[id].slice(0, 10));
    const at = latin.slice(offset, offset + 20);
    assert.match(at, new RegExp(`^${id} 0 obj`), `object ${id} at ${offset}`);
    assert.ok(entries[id].endsWith(' n '), `object ${id} is in use`);
  }
  const trailer = /\/Size (\d+) \/Root (\d+) 0 R \/Info (\d+) 0 R/.exec(latin);
  assert.ok(trailer, 'trailer names the catalog and info');
  const root = latin.slice(latin.indexOf(`${trailer[2]} 0 obj`));
  assert.match(root, /\/Type \/Catalog \/Pages \d+ 0 R/);
  // Every content stream's /Length is exact.
  for (const m of latin.matchAll(/<< \/Length (\d+) >>\nstream\n/g)) {
    const start = m.index + m[0].length;
    assert.equal(latin.slice(start + Number(m[1]), start + Number(m[1]) + 10), '\nendstream');
  }
  return latin;
}

/** Text drawn by the file, in order (the inverse of the writer's Tj strings). */
function pdfText(latin) {
  const out = [];
  const unescape = (s) => s.replace(/\\([0-7]{1,3}|.)/g, (all, esc) => {
    if (/^[0-7]+$/.test(esc)) return String.fromCharCode(parseInt(esc, 8));
    return esc === 'n' ? '\n' : esc === 'r' ? '\r' : esc === 't' ? '\t' : esc;
  });
  for (const m of latin.matchAll(/BT [^]*? Tj ET/g)) {
    const t = /Tm \(((?:[^()\\]|\\.)*)\) Tj/.exec(m[0]);
    if (t) out.push(unescape(t[1]));
  }
  return out.join(' ');
}

function pngRgba(width, height) {
  const crc = (buf) => crc32(buf) >>> 0;
  const chunk = (type, data) => {
    const body = Buffer.concat([Buffer.from(type, 'latin1'), data]);
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const sum = Buffer.alloc(4);
    sum.writeUInt32BE(crc(body));
    return Buffer.concat([len, body, sum]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;   // bit depth
  ihdr[9] = 6;   // RGBA
  const raw = Buffer.alloc((width * 4 + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (width * 4 + 1)] = 0;
    for (let x = 0; x < width; x++) {
      const at = y * (width * 4 + 1) + 1 + x * 4;
      raw[at] = x % 2 ? 255 : 0;
      raw[at + 1] = y % 2 ? 255 : 0;
      raw[at + 2] = 128;
      raw[at + 3] = x === 0 && y === 0 ? 0 : 255;
    }
  }
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

test('PDF: structure, text, and determinism', async () => {
  const body = bodyOf('<h1>Report</h1><p>Plain <strong>bold</strong> and <em>italic</em>.</p><ul><li>one</li></ul>');
  const a = await toPdf(body, { title: 'Report' });
  const b = await toPdf(body, { title: 'Report' });
  assert.deepEqual(Buffer.from(a.bytes), Buffer.from(b.bytes), 'the same tree must produce the same bytes');
  const latin = validatePdf(a.bytes);
  const text = pdfText(latin);
  for (const word of ['Report', 'Plain', 'bold', 'italic', 'one']) assert.match(text, new RegExp(word));
  assert.match(latin, /\/Title \(Report\)/);
  assert.match(latin, /\/Font << \/F1 \d+ 0 R/);
});

test('PDF: an RGBA PNG becomes an image with a soft mask, and JPEG stays DCT', async () => {
  const png = pngRgba(2, 2);
  const src = `data:image/png;base64,${png.toString('base64')}`;
  const jpeg = Buffer.from([0xff, 0xd8, 0xff, 0xc0, 0x00, 0x11, 0x08, 0x00, 0x02, 0x00, 0x02, 0x03, 0x01, 0x11, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01, 0xff, 0xd9]);
  const jsrc = `data:image/jpeg;base64,${jpeg.toString('base64')}`;
  const body = bodyOf(`<figure><img src="${src}" alt="a"><figcaption>cap</figcaption></figure>`
    + `<p><img src="${jsrc}" alt="b"></p>`);
  const { bytes, warnings } = await toPdf(body, {});
  const latin = validatePdf(bytes);
  assert.equal(warnings.length, 0, warnings.join(' | '));
  assert.match(latin, /\/Subtype \/Image[\s\S]*?\/SMask \d+ 0 R/);
  assert.match(latin, /\/Filter \/DCTDecode/);
  assert.equal((latin.match(/\/Subtype \/Image/g) || []).length, 3, 'PNG colour, its mask, and the JPEG');
});

test('PDF: images inside table cells are drawn, not left as alt text', async () => {
  const png = pngRgba(2, 2);
  const src = `data:image/png;base64,${png.toString('base64')}`;
  const { bytes } = await toPdf(bodyOf(`<table><tr><th>logo</th><td><img src="${src}" alt="logo"></td></tr></table>`), {});
  const latin = validatePdf(bytes);
  assert.doesNotMatch(pdfText(latin), /\[logo\]/);
  assert.match(latin, /\/Subtype \/Image/);
});

// --------------------------------------------------------------- DOCX back

test('docx ← neodoc: text, headings, lists, tables, code and marks survive', async () => {
  for (const name of ['basic', 'table']) {
    const original = bodyOf(readFileSync(`fixtures/${name}.nd.html`, 'utf8'));
    const back = await fromDocx(await toDocx(original, { resolveImage: () => null }));
    assert.deepEqual(words(textOf(back.nodes)), words(textOf(original)), `${name}: text survived the round trip`);
  }
  // Comments travel as Word comments: the aside moves to the end and a reply gains
  // its author as a lead-in. The article text itself is unchanged.
  {
    const original = bodyOf(readFileSync('fixtures/comments.nd.html', 'utf8'));
    const back = await fromDocx(await toDocx(original, { resolveImage: () => null }));
    // Every prose word survives; a plain (unthreaded) aside becomes a quote box,
    // and the threaded ones become Word comments, so only containment holds.
    const have = new Set(words(textOf(back.nodes)));
    for (const w of words(textOf(original.children))) assert.ok(have.has(w), `${w} survived`);
    const asides = back.nodes.filter((n) => n.name === 'aside');
    assert.equal(asides.length, 2);
    assert.match(textOf(asides[0]), /Which memo\?/);
    assert.match(textOf(asides[0]), /The Q3 one\./);
    assert.match(textOf(asides[1]), /Done\./);
  }
  const back = await fromDocx(await toDocx(bodyOf(
    '<h2>H</h2><ol start="3"><li>third</li></ol><pre data-lang="js">a\nb</pre>'
    + '<p>x <mark>hi</mark> <code>c</code> <s>gone</s></p>'
    + '<table><tr><th>h</th><td colspan="2">wide</td></tr></table>',
  ), { resolveImage: () => null }));
  const out = serialize({ children: back.nodes });
  assert.match(out, /<h2>H<\/h2>/);
  assert.match(out, /<ol start="3">/);
  assert.match(out, /<li>third<\/li>/);
  assert.match(out, /<pre>a\nb<\/pre>/);
  assert.match(out, /<mark>hi<\/mark>/);
  assert.match(out, /<code>c<\/code>/);
  assert.match(out, /<s>gone<\/s>/);
  assert.match(out, /<th>h<\/th>/);
  assert.match(out, /<td colspan="2">wide<\/td>/);
});

test('docx ← neodoc: task items, comments and tracked changes come back as such', async () => {
  const body = bodyOf(
    '<ul><li data-checked="true">done</li><li data-checked="false">todo</li></ul>'
    + '<p>see <mark data-c="c1">this</mark></p>'
    + '<aside data-thread="c1" data-state="open"><p data-author="ada">why?</p></aside>'
    + '<p><ins data-author="ada">new</ins> <del data-author="ada">old</del></p>',
  );
  const back = await fromDocx(await toDocx(body, { resolveImage: () => null }));
  const out = serialize({ children: back.nodes });
  assert.match(out, /<li data-checked="true">done<\/li>/);
  assert.match(out, /<li data-checked="false">todo<\/li>/);
  assert.match(out, /<mark data-c="c1">this<\/mark>/);
  assert.match(out, /<aside data-thread="c1">\s*<p [^>]*data-author="ada"[^>]*>why\?<\/p>/);
  assert.match(out, /<ins [^>]*data-author="ada"[^>]*>new<\/ins>/);
  assert.match(out, /<del [^>]*data-author="ada"[^>]*>old<\/del>/);
});

// --------------------------------------------------------------- HTML back

test('HTML import: main content, chrome removal, base URLs and code language', () => {
  const page = `<!doctype html><html><head><title>T</title></head><body>
    <nav>Site nav</nav>
    <main>
      <h1 id="top">Title</h1>
      <p>Hello <a href="/docs/x">link</a>.</p>
      <h2>H2<span class="mw-editsection"><a href="/edit">edit</a></span></h2>
      <ul><li><a href="/icon"><svg></svg></a></li><li>kept</li></ul>
      <pre class="brush: js"><code>&lt;div&gt;
  x</code></pre>
      <table><thead><tr><th>h</th></tr></thead><tbody><tr><td align="right">1</td></tr></tbody></table>
      <script>alert(1)</script>
      <p><img src="pic.png" alt="p" width="20"></p>
    </main>
    <footer>Footer</footer>
  </body></html>`;
  const { nodes, title } = fromHtml(page, { base: 'https://example.test/page' });
  const out = serialize({ children: nodes });
  assert.equal(title, 'T');
  assert.doesNotMatch(out, /Site nav|Footer|alert\(1\)|edit/);
  assert.match(out, /<h1 id="top">Title<\/h1>/);
  assert.match(out, /<a href="https:\/\/example\.test\/docs\/x">link<\/a>/);
  assert.match(out, /<pre data-lang="js">/);
  assert.match(out, /<td data-align="right">1<\/td>/);
  assert.match(out, /<img alt="p" src="https:\/\/example\.test\/pic\.png" width="20">/);
  assert.doesNotMatch(out, /<li><\/li>/, 'an icon-only item is not a bullet');
});

test('HTML import: a fixture body round-trips to the same words', () => {
  for (const name of ['basic', 'table', 'media']) {
    const original = bodyOf(readFileSync(`fixtures/${name}.nd.html`, 'utf8'));
    const html = serialize({ children: original.children });
    const { nodes } = fromHtml(`<html><body><main>${html}</main></body></html>`);
    assert.deepEqual(words(textOf(nodes)), words(textOf(original)), name);
  }
});

// --------------------------------------------------------------- CLI wiring

test('CLI: pdf and html write the documented bytes and names', () => {
  const dir = tmpFile('x.nd.html', DOC).replace(/x\.nd\.html$/, '');
  const file = `${dir}x.nd.html`;
  const pdf = cli(['pdf', file]);
  assert.equal(pdf.status, 0, pdf.stderr);
  assert.match(pdf.stdout, /x\.pdf\s+\d+ bytes/);
  assert.equal(readFileSync(`${dir}x.pdf`).subarray(0, 5).toString(), '%PDF-');

  const html = cli(['html', file]);
  assert.equal(html.status, 0, html.stderr);
  const out = readFileSync(`${dir}x.standalone.html`, 'utf8');
  assert.match(out, /<style>/, 'standalone HTML carries the theme');
  assert.match(out, /<title>t<\/title>/);
});

test('CLI: import detects docx and html by extension', async () => {
  const dir = tmpFile('src.nd.html', DOC).replace(/src\.nd\.html$/, '');
  const docx = cli(['docx', `${dir}src.nd.html`]);
  assert.equal(docx.status, 0, docx.stderr);
  const back = cli(['import', `${dir}src.docx`, '-o', `${dir}back.nd.html`]);
  assert.equal(back.status, 0, back.stderr);
  assert.match(readFileSync(`${dir}back.nd.html`, 'utf8'), /<p>hi<\/p>/);
  const page = `${dir}page.html`;
  writeFileSync(page, '<html><body><main><h1>Page</h1><p>text</p></main></body></html>');
  const html = cli(['import', page, '-o', `${dir}from-html.nd.html`]);
  assert.equal(html.status, 0, html.stderr);
  assert.match(readFileSync(`${dir}from-html.nd.html`, 'utf8'), /<h1>Page<\/h1>/);
});

test('docx ← word processor: character styles and named paragraph styles map', async () => {
  // Produced by `soffice --convert-to docx` from HTML: bold/italic/monospace are
  // character styles (Strong/Emphasis/Source Text), not direct `w:b`/`w:i`, and
  // `Preformatted Text`/`Block Quotation` are paragraph styles.
  const back = await fromDocx(readFileSync(new URL('./fixtures/libreoffice.docx', import.meta.url)));
  const out = serialize({ children: back.nodes });
  assert.match(out, /<h1>Heading one<\/h1>/);
  assert.match(out, /<strong>bold<\/strong>/);
  assert.match(out, /<em>italic<\/em>/);
  assert.match(out, /<code>inline code<\/code>/);
  assert.match(out, /<blockquote>\s*<p>Quoted line\.<\/p>\s*<\/blockquote>/);
  assert.match(out, /<pre>let x = 1;/);
  assert.match(out, /<ol start="2">/);
  assert.match(out, /<th data-align="center">Key<\/th>/);
});

test('HTML import refuses executable schemes, including an embedded tab', () => {
  const { nodes } = fromHtml('<main><p><a href="java&#9;script:alert(1)">a</a>'
    + '<a href="data:text/html;base64,PHNjcmlwdD4=">b</a>'
    + '<a href="https://ok.example/c">c</a>'
    + '<img src="data:image/png;base64,AAAA" alt="i"></p></main>');
  const out = serialize({ children: nodes });
  assert.doesNotMatch(out, /script:/);
  assert.doesNotMatch(out, /data:text\/html/);
  assert.match(out, /href="https:\/\/ok\.example\/c"/);
  assert.match(out, /src="data:image\/png;base64,AAAA"/);
});

test('PDF: absurd image dimensions and table spans are bounded and reported', async () => {
  const huge = Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    (() => { const h = Buffer.alloc(4); h.writeUInt32BE(13); return h; })(),
    Buffer.from('IHDR'), (() => { const b = Buffer.alloc(13); b.writeUInt32BE(20000, 0); b.writeUInt32BE(20000, 4); b[8] = 8; b[9] = 6; return b; })(),
    Buffer.alloc(4),
    Buffer.from([0, 0, 0, 0]), Buffer.from('IEND'), Buffer.alloc(4),
  ]);
  const src = `data:image/png;base64,${huge.toString('base64')}`;
  const cells = '<td rowspan="1000" colspan="1000">x</td>'.repeat(50);
  const { bytes, warnings } = await toPdf(bodyOf(
    `<p><img src="${src}" alt="bomb"></p><table><tr>${cells}</tr></table>`,
  ), {});
  const text = pdfText(validatePdf(bytes));
  assert.match(text, /bomb/);
  assert.match(warnings.join(' | '), /declaring 20000x20000 pixels/);
  assert.match(warnings.join(' | '), /rendered as text/);
});

test('CLI: import does not follow a symlink out of the document directory', () => {
  const dir = tmpFile('page.html', '<html><body><main><p>hi</p><img src="leak.png" alt="x"></main></body></html>')
    .replace(/page\.html$/, '');
  symlinkSync(tmpFile('secret.txt', 'outside the document directory'), `${dir}leak.png`);
  const res = cli(['import', `${dir}page.html`, '-o', `${dir}out.nd.html`]);
  assert.equal(res.status, 0, res.stderr);
  assert.match(res.stderr, /not embedding leak\.png: outside/);
  assert.doesNotMatch(readFileSync(`${dir}out.nd.html`, 'utf8'), /data:image/);
});

test('HTML round trip: a Neodoc file keeps comments, changes and attributes', () => {
  const original = readFileSync('fixtures/comments.nd.html', 'utf8');
  const body = bodyOf(original);
  const exported = `<!doctype html><html data-neodoc="1"><head><title>t</title></head><body>${serialize({ children: body.children })}</body></html>`;
  const { nodes } = fromHtml(exported);
  const out = serialize({ children: nodes });
  for (const bit of ['data-c="c1"', 'data-thread="c1"', 'data-state="resolved"',
    'data-author="ada"', 'data-at="2026-10-16T09:12:00Z"', '<ins ', '<del ', '<mark ']) {
    assert.ok(out.includes(bit), `${bit} survived`);
  }
});

test('foreign HTML keeps the vocabulary attributes it is given', () => {
  const { nodes } = fromHtml('<main><p data-align="right">x</p>'
    + '<ul><li data-checked="true">done</li></ul>'
    + '<pre data-lang="js">a</pre>'
    + '<table><thead><tr><th scope="col" data-align="center">h</th></tr></thead>'
    + '<tbody><tr><td>1</td></tr></tbody></table>'
    + '<p><ins datetime="2026-10-16T10:00:00Z">new</ins> <del>old</del></p></main>');
  const out = serialize({ children: nodes });
  assert.match(out, /<p data-align="right">x<\/p>/);
  assert.match(out, /<li data-checked="true">done<\/li>/);
  assert.match(out, /<pre data-lang="js">/);
  assert.match(out, /<thead>/);
  assert.match(out, /<th data-align="center" scope="col">h<\/th>/);
  assert.match(out, /<ins data-at="2026-10-16T10:00:00Z">new<\/ins>/);
  assert.match(out, /<del>old<\/del>/);
});

test('SSRF policy: loopback is refused in every address encoding', () => {
  for (const ip of ['127.0.0.1', '10.1.2.3', '169.254.169.254', '172.16.0.1', '192.168.1.1',
    '0.0.0.0', '::1', '::', '::ffff:127.0.0.1', '::ffff:7f00:1', 'fd00::1', 'fe80::1', 'ff02::1']) {
    assert.notEqual(privateAddress(ip), '', ip);
  }
  for (const ip of ['93.184.216.34', '2606:2800:220:1:248:1893:25c8:1946']) {
    assert.equal(privateAddress(ip), '', ip);
  }
});

test('HTML import: figures keep images wrapped in links; math keeps only its image', () => {
  const page = '<main>'
    + '<figure><a href="/x"><img src="pic.png" alt="p"></a><figcaption>Cap</figcaption></figure>'
    + '<p>the set <span class="mwe-math-element"><math><mi>x</mi><annotation encoding="application/x-tex">x^2</annotation></math>'
    + '<img src="f.png" alt="x squared"></span> is closed</p>'
    + '<dl><dt>Assertions</dt><dd>Explain assertions.</dd></dl>'
    + '</main>';
  const { nodes } = fromHtml(page);
  const out = serialize({ children: nodes });
  assert.match(out, /<figure>[\s\S]*<img alt="p" src="pic\.png">[\s\S]*<figcaption>Cap<\/figcaption>[\s\S]*<\/figure>/);
  assert.doesNotMatch(out, /annotation|mwe-math|x\^2/);
  assert.match(out, /<p><strong>Assertions<\/strong><\/p>\s*<p>Explain assertions\.<\/p>/);
});

test('PDF: block content inside a table cell is separated, never concatenated', async () => {
  const { bytes } = await toPdf(bodyOf(
    '<table><tr><td><ul><li>Alpha</li><li>Beta</li></ul></td><td>Gamma</td></tr></table>'
    + '<table><tr><td><table><tr><td><p>One</p><p>Three</p></td><td>Two</td></tr>'
    + '<tr><td>Four</td></tr></table></td><td>right</td></tr></table>',
  ), {});
  const text = pdfText(validatePdf(bytes)).replace(/\s+/g, ' ');
  assert.match(text, /Alpha Beta/);
  assert.match(text, /One Three Two Four/);
  assert.doesNotMatch(text, /AlphaBeta|OneThree/);
});

test('docx: an ordered list restarts, and `<li><p>` keeps its marker and text together', async () => {
  const files = await toDocx(bodyOf(
    '<ol><li><p>first</p></li></ol><p>x</p><ol><li><p>second</p></li></ol>',
  ), { resolveImage: () => null });
  const { unzip } = await import('../src/docx-import.js');
  const numbering = new TextDecoder().decode((await unzip(files)).get('word/numbering.xml'));
  assert.equal((numbering.match(/<w:startOverride w:val="1"\/>/g) || []).length, 2,
    'each ordered num overrides its start so the second list does not continue the first');
  const doc = new TextDecoder().decode((await unzip(files)).get('word/document.xml'));
  const paras = doc.match(/<w:p><w:pPr><w:numPr>[\s\S]*?<\/w:p>/g) || [];
  assert.equal(paras.length, 2);
  assert.match(paras[0], /<w:t>first<\/w:t>/);
  assert.doesNotMatch(paras[0], /<\/w:p><w:p><w:pPr><w:numPr>/, 'marker and text are one paragraph');
});

test('docx ← neodoc: text next to an image stays a paragraph, not a figure', async () => {
  const png = pngRgba(2, 2);
  const src = `data:image/png;base64,${png.toString('base64')}`;
  const back = await fromDocx(await toDocx(bodyOf(`<p>before <img src="${src}" alt="dot"> after</p>`), {}));
  const out = serialize({ children: back.nodes });
  assert.match(out, /<p>before <img[^>]*alt="dot"[^>]*> after<\/p>/);
  assert.doesNotMatch(out, /<figure>/);
});

test('HTML import: void elements do not swallow text, code markup is stripped, tfoot folds', () => {
  const page = '<main>'
    + '<p>a <input type="checkbox"> b <link rel="x"> c</p>'
    + '<pre class="brush: js"><code><span class="token keyword">const</span> x = 1;<br>next</code></pre>'
    + '<table><caption>Cap</caption><thead><tr><th>h</th></tr></thead>'
    + '<tbody><tr><td>1</td></tr></tbody><tfoot><tr><td>f</td></tr></tfoot></table>'
    + '<p><a href="#missing">text</a> <a href="#kept">kept</a></p>'
    + '<p id="kept">target</p>'
    + '</main>';
  const { nodes, warnings } = fromHtml(page);
  // The CLI normalizes on save; do the same so whitespace is canonical here.
  const out = serialize({ children: normalizeFragment(serialize({ children: nodes })).nodes });
  assert.match(out, /<p>a b c<\/p>/);
  assert.match(out, /<pre data-lang="js">const x = 1;\nnext<\/pre>/);
  assert.doesNotMatch(out, /token|&lt;span/);
  assert.match(out, /<p data-align="center">Cap<\/p>/);
  assert.doesNotMatch(out, /<tfoot>/);
  assert.match(out, /<td>f<\/td>/);
  assert.match(out, /<a>text<\/a>/);
  assert.match(out, /<a href="#kept">kept<\/a>/);
  assert.ok(warnings.some((w) => /fragments/.test(w)));
});

test('PDF: a resolved comment thread is not printed', async () => {
  const { bytes, warnings } = await toPdf(bodyOf(
    '<p>see <mark data-c="c1">this</mark></p>'
    + '<aside data-thread="c1" data-state="resolved"><p data-author="a">Done.</p></aside>',
  ), {});
  const text = pdfText(validatePdf(bytes));
  assert.doesNotMatch(text, /Done\./);
  assert.match(warnings.join(' '), /resolved comment thread/);
});

test('CLI: html refuses to overwrite its input', () => {
  const file = tmpFile('page.html', '<!doctype html><html><body><p>x</p></body></html>');
  const res = cli(['html', file, '-o', file]);
  assert.equal(res.status, 2);
  assert.match(res.stderr, /refusing to overwrite/);
  assert.equal(readFileSync(file, 'utf8'), '<!doctype html><html><body><p>x</p></body></html>');
});

test('HTML import repairs inconsistent table grids (all columns start somewhere)', () => {
  const { nodes } = fromHtml('<main><table>'
    + '<tr><td colspan="3">title</td></tr>'
    + '<tr><td>a</td><td>b</td></tr>'
    + '<tr><td rowspan="2">r</td><td>c</td><td>d</td></tr>'
    + '<tr><td>e</td><td>f</td></tr></table></main>');
  const out = serialize({ children: nodes });
  assert.match(out, /<td colspan="3">title<\/td>/);
  assert.equal((out.match(/<tr>/g) || []).length, 4);
  // The 2-cell row is padded to the grid, so no column is left without a cell.
  assert.match(out, /<tr>\s*<td>a<\/td>\s*<td>b<\/td>\s*<td><\/td>\s*<\/tr>/);
  assert.doesNotMatch(out, /<tr>\s*<\/tr>/);
});

// ------------------------------------------------- public DOCX sample corpus
// Vendored from Apache POI's test data (Apache-2.0) and python-docx (MIT); see
// test/fixtures/docx/README.md. They are real Word/LibreOffice documents rather
// than documents this project wrote, which is what makes them useful.

const sample = (name) => readFileSync(new URL(`./fixtures/docx/${name}.docx`, import.meta.url));

/** Tokens with their baseline, so "a new paragraph" can be told from "a space". */
function placements(latin) {
  const out = [];
  const unescape = (s) => s.replace(/\\([0-7]{1,3}|.)/g, (all, esc) => (/^[0-7]+$/.test(esc)
    ? String.fromCharCode(parseInt(esc, 8))
    : esc === 'n' ? '\n' : esc));
  for (const m of latin.matchAll(/BT [^]*? Tj ET/g)) {
    const t = /1 0 0 1 (-?[\d.]+) (-?[\d.]+) Tm \(((?:[^()\\]|\\.)*)\) Tj/.exec(m[0]);
    if (t) out.push({ x: Number(t[1]), y: Number(t[2]), text: unescape(t[3]) });
  }
  return out;
}

test('DOCX samples: every real-world file imports to canonical text', async () => {
  const names = ['SampleDoc', 'FieldCodes', 'FldSimple', 'Numbering', 'ComplexNumberedLists',
    'TestTableColumns', 'TestTableCellAlign', 'IllustrativeCases', 'blk-inner-content',
    'having-images', 'Headers', 'FancyFoot', 'EmbeddedDocument', 'ExternalEntityInText',
    'Styles', 'python-docx-test'];
  for (const name of names) {
    const { nodes, title, warnings } = await fromDocx(sample(name));
    assert.ok(Array.isArray(nodes), `${name}: returns body nodes`);
    // A document whose whole content is a page header has no body; it must say so.
    if (!nodes.length) assert.ok(warnings.length, `${name}: an empty body explains itself`);
    assert.ok(title.length > 0, `${name}: has a title`);
    const once = serialize({ children: normalizeFragment(serialize({ children: nodes })).nodes });
    const twice = serialize({ children: normalizeFragment(once).nodes });
    assert.equal(twice, once, `${name}: formatting is idempotent`);
    for (const w of warnings) {
      assert.ok([...w].every((c) => c.charCodeAt(0) >= 32), `${name}: no control characters in warnings`);
    }
  }
});

test('DOCX samples: field results are imported, instructions are not', async () => {
  const back = await fromDocx(sample('FieldCodes'));
  const text = textOf(back.nodes).replace(/\s+/g, ' ');
  assert.match(text, /ANTONI/);
  assert.match(text, /16 June 2010/);
  assert.doesNotMatch(text, /AUTHOR|CREATEDATE|MERGEFORMAT/);
  assert.match(back.warnings.join(' | '), /fields keep their computed text; instructions are not kept \(AUTHOR, CREATEDATE\)/);
  const simpleDoc = await fromDocx(sample('FldSimple'));
  assert.match(simpleDoc.warnings.join(' | '), /\(FILENAME\)/);
  const simple = textOf(simpleDoc.nodes);
  assert.match(simple, /FldSimple\.docx/, 'a FILENAME field keeps its cached result');
  assert.doesNotMatch(simple, /FILENAME/);
});

test('DOCX samples: table cells keep their paragraphs, alignment and grid', async () => {
  const back = await fromDocx(sample('IllustrativeCases'));
  const out = serialize({ children: back.nodes });
  assert.equal((out.match(/<table>/g) || []).length, 8);
  assert.match(out, /<td data-align="center"><strong>2006<\/strong><\/td>/);

  const { bytes } = await toPdf(bodyOf(`<!doctype html><html><head><title>t</title></head><body>${out}</body></html>`), {});
  const latin = validatePdf(bytes);
  const marks = placements(latin);
  const at = (s) => marks.filter((m) => m.text === s);
  const income = at('Gross');
  const band = at('Standard');
  assert.ok(income.length && band.length, 'both labels are drawn');
  assert.notEqual(income[0].y, band[0].y, 'two paragraphs in a cell are two lines, not one');
  assert.ok(at('17,542').length >= 2, 'the values are drawn');
});

test('PDF: a table cell honors data-align', async () => {
  const cell = (attrs, text) => `<td${attrs}>${text}</td>`;
  const { bytes } = await toPdf(bodyOf(`<!doctype html><html><head><title>t</title></head><body>`
    + '<table><tr>' + cell('', 'x') + cell('', 'x') + '</tr>'
    + '<tr>' + cell(' data-align="center"', 'x') + cell(' data-align="center"', 'x') + '</tr>'
    + '</table></body></html>'), {});
  const marks = placements(validatePdf(bytes)).filter((m) => m.text === 'x');
  assert.ok(marks.length >= 4, 'all four cells are drawn');
  const firstRow = marks.slice(0, 2);
  const secondRow = marks.slice(2, 4);
  assert.ok(secondRow[0].x > firstRow[0].x, 'a centered cell starts further right than a left one');
});

test('DOCX samples: content that cannot come across is reported, not dropped quietly', async () => {
  const headers = await fromDocx(sample('Headers'));
  assert.match(headers.warnings.join(' | '), /headers and footers are not imported \(header: Section 3/);
  const foot = await fromDocx(sample('FancyFoot'));
  assert.match(foot.warnings.join(' | '), /footer: .*everything Page 2/);
  const embed = await fromDocx(sample('EmbeddedDocument'));
  assert.match(embed.warnings.join(' | '), /embedded object not imported/);
  const nums = await fromDocx(sample('Numbering'));
  assert.match(nums.warnings.join(' | '), /lowerLetter" becomes decimal/);
  assert.match(nums.warnings.join(' | '), /list label "%1\.%2\." becomes one number per level/);
});

test('DOCX sample: an external entity is text, never resolved or fetched', async () => {
  const back = await fromDocx(sample('ExternalEntityInText'));
  const out = serialize({ children: back.nodes });
  assert.match(out, /&amp;testent;/);
  assert.doesNotMatch(out, /poi\.apache\.org|Apache Software Foundation/);
});

test('DOCX sample: images become data URIs and stay in the document', async () => {
  const out = serialize({ children: (await fromDocx(sample('having-images'))).nodes });
  assert.match(out, /<img [^>]*src="data:image\/png;base64,/);
  assert.equal((out.match(/<img /g) || []).length, 5, 'every image placement is present');
});

test('DOCX sample: a real document survives import → export → import', async () => {
  const first = await fromDocx(sample('SampleDoc'));
  const body = bodyOf(`<!doctype html><html><head><title>t</title></head><body>${serialize({ children: first.nodes })}</body></html>`);
  const again = await fromDocx(await toDocx(body, { resolveImage: () => null }));
  const text = textOf(again.nodes).replace(/\s+/g, ' ');
  assert.match(text, /Calibri \(Body\) in font size 11/);
  assert.match(text, /Arial Black in 16 point/);
  assert.match(text, /blue/);
});

test('PDF: an unbreakable token is split inside the page, never off it', async () => {
  const long = 'x'.repeat(400);
  const { bytes } = await toPdf(bodyOf(`<!doctype html><html><head><title>t</title></head><body><p>${long}</p></body></html>`), {});
  const latin = validatePdf(bytes);
  const marks = placements(latin).filter((m) => /^x+$/.test(m.text));
  assert.ok(marks.length > 1, 'the token was split');
  for (const mark of marks) {
    const end = mark.x + measure(mark.text, 'F1', 10.5);
    assert.ok(end <= 595.28, `"${mark.text.slice(0, 8)}…" ends at ${end.toFixed(1)} on an A4 page`);
  }
  assert.equal(marks.map((m) => m.text).join(''), long);
});

test('PDF: Info carries the requested title, author and date', async () => {
  const { bytes } = await toPdf(bodyOf('<!doctype html><html><head><title>t</title></head><body><p>x</p></body></html>'), {
    title: 'Report', author: 'Ada', date: '2024-05-06T07:08:09Z',
  });
  const latin = validatePdf(bytes);
  assert.match(latin, /\/Title \(Report\)/);
  assert.match(latin, /\/Author \(Ada\)/);
  assert.match(latin, /\/CreationDate \(D:20240506070809\)/);
});
