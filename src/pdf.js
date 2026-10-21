// Neodoc body tree → PDF (docs/SPEC.md §8).
//
// Zero dependencies and no `node:` imports. Text is set in the PDF base-14 fonts,
// so nothing is embedded and the file opens the same everywhere; the cost is
// WinAnsi (see pdf-fonts.js) and the win is determinism: the same document always
// produces the same bytes, timestamped only with the document's own date.
//
// Layout is a single pass over the block tree: A4, 2 cm margins, automatic page
// breaks, and no widow/orphan tuning beyond "a heading stays with its next block".

import { HEADINGS, isEl, textOf } from './tree.js';
import { normalizePre } from './format.js';
import { FONTS, fontFor, encode, measure, pdfString, latin1, gray } from './pdf-fonts.js';
import { decodeImage } from './pdf-image.js';

const PAGE_W = 595.28;
const PAGE_H = 841.89;
const M = { top: 56, bottom: 64, left: 56, right: 56 };
const CW = PAGE_W - M.left - M.right;
const BODY = 10.5;
const LH = 15.5;
const MONO = 9;
const MONO_LH = 12.3;
const INK = gray(0.12);
const SOFT = gray(0.42);
const RULE = gray(0.78);
const LINK = '0.03 0.30 0.65 rg';
const H = {
  h1: [22, 27, 14], h2: [17, 22, 11], h3: [14.5, 19, 9],
  h4: [12.5, 17, 8], h5: [11, 15, 7], h6: [11, 15, 7],
};

/** What an image that cannot be drawn says instead. A TeX `alt` (Wikipedia math)
 *  is not prose: `[formula]` is what a reader of the page needs to know. */
function imagePlaceholder(alt) {
  const text = String(alt || '').trim();
  if (!text) return '[image]';
  if (/\\[a-zA-Z]+|\{[^}]*\}|\^|_\{/.test(text)) return '[formula]';
  return `[${text}]`;
}

const spanOf = (v) => {
  const n = Number.parseInt(v ?? '1', 10);
  return Number.isFinite(n) && n >= 1 ? Math.min(n, 1000) : 1;
};

const isSpace = (s) => s.length > 0 && /^[ \t\n\r\f]+$/.test(s);

function dataUri(src) {
  const m = /^data:([^;,]*)(;base64)?,([\s\S]*)$/.exec(src);
  if (!m) return null;
  const decode64 = (s) => {
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
    const clean = s.replace(/[^A-Za-z0-9+/]/g, '');
    const out = new Uint8Array((clean.length * 3) >> 2);
    let buf = 0, bits = 0, o = 0;
    for (const ch of clean) {
      buf = (buf << 6) | alphabet.indexOf(ch);
      bits += 6;
      if (bits >= 8) { bits -= 8; out[o++] = (buf >> bits) & 0xff; }
    }
    return out.subarray(0, o);
  };
  try {
    const bytes = m[2] ? decode64(m[3]) : new TextEncoder().encode(decodeURIComponent(m[3]));
    return { mime: m[1] || 'application/octet-stream', bytes };
  } catch { return null; }
}

class Pdf {
  constructor(opts = {}) {
    this.opts = opts;
    this.warnings = [];
    this.missingChars = new Set();
    this.pages = [];
    this.objects = new Map();
    this.next = 1;
    this.imageCache = new Map();
    this.xobjects = [];
    this.ink = INK;
    this.fontIds = {};
    for (const [key, def] of Object.entries(FONTS)) {
      this.fontIds[key] = this.alloc(`<< /Type /Font /Subtype /Type1 /BaseFont /${def.base} /Encoding /WinAnsiEncoding >>`);
    }
    this.newPage();
  }

  alloc(body) {
    const id = this.next++;
    this.objects.set(id, body.dict === undefined ? { dict: body } : body);
    return id;
  }

  warn(message) { this.warnings.push(message); }

  missing(cp) {
    if (this.missingChars.has(cp)) return;
    this.missingChars.add(cp);
    this.warn(`character U+${cp.toString(16).toUpperCase().padStart(4, '0')} is outside WinAnsi and prints as "?"`);
  }

  newPage() {
    this.pages.push({ ops: [], annots: [] });
    this.y = M.top;
  }

  page() { return this.pages[this.pages.length - 1]; }

  op(s) { this.page().ops.push(s); }

  /** Move to a fresh page when `h` would cross the bottom margin. */
  ensure(h) {
    if (this.y + h <= PAGE_H - M.bottom) return false;
    this.newPage();
    return true;
  }

  /** `str` is already WinAnsi bytes (see `encode`); layout encodes once. */
  text(x, baseline, str, font, size, color = INK) {
    if (!str) return;
    this.op(`BT ${color} /${font} ${size} Tf 1 0 0 1 ${x.toFixed(2)} ${(PAGE_H - baseline).toFixed(2)} Tm ${pdfString(str)} Tj ET`);
  }

  rect(x, top, w, h, fill) {
    this.op(`q ${fill} ${x.toFixed(2)} ${(PAGE_H - top - h).toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re f Q`);
  }

  rule(x1, top, x2, weight = 0.6, color = RULE) {
    this.op(`q ${color} ${weight} w ${x1.toFixed(2)} ${(PAGE_H - top).toFixed(2)} m ${x2.toFixed(2)} ${(PAGE_H - top).toFixed(2)} l S Q`);
  }

  // ------------------------------------------------------------------ inline

  segments(nodes, st, out = [], images = true) {
    for (const n of nodes || []) {
      if (n.type === 'text') { out.push({ ...st, text: n.text }); continue; }
      if (n.type !== 'element') continue;
      const kids = (s) => this.segments(n.children || [], s, out, images);
      switch (n.name) {
        case 'strong': case 'b': kids({ ...st, bold: true }); break;
        case 'em': case 'i': kids({ ...st, italic: true }); break;
        case 'code': kids({ ...st, mono: true }); break;
        case 's': case 'del': kids({ ...st, strike: true, color: st.color }); break;
        case 'u': kids({ ...st, underline: true }); break;
        // The theme's --mark (#fff3b0), so a highlight reads as one on paper.
        case 'mark': kids({ ...st, bg: n.attrs['data-c'] ? st.bg : '1 0.95 0.69 rg' }); break;
        case 'sub': kids({ ...st, size: st.size * 0.72, dy: st.size * 0.22 }); break;
        case 'sup': kids({ ...st, size: st.size * 0.72, dy: -st.size * 0.34 }); break;
        case 'a': kids({ ...st, link: n.attrs.href || null }); break;
        case 'br': out.push({ ...st, br: true }); break;
        case 'img':
          if (images) out.push({ ...st, text: imagePlaceholder(n.attrs.alt) });
          break;
        case 'ins': kids(st); break;
        default: kids(st); break;
      }
    }
    return out;
  }

  /** Greedy line breaking over styled tokens; `br` is a hard break. */
  wrap(segments, width) {
    const lines = [[]];
    let x = 0;
    for (const seg of segments) {
      if (seg.br) { lines.push([]); x = 0; continue; }
      const font = fontFor(seg.bold, seg.italic, seg.mono);
      const size = seg.size || BODY;
      const color = seg.color || this.ink;
      for (const part of String(seg.text).split(/([ \t\n\r\f]+)/)) {
        if (!part) continue;
        // A whitespace token is one space whatever it was (the model collapses
        // runs already; a newline must not reach the encoding as U+000A).
        const space = isSpace(part);
        const token = { ...seg, font, size, color, text: space ? ' ' : encode(part, (cp) => this.missing(cp)), space };
        token.w = measure(token.text, token.font, token.size);
        if (!token.space && x > 0 && x + token.w > width) { lines.push([]); x = 0; }
        if (token.space && x === 0) continue;
        // A single token wider than the column (a long URL) is split at the edge:
        // letting it overflow puts text and link rectangles off the page.
        while (token.w > width - x && token.text.length > 1) {
          let cut = Math.max(1, Math.floor((width - x) / (token.w / token.text.length)));
          while (cut > 1 && measure(token.text.slice(0, cut), token.font, token.size) > width - x) cut -= 1;
          const head = { ...token, text: token.text.slice(0, cut), w: measure(token.text.slice(0, cut), token.font, token.size) };
          lines[lines.length - 1].push(head);
          x += head.w;
          token.text = token.text.slice(cut);
          token.w = measure(token.text, token.font, token.size);
          if (x >= width - 0.01) { lines.push([]); x = 0; }
        }
        lines[lines.length - 1].push(token);
        x += token.w;
      }
    }
    for (const line of lines) {
      while (line.length && line[line.length - 1].space) line.pop();
    }
    // A `<br>` at the end of a paragraph is a break before nothing; it must not
    // become an empty line (in a table cell that is a phantom extra row line).
    while (lines.length > 1 && lines[lines.length - 1].length === 0) lines.pop();
    return lines;
  }

  drawLineAt(line, x0, top, lh, align, width) {
    const size = Math.max(...line.map((t) => t.size), BODY);
    const lineW = line.reduce((n, t) => n + t.w, 0);
    let x = x0 + (align === 'center' ? (width - lineW) / 2 : align === 'right' ? width - lineW : 0);
    const baseline = top + size * 0.82;
    let link = null;
    let linkX = 0;
    const flushLink = () => {
      const left = Math.max(M.left, Math.min(PAGE_W - M.right, linkX));
      const right = Math.max(left, Math.min(PAGE_W - M.right, x));
      if (link && right > left) {
        const bottom = Math.max(0, PAGE_H - top - size * 1.25);
        const topY = Math.min(PAGE_H, PAGE_H - top + 2);
        this.page().annots.push(`<< /Type /Annot /Subtype /Link /Rect [${left.toFixed(2)} ${bottom.toFixed(2)} ${right.toFixed(2)} ${topY.toFixed(2)}] /Border [0 0 0] /A << /S /URI /URI ${pdfString(encode(link))} >> >>`);
      }
      link = null;
    };
    for (const t of line) {
      if (t.link !== link) { flushLink(); link = t.link; linkX = x; }
      if (t.bg) this.rect(x, top + (lh - size * 1.25) / 2, t.w, size * 1.25, t.bg);
      this.text(x, baseline + (t.dy || 0), t.text, t.font, t.size, t.color);
      if (t.underline) this.rule(x, baseline + t.size * 0.16, x + t.w, 0.5, t.color);
      if (t.strike) this.rule(x, baseline - t.size * 0.26, x + t.w, 0.5, t.color);
      x += t.w;
    }
    flushLink();
  }

  drawLine(line, indent, width, align, top, lh) {
    this.drawLineAt(line, M.left + indent, top, lh, align, width);
  }

  /** A block of inline flow with wrapping, alignment and optional hanging marker. */
  paragraph(nodes, o = {}) {
    const {
      indent = 0, size = BODY, lh = LH, align = 'left', after = 6, before = 0,
      marker = '', markerW = 0, italic = false, color = null, hang = 0,
    } = o;
    this.y += before;
    const st = { size, bold: false, italic, mono: false, color: color || this.ink };
    const lines = this.wrap(this.segments(nodes, st), CW - indent - hang);
    lines.forEach((line, i) => {
      this.ensure(lh);
      if (i === 0 && marker) {
        this.text(M.left + indent + hang - 6 - markerW, this.y + size * 0.82, encode(marker, (cp) => this.missing(cp)), 'F1', size, this.ink);
      }
      this.drawLine(line, indent + hang, CW - indent - hang, i === 0 ? align : align, this.y, lh);
      this.y += lh;
    });
    this.y += after;
  }

  // ------------------------------------------------------------------ blocks

  async blocks(nodes, indent = 0) {
    for (const n of nodes || []) {
      if (n.type === 'text') {
        if (n.text.trim()) this.paragraph([n], { indent });
        continue;
      }
      if (n.type !== 'element') continue;
      await this.block(n, indent);
    }
  }

  async block(n, indent) {
    const name = n.name;
    if (HEADINGS.has(name)) return this.heading(n, Number(name[1]), indent);
    switch (name) {
      case 'p': return this.paragraphBlock(n, indent);
      case 'blockquote': return this.blockquote(n, indent);
      case 'pre': return this.pre(n, indent);
      case 'ul': case 'ol': return this.list(n, indent);
      case 'table': return this.table(n, indent);
      case 'hr':
        this.ensure(14);
        this.y += 6;
        this.rule(M.left + indent, this.y, M.left + CW);
        this.y += 8;
        return undefined;
      case 'figure': return this.figure(n, indent);
      case 'figcaption':
        return this.paragraph(n.children || [], { indent, italic: true, align: 'center', size: 9.5, after: 8 });
      case 'img': return this.image(n, indent);
      case 'section':
        if (n.attrs['data-title']) {
          this.ensure(LH);
          this.paragraph([{ type: 'text', text: n.attrs['data-title'] }], { indent, italic: true, size: 11, color: SOFT, after: 2 });
        }
        return this.blocks(n.children, indent);
      case 'aside': return this.aside(n, indent);
      case 'div': return this.blocks(n.children, indent);
      default:
        this.warn(`unsupported block <${name}> written as its text`);
        return this.blocks(n.children, indent);
    }
  }

  heading(n, level, indent) {
    const [size, , before] = H[n.name] || H.h6;
    const lh = size * 1.25;
    this.y += before;
    const lines = this.wrap(this.segments(n.children || [], { size, bold: true, italic: false, mono: false, color: this.ink }), CW - indent);
    // Keep-with-next: a heading alone at the foot of a page is an orphan.
    this.ensure(lines.length * lh + LH + (level === 1 ? 3 : 0));
    for (const line of lines) {
      this.ensure(lh);
      this.drawLine(line, indent, CW - indent, 'left', this.y, lh);
      this.y += lh;
    }
    this.y += level <= 2 ? 4 : 3;
    if (level === 1) { this.rule(M.left + indent, this.y, M.left + CW, 0.8); this.y += 3; }
  }

  async paragraphBlock(n, indent) {
    const kids = n.children || [];
    const imgs = kids.filter((c) => isEl(c, 'img'));
    const rest = kids.filter((c) => (c.type === 'text' ? c.text.trim() : !isEl(c, 'img')));
    if (imgs.length && !rest.length) {
      for (const img of imgs) await this.image(img, indent);
      return;
    }
    this.paragraph(kids, {
      indent,
      align: n.attrs['data-align'] || 'left',
      before: 2,
      after: 7,
    });
  }

  async blockquote(n, indent) {
    const page = this.pages.length - 1;
    const top = this.y;
    const saved = this.ink;
    this.ink = SOFT;
    this.y += 2;
    await this.blocks(n.children, indent + 14);
    this.ink = saved;
    this.y += 2;
    if (this.pages.length - 1 === page) {
      this.op(`q 0.78 g 2 w ${(M.left + indent + 2).toFixed(2)} ${(PAGE_H - this.y).toFixed(2)} m ${(M.left + indent + 2).toFixed(2)} ${(PAGE_H - top).toFixed(2)} l S Q`);
    }
  }

  async pre(n, indent) {
    const text = normalizePre(textOf(n)).replace(/\n+$/, '').replace(/\t/g, '    ');
    const chars = Math.max(20, Math.floor((CW - indent - 16) / (MONO * 0.6)));
    const lines = [];
    for (const line of text.split('\n')) {
      let rest = line;
      if (!rest) { lines.push(''); continue; }
      while (rest.length > chars) { lines.push(rest.slice(0, chars)); rest = rest.slice(chars); }
      lines.push(rest);
    }
    this.y += 3;
    for (const line of lines) {
      this.ensure(MONO_LH);
      this.rect(M.left + indent, this.y, CW - indent, MONO_LH, gray(0.965));
      this.text(M.left + indent + 8, this.y + MONO * 0.82, encode(line, (cp) => this.missing(cp)), 'F5', MONO, INK);
      this.y += MONO_LH;
    }
    this.y += 9;
  }

  async list(n, indent) {
    const ordered = n.name === 'ol';
    const start = /^\d+$/.test(String(n.attrs.start ?? '')) ? Number(n.attrs.start) : 1;
    if (n.attrs.reversed !== undefined) this.warn('a reversed list prints counting up');
    let num = start;
    for (const li of (n.children || []).filter((c) => isEl(c, 'li'))) {
      const marker = ordered ? `${num++}.` : '\u2022';
      const markerW = measure(encode(marker), 'F1', BODY);
      const inline = [];
      const blocks = [];
      for (const c of li.children || []) {
        if (c.type === 'element' && ['p', 'ul', 'ol', 'pre', 'blockquote', 'table', 'figure', 'hr', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'].includes(c.name)) blocks.push(c);
        else inline.push(c);
      }
      const checked = li.attrs['data-checked'];
      // The ballot boxes are outside WinAnsi; the ASCII form is what a reader of
      // the printed page needs and it never becomes "?".
      const prefix = checked === 'true' ? '[x] ' : checked === 'false' ? '[ ] ' : '';
      // `<li><p>text</p></li>` is one numbered paragraph; rendering the marker on
      // an empty line and the paragraph below it is a layout bug, not a style.
      let inlinePart = inline;
      let blockPart = blocks;
      if (!inline.some((c) => (c.type === 'text' ? c.text.trim() : true))
        && blockPart[0]?.name === 'p') {
        inlinePart = blockPart[0].children || [];
        blockPart = blockPart.slice(1);
      }
      const nodes = prefix ? [{ type: 'text', text: prefix }, ...inlinePart] : inlinePart;
      this.paragraph(nodes, { indent, hang: 18, marker, markerW, after: 2, before: 1 });
      for (const b of blockPart) await this.block(b, indent + 18);
      this.y += 2;
    }
    this.y += 4;
  }

  // ------------------------------------------------------------------ tables

  async table(n, indent) {
    const rows = [];
    for (const child of n.children || []) {
      if (isEl(child, 'tr')) rows.push(child);
      else if (isEl(child, 'thead') || isEl(child, 'tbody')) rows.push(...(child.children || []).filter((c) => isEl(c, 'tr')));
    }
    if (!rows.length) return;
    // The expanded grid is quadratic in the declared spans. Refuse to materialise
    // a million-slot table from a few hundred bytes; render its text instead.
    let slots = 0;
    for (const tr of rows) {
      for (const cell of (tr.children || []).filter((x) => isEl(x, 'td') || isEl(x, 'th'))) {
        slots += spanOf(cell.attrs.colspan) * spanOf(cell.attrs.rowspan);
      }
    }
    if (slots > 20_000) {
      this.warn(`a table spanning ${slots} grid slots is rendered as text`);
      for (const tr of rows) this.paragraph([{ type: 'text', text: textOf(tr).replace(/\s+/g, ' ').trim() }], { indent });
      return;
    }
    const grid = [];
    rows.forEach((tr, r) => {
      if (!grid[r]) grid[r] = [];
      let c = 0;
      for (const cell of (tr.children || []).filter((x) => isEl(x, 'td') || isEl(x, 'th'))) {
        while (grid[r][c] !== undefined) c++;
        const colspan = Math.min(spanOf(cell.attrs.colspan), 40);
        const rowspan = Math.min(spanOf(cell.attrs.rowspan), rows.length - r);
        for (let dr = 0; dr < rowspan; dr++) {
          if (!grid[r + dr]) grid[r + dr] = [];
          for (let dc = 0; dc < colspan; dc++) {
            grid[r + dr][c + dc] = dr || dc ? { cont: true } : { cell, colspan, rowspan };
          }
        }
        c += colspan;
      }
    });

    const cols = Math.min(40, Math.max(1, ...grid.map((r) => r.length)));
    const pad = 4.5;
    const size = 9.5;
    const lh = 12.3;
    const avail = CW - indent;
    // Cell content is flattened to text: a block inside a cell (`<ul><li>`,
    // a nested table) is separated, never concatenated ("AlphaBeta").
    const BLOCKISH = new Set(['p', 'ul', 'ol', 'li', 'table', 'thead', 'tbody', 'tr',
      'td', 'th', 'caption', 'pre', 'blockquote', 'figure', 'figcaption', 'section',
      'aside', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'hr']);
    const cellSegments = (cell) => {
      const st = { size, bold: cell.name === 'th', italic: false, mono: false, color: INK };
      const out = [];
      // A block in a cell is a paragraph boundary, which is a line: joining two
      // labels with a space ("Gross Income Standard Rate Band") turns one value
      // per line into a wrapped run, and the source read as a table.
      const line = () => {
        const last = out[out.length - 1];
        if (out.length && !last?.br) out.push({ ...st, br: true });
      };
      const walk = (nodes) => {
        for (const n of nodes || []) {
          if (n.type === 'text') { out.push({ ...st, text: n.text }); continue; }
          if (n.type !== 'element') continue;
          if (n.name === 'br') { line(); continue; }
          if (BLOCKISH.has(n.name)) { line(); walk(n.children); line(); }
          else out.push(...this.segments([n], st, [], false));
        }
      };
      walk(cell.children || []);
      while (out.length && out[out.length - 1].br) out.pop();
      return out;
    };
    const cellAlign = (cell) => {
      const direct = ALIGNED.has(cell.attrs?.['data-align']) ? cell.attrs['data-align'] : '';
      if (direct) return direct;
      const seen = new Map();
      for (const n of cell.children || []) {
        const a = n.type === 'element' && ALIGNED.has(n.attrs?.['data-align']) ? n.attrs['data-align'] : '';
        if (a) seen.set(a, (seen.get(a) || 0) + 1);
      }
      let best = '';
      let count = 0;
      for (const [a, c] of seen) if (c > count) { best = a; count = c; }
      return best || 'left';
    };
    const ALIGNED = new Set(['left', 'center', 'right']);
    const natural = new Array(cols).fill(28);
    for (const row of grid) {
      for (let c = 0; c < cols; c++) {
        const slot = row[c];
        if (!slot || slot.cont) continue;
        const segs = cellSegments(slot.cell);
        const oneLine = segs.reduce((w, s) => w + measure(encode(String(s.text)), fontFor(s.bold, s.italic, s.mono), size), 0);
        natural[c] = Math.max(natural[c], (oneLine + pad * 2) / slot.colspan);
      }
    }
    let total = natural.reduce((a, b) => a + b, 0);
    const widths = natural.slice();
    if (total > avail) {
      // Scaling alone is not enough when the minimum width cannot fit: with
      // 40 columns the old floor of 22 pt drew past the MediaBox.
      const factor = avail / total;
      for (let c = 0; c < cols; c++) widths[c] = Math.max(8, widths[c] * factor);
      total = widths.reduce((a, b) => a + b, 0);
      if (total > avail) {
        const k = avail / total;
        for (let c = 0; c < cols; c++) widths[c] *= k;
      }
    }
    if (total < avail) {
      const extra = (avail - total) / cols;
      for (let c = 0; c < cols; c++) widths[c] += extra;
    }
    const xOf = (c) => M.left + indent + widths.slice(0, c).reduce((a, b) => a + b, 0);

    const findImg = (node) => {
      for (const c of node.children || []) {
        if (c.type !== 'element') continue;
        if (c.name === 'img') return c;
        const hit = findImg(c);
        if (hit) return hit;
      }
      return null;
    };
    const layouts = [];
    for (const row of grid) {
      const cells = [];
      let height = 0;
      for (let c = 0; c < cols; c++) {
        const slot = row[c];
        if (!slot || slot.cont) { cells.push(null); continue; }
        const w = widths.slice(c, c + slot.colspan).reduce((a, b) => a + b, 0);
        const lines = this.wrap(cellSegments(slot.cell), w - pad * 2);
        // A picture in a cell (an infobox logo) is drawn above the cell's text;
        // segments() cannot place it inline, and "[image]" is not the document.
        const imgNode = findImg(slot.cell);
        const info = imgNode ? await this.loadImage(imgNode) : null;
        let img = null;
        if (info) {
          const size = Pdf.sizeOf(imgNode, info);
          if (size.w > 0 && size.h > 0) {
            const wPt = Math.min(size.w, w - pad * 2);
            img = { info, w: wPt, h: size.h * (wPt / size.w) };
          }
        }
        const h = lines.length * lh + pad * 2 + (img ? img.h + 4 : 0);
        cells.push({ slot, lines, w, h, img, imgNode, align: cellAlign(slot.cell) });
        height = Math.max(height, h);
      }
      layouts.push({ cells, height: Math.max(height, 18) });
    }

    const contentBox = PAGE_H - M.top - M.bottom;
    if (layouts.some((row) => row.height > contentBox)) {
      this.warn('a table row taller than a page is rendered as text');
      for (const tr of rows) {
        this.paragraph([{ type: 'text', text: textOf(tr).replace(/\s+/g, ' ').trim() }], { indent });
      }
      return;
    }

    this.y += 4;
    const drawRow = (r) => {
      const row = layouts[r];
      this.ensure(row.height);
      const top = this.y;
      for (let c = 0; c < cols; c++) {
        const cell = row.cells[c];
        if (!cell) continue;
        const x = xOf(c);
        if (cell.slot.cell.name === 'th') this.rect(x, top, cell.w, row.height, gray(0.945));
        this.op(`q ${RULE} 0.6 w ${x.toFixed(2)} ${(PAGE_H - top - row.height).toFixed(2)} ${cell.w.toFixed(2)} ${row.height.toFixed(2)} re S Q`);
        let lineTop = top + pad;
        if (cell.img) {
          const ref = this.xobject(cell.img.info);
          const ix = x + pad + ((cell.w - pad * 2) - cell.img.w) / 2;
          this.op(`q ${cell.img.w.toFixed(2)} 0 0 ${cell.img.h.toFixed(2)} ${ix.toFixed(2)} ${(PAGE_H - lineTop - cell.img.h).toFixed(2)} cm ${ref} Do Q`);
          lineTop += cell.img.h + 4;
        }
        for (const line of cell.lines) {
          this.drawLineAt(line, x + pad, lineTop, lh, cell.align, cell.w - pad * 2);
          lineTop += lh;
        }
      }
      this.y += row.height;
    };
    for (let r = 0; r < layouts.length; r++) {
      const before = this.pages.length;
      drawRow(r);
      if (this.pages.length !== before && r > 0) void 0;
    }
    this.y += 10;
  }

  async figure(n, indent) {
    const kids = n.children || [];
    const img = kids.find((c) => isEl(c, 'img'));
    if (img) await this.image(img, indent);
    const cap = kids.find((c) => isEl(c, 'figcaption'));
    if (cap) this.paragraph(cap.children || [], { indent, italic: true, align: 'center', size: 9.5, after: 8 });
    const extra = kids.filter((c) => c !== img && c !== cap);
    if (extra.length) await this.blocks(extra, indent);
  }

  async aside(n, indent) {
    if (n.attrs['data-state'] === 'resolved') {
      this.warn('a resolved comment thread is not printed (SPEC §5)');
      return;
    }
    const page = this.pages.length - 1;
    const top = this.y;
    const note = n.attrs['data-note'];
    const thread = n.attrs['data-thread'];
    const label = note ? String(note).toUpperCase() : thread ? 'Comment' : '';
    if (note) {
      const saved = this.ink;
      this.ink = SOFT;
      if (label) this.paragraph([{ type: 'text', text: label }], { indent, size: 8.5, after: 1, color: SOFT });
      await this.blocks(n.children, indent + 10);
      this.ink = saved;
    } else {
      const saved = this.ink;
      this.ink = SOFT;
      await this.blocks(n.children, indent + 10);
      this.ink = saved;
    }
    if (this.pages.length - 1 === page && label) {
      this.op(`q ${RULE} 2 w ${(M.left + indent + 2).toFixed(2)} ${(PAGE_H - this.y).toFixed(2)} m ${(M.left + indent + 2).toFixed(2)} ${(PAGE_H - top).toFixed(2)} l S Q`);
    }
    this.y += 6;
  }

  // ------------------------------------------------------------------ images

  resolve(src) {
    if (this.opts.resolveImage) {
      const got = this.opts.resolveImage(src);
      if (got && got.bytes) return got;
    }
    return dataUri(src);
  }

  /** Image bytes → decoded raster, cached; `null` when it cannot be shown. */
  async loadImage(node) {
    const src = node.attrs.src || '';
    if (!this.imageCache.has(src)) {
      const res = this.resolve(src);
      if (!res) {
        this.warn(`image kept as text, could not resolve: ${src || '(no src)'}`);
        this.imageCache.set(src, Promise.resolve(null));
      } else {
        this.imageCache.set(src, decodeImage(res.bytes, res.mime, (m) => this.warn(m)));
      }
    }
    return this.imageCache.get(src);
  }

  /** The placed size of an image: declared pixels, else its own dimensions. */
  static sizeOf(node, info) {
    if (!(info.width > 0) || !(info.height > 0)) return { w: 0, h: 0 };
    const px = (v) => (/^\d+(?:\.\d+)?$/.test(v ?? '') ? Number(v) : 0);
    let w = (px(node.attrs.width) || info.width) * 0.75;
    let h = (px(node.attrs.height) || (px(node.attrs.width) ? px(node.attrs.width) * (info.height / info.width) : info.height)) * 0.75;
    if (!w || !h || !Number.isFinite(w) || !Number.isFinite(h)) { w = info.width * 0.75; h = info.height * 0.75; }
    return { w, h };
  }

  async image(node, indent, align = 'center') {
    const alt = node.attrs.alt || '';
    const info = await this.loadImage(node);
    if (!info) {
      this.paragraph([{ type: 'text', text: imagePlaceholder(alt) }], { indent, italic: true, color: SOFT, after: 8 });
      return;
    }
    let { w, h } = Pdf.sizeOf(node, info);
    if (!(w > 0 && h > 0)) {
      this.warn('an image with no usable dimensions is drawn as its alt text');
      this.paragraph([{ type: 'text', text: imagePlaceholder(alt) }], { indent, italic: true, color: SOFT, after: 8 });
      return;
    }
    const maxW = CW - indent;
    if (w > maxW) { h *= maxW / w; w = maxW; }
    const maxH = PAGE_H - M.top - M.bottom - 24;
    if (h > maxH) { w *= maxH / h; h = maxH; }
    this.ensure(h + 6);
    const x = M.left + indent + (align === 'center' ? (maxW - w) / 2 : 0);
    const ref = this.xobject(info);
    this.op(`q ${w.toFixed(2)} 0 0 ${h.toFixed(2)} ${x.toFixed(2)} ${(PAGE_H - this.y - h).toFixed(2)} cm ${ref} Do Q`);
    this.y += h + 6;
  }

  xobject(info) {
    const name = `Im${this.xobjects.length + 1}`;
    let smask = '';
    if (info.alpha) {
      const aid = this.alloc({ dict: `<< /Type /XObject /Subtype /Image /Width ${info.width} /Height ${info.height} /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode /Length ${info.alpha.length} >>`, data: info.alpha });
      smask = ` /SMask ${aid} 0 R`;
    }
    const filter = info.dct ? '/Filter /DCTDecode' : `/Filter /FlateDecode${info.params ? ` /DecodeParms ${info.params}` : ''}`;
    const id = this.alloc({
      dict: `<< /Type /XObject /Subtype /Image /Width ${info.width} /Height ${info.height} /ColorSpace ${info.colorSpace} /BitsPerComponent ${info.bpc} ${filter}${smask} /Length ${info.stream.length} >>`,
      data: info.stream,
    });
    this.xobjects.push({ name, id });
    return `/${name}`;
  }

  // ------------------------------------------------------------- serializing

  finish() {
    const total = this.pages.length;
    this.pages.forEach((p, i) => {
      const label = encode(`${i + 1} / ${total}`);
      const w = measure(label, 'F1', 8);
      p.ops.push(`BT ${gray(0.55)} /F1 8 Tf 1 0 0 1 ${(M.left + (CW - w) / 2).toFixed(2)} ${(M.bottom / 2).toFixed(2)} Tm ${pdfString(label)} Tj ET`);
    });

    const xobjects = this.xobjects.length
      ? `/XObject << ${this.xobjects.map((x) => `/${x.name} ${x.id} 0 R`).join(' ')} >>`
      : '';
    const fonts = Object.entries(this.fontIds).map(([k, id]) => `/${k} ${id} 0 R`).join(' ');
    const pageIds = [];
    for (const p of this.pages) {
      const data = latin1(p.ops.join('\n'));
      const contentId = this.alloc({ dict: `<< /Length ${data.length} >>`, data });
      const annots = p.annots.length ? `/Annots [${p.annots.join(' ')}]` : '';
      const id = this.alloc({
        dict: `<< /Type /Page /Parent 0 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] /Resources << /Font << ${fonts} >> ${xobjects} >> /Contents ${contentId} 0 R ${annots} >>`,
      });
      pageIds.push(id);
    }
    const pagesId = this.alloc({ dict: `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>` });
    for (const id of pageIds) {
      const o = this.objects.get(id);
      o.dict = o.dict.replace('/Parent 0 0 R', `/Parent ${pagesId} 0 R`);
    }
    const catalogId = this.alloc({ dict: `<< /Type /Catalog /Pages ${pagesId} 0 R >>` });
    const info = [`/Producer ${pdfString('neodoc ' + (this.opts.version || ''))}`];
    if (this.opts.title) info.push(`/Title ${pdfString(encode(String(this.opts.title)))}`);
    if (this.opts.author) info.push(`/Author ${pdfString(encode(String(this.opts.author)))}`);
    if (this.opts.date) {
      const m = /^(\d{4}-\d{2}-\d{2})(?:T(\d{2}:\d{2}(?::\d{2})?))?/.exec(String(this.opts.date));
      if (m) info.push(`/CreationDate ${pdfString(`D:${m[1].replace(/-/g, '')}${(m[2] || '00:00:00').replace(/:/g, '')}`)}`);
    }
    const infoId = this.alloc({ dict: `<< ${info.join(' ')} >>` });

    const chunks = [];
    let offset = 0;
    // A string is PDF syntax (one byte per char in Latin-1); a Uint8Array is a
    // stream body. Keep the strings until the end: converting every object header
    // into its own tiny array was most of the serializer's allocations.
    const push = (part) => { chunks.push(part); offset += part.length; };
    push('%PDF-1.4\n%');
    push(String.fromCharCode(0xe2, 0xe3, 0xcf, 0xd3));
    push('\n');
    const offsets = new Array(this.next).fill(0);
    for (let id = 1; id < this.next; id++) {
      const body = this.objects.get(id);
      offsets[id] = offset;
      push(`${id} 0 obj\n${body.dict}\n`);
      if (body.data) { push('stream\n'); push(body.data); push('\nendstream\n'); }
      push('endobj\n');
    }
    const xref = offset;
    push(`xref\n0 ${this.next}\n0000000000 65535 f \n`);
    for (let id = 1; id < this.next; id++) push(`${String(offsets[id]).padStart(10, '0')} 00000 n \n`);
    push(`trailer\n<< /Size ${this.next} /Root ${catalogId} 0 R /Info ${infoId} 0 R >>\nstartxref\n${xref}\n%%EOF\n`);

    const out = new Uint8Array(offset);
    let at = 0;
    for (const c of chunks) {
      if (c instanceof Uint8Array) out.set(c, at);
      else for (let i = 0; i < c.length; i++) out[at + i] = c.charCodeAt(i) & 0xff;
      at += c.length;
    }
    return out;
  }
}

/** The document's body → a PDF file. Async because images may need inflating. */
export async function toPdf(bodyNode, opts = {}) {
  const pdf = new Pdf(opts);
  await pdf.blocks(bodyNode.children || []);
  return { bytes: pdf.finish(), warnings: pdf.warnings };
}
