// WordprocessingML constructs that synthetic documents (not whole fixtures) can
// state precisely: content controls, paragraph-level revisions, fields' cached
// results, symbols, tabs, footnotes and alternates. The package is store-only,
// because the reader must not care how a real editor compressed its parts.
import test from 'node:test';
import assert from 'node:assert/strict';
import { crc32 } from 'node:zlib';
import { fromDocx } from '../src/docx-import.js';
import { normalizeFragment, serialize } from '../src/format.js';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** A minimal OPC package: a store-only zip is a valid zip. */
function zipStore(files) {
  const locals = [];
  const central = [];
  let offset = 0;
  for (const [name, text] of Object.entries(files)) {
    const data = Buffer.from(text, 'utf8');
    const nameBytes = Buffer.from(name, 'utf8');
    const sum = crc32(data) >>> 0;
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0, 6);
    local.writeUInt16LE(0, 8);
    local.writeUInt32LE(sum, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    locals.push(local, nameBytes, data);
    const dir = Buffer.alloc(46);
    dir.writeUInt32LE(0x02014b50, 0);
    dir.writeUInt16LE(20, 4);
    dir.writeUInt16LE(20, 6);
    dir.writeUInt32LE(sum, 16);
    dir.writeUInt32LE(data.length, 20);
    dir.writeUInt32LE(data.length, 24);
    dir.writeUInt16LE(nameBytes.length, 28);
    dir.writeUInt32LE(offset, 42);
    central.push(dir, nameBytes);
    offset += 30 + nameBytes.length + data.length;
  }
  const cd = Buffer.concat(central);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  const count = central.length / 2;
  eocd.writeUInt16LE(count, 8);
  eocd.writeUInt16LE(count, 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, eocd]);
}

const docx = (body, extra = {}) => zipStore({
  'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?><w:document ${W} ${R}><w:body>${body}</w:body></w:document>`,
  ...extra,
});

/** Imported nodes go through the same canonicalization a CLI import performs. */
const canonical = (nodes) => serialize({ children: normalizeFragment(serialize({ children: nodes })).nodes });

test('docx: a paragraph-level revision keeps its author and its text', async () => {
  const back = await fromDocx(docx(
    '<w:ins w:id="1" w:author="Ada" w:date="2024-01-02T03:04:05Z"><w:p><w:r><w:t>added</w:t></w:r></w:p></w:ins>'
    + '<w:del w:id="2" w:author="Ada" w:date="2024-01-02T03:04:06Z"><w:p><w:r><w:delText>removed</w:delText></w:r></w:p></w:del>',
  ));
  const out = serialize({ children: back.nodes });
  assert.match(out, /<p><ins data-at="2024-01-02T03:04:05Z" data-author="Ada">added<\/ins><\/p>/);
  assert.match(out, /<p><del data-at="2024-01-02T03:04:06Z" data-author="Ada">removed<\/del><\/p>/);
});

test('docx: content controls are transparent, not dropped', async () => {
  const back = await fromDocx(docx(
    '<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>inside a control</w:t></w:r></w:p></w:sdtContent></w:sdt>',
  ));
  assert.match(serialize({ children: back.nodes }), /<p>inside a control<\/p>/);
});

test('docx: alternate content is read once, from the fallback', async () => {
  const back = await fromDocx(docx(
    '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    + '<mc:Choice Requires="wps"><w:t>twice?</w:t></mc:Choice>'
    + '<mc:Fallback><w:t>once</w:t></mc:Fallback>'
    + '</mc:AlternateContent></w:r></w:p>',
  ));
  const out = serialize({ children: back.nodes });
  assert.match(out, /once/);
  assert.doesNotMatch(out, /twice\?/);
});

test('docx: tabs, no-break hyphens, soft hyphens and Wingdings bullets map', async () => {
  const back = await fromDocx(docx(
    '<w:p><w:r><w:t>A</w:t><w:tab/><w:t>B</w:t><w:noBreakHyphen/><w:t>long</w:t></w:r></w:p>'
    + '<w:p><w:r><w:sym w:font="Wingdings" w:char="F0B7"/></w:r></w:p>'
    + '<w:p><w:r><w:softHyphen/><w:t>soft</w:t></w:r></w:p>',
  ));
  const out = canonical(back.nodes);
  assert.match(out, /A B-long/);
  assert.match(out, /\u2022/);
  assert.match(out, /\u00adsoft/);
  assert.equal(back.warnings.length, 0);
});

test('docx: a footnote becomes a marker and a Notes section', async () => {
  const back = await fromDocx(docx(
    '<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>',
    {
      'word/footnotes.xml': `<w:footnotes ${W}><w:footnote w:id="-1" w:type="separator"/><w:footnote w:id="1"><w:p><w:r><w:t>Note text</w:t></w:r></w:p></w:footnote></w:footnotes>`,
    },
  ));
  const out = serialize({ children: back.nodes });
  assert.match(out, /<sup><a href="#fn-1">\[1\]<\/a><\/sup>/);
  assert.match(out, /<section data-title="Notes">\s*<ol>\s*<li id="fn-1">Note text<\/li>\s*<\/ol>\s*<\/section>/);
});

test('docx: a cached field result is kept without its instruction', async () => {
  const back = await fromDocx(docx(
    '<w:p><w:fldSimple w:instr=" PAGE \\* MERGEFORMAT "><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p>',
  ));
  const out = serialize({ children: back.nodes });
  assert.match(out, /<p>7<\/p>/);
  assert.doesNotMatch(out, /PAGE/);
  assert.match(back.warnings.join(' | '), /fields keep their computed text/);
});
