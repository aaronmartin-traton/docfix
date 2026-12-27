// DocLang archive (.dclx) writer and reader (spec Annex B,
// local://doclang-adaptation-design.md Decision 1).
//
// An archive is an OPC package: `document.xml` (the projection), the original
// .docx embedded as the `source` relationship — bytes unmodified, so the
// canonical document always travels with its projection — and a source
// descriptor recording the original file name.
//
// ponytail: one source part per archive, no page images or media yet; extend
// when a real workflow needs review rasters alongside the projection.

import { crc32, deflateRaw } from './docx.js';
import { openPackage } from './opc.js';
import { toDoclang } from './doclang.js';

const XML_DECL = '<?xml version="1.0" encoding="UTF-8"?>';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL = 'http://doclang.ai/ns/package/2026/relationships/document';
const SOURCE_REL = 'http://doclang.ai/ns/package/2026/relationships/source';
const SOURCE_META_REL = 'http://doclang.ai/ns/package/2026/relationships/source-metadata';
const DOC_TYPE = 'application/vnd.doclang.document+xml';
const META_TYPE = 'application/vnd.doclang.source-metadata+xml';
const RELS_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

const escA = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const contentTypes = () => `${XML_DECL}<Types xmlns="${CT_NS}">`
  + `<Default Extension="rels" ContentType="${RELS_TYPE}"/>`
  + `<Default Extension="xml" ContentType="application/xml"/>`
  + `<Override PartName="/document.xml" ContentType="${DOC_TYPE}"/>`
  + `<Override PartName="/source-metadata.xml" ContentType="${META_TYPE}"/>`
  + `</Types>`;

const rootRels = () => `${XML_DECL}<Relationships xmlns="${RELS_NS}">`
  + `<Relationship Id="rId1" Type="${DOC_REL}" Target="document.xml"/>`
  + `<Relationship Id="rId2" Type="${SOURCE_REL}" Target="source.docx"/>`
  + `<Relationship Id="rId3" Type="${SOURCE_META_REL}" Target="source-metadata.xml"/>`
  + `</Relationships>`;

const sourceMeta = (name) => `${XML_DECL}<source xmlns="http://doclang.ai/ns/package/2026/source-metadata"${name ? ` name="${escA(name)}"` : ''}/>`;

/**
 * Build an archive from a .docx: bytes unmodified inside, projection derived.
 * Returns `{ archive, xml, revision, warnings }`.
 */
export async function packDoclang(bytes, name) {
  const { xml, revision, warnings } = await toDoclang(bytes);
  const parts = [
    { name: '[Content_Types].xml', data: new TextEncoder().encode(contentTypes()) },
    { name: '_rels/.rels', data: new TextEncoder().encode(rootRels()) },
    { name: 'document.xml', data: new TextEncoder().encode(xml) },
    { name: 'source.docx', data: bytes },
    { name: 'source-metadata.xml', data: new TextEncoder().encode(sourceMeta(name)) },
  ];
  return { archive: await zipParts(parts), xml, revision, warnings };
}

/** The raw-zip entry writer `src/docx.js` uses for .docx export. */
async function zipParts(parts) {
  const enc = new TextEncoder();
  const local = [];
  const central = [];
  let offset = 0;

  const deflatedAll = await Promise.all(parts.map((p) => deflateRaw(p.data)));
  for (let k = 0; k < parts.length; k++) {
    const part = parts[k];
    const label = enc.encode(part.name);
    const deflated = deflatedAll[k];
    const method = deflated ? 8 : 0;
    const raw = deflated || part.data;
    const crc = crc32(part.data);
    const head = new Uint8Array(30 + label.length);
    const hv = new DataView(head.buffer);
    hv.setUint32(0, 0x04034b50, true);
    hv.setUint16(4, 20, true);
    hv.setUint16(8, method, true);
    hv.setUint32(14, crc, true);
    hv.setUint32(18, raw.length, true);
    hv.setUint32(22, part.data.length, true);
    hv.setUint16(26, label.length, true);
    head.set(label, 30);
    local.push(head, raw);

    const dir = new Uint8Array(46 + label.length);
    const dv = new DataView(dir.buffer);
    dv.setUint32(0, 0x02014b50, true);
    dv.setUint16(10, method, true);
    dv.setUint32(16, crc, true);
    dv.setUint32(20, raw.length, true);
    dv.setUint32(24, part.data.length, true);
    dv.setUint16(28, label.length, true);
    dv.setUint32(42, offset, true);
    dir.set(label, 46);
    central.push(dir);
    offset += head.length + raw.length;
  }

  const dirSize = central.reduce((n, c) => n + c.length, 0);
  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, parts.length, true);
  ev.setUint16(10, parts.length, true);
  ev.setUint32(12, dirSize, true);
  ev.setUint32(16, offset, true);
  const all = [...local, ...central, end];
  const total = all.reduce((n, c) => n + c.length, 0);
  const out = new Uint8Array(total);
  let at = 0;
  for (const c of all) { out.set(c, at); at += c.length; }
  return out;
}

/**
 * Read an archive: the projection text, the original .docx bytes, and the
 * descriptor. Throws when the archive is not a .dclx of this shape.
 */
export async function unpackDoclang(archiveBytes) {
  const pkg = openPackage(archiveBytes);
  const document = await pkg.read('document.xml');
  const source = await pkg.read('source.docx');
  if (!document || !source) throw new Error('not a doclang archive (document.xml or source.docx missing)');
  const meta = await pkg.read('source-metadata.xml');
  return {
    xml: new TextDecoder().decode(document),
    source,
    name: meta ? / name="([^"]*)"/.exec(new TextDecoder().decode(meta))?.[1] : undefined,
  };
}
