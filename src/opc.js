// Lossless Office package IO (docs/WORD-EDITING.md).
//
// `docx.js` builds a new package and `docx-import.js` reads one leniently. This
// module does neither: it swaps named parts inside an existing zip and copies
// every other byte range as it stands, compressed data and timestamps included.
// Anything it cannot copy with certainty is refused, never repaired.

import { crc32, deflateRaw } from './docx.js';
import { inflateRaw } from './docx-import.js';

const MAX_PART = 256 * 1024 * 1024;
const LOCAL = 0x04034b50;
const CENTRAL = 0x02014b50;
const END = 0x06054b50;
const utf8 = new TextDecoder();

function findEnd(view, length) {
  for (let i = length - 22; i >= Math.max(0, length - 65557); i--) {
    if (view.getUint32(i, true) === END && i + 22 + view.getUint16(i + 20, true) === length) return i;
  }
  return -1;
}

/** Parse the directory. `read(name)` inflates one part; `replace(parts)` returns new package bytes. */
export function openPackage(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length > 8 && view.getUint32(0) === 0xd0cf11e0) {
    throw new Error('not an open .docx package: password-protected, rights-managed, or a legacy .doc file');
  }
  const end = findEnd(view, bytes.length);
  if (end < 0) throw new Error('not a .docx package (no zip directory at the end of the file)');
  const count = view.getUint16(end + 10, true);
  const directory = view.getUint32(end + 16, true);
  if (count === 0xffff || directory === 0xffffffff) throw new Error('zip64 packages are not supported');

  const entries = [];
  const byName = new Map();
  const seen = new Set();
  let at = directory;
  for (let i = 0; i < count; i++) {
    if (at + 46 > end || view.getUint32(at, true) !== CENTRAL) throw new Error('damaged zip directory');
    const nameLength = view.getUint16(at + 28, true);
    const size = 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
    const entry = {
      name: utf8.decode(bytes.subarray(at + 46, at + 46 + nameLength)),
      record: at,
      recordEnd: at + size,
      flags: view.getUint16(at + 8, true),
      method: view.getUint16(at + 10, true),
      crc: view.getUint32(at + 16, true),
      packed: view.getUint32(at + 20, true),
      size: view.getUint32(at + 24, true),
      offset: view.getUint32(at + 42, true),
    };
    if (entry.packed === 0xffffffff || entry.size === 0xffffffff || entry.offset === 0xffffffff) throw new Error('zip64 packages are not supported');
    if (entry.flags & 1) throw new Error(`${entry.name}: encrypted zip entry`);
    if (entry.offset + 30 > directory || view.getUint32(entry.offset, true) !== LOCAL) throw new Error(`${entry.name}: damaged zip entry`);
    // Part names are case-insensitive in OPC; two entries for one part have no defined winner.
    const key = entry.name.toLowerCase();
    if (seen.has(key)) throw new Error(`${entry.name}: stored twice in the package`);
    seen.add(key);
    entry.data = entry.offset + 30 + view.getUint16(entry.offset + 26, true) + view.getUint16(entry.offset + 28, true);
    entries.push(entry);
    byName.set(entry.name, entry);
    at += size;
  }

  // The region of an entry runs to the next one, so data descriptors and padding travel along.
  const inOrder = [...entries].sort((a, b) => a.offset - b.offset);
  inOrder.forEach((entry, i) => {
    entry.regionEnd = inOrder[i + 1]?.offset ?? directory;
    if (entry.data + entry.packed > entry.regionEnd) throw new Error(`${entry.name}: overlapping zip entries`);
  });

  async function read(name) {
    const entry = byName.get(name);
    if (!entry) return null;
    if (entry.size > MAX_PART) throw new Error(`${name}: over the size limit`);
    const raw = bytes.subarray(entry.data, entry.data + entry.packed);
    if (entry.method !== 0 && entry.method !== 8) throw new Error(`${name}: unsupported zip method ${entry.method}`);
    const data = entry.method === 0 ? raw : await inflateRaw(raw, MAX_PART);
    if (data.length !== entry.size || crc32(data) !== entry.crc) throw new Error(`${name}: checksum mismatch, the file is damaged`);
    return data;
  }

  async function replace(parts) {
    for (const name of parts.keys()) if (!byName.has(name)) throw new Error(`${name}: no such part`);
    const chunks = [bytes.subarray(0, inOrder[0]?.offset ?? directory)];
    let length = chunks[0].length;
    const moved = new Map();
    const push = (chunk) => { chunks.push(chunk); length += chunk.length; };
    for (const entry of inOrder) {
      const now = { offset: length };
      moved.set(entry, now);
      const data = parts.get(entry.name);
      if (!data) { push(bytes.subarray(entry.offset, entry.regionEnd)); continue; }
      const deflated = await deflateRaw(data);
      const packed = deflated ?? data;
      Object.assign(now, { flags: entry.flags & ~8, method: deflated ? 8 : 0, crc: crc32(data), packed: packed.length, size: data.length });
      const nameEnd = entry.offset + 30 + view.getUint16(entry.offset + 26, true);
      const header = bytes.slice(entry.offset, nameEnd);
      const h = new DataView(header.buffer);
      h.setUint16(6, now.flags, true);
      h.setUint16(8, now.method, true);
      h.setUint32(14, now.crc, true);
      h.setUint32(18, now.packed, true);
      h.setUint32(22, now.size, true);
      h.setUint16(28, 0, true);
      push(header);
      push(packed);
    }
    const start = length;
    for (const entry of entries) {
      const now = moved.get(entry);
      const record = bytes.slice(entry.record, entry.recordEnd);
      const r = new DataView(record.buffer);
      if (now.size !== undefined) {
        r.setUint16(8, now.flags, true);
        r.setUint16(10, now.method, true);
        r.setUint32(16, now.crc, true);
        r.setUint32(20, now.packed, true);
        r.setUint32(24, now.size, true);
      }
      r.setUint32(42, now.offset, true);
      push(record);
    }
    const tail = bytes.slice(end);
    const t = new DataView(tail.buffer);
    t.setUint32(12, length - start, true);
    t.setUint32(16, start, true);
    push(tail);
    const result = new Uint8Array(length);
    let to = 0;
    for (const chunk of chunks) { result.set(chunk, to); to += chunk.length; }
    return result;
  }

  return { entries, read, replace };
}
