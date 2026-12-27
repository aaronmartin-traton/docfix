import { deflateRawSync, inflateRawSync } from 'node:zlib';
import { DocxError } from '../errors';
import { parseLfsPointer } from './lfs';

const EOCD_SIGNATURE = 0x06054b50;
const ZIP64_LOCATOR_SIGNATURE = 0x07064b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const LOCAL_SIGNATURE = 0x04034b50;
const DESCRIPTOR_SIGNATURE = 0x08074b50;
const EOCD_MIN_SIZE = 22;
const EOCD_MAX_COMMENT = 0xffff;
const LOCAL_FIXED_SIZE = 30;
const CENTRAL_FIXED_SIZE = 46;
const UINT16_MAX = 0xffff;
const UINT32_MAX = 0xffffffff;
const MAX_UNCOMPRESSED_ENTRY_SIZE = 128 * 1024 * 1024;
const MAX_UNCOMPRESSED_ARCHIVE_SIZE = 512 * 1024 * 1024;
const UTF8_FLAG = 1 << 11;
const DESCRIPTOR_FLAG = 1 << 3;
const ENCRYPTION_FLAGS = (1 << 0) | (1 << 6) | (1 << 13);
const decoder = new TextDecoder('utf-8', { fatal: true });
const encoder = new TextEncoder();

export interface ZipHeaderMeta {
  readonly version: number;
  readonly versionMadeBy: number;
  readonly flags: number;
  readonly dosTime: number;
  readonly dosDate: number;
  readonly extra: Uint8Array;
  readonly localExtra: Uint8Array;
  readonly comment: Uint8Array;
  readonly internalAttributes: number;
  readonly externalAttributes: number;
}

export interface ZipEntry {
  readonly name: string;
  readonly method: number;
  readonly crc32: number;
  readonly compressedSize: number;
  readonly uncompressedSize: number;
  readonly raw: Uint8Array;
  readonly header: ZipHeaderMeta;
}

interface ZipRecord {
  readonly entry: ZipEntry;
  readonly localRecord: Uint8Array;
  readonly centralRecord: Uint8Array;
  readonly localDataOffset: number;
}

interface ArchiveState {
  readonly records: readonly ZipRecord[];
  readonly eocd: Uint8Array;
  readonly comment: Uint8Array;
}

const archiveStates = new WeakMap<ZipArchive, ArchiveState>();

const crcTable = makeCrcTable();

function makeCrcTable(): Uint32Array {
  const table = new Uint32Array(256);

  for (let value = 0; value < table.length; value += 1) {
    let remainder = value;

    for (let bit = 0; bit < 8; bit += 1) {
      remainder = (remainder & 1) === 1 ? (remainder >>> 1) ^ 0xedb88320 : remainder >>> 1;
    }

    table[value] = remainder >>> 0;
  }

  return table;
}

export function crc32(bytes: Uint8Array): number {
  let value = 0xffffffff;

  for (const byte of bytes) {
    // The mask restricts this lookup to the 256-entry table.
    value = (value >>> 8) ^ crcTable[(value ^ byte) & 0xff]!;
  }

  return (value ^ 0xffffffff) >>> 0;
}

function fail(code: 'NOT_ZIP' | 'LFS_POINTER' | 'UNSUPPORTED_ZIP' | 'CORRUPT_ZIP', message: string): never {
  throw new DocxError(code, message);
}

function hasRange(total: number, offset: number, length: number): boolean {
  return offset >= 0 && length >= 0 && offset <= total && length <= total - offset;
}

function bytesEqual(left: Uint8Array, right: Uint8Array): boolean {
  if (left.length !== right.length) return false;

  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index]) return false;
  }

  return true;
}

function findEocd(bytes: Uint8Array, view: DataView): number {
  const earliest = Math.max(0, bytes.length - EOCD_MIN_SIZE - EOCD_MAX_COMMENT);
  let signatureFound = false;

  for (let offset = bytes.length - EOCD_MIN_SIZE; offset >= earliest; offset -= 1) {
    if (view.getUint32(offset, true) !== EOCD_SIGNATURE) continue;

    signatureFound = true;
    const commentLength = view.getUint16(offset + 20, true);

    if (offset + EOCD_MIN_SIZE + commentLength === bytes.length) return offset;
  }

  if (signatureFound || (bytes.length >= 4 && view.getUint32(0, true) === LOCAL_SIGNATURE)) {
    fail('CORRUPT_ZIP', 'ZIP end-of-central-directory record is missing or malformed.');
  }

  fail('NOT_ZIP', 'Input is not a ZIP archive.');
}

function validateExtra(extra: Uint8Array): void {
  const view = new DataView(extra.buffer, extra.byteOffset, extra.byteLength);
  let offset = 0;

  while (offset < extra.length) {
    if (extra.length - offset < 4) fail('CORRUPT_ZIP', 'Malformed ZIP extra field.');

    const id = view.getUint16(offset, true);
    const size = view.getUint16(offset + 2, true);
    offset += 4;

    if (!hasRange(extra.length, offset, size)) fail('CORRUPT_ZIP', 'Malformed ZIP extra field length.');

    if (id === 0x0001) fail('UNSUPPORTED_ZIP', 'ZIP64 archives are not supported.');

    offset += size;
  }
}

function decodeName(nameBytes: Uint8Array): string {
  try {
    return decoder.decode(nameBytes);
  } catch {
    fail('CORRUPT_ZIP', 'ZIP entry name is not valid UTF-8.');
  }
}

function matchesOptionalLocalValue(local: number, central: number): boolean {
  return local === 0 || local === central;
}

function descriptorLength(bytes: Uint8Array, view: DataView, offset: number, entryCrc: number, compressed: number, uncompressed: number): number {
  if (!hasRange(bytes.length, offset, 12)) fail('CORRUPT_ZIP', 'ZIP data descriptor is truncated.');

  if (view.getUint32(offset, true) === DESCRIPTOR_SIGNATURE && hasRange(bytes.length, offset, 16)) {
    if (view.getUint32(offset + 4, true) === entryCrc
      && view.getUint32(offset + 8, true) === compressed
      && view.getUint32(offset + 12, true) === uncompressed) return 16;
  }

  if (view.getUint32(offset, true) === entryCrc
    && view.getUint32(offset + 4, true) === compressed
    && view.getUint32(offset + 8, true) === uncompressed) return 12;

  fail('CORRUPT_ZIP', 'ZIP data descriptor does not match the central directory.');
}

function makeRecord(bytes: Uint8Array, view: DataView, centralOffset: number, centralEnd: number): ZipRecord {
  if (!hasRange(centralEnd, centralOffset, CENTRAL_FIXED_SIZE)) fail('CORRUPT_ZIP', 'Truncated ZIP central directory entry.');

  if (view.getUint32(centralOffset, true) !== CENTRAL_SIGNATURE) fail('CORRUPT_ZIP', 'Invalid ZIP central directory signature.');

  const versionMadeBy = view.getUint16(centralOffset + 4, true);
  const version = view.getUint16(centralOffset + 6, true);
  const flags = view.getUint16(centralOffset + 8, true);
  const method = view.getUint16(centralOffset + 10, true);
  const dosTime = view.getUint16(centralOffset + 12, true);
  const dosDate = view.getUint16(centralOffset + 14, true);
  const checksum = view.getUint32(centralOffset + 16, true);
  const compressedSize = view.getUint32(centralOffset + 20, true);
  const uncompressedSize = view.getUint32(centralOffset + 24, true);
  const nameLength = view.getUint16(centralOffset + 28, true);
  const extraLength = view.getUint16(centralOffset + 30, true);
  const commentLength = view.getUint16(centralOffset + 32, true);
  const diskStart = view.getUint16(centralOffset + 34, true);
  const internalAttributes = view.getUint16(centralOffset + 36, true);
  const externalAttributes = view.getUint32(centralOffset + 38, true);
  const localOffset = view.getUint32(centralOffset + 42, true);
  const variableLength = nameLength + extraLength + commentLength;
  const centralLength = CENTRAL_FIXED_SIZE + variableLength;

  if (!hasRange(centralEnd, centralOffset, centralLength)) fail('CORRUPT_ZIP', 'Truncated ZIP central directory fields.');

  if (compressedSize === UINT32_MAX || uncompressedSize === UINT32_MAX || localOffset === UINT32_MAX || diskStart === UINT16_MAX) {
    fail('UNSUPPORTED_ZIP', 'ZIP64 archives are not supported.');
  }

  if (uncompressedSize > MAX_UNCOMPRESSED_ENTRY_SIZE) {
    fail('UNSUPPORTED_ZIP', 'ZIP entry exceeds the 128 MiB uncompressed size limit.');
  }

  if (diskStart !== 0) fail('UNSUPPORTED_ZIP', 'Multi-disk ZIP archives are not supported.');

  if ((flags & ENCRYPTION_FLAGS) !== 0) fail('UNSUPPORTED_ZIP', 'Encrypted ZIP entries are not supported.');

  if (method !== 0 && method !== 8) fail('UNSUPPORTED_ZIP', `ZIP compression method ${method} is not supported.`);

  const nameStart = centralOffset + CENTRAL_FIXED_SIZE;
  const nameBytes = bytes.subarray(nameStart, nameStart + nameLength);
  const extraStart = nameStart + nameLength;
  const extra = bytes.subarray(extraStart, extraStart + extraLength);
  const comment = bytes.subarray(extraStart + extraLength, extraStart + extraLength + commentLength);
  validateExtra(extra);

  const localView = view;

  if (!hasRange(bytes.length, localOffset, LOCAL_FIXED_SIZE)) fail('CORRUPT_ZIP', 'ZIP local file header is out of bounds.');

  if (localView.getUint32(localOffset, true) !== LOCAL_SIGNATURE) fail('CORRUPT_ZIP', 'Invalid ZIP local file header signature.');

  const localVersion = localView.getUint16(localOffset + 4, true);
  const localFlags = localView.getUint16(localOffset + 6, true);
  const localMethod = localView.getUint16(localOffset + 8, true);
  const localTime = localView.getUint16(localOffset + 10, true);
  const localDate = localView.getUint16(localOffset + 12, true);
  const localCrc = localView.getUint32(localOffset + 14, true);
  const localCompressed = localView.getUint32(localOffset + 18, true);
  const localUncompressed = localView.getUint32(localOffset + 22, true);
  const localNameLength = localView.getUint16(localOffset + 26, true);
  const localExtraLength = localView.getUint16(localOffset + 28, true);
  const localFieldsLength = LOCAL_FIXED_SIZE + localNameLength + localExtraLength;


  if (localCompressed === UINT32_MAX || localUncompressed === UINT32_MAX) fail('UNSUPPORTED_ZIP', 'ZIP64 archives are not supported.');

  if (localVersion !== version || localFlags !== flags || localMethod !== method || localTime !== dosTime || localDate !== dosDate) {
    fail('CORRUPT_ZIP', 'ZIP local and central headers disagree.');
  }

  if (!hasRange(bytes.length, localOffset, localFieldsLength)) fail('CORRUPT_ZIP', 'Truncated ZIP local header fields.');

  const localNameStart = localOffset + LOCAL_FIXED_SIZE;
  const localName = bytes.subarray(localNameStart, localNameStart + localNameLength);

  if (!bytesEqual(nameBytes, localName)) fail('CORRUPT_ZIP', 'ZIP local and central entry names disagree.');

  const localExtraStart = localNameStart + localNameLength;
  const localExtra = bytes.subarray(localExtraStart, localExtraStart + localExtraLength);
  validateExtra(localExtra);

  const descriptor = (flags & DESCRIPTOR_FLAG) !== 0;

  if (descriptor) {

    if (!matchesOptionalLocalValue(localCrc, checksum)
      || !matchesOptionalLocalValue(localCompressed, compressedSize)
      || !matchesOptionalLocalValue(localUncompressed, uncompressedSize)) {
      fail('CORRUPT_ZIP', 'ZIP local header values disagree with the data descriptor.');
    }
  } else if (localCrc !== checksum || localCompressed !== compressedSize || localUncompressed !== uncompressedSize) {
    fail('CORRUPT_ZIP', 'ZIP local and central size or CRC values disagree.');
  }

  const dataStart = localOffset + localFieldsLength;

  if (!hasRange(bytes.length, dataStart, compressedSize)) fail('CORRUPT_ZIP', 'ZIP compressed data is out of bounds.');
  const dataEnd = dataStart + compressedSize;
  const descriptorSize = descriptor ? descriptorLength(bytes, localView, dataEnd, checksum, compressedSize, uncompressedSize) : 0;
  const localRecordEnd = dataEnd + descriptorSize;

  if (localRecordEnd > centralOffset) fail('CORRUPT_ZIP', 'ZIP local entry overlaps the central directory.');

  const entry: ZipEntry = {
    name: decodeName(nameBytes),
    method,
    crc32: checksum,
    compressedSize,
    uncompressedSize,
    raw: bytes.subarray(dataStart, dataEnd),
    header: {
      version,
      versionMadeBy,
      flags,
      dosTime,
      dosDate,
      extra,
      localExtra,
      comment,
      internalAttributes,
      externalAttributes,
    },
  };

  return {
    entry,
    localRecord: bytes.subarray(localOffset, localRecordEnd),
    centralRecord: bytes.subarray(centralOffset, centralOffset + centralLength),
    localDataOffset: localFieldsLength,
  };
}

export class ZipArchive {
  readonly entries: readonly ZipEntry[];
  private readonly byName: ReadonlyMap<string, ZipEntry>;

  private constructor(records: readonly ZipRecord[], eocd: Uint8Array, comment: Uint8Array) {
    this.entries = records.map((record) => record.entry);
    const byName = new Map<string, ZipEntry>();

    for (const entry of this.entries) {
      if (!byName.has(entry.name)) byName.set(entry.name, entry);
    }

    this.byName = byName;
    archiveStates.set(this, { records, eocd, comment });
  }

  static read(bytes: Uint8Array): ZipArchive {
    if (parseLfsPointer(bytes) !== undefined) fail('LFS_POINTER', 'Input is a Git LFS pointer; fetch or smudge the DOCX content first.');

    if (bytes.length < EOCD_MIN_SIZE) fail('NOT_ZIP', 'Input is not a ZIP archive.');

    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const eocdOffset = findEocd(bytes, view);
    const diskNumber = view.getUint16(eocdOffset + 4, true);
    const centralDisk = view.getUint16(eocdOffset + 6, true);
    const diskEntries = view.getUint16(eocdOffset + 8, true);
    const totalEntries = view.getUint16(eocdOffset + 10, true);
    const centralSize = view.getUint32(eocdOffset + 12, true);
    const centralOffset = view.getUint32(eocdOffset + 16, true);
    const commentLength = view.getUint16(eocdOffset + 20, true);

    if (diskNumber === UINT16_MAX || centralDisk === UINT16_MAX || diskEntries === UINT16_MAX || totalEntries === UINT16_MAX
      || centralSize === UINT32_MAX || centralOffset === UINT32_MAX) {
      fail('UNSUPPORTED_ZIP', 'ZIP64 archives are not supported.');
    }

    if (eocdOffset >= 20 && view.getUint32(eocdOffset - 20, true) === ZIP64_LOCATOR_SIGNATURE) {
      fail('UNSUPPORTED_ZIP', 'ZIP64 archives are not supported.');
    }

    if (diskNumber !== 0 || centralDisk !== 0 || diskEntries !== totalEntries) {
      fail('UNSUPPORTED_ZIP', 'Multi-disk ZIP archives are not supported.');
    }

    if (eocdOffset + EOCD_MIN_SIZE + commentLength !== bytes.length) fail('CORRUPT_ZIP', 'Malformed ZIP end-of-central-directory comment.');

    if (!hasRange(eocdOffset, centralOffset, centralSize)) fail('CORRUPT_ZIP', 'ZIP central directory is out of bounds.');

    if (centralOffset + centralSize > eocdOffset) fail('CORRUPT_ZIP', 'ZIP central directory overlaps the end record.');

    const centralEnd = centralOffset + centralSize;
    const records: ZipRecord[] = [];
    let offset = centralOffset;
    const names = new Set<string>();
    let totalUncompressedSize = 0;

    for (let index = 0; index < totalEntries; index += 1) {
      const record = makeRecord(bytes, view, offset, centralEnd);
      const normalizedName = record.entry.name.toLowerCase();

      if (names.has(normalizedName)) fail('CORRUPT_ZIP', 'ZIP contains duplicate entry names.');
      names.add(normalizedName);

      totalUncompressedSize += record.entry.uncompressedSize;

      if (totalUncompressedSize > MAX_UNCOMPRESSED_ARCHIVE_SIZE) {
        fail('UNSUPPORTED_ZIP', 'ZIP archive exceeds the 512 MiB uncompressed size limit.');
      }

      records.push(record);
      offset += record.centralRecord.length;
    }

    if (offset !== centralEnd) fail('CORRUPT_ZIP', 'ZIP central directory size does not match its entries.');

    const eocd = bytes.subarray(eocdOffset, eocdOffset + EOCD_MIN_SIZE);
    const comment = bytes.subarray(eocdOffset + EOCD_MIN_SIZE, bytes.length);

    return new ZipArchive(records, eocd, comment);
  }

  get(name: string): ZipEntry | undefined {
    return this.byName.get(name);
  }

  data(name: string): Uint8Array {
    const entry = this.get(name);

    if (entry === undefined) fail('CORRUPT_ZIP', `ZIP entry not found: ${name}`);

    let data: Uint8Array;

    if (entry.method === 0) {
      data = entry.raw;
    } else {
      try {
        data = inflateRawSync(entry.raw);
      } catch {
        fail('CORRUPT_ZIP', `Could not inflate ZIP entry: ${name}`);
      }
    }

    if (data.length !== entry.uncompressedSize || crc32(data) !== entry.crc32) {
      fail('CORRUPT_ZIP', `ZIP entry size or CRC mismatch: ${name}`);
    }

    return data;
  }
}

interface OutputEntry {
  readonly local: Uint8Array;
  readonly central: Uint8Array;
}

function makeReplacement(record: ZipRecord, data: Uint8Array): OutputEntry {

  if (data.length > UINT32_MAX) fail('UNSUPPORTED_ZIP', 'ZIP64 output is not supported.');

  const compressed = deflateRawSync(data);

  if (compressed.length > UINT32_MAX) fail('UNSUPPORTED_ZIP', 'ZIP64 output is not supported.');

  const checksum = crc32(data);
  const flags = record.entry.header.flags & ~DESCRIPTOR_FLAG;
  // Buffer.prototype.slice is a view, so copy explicitly; headers are patched in place below.
  const localHeader = new Uint8Array(record.localRecord.subarray(0, record.localDataOffset));
  const central = new Uint8Array(record.centralRecord);
  const localView = new DataView(localHeader.buffer, localHeader.byteOffset, localHeader.byteLength);
  const centralView = new DataView(central.buffer, central.byteOffset, central.byteLength);

  localView.setUint16(6, flags, true);
  localView.setUint16(8, 8, true);
  localView.setUint32(14, checksum, true);
  localView.setUint32(18, compressed.length, true);
  localView.setUint32(22, data.length, true);
  centralView.setUint16(8, flags, true);
  centralView.setUint16(10, 8, true);
  centralView.setUint32(16, checksum, true);
  centralView.setUint32(20, compressed.length, true);
  centralView.setUint32(24, data.length, true);

  const local = new Uint8Array(localHeader.length + compressed.length);
  local.set(localHeader);
  local.set(compressed, localHeader.length);

  return { local, central };
}

function makeAddition(name: string, data: Uint8Array): OutputEntry {
  const nameBytes = encoder.encode(name);

  if (nameBytes.length > UINT16_MAX || data.length > UINT32_MAX) fail('UNSUPPORTED_ZIP', 'ZIP64 output is not supported.');

  const compressed = deflateRawSync(data);

  if (compressed.length > UINT32_MAX) fail('UNSUPPORTED_ZIP', 'ZIP64 output is not supported.');

  const local = new Uint8Array(LOCAL_FIXED_SIZE + nameBytes.length + compressed.length);
  const central = new Uint8Array(CENTRAL_FIXED_SIZE + nameBytes.length);
  const localView = new DataView(local.buffer, local.byteOffset, local.byteLength);
  const centralView = new DataView(central.buffer, central.byteOffset, central.byteLength);
  const checksum = crc32(data);

  localView.setUint32(0, LOCAL_SIGNATURE, true);
  localView.setUint16(4, 20, true);
  localView.setUint16(6, UTF8_FLAG, true);
  localView.setUint16(8, 8, true);
  localView.setUint16(12, 0x21, true);
  localView.setUint32(14, checksum, true);
  localView.setUint32(18, compressed.length, true);
  localView.setUint32(22, data.length, true);
  localView.setUint16(26, nameBytes.length, true);
  local.set(nameBytes, LOCAL_FIXED_SIZE);
  local.set(compressed, LOCAL_FIXED_SIZE + nameBytes.length);

  centralView.setUint32(0, CENTRAL_SIGNATURE, true);
  centralView.setUint16(4, 20, true);
  centralView.setUint16(6, 20, true);
  centralView.setUint16(8, UTF8_FLAG, true);
  centralView.setUint16(10, 8, true);
  centralView.setUint16(14, 0x21, true);
  centralView.setUint32(16, checksum, true);
  centralView.setUint32(20, compressed.length, true);
  centralView.setUint32(24, data.length, true);
  centralView.setUint16(28, nameBytes.length, true);
  central.set(nameBytes, CENTRAL_FIXED_SIZE);

  return { local, central };
}

function outputEntry(record: ZipRecord, changes: ReadonlyMap<string, Uint8Array | null>): OutputEntry | undefined {
  if (!changes.has(record.entry.name)) {
    return {
      local: record.localRecord,
      central: new Uint8Array(record.centralRecord),
    };
  }

  const data = changes.get(record.entry.name);

  return data === null || data === undefined ? undefined : makeReplacement(record, data);
}

function checkOutputLimits(entries: readonly OutputEntry[], centralSize: number, centralOffset: number): void {
  if (entries.length >= UINT16_MAX || centralSize > UINT32_MAX || centralOffset > UINT32_MAX) {
    fail('UNSUPPORTED_ZIP', 'ZIP64 output is not supported.');
  }

  for (const entry of entries) {
    if (entry.local.length > UINT32_MAX) fail('UNSUPPORTED_ZIP', 'ZIP64 output is not supported.');
  }
}

export function writeZip(source: ZipArchive, changes: ReadonlyMap<string, Uint8Array | null>): Uint8Array {
  const state = archiveStates.get(source);

  if (state === undefined) fail('CORRUPT_ZIP', 'ZIP archive state is unavailable.');

  const entries: OutputEntry[] = [];
  const existingNames = new Set<string>();

  for (const record of state.records) {
    existingNames.add(record.entry.name);
    const next = outputEntry(record, changes);

    if (next !== undefined) entries.push(next);
  }

  for (const [name, data] of changes) {
    if (data === null || existingNames.has(name)) continue;
    entries.push(makeAddition(name, data));
  }

  let centralSize = 0;
  let localSize = 0;

  for (const entry of entries) {
    centralSize += entry.central.length;
    localSize += entry.local.length;
  }

  checkOutputLimits(entries, centralSize, localSize);
  const totalSize = localSize + centralSize + EOCD_MIN_SIZE + state.comment.length;

  if (totalSize > 0xffffffff + EOCD_MIN_SIZE + EOCD_MAX_COMMENT) fail('UNSUPPORTED_ZIP', 'ZIP64 output is not supported.');

  const output = new Uint8Array(totalSize);
  let localOffset = 0;
  let centralOffset = localSize;

  for (const entry of entries) {
    output.set(entry.local, localOffset);
    new DataView(entry.central.buffer, entry.central.byteOffset, entry.central.byteLength).setUint32(42, localOffset, true);
    output.set(entry.central, centralOffset);
    localOffset += entry.local.length;
    centralOffset += entry.central.length;
  }

  const eocd = new Uint8Array(state.eocd);
  const count = entries.length;
  const eocdView = new DataView(eocd.buffer, eocd.byteOffset, eocd.byteLength);
  eocdView.setUint16(8, count, true);
  eocdView.setUint16(10, count, true);
  eocdView.setUint32(12, centralSize, true);
  eocdView.setUint32(16, localSize, true);
  output.set(eocd, centralOffset);
  output.set(state.comment, centralOffset + EOCD_MIN_SIZE);

  return output;
}
