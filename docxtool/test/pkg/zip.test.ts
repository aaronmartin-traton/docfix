import { describe, expect, test } from 'bun:test';
import { deflateRawSync } from 'node:zlib';
import { DocxError } from '../../src/errors';
import { crc32, ZipArchive, writeZip } from '../../src/pkg/zip';

const encoder = new TextEncoder();
const LOCAL_SIGNATURE = 0x04034b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const EOCD_SIGNATURE = 0x06054b50;
const DESCRIPTOR_SIGNATURE = 0x08074b50;

interface FixtureEntry {
  readonly name: string;
  readonly data: Uint8Array;
  readonly method?: 0 | 8;
  readonly descriptor?: boolean;
  readonly flags?: number;
  readonly declaredUncompressedSize?: number;
}

interface BuiltArchive {
  readonly bytes: Uint8Array;
  readonly payloadOffsets: ReadonlyMap<string, number>;
}


function buildZip(entries: readonly FixtureEntry[], archiveComment = 'fixture archive'): BuiltArchive {
  const commentBytes = encoder.encode(archiveComment);
  const locals: Uint8Array[] = [];
  const centrals: Uint8Array[] = [];
  const payloadOffsets = new Map<string, number>();
  let localOffset = 0;

  for (const entry of entries) {
    const name = encoder.encode(entry.name);
    const data = entry.data;
    const uncompressedSize = entry.declaredUncompressedSize ?? data.length;
    const method = entry.method ?? 8;
    const descriptor = entry.descriptor ?? false;
    const flags = (entry.flags ?? 0) | 0x0800 | (descriptor ? 0x0008 : 0);
    const compressed = method === 8 ? deflateRawSync(data) : data;
    const checksum = crc32(data);
    const localExtra = Uint8Array.of(0xfe, 0xca, 2, 0, 0xa1, 0xb2);
    const centralExtra = Uint8Array.of(0xfd, 0xca, 1, 0, 0xc3);
    const entryComment = encoder.encode(`comment-${entry.name}`);
    const descriptorLength = descriptor ? 16 : 0;
    const local = new Uint8Array(30 + name.length + localExtra.length + compressed.length + descriptorLength);
    const central = new Uint8Array(46 + name.length + centralExtra.length + entryComment.length);
    const localView = new DataView(local.buffer, local.byteOffset, local.byteLength);
    const centralView = new DataView(central.buffer, central.byteOffset, central.byteLength);
    const localDataOffset = 30 + name.length + localExtra.length;

    localView.setUint32(0, LOCAL_SIGNATURE, true);
    localView.setUint16(4, 20, true);
    localView.setUint16(6, flags, true);
    localView.setUint16(8, method, true);
    localView.setUint16(10, 0x4a20, true);
    localView.setUint16(12, 0x5d6f, true);
    localView.setUint32(14, descriptor ? 0 : checksum, true);
    localView.setUint32(18, descriptor ? 0 : compressed.length, true);
    localView.setUint32(22, descriptor ? 0 : uncompressedSize, true);
    localView.setUint16(26, name.length, true);
    localView.setUint16(28, localExtra.length, true);
    local.set(name, 30);
    local.set(localExtra, 30 + name.length);
    local.set(compressed, localDataOffset);

    if (descriptor) {
      const descriptorOffset = localDataOffset + compressed.length;
      localView.setUint32(descriptorOffset, DESCRIPTOR_SIGNATURE, true);
      localView.setUint32(descriptorOffset + 4, checksum, true);
      localView.setUint32(descriptorOffset + 8, compressed.length, true);
      localView.setUint32(descriptorOffset + 12, data.length, true);
    }

    centralView.setUint32(0, CENTRAL_SIGNATURE, true);
    centralView.setUint16(4, 0x0314, true);
    centralView.setUint16(6, 20, true);
    centralView.setUint16(8, flags, true);
    centralView.setUint16(10, method, true);
    centralView.setUint16(12, 0x4a20, true);
    centralView.setUint16(14, 0x5d6f, true);
    centralView.setUint32(16, checksum, true);
    centralView.setUint32(20, compressed.length, true);
    centralView.setUint32(24, uncompressedSize, true);
    centralView.setUint16(28, name.length, true);
    centralView.setUint16(30, centralExtra.length, true);
    centralView.setUint16(32, entryComment.length, true);
    centralView.setUint16(36, 1, true);
    centralView.setUint32(38, 0x81a40000, true);
    centralView.setUint32(42, localOffset, true);
    central.set(name, 46);
    central.set(centralExtra, 46 + name.length);
    central.set(entryComment, 46 + name.length + centralExtra.length);

    payloadOffsets.set(entry.name, localOffset + localDataOffset);
    locals.push(local);
    centrals.push(central);
    localOffset += local.length;
  }

  const centralSize = centrals.reduce((size, central) => size + central.length, 0);
  const output = new Uint8Array(localOffset + centralSize + 22 + commentBytes.length);
  let cursor = 0;

  for (const local of locals) {
    output.set(local, cursor);
    cursor += local.length;
  }

  for (const central of centrals) {
    output.set(central, cursor);
    cursor += central.length;
  }

  const eocd = new DataView(output.buffer, output.byteOffset, output.byteLength);
  eocd.setUint32(cursor, EOCD_SIGNATURE, true);
  eocd.setUint16(cursor + 8, entries.length, true);
  eocd.setUint16(cursor + 10, entries.length, true);
  eocd.setUint32(cursor + 12, centralSize, true);
  eocd.setUint32(cursor + 16, localOffset, true);
  eocd.setUint16(cursor + 20, commentBytes.length, true);
  output.set(commentBytes, cursor + 22);

  return { bytes: output, payloadOffsets };
}

function requireEntry(archive: ZipArchive, name: string) {
  const entry = archive.get(name);

  if (entry === undefined) throw new Error(`Missing test entry: ${name}`);

  return entry;
}

function metadata(entry: ReturnType<typeof requireEntry>) {
  return {
    version: entry.header.version,
    versionMadeBy: entry.header.versionMadeBy,
    flags: entry.header.flags,
    dosTime: entry.header.dosTime,
    dosDate: entry.header.dosDate,
    extra: [...entry.header.extra],
    localExtra: [...entry.header.localExtra],
    comment: [...entry.header.comment],
    internalAttributes: entry.header.internalAttributes,
    externalAttributes: entry.header.externalAttributes,
  };
}

function expectDocxError(action: () => void, code: DocxError['code']): void {
  try {
    action();
  } catch (error) {
    if (!(error instanceof DocxError)) throw error;
    expect(error.code).toBe(code);

    return;
  }

  throw new Error(`Expected DocxError with code ${code}.`);
}

describe('ZIP package', () => {
  test('CRC32 uses the standard IEEE checksum', () => {
    expect(crc32(encoder.encode('123456789'))).toBe(0xcbf43926);
  });

  test('no-change write preserves entry raw bytes and header metadata', () => {
    const fixture = buildZip([
      { name: 'word/document.xml', data: encoder.encode('<doc>alpha</doc>') },
      { name: 'word/media/image.bin', data: Uint8Array.of(0, 1, 2, 3), method: 0 },
    ]);

    const original = ZipArchive.read(fixture.bytes);
    const roundTripped = ZipArchive.read(writeZip(original, new Map()));

    expect(roundTripped.entries.map((entry) => entry.name)).toEqual(original.entries.map((entry) => entry.name));

    for (const originalEntry of original.entries) {
      const roundTrippedEntry = requireEntry(roundTripped, originalEntry.name);
      expect(roundTrippedEntry.raw).toEqual(originalEntry.raw);
      expect(metadata(roundTrippedEntry)).toEqual(metadata(originalEntry));
      expect(roundTripped.data(originalEntry.name)).toEqual(original.data(originalEntry.name));
    }
  });

  test('replacement deflates fresh data and retains other entries byte-for-byte', () => {
    const fixture = buildZip([
      { name: 'word/document.xml', data: encoder.encode('<doc>before</doc>') },
      { name: 'word/styles.xml', data: encoder.encode('<styles/>'), method: 0 },
    ]);

    const original = ZipArchive.read(fixture.bytes);
    const replaced = requireEntry(original, 'word/document.xml');
    const untouched = requireEntry(original, 'word/styles.xml');
    const updatedData = encoder.encode('<doc>after replacement</doc>');
    const output = writeZip(original, new Map([['word/document.xml', updatedData]]));
    const updated = ZipArchive.read(output);
    const updatedEntry = requireEntry(updated, 'word/document.xml');
    const untouchedAfter = requireEntry(updated, 'word/styles.xml');

    expect(updated.data('word/document.xml')).toEqual(updatedData);
    expect(updatedEntry.crc32).toBe(crc32(updatedData));
    expect(metadata(updatedEntry)).toEqual(metadata(replaced));
    expect(untouchedAfter.raw).toEqual(untouched.raw);
    expect(metadata(untouchedAfter)).toEqual(metadata(untouched));
  });

  test('data descriptors are read and replaced without descriptor flags', () => {
    const fixture = buildZip([{ name: 'word/document.xml', data: encoder.encode('<doc>descriptor</doc>'), descriptor: true }]);
    const archive = ZipArchive.read(fixture.bytes);
    const entry = requireEntry(archive, 'word/document.xml');

    expect(entry.header.flags & 0x0008).toBe(0x0008);
    expect(archive.data(entry.name)).toEqual(encoder.encode('<doc>descriptor</doc>'));

    const output = ZipArchive.read(writeZip(archive, new Map([[entry.name, encoder.encode('<doc>new</doc>')]])));
    expect(requireEntry(output, entry.name).header.flags & 0x0008).toBe(0);
    expect(output.data(entry.name)).toEqual(encoder.encode('<doc>new</doc>'));
  });

  test('removals preserve surviving order and additions append', () => {
    const archive = ZipArchive.read(buildZip([
      { name: 'first', data: encoder.encode('1') },
      { name: 'removed', data: encoder.encode('2') },
      { name: 'last', data: encoder.encode('3') },
    ]).bytes);

    const output = ZipArchive.read(writeZip(archive, new Map([
      ['removed', null],
      ['new/item', encoder.encode('4')],
    ])));

    expect(output.entries.map((entry) => entry.name)).toEqual(['first', 'last', 'new/item']);
    expect(output.data('new/item')).toEqual(encoder.encode('4'));
  });

  test('corrupt payload CRC raises CORRUPT_ZIP', () => {
    const fixture = buildZip([{ name: 'stored.bin', data: Uint8Array.of(10, 20, 30), method: 0 }]);
    const payloadOffset = fixture.payloadOffsets.get('stored.bin');

    if (payloadOffset === undefined) throw new Error('Missing fixture payload offset.');
    fixture.bytes[payloadOffset] = 11;
    const archive = ZipArchive.read(fixture.bytes);

    expectDocxError(() => archive.data('stored.bin'), 'CORRUPT_ZIP');
  });

  test('rejects duplicate ZIP entry names case-insensitively', () => {
    const archive = buildZip([
      { name: 'word/document.xml', data: encoder.encode('first') },
      { name: 'WORD/DOCUMENT.XML', data: encoder.encode('second') },
    ]);

    expectDocxError(() => ZipArchive.read(archive.bytes), 'CORRUPT_ZIP');
  });

  test('rejects entries above the uncompressed size limit before inflating', () => {
    const archive = buildZip([{
      name: 'bomb.bin',
      data: encoder.encode('small payload'),
      declaredUncompressedSize: 128 * 1024 * 1024 + 1,
    }]);

    expectDocxError(() => ZipArchive.read(archive.bytes), 'UNSUPPORTED_ZIP');
  });

  test('rejects aggregate ZIP expansion above the archive limit before inflating', () => {
    const declaredUncompressedSize = 110 * 1024 * 1024;

    const entries = Array.from({ length: 5 }, (_, index) => ({
      name: `part-${index}.xml`,
      data: encoder.encode('small payload'),
      declaredUncompressedSize,
    }));

    expectDocxError(() => ZipArchive.read(buildZip(entries).bytes), 'UNSUPPORTED_ZIP');
  });

  test('LFS pointers and non-ZIP garbage are distinguished', () => {
    const pointer = encoder.encode(`version https://git-lfs.github.com/spec/v1\noid sha256:${'a'.repeat(64)}\nsize 12\n`);
    const lfs = () => ZipArchive.read(pointer);
    const garbage = () => ZipArchive.read(encoder.encode('not a zip'));

    expectDocxError(lfs, 'LFS_POINTER');
    expectDocxError(garbage, 'NOT_ZIP');
  });

  test('empty archives and archive comments round-trip', () => {
    const archive = ZipArchive.read(buildZip([], 'an archive comment').bytes);
    const output = ZipArchive.read(writeZip(archive, new Map()));

    expect(output.entries).toHaveLength(0);
    const comment = encoder.encode('an archive comment');
    expect(writeZip(archive, new Map()).slice(-comment.length)).toEqual(comment);
    expectDocxError(() => output.data('absent'), 'CORRUPT_ZIP');
  });

  test('encrypted and multi-disk archives are rejected as unsupported', () => {
    const encryptedFixture = buildZip([{ name: 'secret', data: encoder.encode('secret'), flags: 1 }]);
    const encrypted = () => ZipArchive.read(encryptedFixture.bytes);
    expectDocxError(encrypted, 'UNSUPPORTED_ZIP');

    const multiDisk = buildZip([{ name: 'one', data: encoder.encode('one') }]).bytes;
    const view = new DataView(multiDisk.buffer, multiDisk.byteOffset, multiDisk.byteLength);
    const eocdOffset = multiDisk.length - 22 - encoder.encode('fixture archive').length;
    view.setUint16(eocdOffset + 4, 1, true);
    expectDocxError(() => ZipArchive.read(multiDisk), 'UNSUPPORTED_ZIP');
  });

  test('writing never mutates input Buffer bytes across replacements, removals, and additions', () => {
    for (let trial = 1; trial <= 8; trial += 1) {
      const count = (trial % 4) + 1;

      const entries = Array.from({ length: count }, (_, index): FixtureEntry => ({
        name: `part-${index}.bin`,
        data: encoder.encode(`before-${trial}-${index}`),
        method: index % 2 === 0 ? 0 : 8,
        descriptor: index === 0 && trial % 2 === 0,
      }));

      const input = Buffer.from(buildZip(entries).bytes);
      const before = Buffer.from(input);
      const archive = ZipArchive.read(input);

      const changes = new Map<string, Uint8Array | null>([
        ['part-0.bin', encoder.encode(`after-${trial}`)],
        [`added-${trial}.bin`, encoder.encode(`new-${trial}`)],
      ]);

      if (count > 1) changes.set(`part-${count - 1}.bin`, null);

      const output = ZipArchive.read(writeZip(archive, changes));

      expect(Buffer.compare(input, before)).toBe(0);
      expect(output.data('part-0.bin')).toEqual(encoder.encode(`after-${trial}`));
      expect(output.data(`added-${trial}.bin`)).toEqual(encoder.encode(`new-${trial}`));

      for (let index = 1; index < count - 1; index += 1) {
        expect(output.data(`part-${index}.bin`)).toEqual(encoder.encode(`before-${trial}-${index}`));
      }

      if (count > 1) expect(output.get(`part-${count - 1}.bin`)).toBeUndefined();
    }
  });
});
