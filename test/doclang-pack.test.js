// Archive round trip: the original .docx embedded in a .dclx must come back
// byte-identical (spec Annex B: "its bytes unmodified"), and the projection
// inside must match a direct projection of the same source.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { packDoclang, unpackDoclang } from '../src/doclang-pack.js';

const fixture = (name) => new Uint8Array(readFileSync(fileURLToPath(new URL(`./fixtures/docx/${name}.docx`, import.meta.url))));

test('archive embeds the source .docx byte-identically and the projection matches', async () => {
  for (const name of ['SampleDoc', 'Numbering', 'Styles', 'IllustrativeCases']) {
    const bytes = fixture(name);
    const { archive, xml, revision } = await packDoclang(bytes, `${name}.docx`);
    const unpacked = await unpackDoclang(archive);
    assert.equal(Buffer.compare(Buffer.from(unpacked.source), Buffer.from(bytes)), 0, `${name}: source bytes round trip`);
    assert.equal(unpacked.xml, xml, `${name}: projection travels with the archive`);
    assert.equal(unpacked.name, `${name}.docx`);
    assert.match(unpacked.xml, /^<doclang version="0\.7">/);
    assert.match(revision, /^[0-9a-f]{64}$/);
  }
});

test('archive validates as a package the engine can still open', async () => {
  const bytes = fixture('SampleDoc');
  const { archive } = await packDoclang(bytes, 'SampleDoc.docx');
  const unpacked = await unpackDoclang(archive);
  const { openWord } = await import('../src/word-model.js');
  const doc = await openWord(unpacked.source);
  assert.ok(doc.paragraphs.length > 0, 'the embedded source is a real, openable .docx');
});

test('unpack refuses a non-archive file', async () => {
  await assert.rejects(() => unpackDoclang(new TextEncoder().encode('<doclang></doclang>')), /not a doclang archive|no zip directory/);
});

test('pack then unpack through a file survives a temp-dir round trip', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'neodoc-dclx-'));
  try {
    const file = join(dir, 'req.dclx');
    const bytes = fixture('SampleDoc');
    const { archive } = await packDoclang(bytes, 'SampleDoc.docx');
    await (await import('node:fs/promises')).writeFile(file, archive);
    const unpacked = await unpackDoclang(new Uint8Array(readFileSync(file)));
    assert.equal(Buffer.compare(Buffer.from(unpacked.source), Buffer.from(bytes)), 0);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
