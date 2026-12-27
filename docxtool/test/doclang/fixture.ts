/**
 * The synthetic requirements document from the neodoc corpus
 * (`test/fixtures/requirements-docx.js`), materialized by spawning node once
 * per call. docxtool runs under Bun and the generator is a root ESM module;
 * crossing the runtime boundary keeps the generator the single source of the
 * fixture instead of vendoring a second copy.
 */

import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { runProcess } from '../../src/sources/process.ts';

// test/doclang/fixture.ts → repo root is three levels up
// (docxtool/test/doclang/ → docxtool/test/ → docxtool/ → repo root).
const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..', '..', '..');

const LOADER = [
  `import(${JSON.stringify(pathToFileURL(join(REPO_ROOT, 'test', 'fixtures', 'requirements-docx.js')).href)}).then((m) => {`,
  `  process.stdout.write(Buffer.from(m.requirementsDocx()));`,
  `});`,
].join('\n');

export async function requirementsDocxBytes(): Promise<Uint8Array> {
  const result = await runProcess(['node', '-e', LOADER]);

  if (result.exitCode !== 0) throw new Error(`requirements fixture failed: ${result.stderr}`);

  return result.stdout;
}
