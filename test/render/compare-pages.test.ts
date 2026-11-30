import { afterAll, beforeAll, expect, test } from 'bun:test';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const MAKE_IMAGES = String.raw`
Add-Type -AssemblyName System.Drawing
foreach ($name in @('a', 'b', 'c', 'd')) {
    $bitmap = New-Object System.Drawing.Bitmap 8, 8
    if ($name -eq 'b' -or $name -eq 'd') { $bitmap.SetPixel(2, 2, [System.Drawing.Color]::Black) }
    $bitmap.Save((Join-Path $env:DOCX_TEST_DIR ($name + '.png')), [System.Drawing.Imaging.ImageFormat]::Png)
    $bitmap.Dispose()
}
`;

async function powershell(args: string[], directory: string): Promise<string> {
  const child = Bun.spawn(['powershell.exe', '-NoProfile', '-NonInteractive', ...args], {
    env: { ...process.env, DOCX_TEST_DIR: directory },
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).text(), new Response(child.stderr).text(), child.exited,
  ]);

  expect({ exitCode, stderr }).toEqual({ exitCode: 0, stderr: '' });

  return stdout;
}

let directory = '';

beforeAll(async () => {
  directory = await mkdtemp(join(tmpdir(), 'docxtool-compare-test-'));
});

afterAll(async () => {
  await rm(directory, { recursive: true, force: true });
});

test.skipIf(process.platform !== 'win32')('compares every page pair when several pages changed', async () => {
  await powershell(['-Command', MAKE_IMAGES], directory);

  const pairs = [
    { left: join(directory, 'a.png'), right: join(directory, 'b.png'), outPng: join(directory, 'one-diff.png') },
    { left: join(directory, 'c.png'), right: join(directory, 'd.png'), outPng: join(directory, 'two-diff.png') },
  ];

  await writeFile(join(directory, 'pairs.json'), JSON.stringify(pairs), 'utf8');

  const script = join(import.meta.dir, '../../src/render/ps/Compare-Pages.ps1');
  const output = await powershell(['-ExecutionPolicy', 'Bypass', '-File', script, '-PairsPath', join(directory, 'pairs.json')], directory);
  // SAFETY: Compare-Pages.ps1 emits one { changedPixels } object per pair, checked by the assertion below.
  const results = JSON.parse(output) as { changedPixels: number }[];

  expect(results.map((result) => result.changedPixels)).toEqual([1, 1]);
  expect((await readFile(join(directory, 'one-diff.png'))).length).toBeGreaterThan(0);
  expect((await readFile(join(directory, 'two-diff.png'))).length).toBeGreaterThan(0);
});
