import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { buildDocx } from '../support/docx.ts';

const ROOT = resolve(import.meta.dir, '../..');
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
let directory = '';
let oldPath = '';
let newPath = '';
let opsPath = '';
let patchPath = '';
let redlinePath = '';
let scopeInputPath = '';
let scopeOutputPath = '';


function paragraph(text: string): string {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function document(...paragraphs: string[]): string {
  return `<w:document xmlns:w="${WORD_NS}"><w:body>${paragraphs.map(paragraph).join('')}</w:body></w:document>`;
}

async function writeFixture(path: string, ...paragraphs: string[]): Promise<void> {
  await writeFile(path, buildDocx(new Map([['word/document.xml', document(...paragraphs)]])));
}

async function runCli(...args: string[]): Promise<{ readonly code: number; readonly stdout: string; readonly stderr: string }> {
  const child = Bun.spawn(['bun', 'src/main.ts', ...args], {
    cwd: ROOT,
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const code = await child.exited;
  const stdout = await new Response(child.stdout).text();
  const stderr = await new Response(child.stderr).text();

  return { code, stdout, stderr };
}

beforeAll(async () => {
  directory = await mkdtemp(join(tmpdir(), 'docxtool-patch-cli-'));
  oldPath = join(directory, 'old.docx');
  newPath = join(directory, 'new.docx');
  opsPath = join(directory, 'changes.jsonl');
  patchPath = join(directory, 'patched.docx');
  redlinePath = join(directory, 'redline.docx');
  scopeInputPath = join(directory, 'scope-input.docx');
  scopeOutputPath = join(directory, 'scope-output.docx');
  await writeFixture(oldPath, 'The system is enabled.');
  await writeFixture(newPath, 'The system is not enabled.');
  await writeFixture(scopeInputPath, 'Anchor.', 'Outside.');
  await writeFixture(scopeOutputPath, 'Anchor.', 'Changed outside.');
});

afterAll(async () => {
  await rm(directory, { recursive: true, force: true });
});

describe('patch CLI', () => {
  test('plans, patches, verifies, and generates a redline', async () => {
    const plan = await runCli('plan', oldPath, newPath, '--hunks', 'all', '-o', opsPath);
    const opsText = await readFile(opsPath, 'utf8');
    const patch = await runCli('patch', oldPath, opsPath, '-o', patchPath, '--author', 'Jamie Test');
    const verification = await runCli('verify', oldPath, patchPath, '--ops', opsPath);
    const redline = await runCli('diff', oldPath, newPath, '--format', 'redline', '-o', redlinePath, '--author', 'Jamie Test');

    expect(plan.code).toBe(0);
    expect(opsText).toContain('"op":"replaceText"');
    expect(patch.code).toBe(0);
    expect(patch.stdout).toContain('author: Jamie Test (flag)');
    expect(patch.stdout).toContain('"status": "PASS"');
    expect(verification.code).toBe(0);
    expect(verification.stdout).toContain('"status": "PASS"');
    expect(redline.code).toBe(0);
    expect(redline.stdout).toContain('"status": "PASS"');
    expect((await readFile(redlinePath)).byteLength).toBeGreaterThan(0);
  });

  test('dry-run reports PASS without creating an output', async () => {
    const dryOutput = join(directory, 'dry-run.docx');
    const result = await runCli('patch', oldPath, opsPath, '-o', dryOutput, '--dry-run', '--author', 'Jamie Test');

    expect(result.code).toBe(0);
    expect(result.stdout).toContain('"status": "PASS"');
    await expect(readFile(dryOutput)).rejects.toThrow();
  });

  test('verify exits 4 with the outside-region hunk for a hand-crafted splice', async () => {
    const outsideOps = join(directory, 'outside.jsonl');
    await writeFile(outsideOps, `${JSON.stringify({ op: 'replaceText', loc: 'p0', text: 'Unchanged anchor.' })}\n`);

    const result = await runCli('verify', scopeInputPath, scopeOutputPath, '--ops', outsideOps);

    expect(result.code).toBe(4);
    expect(result.stdout).toContain('"status": "FAIL"');
    expect(result.stdout).toContain('planned-scope');
    expect(result.stdout).toContain('"hunk": "h1"');
    expect(result.stderr).toContain('error[VERIFY_FAILED]:');
  });

  test('publish rejects both omitted and incorrect in-scope edits without replacing the file', async () => {
    const live = join(directory, 'scope-input.docx');
    const candidate = join(directory, 'invalid-publish.docx');
    const operations = join(directory, 'publish-verify.jsonl');
    const original = await readFile(live);

    await writeFile(operations, `${JSON.stringify({ op: 'replaceText', loc: 'p0', text: 'Requested text.' })}\n`);

    for (const text of ['Anchor.', 'Different text.']) {
      await writeFixture(candidate, text, 'Outside.');
      const result = await runCli('word', 'publish', live, candidate, '--ops', operations, '--direct');

      expect(result.code).toBe(4);
      expect(result.stdout).toContain('"check": "planned-result"');
      expect(result.stderr).toContain('error[VERIFY_FAILED]');
      expect(await readFile(live)).toEqual(original);
    }
  }, 20_000);

  test.skipIf(process.platform !== 'win32')('publish replays copy operations against the supplied source before the Windows handoff', async () => {
    const live = join(directory, 'copy-live.docx');
    const candidate = join(directory, 'copy-candidate.docx');
    const operations = join(directory, 'copy-ops.jsonl');

    await writeFixture(live, 'Original anchor.');
    await writeFile(operations, `${JSON.stringify({ op: 'copyBlocks', from: 'p0', after: 'p0' })}\n`);
    const original = await readFile(live);

    const patch = await runCli('patch', live, operations, '--source', newPath, '--direct', '--author', 'Patch Author', '-o', candidate);

    expect(patch.code).toBe(0);

    const wrongSource = await runCli('word', 'publish', live, candidate, '--ops', operations, '--source', oldPath, '--direct');

    expect(wrongSource.code).toBe(4);
    expect(wrongSource.stdout).toContain('"check": "planned-result"');
    expect(await readFile(live)).toEqual(original);

    const publish = await runCli('word', 'publish', live, candidate, '--ops', operations, '--source', newPath, '--direct');

    expect(publish.code).toBe(0);
    expect(publish.stdout).toContain('"action": "replaced"');
    expect(await readFile(live)).toEqual(await readFile(candidate));
  }, 20_000);
});
