import { createHash } from 'node:crypto';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { loadSource, parseSourceSpec } from '../../src/sources/index.ts';
import type { ParsedSourceSpec } from '../../src/sources/index.ts';

async function runGit(cwd: string, args: string[]): Promise<string> {
  const child = Bun.spawn(['git', '-C', cwd, ...args], { stdout: 'pipe', stderr: 'pipe' });

  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    child.exited,
  ]);

  if (exitCode !== 0) throw new Error(`git ${args.join(' ')} failed: ${stderr}`);

  return stdout.trim();
}

async function makeGitRepo(): Promise<string> {
  const repo = await mkdtemp(join(tmpdir(), 'docxtool-sources-'));
  await runGit(repo, ['init']);
  await runGit(repo, ['config', 'user.name', 'Docx Tests']);
  await runGit(repo, ['config', 'user.email', 'docx-tests@example.invalid']);

  return repo;
}

describe('source spec parsing', () => {
  const cases: [string, ParsedSourceSpec][] = [
    ['req/A.docx', { kind: 'file', path: 'req/A.docx' }],
    ['C:\\x.docx', { kind: 'file', path: 'C:\\x.docx' }],
    ['\\\\server\\share\\A.docx', { kind: 'file', path: '\\\\server\\share\\A.docx' }],
    ['origin/main:req/A.docx', { kind: 'git', rev: 'origin/main', path: 'req/A.docx' }],
    ['HEAD~1:req\\A.docx', { kind: 'git', rev: 'HEAD~1', path: 'req\\A.docx' }],
  ];

  test.each(cases)('parses %s', (spec, expected) => {
    expect(parseSourceSpec(spec)).toEqual(expected);
  });
});

describe('file and Git sources', () => {
  test('loads a file relative to cwd and preserves its bytes', async () => {
    const cwd = await mkdtemp(join(tmpdir(), 'docxtool-file-'));
    const path = join(cwd, 'A.docx');
    const content = new Uint8Array([0, 1, 128, 255]);

    try {
      await writeFile(path, content);
      const loaded = await loadSource('A.docx', cwd);
      expect(loaded.bytes).toEqual(content);
      expect(loaded.origin).toEqual({ kind: 'file', path });
      expect(loaded.spec).toBe('A.docx');
    } finally {
      await rm(cwd, { recursive: true, force: true });
    }
  });

  test('loads a committed path from two revisions and detects a committed LFS pointer', async () => {
    const repo = await makeGitRepo();

    try {
      await mkdir(join(repo, 'req'));
      const path = join(repo, 'req', 'A.docx');
      await writeFile(path, new Uint8Array([1, 2, 3]));
      await runGit(repo, ['add', 'req/A.docx']);
      await runGit(repo, ['commit', '-m', 'first']);
      const firstCommit = await runGit(repo, ['rev-parse', 'HEAD']);

      await writeFile(path, new Uint8Array([4, 5, 6]));
      await runGit(repo, ['add', 'req/A.docx']);
      await runGit(repo, ['commit', '-m', 'second']);
      const loaded = await loadSource('HEAD~1:req\\A.docx', repo);
      expect([...loaded.bytes]).toEqual([1, 2, 3]);
      expect(loaded.origin.kind).toBe('git');

      if (loaded.origin.kind === 'git') {
        expect(loaded.origin.commit).toBe(firstCommit);
        expect(loaded.origin.repo).toBe(repo);
        expect(loaded.origin.path).toBe('req/A.docx');
      }

      for (const missingSpec of ['missing-rev:req/A.docx', 'HEAD:req/missing.docx']) {
        let missingError: DocxError | undefined;

        try {
          await loadSource(missingSpec, repo);
        } catch (error) {
          if (error instanceof DocxError) missingError = error;
          else throw error;
        }

        expect(missingError?.code).toBe('SOURCE_NOT_FOUND');
      }

      const pointer = [
        'version https://git-lfs.github.com/spec/v1',
        `oid sha256:${'a'.repeat(64)}`,
        'size 123',
        '',
      ].join('\n');

      await writeFile(join(repo, 'req', 'pointer.docx'), pointer);
      await runGit(repo, ['add', 'req/pointer.docx']);
      await runGit(repo, ['commit', '-m', 'LFS pointer']);
      let pointerError: DocxError | undefined;

      try {
        await loadSource('HEAD:req/pointer.docx', repo);
      } catch (error) {
        if (error instanceof DocxError) pointerError = error;
        else throw error;
      }

      expect(pointerError?.code).toBe('LFS_POINTER');
      expect(pointerError?.message).toContain('git lfs pull --include "req/pointer.docx"');
    } finally {
      await rm(repo, { recursive: true, force: true });
    }
  });

  test('uses verified shared LFS objects and falls back for mismatched cache content', async () => {
    const repo = await makeGitRepo();

    try {
      const content = new TextEncoder().encode('verified cached object');
      const mismatchExpected = new TextEncoder().encode('verified cached content');
      const corruptedContent = new TextEncoder().encode('verified cached conteny');
      const contentOid = createHash('sha256').update(content).digest('hex');
      const mismatchOid = createHash('sha256').update(mismatchExpected).digest('hex');

      async function writeCachedObject(oid: string, bytes: Uint8Array): Promise<void> {
        const objectPath = join(repo, '.git', 'lfs', 'objects', oid.slice(0, 2), oid.slice(2, 4), oid);
        await mkdir(join(repo, '.git', 'lfs', 'objects', oid.slice(0, 2), oid.slice(2, 4)), { recursive: true });
        await writeFile(objectPath, bytes);
      }

      function pointerText(oid: string, size: number): string {
        return [
          'version https://git-lfs.github.com/spec/v1',
          `oid sha256:${oid}`,
          `size ${size}`,
          '',
        ].join('\n');
      }

      await mkdir(join(repo, 'req'));
      await writeCachedObject(contentOid, content);
      await writeCachedObject(mismatchOid, corruptedContent);
      await writeFile(join(repo, 'req', 'cached.docx'), pointerText(contentOid, content.length));
      await writeFile(join(repo, 'req', 'mismatch.docx'), pointerText(mismatchOid, mismatchExpected.length));
      await runGit(repo, ['add', 'req/cached.docx', 'req/mismatch.docx']);
      await runGit(repo, ['commit', '-m', 'LFS pointers']);

      const loaded = await loadSource('HEAD:req/cached.docx', join(repo, 'req'));
      expect(loaded.bytes).toEqual(content);

      const worktree = await mkdtemp(join(tmpdir(), 'docxtool-lfs-worktree-'));
      await rm(worktree, { recursive: true, force: true });
      await runGit(repo, ['worktree', 'add', '--detach', worktree, 'HEAD']);

      try {
        const worktreeSource = await loadSource('HEAD:req/cached.docx', join(worktree, 'req'));
        expect(worktreeSource.bytes).toEqual(content);
      } finally {
        await runGit(repo, ['worktree', 'remove', '--force', worktree]);
      }

      let mismatchError: DocxError | undefined;

      try {
        await loadSource('HEAD:req/mismatch.docx', repo);
      } catch (error) {
        if (error instanceof DocxError) mismatchError = error;
        else throw error;
      }

      expect(mismatchError?.code).toBe('LFS_POINTER');
      expect(mismatchError?.message).toContain('git lfs pull --include "req/mismatch.docx"');
    } finally {
      await rm(repo, { recursive: true, force: true });
    }
  });

  test('maps a missing file to SOURCE_NOT_FOUND', async () => {
    const cwd = await mkdtemp(join(tmpdir(), 'docxtool-missing-'));

    try {
      let errorCode: string | undefined;

      try {
        await loadSource('missing.docx', cwd);
      } catch (error) {
        if (error instanceof DocxError) errorCode = error.code;
        else throw error;
      }

      expect(errorCode).toBe('SOURCE_NOT_FOUND');
    } finally {
      await rm(cwd, { recursive: true, force: true });
    }
  });
});
