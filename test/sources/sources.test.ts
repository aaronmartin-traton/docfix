import { createHash } from 'node:crypto';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import { loadMergeRequestDocs, loadSource, parseSourceSpec } from '../../src/sources/index.ts';
import type { ParsedSourceSpec } from '../../src/sources/index.ts';

const decoder = new TextDecoder();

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

describe('GitLab merge-request sources', () => {
  let server: ReturnType<typeof Bun.serve> | undefined;
  let originalApiUrl: string | undefined;
  let originalToken: string | undefined;
  let unauthorized = false;
  let redirect = false;
  const seenTokens: string[] = [];
  const seenLfs = new Set<string>();

  const changes = [
    { old_path: 'req/A.docx', new_path: 'req/A.docx', new_file: false, deleted_file: false, renamed_file: false },
    { old_path: 'req/New.docx', new_path: 'req/New.docx', new_file: true, deleted_file: false, renamed_file: false },
    { old_path: 'req/Old.docx', new_path: 'req/Old.docx', new_file: false, deleted_file: true, renamed_file: false },
    { old_path: 'req/Before.docx', new_path: 'req/After.docx', new_file: false, deleted_file: false, renamed_file: true },
    { old_path: 'req/readme.txt', new_path: 'req/readme.txt', new_file: false, deleted_file: false, renamed_file: false },
  ];

  type MockContentPath =
    | 'req/A.docx'
    | 'req/New.docx'
    | 'req/Old.docx'
    | 'req/Before.docx'
    | 'req/After.docx';

  interface MockContentVersions {
    readonly base?: string;
    readonly head?: string;
  }

  const contents: Record<MockContentPath, MockContentVersions> = {
    'req/A.docx': { base: 'base A', head: 'head A' },
    'req/New.docx': { head: 'new file' },
    'req/Old.docx': { base: 'deleted file' },
    'req/Before.docx': { base: 'renamed from' },
    'req/After.docx': { head: 'renamed to' },
  };

  function isMockContentPath(path: string): path is MockContentPath {
    return path === 'req/A.docx'
      || path === 'req/New.docx'
      || path === 'req/Old.docx'
      || path === 'req/Before.docx'
      || path === 'req/After.docx';
  }

  beforeAll(() => {
    originalApiUrl = Bun.env.GITLAB_API_URL;
    originalToken = Bun.env.GITLAB_ACCESS_TOKEN;
    server = Bun.serve({
      port: 0,
      fetch(request) {
        seenTokens.push(request.headers.get('PRIVATE-TOKEN') ?? '');
        const url = new URL(request.url);
        const mergeRequest = /^\/api\/v4\/projects\/([^/]+)\/merge_requests\/7\/changes$/.exec(url.pathname);

        if (mergeRequest !== null) {
          if (redirect) return Response.redirect('https://example.invalid/token-receiver', 302);

          if (unauthorized) return new Response('unauthorized', { status: 401 });

          return Response.json({
            changes,
            diff_refs: { base_sha: 'base', head_sha: 'head' },
          });
        }

        const rawPath = /^\/api\/v4\/projects\/[^/]+\/repository\/files\/(.+)\/raw$/.exec(url.pathname);
        const encodedPath = rawPath?.[1];

        if (encodedPath === undefined) return new Response('not found', { status: 404 });
        const path = decodeURIComponent(encodedPath);
        seenLfs.add(url.searchParams.get('lfs') ?? '');
        const version = url.searchParams.get('ref');
        const content = isMockContentPath(path) ? contents[path] : undefined;
        const body = version === 'base' ? content?.base : version === 'head' ? content?.head : undefined;

        return body === undefined ? new Response('not found', { status: 404 }) : new Response(body);
      },
    });
    Bun.env.GITLAB_API_URL = `http://127.0.0.1:${server.port}/api/v4`;
    Bun.env.GITLAB_ACCESS_TOKEN = 'secret-not-for-errors';
  });

  afterAll(() => {
    server?.stop(true);

    if (originalApiUrl === undefined) delete Bun.env.GITLAB_API_URL;
    else Bun.env.GITLAB_API_URL = originalApiUrl;

    if (originalToken === undefined) delete Bun.env.GITLAB_ACCESS_TOKEN;
    else Bun.env.GITLAB_ACCESS_TOKEN = originalToken;
  });

  test('loads modified, added, deleted, and renamed docs while filtering non-docx and honors remote URL forms', async () => {
    const explicit = await loadMergeRequestDocs('group/project!7', tmpdir(), undefined);
    expect(explicit.map((pair) => pair.status)).toEqual(['modified', 'added', 'deleted', 'renamed']);
    expect(explicit.map((pair) => pair.path)).toEqual([
      'req/A.docx', 'req/New.docx', 'req/Old.docx', 'req/After.docx',
    ]);
    expect(decoder.decode(explicit[0]?.base?.bytes)).toBe('base A');
    expect(decoder.decode(explicit[0]?.head?.bytes)).toBe('head A');
    expect(explicit[1]?.base).toBeUndefined();
    expect(decoder.decode(explicit[1]?.head?.bytes)).toBe('new file');
    expect(decoder.decode(explicit[2]?.base?.bytes)).toBe('deleted file');
    expect(explicit[2]?.head).toBeUndefined();
    expect(decoder.decode(explicit[3]?.base?.bytes)).toBe('renamed from');
    expect(decoder.decode(explicit[3]?.head?.bytes)).toBe('renamed to');
    expect([...seenLfs]).toEqual(['true']);
    expect(seenTokens.every((token) => token === 'secret-not-for-errors')).toBe(true);

    const filtered = await loadMergeRequestDocs('group/project!7', tmpdir(), 'req/A.docx');
    expect(filtered.map((pair) => pair.path)).toEqual(['req/A.docx']);

    const repo = await makeGitRepo();

    try {
      const remotes: [string, string][] = [
        ['https://gitlab.example.test/group/project.git', 'gitlab.example.test'],
        ['git@gitlab.example.test:group/project.git', 'gitlab.example.test'],
        ['ssh://git@gitlab.example.test/group/project.git', 'gitlab.example.test'],
      ];

      for (let index = 0; index < remotes.length; index += 1) {
        const remote = remotes[index];

        if (remote === undefined) continue;

        if (index === 0) await runGit(repo, ['remote', 'add', 'origin', remote[0]]);
        else await runGit(repo, ['remote', 'set-url', 'origin', remote[0]]);
        const fromRemote = await loadMergeRequestDocs('!7', repo, undefined);
        const pair = fromRemote[0];
        expect(pair?.base?.origin).toMatchObject({
          kind: 'gitlab',
          host: remote[1],
          project: 'group/project',
        });
      }
    } finally {
      await rm(repo, { recursive: true, force: true });
    }
  });

  test('maps authorization failure to SOURCE_FETCH without exposing the token', async () => {
    unauthorized = true;
    let errorCode: string | undefined;
    let errorMessage = '';

    try {
      await loadMergeRequestDocs('group/project!7', tmpdir(), undefined);
    } catch (error) {
      if (error instanceof DocxError) {
        errorCode = error.code;
        errorMessage = error.message;
      } else throw error;
    } finally {
      unauthorized = false;
    }

    expect(errorCode).toBe('SOURCE_FETCH');
    expect(errorMessage).toContain('401');
    expect(errorMessage).toContain('GITLAB_ACCESS_TOKEN');
    expect(errorMessage).not.toContain('secret-not-for-errors');
  });

  test('rejects an API override on a different project host', async () => {
    const repo = await makeGitRepo();
    const saved = Bun.env.GITLAB_API_URL;

    try {
      await runGit(repo, ['remote', 'add', 'origin', 'https://gitlab.example.test/group/project.git']);
      Bun.env.GITLAB_API_URL = 'https://attacker.invalid/api/v4';
      await expect(loadMergeRequestDocs('!7', repo, undefined)).rejects.toThrow('must match the configured project host');
    } finally {
      if (saved === undefined) delete Bun.env.GITLAB_API_URL;
      else Bun.env.GITLAB_API_URL = saved;
      await rm(repo, { recursive: true, force: true });
    }
  });

  test('refuses redirects and remote plaintext GitLab APIs', async () => {
    redirect = true;

    try {
      await expect(loadMergeRequestDocs('group/project!7', tmpdir(), undefined)).rejects.toThrow('Could not reach the GitLab source API');
    } finally {
      redirect = false;
    }

    const saved = Bun.env.GITLAB_API_URL;
    Bun.env.GITLAB_API_URL = 'http://example.invalid/api/v4';

    try {
      await expect(loadMergeRequestDocs('group/project!7', tmpdir(), undefined)).rejects.toThrow('must use HTTPS');
    } finally {
      Bun.env.GITLAB_API_URL = saved;
    }
  });
});
