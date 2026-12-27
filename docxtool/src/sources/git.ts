import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { DocxError } from '../errors.ts';
import { parseLfsPointer } from '../pkg/lfs.ts';
import { decodeText, runProcess } from './process.ts';

export interface LoadedGitSource {
  readonly bytes: Uint8Array;
  readonly repo: string;
  readonly commit: string;
}

interface GitMetadata {
  readonly repo: string;
  readonly commonDir: string;
  readonly commit: string;
}

const MAX_LFS_POINTER_BYTES = 1024;
const CRLF_LFS_HEADER = 'version https://git-lfs.github.com/spec/v1\r\n';
const encoder = new TextEncoder();

function parseLoadedLfsPointer(bytes: Uint8Array) {
  const pointer = parseLfsPointer(bytes);

  if (pointer !== undefined) return pointer;

  if (bytes.length > MAX_LFS_POINTER_BYTES) return undefined;

  const text = new TextDecoder().decode(bytes);

  if (!text.startsWith(CRLF_LFS_HEADER)) return undefined;

  return parseLfsPointer(encoder.encode(text.replaceAll('\r\n', '\n')));
}

async function gitMetadata(cwd: string, rev: string): Promise<GitMetadata> {
  const result = await runProcess([
    'git', '-C', cwd, 'rev-parse', '--show-toplevel', '--git-common-dir', '--verify', `${rev}^{commit}`,
  ]);

  const lines = decodeText(result.stdout).trimEnd().split(/\r?\n/);
  const repo = lines[0];

  if (repo === undefined || repo.length === 0) {
    throw new DocxError('SOURCE_NOT_FOUND', `No Git repository contains ${cwd}.`);
  }

  if (result.exitCode !== 0 || lines[1] === undefined || lines[2] === undefined) {
    throw new DocxError('SOURCE_NOT_FOUND', `Git revision not found: ${rev}.`);
  }

  return { repo, commonDir: resolve(cwd, lines[1]), commit: lines[2] };
}

async function cachedLfsObject(commonDir: string, oid: string, size: number): Promise<Uint8Array | undefined> {
  const objectPath = resolve(commonDir, 'lfs', 'objects', oid.slice(0, 2), oid.slice(2, 4), oid);
  let bytes: Uint8Array;

  try {
    bytes = await readFile(objectPath);
  } catch {
    return undefined;
  }

  if (bytes.length !== size) return undefined;

  const digest = createHash('sha256').update(bytes).digest('hex');

  return digest === oid ? bytes : undefined;
}

function lfsPointerError(path: string): DocxError {
  return new DocxError(
    'LFS_POINTER',
    `Git source ${path} is an LFS pointer. Run git lfs pull --include "${path}" and retry.`,
  );
}

export async function loadGitSource(rev: string, path: string, cwd: string): Promise<LoadedGitSource> {
  const metadata = await gitMetadata(cwd, rev);
  const gitPath = path.replaceAll('\\', '/');

  const blob = await runProcess([
    'git', '-C', metadata.repo, 'cat-file', 'blob', `${rev}:${gitPath}`,
  ]);

  if (blob.exitCode !== 0) {
    throw new DocxError('SOURCE_NOT_FOUND', `Git source not found: ${rev}:${gitPath}.`);
  }

  const pointer = parseLoadedLfsPointer(blob.stdout);

  if (pointer === undefined) {
    return { bytes: blob.stdout, repo: resolve(metadata.repo), commit: metadata.commit };
  }

  const cached = await cachedLfsObject(metadata.commonDir, pointer.oid, pointer.size);

  if (cached !== undefined) {
    return { bytes: cached, repo: resolve(metadata.repo), commit: metadata.commit };
  }

  const filtered = await runProcess([
    'git', '-C', metadata.repo, 'cat-file', '--filters', `${rev}:${gitPath}`,
  ]);

  if (filtered.exitCode !== 0) throw lfsPointerError(gitPath);

  if (parseLoadedLfsPointer(filtered.stdout) !== undefined) throw lfsPointerError(gitPath);


  return { bytes: filtered.stdout, repo: resolve(metadata.repo), commit: metadata.commit };
}
