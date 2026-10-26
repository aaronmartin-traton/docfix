import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { DocxError } from '../errors.ts';
import { parseLfsPointer } from '../pkg/lfs.ts'
import { loadGitSource } from './git.ts';
import { loadMergeRequestDocs } from './gitlab.ts';
import { parseSourceSpec } from './spec.ts';

import type { LoadedSource } from './types.ts';

export type { LoadedSource, MrDocPair, SourceOrigin } from './types.ts';

export { parseSourceSpec };

export type { ParsedSourceSpec } from './spec.ts';

function throwIfLfsPointer(bytes: Uint8Array, command: string): void {
  if (parseLfsPointer(bytes) !== undefined) {
    throw new DocxError('LFS_POINTER', `Source is an LFS pointer. Run ${command} and retry.`);
  }
}

async function loadFileSource(spec: string, path: string, cwd: string): Promise<LoadedSource> {
  const absolutePath = resolve(cwd, path);
  let bytes: Uint8Array;

  try {
    bytes = await readFile(absolutePath);
  } catch {
    throw new DocxError('SOURCE_NOT_FOUND', `File source not found: ${absolutePath}.`);
  }

  throwIfLfsPointer(bytes, `git lfs pull --include "${absolutePath}"`);

  return {
    spec,
    label: absolutePath,
    bytes,
    origin: { kind: 'file', path: absolutePath },
  };
}

export async function loadSource(spec: string, cwd: string): Promise<LoadedSource> {
  const parsed = parseSourceSpec(spec);

  if (parsed.kind === 'file') return loadFileSource(spec, parsed.path, cwd);

  const loaded = await loadGitSource(parsed.rev, parsed.path, cwd);
  const path = parsed.path.replaceAll('\\', '/');

  return {
    spec,
    label: `${parsed.rev}:${path}`,
    bytes: loaded.bytes,
    origin: {
      kind: 'git',
      repo: loaded.repo,
      rev: parsed.rev,
      path,
      commit: loaded.commit,
    },
  };
}

export { loadMergeRequestDocs };
