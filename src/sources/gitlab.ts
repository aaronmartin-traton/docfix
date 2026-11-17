import { DocxError } from '../errors.ts';
import { parseLfsPointer } from '../pkg/lfs.ts'
import { decodeText, runProcess } from './process.ts';

import type { LoadedSource, MrDocPair } from './types.ts';

interface GitRemote {
  readonly host: string;
  readonly project: string;
}

interface MergeRequestChange {
  readonly old_path: string;
  readonly new_path: string;
  readonly new_file: boolean;
  readonly deleted_file: boolean;
  readonly renamed_file: boolean;
}

interface MergeRequestPayload {
  readonly changes: readonly MergeRequestChange[];
  readonly diff_refs: {
    readonly base_sha: string;
    readonly head_sha: string;
  };
}

interface MergeRequestIdentity {
  readonly project: string | undefined;
  readonly iid: string;
}

function normalizeProject(value: string): string {
  const project = value.replace(/^\/+|\/+$/g, '').replace(/\.git$/i, '');

  return project;
}

function parseRemoteUrl(value: string): GitRemote | undefined {
  let host: string;
  let projectPath: string;

  try {
    const url = new URL(value);

    if (url.protocol !== 'https:' && url.protocol !== 'http:' && url.protocol !== 'ssh:') {
      return undefined;
    }

    host = url.host;
    projectPath = url.pathname;
  } catch {
    const scpRemote = /^(?:[^@/]+@)?([^:/]+):(.+)$/.exec(value);
    const remoteHost = scpRemote?.[1];
    const remotePath = scpRemote?.[2];

    if (remoteHost === undefined || remotePath === undefined) return undefined;
    host = remoteHost;
    projectPath = remotePath;
  }

  const project = normalizeProject(projectPath);

  if (host.length === 0 || project.length === 0) return undefined;

  return { host, project };
}

async function originRemote(cwd: string): Promise<GitRemote | undefined> {
  const result = await runProcess(['git', '-C', cwd, 'remote', 'get-url', 'origin']);

  if (result.exitCode !== 0) return undefined;

  return parseRemoteUrl(decodeText(result.stdout).trim());
}

function splitRef(ref: string): MergeRequestIdentity | undefined {
  const separator = ref.lastIndexOf('!');

  if (separator < 0) return undefined;

  const iid = ref.slice(separator + 1);

  if (!/^\d+$/.test(iid)) return undefined;

  const project = separator === 0 ? undefined : normalizeProject(ref.slice(0, separator));

  return { project, iid };
}

function hostFromSetting(value: string | undefined): string | undefined {
  if (value === undefined || value.length === 0) return undefined;

  try {
    return new URL(value.includes('://') ? value : `https://${value}`).host || undefined;
  } catch {
    return value.replace(/^https?:\/\//, '').replace(/\/+$/g, '') || undefined;
  }
}

function isLoopbackHost(hostname: string): boolean {
  return ['localhost', '127.0.0.1', '[::1]'].includes(hostname.toLowerCase());
}

function isDocx(path: string): boolean {
  return path.toLowerCase().endsWith('.docx');
}

function matchesPath(path: string, filter: string | undefined): boolean {
  if (filter === undefined || filter.length === 0) return true;
  const normalized = filter.replaceAll('\\', '/');

  return path === normalized || path.startsWith(normalized.endsWith('/') ? normalized : `${normalized}/`);
}

function sourceError(status: number): DocxError {
  const tokenHint = status === 401 || status === 403
    ? ' Set GITLAB_ACCESS_TOKEN with access to this project.'
    : '';

  return new DocxError('SOURCE_FETCH', `GitLab source request failed with HTTP ${status}.${tokenHint}`);
}

function lfsError(path: string): DocxError {
  return new DocxError(
    'LFS_POINTER',
    `GitLab source ${path} is an LFS pointer. Fetch the Git LFS object and retry.`,
  );
}

export async function loadMergeRequestDocs(
  ref: string,
  cwd: string,
  pathFilter: string | undefined,
): Promise<readonly MrDocPair[]> {
  const identity = splitRef(ref);

  if (identity === undefined) {
    throw new DocxError('SOURCE_FETCH', `Invalid GitLab merge-request reference: ${ref}.`);
  }

  const mergeRequestIid = identity.iid;
  const remote = await originRemote(cwd);
  const project = identity.project ?? remote?.project;

  if (project === undefined || project.length === 0) {
    throw new DocxError('SOURCE_FETCH', 'Cannot determine the GitLab project from the reference or origin remote.');
  }

  const resolvedProject = project;
  const apiOverride = Bun.env.GITLAB_API_URL;
  const host = remote?.host ?? hostFromSetting(Bun.env.GITLAB_HOST) ?? hostFromSetting(apiOverride);

  if (host === undefined) {
    throw new DocxError('SOURCE_FETCH', 'Cannot determine the GitLab host; set GITLAB_HOST or GITLAB_API_URL.');
  }

  const resolvedHost = host;
  const apiBase = (apiOverride ?? `https://${host}/api/v4`).replace(/\/+$/g, '');
  let apiUrl: URL;

  try {
    apiUrl = new URL(apiBase);
  } catch {
    throw new DocxError('SOURCE_FETCH', 'Invalid GitLab API URL.');
  }

  if (apiUrl.username || apiUrl.password ||
      (apiUrl.protocol !== 'https:' && !(apiUrl.protocol === 'http:' && isLoopbackHost(apiUrl.hostname)))) {
    throw new DocxError('SOURCE_FETCH', 'GitLab API URL must use HTTPS without embedded credentials (HTTP is allowed only on loopback).');
  }

  if (!isLoopbackHost(apiUrl.hostname) && apiUrl.host.toLowerCase() !== resolvedHost.toLowerCase()) {
    throw new DocxError('SOURCE_FETCH', 'GitLab API host must match the configured project host.');
  }

  const apiProject = encodeURIComponent(resolvedProject);
  const changesUrl = `${apiBase}/projects/${apiProject}/merge_requests/${mergeRequestIid}/changes`;
  const headers = new Headers();
  const token = Bun.env.GITLAB_ACCESS_TOKEN;

  if (token !== undefined && token.length > 0) headers.set('PRIVATE-TOKEN', token);

  async function request(url: string): Promise<Response> {
    let response: Response;

    try {
      response = await fetch(url, { headers, redirect: 'error' });
    } catch {
      throw new DocxError('SOURCE_FETCH', 'Could not reach the GitLab source API.');
    }

    if (!response.ok) throw sourceError(response.status);

    return response;
  }

  const changeResponse = await request(changesUrl);
  let payload: MergeRequestPayload;

  try {
    payload = await changeResponse.json();
  } catch {
    throw new DocxError('SOURCE_FETCH', 'GitLab returned an invalid merge-request response.');
  }

  if (
    payload.diff_refs === undefined
    || payload.diff_refs.base_sha.length === 0
    || payload.diff_refs.head_sha.length === 0
    || !Array.isArray(payload.changes)
  ) {
    throw new DocxError('SOURCE_FETCH', 'GitLab returned an incomplete merge-request response.');
  }

  async function loadRaw(path: string, commit: string): Promise<LoadedSource> {
    const encodedPath = encodeURIComponent(path);
    const rawUrl = `${apiBase}/projects/${apiProject}/repository/files/${encodedPath}/raw?ref=${encodeURIComponent(commit)}&lfs=true`;
    const response = await request(rawUrl);
    const bytes = new Uint8Array(await response.arrayBuffer());

    if (parseLfsPointer(bytes) !== undefined) throw lfsError(path);

    return {
      spec: `${ref}:${path}`,
      label: `${resolvedProject}!${mergeRequestIid}:${path}`,
      bytes,
      origin: { kind: 'gitlab', host: resolvedHost, project: resolvedProject, ref, path },
    };
  }

  const result: MrDocPair[] = [];

  for (const change of payload.changes) {

    const status = change.new_file
      ? 'added'
      : change.deleted_file
        ? 'deleted'
        : change.renamed_file
          ? 'renamed'
          : 'modified';

    const path = status === 'deleted' ? change.old_path : change.new_path;

    if (!isDocx(path) && !isDocx(change.old_path)) continue;

    if (!matchesPath(path, pathFilter) && !matchesPath(change.old_path, pathFilter)) continue;

    let base: LoadedSource | undefined;
    let head: LoadedSource | undefined;

    if (status !== 'added') base = await loadRaw(change.old_path, payload.diff_refs.base_sha);

    if (status !== 'deleted') head = await loadRaw(change.new_path, payload.diff_refs.head_sha);

    result.push({ path, oldPath: change.old_path, status, base, head });
  }

  return result;
}
