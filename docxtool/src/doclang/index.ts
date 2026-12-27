/**
 * Adapter from docxtool (Bun/TypeScript) to the neodoc word-engine and DocLang
 * projection (root JS, Node runtime). The seam is a process boundary on
 * purpose (design doc Decision 2): the engine is the only mutation path, and
 * its refusal/verify verdicts are consumed verbatim as JSON.
 *
 * Resolved against the repository root: the neodoc CLI is `bin/neodoc.js`; the
 * projection runs through a short `node -e` script because a Bun process
 * cannot import the JS engine in-process (the dynamic import below names that
 * runtime boundary — it is generated shell text fed to node, not a module of
 * this program).
 */

import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { decodeText, runProcess } from '../sources/process.ts';

// docxtool/src/doclang/index.ts → the repo root is three levels up
// (docxtool/src/doclang/ → docxtool/ → repo root).
const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..', '..', '..');
const NEODOC_CLI = join(REPO_ROOT, 'bin', 'neodoc.js');

const PROJECTION_SCRIPT = (file: string) => [
  // `node -e` runs as CJS, where bare `import('C:/…')` resolves as a package
  // name; a file URL loads the ESM projection correctly.
  `import(${JSON.stringify(pathToFileURL(join(REPO_ROOT, 'src', 'doclang.js')).href)}).then(async (d) => {`,
  `  const fs = await import('node:fs');`,
  `  const { xml, revision, warnings } = await d.toDoclang(new Uint8Array(fs.readFileSync(${JSON.stringify(file)})));`,
  `  process.stdout.write(JSON.stringify({ xml, revision, warnings }));`,
  `});`,
].join('\n');

export interface ParagraphView {
  readonly n: number;
  readonly id: string;
  readonly text: string;
  readonly style: string | undefined;
  readonly heading: number | undefined;
  readonly cell: { readonly table: number; readonly row: number; readonly column: number } | undefined;
  readonly locked: readonly { readonly text: string; readonly why: string }[] | undefined;
}

export interface ReadView {
  readonly revision: string;
  readonly paragraphs: readonly ParagraphView[];
  readonly warnings: readonly string[];
}

export interface EditProblem {
  readonly code: string;
  readonly message: string;
}

export interface EditRequest {
  readonly revision: string;
  readonly author: string;
  /** One engine op object; shape is checked by `editWord`, passed through verbatim. */
  readonly edits: readonly object[];
  readonly mode?: 'tracked' | 'direct';
  readonly protect?: readonly string[];
}

export interface EditReport {
  readonly ok: boolean;
  readonly changes?: readonly { readonly before: string | null; readonly after: string | null }[];
  readonly warnings?: readonly string[];
  readonly problems?: readonly EditProblem[];
  readonly file?: string;
}

export interface VerifyReport {
  readonly ok: boolean;
  readonly mainPart: 'identical' | 'tracked changes only' | 'text changed' | 'structure changed';
  readonly changes: readonly { readonly before: string | null; readonly after: string | null }[];
  readonly lost: Readonly<Record<string, readonly string[]>>;
  readonly otherPartsChanged: readonly string[];
  readonly removedParts: readonly string[];
  readonly addedParts: readonly string[];
}

async function cli(args: readonly string[]): Promise<string> {
  const result = await runProcess(['node', NEODOC_CLI, ...args]);
  const text = decodeText(result.stdout);

  if (result.exitCode !== 0) throw new Error(`neodoc ${args[0]} failed (${result.exitCode}): ${result.stderr || text}`);

  return text;
}

/** `neodoc word read`: the paragraph view the engine itself addresses edits by. */
export async function wordRead(file: string): Promise<ReadView> {
  // SAFETY: the CLI prints exactly one JSON document; its shape is the engine's
  // own `outline()` contract (docs/WORD-EDITING.md), pinned by the eval suite.
  return JSON.parse(await cli(['word', 'read', file])) as ReadView;
}

/** `neodoc word verify`: what a tool changed or lost, as the engine reports it. */
export async function wordVerify(before: string, after: string): Promise<VerifyReport> {
  const result = await runProcess(['node', NEODOC_CLI, 'word', 'verify', before, after]);
  const text = decodeText(result.stdout);
  // SAFETY: `compareWord` returns this exact object shape; test/plugin.test.js
  // asserts every field the adapter surfaces.
  const report = JSON.parse(text) as VerifyReport;

  return { ...report, ok: report.ok && result.exitCode === 0 };
}

/**
 * `neodoc word edit`: applies a batch losslessly to a NEW file. Host-side
 * `protect` patterns are appended here, outside the caller's reach — matching
 * the CLI's own guarantee that the request cannot weaken them.
 */
export async function wordEdit(file: string, request: EditRequest, out: string, protect: readonly string[] = []): Promise<EditReport> {
  const merged: EditRequest = { ...request, protect: [...(request.protect ?? []), ...protect] };

  const child = Bun.spawn(['node', NEODOC_CLI, 'word', 'edit', file, '-', '-o', out], {
    stdout: 'pipe',
    stderr: 'pipe',
    stdin: 'pipe',
  });

  child.stdin.write(JSON.stringify(merged));
  child.stdin.end();

  const [stdout, stderr, code] = await Promise.all([
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
    child.exited,
  ]);

  // SAFETY: `editWord`'s CLI wrapper prints `{ok, changes|problems, warnings}`;
  // the shape is pinned by test/plugin.test.js and the adapter eval suite.
  const report = JSON.parse(stdout) as EditReport;

  return { ...report, ok: report.ok && code === 0 };
}

export interface Projection {
  readonly xml: string;
  readonly revision: string;
  readonly warnings: readonly string[];
}

/** DocLang projection of a .docx, computed in the Node runtime. */
export async function projectDoclang(file: string): Promise<Projection> {
  const result = await runProcess(['node', '-e', PROJECTION_SCRIPT(file)]);

  if (result.exitCode !== 0) throw new Error(`projection failed: ${result.stderr}`);

  // SAFETY: `toDoclang` returns exactly these three fields; test/doclang.test.js
  // pins the shape on every corpus file.
  return JSON.parse(decodeText(result.stdout)) as Projection;
}
