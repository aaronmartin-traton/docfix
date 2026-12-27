import { randomUUID } from 'node:crypto';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import compareScript from './ps/Compare-Pages.ps1' with { type: 'text' };
import renderScript from './ps/Render-Docx.ps1' with { type: 'text' };
import { DocxError } from '../errors.ts';
import { buildPowerShellCommand } from './command.ts';
import { parseRenderManifest } from './manifest.ts';
import { pairPagePaths } from './pages.ts';

export interface RenderResult {
  readonly pdf: string;
  readonly pages: readonly string[];
}

export interface PageDiff {
  readonly page: number;
  readonly leftPage: number | undefined;
  readonly rightPage: number | undefined;
  readonly status: 'same' | 'changed' | 'added' | 'removed';
  readonly ratio: number;
  readonly diffPng: string | undefined;
}

interface PixelComparison {
  readonly changedPixels: number;
  readonly ratio: number;
}

interface PixelComparisonJob {
  readonly left: string;
  readonly right: string;
  readonly outPng: string;
}

function errorMessage(error: Error | string): string {
  return error instanceof Error ? error.message : error;
}

function parsePixelComparisons(output: string, expectedCount: number): PixelComparison[] {
  const lines = output.split(/\r?\n/).filter((line) => line.trim().length > 0);

  if (lines.length !== 1) {
    throw new Error('Expected exactly one JSON line from the page comparison script.');
  }

  const parsed: PixelComparison[] = JSON.parse(lines[0] ?? '');

  if (!Array.isArray(parsed) || parsed.length !== expectedCount) {
    throw new Error('Page comparison script returned an invalid result list.');
  }

  for (const comparison of parsed) {
    if (
      !Number.isInteger(comparison.changedPixels) ||
      comparison.changedPixels < 0 ||
      !Number.isFinite(comparison.ratio) ||
      comparison.ratio < 0 ||
      comparison.ratio > 1
    ) {
      throw new Error('Page comparison script returned invalid statistics.');
    }
  }

  return parsed;
}

async function hashPages(pages: readonly string[]): Promise<string[]> {
  return Promise.all(pages.map(async (page) => {
    const bytes = await readFile(page);

    return new Bun.CryptoHasher('sha256').update(bytes).digest('hex');
  }));
}

/** Kills the WINWORD process a render/bridge run recorded, only when PID and start ticks match. */
export async function stopRecordedWordProcess(pidFile: string): Promise<void> {
  let record: string;

  try {
    record = await readFile(pidFile, 'utf8');
  } catch {
    return;
  }

  const match = /^(\d+)\s+(\d+)$/.exec(record.trim());
  const pid = match?.[1];
  const startTicks = match?.[2];

  if (pid === undefined || startTicks === undefined) {
    return;
  }

  const stopCommand = `$id=${pid}; $ticks=${startTicks}; $p=Get-Process -Id $id -ErrorAction SilentlyContinue; if ($p -and $p.ProcessName -eq 'WINWORD' -and $p.StartTime.ToUniversalTime().Ticks -eq $ticks) { Stop-Process -Id $id -Force }`;

  const process = Bun.spawn(['powershell.exe', '-NoProfile', '-Command', stopCommand], {
    stdout: 'ignore',
    stderr: 'ignore',
  });

  await process.exited;
}

async function runPowerShell(
  scriptPath: string,
  args: readonly string[],
  timeoutMs: number,
  wordPidDirectory: string | undefined,
): Promise<string> {
  const child = Bun.spawn(buildPowerShellCommand(scriptPath, args), {
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const stdoutPromise = new Response(child.stdout).text();
  const stderrPromise = new Response(child.stderr).text();

  if (wordPidDirectory !== undefined && child.pid === undefined) {
    child.kill();
    throw new DocxError('RENDER_FAILED', 'Could not record the PowerShell process ID for Word cleanup.');
  }

  const pidFile = child.pid === undefined || wordPidDirectory === undefined
    ? undefined
    : join(wordPidDirectory, `word-${child.pid}.pid`);

  let timer: ReturnType<typeof setTimeout> | undefined;

  const result = await Promise.race([
    child.exited.then((exitCode) => ({ timedOut: false, exitCode })),
    new Promise<{ timedOut: boolean; exitCode: number }>((resolveTimeout) => {
      timer = setTimeout(() => resolveTimeout({ timedOut: true, exitCode: -1 }), timeoutMs);
    }),
  ]);

  clearTimeout(timer);

  if (result.timedOut) {
    child.kill();
    await child.exited;
    const [, stderr] = await Promise.all([stdoutPromise, stderrPromise]);
    let cleanupFailure = '';

    if (pidFile !== undefined) {
      try {
        await stopRecordedWordProcess(pidFile);
      } catch (error) {
        cleanupFailure = ` Word cleanup also failed: ${errorMessage(error instanceof Error ? error : String(error))}`;
      }
    }

    const detail = stderr.trim();
    const diagnostics = detail.length > 0 ? ` PowerShell output: ${detail}` : '';
    throw new DocxError('RENDER_FAILED', `PowerShell render timed out after ${timeoutMs} ms.${diagnostics}${cleanupFailure}`);
  }

  const [stdout, stderr] = await Promise.all([stdoutPromise, stderrPromise]);

  if (result.exitCode !== 0) {
    const detail = stderr.trim();
    throw new DocxError('RENDER_FAILED', detail.length > 0 ? detail : `PowerShell exited with code ${result.exitCode}.`);
  }

  return stdout;
}

function renderStem(label: string): string {
  const leaf = basename(label);
  const withoutExtension = leaf.toLowerCase().endsWith('.docx') ? leaf.slice(0, -5) : leaf;

  let safe = '';

  for (const character of withoutExtension) {
    safe += character.charCodeAt(0) < 32 ? '_' : character;
  }

  safe = safe
    .replace(/[<>:"/\\|?*]/g, '_')
    .replace(/[. ]+$/g, '')
    .replace(/^\.+$/g, '');

  return safe.length > 0 ? safe : 'document';
}

export async function renderDocx(
  bytes: Uint8Array,
  label: string,
  outDir: string,
  dpi: number,
  timeoutMs: number,
  pdfOnly = false,
): Promise<RenderResult> {
  if (!Number.isInteger(dpi) || dpi < 1 || !Number.isInteger(timeoutMs) || timeoutMs < 1 || outDir.trim().length === 0) {
    throw new DocxError('USAGE', 'Render requires a positive integer DPI and timeout, and a non-empty output directory.');
  }

  let tempDirectory: string | undefined;

  try {
    tempDirectory = await mkdtemp(join(tmpdir(), 'docxtool-render-'));
    const resolvedOutDir = resolve(outDir);
    const stem = renderStem(label);
    const uniqueStem = `${stem}-${randomUUID()}`;
    const inputPath = join(tempDirectory, `${uniqueStem}.docx`);
    const scriptPath = join(tempDirectory, 'Render-Docx.ps1');
    await mkdir(resolvedOutDir, { recursive: true });
    await writeFile(inputPath, bytes);
    await writeFile(scriptPath, renderScript, 'utf8');

    const args = ['-InputPath', inputPath, '-OutDir', resolvedOutDir, '-Dpi', String(dpi)];

    if (pdfOnly) args.push('-PdfOnly');

    const output = await runPowerShell(scriptPath, args, timeoutMs, tempDirectory);

    const manifest = parseRenderManifest(output);

    return { pdf: manifest.pdf, pages: manifest.pages };
  } catch (error) {
    if (error instanceof DocxError) {
      throw error;
    }

    throw new DocxError('RENDER_FAILED', errorMessage(error instanceof Error ? error : String(error)));
  } finally {
    if (tempDirectory !== undefined) {
      await rm(tempDirectory, { recursive: true, force: true });
    }
  }
}

export async function comparePages(
  a: RenderResult,
  b: RenderResult,
  outDir: string,
): Promise<readonly PageDiff[]> {
  if (outDir.trim().length === 0) {
    throw new DocxError('USAGE', 'Page comparison requires a non-empty output directory.');
  }

  let tempDirectory: string | undefined;

  try {
    const leftHashPromise = hashPages(a.pages);
    const rightHashPromise = a.pages === b.pages ? leftHashPromise : hashPages(b.pages);

    const [leftHashes, rightHashes] = await Promise.all([leftHashPromise, rightHashPromise]);
    const pairs = pairPagePaths(a.pages, b.pages, leftHashes, rightHashes);
    const resolvedOutDir = resolve(outDir);
    const jobs: PixelComparisonJob[] = [];

    await mkdir(resolvedOutDir, { recursive: true });

    const staleDiffPaths = new Set<string>();

    for (const pair of pairs) {
      staleDiffPaths.add(join(resolvedOutDir, `page-${pair.page}-diff.png`));

      if (pair.status === 'paired') {
        jobs.push({
          left: pair.left,
          right: pair.right,
          outPng: join(resolvedOutDir, `page-${pair.page}-diff.png`),
        });
      }
    }

    await Promise.all([...staleDiffPaths].map((path) => rm(path, { force: true })));

    let pixelComparisons: PixelComparison[] = [];

    if (jobs.length > 0) {
      tempDirectory = await mkdtemp(join(tmpdir(), 'docxtool-compare-'));
      const scriptPath = join(tempDirectory, 'Compare-Pages.ps1');
      const pairsPath = join(tempDirectory, 'pairs.json');

      await writeFile(scriptPath, compareScript, 'utf8');
      await writeFile(pairsPath, JSON.stringify(jobs), 'utf8');

      const output = await runPowerShell(
        scriptPath,
        ['-PairsPath', pairsPath],
        600_000,
        undefined,
      );

      pixelComparisons = parsePixelComparisons(output, jobs.length);
    }

    const diffs: PageDiff[] = [];
    let comparisonIndex = 0;

    for (const pair of pairs) {
      if (pair.status === 'added' || pair.status === 'removed') {
        diffs.push({
          page: pair.page,
          leftPage: pair.leftPage,
          rightPage: pair.rightPage,
          status: pair.status,
          ratio: 1,
          diffPng: undefined,
        });
        continue;
      }

      if (pair.status === 'same') {
        diffs.push({
          page: pair.page,
          leftPage: pair.leftPage,
          rightPage: pair.rightPage,
          status: 'same',
          ratio: 0,
          diffPng: undefined,
        });
        continue;
      }

      const comparison = pixelComparisons[comparisonIndex];

      if (comparison === undefined) {
        throw new Error('Missing pixel comparison result.');
      }

      comparisonIndex += 1;
      const diffPng = join(resolvedOutDir, `page-${pair.page}-diff.png`);
      diffs.push({
        page: pair.page,
        leftPage: pair.leftPage,
        rightPage: pair.rightPage,
        status: comparison.changedPixels === 0 ? 'same' : 'changed',
        ratio: comparison.ratio,
        diffPng: comparison.changedPixels === 0 ? undefined : diffPng,
      });
    }

    return diffs;
  } catch (error) {
    if (error instanceof DocxError) {
      throw error;
    }

    throw new DocxError('RENDER_FAILED', errorMessage(error instanceof Error ? error : String(error)));
  } finally {
    if (tempDirectory !== undefined) {
      await rm(tempDirectory, { recursive: true, force: true });
    }
  }
}
