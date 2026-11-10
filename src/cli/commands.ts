import { randomUUID } from 'node:crypto';
import { readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocxError } from '../errors.ts';
import { diffModels, summarize } from '../diff/index.ts';
import type { DiffResult, DocSummary, GuardFinding } from '../diff/types.ts';
import { resolveAuthor, isoNow } from '../identity/index.ts';
import { loadModel } from '../model/index.ts';
import type { Block, DocModel, View } from '../model/types.ts';
import { applyOps } from '../patch/index.ts';
import { compilePlan, formatOps, parseOps } from '../plan/index.ts';
import type { Op } from '../plan/types.ts';
import { DocxPackage } from '../pkg/package.ts';
import { getProfile } from '../profiles/index.ts';
import type { Profile } from '../profiles/types.ts';
import { buildInspectResult, diffResultValue, formatDiffMarkdown, formatInspectJson, formatInspectMarkdown } from '../report/index.ts';
import type { JsonDiffResult } from '../report/index.ts';
import { comparePages, renderDocx } from '../render/index.ts';
import type { PageDiff } from '../render/index.ts';
import { loadMergeRequestDocs, loadSource } from '../sources/index.ts';
import type { MrDocPair } from '../sources/index.ts';
import { verifyPatch } from '../verify/index.ts';
import type { VerifyReport, VerifyViolation } from '../verify/index.ts';
import { wordApply, wordFields, wordPublish, wordSave, wordSnapshot, wordStatus } from '../word/index.ts';
import type { CliArgs } from './args.ts';

export const HELP = `docxtool — inspect, compare, and patch Word documents

Usage:
  docxtool diff <A> <B> [options]
  docxtool diff <A> <B> --format redline -o OUT [--word-check]
  docxtool diff --mr <ref> [--path P] [options]
  docxtool inspect <DOC> [options]
  docxtool plan <A> <B> [--hunks h3,h7|all] [-o OPS]
  docxtool patch <DOC> <OPS> -o OUT [--source B] [--direct] [--author NAME] [--dry-run] [--word-check]
  docxtool verify <IN> <OUT> [--ops OPS]
  docxtool word status <DOC>
  docxtool word save <DOC>
  docxtool word snapshot <DOC> -o OUT.docx [--strict]
  docxtool word publish <DOC> <PATCHED> [--ops OPS] [--if-open fail|close]
  docxtool word apply <DOC> <OPS> [--direct] [--author NAME] [--keep-open] [--word-check]
  docxtool word fields <DOC> [--dry-run]

Sources may be files or <rev>:<path> Git revisions.

Options:
  --profile generic|ae      Select a profile (default: auto-detect AE identity)
  --view accepted|original Compare the accepted or original document view
  --format md|json|redline  Output format (default: md)
  -o OUT                    Write operations, a patch, or a redline document
  --source B                Source document for copy operations
  --direct                  Apply untracked/direct changes (default: tracked)
  --ops OPS                 Operations file (verify, word publish)
  --if-open fail|close      Refuse (default) or save a dirty open document before word publish
  --keep-open               Leave the Word document open after word apply
  --strict                  Exit 1 when word snapshot misses relationship parts
  --author NAME             Override the resolved Word author
  --dry-run                 Verify and report without writing a patched file
  --word-check              Open the verified output in Microsoft Word
  --detail                  Do not truncate the Markdown report
  --max-lines N             Markdown line budget (default: 200)
  --render                  Render both documents and compare pages (diff only)
  --dpi N                   Render resolution (default: 72)
  --out DIR                 Render output directory (default: under the system temp directory)
  --strict-identity         Exit 4 when the identity guard reports an error
  --help                    Show this help
  --version                 Show the version

Examples:
  docxtool diff old.docx new.docx
  docxtool plan old.docx new.docx --hunks all -o changes.jsonl
  docxtool patch old.docx changes.jsonl -o patched.docx --word-check
  docxtool diff old.docx new.docx --format redline -o redline.docx
  docxtool verify old.docx patched.docx --ops changes.jsonl
  docxtool word status req/live.docx
  docxtool word save req/live.docx
  docxtool word snapshot req/live.docx -o live-buffer.docx --strict
  docxtool word publish req/live.docx patched.docx --ops changes.jsonl
  docxtool word apply req/live.docx changes.jsonl --word-check
  docxtool word fields req/live.docx --dry-run
`;

export const VERSION = '0.1.0';

interface LoadedModel {
  readonly model: DocModel;
  readonly label: string;
  readonly bytes: Uint8Array;
}

interface MrDocumentJson {
  readonly path: string;
  readonly oldPath: string;
  readonly status: MrDocPair['status'];
  readonly profile: string;
  readonly base: DocSummary | undefined;
  readonly head: DocSummary | undefined;
  readonly diff: JsonDiffResult | undefined;
  readonly pages: readonly PageDiff[] | undefined;
}

function modelFromBytes(bytes: Uint8Array): DocModel {
  return loadModel(DocxPackage.open(bytes));
}

async function loadModelSource(spec: string): Promise<LoadedModel> {
  const source = await loadSource(spec, process.cwd());

  return { model: modelFromBytes(source.bytes), label: source.label, bytes: source.bytes };
}

function containsAeId(blocks: readonly Block[], view: View): boolean {
  for (const block of blocks) {
    if (block.kind === 'p' && /\bAER\d+\b/i.test(block.text(view))) return true;

    if (block.kind !== 'tbl') continue;

    for (const row of block.rows) {
      if (/\bAER\d+\b/i.test(row.text(view))) return true;

      for (const cell of row.cells) if (containsAeId(cell.blocks, view)) return true;
    }
  }

  return false;
}

function hasAeIdentity(model: DocModel, view: View): boolean {
  const aeProfile = getProfile('ae');
  const identity = aeProfile.identity(model);

  if (identity.has('MX_NAME')) return true;

  for (const [key, value] of model.metadata.custom) {
    if (/MX_NAME|\bAER\d+\b/i.test(key) || /\bAER\d+\b/i.test(value)) return true;
  }

  for (const story of model.stories) if (containsAeId(story.blocks, view)) return true;

  return aeProfile.requirements(model, view).some((requirement) => /\bAER\d+\b/i.test(requirement.id));
}

function selectedProfile(choice: CliArgs['profile'], a: DocModel | undefined, view: View, b: DocModel | undefined): Profile {
  if (choice !== 'auto') return getProfile(choice);

  if (a !== undefined && hasAeIdentity(a, view)) return getProfile('ae');

  if (b !== undefined && hasAeIdentity(b, view)) return getProfile('ae');

  return getProfile('generic');
}

function firstGuardError(result: DiffResult): GuardFinding | undefined {
  for (const finding of result.guard) {
    if (finding.severity === 'error') return finding;
  }

  return undefined;
}

function writeGuardError(finding: GuardFinding, json: boolean): void {
  if (json) writeOutput(JSON.stringify({ error: { code: finding.code, message: finding.message } }, null, 2));

  process.stderr.write(`error[${finding.code}]: ${finding.message}\n`);
}

function writeOutput(text: string): void {
  process.stdout.write(`${text}\n`);
}

function documentSummary(summary: DocSummary): string {
  return `Blocks ${summary.blocks}; tables ${summary.tables}; requirements ${summary.requirements}; comments ${summary.comments} (${summary.openComments} open); revisions ${summary.revisions}; fields ${summary.fields}; sections ${summary.sections}; media ${summary.media}.`;
}

function addedDeletedMarkdown(pair: MrDocPair, summary: DocSummary, profile: Profile, view: View, pages: readonly PageDiff[] | undefined): string {
  const label = pair.head?.label ?? pair.base?.label ?? pair.path;
  const pageText = pages === undefined ? '' : `\n\n## Layout — pages\n${pages.map((page) => `- Pages ${page.leftPage ?? '—'} → ${page.rightPage ?? '—'} (**${page.status}**)`).join('\n')}`;

  return `## ${pair.status}: ${label}\nProfile: **${profile.name}** | View: **${view}**\n\n${documentSummary(summary)}${pageText}`;
}

interface MergeRequestJson {
  readonly mergeRequest: string;
  readonly view: View;
  readonly documents: readonly MrDocumentJson[];
}

function mrJsonValue(ref: string, view: View, documents: readonly MrDocumentJson[]): MergeRequestJson {
  return { mergeRequest: ref, view, documents };
}

async function runSingleDiff(args: CliArgs): Promise<number> {
  const sourceA = args.sources[0];
  const sourceB = args.sources[1];

  if (sourceA === undefined || sourceB === undefined) throw new DocxError('USAGE', 'Usage: docxtool diff <A> <B>.');

  const [loadedA, loadedB] = await Promise.all([
    loadModelSource(sourceA),
    loadModelSource(sourceB),
  ]);

  const profile = selectedProfile(args.profile, loadedA.model, args.view, loadedB.model);
  const result = diffModels(loadedA.model, loadedB.model, profile, args.view, loadedA.label, loadedB.label);
  let pages: readonly PageDiff[] | undefined;

  if (args.render) {
    const outDir = args.outDir ?? join(tmpdir(), `docxtool-render-${randomUUID()}`);
    const renderedA = await renderDocx(loadedA.bytes, loadedA.label, outDir, args.dpi, 300_000);
    const renderedB = await renderDocx(loadedB.bytes, loadedB.label, outDir, args.dpi, 300_000);
    pages = await comparePages(renderedA, renderedB, outDir);
  }

  const strictError = args.strictIdentity ? firstGuardError(result) : undefined;
  const jsonReport = JSON.stringify(pages === undefined ? diffResultValue(result) : { ...diffResultValue(result), pages }, null, 2);

  if (strictError !== undefined && args.format === 'json') {
    writeGuardError(strictError, true);
  } else if (args.format === 'json') {
    writeOutput(jsonReport);
  } else {
    writeOutput(formatDiffMarkdown(result, args.detail, args.maxLines, pages));

    if (strictError !== undefined) writeGuardError(strictError, false);
  }

  return strictError === undefined ? 0 : 4;
}

async function loadPairModel(pair: MrDocPair, side: 'base' | 'head'): Promise<LoadedModel | undefined> {
  const source = pair[side];

  if (source === undefined) return undefined;

  return { model: modelFromBytes(source.bytes), label: source.label, bytes: source.bytes };
}

function mergeRequestJson(ref: string, args: CliArgs, docs: readonly MrDocumentJson[]): string {
  return JSON.stringify(mrJsonValue(ref, args.view, docs), null, 2);
}

async function runMergeRequestDiff(args: CliArgs): Promise<number> {
  const ref = args.mergeRequest;

  if (ref === undefined) throw new DocxError('USAGE', 'Usage: docxtool diff --mr <ref>.');

  const pairs = await loadMergeRequestDocs(ref, process.cwd(), args.pathFilter);
  const jsonDocs: MrDocumentJson[] = [];
  const markdownDocs: string[] = [`# Merge request ${ref}`, `View: **${args.view}**`];
  const renderRoot = args.outDir ?? join(tmpdir(), `docxtool-render-${randomUUID()}`);
  let strictError: GuardFinding | undefined;

  for (const pair of pairs) {
    const [base, head] = await Promise.all([
      loadPairModel(pair, 'base'),
      loadPairModel(pair, 'head'),
    ]);

    const profile = selectedProfile(args.profile, base?.model ?? head?.model, args.view, head?.model);

    if (base !== undefined && head !== undefined) {
      const result = diffModels(base.model, head.model, profile, args.view, base.label, head.label);

      const guardError = args.strictIdentity ? firstGuardError(result) : undefined;

      if (strictError === undefined && guardError !== undefined) strictError = guardError;

      let pages: readonly PageDiff[] | undefined;

      if (args.render) {
        const outDir = join(renderRoot, `pair-${randomUUID()}`);
        const renderedBase = await renderDocx(base.bytes, base.label, outDir, args.dpi, 300_000);
        const renderedHead = await renderDocx(head.bytes, head.label, outDir, args.dpi, 300_000);
        pages = await comparePages(renderedBase, renderedHead, outDir);
      }

      jsonDocs.push({
        path: pair.path,
        oldPath: pair.oldPath,
        status: pair.status,
        profile: profile.name,
        base: result.a,
        head: result.b,
        diff: diffResultValue(result),
        pages,
      });
      markdownDocs.push(formatDiffMarkdown(result, args.detail, args.maxLines, pages));
      continue;
    }

    const document = base ?? head;

    if (document === undefined) continue;
    const summary = summarize(document.model, profile, args.view, document.label);
    const baseSummary = base === undefined ? undefined : summary;
    const headSummary = head === undefined ? undefined : summary;
    let pages: readonly PageDiff[] | undefined;

    if (args.render) {
      const outDir = join(renderRoot, `pair-${randomUUID()}`);
      const rendered = await renderDocx(document.bytes, document.label, outDir, args.dpi, 300_000);
      const pageDiffs: PageDiff[] = [];

      for (let index = 0; index < rendered.pages.length; index += 1) {
        const pageNumber = index + 1;
        pageDiffs.push({
          page: pageNumber,
          status: head === undefined ? 'removed' : 'added',
          ratio: 1,
          diffPng: undefined,
          leftPage: base === undefined ? undefined : pageNumber,
          rightPage: head === undefined ? undefined : pageNumber,
        });
      }

      pages = pageDiffs;
    }

    jsonDocs.push({
      path: pair.path,
      oldPath: pair.oldPath,
      status: pair.status,
      profile: profile.name,
      base: baseSummary,
      head: headSummary,
      diff: undefined,
      pages,
    });
    markdownDocs.push(addedDeletedMarkdown(pair, summary, profile, args.view, pages));
  }

  if (strictError !== undefined && args.format === 'json') {
    writeGuardError(strictError, true);
  } else if (args.format === 'json') {
    writeOutput(mergeRequestJson(ref, args, jsonDocs));
  } else {
    writeOutput(markdownDocs.join('\n\n'));

    if (strictError !== undefined) writeGuardError(strictError, false);
  }

  return strictError === undefined ? 0 : 4;
}

function printVerifyReport(report: VerifyReport): void {
  writeOutput(JSON.stringify(report, null, 2));
}

function finishVerification(report: VerifyReport): number {
  printVerifyReport(report);

  if (report.status === 'PASS') return 0;

  const first = report.violations[0];
  process.stderr.write(`error[VERIFY_FAILED]: ${first?.message ?? 'Patch verification failed.'}\n`);

  return 4;
}

function failedOutputModel(message: string): VerifyReport {
  return { status: 'FAIL', violations: [{ check: 'output-model', message }], warnings: [] };
}

async function readOperationFile(path: string): Promise<Op[]> {
  let text: string;

  try {
    text = await readFile(path, 'utf8');
  } catch {
    throw new DocxError('SOURCE_NOT_FOUND', `Operation file not found: ${path}.`);
  }

  return parseOps(text);
}

async function wordCheck(bytes: Uint8Array, label: string): Promise<VerifyViolation | undefined> {
  const outDir = join(tmpdir(), `docxtool-word-check-${randomUUID()}`);

  try {
    await renderDocx(bytes, label, outDir, 72, 300_000, true);
    writeOutput('Word check: PASS');

    return undefined;
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);

    return { check: 'word-check', message: `Microsoft Word could not open the output without repair: ${message}` };
  } finally {
    await rm(outDir, { recursive: true, force: true });
  }
}

async function executePatch(
  args: CliArgs,
  target: LoadedModel,
  ops: readonly Op[],
  source: DocModel | undefined,
  author: Awaited<ReturnType<typeof resolveAuthor>>,
): Promise<number> {
  writeOutput(`author: ${author.author} (${author.source})`);

  const result = applyOps(target.model, ops, {
    author: author.author,
    initials: author.initials,
    date: isoNow(),
    tracked: args.tracked,
  }, source);

  let output: DocModel;

  try {
    output = modelFromBytes(result.bytes);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);

    return finishVerification(failedOutputModel(`Patched output could not be loaded as a DOCX model: ${message}`));
  }

  let report = verifyPatch(target.model, output, result.applied, args.tracked, selectedProfile('auto', target.model, 'accepted', source), result.changedParts);


  if (report.status === 'PASS' && args.wordCheck) {
    const issue = await wordCheck(result.bytes, args.outputPath ?? 'docxtool-dry-run.docx');

    if (issue !== undefined) report = { ...report, status: 'FAIL', violations: [...report.violations, issue] };
  }

  if (report.status !== 'PASS') return finishVerification(report);

  printVerifyReport(report);

  if (!args.dryRun && args.outputPath !== undefined) await writeFile(args.outputPath, result.bytes);

  return 0;
}

export async function runPlan(args: CliArgs): Promise<number> {
  const specA = args.sources[0];
  const specB = args.sources[1];

  if (specA === undefined || specB === undefined) throw new DocxError('USAGE', 'Usage: docxtool plan <A> <B>.');

  const [loadedA, loadedB] = await Promise.all([loadModelSource(specA), loadModelSource(specB)]);
  const profile = selectedProfile(args.profile, loadedA.model, args.view, loadedB.model);
  const diff = diffModels(loadedA.model, loadedB.model, profile, args.view, loadedA.label, loadedB.label);
  const selection = args.hunks;
  const plan = compilePlan(diff, loadedA.model, loadedB.model, selection === undefined || selection === 'all' ? 'all' : selection.split(','));
  const text = formatOps(plan.ops);
  const output = text.length === 0 ? '' : `${text}\n`;

  if (args.outputPath === undefined) process.stdout.write(output);
  else await writeFile(args.outputPath, output, 'utf8');

  for (const item of plan.skipped) process.stderr.write(`skipped ${item.hunk}: ${item.reason}\n`);

  return 0;
}

export async function runPatch(args: CliArgs): Promise<number> {
  const targetSpec = args.sources[0];
  const opsPath = args.sources[1];

  if (targetSpec === undefined || opsPath === undefined) throw new DocxError('USAGE', 'Usage: docxtool patch <DOC> <OPS> -o OUT.');

  const target = await loadModelSource(targetSpec);
  const ops = await readOperationFile(opsPath);
  const source = args.source === undefined ? undefined : (await loadModelSource(args.source)).model;
  const author = await resolveAuthor(args.author);

  return executePatch(args, target, ops, source, author);
}

export async function runVerify(args: CliArgs): Promise<number> {
  const inputSpec = args.sources[0];
  const outputSpec = args.sources[1];

  if (inputSpec === undefined || outputSpec === undefined) throw new DocxError('USAGE', 'Usage: docxtool verify <IN> <OUT>.');

  const input = await loadModelSource(inputSpec);
  const outputSource = await loadSource(outputSpec, process.cwd());
  let output: DocModel;

  try {
    output = modelFromBytes(outputSource.bytes);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);

    return finishVerification(failedOutputModel(`Output could not be loaded as a DOCX model: ${message}`));
  }

  const ops = args.opsPath === undefined ? [] : await readOperationFile(args.opsPath);
  const author = await resolveAuthor(args.author);

  const expected = applyOps(input.model, ops, {
    author: author.author,
    initials: author.initials,
    date: isoNow(),
    tracked: true,
  }, output);

  const profile = selectedProfile('auto', input.model, 'accepted', output);
  const report = verifyPatch(input.model, output, expected.applied, true, profile, expected.changedParts);

  return finishVerification(report);
}

async function runRedline(args: CliArgs): Promise<number> {
  const specA = args.sources[0];
  const specB = args.sources[1];

  if (specA === undefined || specB === undefined || args.outputPath === undefined) {
    throw new DocxError('USAGE', 'Usage: docxtool diff <A> <B> --format redline -o OUT.');
  }

  const [loadedA, loadedB] = await Promise.all([loadModelSource(specA), loadModelSource(specB)]);
  const profile = selectedProfile(args.profile, loadedA.model, args.view, loadedB.model);
  const diff = diffModels(loadedA.model, loadedB.model, profile, args.view, loadedA.label, loadedB.label);
  const plan = compilePlan(diff, loadedA.model, loadedB.model, 'all');
  const author = await resolveAuthor(args.author);

  for (const item of plan.skipped) process.stderr.write(`skipped ${item.hunk}: ${item.reason}\n`);

  return executePatch(args, loadedA, plan.ops, loadedB.model, author);
}

export async function runDiff(args: CliArgs): Promise<number> {
  if (args.format === 'redline') return runRedline(args);

  return args.mergeRequest === undefined ? runSingleDiff(args) : runMergeRequestDiff(args);
}

export async function runInspect(args: CliArgs): Promise<number> {
  const spec = args.sources[0];

  if (spec === undefined) throw new DocxError('USAGE', 'Usage: docxtool inspect <DOC>.');

  const source = await loadModelSource(spec);
  const profile = selectedProfile(args.profile, source.model, args.view, undefined);
  const summary = summarize(source.model, profile, args.view, source.label);
  const result = buildInspectResult(source.model, profile, args.view, source.label, summary);

  if (args.format === 'json') writeOutput(formatInspectJson(result));
  else writeOutput(formatInspectMarkdown(result, args.detail, args.maxLines));

  return 0;
}

function publishFailureReport(message: string): VerifyReport {
  return { status: 'FAIL', violations: [{ check: 'patched-model', message }], warnings: [] };
}

async function loadWordPatched(spec: string): Promise<LoadedModel | VerifyReport> {
  try {
    return await loadModelSource(spec);
  } catch (error) {
    if (error instanceof DocxError && error.code !== 'CORRUPT_ZIP' && error.code !== 'XML_SYNTAX' && error.code !== 'NOT_ZIP') throw error;
    const message = error instanceof Error ? error.message : String(error);

    return publishFailureReport(`Patched file could not be loaded as a DOCX package: ${message}`);
  }
}

async function runWordPublish(args: CliArgs): Promise<number> {
  const docSpec = args.sources[0];
  const patchedSpec = args.sources[1];

  if (docSpec === undefined || patchedSpec === undefined) {
    throw new DocxError('USAGE', 'Usage: docxtool word publish <DOC> <PATCHED> [--ops OPS] [--if-open fail|close].');
  }

  const input = await loadModelSource(docSpec);
  const patched = await loadWordPatched(patchedSpec);

  if ('status' in patched) return finishVerification(patched);

  const profile = selectedProfile('auto', input.model, 'accepted', patched.model);
  const ops = args.opsPath === undefined ? undefined : await readOperationFile(args.opsPath);
  const author = await resolveAuthor(args.author);

  const outcome = await wordPublish({
    docPath: input.label,
    patchedPath: patched.label,
    inputBytes: input.bytes,
    patchedBytes: patched.bytes,
    ops,
    profile,
    ifOpen: args.ifOpen,
    context: { author: author.author, initials: author.initials, date: isoNow(), tracked: true },
  });

  if (!outcome.verified) return finishVerification(outcome.report);

  writeOutput(JSON.stringify({ plan: outcome.plan, published: outcome.published, verification: outcome.report }, null, 2));

  return 0;
}

async function runWordApply(args: CliArgs): Promise<number> {
  const docSpec = args.sources[0];
  const opsSpec = args.sources[1];

  if (docSpec === undefined || opsSpec === undefined) {
    throw new DocxError('USAGE', 'Usage: docxtool word apply <DOC> <OPS> [--direct] [--author NAME] [--keep-open] [--word-check].');
  }

  const target = await loadModelSource(docSpec);
  const ops = await readOperationFile(opsSpec);
  const profile = selectedProfile('auto', target.model, 'accepted', undefined);

  const outcome = await wordApply({
    path: target.label,
    model: target.model,
    ops,
    tracked: args.tracked,
    keepOpen: args.keepOpen,
    profile,
    author: args.author,
  });

  let report = outcome.report;

  if (report.status === 'PASS' && args.wordCheck) {
    const issue = await wordCheck(await readFile(target.label), target.label);

    if (issue !== undefined) report = { ...report, status: 'FAIL', violations: [...report.violations, issue] };
  }

  writeOutput(JSON.stringify({ applied: outcome.applied, verification: report }, null, 2));

  if (report.status !== 'PASS') {
    process.stderr.write(`error[VERIFY_FAILED]: ${report.violations[0]?.message ?? 'Post-apply verification failed; the document is already saved.'}\n`);

    return 4;
  }

  return 0;
}

export async function runWord(args: CliArgs): Promise<number> {
  const subcommand = args.wordCommand;
  const spec = args.sources[0];

  if (subcommand === undefined) throw new DocxError('USAGE', 'Usage: docxtool word status|save|snapshot|publish|apply|fields <DOC>.');

  if (subcommand === 'publish') return runWordPublish(args);

  if (subcommand === 'apply') return runWordApply(args);

  if (spec === undefined) throw new DocxError('USAGE', `Usage: docxtool word ${subcommand} <DOC>.`);

  if (subcommand === 'status') {
    writeOutput(JSON.stringify(await wordStatus(spec), null, 2));

    return 0;
  }

  if (subcommand === 'save') {
    writeOutput(JSON.stringify(await wordSave(spec), null, 2));

    return 0;
  }

  if (subcommand === 'fields') {
    writeOutput(JSON.stringify(await wordFields(spec, !args.dryRun), null, 2));

    return 0;
  }

  const outPath = args.outputPath;

  if (outPath === undefined) throw new DocxError('USAGE', 'Usage: docxtool word snapshot <DOC> -o OUT.docx.');
  const snapshot = await wordSnapshot(spec, outPath);

  writeOutput(JSON.stringify(snapshot, null, 2));

  if (snapshot.missingRelationshipParts.length === 0) return 0;
  const message = `Snapshot package is missing relationship parts: ${snapshot.missingRelationshipParts.join(', ')}.`;

  if (args.strict) throw new DocxError('WORD_FAILED', message);
  process.stderr.write(`warning[WORD_RELATIONSHIPS]: ${message}\n`);

  return 0;
}
