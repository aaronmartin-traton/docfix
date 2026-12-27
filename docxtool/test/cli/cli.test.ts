import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { buildDocx } from '../support/docx.ts';

const ROOT = resolve(import.meta.dir, '../..');
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CUSTOM_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const VALUE_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
let directory = '';
let oldPath = '';
let newPath = '';
let identityAPath = '';
let identityBPath = '';
let requirementPath = '';
let ambiguousRequirementPath = '';

function paragraph(text: string): string {
  return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
}

function documentXml(text: string): string {
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${paragraph('Left')}</w:tc><w:tc>${paragraph('Right')}</w:tc></w:tr></w:tbl>`;

  return `<w:document xmlns:w="${WORD_NS}"><w:body>${paragraph(text)}${table}<w:sectPr/></w:body></w:document>`;
}

function customProperties(name: string): string {
  return `<Properties xmlns="${CUSTOM_NS}" xmlns:vt="${VALUE_NS}"><property pid="2" name="MX_NAME"><vt:lpwstr>${name}</vt:lpwstr></property></Properties>`;
}

function packageRelationships(): string {
  return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>';
}

async function writeFixture(path: string, text: string, identity: string | undefined): Promise<void> {
  const parts = new Map<string, string>([['word/document.xml', documentXml(text)]]);

  if (identity !== undefined) {
    parts.set('_rels/.rels', packageRelationships());
    parts.set('docProps/custom.xml', customProperties(identity));
  }

  await writeFile(path, buildDocx(parts));
}

async function writeRequirementFixture(path: string, definitions: readonly string[]): Promise<void> {
  const prose = paragraph('AER123_1 This paragraph explains the requirement.');
  const rows = definitions.map((definition) => `<w:tr><w:tc>${paragraph(definition)}</w:tc></w:tr>`).join('');
  const table = `<w:tbl>${rows}</w:tbl>`;
  const xml = `<w:document xmlns:w="${WORD_NS}"><w:body>${prose}${table}<w:sectPr/></w:body></w:document>`;

  await writeFile(path, buildDocx(new Map([['word/document.xml', xml]])));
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
  directory = await mkdtemp(join(tmpdir(), 'docxtool-cli-test-'));
  oldPath = join(directory, 'old.docx');
  newPath = join(directory, 'new.docx');
  identityAPath = join(directory, 'identity-a.docx');
  identityBPath = join(directory, 'identity-b.docx');
  requirementPath = join(directory, 'requirement.docx');
  ambiguousRequirementPath = join(directory, 'ambiguous-requirement.docx');
  await writeFixture(oldPath, 'The first text.', undefined);
  await writeFixture(newPath, 'The changed text.', undefined);
  await writeFixture(identityAPath, 'Identity A.', 'AER576');
  await writeFixture(identityBPath, 'Identity B.', 'AER577');
  await writeRequirementFixture(requirementPath, ['AER123_1 Table definition.']);
  await writeRequirementFixture(ambiguousRequirementPath, ['AER123_1 First definition.', 'AER123_1 Second definition.']);
});

afterAll(async () => {
  await rm(directory, { recursive: true, force: true });
});

describe('docxtool CLI', () => {

  test('prints help and version', async () => {
    const help = await runCli('--help');
    const version = await runCli('--version');

    expect(help.code).toBe(0);
    expect(help.stdout).toContain('Usage:');
    expect(help.stdout).toContain('word save <DOC>');
    expect(version.code).toBe(0);
    expect(version.stdout.trim()).toBe('0.1.0');
  });

  test('reports Markdown structure and inline changed words', async () => {
    const result = await runCli('diff', oldPath, newPath);

    expect(result.code).toBe(0);
    expect(result.stdout).toContain('## Summary');
    expect(result.stdout).toContain('## Body and stories');
    expect(result.stdout).toContain('[-first-]');
    expect(result.stdout).toContain('{+changed+}');
    expect(result.stdout).toContain('Profile: **generic**');
  });

  test('serializes complete JSON diff shapes and inspect outlines', async () => {
    const diff = await runCli('diff', oldPath, newPath, '--format', 'json');
    const value = JSON.parse(diff.stdout);

    expect(diff.code).toBe(0);
    expect(value.profile).toBe('generic');
    expect(value.view).toBe('accepted');
    expect(value.identityA).toEqual({});
    expect(value.hunks.length).toBeGreaterThan(0);
    expect(value.hunks[0]?.id).toBe('h1');
    expect(value.guard).toEqual([]);

    const inspect = await runCli('inspect', oldPath);
    expect(inspect.code).toBe(0);
    expect(inspect.stdout).toContain('## Summary');
    expect(inspect.stdout).toContain('## Stories and tables');
    expect(inspect.stdout).toContain('## Requirements');
    expect(inspect.stdout).toContain('## Comments');
    expect(inspect.stdout).toContain('## Fields');
    expect(inspect.stdout).toContain('## Identity and metadata');

    expect(inspect.stdout).toContain('Table t0:');
    expect(inspect.stdout).toContain('unkeyed');

    const inspectJson = await runCli('inspect', oldPath, '--format', 'json');
    const outline = JSON.parse(inspectJson.stdout);
    expect(outline.stories[0]?.tables.length).toBeGreaterThan(0);
    expect(outline.metadata.custom).toEqual({});
  });

  test('reports requirement ambiguity in JSON and Markdown guard findings', async () => {
    const unchangedJson = await runCli('diff', requirementPath, requirementPath, '--profile', 'ae', '--format', 'json');
    const unchangedValue = JSON.parse(unchangedJson.stdout);
    const unchangedMarkdown = await runCli('diff', requirementPath, requirementPath, '--profile', 'ae');

    expect(unchangedJson.code).toBe(0);
    expect(unchangedValue.hunks.filter((hunk: { readonly kind: string }) => hunk.kind === 'requirement')).toEqual([]);
    expect(unchangedValue.guard).toEqual([]);
    expect(unchangedMarkdown.stdout).not.toContain('REQUIREMENT_MATCH_AMBIGUOUS');

    const ambiguousJson = await runCli('diff', ambiguousRequirementPath, ambiguousRequirementPath, '--profile', 'ae', '--format', 'json');
    const ambiguousValue = JSON.parse(ambiguousJson.stdout);
    const ambiguousMarkdown = await runCli('diff', ambiguousRequirementPath, ambiguousRequirementPath, '--profile', 'ae');
    const finding = ambiguousValue.guard.find((item: { readonly code: string }) => item.code === 'REQUIREMENT_MATCH_AMBIGUOUS');

    expect(ambiguousJson.code).toBe(0);
    expect(ambiguousValue.hunks.filter((hunk: { readonly kind: string }) => hunk.kind === 'requirement')).toEqual([]);
    expect(finding?.severity).toBe('warning');
    expect(ambiguousMarkdown.stdout).toContain('## Guard findings');
    expect(ambiguousMarkdown.stdout).toContain('REQUIREMENT_MATCH_AMBIGUOUS');
    expect(ambiguousMarkdown.stdout).toContain('## Requirements\n_No changes._');
  });

  test('truncates Markdown to the configured line budget', async () => {
    const result = await runCli('diff', oldPath, newPath, '--max-lines', '8');
    const lines = result.stdout.trimEnd().split('\n');

    expect(result.code).toBe(0);
    expect(lines.length).toBeLessThanOrEqual(8);
    expect(result.stdout).toContain('more hunks (use --detail or --format json)');
  });

  test('uses documented usage, missing-source, and strict-identity codes', async () => {
    const usage = await runCli('diff', oldPath);
    expect(usage.code).toBe(2);
    expect(usage.stderr).toContain('error[USAGE]:');

    const missing = await runCli('diff', join(directory, 'missing.docx'), newPath);
    expect(missing.code).toBe(3);
    expect(missing.stderr).toContain('error[SOURCE_NOT_FOUND]:');

    const strict = await runCli('diff', identityAPath, identityBPath, '--strict-identity');
    expect(strict.code).toBe(4);
    expect(strict.stderr).toContain('error[IDENTITY_MISMATCH]:');
    expect(strict.stdout).toContain('Profile: **ae**');

    const strictJson = await runCli('diff', identityAPath, identityBPath, '--strict-identity', '--format', 'json');
    const strictValue = JSON.parse(strictJson.stdout);
    expect(strictJson.code).toBe(4);
    expect(strictValue.error.code).toBe('IDENTITY_MISMATCH');
    expect(strictJson.stderr).toContain('error[IDENTITY_MISMATCH]:');
  });

  test('writes a JSON error object when JSON output was requested', async () => {
    const result = await runCli('diff', 'missing-a.docx', 'missing-b.docx', '--format', 'json');
    const value = JSON.parse(result.stdout);
    expect(result.code).toBe(3);
    expect(value.error.code).toBe('SOURCE_NOT_FOUND');
    expect(result.stderr).toContain('error[SOURCE_NOT_FOUND]:');
  });

  test('routes word save through document-path validation', async () => {
    const result = await runCli('word', 'save', join(directory, 'missing.docx'));

    expect(result.code).toBe(3);
    expect(result.stderr).toContain('error[SOURCE_NOT_FOUND]:');
  });
});
