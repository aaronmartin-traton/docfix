import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DocxError } from '../../src/errors.ts';
import { loadModel } from '../../src/model/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import type { Op } from '../../src/plan/types.ts';
import type { WordStatus } from '../../src/word/types.ts';
import { planPublish, publishDocument, replaceFileAtomically, verifyPublish } from '../../src/word/publish.ts';
import { wordPublish } from '../../src/word/index.ts';
import generic from '../../src/profiles/generic.ts';
import { NS } from '../../src/xml/index.ts';
import { buildDocx } from '../support/docx.ts';

function status(overrides: Partial<WordStatus>): WordStatus {
  return {
    ok: true,
    open: false,
    saved: true,
    readOnly: false,
    trackRevisions: false,
    userName: 'Tester',
    ownedWord: false,
    wordPid: 0,
    timingsMs: 1,
    ...overrides,
  };
}

const PUBLISH_HELPERS = String.raw`
$ErrorActionPreference = 'Stop'
Add-Type -Path $env:DOCX_PUBLISH_SOURCE | Out-Null
$tokens = $null
$parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($env:DOCX_BRIDGE, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw 'Cannot parse Word bridge.' }
$names = @('Throw-WordError', 'Assert-OriginalDocument', 'Replace-FileSafely', 'Initialize-WordState', 'Invoke-PublishOpenDocument')
foreach ($node in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
    if ($names -contains $node.Name) { Invoke-Expression $node.Extent.Text }
}
$target = Join-Path $env:DOCX_TEST_DIR 'live.docx'
$patched = Join-Path $env:DOCX_TEST_DIR 'patched.docx'
$expectedHash = $env:DOCX_EXPECTED_HASH
$script:errorCode = $null
`;

async function runPublishPowerShell(script: string, directory: string): Promise<string> {
  const child = Bun.spawn(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', script], {
    env: {
      ...process.env,
      DOCX_BRIDGE: join(import.meta.dir, '../../src/word/ps/WordBridge.ps1'),
      DOCX_PUBLISH_SOURCE: join(import.meta.dir, '../../src/word/ps/PublishFiles.cs'),
      DOCX_TEST_DIR: directory,
      DOCX_EXPECTED_HASH: new Bun.CryptoHasher('sha256').update('verified original').digest('hex'),
    },
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).text(), new Response(child.stderr).text(), child.exited,
  ]);

  expect({ exitCode, stderr }).toEqual({ exitCode: 0, stderr: '' });

  return stdout;
}

describe('publish planning', () => {
  test('replaces a closed file and saves/close/replaces an open clean one', () => {
    expect(planPublish(status({ open: false }))).toBe('replace');
    expect(planPublish(status({ open: true, saved: true }))).toBe('save-close-replace-reopen');
  });

  test('refuses a dirty open document unless --if-open close is selected', () => {
    expect(planPublish(status({ open: true, saved: false }))).toEqual({ error: 'WORD_DOC_DIRTY' });
    expect(planPublish(status({ open: true, saved: false }), 'close')).toBe('save-close-replace-reopen');
  });
});

test.each([
  { op: 'replaceText', loc: 'p0', text: 'Expected change.' },
  { op: 'addComment', loc: 'p0', text: 'Expected comment.' },
] satisfies Op[])('publish replays a patch built by a different author at an earlier time: $op', (op) => {
  const document = `<w:document xmlns:w="${NS.w}"><w:body><w:p><w:r><w:t>Original text.</w:t></w:r></w:p></w:body></w:document>`;
  const input = loadModel(DocxPackage.open(buildDocx(new Map([['word/document.xml', document]]))));
  const originalContext = { author: 'Patch Author', initials: 'PA', date: '2026-01-01T00:00:00Z', tracked: true };
  const publishContext = { author: 'Publisher', initials: 'P', date: '2026-02-01T00:00:00Z', tracked: true };
  const expected = applyOps(input, [op], originalContext, undefined);
  const patched = loadModel(DocxPackage.open(expected.bytes));

  const report = verifyPublish(input, patched, [op], generic, publishContext);

  expect(report).toEqual({ status: 'PASS', violations: [], warnings: [] });
});

describe.skipIf(process.platform !== 'win32')('guarded Windows publish', () => {
  let directory = '';

  beforeAll(async () => {
    directory = await mkdtemp(join(tmpdir(), 'docxtool-publish-test-'));
  });

  afterAll(async () => {
    await rm(directory, { recursive: true, force: true });
  });

  test('replaces the target bytes and leaves no temporary file behind', async () => {
    const target = join(directory, 'live.docx');
    const patched = join(directory, 'patched.docx');

    await writeFile(target, 'old bytes');
    await writeFile(patched, 'new bytes');
    const outcome = await publishDocument(target, patched, 'replace');

    expect(outcome).toEqual({ action: 'replaced', reopened: false, savedWasDirty: false });
    expect(await readFile(target, 'utf8')).toBe('new bytes');
    expect((await readdir(directory)).sort()).toEqual(['live.docx', 'patched.docx']);
  });

  test('keeps the replaceFileAtomically compatibility export', async () => {
    const target = join(directory, 'compat-live.docx');
    const patched = join(directory, 'compat-patched.docx');

    await writeFile(target, 'compat old');
    await writeFile(patched, 'compat new');
    await replaceFileAtomically(target, patched);
    expect(await readFile(target, 'utf8')).toBe('compat new');
  });

  test('refuses a dirty plan and reports a missing patched file', async () => {
    const target = join(directory, 'dirty.docx');

    await writeFile(target, 'old bytes');

    await expect(publishDocument(target, target, { error: 'WORD_DOC_DIRTY' })).rejects.toThrow(DocxError);
    await expect(publishDocument(target, join(directory, 'missing.docx'), 'replace')).rejects.toThrow('Patched file not found');
    expect(await readFile(target, 'utf8')).toBe('old bytes');
  });
});

test.skipIf(process.platform !== 'win32')('refuses to replace a document changed after it was read', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-stale-publish-'));
  const target = join(directory, 'live.docx');
  const patched = join(directory, 'patched.docx');
  const originalBytes = buildDocx(new Map());
  const changedBytes = buildDocx(new Map([['word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>']]));

  try {
    await writeFile(target, changedBytes);
    await writeFile(patched, originalBytes);
    await expect(wordPublish({
      docPath: target, patchedPath: patched, inputBytes: originalBytes, patchedBytes: originalBytes,
      ops: undefined, profile: generic, ifOpen: 'fail',
      context: { author: 'Tester', initials: 'T', date: '2026-01-01T00:00:00Z', tracked: true },
    })).rejects.toThrow('changed after verification');
    expect(await readFile(target)).toEqual(Buffer.from(changedBytes));
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test.skipIf(process.platform !== 'win32')('closed-file publish honors the expected original hash and preserves concurrent edits', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-hash-publish-'));
  const target = join(directory, 'live.docx');
  const patched = join(directory, 'patched.docx');
  const expectedHash = new Bun.CryptoHasher('sha256').update('verified original').digest('hex');

  try {
    await writeFile(target, 'concurrent edit');
    await writeFile(patched, 'verified replacement');

    await expect(publishDocument(target, patched, 'replace', 'fail', undefined, expectedHash))
      .rejects.toMatchObject({ code: 'WORD_DOC_DIRTY' });
    expect(await readFile(target, 'utf8')).toBe('concurrent edit');
    expect((await readdir(directory)).sort()).toEqual(['live.docx', 'patched.docx']);

    const currentHash = new Bun.CryptoHasher('sha256').update('concurrent edit').digest('hex');

    await publishDocument(target, patched, 'replace', 'fail', undefined, currentHash);
    expect(await readFile(target, 'utf8')).toBe('verified replacement');
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test.skipIf(process.platform !== 'win32')('PowerShell publish refuses edits made during a replacement retry', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-retry-publish-'));
  const target = join(directory, 'live.docx');
  const patched = join(directory, 'patched.docx');

  try {
    await writeFile(target, 'verified original');
    await writeFile(patched, 'verified replacement');

    const script = PUBLISH_HELPERS + String.raw`
$script:held = [IO.File]::Open($target, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
function Start-Sleep {
    param([int]$Milliseconds)
    $script:held.Dispose()
    [IO.File]::WriteAllText($target, 'concurrent edit')
}
try {
    Replace-FileSafely $target $patched $expectedHash
} catch {
    if (-not $script:errorCode) { throw }
} finally {
    $script:held.Dispose()
}
@{ code = $script:errorCode } | ConvertTo-Json -Compress
`;

    const stdout = await runPublishPowerShell(script, directory);
    expect(JSON.parse(stdout)).toEqual({ code: 'WORD_DOC_DIRTY' });
    expect(await readFile(target, 'utf8')).toBe('concurrent edit');
    expect((await readdir(directory)).sort()).toEqual(['live.docx', 'patched.docx']);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}, 20_000);

test.skipIf(process.platform !== 'win32')('locks out writers and renames after hash validation and preserves document permissions', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-locked-publish-'));
  const target = join(directory, 'live.docx');
  const patched = join(directory, 'patched.docx');

  try {
    await writeFile(target, 'verified original');
    await writeFile(patched, 'verified replacement');

    const stdout = await runPublishPowerShell(PUBLISH_HELPERS + String.raw`
function Get-AccessPolicy {
    param([string]$Path)
    $policy = [IO.File]::GetAccessControl($Path)
    $entries = $policy.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]) | ForEach-Object {
        '{0}|{1}|{2}|{3}|{4}|{5}' -f $_.IdentityReference.Value, $_.FileSystemRights, $_.AccessControlType, $_.InheritanceFlags, $_.PropagationFlags, $_.IsInherited
    } | Sort-Object
    return ('{0}|{1}|{2}' -f $policy.AreAccessRulesProtected, $policy.AreAccessRulesCanonical, ($entries -join ';'))
}
$acl = [IO.File]::GetAccessControl($target)
$acl.SetAccessRuleProtection($true, $true)
[IO.File]::SetAccessControl($target, $acl)
$beforeAcl = Get-AccessPolicy $target
$files = [DocxPublishFiles]::new($target, $patched, $expectedHash)
$writeError = 0
$renameError = 0
try {
    try { [IO.File]::WriteAllText($target, 'late disk edit') }
    catch { $writeError = $_.Exception.GetBaseException().HResult -band 0xffff }
    try { [IO.File]::Move($target, ($target + '.moved')) }
    catch { $renameError = $_.Exception.GetBaseException().HResult -band 0xffff }
    $files.Commit()
} finally { $files.Dispose() }
$afterAcl = Get-AccessPolicy $target
@{ writeError = $writeError; renameError = $renameError; permissionsPreserved = ($beforeAcl -eq $afterAcl) } | ConvertTo-Json -Compress
`, directory);

    expect(JSON.parse(stdout)).toEqual({ writeError: 32, renameError: 32, permissionsPreserved: true });
    expect(await readFile(target, 'utf8')).toBe('verified replacement');
    expect((await readdir(directory)).sort()).toEqual(['live.docx', 'patched.docx']);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}, 20_000);

test.skipIf(process.platform !== 'win32')('preserves a Word edit arriving at close instead of discarding it and publishing', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-late-word-edit-'));
  const target = join(directory, 'live.docx');
  const patched = join(directory, 'patched.docx');

  try {
    await writeFile(target, 'verified original');
    await writeFile(patched, 'verified replacement');

    const stdout = await runPublishPowerShell(PUBLISH_HELPERS + String.raw`
$script:lateEditPending = $false
$document = [pscustomobject]@{ Saved = $true }
$document | Add-Member ScriptMethod Close {
    param([int]$SaveChanges)
    if ($script:lateEditPending -and $SaveChanges -eq -1) {
        [IO.File]::WriteAllText($target, 'late Word edit')
    }
}
$application = [pscustomobject]@{ Documents = [pscustomobject]@{} }
$application.Documents | Add-Member ScriptMethod Open { return $null }
function Invoke-WordCall {
    param([string]$Operation, [scriptblock]$Action)
    if ($Operation -eq 'document close') { $script:lateEditPending = $true }
    & $Action
}
try {
    Invoke-PublishOpenDocument $application $document $target $patched 'fail' $expectedHash | Out-Null
} catch {
    if (-not $script:errorCode) { throw }
}
@{ code = $script:errorCode } | ConvertTo-Json -Compress
`, directory);

    expect(JSON.parse(stdout)).toEqual({ code: 'WORD_DOC_DIRTY' });
    expect(await readFile(target, 'utf8')).toBe('late Word edit');
    expect((await readdir(directory)).sort()).toEqual(['live.docx', 'patched.docx']);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}, 20_000);

test.skipIf(process.platform !== 'win32')('pre-close guard reads a Word-style write handle and still refuses changed saved bytes', async () => {
  const directory = await mkdtemp(join(tmpdir(), 'docxtool-word-sharing-'));
  const target = join(directory, 'live.docx');

  try {
    await writeFile(target, 'verified original');

    const stdout = await runPublishPowerShell(PUBLISH_HELPERS + String.raw`
$writer = [IO.File]::Open($target, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::ReadWrite)
try {
    Assert-OriginalDocument $target $expectedHash
    $edit = [Text.Encoding]::UTF8.GetBytes('new Word save')
    $writer.SetLength(0)
    $writer.Write($edit, 0, $edit.Length)
    $writer.Flush()
    try { Assert-OriginalDocument $target $expectedHash }
    catch { if (-not $script:errorCode) { throw } }
} finally { $writer.Dispose() }
@{ code = $script:errorCode } | ConvertTo-Json -Compress
`, directory);

    expect(JSON.parse(stdout)).toEqual({ code: 'WORD_DOC_DIRTY' });
    expect(await readFile(target, 'utf8')).toBe('new Word save');
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}, 20_000);
