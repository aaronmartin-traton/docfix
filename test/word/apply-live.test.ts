import { expect, test } from 'bun:test';
import { join } from 'node:path';

const HARNESS = String.raw`
$ErrorActionPreference = 'Stop'
$tokens = $null
$parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($env:DOCX_BRIDGE, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw 'Cannot parse Word bridge.' }
$names = @('Invoke-ApplyCommand', 'Get-PropertyOrNull', 'Throw-WordError')
foreach ($node in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
    if ($names -contains $node.Name) { Invoke-Expression $node.Extent.Text }
}

$script:saves = 0
$script:errorCode = $null
$script:partialApply = $null
$script:documentWasOpen = $false
$script:app = $null

function Resolve-RequiredFile { param([string]$Path, [string]$Name) $Path }
function Initialize-WordApplication { $script:app = New-Object psobject }
function Add-CleanupFailure { param([string]$Message) }
function Invoke-WordCall { param([string]$Name, [scriptblock]$Script) & $Script }
function Invoke-ComOperation {
    param($Document, $Operation, $Index)
    if ($Operation.op -eq 'fail') { throw 'boom' }
    $Document.Saved = $false
    $Document.Revisions.Count = $Document.Revisions.Count + 1
    "done$Index"
}

$script:document = [pscustomobject]@{ TrackRevisions = $false; Saved = $true; Revisions = [pscustomobject]@{ Count = 0 } }
$script:document | Add-Member -MemberType ScriptMethod -Name Save -Value { $script:saves++; $this.Saved = $true }
$script:open = $true
function Find-OpenWordDocument { param($Application, [string]$Path) if ($script:open) { return ,$script:document } return $null }

function New-Params { param([string[]]$Ops)
    [pscustomobject]@{ path = 'C:\live.docx'; operations = @($Ops | ForEach-Object { [pscustomobject]@{ op = $_ } }); tracked = $true }
}

$result = $null
$failure = $null
try { $result = Invoke-ApplyCommand (New-Params $env:DOCX_OPS.Split(',')) } catch { $failure = $_.Exception.Message }
[pscustomobject]@{
    result = $result
    failure = $failure
    partial = $script:partialApply
    saves = $script:saves
    documentSaved = $script:document.Saved
    trackRevisions = $script:document.TrackRevisions
} | ConvertTo-Json -Depth 10 -Compress
`;

interface Outcome {
  readonly result: { ok: boolean; applied: { index: number; op: string }[]; saved: boolean } | null;
  readonly failure: string | null;
  readonly partial: {
    completed: { index: number; op: string }[];
    failed: { index: number; op: string; message: string };
    documentSaved: boolean;
  } | null;
  readonly saves: number;
  readonly documentSaved: boolean;
  readonly trackRevisions: boolean;
}

async function runApply(ops: string, prelude = ''): Promise<Outcome> {
  const child = Bun.spawn(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', `${HARNESS.replace('$result = $null', `${prelude}\n$result = $null`)}`], {
    env: { ...process.env, DOCX_BRIDGE: join(import.meta.dir, '../../src/word/ps/WordBridge.ps1'), DOCX_OPS: ops },
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).text(), new Response(child.stderr).text(), child.exited,
  ]);

  expect({ exitCode, stderr }).toEqual({ exitCode: 0, stderr: '' });

  // SAFETY: the harness prints exactly the Outcome object declared above.
  return JSON.parse(stdout) as Outcome;
}

test.skipIf(process.platform !== 'win32')('a successful live apply edits the buffer and never saves', async () => {
  const outcome = await runApply('a,b');

  expect(outcome.failure).toBeNull();
  expect(outcome.result?.applied.map((entry) => entry.index)).toEqual([0, 1]);
  expect(outcome.result?.saved).toBe(false);
  expect(outcome.saves).toBe(0);
  expect(outcome.documentSaved).toBe(false);
  expect(outcome.trackRevisions).toBe(false);
}, 30_000);

test.skipIf(process.platform !== 'win32')('a failure after successful operations reports the partial state without saving', async () => {
  const outcome = await runApply('a,b,fail,c');

  expect(outcome.result).toBeNull();
  expect(outcome.failure).toContain('Operation 2 (fail) failed: boom');
  expect(outcome.partial?.completed.map((entry) => entry.index)).toEqual([0, 1]);
  expect(outcome.partial?.failed).toEqual({ index: 2, op: 'fail', message: 'boom' });
  expect(outcome.partial?.documentSaved).toBe(false);
  expect(outcome.saves).toBe(0);
  expect(outcome.documentSaved).toBe(false);
  expect(outcome.trackRevisions).toBe(false);
}, 30_000);

test.skipIf(process.platform !== 'win32')('apply refuses a document that is not already open in Word', async () => {
  const outcome = await runApply('a', '$script:open = $false');

  expect(outcome.result).toBeNull();
  expect(outcome.failure).toContain('not open in Word');
  expect(outcome.saves).toBe(0);
  expect(outcome.partial).toBeNull();
}, 30_000);
