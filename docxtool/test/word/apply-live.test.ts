import { expect, test } from 'bun:test';
import { join } from 'node:path';

const LOAD_BRIDGE = String.raw`
$ErrorActionPreference = 'Stop'
$tokens = $null
$parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($env:DOCX_BRIDGE, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw 'Cannot parse Word bridge.' }
`;

const HARNESS = String.raw`${LOAD_BRIDGE}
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
function Resolve-OperationTarget {
    param($Document, $Operation)
    if ($Operation.op -eq 'bad-anchor') { throw 'anchor not found' }
    return @{ }
}
function Invoke-ComOperation {
    param($Document, $Operation, $Target, $Index)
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

async function runPowerShell(script: string, ops = ''): Promise<string> {
  const child = Bun.spawn(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', script], {
    env: { ...process.env, DOCX_BRIDGE: join(import.meta.dir, '../../src/word/ps/WordBridge.ps1'), DOCX_OPS: ops },
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).text(), new Response(child.stderr).text(), child.exited,
  ]);

  expect({ exitCode, stderr }).toEqual({ exitCode: 0, stderr: '' });

  return stdout;
}

async function runApply(ops: string, prelude = ''): Promise<Outcome> {
  const stdout = await runPowerShell(HARNESS.replace('$result = $null', `${prelude}\n$result = $null`), ops);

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

test.skipIf(process.platform !== 'win32')('apply refuses a buffer that became dirty after preflight', async () => {
  const outcome = await runApply('fail', '$script:document.Saved = $false');

  expect(outcome.result).toBeNull();
  expect(outcome.failure).toContain('unsaved changes');
  expect(outcome.partial).toBeNull();
  expect(outcome.saves).toBe(0);
  expect(outcome.trackRevisions).toBe(false);
}, 30_000);

test.skipIf(process.platform !== 'win32')('a missing later Word target aborts the batch before the first edit', async () => {
  const outcome = await runApply('a,bad-anchor');

  expect(outcome.result).toBeNull();
  expect(outcome.failure).toContain('Could not bind operation 1 (bad-anchor)');
  expect(outcome.partial).toBeNull();
  expect(outcome.documentSaved).toBe(true);
  expect(outcome.trackRevisions).toBe(false);
}, 30_000);

// Opt in on a Windows machine with desktop Word installed and all Word windows closed.
test.skipIf(process.platform !== 'win32' || process.env.DOCX_TEST_WORD !== '1')('live Word edits still target the original paragraphs, rows, cells, and comments after indices shift', async () => {
  const stdout = await runPowerShell(String.raw`${LOAD_BRIDGE}
if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw 'Close Word before running the native Word test.' }
foreach ($node in $ast.EndBlock.Statements) {
    if ($node -is [Management.Automation.Language.FunctionDefinitionAst]) { Invoke-Expression $node.Extent.Text }
}
function Resolve-RequiredFile { param([string]$Path, [string]$Name) $Path }
function Initialize-WordApplication { }
function Find-OpenWordDocument { param($Application, [string]$Path) return ,$doc }

$app = New-Object -ComObject Word.Application
$doc = $null
try {
    $doc = $app.Documents.Add()
    $doc.Content.Text = 'Alpha','Bravo','Charlie','' -join [char]13
    $null = $doc.Comments.Add($doc.Paragraphs.Item(1).Range, 'Delete this')
    $null = $doc.Comments.Add($doc.Paragraphs.Item(3).Range, 'Resolve this')
    $table = $doc.Tables.Add($doc.Paragraphs.Last.Range, 3, 1)
    for ($i = 1; $i -le 3; $i++) { $table.Cell($i, 1).Range.Text = "Original row $i" }
    $doc.Saved = $true
    $ops = @'
[
  {"op":"insertParagraphs","beforeParagraphIndex":0,"paragraphs":["Before one","Before two"]},
  {"op":"insertParagraphs","afterParagraphIndex":1,"paragraphs":["After one","After two"]},
  {"op":"deleteComment","commentId":0},
  {"op":"replaceText","paragraphIndex":0,"text":"Alpha edited"},
  {"op":"replaceText","paragraphIndex":1,"text":"Bravo edited"},
  {"op":"addComment","paragraphIndex":1,"find":"Bravo edited","text":"New comment"},
  {"op":"resolveComment","commentId":1},
  {"op":"deleteRow","tableIndex":0,"rowIndex":0},
  {"op":"insertRow","tableIndex":0,"beforeRowIndex":1,"cells":["Before row two"]},
  {"op":"insertRow","tableIndex":0,"afterRowIndex":1,"cells":["After row two"]},
  {"op":"setCell","tableIndex":0,"rowIndex":2,"cellIndex":0,"text":"Row three edited"}
]
'@ | ConvertFrom-Json
    $null = Invoke-ApplyCommand ([pscustomobject]@{ path = 'disposable.docx'; operations = $ops; tracked = $false })
    [pscustomobject]@{
        paragraphs = @(1..7 | ForEach-Object { ([string]$doc.Paragraphs.Item($_).Range.Text).TrimEnd([char]13) })
        rows = @(1..$table.Rows.Count | ForEach-Object { $table.Cell($_, 1).Range.Text.TrimEnd([char[]]@(13, 7)) })
        comments = @(1..$doc.Comments.Count | ForEach-Object {
            $comment = $doc.Comments.Item($_)
            @{ text = $comment.Range.Text.Trim(); done = [bool]$comment.Done }
        })
    } | ConvertTo-Json -Depth 4 -Compress
}
finally {
    try { if ($null -ne $doc) { $doc.Close([ref]0) } }
    finally { $app.Quit([ref]0) }
}
`);

  expect(JSON.parse(stdout)).toEqual({
    paragraphs: ['Before one', 'Before two', 'Alpha edited', 'Bravo edited', 'After one', 'After two', 'Charlie'],
    rows: ['Before row two', 'Original row 2', 'After row two', 'Row three edited'],
    comments: [{ text: 'New comment', done: false }, { text: 'Resolve this', done: true }],
  });
}, 60_000);
