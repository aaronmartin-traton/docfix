import { expect, test } from 'bun:test';
import { join } from 'node:path';

const HARNESS = String.raw`
$ErrorActionPreference = 'Stop'
$tokens = $null
$parseErrors = $null
$ast = [Management.Automation.Language.Parser]::ParseFile($env:DOCX_BRIDGE, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw 'Cannot parse Word bridge.' }
$names = @('Get-OwnedWordProcess', 'Close-WordApplication')
foreach ($node in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
    if ($names -contains $node.Name) { Invoke-Expression $node.Extent.Text }
}

$script:alive = @{}
$script:stopped = New-Object 'System.Collections.Generic.List[int]'
$script:failures = New-Object 'System.Collections.Generic.List[string]'
$script:quits = 0

function Add-CleanupFailure { param([string]$Message) $script:failures.Add($Message) }
function Invoke-WordCall { param([string]$Name, [scriptblock]$Script) & $Script }
function Get-Process {
    param([int]$Id, [string]$Name, $ErrorAction)
    if ($script:alive.ContainsKey($Id)) { return $script:alive[$Id] }
    return $null
}
function Stop-Process { param([int]$Id, [switch]$Force, $ErrorAction) $script:stopped.Add($Id); $script:alive.Remove($Id) }

function New-FakeWord { param([int]$Id, [datetime]$Started)
    [pscustomobject]@{ Id = $Id; ProcessName = 'WINWORD'; StartTime = $Started }
}

$started = [datetime]::new(2026, 1, 1, 12, 0, 0, [DateTimeKind]::Utc)
$script:app = New-Object psobject
$script:app | Add-Member -MemberType ScriptMethod -Name Quit -Value { param($a, $b, $c) $script:quits++ }
$script:ownedWord = $true
$script:wordProcessId = 100
$script:wordStartTicks = $started.Ticks
$script:alive[100] = New-FakeWord 100 $started
$script:alive[200] = New-FakeWord 200 ($started.AddMinutes(5))
`;

async function runHarness(script: string): Promise<{ stopped: number[]; alive: number[]; failures: string[]; quits: number }> {
  const child = Bun.spawn(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', `${HARNESS}\n${script}`], {
    env: { ...process.env, DOCX_BRIDGE: join(import.meta.dir, '../../src/word/ps/WordBridge.ps1') },
    stdout: 'pipe',
    stderr: 'pipe',
  });

  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).text(), new Response(child.stderr).text(), child.exited,
  ]);

  expect({ exitCode, stderr }).toEqual({ exitCode: 0, stderr: '' });

  // SAFETY: the harness script prints exactly the REPORT object whose shape is asserted by the tests.
  return JSON.parse(stdout) as { stopped: number[]; alive: number[]; failures: string[]; quits: number };
}

const REPORT = `
[pscustomobject]@{ stopped = @($script:stopped); alive = @($script:alive.Keys | Sort-Object); failures = @($script:failures); quits = $script:quits } | ConvertTo-Json -Compress
`;

test.skipIf(process.platform !== 'win32')('cleanup stops only the owned Word process and leaves a concurrent user instance', async () => {
  const report = await runHarness(`Close-WordApplication\n${REPORT}`);

  expect(report.quits).toBe(1);
  expect(report.stopped).toEqual([100]);
  expect(report.alive).toEqual([200]);
  expect(report.failures).toEqual([]);
}, 30_000);

test.skipIf(process.platform !== 'win32')('cleanup never stops a process that reused the recorded PID', async () => {
  const report = await runHarness(`$script:alive[100] = New-FakeWord 100 ($started.AddHours(1))\nClose-WordApplication\n${REPORT}`);

  expect(report.quits).toBe(0);
  expect(report.stopped).toEqual([]);
  expect(report.alive).toEqual([100, 200]);
});

test.skipIf(process.platform !== 'win32')('cleanup leaves an application alone without a recorded start time', async () => {
  const report = await runHarness(`$script:wordStartTicks = 0\nClose-WordApplication\n${REPORT}`);

  expect(report.quits).toBe(0);
  expect(report.stopped).toEqual([]);
  expect(report.alive).toEqual([100, 200]);
});
