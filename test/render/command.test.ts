import { describe, expect, test } from 'bun:test';
import { buildPowerShellCommand } from '../../src/render/command.ts';

describe('PowerShell command construction', () => {
  test('passes script paths and arguments as distinct argv entries', () => {
    expect(buildPowerShellCommand('C:\\Temp Folder\\Render-Docx.ps1', ['-InputPath', 'C:\\Temp Folder\\input.docx'])).toEqual([
      'powershell.exe',
      '-NoProfile',
      '-ExecutionPolicy',
      'Bypass',
      '-File',
      'C:\\Temp Folder\\Render-Docx.ps1',
      '-InputPath',
      'C:\\Temp Folder\\input.docx',
    ]);
  });
});
