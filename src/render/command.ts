export function buildPowerShellCommand(scriptPath: string, args: readonly string[]): string[] {
  return [
    'powershell.exe',
    '-NoProfile',
    '-ExecutionPolicy',
    'Bypass',
    '-File',
    scriptPath,
    ...args,
  ];
}
