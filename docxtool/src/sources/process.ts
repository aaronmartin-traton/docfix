export interface ProcessResult {
  readonly stdout: Uint8Array;
  readonly stderr: string;
  readonly exitCode: number;
}

export async function runProcess(args: string[]): Promise<ProcessResult> {
  const child = Bun.spawn(args, { stdout: 'pipe', stderr: 'pipe' });

  const [stdout, stderr, exitCode] = await Promise.all([
    new Response(child.stdout).arrayBuffer(),
    new Response(child.stderr).text(),
    child.exited,
  ]);

  return { stdout: new Uint8Array(stdout), stderr, exitCode };
}

export function decodeText(bytes: Uint8Array): string {
  return new TextDecoder().decode(bytes);
}
