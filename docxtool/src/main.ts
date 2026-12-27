import { DocxError } from './errors.ts';
import { parseArgs } from './cli/args.ts';
import { HELP, runDiff, runInspect, runPatch, runPlan, runVerify, runWord, VERSION } from './cli/commands.ts';

function requestsJson(argv: readonly string[]): boolean {
  for (let index = 0; index < argv.length - 1; index += 1) {
    if (argv[index] === '--format' && argv[index + 1] === 'json') return true;
  }

  return false;
}

function writeError(code: string, message: string, json: boolean): number {
  if (json) process.stdout.write(`${JSON.stringify({ error: { code, message } }, null, 2)}\n`);
  process.stderr.write(`error[${code}]: ${message}\n`);


  if (code === 'USAGE') return 2;

  if (code === 'SOURCE_NOT_FOUND') return 3;

  if (code === 'VERIFY_FAILED') return 4;

  return 1;
}

export async function runCli(argv: readonly string[]): Promise<number> {
  const jsonErrors = requestsJson(argv);

  try {
    const args = parseArgs(argv);

    if (args.command === 'help') {
      process.stdout.write(HELP);

      return 0;
    }

    if (args.command === 'version') {
      process.stdout.write(`${VERSION}\n`);

      return 0;
    }

    if (args.command === 'diff') return await runDiff(args);

    if (args.command === 'plan') return await runPlan(args);

    if (args.command === 'patch') return await runPatch(args);

    if (args.command === 'verify') return await runVerify(args);

    if (args.command === 'word') return await runWord(args);

    return await runInspect(args);
  } catch (error) {
    if (error instanceof DocxError) return writeError(error.code, error.message, jsonErrors);

    return writeError('FAILURE', error instanceof Error ? error.message : String(error), jsonErrors);
  }
}

if (import.meta.main) {
  runCli(process.argv.slice(2)).then((code) => {
    process.exitCode = code;
  });
}
