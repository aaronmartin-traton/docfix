import { DocxError } from '../errors.ts';
import type { View } from '../model/types.ts';

export type OutputFormat = 'md' | 'json' | 'redline';

export type ProfileChoice = 'auto' | 'generic' | 'ae';

export type WordCommandName = 'status' | 'snapshot' | 'publish' | 'apply' | 'fields' | 'save';

export type IfOpen = 'fail' | 'close';

export interface CliArgs {
  readonly command: 'diff' | 'inspect' | 'plan' | 'patch' | 'verify' | 'word' | 'help' | 'version';
  readonly wordCommand: WordCommandName | undefined;
  readonly sources: readonly string[];
  readonly mergeRequest: string | undefined;
  readonly pathFilter: string | undefined;
  readonly profile: ProfileChoice;
  readonly view: View;
  readonly format: OutputFormat;
  readonly detail: boolean;
  readonly maxLines: number;
  readonly render: boolean;
  readonly dpi: number;
  readonly outDir: string | undefined;
  readonly strictIdentity: boolean;
  readonly strict: boolean;
  readonly outputPath: string | undefined;
  readonly hunks: string | undefined;
  readonly source: string | undefined;
  readonly opsPath: string | undefined;
  readonly author: string | undefined;
  readonly direct: boolean;
  readonly tracked: boolean;
  readonly dryRun: boolean;
  readonly wordCheck: boolean;
  readonly ifOpen: IfOpen;
  readonly keepOpen: boolean;
}

const VALUE_FLAGS = new Set([
  'profile',
  'view',
  'format',
  'max-lines',
  'dpi',
  'out',
  'mr',
  'path',
  'output',
  'hunks',
  'source',
  'ops',
  'author',
  'if-open',
]);

const BOOLEAN_FLAGS = new Set([
  'help',
  'version',
  'detail',
  'render',
  'strict-identity',
  'strict',
  'direct',
  'tracked',
  'dry-run',
  'word-check',
  'keep-open',
]);

type FlagValue = string | true;

interface ParsedFlags {
  readonly positionals: string[];
  readonly flags: Map<string, FlagValue>;
}

function parsePositiveInteger(flag: string, value: string): number {
  const parsed = Number(value);

  if (!Number.isSafeInteger(parsed) || parsed < 1) throw new DocxError('USAGE', `--${flag} must be a positive integer.`);

  return parsed;
}

function readFlags(argv: readonly string[]): ParsedFlags {
  const positionals: string[] = [];
  const flags = new Map<string, FlagValue>();

  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];

    if (arg === undefined || (!arg.startsWith('--') && arg !== '-o')) {
      if (arg !== undefined) positionals.push(arg);
      continue;
    }

    const name = arg === '-o' ? 'output' : arg.slice(2);

    if (!VALUE_FLAGS.has(name) && !BOOLEAN_FLAGS.has(name)) throw new DocxError('USAGE', `Unknown option: ${arg}.`);

    if (BOOLEAN_FLAGS.has(name)) {
      flags.set(name, true);
      continue;
    }

    const value = argv[index + 1];

    if (value === undefined || value.startsWith('--')) throw new DocxError('USAGE', `Option --${name} requires a value.`);

    flags.set(name, value);
    index += 1;
  }

  return { positionals, flags };
}

function optionValue(flags: ReadonlyMap<string, FlagValue>, name: string): string | undefined {
  const value = flags.get(name);

  return value === true ? undefined : value;
}

function hasOption(flags: ReadonlyMap<string, FlagValue>, name: string): boolean {
  return flags.has(name);
}

function commandName(positionals: readonly string[], flags: ReadonlyMap<string, FlagValue>): CliArgs['command'] {
  if (hasOption(flags, 'help')) return 'help';

  if (hasOption(flags, 'version')) return 'version';

  const command = positionals[0];

  if (command === 'diff' || command === 'inspect' || command === 'plan' || command === 'patch' || command === 'verify') return command;

  if (command === 'word') return 'word';

  throw new DocxError('USAGE', 'Expected command: diff, inspect, plan, patch, verify, or word.');
}

function wordCommandName(positionals: readonly string[]): WordCommandName {
  const name = positionals[1];

  if (name === 'status' || name === 'snapshot' || name === 'publish' || name === 'apply' || name === 'fields' || name === 'save') return name;

  throw new DocxError('USAGE', 'Usage: docxtool word status|snapshot|publish|apply|fields|save <DOC> ...');
}

function profileChoice(flags: ReadonlyMap<string, FlagValue>): ProfileChoice {
  const profile = optionValue(flags, 'profile');

  if (profile === undefined) return 'auto';

  if (profile === 'generic' || profile === 'ae') return profile;

  throw new DocxError('USAGE', '--profile must be generic or ae.');
}

function viewChoice(flags: ReadonlyMap<string, FlagValue>): View {
  const view = optionValue(flags, 'view');

  if (view === undefined || view === 'accepted') return 'accepted';

  if (view === 'original') return view;

  throw new DocxError('USAGE', '--view must be accepted or original.');
}

function outputFormat(flags: ReadonlyMap<string, FlagValue>): OutputFormat {
  const format = optionValue(flags, 'format');

  if (format === undefined || format === 'md') return 'md';

  if (format === 'json' || format === 'redline') return format;

  throw new DocxError('USAGE', '--format must be md, json, or redline.');
}

function ifOpenChoice(flags: ReadonlyMap<string, FlagValue>): IfOpen {
  const value = optionValue(flags, 'if-open');

  if (value === undefined || value === 'fail') return 'fail';

  if (value === 'close') return value;

  throw new DocxError('USAGE', '--if-open must be fail or close.');
}

function wordSources(command: WordCommandName, positionals: readonly string[]): string[] {
  const sources = positionals.slice(2);

  if (command === 'publish' || command === 'apply') {
    if (sources.length !== 2) {
      throw new DocxError('USAGE', `Usage: docxtool word ${command} <DOC> <${command === 'apply' ? 'OPS' : 'PATCHED'}>.`);
    }

    return sources;
  }

  if (sources.length !== 1) throw new DocxError('USAGE', `Usage: docxtool word ${command} <DOC>.`);

  return sources;
}

export function parseArgs(argv: readonly string[]): CliArgs {
  const { positionals, flags } = readFlags(argv);
  const command = commandName(positionals, flags);
  const wordCommand = command === 'word' ? wordCommandName(positionals) : undefined;
  const profile = profileChoice(flags);
  const view = viewChoice(flags);
  const format = outputFormat(flags);
  const detail = hasOption(flags, 'detail');
  const render = hasOption(flags, 'render');
  const strictIdentity = hasOption(flags, 'strict-identity');
  const strict = hasOption(flags, 'strict');
  const maxLinesValue = optionValue(flags, 'max-lines');
  const dpiValue = optionValue(flags, 'dpi');
  const maxLines = maxLinesValue === undefined ? 200 : parsePositiveInteger('max-lines', maxLinesValue);
  const dpi = dpiValue === undefined ? 72 : parsePositiveInteger('dpi', dpiValue);
  const mergeRequest = optionValue(flags, 'mr');
  const pathFilter = optionValue(flags, 'path');
  const outDir = optionValue(flags, 'out');
  const outputPath = optionValue(flags, 'output');
  const hunks = optionValue(flags, 'hunks');
  const source = optionValue(flags, 'source');
  const opsPath = optionValue(flags, 'ops');
  const author = optionValue(flags, 'author');
  const direct = hasOption(flags, 'direct');
  const trackedOption = hasOption(flags, 'tracked');
  const tracked = !direct;
  const dryRun = hasOption(flags, 'dry-run');
  const wordCheck = hasOption(flags, 'word-check');
  const ifOpen = ifOpenChoice(flags);
  const keepOpen = hasOption(flags, 'keep-open');
  const hasRenderOption = hasOption(flags, 'dpi') || hasOption(flags, 'out');
  const wordApply = command === 'word' && wordCommand === 'apply';
  const wordPublish = command === 'word' && wordCommand === 'publish';
  const wordSnapshot = command === 'word' && wordCommand === 'snapshot';
  const wordFields = command === 'word' && wordCommand === 'fields';

  if (!render && hasRenderOption) throw new DocxError('USAGE', '--dpi and --out require --render.');

  if (outDir !== undefined && outDir.length === 0) throw new DocxError('USAGE', '--out requires a non-empty directory.');

  if (outputPath !== undefined && outputPath.length === 0) throw new DocxError('USAGE', '-o requires a non-empty output path.');

  if (author !== undefined && author.trim().length === 0) throw new DocxError('USAGE', '--author requires a non-empty name.');

  if (source !== undefined && source.length === 0) throw new DocxError('USAGE', '--source requires a non-empty source.');

  if (hunks !== undefined && hunks.length === 0) throw new DocxError('USAGE', '--hunks requires IDs or all.');

  if (opsPath !== undefined && opsPath.length === 0) throw new DocxError('USAGE', '--ops requires a non-empty path.');

  if (direct && trackedOption) throw new DocxError('USAGE', '--direct and --tracked cannot be used together.');

  if (hunks !== undefined && command !== 'plan') throw new DocxError('USAGE', '--hunks is only valid with plan.');

  if (source !== undefined && command !== 'patch') throw new DocxError('USAGE', '--source is only valid with patch.');

  if (opsPath !== undefined && command !== 'verify' && !wordPublish) {
    throw new DocxError('USAGE', '--ops is only valid with verify or word publish.');
  }

  if ((direct || trackedOption) && command !== 'patch' && !wordApply) {
    throw new DocxError('USAGE', '--direct and --tracked are only valid with patch or word apply.');
  }

  if (dryRun && command !== 'patch' && !wordFields) {
    throw new DocxError('USAGE', '--dry-run is only valid with patch or word fields.');
  }

  if (wordCheck && command !== 'patch' && !wordApply && !(command === 'diff' && format === 'redline')) {
    throw new DocxError('USAGE', '--word-check is only valid with patch, redline diff, or word apply.');
  }

  if (author !== undefined && command !== 'patch' && command !== 'verify' && !wordApply && !(command === 'diff' && format === 'redline')) {
    throw new DocxError('USAGE', '--author is only valid with patch, verify, redline diff, or word apply.');
  }

  if (outputPath !== undefined && command !== 'plan' && command !== 'patch' && !wordSnapshot && !(command === 'diff' && format === 'redline')) {
    throw new DocxError('USAGE', '-o is only valid with plan, patch, word snapshot, or redline diff.');
  }

  if (command === 'word' && outputPath === undefined && wordSnapshot) {
    throw new DocxError('USAGE', 'Usage: docxtool word snapshot <DOC> -o OUT.docx.');
  }

  if (hasOption(flags, 'if-open') && !wordPublish) throw new DocxError('USAGE', '--if-open is only valid with word publish.');

  if (keepOpen && !wordApply) throw new DocxError('USAGE', '--keep-open is only valid with word apply.');

  if (strict && !wordSnapshot) throw new DocxError('USAGE', '--strict is only valid with word snapshot.');

  if ((mergeRequest !== undefined || pathFilter !== undefined) && command !== 'diff') throw new DocxError('USAGE', '--mr and --path are only valid with diff.');

  if (strictIdentity && command !== 'diff') throw new DocxError('USAGE', '--strict-identity is only valid with diff.');

  if (render && command !== 'diff') throw new DocxError('USAGE', '--render is only valid with diff.');

  if (hasOption(flags, 'profile') && command !== 'diff' && command !== 'plan') throw new DocxError('USAGE', '--profile is only valid with diff or plan.');

  if (hasOption(flags, 'view') && command !== 'diff' && command !== 'plan') throw new DocxError('USAGE', '--view is only valid with diff or plan.');

  if (format === 'redline' && command !== 'diff') throw new DocxError('USAGE', '--format redline is only valid with diff.');

  if ((format === 'json' || format === 'redline') && command !== 'diff' && command !== 'inspect') {
    throw new DocxError('USAGE', '--format is only valid with diff or inspect.');
  }

  if ((detail || hasOption(flags, 'max-lines')) && command !== 'diff' && command !== 'inspect') {
    throw new DocxError('USAGE', '--detail and --max-lines are only valid with diff or inspect.');
  }

  const common = {
    command,
    wordCommand,
    mergeRequest: undefined,
    pathFilter: undefined,
    profile,
    view,
    format,
    detail,
    maxLines,
    render,
    dpi,
    outDir,
    strictIdentity,
    strict,
    outputPath,
    hunks,
    source,
    opsPath,
    author,
    direct,
    tracked,
    dryRun,
    wordCheck,
    ifOpen,
    keepOpen,
  };

  if (command === 'help' || command === 'version') return { ...common, sources: [] };

  if (command === 'word' && wordCommand !== undefined) return { ...common, sources: wordSources(wordCommand, positionals) };

  if (command === 'inspect') {
    if (positionals.length !== 2) throw new DocxError('USAGE', 'Usage: docxtool inspect <DOC>.');

    if (mergeRequest !== undefined || pathFilter !== undefined || strictIdentity || render || outputPath !== undefined) {
      throw new DocxError('USAGE', 'The selected option is only valid with diff.');
    }

    return { ...common, sources: [positionals[1] ?? ''] };
  }

  if (command === 'plan') {
    if (positionals.length !== 3) throw new DocxError('USAGE', 'Usage: docxtool plan <A> <B> [--hunks h3,h7|all] [-o OPS].');

    return { ...common, sources: [positionals[1] ?? '', positionals[2] ?? ''] };
  }

  if (command === 'patch') {
    if (positionals.length !== 3) throw new DocxError('USAGE', 'Usage: docxtool patch <DOC> <OPS> -o OUT [--source B] [--direct] [--author NAME] [--dry-run].');

    if (outputPath === undefined && !dryRun) throw new DocxError('USAGE', 'patch requires -o OUT unless --dry-run is selected.');

    if (format !== 'md') throw new DocxError('USAGE', 'patch does not accept --format.');

    return { ...common, sources: [positionals[1] ?? '', positionals[2] ?? ''] };
  }

  if (command === 'verify') {
    if (positionals.length !== 3) throw new DocxError('USAGE', 'Usage: docxtool verify <IN> <OUT> [--ops OPS].');

    if (format !== 'md') throw new DocxError('USAGE', 'verify does not accept --format.');

    return { ...common, sources: [positionals[1] ?? '', positionals[2] ?? ''] };
  }

  if (format === 'redline' && (outputPath === undefined || mergeRequest !== undefined || render)) {
    throw new DocxError('USAGE', 'Redline diff requires two sources and -o OUT, and cannot use --render or --mr.');
  }

  if (format !== 'redline' && outputPath !== undefined) throw new DocxError('USAGE', '-o is only valid with --format redline for diff.');

  if (mergeRequest !== undefined) {
    if (positionals.length !== 1) throw new DocxError('USAGE', 'Usage: docxtool diff --mr <ref> [--path P].');

    if (mergeRequest.length === 0) throw new DocxError('USAGE', '--mr requires a non-empty reference.');

    if (pathFilter !== undefined && pathFilter.length === 0) throw new DocxError('USAGE', '--path requires a non-empty path.');

    return { ...common, sources: [], mergeRequest, pathFilter };
  }

  if (pathFilter !== undefined) throw new DocxError('USAGE', '--path requires --mr.');

  if (positionals.length !== 3) throw new DocxError('USAGE', 'Usage: docxtool diff <A> <B>.');

  return { ...common, sources: [positionals[1] ?? '', positionals[2] ?? ''] };
}
