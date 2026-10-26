import type { DiffResult } from '../diff/types.ts';

export interface JsonDiffResult extends Omit<DiffResult, 'identityA' | 'identityB'> {
  readonly identityA: Record<string, string>;
  readonly identityB: Record<string, string>;
}

function mapObject(values: ReadonlyMap<string, string>): Record<string, string> {
  const sorted = [...values.keys()].sort();
  const entries: [string, string][] = [];

  for (const key of sorted) entries.push([key, values.get(key) ?? '']);

  return Object.fromEntries(entries);
}

export function diffResultValue(result: DiffResult): JsonDiffResult {
  return {
    profile: result.profile,
    view: result.view,
    a: result.a,
    b: result.b,
    identityA: mapObject(result.identityA),
    identityB: mapObject(result.identityB),
    hunks: result.hunks,
    guard: result.guard,
  };
}

export function formatDiffJson(result: DiffResult): string {
  return JSON.stringify(diffResultValue(result), null, 2);
}
