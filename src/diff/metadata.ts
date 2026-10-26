import type { DocModel } from '../model/types.ts';
import type { HunkDraft, HunkOp } from './types.ts';

const VOLATILE_APP = {
  TotalTime: true,
  Pages: true,
  Words: true,
  Characters: true,
  CharactersWithSpaces: true,
  Lines: true,
  Paragraphs: true,
  Application: true,
  AppVersion: true,
  DocSecurity: true,
} satisfies Readonly<Record<string, true>>;

function isVolatileApp(key: string): boolean {
  return Object.hasOwn(VOLATILE_APP, key);
}

function operation(oldValue: string | undefined, newValue: string | undefined): HunkOp {
  if (oldValue === undefined) return 'added';

  if (newValue === undefined) return 'removed';

  return 'changed';
}

function metadataHunk(
  key: string,
  oldValue: string | undefined,
  newValue: string | undefined,
  note?: string,
): HunkDraft {
  const notes = note === undefined ? [] : [note];

  return {
    kind: 'metadata',
    op: operation(oldValue, newValue),
    story: 'package',
    oldLoc: undefined,
    newLoc: undefined,
    key,
    oldText: oldValue,
    newText: newValue,
    words: undefined,
    notes,
  };
}

function keys(a: ReadonlyMap<string, string>, b: ReadonlyMap<string, string>): string[] {
  return [...new Set([...a.keys(), ...b.keys()])].sort((left, right) => left.localeCompare(right));
}

function propertyDiffs(prefix: string, a: ReadonlyMap<string, string>, b: ReadonlyMap<string, string>): HunkDraft[] {
  const result: HunkDraft[] = [];

  for (const key of keys(a, b)) {
    const oldValue = a.get(key);
    const newValue = b.get(key);

    if (oldValue === newValue) continue;

    result.push(metadataHunk(`${prefix}:${key}`, oldValue, newValue));
  }

  return result;
}

function volatileDiffs(a: ReadonlyMap<string, string>, b: ReadonlyMap<string, string>): HunkDraft | undefined {
  const changed: string[] = [];
  const oldValues: string[] = [];
  const newValues: string[] = [];

  for (const key of keys(a, b)) {
    if (!isVolatileApp(key)) continue;

    const oldValue = a.get(key);
    const newValue = b.get(key);

    if (oldValue === newValue) continue;

    changed.push(`${key} ${oldValue ?? '(missing)'}→${newValue ?? '(missing)'}`);

    if (oldValue !== undefined) oldValues.push(`${key}=${oldValue}`);

    if (newValue !== undefined) newValues.push(`${key}=${newValue}`);
  }

  if (changed.length === 0) return undefined;

  return {
    kind: 'metadata',
    op: 'changed',
    story: 'package',
    oldLoc: undefined,
    newLoc: undefined,
    key: 'app:volatile',
    oldText: oldValues.join('; '),
    newText: newValues.join('; '),
    words: undefined,
    notes: changed,
  };
}

function customXmlDiffs(a: readonly string[], b: readonly string[]): HunkDraft[] {
  const oldParts = new Map(a.map((part) => [part.toLowerCase(), part]));
  const newParts = new Map(b.map((part) => [part.toLowerCase(), part]));
  const partKeys = [...new Set([...oldParts.keys(), ...newParts.keys()])].sort((left, right) => left.localeCompare(right));
  const result: HunkDraft[] = [];

  for (const partKey of partKeys) {
    const oldPart = oldParts.get(partKey);
    const newPart = newParts.get(partKey);

    if (oldPart !== undefined && newPart !== undefined) continue;

    const part = newPart ?? oldPart;

    if (part === undefined) continue;

    result.push({
      kind: 'metadata',
      op: oldPart === undefined ? 'added' : 'removed',
      story: 'package',
      oldLoc: oldPart,
      newLoc: newPart,
      key: `customXml:${part}`,
      oldText: oldPart,
      newText: newPart,
      words: undefined,
      notes: [],
    });
  }

  return result;
}

export function diffMetadata(a: DocModel, b: DocModel): HunkDraft[] {
  const result = propertyDiffs('core', a.metadata.core, b.metadata.core);
  const volatile = volatileDiffs(a.metadata.app, b.metadata.app);

  for (const hunk of propertyDiffs('app', a.metadata.app, b.metadata.app)) {
    const property = hunk.key?.slice('app:'.length);

    if (property !== undefined && !isVolatileApp(property)) result.push(hunk);
  }

  if (volatile !== undefined) result.push(volatile);
  result.push(...propertyDiffs('custom', a.metadata.custom, b.metadata.custom));
  result.push(...customXmlDiffs(a.metadata.customXmlParts, b.metadata.customXmlParts));

  return result;
}
