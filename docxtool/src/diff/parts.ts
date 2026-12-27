import type { DocModel } from '../model/types.ts';
import type { HunkDraft } from './types.ts';

function covered(part: string): boolean {
  const name = part.toLowerCase();

  return name === '[content_types].xml'
    || name.startsWith('docprops/')
    || name.startsWith('customxml/')
    || /^word\/(?:document\.xml|header[^/]*\.xml|footer[^/]*\.xml|footnotes\.xml|endnotes\.xml|comments[^/]*\.xml|media\/)/.test(name);
}

function parts(model: DocModel): Map<string, string> {
  const result = new Map<string, string>();

  for (const part of model.pkg.partNames) {
    if (!covered(part)) result.set(part.toLowerCase(), part);
  }

  return result;
}

function partHunk(op: HunkDraft['op'], oldPart: string | undefined, newPart: string | undefined, oldHash: string | undefined, newHash: string | undefined): HunkDraft {
  const part = newPart ?? oldPart ?? '';

  return {
    kind: 'part',
    op,
    story: 'package',
    oldLoc: oldPart,
    newLoc: newPart,
    key: part,
    oldText: oldHash,
    newText: newHash,
    words: undefined,
    notes: [],
  };
}

export function diffParts(a: DocModel, b: DocModel): HunkDraft[] {
  const oldParts = parts(a);
  const newParts = parts(b);
  const names = [...new Set([...oldParts.keys(), ...newParts.keys()])].sort((left, right) => left.localeCompare(right));
  const result: HunkDraft[] = [];

  for (const name of names) {
    const oldPart = oldParts.get(name);
    const newPart = newParts.get(name);

    if (oldPart === undefined && newPart !== undefined) {
      result.push(partHunk('added', undefined, newPart, undefined, b.pkg.sha256(newPart)));
    } else if (newPart === undefined && oldPart !== undefined) {
      result.push(partHunk('removed', oldPart, undefined, a.pkg.sha256(oldPart), undefined));
    } else if (oldPart !== undefined && newPart !== undefined) {
      const oldHash = a.pkg.sha256(oldPart);
      const newHash = b.pkg.sha256(newPart);

      if (oldHash !== newHash) result.push(partHunk('changed', oldPart, newPart, oldHash, newHash));
    }
  }

  return result;
}
