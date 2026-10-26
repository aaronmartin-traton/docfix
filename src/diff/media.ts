import type { MediaItem, DocModel } from '../model/types.ts';
import type { HunkDraft } from './types.ts';

function partKey(part: string): string {
  return part.toLowerCase();
}

function ordered(items: readonly MediaItem[]): MediaItem[] {
  return [...items].sort((left, right) => partKey(left.part).localeCompare(partKey(right.part)));
}

function mediaHunk(
  op: HunkDraft['op'],
  oldItem: MediaItem | undefined,
  newItem: MediaItem | undefined,
): HunkDraft {
  const item = newItem ?? oldItem;
  const notes: string[] = [];

  if (op === 'moved') notes.push('media moved');
  else if (op === 'changed') notes.push('media content changed');
  else if (op === 'added') notes.push('media added');
  else notes.push('media removed');

  return {
    kind: 'media',
    op,
    story: 'package',
    oldLoc: oldItem?.part,
    newLoc: newItem?.part,
    key: item?.part,
    oldText: oldItem?.sha256,
    newText: newItem?.sha256,
    words: undefined,
    notes,
  };
}

export function diffMedia(a: DocModel, b: DocModel): HunkDraft[] {
  const oldItems = ordered(a.media);
  const newItems = ordered(b.media);
  const newByPart = new Map(newItems.map((item, index) => [partKey(item.part), index]));
  const usedOld = new Set<number>();
  const usedNew = new Set<number>();
  const result: HunkDraft[] = [];

  for (let oldIndex = 0; oldIndex < oldItems.length; oldIndex += 1) {
    const oldItem = oldItems[oldIndex];
    const newIndex = oldItem === undefined ? undefined : newByPart.get(partKey(oldItem.part));
    const newItem = newIndex === undefined ? undefined : newItems[newIndex];

    if (oldItem !== undefined && newIndex !== undefined && newItem !== undefined && oldItem.sha256 === newItem.sha256) {
      usedOld.add(oldIndex);
      usedNew.add(newIndex);
    }
  }

  for (let oldIndex = 0; oldIndex < oldItems.length; oldIndex += 1) {
    if (usedOld.has(oldIndex)) continue;

    const oldItem = oldItems[oldIndex];

    if (oldItem === undefined) continue;

    for (let newIndex = 0; newIndex < newItems.length; newIndex += 1) {
      if (usedNew.has(newIndex)) continue;

      const newItem = newItems[newIndex];

      if (newItem !== undefined && partKey(oldItem.part) !== partKey(newItem.part) && oldItem.sha256 === newItem.sha256) {
        usedOld.add(oldIndex);
        usedNew.add(newIndex);
        result.push(mediaHunk('moved', oldItem, newItem));
        break;
      }
    }
  }

  for (let oldIndex = 0; oldIndex < oldItems.length; oldIndex += 1) {
    if (usedOld.has(oldIndex)) continue;

    const oldItem = oldItems[oldIndex];
    const newIndex = oldItem === undefined ? undefined : newByPart.get(partKey(oldItem.part));

    if (newIndex === undefined || usedNew.has(newIndex)) continue;

    const newItem = newItems[newIndex];

    if (oldItem !== undefined && newItem !== undefined) {
      usedOld.add(oldIndex);
      usedNew.add(newIndex);
      result.push(mediaHunk('changed', oldItem, newItem));
    }
  }

  for (let oldIndex = 0; oldIndex < oldItems.length; oldIndex += 1) {
    if (usedOld.has(oldIndex)) continue;

    const oldItem = oldItems[oldIndex];

    if (oldItem !== undefined) result.push(mediaHunk('removed', oldItem, undefined));
  }

  for (let newIndex = 0; newIndex < newItems.length; newIndex += 1) {
    if (usedNew.has(newIndex)) continue;

    const newItem = newItems[newIndex];

    if (newItem !== undefined) result.push(mediaHunk('added', undefined, newItem));
  }

  return result;
}
