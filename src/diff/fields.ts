import type { DocModel, Field } from '../model/types.ts';
import type { HunkDraft } from './types.ts';

function normalizedInstruction(instruction: string): string {
  return instruction.trim().replace(/_[\p{L}\p{N}_]+/gu, '__BOOKMARK__').replace(/\s+/g, ' ').toUpperCase();
}

const VOLATILE_KEYWORDS = {
  PAGEREF: true,
  PAGE: true,
  NUMPAGES: true,
  SECTIONPAGES: true,
  TOC: true,
  SEQ: true,
} satisfies Readonly<Record<string, true>>;

interface VolatileChange {
  readonly oldFields: Field[];
  readonly newFields: Field[];
}

function volatileKeyword(instruction: string): string | undefined {
  const keyword = normalizedInstruction(instruction).split(' ')[0];

  return keyword !== undefined && Object.hasOwn(VOLATILE_KEYWORDS, keyword) ? keyword : undefined;
}

function numericResult(result: string): boolean {
  return /^\s*\d+(?:[.,]\d+)?\s*$/.test(result);
}

function inTocResult(model: DocModel, field: Field): boolean {
  const paragraph = model.block(field.loc.replace(/:f\d+$/, ''));

  return paragraph?.kind === 'p' && paragraph.fieldResult === 'TOC';
}

function fieldKeys(fields: readonly Field[]): string[] {
  const ordinals = new Map<string, number>();
  const result: string[] = [];

  for (const field of fields) {
    const instruction = normalizedInstruction(field.instr);
    const ordinal = ordinals.get(instruction) ?? 0;
    ordinals.set(instruction, ordinal + 1);
    result.push(`${instruction}\u0000${ordinal}`);
  }

  return result;
}

function fieldHunk(
  op: HunkDraft['op'],
  key: string,
  oldField: Field | undefined,
  newField: Field | undefined,
  note?: string,
): HunkDraft {
  return {
    kind: 'field',
    op,
    story: 'package',
    oldLoc: oldField?.loc,
    newLoc: newField?.loc,
    key,
    oldText: oldField?.result,
    newText: newField?.result,
    words: undefined,
    notes: note === undefined ? [] : [note],
  };
}

export function diffFields(a: DocModel, b: DocModel): HunkDraft[] {
  const oldKeys = fieldKeys(a.fields);
  const newKeys = fieldKeys(b.fields);
  const newByKey = new Map<string, number[]>();
  const pairs = new Map<number, number>();
  const usedNew = new Set<number>();

  for (let index = 0; index < newKeys.length; index += 1) {
    const key = newKeys[index];

    if (key === undefined) continue;

    const indices = newByKey.get(key);

    if (indices === undefined) newByKey.set(key, [index]);
    else indices.push(index);
  }

  for (let index = 0; index < oldKeys.length; index += 1) {
    const key = oldKeys[index];
    const indices = key === undefined ? undefined : newByKey.get(key);
    const newIndex = indices?.shift();

    if (newIndex !== undefined) {
      pairs.set(index, newIndex);
      usedNew.add(newIndex);
    }
  }

  const newByLoc = new Map<string, number[]>();

  for (let index = 0; index < b.fields.length; index += 1) {
    if (usedNew.has(index)) continue;

    const field = b.fields[index];

    if (field === undefined) continue;

    const indices = newByLoc.get(field.loc);

    if (indices === undefined) newByLoc.set(field.loc, [index]);
    else indices.push(index);
  }

  for (let index = 0; index < a.fields.length; index += 1) {
    if (pairs.has(index)) continue;

    const oldField = a.fields[index];

    if (oldField === undefined) continue;

    const newIndex = newByLoc.get(oldField.loc)?.shift();

    if (newIndex !== undefined) {
      pairs.set(index, newIndex);
      usedNew.add(newIndex);
    }
  }

  const result: HunkDraft[] = [];

  const volatileChanges = new Map<string, VolatileChange>();

  for (let index = 0; index < a.fields.length; index += 1) {
    const oldField = a.fields[index];

    if (oldField === undefined) continue;

    if (inTocResult(a, oldField)) continue;

    const newIndex = pairs.get(index);

    if (newIndex === undefined) {
      result.push(fieldHunk('removed', oldField.instr, oldField, undefined, 'field removed'));
      continue;
    }

    const newField = b.fields[newIndex];

    if (newField === undefined) continue;

    if (inTocResult(b, newField)) continue;

    if (normalizedInstruction(oldField.instr) !== normalizedInstruction(newField.instr)) {
      result.push({
        ...fieldHunk('changed', newField.instr, oldField, newField, 'field instruction changed'),
        oldText: oldField.instr,
        newText: newField.instr,
      });

    } else if (oldField.result !== newField.result) {
      const keyword = volatileKeyword(newField.instr);

      if (keyword === 'TOC') continue;

      if (keyword === undefined || !numericResult(oldField.result) || !numericResult(newField.result)) {
        result.push(fieldHunk('changed', newField.instr, oldField, newField, 'field result changed'));
        continue;
      }

      let change = volatileChanges.get(keyword);

      if (change === undefined) {
        change = { oldFields: [], newFields: [] };
        volatileChanges.set(keyword, change);
      }

      change.oldFields.push(oldField);
      change.newFields.push(newField);
    }
  }

  for (const [keyword, change] of volatileChanges) {
    result.push({
      kind: 'field',
      op: 'changed',
      story: 'package',
      oldLoc: change.oldFields.length === 1 ? change.oldFields[0]?.loc : undefined,
      newLoc: change.newFields.length === 1 ? change.newFields[0]?.loc : undefined,
      key: keyword,
      oldText: undefined,
      newText: undefined,
      words: undefined,
      notes: [`${change.oldFields.length} results changed`],
    });
  }

  for (let index = 0; index < b.fields.length; index += 1) {
    if (usedNew.has(index)) continue;

    const field = b.fields[index];

    if (field !== undefined && !inTocResult(b, field)) result.push(fieldHunk('added', field.instr, undefined, field, 'field added'));
  }

  return result;
}
