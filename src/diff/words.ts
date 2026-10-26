import { alignSequences } from './align.ts';
import type { WordOp } from './types.ts';

const TOKEN_PATTERN = /\s+|[\p{L}\p{M}]+(?:['’][\p{L}\p{M}]+)*|\p{N}+(?:[.,]\p{N}+)*|[^\s]/gu;

export function wordTokens(text: string): string[] {
  return text.match(TOKEN_PATTERN) ?? [];
}

function append(output: WordOp[], op: WordOp['op'], text: string): void {
  if (text.length === 0) return;
  const previous = output[output.length - 1];

  if (previous?.op === op) output[output.length - 1] = { op, text: previous.text + text };
  else output.push({ op, text });
}

export function wordDiff(a: string, b: string): WordOp[] {
  const left = wordTokens(a);
  const right = wordTokens(b);
  const edits = alignSequences(left, right, (token) => token);
  const result: WordOp[] = [];

  for (const edit of edits) {
    if (edit.op === 'equal') {
      const token = edit.leftIndex === undefined ? undefined : left[edit.leftIndex];

      if (token !== undefined) append(result, 'eq', token);
    } else if (edit.op === 'delete') {
      const token = edit.leftIndex === undefined ? undefined : left[edit.leftIndex];

      if (token !== undefined) append(result, 'del', token);
    } else {
      const token = edit.rightIndex === undefined ? undefined : right[edit.rightIndex];

      if (token !== undefined) append(result, 'ins', token);
    }
  }

  return result;
}
