import { DocxError } from '../errors.ts';
import type { Op } from './types.ts';

export function formatOps(ops: readonly Op[]): string {
  const lines: string[] = [];

  for (const op of ops) {
    const line = JSON.stringify(op);

    if (line === undefined) throw new DocxError('USAGE', 'operation could not be serialized');
    lines.push(line);
  }

  return lines.join('\n');
}
