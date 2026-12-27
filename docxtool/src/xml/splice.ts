import { DocxError } from '../errors.ts';
import type { Splice } from './types.ts';

const encoder = new TextEncoder();

export function applySplices(source: Uint8Array, splices: readonly Splice[]): Uint8Array {
  if (splices.length === 0) {
    return source;
  }

  const inserts: Uint8Array[] = [];
  let outputLength = source.length;
  let sourceCursor = 0;
  let previousStart = -1;

  for (const splice of splices) {
    if (!Number.isInteger(splice.start) || !Number.isInteger(splice.end)
      || splice.start < 0 || splice.end < splice.start || splice.end > source.length) {
      throw new DocxError(
        'SPLICE_OVERLAP',
        `Invalid splice range [${splice.start}, ${splice.end}) for ${source.length} source bytes`,
      );
    }

    if (splice.start < previousStart || splice.start < sourceCursor) {
      throw new DocxError(
        'SPLICE_OVERLAP',
        `Splice [${splice.start}, ${splice.end}) overlaps or is out of order after byte ${sourceCursor}`,
      );
    }

    const insert = splice.insert instanceof Uint8Array ? splice.insert : encoder.encode(splice.insert);
    inserts.push(insert);
    outputLength += insert.length - (splice.end - splice.start);
    sourceCursor = splice.end;
    previousStart = splice.start;
  }

  const output = new Uint8Array(outputLength);
  let inputOffset = 0;
  let outputOffset = 0;

  for (let index = 0; index < splices.length; index += 1) {
    const splice = splices[index];
    const insert = inserts[index];

    if (splice === undefined || insert === undefined) {
      continue;
    }

    const unchangedLength = splice.start - inputOffset;
    output.set(source.subarray(inputOffset, splice.start), outputOffset);
    outputOffset += unchangedLength;
    output.set(insert, outputOffset);
    outputOffset += insert.length;
    inputOffset = splice.end;
  }

  output.set(source.subarray(inputOffset), outputOffset);

  return output;
}
