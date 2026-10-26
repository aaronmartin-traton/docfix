export interface SequenceEdit {
  readonly op: 'equal' | 'delete' | 'insert';
  readonly leftIndex: number | undefined;
  readonly rightIndex: number | undefined;
}

interface Anchor {
  readonly left: number;
  readonly right: number;
}

interface CountedIndex {
  count: number;
  index: number;
}

function itemAt<T extends object | string>(items: readonly T[], index: number): T {
  const item = items[index];

  if (item === undefined) throw new Error(`Missing sequence item at ${index}.`);

  return item;
}

function append(edit: SequenceEdit[], op: SequenceEdit['op'], leftIndex: number | undefined, rightIndex: number | undefined): void {
  edit.push({ op, leftIndex, rightIndex });
}

function increasingAnchors(candidates: readonly Anchor[]): Anchor[] {
  const tails: number[] = [];
  const tailCandidates: number[] = [];
  const previous = Array.from({ length: candidates.length }, () => -1);

  for (let index = 0; index < candidates.length; index += 1) {
    const candidate = candidates[index];

    if (candidate === undefined) continue;

    let low = 0;
    let high = tails.length;

    while (low < high) {
      const middle = (low + high) >>> 1;
      const tail = tails[middle];

      if (tail !== undefined && tail < candidate.right) low = middle + 1;
      else high = middle;
    }

    tails[low] = candidate.right;
    tailCandidates[low] = index;

    if (low > 0) previous[index] = tailCandidates[low - 1] ?? -1;
  }

  const result: Anchor[] = [];
  let cursor = tailCandidates[tails.length - 1] ?? -1;

  while (cursor >= 0) {
    const candidate = candidates[cursor];

    if (candidate !== undefined) result.push(candidate);
    cursor = previous[cursor] ?? -1;
  }

  result.reverse();

  return result;
}

function uniqueAnchors<T extends object | string>(left: readonly T[], right: readonly T[], leftKey: (item: T) => string, rightKey: (item: T) => string): Anchor[] {
  const rightCounts = new Map<string, CountedIndex>();

  for (let index = 0; index < right.length; index += 1) {
    const key = rightKey(itemAt(right, index));
    const found = rightCounts.get(key);

    if (found === undefined) rightCounts.set(key, { count: 1, index });
    else found.count += 1;
  }

  const leftCounts = new Map<string, CountedIndex>();

  for (let index = 0; index < left.length; index += 1) {
    const key = leftKey(itemAt(left, index));
    const found = leftCounts.get(key);

    if (found === undefined) leftCounts.set(key, { count: 1, index });
    else found.count += 1;
  }

  const candidates: Anchor[] = [];

  for (let index = 0; index < left.length; index += 1) {
    const key = leftKey(itemAt(left, index));
    const leftEntry = leftCounts.get(key);
    const rightEntry = rightCounts.get(key);

    if (leftEntry?.count === 1 && rightEntry?.count === 1) candidates.push({ left: index, right: rightEntry.index });
  }

  return increasingAnchors(candidates);
}

function histogramAnchors<T extends object | string>(left: readonly T[], right: readonly T[], leftStart: number, leftEnd: number, rightStart: number, rightEnd: number, leftKey: (item: T) => string, rightKey: (item: T) => string): Anchor[] {
  const rightPositions = new Map<string, number[]>();

  for (let index = rightStart; index < rightEnd; index += 1) {
    const key = rightKey(itemAt(right, index));
    let positions = rightPositions.get(key);

    if (positions === undefined) {
      positions = [];
      rightPositions.set(key, positions);
    }

    positions.push(index);
  }

  const ordinals = new Map<string, number>();
  const candidates: Anchor[] = [];

  for (let index = leftStart; index < leftEnd; index += 1) {
    const key = leftKey(itemAt(left, index));
    const positions = rightPositions.get(key);
    const ordinal = ordinals.get(key) ?? 0;
    const rightIndex = positions?.[ordinal];

    if (rightIndex !== undefined) candidates.push({ left: index, right: rightIndex });
    ordinals.set(key, ordinal + 1);
  }

  return increasingAnchors(candidates);
}

function directEdits(leftLength: number, rightLength: number, leftOffset: number, rightOffset: number): SequenceEdit[] {
  const result: SequenceEdit[] = [];

  for (let index = 0; index < leftLength; index += 1) append(result, 'delete', leftOffset + index, undefined);

  for (let index = 0; index < rightLength; index += 1) append(result, 'insert', undefined, rightOffset + index);

  return result;
}

function myers<T extends object | string>(left: readonly T[], right: readonly T[], leftStart: number, leftEnd: number, rightStart: number, rightEnd: number, leftKey: (item: T) => string, rightKey: (item: T) => string): SequenceEdit[] {
  const leftLength = leftEnd - leftStart;
  const rightLength = rightEnd - rightStart;
  const maximum = leftLength + rightLength;

  if (maximum === 0) return [];

  const shared = new Set<string>();

  for (let index = rightStart; index < rightEnd; index += 1) shared.add(rightKey(itemAt(right, index)));

  let hasCommon = false;

  for (let index = leftStart; index < leftEnd; index += 1) {
    if (shared.has(leftKey(itemAt(left, index)))) {
      hasCommon = true;
      break;
    }
  }

  if (!hasCommon) return directEdits(leftLength, rightLength, leftStart, rightStart);

  const offset = maximum;
  const frontier = new Int32Array(maximum * 2 + 3);
  const trace: Int32Array[] = [];
  const equal = (leftIndex: number, rightIndex: number): boolean => leftKey(itemAt(left, leftIndex)) === rightKey(itemAt(right, rightIndex));
  let finalDepth = 0;
  let finished = false;

  for (let depth = 0; depth <= maximum && !finished; depth += 1) {
    trace.push(frontier.slice());

    for (let diagonal = -depth; diagonal <= depth; diagonal += 2) {
      const slot = offset + diagonal;

      let x = diagonal === -depth || (diagonal !== depth && (frontier[slot - 1] ?? 0) < (frontier[slot + 1] ?? 0))
        ? frontier[slot + 1] ?? 0
        : (frontier[slot - 1] ?? 0) + 1;

      let y = x - diagonal;

      while (x < leftLength && y < rightLength && equal(leftStart + x, rightStart + y)) {
        x += 1;
        y += 1;
      }

      frontier[slot] = x;

      if (x >= leftLength && y >= rightLength) {
        finalDepth = depth;
        finished = true;
        break;
      }
    }
  }

  const reversed: SequenceEdit[] = [];
  let x = leftLength;
  let y = rightLength;

  for (let depth = finalDepth; depth >= 0; depth -= 1) {
    const previous = trace[depth];

    if (previous === undefined) continue;

    const diagonal = x - y;
    const slot = offset + diagonal;

    const previousDiagonal = diagonal === -depth || (diagonal !== depth && (previous[slot - 1] ?? 0) < (previous[slot + 1] ?? 0))
      ? diagonal + 1
      : diagonal - 1;

    const previousX = depth === 0 ? 0 : previous[offset + previousDiagonal] ?? 0;
    const previousY = previousX - previousDiagonal;

    while (x > previousX && y > previousY) {
      append(reversed, 'equal', leftStart + x - 1, rightStart + y - 1);
      x -= 1;
      y -= 1;
    }

    if (depth === 0) break;

    if (x === previousX) {
      append(reversed, 'insert', undefined, rightStart + y - 1);
      y -= 1;
    } else {
      append(reversed, 'delete', leftStart + x - 1, undefined);
      x -= 1;
    }
  }

  reversed.reverse();

  return reversed;
}

function alignRegion<T extends object | string>(left: readonly T[], right: readonly T[], leftStart: number, leftEnd: number, rightStart: number, rightEnd: number, leftKey: (item: T) => string, rightKey: (item: T) => string): SequenceEdit[] {
  const total = leftEnd - leftStart + rightEnd - rightStart;

  if (total <= 1500) return myers(left, right, leftStart, leftEnd, rightStart, rightEnd, leftKey, rightKey);

  const anchors = histogramAnchors(left, right, leftStart, leftEnd, rightStart, rightEnd, leftKey, rightKey);

  if (anchors.length === 0) return directEdits(leftEnd - leftStart, rightEnd - rightStart, leftStart, rightStart);

  const result: SequenceEdit[] = [];
  let previousLeft = leftStart;
  let previousRight = rightStart;

  for (const anchor of anchors) {
    const gap = alignRegion(left, right, previousLeft, anchor.left, previousRight, anchor.right, leftKey, rightKey);

    for (const edit of gap) result.push(edit);
    append(result, 'equal', anchor.left, anchor.right);
    previousLeft = anchor.left + 1;
    previousRight = anchor.right + 1;
  }

  const tail = alignRegion(left, right, previousLeft, leftEnd, previousRight, rightEnd, leftKey, rightKey);

  for (const edit of tail) result.push(edit);

  return result;
}

/** Aligns sequences with Myers in bounded regions and unique-key histogram anchors. */
export function alignSequences<T extends object | string>(left: readonly T[], right: readonly T[], leftKey: (item: T) => string, rightKey: (item: T) => string = leftKey): SequenceEdit[] {
  const anchors = uniqueAnchors(left, right, leftKey, rightKey);

  if (anchors.length === 0) return alignRegion(left, right, 0, left.length, 0, right.length, leftKey, rightKey);

  const result: SequenceEdit[] = [];
  let previousLeft = 0;
  let previousRight = 0;

  for (const anchor of anchors) {
    const gap = alignRegion(left, right, previousLeft, anchor.left, previousRight, anchor.right, leftKey, rightKey);

    for (const edit of gap) result.push(edit);
    append(result, 'equal', anchor.left, anchor.right);
    previousLeft = anchor.left + 1;
    previousRight = anchor.right + 1;
  }

  const tail = alignRegion(left, right, previousLeft, left.length, previousRight, right.length, leftKey, rightKey);

  for (const edit of tail) result.push(edit);

  return result;
}
