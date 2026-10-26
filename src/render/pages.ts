export type PagePair =
  | {
      readonly page: number;
      readonly status: 'same' | 'paired';
      readonly leftPage: number;
      readonly rightPage: number;
      readonly left: string;
      readonly right: string;
    }
  | {
      readonly page: number;
      readonly status: 'added';
      readonly leftPage: undefined;
      readonly rightPage: number;
      readonly left: undefined;
      readonly right: string;
    }
  | {
      readonly page: number;
      readonly status: 'removed';
      readonly leftPage: number;
      readonly rightPage: undefined;
      readonly left: string;
      readonly right: undefined;
    };

interface PageAnchor {
  readonly leftIndex: number;
  readonly rightIndex: number;
}

function lcsLengthAt(rows: readonly Uint32Array[], leftIndex: number, rightIndex: number): number {
  return rows[leftIndex]?.[rightIndex] ?? 0;
}

function appendUnmatchedRun(
  pairs: PagePair[],
  leftPaths: readonly string[],
  rightPaths: readonly string[],
  leftHashes: readonly string[],
  rightHashes: readonly string[],
  leftStart: number,
  leftEnd: number,
  rightStart: number,
  rightEnd: number,
): void {
  const pairedCount = Math.min(leftEnd - leftStart, rightEnd - rightStart);

  for (let offset = 0; offset < pairedCount; offset += 1) {
    const leftIndex = leftStart + offset;
    const rightIndex = rightStart + offset;
    const leftPath = leftPaths[leftIndex];
    const rightPath = rightPaths[rightIndex];

    if (leftPath === undefined || rightPath === undefined) {
      throw new Error('Page alignment exceeded a page list.');
    }

    pairs.push({
      page: rightIndex + 1,
      status: leftHashes[leftIndex] === rightHashes[rightIndex] ? 'same' : 'paired',
      leftPage: leftIndex + 1,
      rightPage: rightIndex + 1,
      left: leftPath,
      right: rightPath,
    });
  }

  for (let leftIndex = leftStart + pairedCount; leftIndex < leftEnd; leftIndex += 1) {
    const leftPath = leftPaths[leftIndex];

    if (leftPath === undefined) {
      throw new Error('Page alignment exceeded the left page list.');
    }

    pairs.push({
      page: leftIndex + 1,
      status: 'removed',
      leftPage: leftIndex + 1,
      rightPage: undefined,
      left: leftPath,
      right: undefined,
    });
  }

  for (let rightIndex = rightStart + pairedCount; rightIndex < rightEnd; rightIndex += 1) {
    const rightPath = rightPaths[rightIndex];

    if (rightPath === undefined) {
      throw new Error('Page alignment exceeded the right page list.');
    }

    pairs.push({
      page: rightIndex + 1,
      status: 'added',
      leftPage: undefined,
      rightPage: rightIndex + 1,
      left: undefined,
      right: rightPath,
    });
  }
}

export function pairPagePaths(
  leftPaths: readonly string[],
  rightPaths: readonly string[],
  leftHashes: readonly string[],
  rightHashes: readonly string[],
): readonly PagePair[] {
  if (leftPaths.length !== leftHashes.length || rightPaths.length !== rightHashes.length) {
    throw new Error('Page paths and hashes must have matching lengths.');
  }

  const leftCount = leftPaths.length;
  const rightCount = rightPaths.length;
  const rows = Array.from({ length: leftCount + 1 }, () => new Uint32Array(rightCount + 1));

  for (let leftIndex = leftCount - 1; leftIndex >= 0; leftIndex -= 1) {
    const row = rows[leftIndex];

    if (row === undefined) {
      throw new Error('Page alignment table is incomplete.');
    }

    for (let rightIndex = rightCount - 1; rightIndex >= 0; rightIndex -= 1) {
      if (leftHashes[leftIndex] === rightHashes[rightIndex]) {
        row[rightIndex] = lcsLengthAt(rows, leftIndex + 1, rightIndex + 1) + 1;
      } else {
        row[rightIndex] = Math.max(
          lcsLengthAt(rows, leftIndex + 1, rightIndex),
          lcsLengthAt(rows, leftIndex, rightIndex + 1),
        );
      }
    }
  }

  const anchors: PageAnchor[] = [];
  let leftIndex = 0;
  let rightIndex = 0;

  while (leftIndex < leftCount && rightIndex < rightCount) {
    if (leftHashes[leftIndex] === rightHashes[rightIndex]) {
      anchors.push({ leftIndex, rightIndex });
      leftIndex += 1;
      rightIndex += 1;
    } else if (lcsLengthAt(rows, leftIndex + 1, rightIndex) >= lcsLengthAt(rows, leftIndex, rightIndex + 1)) {
      leftIndex += 1;
    } else {
      rightIndex += 1;
    }
  }

  const pairs: PagePair[] = [];
  let leftStart = 0;
  let rightStart = 0;

  for (const anchor of anchors) {
    appendUnmatchedRun(
      pairs,
      leftPaths,
      rightPaths,
      leftHashes,
      rightHashes,
      leftStart,
      anchor.leftIndex,
      rightStart,
      anchor.rightIndex,
    );

    const leftPath = leftPaths[anchor.leftIndex];
    const rightPath = rightPaths[anchor.rightIndex];

    if (leftPath === undefined || rightPath === undefined) {
      throw new Error('Page alignment anchor exceeded a page list.');
    }

    pairs.push({
      page: anchor.rightIndex + 1,
      status: 'same',
      leftPage: anchor.leftIndex + 1,
      rightPage: anchor.rightIndex + 1,
      left: leftPath,
      right: rightPath,
    });
    leftStart = anchor.leftIndex + 1;
    rightStart = anchor.rightIndex + 1;
  }

  appendUnmatchedRun(
    pairs,
    leftPaths,
    rightPaths,
    leftHashes,
    rightHashes,
    leftStart,
    leftCount,
    rightStart,
    rightCount,
  );

  return pairs;
}
