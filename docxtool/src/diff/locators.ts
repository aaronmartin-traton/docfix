interface ParagraphLocation {
  readonly prefix: string;
  readonly index: number;
}

function parseParagraphLocation(location: string): ParagraphLocation | undefined {
  const match = /^(.*?)(?:p)(\d+)$/u.exec(location);
  const prefix = match?.[1];
  const rawIndex = match?.[2];

  if (prefix === undefined || rawIndex === undefined) return undefined;
  const index = Number(rawIndex);

  if (!Number.isSafeInteger(index)) return undefined;

  return { prefix, index };
}

/**
 * Range locators retain the common container prefix and use `pN..pM`,
 * for example `p873..p959` or `t0:r0:c0:p0..p3`.
 */
export function paragraphRangeLocator(first: string, last: string): string {
  const start = parseParagraphLocation(first);
  const end = parseParagraphLocation(last);

  if (start === undefined || end === undefined || start.prefix !== end.prefix) return first;

  if (start.index === end.index) return first;

  return `${first}..p${end.index}`;
}

export function areAdjacentParagraphLocators(previous: string, next: string): boolean {
  const previousLocation = parseParagraphLocation(previous);
  const nextLocation = parseParagraphLocation(next);

  return previousLocation !== undefined
    && nextLocation !== undefined
    && previousLocation.prefix === nextLocation.prefix
    && nextLocation.index === previousLocation.index + 1;
}
