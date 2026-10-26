export interface RenderManifest {
  readonly pdf: string;
  readonly pageCount: number;
  readonly pages: readonly string[];
  readonly wordPageCount: number;
}

export function parseRenderManifest(output: string): RenderManifest {
  const lines = output.split(/\r?\n/).filter((line) => line.trim().length > 0);

  if (lines.length !== 1) {
    throw new Error('Expected exactly one JSON manifest line from the render script.');
  }

  const parsed: {
    pdf: string;
    pageCount: number;
    pages: string[];
    wordPageCount: number;
  } = JSON.parse(lines[0] ?? '');

  if (
    Object.prototype.toString.call(parsed.pdf) !== '[object String]' ||
    parsed.pdf.length === 0 ||
    !Number.isInteger(parsed.pageCount) ||
    parsed.pageCount < 0 ||
    !Array.isArray(parsed.pages) ||
    parsed.pages.length !== parsed.pageCount ||
    parsed.pages.some((page) => Object.prototype.toString.call(page) !== '[object String]' || page.length === 0) ||
    !Number.isInteger(parsed.wordPageCount) ||
    parsed.wordPageCount < 0
  ) {
    throw new Error('Render script returned an invalid manifest.');
  }

  return {
    pdf: parsed.pdf,
    pageCount: parsed.pageCount,
    pages: parsed.pages,
    wordPageCount: parsed.wordPageCount,
  };
}
