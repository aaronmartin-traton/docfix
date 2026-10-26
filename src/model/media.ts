import type { DocxPackage } from '../pkg/package.ts';
import type { MediaItem } from './types.ts';

export function loadMedia(pkg: DocxPackage, references: ReadonlyMap<string, ReadonlySet<string>>): MediaItem[] {
  const result: MediaItem[] = [];

  for (const part of pkg.partNames) {
    const contentType = pkg.contentType(part) ?? '';
    const lowerPart = part.toLowerCase();
    const isImage = contentType.startsWith('image/');
    const isEmbedding = lowerPart.includes('/embeddings/');

    if (!isImage && !isEmbedding) continue;

    const bytes = pkg.bytes(part);
    const linked = references.get(part);
    const referencedBy = linked === undefined ? [] : [...linked];
    result.push({ part, sha256: pkg.sha256(part), size: bytes.length, referencedBy });
  }

  return result;
}
