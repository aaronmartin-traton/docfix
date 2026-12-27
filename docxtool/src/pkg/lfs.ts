export interface LfsPointer {
  readonly oid: string;
  readonly size: number;
}

const HEADER = /^version https:\/\/git-lfs\.github\.com\/spec\/v1\r?\n/;
const MAX_POINTER_BYTES = 1024;
const decoder = new TextDecoder();

/** Returns the pointer when `bytes` is a Git LFS pointer file (LF or CRLF) instead of real content. */
export function parseLfsPointer(bytes: Uint8Array): LfsPointer | undefined {
  if (bytes.length > MAX_POINTER_BYTES) return undefined;

  const text = decoder.decode(bytes);

  if (!HEADER.test(text)) return undefined;

  const oid = /^oid sha256:([0-9a-f]{64})\r?$/m.exec(text)?.[1];
  const size = /^size (\d+)\r?$/m.exec(text)?.[1];

  if (oid === undefined || size === undefined) return undefined;

  return { oid, size: Number(size) };
}
