export type ParsedSourceSpec =
  | { readonly kind: 'file'; readonly path: string }
  | { readonly kind: 'git'; readonly rev: string; readonly path: string };

const WINDOWS_DRIVE_PATH = /^[A-Za-z]:/;

/** Parse a file path or a Git `<revision>:<repo-path>` source spec. */
export function parseSourceSpec(spec: string): ParsedSourceSpec {
  if (WINDOWS_DRIVE_PATH.test(spec) || spec.startsWith('\\') || spec.startsWith('/')) {
    return { kind: 'file', path: spec };
  }

  const separator = spec.indexOf(':');

  if (separator < 1) return { kind: 'file', path: spec };

  const rev = spec.slice(0, separator);
  const path = spec.slice(separator + 1);

  if (rev.includes('\\') || path.length === 0) {
    return { kind: 'file', path: spec };
  }

  return { kind: 'git', rev, path };
}
