export interface LoadedSource {
  readonly spec: string;
  readonly label: string;
  readonly bytes: Uint8Array;
  readonly origin: SourceOrigin;
}

export type SourceOrigin =
  | { readonly kind: 'file'; readonly path: string }
  | { readonly kind: 'git'; readonly repo: string; readonly rev: string; readonly path: string; readonly commit: string }
  | { readonly kind: 'gitlab'; readonly host: string; readonly project: string; readonly ref: string; readonly path: string };

export interface MrDocPair {
  readonly path: string;
  readonly oldPath: string;
  readonly status: 'modified' | 'added' | 'deleted' | 'renamed';
  readonly base: LoadedSource | undefined;
  readonly head: LoadedSource | undefined;
}
