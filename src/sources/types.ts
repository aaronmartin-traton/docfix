export interface LoadedSource {
  readonly spec: string;
  readonly label: string;
  readonly bytes: Uint8Array;
  readonly origin: SourceOrigin;
}

export type SourceOrigin =
  | { readonly kind: 'file'; readonly path: string }
  | { readonly kind: 'git'; readonly repo: string; readonly rev: string; readonly path: string; readonly commit: string };
