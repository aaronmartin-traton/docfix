export type DocxErrorCode =
  | 'NOT_ZIP'
  | 'LFS_POINTER'
  | 'UNSUPPORTED_ZIP'
  | 'CORRUPT_ZIP'
  | 'XML_SYNTAX'
  | 'SPLICE_OVERLAP'
  | 'SOURCE_NOT_FOUND'
  | 'SOURCE_FETCH'
  | 'RENDER_FAILED'
  | 'USAGE'
  | 'PATCH_CONFLICT'
  | 'ANCHOR_NOT_FOUND'
  | 'ANCHOR_AMBIGUOUS'
  | 'VERIFY_FAILED'
  | 'WORD_FAILED'
  | 'WORD_DOC_DIRTY'
  | 'WORD_PARTIAL_APPLY'
  | 'WORD_UNAVAILABLE';

export class DocxError extends Error {
  constructor(
    readonly code: DocxErrorCode,
    message: string,
  ) {
    super(message);
    this.name = 'DocxError';
  }
}
