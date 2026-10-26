export interface OpBase {
  readonly id?: string;
  readonly tracked?: boolean;
}

/** `insertRow.cells` contains one value per physical template-row `w:tc`, not per grid column. */
export type Op = OpBase & (
  | { readonly op: 'replaceText'; readonly loc: string; readonly find?: string; readonly occurrence?: number; readonly text: string }
  | { readonly op: 'insertText'; readonly loc: string; readonly after?: string; readonly before?: string; readonly occurrence?: number; readonly text: string }
  | { readonly op: 'deleteText'; readonly loc: string; readonly find: string; readonly occurrence?: number }
  | { readonly op: 'insertParagraphs'; readonly after?: string; readonly before?: string; readonly paragraphs: readonly string[]; readonly template?: string }
  | { readonly op: 'deleteBlocks'; readonly loc: string }
  | { readonly op: 'copyBlocks'; readonly from: string; readonly after?: string; readonly before?: string }
  | { readonly op: 'insertRow'; readonly table: string; readonly after?: string; readonly before?: string; readonly cells: readonly string[]; readonly template?: string }
  | { readonly op: 'copyRow'; readonly from: string; readonly table: string; readonly after?: string; readonly before?: string }
  | { readonly op: 'deleteRow'; readonly loc: string }
  | { readonly op: 'setCell'; readonly loc: string; readonly text: string }
  | { readonly op: 'addComment'; readonly loc: string; readonly find?: string; readonly occurrence?: number; readonly text: string }
  | { readonly op: 'replyComment'; readonly comment: string; readonly text: string }
  | { readonly op: 'resolveComment'; readonly comment: string }
  | { readonly op: 'reopenComment'; readonly comment: string }
  | { readonly op: 'deleteComment'; readonly comment: string }
  | { readonly op: 'acceptRevision'; readonly revision: string }
  | { readonly op: 'rejectRevision'; readonly revision: string }
);
