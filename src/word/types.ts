/** Result payloads of `src/word/ps/WordBridge.ps1`; failures never reach these types. */
export interface WordStatus {
  readonly ok: true;
  readonly open: boolean;
  readonly saved: boolean;
  readonly readOnly: boolean;
  readonly trackRevisions: boolean;
  readonly userName: string;
  readonly ownedWord: boolean;
  readonly wordPid: number;
  readonly timingsMs: number;
}

export interface WordSnapshot {
  readonly ok: true;
  readonly outPath: string;
  readonly parts: number;
  readonly xmlParts: number;
  readonly binaryParts: number;
  readonly synthesizedContentTypes: boolean;
  readonly missingRelationshipParts: readonly string[];
  readonly xmlBytes: number;
  readonly timingsMs: number;
}

export type WordPublishAction = 'replaced' | 'saved-closed-replaced-reopened';

export interface WordPublish {
  readonly ok: true;
  readonly action: WordPublishAction;
  readonly reopened: boolean;
  readonly savedWasDirty: boolean;
  readonly timingsMs: number;
}

export interface WordAppliedOperation {
  readonly index: number;
  readonly op: string;
  readonly detail?: string;
}

export interface WordApply {
  readonly ok: true;
  readonly applied: readonly WordAppliedOperation[];
  readonly revisionsAdded: number;
  /** Word's own `Document.Saved` after the batch; false means the edits exist only in the live buffer. */
  readonly saved: boolean;
  readonly timingsMs: number;
}

export interface WordFailedOperation {
  readonly index: number;
  readonly op: string;
  readonly message: string;
}

/**
 * State after a batch stopped mid-way. Word has no rollback: `completed` operations stay in the
 * open document's live buffer, unsaved unless `documentSaved` says otherwise.
 */
export interface WordPartialApply {
  readonly completed: readonly WordAppliedOperation[];
  readonly failed: WordFailedOperation | undefined;
  readonly documentSaved: boolean | undefined;
}

export interface WordFields {
  readonly ok: true;
  readonly bodyFields: number;
  readonly storyFields: number;
  readonly trackRevisionsRestored: boolean;
  readonly saved: boolean;
  readonly timingsMs: number;
}

export interface WordSave {
  readonly ok: true;
  readonly wasDirty: boolean;
  readonly saved: boolean;
  readonly timingsMs: number;
}

/**
 * 0-based indices into Word's COM collections. Op locators are resolved against the headless
 * model of the same file; the PowerShell bridge only uses these hints and adds 1.
 */
export interface ComHints {
  readonly paragraphIndex?: number;
  readonly tableIndex?: number;
  readonly rowIndex?: number;
  readonly cellIndex?: number;
  readonly afterRowIndex?: number;
  readonly beforeRowIndex?: number;
  readonly afterParagraphIndex?: number;
  readonly beforeParagraphIndex?: number;
  readonly commentId?: number;
}

export type ComOperation = ComHints & (
  | { readonly op: 'replaceText'; readonly loc: string; readonly find?: string; readonly occurrence?: number; readonly text: string }
  | { readonly op: 'setCell'; readonly loc: string; readonly text: string }
  | { readonly op: 'insertRow'; readonly table: string; readonly after?: string; readonly before?: string; readonly cells: readonly string[] }
  | { readonly op: 'deleteRow'; readonly loc: string }
  | { readonly op: 'insertParagraphs'; readonly after?: string; readonly before?: string; readonly paragraphs: readonly string[] }
  | { readonly op: 'addComment'; readonly loc: string; readonly find?: string; readonly occurrence?: number; readonly text: string }
  | { readonly op: 'replyComment'; readonly comment: string; readonly text: string }
  | { readonly op: 'resolveComment'; readonly comment: string }
  | { readonly op: 'reopenComment'; readonly comment: string }
  | { readonly op: 'deleteComment'; readonly comment: string }
);
