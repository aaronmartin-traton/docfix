import type { RevisionMark } from '../model/types.ts';
import type { HunkDraft } from './types.ts';

export function revisionMarkChanged(oldMark: RevisionMark | undefined, newMark: RevisionMark | undefined): boolean {
  return oldMark?.kind !== newMark?.kind
    || oldMark?.id !== newMark?.id
    || oldMark?.author !== newMark?.author
    || oldMark?.date !== newMark?.date;
}

export class RevisionTracker {
  private paragraphs = 0;
  private rows = 0;

  recordParagraph(): void {
    this.paragraphs += 1;
  }

  recordRow(): void {
    this.rows += 1;
  }

  hunk(story: string, oldRawMarks: number, newRawMarks: number): HunkDraft | undefined {
    if (this.paragraphs === 0 && this.rows === 0) return undefined;

    const notes = [`A raw marks ${oldRawMarks} → B ${newRawMarks}`];
    const counts: string[] = [];

    if (this.rows > 0) counts.push(`${this.rows} ${this.rows === 1 ? 'row' : 'rows'}`);

    if (this.paragraphs > 0) counts.push(`${this.paragraphs} ${this.paragraphs === 1 ? 'paragraph' : 'paragraphs'}`);
    notes.push(`${counts.join(' and ')} differ only in revision state`);

    return {
      kind: 'revision',
      op: 'changed',
      story,
      oldLoc: undefined,
      newLoc: undefined,
      key: 'tracked-changes',
      oldText: undefined,
      newText: undefined,
      words: undefined,
      notes,
    };
  }
}
