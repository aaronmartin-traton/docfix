import type { Section, DocModel, MarginSide } from '../model/types.ts';
import type { HunkDraft } from './types.ts';

const MARGINS: readonly MarginSide[] = ['top', 'bottom', 'left', 'right', 'header', 'footer'];

function value(text: string | number | undefined): string {
  return text === undefined ? '(missing)' : String(text);
}

function sectionHunk(op: HunkDraft['op'], index: number, oldSection: Section | undefined, newSection: Section | undefined, notes: readonly string[]): HunkDraft {
  return {
    kind: 'section',
    op,
    story: 'package',
    oldLoc: oldSection === undefined ? undefined : `section:${index}`,
    newLoc: newSection === undefined ? undefined : `section:${index}`,
    key: String(index),
    oldText: oldSection === undefined ? undefined : `${oldSection.pageWidth ?? ''}×${oldSection.pageHeight ?? ''} ${oldSection.orient ?? ''}`,
    newText: newSection === undefined ? undefined : `${newSection.pageWidth ?? ''}×${newSection.pageHeight ?? ''} ${newSection.orient ?? ''}`,
    words: undefined,
    notes,
  };
}

function compareMap(
  label: string,
  before: ReadonlyMap<string, string>,
  after: ReadonlyMap<string, string>,
  notes: string[],
): void {
  const keys = [...new Set([...before.keys(), ...after.keys()])].sort((left, right) => left.localeCompare(right));

  for (const key of keys) {
    const oldValue = before.get(key);
    const newValue = after.get(key);

    if (oldValue !== newValue) notes.push(`${label} ${key} ${value(oldValue)}→${value(newValue)}`);
  }
}

function changedNotes(oldSection: Section, newSection: Section): string[] {
  const notes: string[] = [];

  if (oldSection.pageWidth !== newSection.pageWidth) notes.push(`page width ${value(oldSection.pageWidth)}→${value(newSection.pageWidth)}`);

  if (oldSection.pageHeight !== newSection.pageHeight) notes.push(`page height ${value(oldSection.pageHeight)}→${value(newSection.pageHeight)}`);

  if (oldSection.orient !== newSection.orient) notes.push(`orientation ${value(oldSection.orient)}→${value(newSection.orient)}`);

  for (const side of MARGINS) {
    const oldValue = oldSection.margins[side];
    const newValue = newSection.margins[side];

    if (oldValue !== newValue) notes.push(`margin ${side} ${value(oldValue)}→${value(newValue)}`);
  }

  compareMap('header', oldSection.headers, newSection.headers, notes);
  compareMap('footer', oldSection.footers, newSection.footers, notes);

  return notes;
}

export function diffSections(a: DocModel, b: DocModel): HunkDraft[] {
  const count = Math.max(a.sections.length, b.sections.length);
  const result: HunkDraft[] = [];

  for (let index = 0; index < count; index += 1) {
    const oldSection = a.sections[index];
    const newSection = b.sections[index];

    if (oldSection === undefined && newSection !== undefined) {
      result.push(sectionHunk('added', index, undefined, newSection, ['section added']));
    } else if (newSection === undefined && oldSection !== undefined) {
      result.push(sectionHunk('removed', index, oldSection, undefined, ['section removed']));
    } else if (oldSection !== undefined && newSection !== undefined) {
      const notes = changedNotes(oldSection, newSection);

      if (notes.length > 0) result.push(sectionHunk('changed', index, oldSection, newSection, notes));
    }
  }

  return result;
}
