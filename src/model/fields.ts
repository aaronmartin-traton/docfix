import type { Field } from './types.ts';
import { attr } from './xml-util.ts';
import type { XmlElement } from '../xml/index.ts';


function fieldKeyword(instruction: string): string | undefined {
  let start = 0;

  while (start < instruction.length) {
    const code = instruction.charCodeAt(start);

    if (code !== 9 && code !== 10 && code !== 13 && code !== 32) break;
    start += 1;
  }

  if (start === instruction.length) return undefined;

  let end = start;

  while (end < instruction.length) {
    const code = instruction.charCodeAt(end);

    if (code === 9 || code === 10 || code === 13 || code === 32) break;
    end += 1;
  }

  return instruction.slice(start, end).toUpperCase();
}

interface FieldDraft {
  readonly loc: string;
  readonly part: string;
  readonly outputIndex: number;
  readonly complex: boolean;
  instr: string;
  result: string;
  separated: boolean;
  keyword: string | undefined;
}


interface ParagraphContext {
  readonly loc: string;
  readonly field: FieldDraft | undefined;
  readonly valid: boolean;
}

export class FieldTracker {
  private readonly stack: FieldDraft[] = [];
  private readonly paragraphContexts: ParagraphContext[] = [];
  private paragraphLoc = '';
  private paragraphField: FieldDraft | undefined;
  private paragraphFieldValid = false;
  private paragraphActive = false;
  private nextId = 0;

  constructor(private readonly part: string, private readonly fields: Field[]) {}

  beginParagraph(loc: string): void {
    if (this.paragraphActive) {
      this.paragraphContexts.push({ loc: this.paragraphLoc, field: this.paragraphField, valid: this.paragraphFieldValid });
    }

    this.paragraphLoc = loc;
    this.paragraphField = undefined;

    for (const field of this.stack) {
      if (!field.complex) continue;

      if (field.separated) this.paragraphField = field;
      break;
    }

    this.paragraphFieldValid = this.paragraphField !== undefined;
    this.paragraphActive = true;
  }

  endParagraph(): string | undefined {
    const result = this.paragraphFieldValid ? this.paragraphField?.keyword : undefined;

    const previous = this.paragraphContexts.pop();

    if (previous === undefined) {
      this.paragraphActive = false;

      return result;
    }

    this.paragraphLoc = previous.loc;
    this.paragraphField = previous.field;
    this.paragraphFieldValid = previous.valid;
    this.paragraphActive = true;

    return result;
  }

  fieldChar(element: XmlElement): void {
    const type = attr(element, 'fldCharType');

    if (type === 'begin') {
      this.begin('', false, true);

      return;
    }

    const current = this.stack[this.stack.length - 1];

    if (current === undefined) return;

    if (type === 'separate') {
      current.separated = true;
      current.keyword = fieldKeyword(current.instr);
    } else if (type === 'end') this.finish();
  }

  simpleStart(element: XmlElement): void {
    const instruction = attr(element, 'instr');
    this.begin(instruction === undefined ? '' : instruction, true, false);
  }

  simpleEnd(): void {
    this.finish();
  }

  textMode(local: string, text: string): 'instr' | 'result' | undefined {
    const current = this.stack[this.stack.length - 1];

    if (local === 'instrText') {
      if (current !== undefined && !current.separated) current.instr += text;

      this.invalidateParagraphFieldIfOutsideResult();

      return 'instr';
    }

    for (const draft of this.stack) {
      if (draft.separated) draft.result += text;
    }

    this.invalidateParagraphFieldIfOutsideResult();

    if (current === undefined) return undefined;

    return current.separated ? 'result' : 'instr';
  }

  finishOpen(): void {
    while (this.stack.length > 0) this.finish();
  }

  private begin(instr: string, separated: boolean, complex: boolean): void {
    const loc = `${this.paragraphLoc}:f${this.nextId}`;
    this.nextId += 1;
    const outputIndex = this.fields.length;
    this.fields.push({ loc, part: this.part, instr: '', result: '' });
    this.stack.push({ loc, part: this.part, outputIndex, complex, instr, result: '', separated, keyword: undefined });
  }


  private invalidateParagraphFieldIfOutsideResult(): void {
    if (this.paragraphField === undefined) return;

    if (this.stack.includes(this.paragraphField)) return;

    this.paragraphFieldValid = false;
  }

  private finish(): void {
    const draft = this.stack.pop();

    if (draft === undefined) return;
    this.fields[draft.outputIndex] = { loc: draft.loc, part: draft.part, instr: draft.instr, result: draft.result };
  }
}
